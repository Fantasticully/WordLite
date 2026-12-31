/**
 * WordLite Document Parser
 * Client-side parser for .docx, .doc, .dox, .rtf, .odt, .html, and .txt files.
 * Preserves text formatting, tables, embedded images, Word comments, page layout
 * (size, orientation, margins, columns), page breaks, headers, and footers.
 */
(function (global) {
  'use strict';

  const WORD_HIGHLIGHT_MAP = {
    yellow: '#fef08a',
    green: '#bbf7d0',
    cyan: '#a5f3fc',
    magenta: '#f5d0fe',
    blue: '#bfdbfe',
    red: '#fecaca',
    darkBlue: '#93c5fd',
    darkCyan: '#67e8f9',
    darkGreen: '#86efac',
    darkMagenta: '#e879f9',
    darkRed: '#fca5a5',
    darkYellow: '#fde047',
    darkGray: '#cbd5e1',
    lightGray: '#e2e8f0',
    black: '#1e293b'
  };

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function isSafeUrl(url) {
    const cleaned = String(url || '').replace(/[\u0000-\u001f\u007f\s]+/g, '').toLowerCase();
    if (!cleaned) return false;
    if (cleaned.startsWith('javascript:') || cleaned.startsWith('vbscript:') || cleaned.startsWith('data:text/html')) {
      return false;
    }
    return true;
  }

  function sanitizeHtml(html) {
    const parser = new DOMParser();
    const doc = parser.parseFromString(html, 'text/html');
    const dangerous = doc.querySelectorAll('script, iframe, object, embed, form, meta, link, style, base');
    dangerous.forEach((el) => el.remove());

    doc.body.querySelectorAll('*').forEach((el) => {
      Array.from(el.attributes).forEach((attr) => {
        const name = attr.name.toLowerCase();
        if (name.startsWith('on')) {
          el.removeAttribute(attr.name);
        } else if ((name === 'href' || name === 'src' || name === 'xlink:href' || name === 'formaction') && !isSafeUrl(attr.value)) {
          el.removeAttribute(attr.name);
        }
      });
    });

    return doc.body.innerHTML;
  }

  /**
   * Main entry point: parses a File object and returns { html, comments, format, notice, layout }
   */
  async function parseFile(file) {
    const ext = (file.name.split('.').pop() || '').toLowerCase();
    const buffer = await file.arrayBuffer();
    const bytes = new Uint8Array(buffer);

    const isZip = bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04;
    const isOle2 = bytes.length >= 8 &&
      bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0;

    if (isZip) {
      if (ext === 'odt') {
        return await parseOdt(buffer);
      }
      return await parseDocx(buffer);
    }

    const headText = new TextDecoder('utf-8', { fatal: false }).decode(bytes.slice(0, 512)).trimStart();

    if (headText.startsWith('{\\rtf')) {
      const fullText = new TextDecoder('windows-1252', { fatal: false }).decode(bytes);
      return {
        html: parseRtf(fullText),
        comments: [],
        format: '.rtf',
        notice: null,
        layout: null
      };
    }

    if (ext === 'html' || ext === 'htm' || /^<!doctype\s+html|^<html|^<body|^<div|^<p[\s>]/i.test(headText)) {
      const fullText = new TextDecoder('utf-8', { fatal: false }).decode(bytes);
      return {
        html: sanitizeHtml(fullText) || '<p></p>',
        comments: [],
        format: ext === 'doc' ? '.doc' : '.html',
        notice: ext === 'doc' ? 'Opened HTML-based .doc file. You can edit it and download as modern .docx.' : null,
        layout: null
      };
    }

    if (isOle2 || ext === 'doc') {
      const extracted = extractLegacyDoc(bytes);
      return {
        html: extracted,
        comments: [],
        format: '.doc',
        notice: 'Opened legacy binary Word (.doc) in compatibility mode. Formatting may be simplified; edit freely and download as modern .docx.',
        layout: null
      };
    }

    // Plain text fallback
    const plain = new TextDecoder('utf-8', { fatal: false }).decode(bytes);
    const paragraphs = plain
      .replace(/\r\n/g, '\n')
      .split('\n')
      .map((line) => `<p>${line ? escapeHtml(line) : '<br>'}</p>`)
      .join('');

    return {
      html: paragraphs || '<p></p>',
      comments: [],
      format: '.' + (ext || 'txt'),
      notice: null,
      layout: null
    };
  }

  /**
   * Parse OOXML .docx archive using JSZip
   */
  async function parseDocx(arrayBuffer) {
    if (typeof JSZip === 'undefined') {
      throw new Error('JSZip library is still loading or unavailable. Please check your internet connection and retry.');
    }

    const zip = await JSZip.loadAsync(arrayBuffer);
    const docXmlFile = zip.file('word/document.xml');
    if (!docXmlFile) {
      throw new Error('Invalid .docx file: word/document.xml not found.');
    }

    const xmlParser = new DOMParser();

    // 1. Parse relationships (images, hyperlinks, headers, footers)
    const relsMap = {};
    const relsFile = zip.file('word/_rels/document.xml.rels');
    if (relsFile) {
      const relsXml = xmlParser.parseFromString(await relsFile.async('text'), 'application/xml');
      const relNodes = relsXml.getElementsByTagName('Relationship');
      for (let i = 0; i < relNodes.length; i++) {
        const rel = relNodes[i];
        const id = rel.getAttribute('Id');
        const target = rel.getAttribute('Target') || '';
        const type = rel.getAttribute('Type') || '';
        relsMap[id] = { target, type };
      }
    }

    // 2. Preload embedded images as Data URLs
    const mediaMap = {};
    for (const [rId, rel] of Object.entries(relsMap)) {
      if (rel.type.includes('/image')) {
        const normalizedPath = rel.target.startsWith('/')
          ? rel.target.slice(1)
          : 'word/' + rel.target.replace(/^\.\//, '');
        const imgFile = zip.file(normalizedPath);
        if (imgFile) {
          const base64 = await imgFile.async('base64');
          const imgExt = (normalizedPath.split('.').pop() || 'png').toLowerCase();
          const mime = imgExt === 'jpg' || imgExt === 'jpeg'
            ? 'image/jpeg'
            : imgExt === 'gif'
              ? 'image/gif'
              : imgExt === 'webp'
                ? 'image/webp'
                : imgExt === 'svg'
                  ? 'image/svg+xml'
                  : 'image/png';
          mediaMap[rId] = `data:${mime};base64,${base64}`;
        }
      }
    }

    // 3. Parse styles for Heading detection
    const styleTagMap = {};
    const stylesFile = zip.file('word/styles.xml');
    if (stylesFile) {
      const stylesXml = xmlParser.parseFromString(await stylesFile.async('text'), 'application/xml');
      const styleNodes = getElementsByLocalName(stylesXml, 'style');
      styleNodes.forEach((sNode) => {
        const styleId = sNode.getAttribute('w:styleId') || sNode.getAttribute('styleId');
        const nameNode = getFirstChildByLocalName(sNode, 'name');
        const nameVal = (nameNode && (nameNode.getAttribute('w:val') || nameNode.getAttribute('val'))) || '';
        const lower = (styleId + ' ' + nameVal).toLowerCase();
        if (lower.includes('heading 1') || lower.includes('heading1') || lower === 'title') {
          styleTagMap[styleId] = 'h1';
        } else if (lower.includes('heading 2') || lower.includes('heading2') || lower === 'subtitle') {
          styleTagMap[styleId] = 'h2';
        } else if (lower.includes('heading 3') || lower.includes('heading3')) {
          styleTagMap[styleId] = 'h3';
        } else if (lower.includes('heading 4') || lower.includes('heading4')) {
          styleTagMap[styleId] = 'h4';
        } else if (lower.includes('quote')) {
          styleTagMap[styleId] = 'blockquote';
        }
      });
    }

    // 3b. Parse numbering.xml to distinguish bulleted (ul) vs numbered (ol) lists accurately
    const numIdToListTag = {};
    const numberingFile = zip.file('word/numbering.xml');
    if (numberingFile) {
      const numXml = xmlParser.parseFromString(await numberingFile.async('text'), 'application/xml');
      const abstractNumFmt = {};
      getElementsByLocalName(numXml, 'abstractNum').forEach((anNode) => {
        const absId = anNode.getAttribute('w:abstractNumId') || anNode.getAttribute('abstractNumId');
        const lvls = getDirectChildrenByLocalName(anNode, 'lvl');
        const lvl0 = lvls.find((l) => (l.getAttribute('w:ilvl') || l.getAttribute('ilvl')) === '0') || lvls[0];
        if (absId !== null && lvl0) {
          const numFmtNode = getFirstChildByLocalName(lvl0, 'numFmt');
          const fmt = numFmtNode && (numFmtNode.getAttribute('w:val') || numFmtNode.getAttribute('val'));
          abstractNumFmt[absId] = fmt === 'bullet' || fmt === 'none' ? 'ul' : 'ol';
        }
      });
      getElementsByLocalName(numXml, 'num').forEach((nNode) => {
        const numId = nNode.getAttribute('w:numId') || nNode.getAttribute('numId');
        const absRef = getFirstChildByLocalName(nNode, 'abstractNumId');
        const absId = absRef && (absRef.getAttribute('w:val') || absRef.getAttribute('val'));
        if (numId !== null && absId !== null && abstractNumFmt[absId]) {
          numIdToListTag[numId] = abstractNumFmt[absId];
        }
      });
    }

    // 4. Parse word/comments.xml if present
    const commentsById = {};
    const commentsList = [];
    const commentsFile = zip.file('word/comments.xml');
    if (commentsFile) {
      const commentsXml = xmlParser.parseFromString(await commentsFile.async('text'), 'application/xml');
      const cNodes = getElementsByLocalName(commentsXml, 'comment');
      cNodes.forEach((cNode) => {
        const rawId = cNode.getAttribute('w:id') || cNode.getAttribute('id');
        const author = cNode.getAttribute('w:author') || cNode.getAttribute('author') || 'Reviewer';
        const dateStr = cNode.getAttribute('w:date') || cNode.getAttribute('date') || new Date().toISOString();
        const paraNodes = getElementsByLocalName(cNode, 'p');
        const textLines = paraNodes.length
          ? paraNodes.map((p) => getElementsByLocalName(p, 't').map((t) => t.textContent || '').join(''))
          : [getElementsByLocalName(cNode, 't').map((t) => t.textContent || '').join('')];
        const commentObj = {
          id: 'c-' + rawId,
          author,
          createdAt: dateStr,
          text: textLines.join('\n').trim() || '(Empty comment)',
          quote: '',
          resolved: false,
          replies: []
        };
        commentsById[rawId] = commentObj;
        commentsList.push(commentObj);
      });
    }

    // 5. Parse word/document.xml
    const docXml = xmlParser.parseFromString(await docXmlFile.async('text'), 'application/xml');
    const body = getElementsByLocalName(docXml, 'body')[0];
    if (!body) {
      throw new Error('Could not find document body in word/document.xml.');
    }

    // 6. Parse section layout (<w:sectPr>) + Header / Footer
    const layout = await extractSectionLayout(body, relsMap, zip, xmlParser);

    const activeCommentIds = new Set();
    const htmlParts = [];
    let openListType = null;

    function closeListIfNeeded() {
      if (openListType) {
        htmlParts.push(`</${openListType}>`);
        openListType = null;
      }
    }

    function renderRun(rNode) {
      const rPr = getFirstChildByLocalName(rNode, 'rPr');
      const styles = [];
      let isBold = false;
      let isItalic = false;
      let isUnderline = false;
      let isStrike = false;

      if (rPr) {
        const b = getFirstChildByLocalName(rPr, 'b');
        if (b && b.getAttribute('w:val') !== '0' && b.getAttribute('w:val') !== 'false') isBold = true;

        const iNode = getFirstChildByLocalName(rPr, 'i');
        if (iNode && iNode.getAttribute('w:val') !== '0' && iNode.getAttribute('w:val') !== 'false') isItalic = true;

        const u = getFirstChildByLocalName(rPr, 'u');
        if (u && u.getAttribute('w:val') !== 'none') isUnderline = true;

        const strike = getFirstChildByLocalName(rPr, 'strike') || getFirstChildByLocalName(rPr, 'dstrike');
        if (strike && strike.getAttribute('w:val') !== '0' && strike.getAttribute('w:val') !== 'false') isStrike = true;

        const color = getFirstChildByLocalName(rPr, 'color');
        if (color) {
          const val = color.getAttribute('w:val') || color.getAttribute('val');
          if (val && val.toLowerCase() !== 'auto' && /^[0-9a-fA-F]{6}$/.test(val)) {
            styles.push(`color:#${val}`);
          }
        }

        const highlight = getFirstChildByLocalName(rPr, 'highlight');
        if (highlight) {
          const hVal = highlight.getAttribute('w:val') || highlight.getAttribute('val');
          if (hVal && WORD_HIGHLIGHT_MAP[hVal]) {
            styles.push(`background-color:${WORD_HIGHLIGHT_MAP[hVal]}`);
          }
        } else {
          const shd = getFirstChildByLocalName(rPr, 'shd');
          if (shd) {
            const fill = shd.getAttribute('w:fill') || shd.getAttribute('fill');
            if (fill && fill.toLowerCase() !== 'auto' && fill.toLowerCase() !== 'ffffff' && /^[0-9a-fA-F]{6}$/.test(fill)) {
              styles.push(`background-color:#${fill}`);
            }
          }
        }

        const rFonts = getFirstChildByLocalName(rPr, 'rFonts');
        if (rFonts) {
          const font = rFonts.getAttribute('w:ascii') || rFonts.getAttribute('w:hAnsi') || rFonts.getAttribute('w:cs');
          if (font) {
            styles.push(`font-family:'${font.replace(/'/g, '')}', sans-serif`);
          }
        }

        const sz = getFirstChildByLocalName(rPr, 'sz');
        if (sz) {
          const halfPts = parseInt(sz.getAttribute('w:val') || sz.getAttribute('val'), 10);
          if (!isNaN(halfPts) && halfPts > 0) {
            styles.push(`font-size:${halfPts / 2}pt`);
          }
        }
      }

      let content = '';
      let hasPageBreak = false;

      for (let i = 0; i < rNode.childNodes.length; i++) {
        const child = rNode.childNodes[i];
        const local = child.localName;
        if (local === 't') {
          const txt = child.textContent || '';
          content += escapeHtml(txt);
          if (activeCommentIds.size > 0) {
            activeCommentIds.forEach((cid) => {
              if (commentsById[cid]) {
                commentsById[cid].quote += txt;
              }
            });
          }
        } else if (local === 'tab') {
          content += '&emsp;';
        } else if (local === 'br') {
          const brType = child.getAttribute('w:type') || child.getAttribute('type');
          if (brType === 'page') {
            hasPageBreak = true;
          } else {
            content += '<br>';
          }
        } else if (local === 'drawing' || local === 'pict') {
          const blips = getElementsByLocalName(child, 'blip');
          const imgDatas = getElementsByLocalName(child, 'imagedata');
          const targetNode = blips[0] || imgDatas[0];
          if (targetNode) {
            const embedId =
              targetNode.getAttribute('r:embed') ||
              targetNode.getAttribute('r:id') ||
              targetNode.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed') ||
              targetNode.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
            if (embedId && mediaMap[embedId]) {
              content += `<img src="${mediaMap[embedId]}" alt="Embedded image" />`;
            }
          }
        }
      }

      if (hasPageBreak && !content) {
        return '__PAGE_BREAK__';
      }

      if (!content) return '';

      if (isBold) content = `<strong>${content}</strong>`;
      if (isItalic) content = `<em>${content}</em>`;
      if (isUnderline) content = `<u>${content}</u>`;
      if (isStrike) content = `<s>${content}</s>`;

      if (styles.length > 0) {
        content = `<span style="${styles.join(';')}">${content}</span>`;
      }

      if (activeCommentIds.size > 0) {
        const primaryCid = Array.from(activeCommentIds)[activeCommentIds.size - 1];
        content = `<span class="doc-comment-anchor" data-comment-id="c-${escapeHtml(primaryCid)}">${content}</span>`;
      }

      return hasPageBreak ? content + '__PAGE_BREAK__' : content;
    }

    function renderParagraphContent(pNode) {
      let inner = '';
      for (let i = 0; i < pNode.childNodes.length; i++) {
        const child = pNode.childNodes[i];
        const local = child.localName;
        if (local === 'r') {
          inner += renderRun(child);
        } else if (local === 'hyperlink') {
          const rId =
            child.getAttribute('r:id') ||
            child.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
          const rawHref = (rId && relsMap[rId] && relsMap[rId].target) || '#';
          const href = isSafeUrl(rawHref) ? rawHref : '#';
          let linkInner = '';
          for (let j = 0; j < child.childNodes.length; j++) {
            if (child.childNodes[j].localName === 'r') {
              linkInner += renderRun(child.childNodes[j]);
            }
          }
          if (linkInner) {
            inner += `<a href="${escapeHtml(href)}" target="_blank" rel="noopener noreferrer">${linkInner}</a>`;
          }
        } else if (local === 'ins' || local === 'sdt') {
          const container = local === 'sdt' ? getFirstChildByLocalName(child, 'sdtContent') : child;
          if (container) {
            inner += renderParagraphContent(container);
          }
        } else if (local === 'commentRangeStart') {
          const cid = child.getAttribute('w:id') || child.getAttribute('id');
          if (cid !== null) activeCommentIds.add(cid);
        } else if (local === 'commentRangeEnd') {
          const cid = child.getAttribute('w:id') || child.getAttribute('id');
          if (cid !== null) activeCommentIds.delete(cid);
        }
      }
      return inner;
    }

    function renderParagraph(pNode) {
      const pPr = getFirstChildByLocalName(pNode, 'pPr');
      let tag = 'p';
      const pStyles = [];
      let isListItem = false;
      let listTag = 'ul';
      let hasBottomRule = false;

      if (pPr) {
        const pStyle = getFirstChildByLocalName(pPr, 'pStyle');
        if (pStyle) {
          const sVal = pStyle.getAttribute('w:val') || pStyle.getAttribute('val') || '';
          if (styleTagMap[sVal]) {
            tag = styleTagMap[sVal];
          } else if (/^Heading([1-4])$/i.test(sVal)) {
            tag = 'h' + sVal.match(/([1-4])/)[1];
          } else if (/title/i.test(sVal)) {
            tag = 'h1';
          }
        }

        const numPr = getFirstChildByLocalName(pPr, 'numPr');
        if (numPr) {
          isListItem = true;
          const numIdNode = getFirstChildByLocalName(numPr, 'numId');
          const rawNumId = numIdNode ? (numIdNode.getAttribute('w:val') || numIdNode.getAttribute('val') || '1') : '1';
          listTag = numIdToListTag[rawNumId] || (parseInt(rawNumId, 10) === 2 ? 'ol' : 'ul');
        }

        const pBdr = getFirstChildByLocalName(pPr, 'pBdr');
        if (pBdr && getFirstChildByLocalName(pBdr, 'bottom')) {
          hasBottomRule = true;
        }

        const ind = getFirstChildByLocalName(pPr, 'ind');
        if (ind && !isListItem && tag !== 'blockquote') {
          const leftTwips = parseInt(ind.getAttribute('w:left') || '0', 10);
          if (leftTwips >= 360) {
            pStyles.push(`margin-left:${Math.round(leftTwips / 15)}px`);
          }
        }

        const jc = getFirstChildByLocalName(pPr, 'jc');
        if (jc) {
          const align = jc.getAttribute('w:val') || jc.getAttribute('val');
          if (align === 'center') pStyles.push('text-align:center');
          else if (align === 'right') pStyles.push('text-align:right');
          else if (align === 'both' || align === 'distribute') pStyles.push('text-align:justify');
        }
      }

      const inner = renderParagraphContent(pNode);

      if (inner === '__PAGE_BREAK__') {
        closeListIfNeeded();
        htmlParts.push('<div class="doc-page-break" contenteditable="false">Page Break</div>');
        return;
      }

      if (hasBottomRule && !inner.trim()) {
        closeListIfNeeded();
        htmlParts.push('<hr>');
        return;
      }

      const cleanInner = inner.replace(/__PAGE_BREAK__/g, '');
      const styleAttr = pStyles.length ? ` style="${pStyles.join(';')}"` : '';

      if (isListItem) {
        if (openListType !== listTag) {
          closeListIfNeeded();
          openListType = listTag;
          htmlParts.push(`<${listTag}>`);
        }
        htmlParts.push(`<li${styleAttr}>${cleanInner || '<br>'}</li>`);
      } else {
        closeListIfNeeded();
        htmlParts.push(`<${tag}${styleAttr}>${cleanInner || '<br>'}</${tag}>`);
      }

      if (inner.includes('__PAGE_BREAK__')) {
        htmlParts.push('<div class="doc-page-break" contenteditable="false">Page Break</div>');
      }
    }

    function renderTable(tblNode) {
      closeListIfNeeded();
      let tblHtml = '<table><tbody>';
      const rows = getDirectChildrenByLocalName(tblNode, 'tr');
      rows.forEach((trNode, rowIdx) => {
        tblHtml += '<tr>';
        const cells = getDirectChildrenByLocalName(trNode, 'tc');
        cells.forEach((tcNode) => {
          const cellTag = rowIdx === 0 ? 'th' : 'td';
          let cellContent = '';
          const pNodes = getDirectChildrenByLocalName(tcNode, 'p');
          pNodes.forEach((p) => {
            const pInner = renderParagraphContent(p).replace(/__PAGE_BREAK__/g, '');
            cellContent += `<p>${pInner || '<br>'}</p>`;
          });
          tblHtml += `<${cellTag}>${cellContent || '<br>'}</${cellTag}>`;
        });
        tblHtml += '</tr>';
      });
      tblHtml += '</tbody></table>';
      htmlParts.push(tblHtml);
    }

    function renderContainerNodes(container) {
      for (let i = 0; i < container.childNodes.length; i++) {
        const node = container.childNodes[i];
        if (node.localName === 'p') {
          renderParagraph(node);
        } else if (node.localName === 'tbl') {
          renderTable(node);
        } else if (node.localName === 'sdt') {
          const sdtContent = getFirstChildByLocalName(node, 'sdtContent');
          if (sdtContent) renderContainerNodes(sdtContent);
        }
      }
    }

    renderContainerNodes(body);
    closeListIfNeeded();

    // Trim captured quotes
    commentsList.forEach((c) => {
      c.quote = (c.quote || '').trim().slice(0, 140);
    });

    return {
      html: htmlParts.join('') || '<p></p>',
      comments: commentsList,
      format: '.docx',
      notice: null,
      layout
    };
  }

  /**
   * Extract Word section layout (page size, orientation, margins, columns, header, footer)
   */
  async function extractSectionLayout(body, relsMap, zip, xmlParser) {
    const layout = {
      pageSize: 'letter',
      orientation: 'portrait',
      margins: 'normal',
      columns: 1,
      lineSpacing: 1.15,
      spaceBefore: 0,
      spaceAfter: 8,
      headerText: '',
      footerText: ''
    };

    const sectPr = getFirstChildByLocalName(body, 'sectPr') || getElementsByLocalName(body, 'sectPr')[0];
    if (!sectPr) return layout;

    const pgSz = getFirstChildByLocalName(sectPr, 'pgSz');
    if (pgSz) {
      const w = parseInt(pgSz.getAttribute('w:w') || '12240', 10);
      const h = parseInt(pgSz.getAttribute('w:h') || '15840', 10);
      const orient = pgSz.getAttribute('w:orient');
      layout.orientation = orient === 'landscape' || w > h ? 'landscape' : 'portrait';
      const shortSide = Math.min(w, h);
      const longSide = Math.max(w, h);
      if (Math.abs(longSide - 20160) < 600) layout.pageSize = 'legal';
      else if (Math.abs(shortSide - 10440) < 400) layout.pageSize = 'executive';
      else if (Math.abs(shortSide - 11906) < 250 && Math.abs(longSide - 16838) < 350) layout.pageSize = 'a4';
      else layout.pageSize = 'letter';
    }

    const pgMar = getFirstChildByLocalName(sectPr, 'pgMar');
    if (pgMar) {
      const left = parseInt(pgMar.getAttribute('w:left') || '1440', 10);
      if (left <= 850) layout.margins = 'narrow';
      else if (left <= 1200) layout.margins = 'moderate';
      else if (left >= 2200) layout.margins = 'wide';
      else layout.margins = 'normal';
    }

    const cols = getFirstChildByLocalName(sectPr, 'cols');
    if (cols) {
      const num = parseInt(cols.getAttribute('w:num') || '1', 10);
      if (num === 2 || num === 3) layout.columns = num;
    }

    // Header & Footer text
    const headerRef = getFirstChildByLocalName(sectPr, 'headerReference');
    if (headerRef) {
      const rId =
        headerRef.getAttribute('r:id') ||
        headerRef.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      if (rId && relsMap[rId]) {
        const hTarget = relsMap[rId].target;
        const hPath = hTarget.startsWith('/') ? hTarget.slice(1) : 'word/' + hTarget.replace(/^\.\//, '');
        const hFile = zip.file(hPath);
        if (hFile) {
          const hXml = xmlParser.parseFromString(await hFile.async('text'), 'application/xml');
          layout.headerText = getElementsByLocalName(hXml, 't').map((t) => t.textContent || '').join('').trim();
        }
      }
    }

    const footerRef = getFirstChildByLocalName(sectPr, 'footerReference');
    if (footerRef) {
      const rId =
        footerRef.getAttribute('r:id') ||
        footerRef.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      if (rId && relsMap[rId]) {
        const fTarget = relsMap[rId].target;
        const fPath = fTarget.startsWith('/') ? fTarget.slice(1) : 'word/' + fTarget.replace(/^\.\//, '');
        const fFile = zip.file(fPath);
        if (fFile) {
          const fXml = xmlParser.parseFromString(await fFile.async('text'), 'application/xml');
          layout.footerText = getElementsByLocalName(fXml, 't').map((t) => t.textContent || '').join('').trim();
        }
      }
    }

    return layout;
  }

  /**
   * Parse OpenDocument Text (.odt)
   */
  async function parseOdt(arrayBuffer) {
    if (typeof JSZip === 'undefined') {
      throw new Error('JSZip library is unavailable.');
    }
    const zip = await JSZip.loadAsync(arrayBuffer);
    const contentFile = zip.file('content.xml');
    if (!contentFile) {
      throw new Error('Invalid .odt file: content.xml not found.');
    }
    const xml = new DOMParser().parseFromString(await contentFile.async('text'), 'application/xml');
    const textBody = getElementsByLocalName(xml, 'text')[0];
    if (!textBody) {
      return { html: '<p></p>', comments: [], format: '.odt', notice: null, layout: null };
    }

    const parts = [];
    for (let i = 0; i < textBody.childNodes.length; i++) {
      const node = textBody.childNodes[i];
      if (node.localName === 'h') {
        const level = Math.min(4, Math.max(1, parseInt(node.getAttribute('text:outline-level') || '1', 10)));
        parts.push(`<h${level}>${escapeHtml(node.textContent || '')}</h${level}>`);
      } else if (node.localName === 'p') {
        const txt = node.textContent || '';
        parts.push(`<p>${txt ? escapeHtml(txt) : '<br>'}</p>`);
      } else if (node.localName === 'list') {
        const items = getElementsByLocalName(node, 'list-item');
        const liHtml = items.map((li) => `<li>${escapeHtml(li.textContent || '')}</li>`).join('');
        parts.push(`<ul>${liHtml}</ul>`);
      }
    }

    return {
      html: parts.join('') || '<p></p>',
      comments: [],
      format: '.odt',
      notice: 'Opened OpenDocument (.odt) file. You can edit it and download as .docx.',
      layout: null
    };
  }

  /**
   * Lightweight RTF to HTML converter
   */
  function parseRtf(rtf) {
    const skipGroups = new Set([
      'fonttbl', 'colortbl', 'stylesheet', 'info', 'pict', 'object',
      'header', 'footer', 'headerl', 'headerr', 'footerl', 'footerr',
      'listtable', 'listoverridetable', 'revtbl', 'rsidtbl', 'mmathPr'
    ]);

    const stack = [];
    let state = { bold: false, italic: false, underline: false, skip: false };
    let currentParagraph = '';
    const paragraphs = [];

    function pushText(text) {
      if (state.skip || !text) return;
      let chunk = escapeHtml(text);
      if (state.bold) chunk = `<strong>${chunk}</strong>`;
      if (state.italic) chunk = `<em>${chunk}</em>`;
      if (state.underline) chunk = `<u>${chunk}</u>`;
      currentParagraph += chunk;
    }

    function flushParagraph() {
      paragraphs.push(`<p>${currentParagraph || '<br>'}</p>`);
      currentParagraph = '';
    }

    let i = 0;
    const len = rtf.length;
    while (i < len) {
      const ch = rtf[i];
      if (ch === '{') {
        stack.push({ ...state });
        i++;
      } else if (ch === '}') {
        state = stack.pop() || { bold: false, italic: false, underline: false, skip: false };
        i++;
      } else if (ch === '\\') {
        i++;
        if (i >= len) break;
        const next = rtf[i];
        if (next === '\\' || next === '{' || next === '}') {
          pushText(next);
          i++;
        } else if (next === '*') {
          state.skip = true;
          i++;
        } else if (next === '\'') {
          const hex = rtf.slice(i + 1, i + 3);
          const code = parseInt(hex, 16);
          if (!isNaN(code)) pushText(String.fromCharCode(code));
          i += 3;
        } else if (next === '\n' || next === '\r') {
          flushParagraph();
          i++;
        } else if (next === '~') {
          pushText('\u00A0');
          i++;
        } else {
          let word = '';
          while (i < len && /[a-zA-Z]/.test(rtf[i])) {
            word += rtf[i++];
          }
          let param = '';
          if (i < len && (rtf[i] === '-' || /[0-9]/.test(rtf[i]))) {
            if (rtf[i] === '-') param += rtf[i++];
            while (i < len && /[0-9]/.test(rtf[i])) param += rtf[i++];
          }
          if (i < len && rtf[i] === ' ') i++;

          if (skipGroups.has(word)) {
            state.skip = true;
          } else if (!state.skip) {
            if (word === 'par' || word === 'line') {
              flushParagraph();
            } else if (word === 'tab') {
              currentParagraph += '&emsp;';
            } else if (word === 'b') {
              state.bold = param !== '0';
            } else if (word === 'i') {
              state.italic = param !== '0';
            } else if (word === 'ul') {
              state.underline = param !== '0';
            } else if (word === 'ulnone') {
              state.underline = false;
            } else if (word === 'plain' || word === 'pard') {
              state.bold = false;
              state.italic = false;
              state.underline = false;
            } else if (word === 'u' && param) {
              let code = parseInt(param, 10);
              if (code < 0) code += 65536;
              pushText(String.fromCharCode(code));
              if (i < len && rtf[i] === '?') i++;
            }
          }
        }
      } else if (ch === '\r' || ch === '\n') {
        i++;
      } else {
        pushText(ch);
        i++;
      }
    }

    if (currentParagraph) flushParagraph();
    return paragraphs.join('') || '<p></p>';
  }

  /**
   * Best-effort text extractor for legacy binary Word 97-2003 (.doc OLE2) files.
   */
  function extractLegacyDoc(bytes) {
    const noiseRegex = /^(Root Entry|WordDocument|1Table|0Table|Data|SummaryInformation|DocumentSummaryInformation|CompObj|MsoDataStore|Normal|Default Paragraph Font|Table Normal|No List|Microsoft Word|Calibri|Times New Roman|Cambria|Arial|Heading \d|Hyperlink)$/i;

    const utf16Runs = [];
    let current = '';
    for (let i = 0; i + 1 < bytes.length; i += 2) {
      const code = bytes[i] | (bytes[i + 1] << 8);
      if (code === 0x000d || code === 0x000a) {
        if (current.trim().length >= 3) utf16Runs.push(current.trim());
        current = '';
      } else if ((code >= 0x0020 && code <= 0x007e) || (code >= 0x00a0 && code <= 0x024f) || (code >= 0x4e00 && code <= 0x9fff)) {
        current += String.fromCharCode(code);
      } else {
        if (current.trim().length >= 8) utf16Runs.push(current.trim());
        current = '';
      }
    }
    if (current.trim().length >= 8) utf16Runs.push(current.trim());

    const filteredUtf16 = utf16Runs.filter((line) => !noiseRegex.test(line) && /[a-zA-Z0-9\u4e00-\u9fff]{3,}/.test(line));

    const ansiRuns = [];
    let ansiCur = '';
    for (let i = 0; i < bytes.length; i++) {
      const b = bytes[i];
      if (b === 0x0d || b === 0x0a) {
        if (ansiCur.trim().length >= 4) ansiRuns.push(ansiCur.trim());
        ansiCur = '';
      } else if (b >= 0x20 && b <= 0x7e) {
        ansiCur += String.fromCharCode(b);
      } else {
        if (ansiCur.trim().length >= 12) ansiRuns.push(ansiCur.trim());
        ansiCur = '';
      }
    }
    if (ansiCur.trim().length >= 12) ansiRuns.push(ansiCur.trim());

    const filteredAnsi = ansiRuns.filter((line) => !noiseRegex.test(line) && /[a-zA-Z]{3,}/.test(line));

    const chosen = filteredUtf16.join(' ').length >= filteredAnsi.join(' ').length
      ? filteredUtf16
      : filteredAnsi;

    if (chosen.length === 0) {
      return '<p><em>Unable to extract readable text from this binary .doc file. Please save it as .docx in Microsoft Word or LibreOffice and reopen it here.</em></p>';
    }

    return chosen.map((p) => `<p>${escapeHtml(p)}</p>`).join('');
  }

  /* XML Namespace-safe helpers */
  function getElementsByLocalName(root, localName) {
    const result = [];
    const all = root.getElementsByTagName('*');
    for (let i = 0; i < all.length; i++) {
      if (all[i].localName === localName) result.push(all[i]);
    }
    return result;
  }

  function getFirstChildByLocalName(parent, localName) {
    for (let i = 0; i < parent.childNodes.length; i++) {
      if (parent.childNodes[i].localName === localName) return parent.childNodes[i];
    }
    return null;
  }

  function getDirectChildrenByLocalName(parent, localName) {
    const result = [];
    for (let i = 0; i < parent.childNodes.length; i++) {
      if (parent.childNodes[i].localName === localName) result.push(parent.childNodes[i]);
    }
    return result;
  }

  global.WordLiteParser = {
    parseFile,
    escapeHtml
  };
})(window);
