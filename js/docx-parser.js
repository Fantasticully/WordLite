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

    // Helper to load relationships and embedded images for any XML part (document, header, footer)
    async function loadPartRelsAndMedia(partPath) {
      const pRelsMap = {};
      const pMediaMap = {};
      const lastSlash = partPath.lastIndexOf('/');
      const dir = lastSlash >= 0 ? partPath.slice(0, lastSlash + 1) : '';
      const base = lastSlash >= 0 ? partPath.slice(lastSlash + 1) : partPath;
      const relsPath = `${dir}_rels/${base}.rels`;
      const relsFile = zip.file(relsPath);
      if (relsFile) {
        const relsXml = xmlParser.parseFromString(await relsFile.async('text'), 'application/xml');
        const relNodes = relsXml.getElementsByTagName('Relationship');
        for (let i = 0; i < relNodes.length; i++) {
          const rel = relNodes[i];
          const id = rel.getAttribute('Id');
          const target = rel.getAttribute('Target') || '';
          const type = rel.getAttribute('Type') || '';
          pRelsMap[id] = { target, type };
        }
        for (const [rId, rel] of Object.entries(pRelsMap)) {
          if (rel.type.includes('/image')) {
            const normalizedPath = rel.target.startsWith('/')
              ? rel.target.slice(1)
              : dir + rel.target.replace(/^\.\//, '');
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
              pMediaMap[rId] = `data:${mime};base64,${base64}`;
            }
          }
        }
      }
      return { relsMap: pRelsMap, mediaMap: pMediaMap };
    }

    // 1 & 2. Parse document relationships and embedded images
    const { relsMap, mediaMap } = await loadPartRelsAndMedia('word/document.xml');

    // Helper: parse <w:rPr> into a structured object (distinguishing explicit false/none overrides)
    function parseRPr(rPr) {
      const out = {};
      if (!rPr) return out;

      const b = getFirstChildByLocalName(rPr, 'b');
      if (b) {
        const v = b.getAttribute('w:val') || b.getAttribute('val');
        out.bold = v !== '0' && v !== 'false';
      }

      const iNode = getFirstChildByLocalName(rPr, 'i');
      if (iNode) {
        const v = iNode.getAttribute('w:val') || iNode.getAttribute('val');
        out.italic = v !== '0' && v !== 'false';
      }

      const u = getFirstChildByLocalName(rPr, 'u');
      if (u) {
        const v = u.getAttribute('w:val') || u.getAttribute('val');
        out.underline = v !== 'none';
      }

      const strike = getFirstChildByLocalName(rPr, 'strike') || getFirstChildByLocalName(rPr, 'dstrike');
      if (strike) {
        const v = strike.getAttribute('w:val') || strike.getAttribute('val');
        out.strike = v !== '0' && v !== 'false';
      }

      const color = getFirstChildByLocalName(rPr, 'color');
      if (color) {
        const val = color.getAttribute('w:val') || color.getAttribute('val');
        if (val && val.toLowerCase() !== 'auto' && /^[0-9a-fA-F]{6}$/.test(val)) {
          out.color = '#' + val;
        }
      }

      const highlight = getFirstChildByLocalName(rPr, 'highlight');
      if (highlight) {
        const hVal = highlight.getAttribute('w:val') || highlight.getAttribute('val');
        if (hVal && WORD_HIGHLIGHT_MAP[hVal]) {
          out.bgColor = WORD_HIGHLIGHT_MAP[hVal];
        }
      } else {
        const shd = getFirstChildByLocalName(rPr, 'shd');
        if (shd) {
          const fill = shd.getAttribute('w:fill') || shd.getAttribute('fill');
          if (fill && fill.toLowerCase() !== 'auto' && fill.toLowerCase() !== 'ffffff' && /^[0-9a-fA-F]{6}$/.test(fill)) {
            out.bgColor = '#' + fill;
          }
        }
      }

      const rFonts = getFirstChildByLocalName(rPr, 'rFonts');
      if (rFonts) {
        const font = rFonts.getAttribute('w:ascii') || rFonts.getAttribute('w:hAnsi') || rFonts.getAttribute('w:cs');
        if (font) {
          out.fontFamily = font.replace(/'/g, '');
        }
      }

      const sz = getFirstChildByLocalName(rPr, 'sz');
      if (sz) {
        const halfPts = parseInt(sz.getAttribute('w:val') || sz.getAttribute('val'), 10);
        if (!isNaN(halfPts) && halfPts > 0) {
          out.sizePt = halfPts / 2;
        }
      }

      const vertAlign = getFirstChildByLocalName(rPr, 'vertAlign');
      if (vertAlign) {
        const va = vertAlign.getAttribute('w:val') || vertAlign.getAttribute('val');
        if (va === 'superscript' || va === 'subscript') {
          out.vertAlign = va;
        }
      }

      return out;
    }

    // Helper: parse <w:pPr> into a structured object
    function parsePPr(pPr) {
      const out = {};
      if (!pPr) return out;

      const jc = getFirstChildByLocalName(pPr, 'jc');
      if (jc) {
        const align = jc.getAttribute('w:val') || jc.getAttribute('val');
        if (align === 'center') out.align = 'center';
        else if (align === 'right') out.align = 'right';
        else if (align === 'both' || align === 'distribute') out.align = 'justify';
        else if (align === 'left') out.align = 'left';
      }

      const spacing = getFirstChildByLocalName(pPr, 'spacing');
      if (spacing) {
        const before = spacing.getAttribute('w:before') || spacing.getAttribute('before');
        const after = spacing.getAttribute('w:after') || spacing.getAttribute('after');
        const line = spacing.getAttribute('w:line') || spacing.getAttribute('line');
        const lineRule = spacing.getAttribute('w:lineRule') || spacing.getAttribute('lineRule') || 'auto';
        if (before !== null && !isNaN(parseInt(before, 10))) out.spaceBeforePt = parseInt(before, 10) / 20;
        if (after !== null && !isNaN(parseInt(after, 10))) out.spaceAfterPt = parseInt(after, 10) / 20;
        if (line !== null && !isNaN(parseInt(line, 10))) {
          const lineNum = parseInt(line, 10);
          if (lineRule === 'exact' || lineRule === 'atLeast') {
            out.lineHeightCss = `${(lineNum / 20).toFixed(1)}pt`;
          } else if (lineNum > 0) {
            out.lineHeightCss = (lineNum / 240).toFixed(2);
          }
        }
      }

      const ind = getFirstChildByLocalName(pPr, 'ind');
      if (ind) {
        const leftTwips = parseInt(ind.getAttribute('w:left') || ind.getAttribute('left') || '0', 10) || 0;
        const hangingTwips = parseInt(ind.getAttribute('w:hanging') || ind.getAttribute('hanging') || '0', 10) || 0;
        const firstLineLeft = Math.max(0, leftTwips - hangingTwips);
        if (firstLineLeft >= 180) out.indLeftPx = Math.round(firstLineLeft / 15);
      }

      const numPr = getFirstChildByLocalName(pPr, 'numPr');
      if (numPr) {
        const numIdNode = getFirstChildByLocalName(numPr, 'numId');
        const ilvlNode = getFirstChildByLocalName(numPr, 'ilvl');
        if (numIdNode) {
          out.numId = numIdNode.getAttribute('w:val') || numIdNode.getAttribute('val') || '0';
        }
        if (ilvlNode) {
          out.ilvl = parseInt(ilvlNode.getAttribute('w:val') || ilvlNode.getAttribute('val') || '0', 10) || 0;
        }
      }

      return out;
    }

    // Border & cell margin helpers (used for both table styles and direct <w:tblPr>/<w:tcPr>)
    function parseBorderCss(bdrNode) {
      if (!bdrNode) return null;
      const val = (bdrNode.getAttribute('w:val') || bdrNode.getAttribute('val') || '').toLowerCase();
      if (val === 'none' || val === 'nil') return 'none';
      const szRaw = parseInt(bdrNode.getAttribute('w:sz') || bdrNode.getAttribute('sz') || '4', 10);
      // OOXML w:sz is in eighths of a point (4=0.5pt->1px, 8=1pt->1.5px, 12=1.5pt->2px, 18=2.25pt->3px)
      let px = szRaw <= 6 ? 1 : Math.min(6, Math.round((szRaw / 8) * 1.5 * 10) / 10);
      const colorAttr = bdrNode.getAttribute('w:color') || bdrNode.getAttribute('color') || '000000';
      const color = colorAttr.toLowerCase() === 'auto' || !/^[0-9a-fA-F]{6}$/.test(colorAttr) ? '#000000' : '#' + colorAttr;
      let style = 'solid';
      if (val === 'dashed' || val === 'dashsmallgap') style = 'dashed';
      else if (val === 'dotted') style = 'dotted';
      else if (val === 'double' || val.includes('thinThick') || val.includes('thickThin')) {
        style = 'double';
        px = Math.max(3, px);
      }
      return `${px}px ${style} ${color}`;
    }

    function parseBordersObj(bordersNode) {
      const res = {};
      if (!bordersNode) return res;
      ['top', 'right', 'bottom', 'left', 'insideH', 'insideV'].forEach((side) => {
        const node = getFirstChildByLocalName(bordersNode, side);
        const css = parseBorderCss(node);
        if (css !== null) res[side] = css;
      });
      return res;
    }

    function parseCellMarObj(cellMarNode) {
      const res = {};
      if (!cellMarNode) return res;
      ['top', 'right', 'bottom', 'left'].forEach((side) => {
        const node = getFirstChildByLocalName(cellMarNode, side);
        if (node) {
          const wVal = parseInt(node.getAttribute('w:w') || node.getAttribute('w') || '0', 10);
          if (!isNaN(wVal) && wVal >= 0) {
            res[side] = Math.round(wVal / 15);
          }
        }
      });
      return res;
    }

    // 3. Parse styles.xml (docDefaults + style inheritance + heading detection + table styles)
    const stylesMap = {};
    const tableStylesMap = {};
    let defaultRPr = {};
    let defaultPPr = {};
    let defaultParaStyleId = 'Normal';

    const stylesFile = zip.file('word/styles.xml');
    if (stylesFile) {
      const stylesXml = xmlParser.parseFromString(await stylesFile.async('text'), 'application/xml');
      const docDefaults = getFirstChildByLocalName(stylesXml.documentElement, 'docDefaults');
      if (docDefaults) {
        const rPrDef = getFirstChildByLocalName(docDefaults, 'rPrDefault');
        if (rPrDef) defaultRPr = parseRPr(getFirstChildByLocalName(rPrDef, 'rPr'));
        const pPrDef = getFirstChildByLocalName(docDefaults, 'pPrDefault');
        if (pPrDef) defaultPPr = parsePPr(getFirstChildByLocalName(pPrDef, 'pPr'));
      }

      const styleNodes = getElementsByLocalName(stylesXml, 'style');
      styleNodes.forEach((sNode) => {
        const styleId = sNode.getAttribute('w:styleId') || sNode.getAttribute('styleId');
        if (!styleId) return;
        const type = sNode.getAttribute('w:type') || sNode.getAttribute('type') || 'paragraph';
        const isDef = sNode.getAttribute('w:default') === '1' || sNode.getAttribute('default') === '1';
        if (isDef && type === 'paragraph') defaultParaStyleId = styleId;

        const nameNode = getFirstChildByLocalName(sNode, 'name');
        const nameVal = (nameNode && (nameNode.getAttribute('w:val') || nameNode.getAttribute('val'))) || '';
        const basedOnNode = getFirstChildByLocalName(sNode, 'basedOn');
        const basedOn = basedOnNode && (basedOnNode.getAttribute('w:val') || basedOnNode.getAttribute('val'));

        if (type === 'table') {
          const tPr = getFirstChildByLocalName(sNode, 'tblPr');
          tableStylesMap[styleId] = {
            basedOn,
            borders: tPr ? parseBordersObj(getFirstChildByLocalName(tPr, 'tblBorders')) : {},
            cellMar: tPr ? parseCellMarObj(getFirstChildByLocalName(tPr, 'tblCellMar')) : {}
          };
          return;
        }

        let tag = 'p';
        const idLow = styleId.trim().toLowerCase();
        const nameLow = nameVal.trim().toLowerCase();
        if (idLow === 'heading1' || nameLow === 'heading 1' || idLow === 'title' || nameLow === 'title') {
          tag = 'h1';
        } else if (idLow === 'heading2' || nameLow === 'heading 2' || idLow === 'subtitle' || nameLow === 'subtitle') {
          tag = 'h2';
        } else if (idLow === 'heading3' || nameLow === 'heading 3') {
          tag = 'h3';
        } else if (idLow === 'heading4' || nameLow === 'heading 4') {
          tag = 'h4';
        } else if (idLow.includes('quote') || nameLow.includes('quote')) {
          tag = 'blockquote';
        }

        stylesMap[styleId] = {
          styleId,
          type,
          basedOn,
          tag,
          pPr: parsePPr(getFirstChildByLocalName(sNode, 'pPr')),
          rPr: parseRPr(getFirstChildByLocalName(sNode, 'rPr'))
        };
      });
    }

    function getResolvedTableStyle(styleId) {
      if (!styleId || !tableStylesMap[styleId]) return { borders: {}, cellMar: {} };
      const chain = [];
      const visited = new Set();
      let cur = styleId;
      while (cur && tableStylesMap[cur] && !visited.has(cur)) {
        visited.add(cur);
        chain.unshift(tableStylesMap[cur]);
        cur = tableStylesMap[cur].basedOn;
      }
      const borders = {};
      const cellMar = {};
      chain.forEach((st) => {
        Object.assign(borders, st.borders);
        Object.assign(cellMar, st.cellMar);
      });
      return { borders, cellMar };
    }

    const resolvedStyleCache = {};
    function getResolvedStyle(styleId) {
      const key = styleId || defaultParaStyleId;
      if (resolvedStyleCache[key]) return resolvedStyleCache[key];

      const chain = [];
      const visited = new Set();
      let cur = key;
      while (cur && stylesMap[cur] && !visited.has(cur)) {
        visited.add(cur);
        chain.unshift(stylesMap[cur]);
        cur = stylesMap[cur].basedOn;
      }

      const mergedPPr = { ...defaultPPr };
      const mergedRPr = { ...defaultRPr };
      let tag = 'p';
      chain.forEach((st) => {
        Object.assign(mergedPPr, st.pPr);
        Object.assign(mergedRPr, st.rPr);
        if (st.tag !== 'p') tag = st.tag;
      });

      const resolved = { tag, pPr: mergedPPr, rPr: mergedRPr };
      resolvedStyleCache[key] = resolved;
      return resolved;
    }

    // 3b. Parse numbering.xml (per-level tag + CSS list-style-type)
    const numIdToLevels = {};
    const numberingFile = zip.file('word/numbering.xml');
    if (numberingFile) {
      const numXml = xmlParser.parseFromString(await numberingFile.async('text'), 'application/xml');
      const abstractNumLevels = {};
      getElementsByLocalName(numXml, 'abstractNum').forEach((anNode) => {
        const absId = anNode.getAttribute('w:abstractNumId') || anNode.getAttribute('abstractNumId');
        if (absId === null) return;
        const lvlsMap = {};
        getDirectChildrenByLocalName(anNode, 'lvl').forEach((lvl) => {
          const ilvl = parseInt(lvl.getAttribute('w:ilvl') || lvl.getAttribute('ilvl') || '0', 10) || 0;
          const numFmtNode = getFirstChildByLocalName(lvl, 'numFmt');
          const fmt = (numFmtNode && (numFmtNode.getAttribute('w:val') || numFmtNode.getAttribute('val'))) || 'bullet';
          let tag = 'ol';
          let cssType = 'decimal';
          if (fmt === 'bullet') { tag = 'ul'; cssType = ilvl === 0 ? 'disc' : ilvl === 1 ? 'circle' : 'square'; }
          else if (fmt === 'none') { tag = 'ul'; cssType = 'none'; }
          else if (fmt === 'lowerLetter') { tag = 'ol'; cssType = 'lower-alpha'; }
          else if (fmt === 'upperLetter') { tag = 'ol'; cssType = 'upper-alpha'; }
          else if (fmt === 'lowerRoman') { tag = 'ol'; cssType = 'lower-roman'; }
          else if (fmt === 'upperRoman') { tag = 'ol'; cssType = 'upper-roman'; }
          lvlsMap[ilvl] = { tag, cssType };
        });
        abstractNumLevels[absId] = lvlsMap;
      });
      getElementsByLocalName(numXml, 'num').forEach((nNode) => {
        const numId = nNode.getAttribute('w:numId') || nNode.getAttribute('numId');
        const absRef = getFirstChildByLocalName(nNode, 'abstractNumId');
        const absId = absRef && (absRef.getAttribute('w:val') || absRef.getAttribute('val'));
        if (numId !== null && absId !== null && abstractNumLevels[absId]) {
          numIdToLevels[numId] = abstractNumLevels[absId];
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

    const activeCommentIds = new Set();

    // Shared renderer factory (used for both document body and rich headers/footers)
    function createRenderer(activeMediaMap, activeRelsMap, trackComments, isHeaderFooter) {
      function renderDrawingOrPict(node) {
        let html = '';
        const blips = getElementsByLocalName(node, 'blip');
        const imgDatas = getElementsByLocalName(node, 'imagedata');
        const targetNode = blips[0] || imgDatas[0];
        if (targetNode) {
          const embedId =
            targetNode.getAttribute('r:embed') ||
            targetNode.getAttribute('r:id') ||
            targetNode.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed') ||
            targetNode.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
          if (embedId && activeMediaMap[embedId]) {
            let imgStyle = '';
            const extent = getElementsByLocalName(node, 'extent')[0];
            if (extent) {
              const cx = parseInt(extent.getAttribute('cx') || '0', 10);
              if (cx > 0) {
                const wPx = Math.max(16, Math.round(cx / 9525));
                imgStyle = ` style="width:${wPx}px;max-width:100%;height:auto"`;
              }
            } else {
              const shape = getElementsByLocalName(node, 'shape')[0];
              const vmlStyle = shape && shape.getAttribute('style');
              if (vmlStyle) {
                const wMatch = vmlStyle.match(/width\s*:\s*([\d.]+)(pt|in|px|cm|mm)/i);
                if (wMatch) {
                  imgStyle = ` style="width:${wMatch[1]}${wMatch[2]};max-width:100%;height:auto"`;
                }
              }
            }
            html += `<img src="${activeMediaMap[embedId]}" alt="Embedded image"${imgStyle} />`;
          }
        }
        // Also extract text boxes (<w:txbxContent>) inside shapes/drawings
        const txbxNodes = getElementsByLocalName(node, 'txbxContent');
        txbxNodes.forEach((txbx) => {
          const boxHtml = renderBlocks(txbx, true);
          if (boxHtml) html += `<span class="word-txbx">${boxHtml}</span>`;
        });
        return html;
      }

      function renderRun(rNode, inheritedRPr) {
        const ownRPr = parseRPr(getFirstChildByLocalName(rNode, 'rPr'));
        const fmt = Object.assign({}, inheritedRPr || {}, ownRPr);

        const styles = [];
        if (fmt.color) styles.push(`color:${fmt.color}`);
        if (fmt.bgColor) styles.push(`background-color:${fmt.bgColor}`);
        if (fmt.fontFamily) {
          const fallback = /times|georgia|cambria|garamond|serif/i.test(fmt.fontFamily) ? 'serif' : 'sans-serif';
          styles.push(`font-family:'${fmt.fontFamily}', ${fallback}`);
        }
        if (fmt.sizePt) styles.push(`font-size:${fmt.sizePt}pt`);

        let content = '';
        let hasPageBreak = false;

        for (let i = 0; i < rNode.childNodes.length; i++) {
          const child = rNode.childNodes[i];
          const local = child.localName;
          if (local === 't') {
            const txt = child.textContent || '';
            content += escapeHtml(txt);
            if (trackComments && activeCommentIds.size > 0) {
              activeCommentIds.forEach((cid) => {
                if (commentsById[cid]) {
                  commentsById[cid].quote += txt;
                }
              });
            }
          } else if (local === 'tab') {
            content += isHeaderFooter ? '__HF_TAB__' : '&emsp;';
          } else if (local === 'br') {
            const brType = child.getAttribute('w:type') || child.getAttribute('type');
            if (brType === 'page') {
              hasPageBreak = true;
            } else {
              content += '<br>';
            }
          } else if (local === 'drawing' || local === 'pict') {
            content += renderDrawingOrPict(child);
          } else if (local === 'AlternateContent') {
            const branch = getFirstChildByLocalName(child, 'Choice') || getFirstChildByLocalName(child, 'Fallback');
            if (branch) {
              for (let k = 0; k < branch.childNodes.length; k++) {
                const bc = branch.childNodes[k];
                if (bc.localName === 'drawing' || bc.localName === 'pict') {
                  content += renderDrawingOrPict(bc);
                }
              }
            }
          }
        }

        if (hasPageBreak && !content) {
          return '__PAGE_BREAK__';
        }
        if (!content) return '';

        function wrapRunFormatting(rawHtml) {
          if (!rawHtml) return '';
          let out = rawHtml;
          if (fmt.bold) out = `<strong>${out}</strong>`;
          if (fmt.italic) out = `<em>${out}</em>`;
          if (fmt.underline) out = `<u>${out}</u>`;
          if (fmt.strike) out = `<s>${out}</s>`;
          if (fmt.vertAlign === 'superscript') out = `<sup>${out}</sup>`;
          else if (fmt.vertAlign === 'subscript') out = `<sub>${out}</sub>`;
          if (styles.length > 0) {
            out = `<span style="${styles.join(';')}">${out}</span>`;
          }
          if (trackComments && activeCommentIds.size > 0) {
            const primaryCid = Array.from(activeCommentIds)[activeCommentIds.size - 1];
            out = `<span class="doc-comment-anchor" data-comment-id="c-${escapeHtml(primaryCid)}">${out}</span>`;
          }
          return out;
        }

        if (isHeaderFooter && content.includes('__HF_TAB__')) {
          content = content
            .split('__HF_TAB__')
            .map((part) => wrapRunFormatting(part))
            .join('__HF_TAB__');
        } else {
          content = wrapRunFormatting(content);
        }

        return hasPageBreak ? content + '__PAGE_BREAK__' : content;
      }

      function renderParagraphContent(pNode, inheritedRPr) {
        let inner = '';
        let inFieldInstr = false;
        let fieldInstrBuf = '';
        let activeFieldType = null;
        let fieldResultBuf = '';

        for (let i = 0; i < pNode.childNodes.length; i++) {
          const child = pNode.childNodes[i];
          const local = child.localName;
          if (local === 'r') {
            const fldChar = getFirstChildByLocalName(child, 'fldChar');
            if (fldChar) {
              const fType = (fldChar.getAttribute('w:fldCharType') || fldChar.getAttribute('fldCharType') || '').toLowerCase();
              if (fType === 'begin') {
                inFieldInstr = true;
                fieldInstrBuf = '';
                activeFieldType = null;
                fieldResultBuf = '';
                continue;
              } else if (fType === 'separate') {
                inFieldInstr = false;
                if (/\bPAGE\b/i.test(fieldInstrBuf)) activeFieldType = 'PAGE';
                else if (/\bNUMPAGES\b/i.test(fieldInstrBuf)) activeFieldType = 'NUMPAGES';
                continue;
              } else if (fType === 'end') {
                if (activeFieldType) {
                  const display = fieldResultBuf || '1';
                  inner += `<span class="word-page-num" data-field="${activeFieldType}">${display}</span>`;
                } else if (fieldResultBuf) {
                  inner += fieldResultBuf;
                }
                inFieldInstr = false;
                activeFieldType = null;
                fieldInstrBuf = '';
                fieldResultBuf = '';
                continue;
              }
            }

            if (inFieldInstr) {
              const instr = getFirstChildByLocalName(child, 'instrText');
              if (instr) fieldInstrBuf += instr.textContent || '';
              continue;
            }

            const runHtml = renderRun(child, inheritedRPr);
            if (activeFieldType) {
              fieldResultBuf += runHtml;
            } else {
              inner += runHtml;
            }
          } else if (local === 'fldSimple') {
            const instr = child.getAttribute('w:instr') || child.getAttribute('instr') || '';
            const fldInner = renderParagraphContent(child, inheritedRPr);
            if (/\bPAGE\b/i.test(instr)) {
              inner += `<span class="word-page-num" data-field="PAGE">${fldInner || '1'}</span>`;
            } else if (/\bNUMPAGES\b/i.test(instr)) {
              inner += `<span class="word-page-num" data-field="NUMPAGES">${fldInner || '1'}</span>`;
            } else {
              inner += fldInner;
            }
          } else if (local === 'hyperlink') {
            const rId =
              child.getAttribute('r:id') ||
              child.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
            const rawHref = (rId && activeRelsMap[rId] && activeRelsMap[rId].target) || '#';
            const href = isSafeUrl(rawHref) ? rawHref : '#';
            let linkInner = '';
            for (let j = 0; j < child.childNodes.length; j++) {
              if (child.childNodes[j].localName === 'r') {
                linkInner += renderRun(child.childNodes[j], inheritedRPr);
              }
            }
            if (linkInner) {
              inner += `<a href="${escapeHtml(href)}" target="_blank" rel="noopener noreferrer">${linkInner}</a>`;
            }
          } else if (local === 'ins' || local === 'sdt') {
            const container = local === 'sdt' ? getFirstChildByLocalName(child, 'sdtContent') : child;
            if (container) {
              inner += renderParagraphContent(container, inheritedRPr);
            }
          } else if (trackComments && local === 'commentRangeStart') {
            const cid = child.getAttribute('w:id') || child.getAttribute('id');
            if (cid !== null) activeCommentIds.add(cid);
          } else if (trackComments && local === 'commentRangeEnd') {
            const cid = child.getAttribute('w:id') || child.getAttribute('id');
            if (cid !== null) activeCommentIds.delete(cid);
          }
        }
        return inner;
      }

      function renderBlocks(container, inTableCell) {
        const parts = [];
        let openListType = null;

        function closeList() {
          if (openListType) {
            const closingTag = openListType.split(':')[0];
            parts.push(`</${closingTag}>`);
            openListType = null;
          }
        }

        function renderParagraph(pNode) {
          const pPr = getFirstChildByLocalName(pNode, 'pPr');
          let styleId = null;
          let hasBottomRule = false;

          if (pPr) {
            // Skip empty continuous section-break carrier paragraphs (Word collapses these to 0 height)
            const pSectPr = getFirstChildByLocalName(pPr, 'sectPr');
            if (pSectPr && !inTableCell) {
              const sType = getFirstChildByLocalName(pSectPr, 'type');
              const isContinuous = sType && (sType.getAttribute('w:val') || sType.getAttribute('val')) === 'continuous';
              const hasText = getElementsByLocalName(pNode, 't').some((t) => (t.textContent || '').trim().length > 0);
              const hasDrawing = getElementsByLocalName(pNode, 'drawing').length > 0 || getElementsByLocalName(pNode, 'pict').length > 0;
              if (isContinuous && !hasText && !hasDrawing) {
                return;
              }
            }
            const pStyle = getFirstChildByLocalName(pPr, 'pStyle');
            if (pStyle) {
              styleId = pStyle.getAttribute('w:val') || pStyle.getAttribute('val') || null;
            }
            const pBdr = getFirstChildByLocalName(pPr, 'pBdr');
            if (pBdr && getFirstChildByLocalName(pBdr, 'bottom')) {
              hasBottomRule = true;
            }
          }

          const resolved = getResolvedStyle(styleId);
          let tag = resolved.tag;
          if (tag === 'p' && styleId) {
            if (/^Heading\s*([1-4])$/i.test(styleId)) tag = 'h' + styleId.match(/([1-4])/)[1];
            else if (/^title$/i.test(styleId)) tag = 'h1';
            else if (/^subtitle$/i.test(styleId)) tag = 'h2';
          }

          const ownPPr = parsePPr(pPr);
          const mergedPPr = Object.assign({}, resolved.pPr, ownPPr);
          // In OOXML, <w:pPr><w:rPr> applies ONLY to the paragraph mark (empty paragraph height),
          // NOT to child <w:r> runs (which inherit strictly from docDefaults + paragraph style).
          const pLevelRPr = pPr ? parseRPr(getFirstChildByLocalName(pPr, 'rPr')) : {};
          const inheritedRPr = Object.assign({}, resolved.rPr);

          // Resolve point form (bullets / numbering) from either direct pPr or inherited style
          const effectiveNumId = mergedPPr.numId;
          const effectiveIlvl = mergedPPr.ilvl || 0;
          const isListItem = Boolean(effectiveNumId && effectiveNumId !== '0');
          let listTag = 'ul';
          let listStyleType = 'disc';
          if (isListItem) {
            const lvlSpec =
              (numIdToLevels[effectiveNumId] && (numIdToLevels[effectiveNumId][effectiveIlvl] || numIdToLevels[effectiveNumId][0])) ||
              null;
            if (lvlSpec) {
              listTag = lvlSpec.tag;
              listStyleType = lvlSpec.cssType;
            } else {
              listTag = parseInt(effectiveNumId, 10) === 2 ? 'ol' : 'ul';
              listStyleType = listTag === 'ol' ? 'decimal' : 'disc';
            }
          }

          const pStyles = [];
          if (mergedPPr.align) pStyles.push(`text-align:${mergedPPr.align}`);
          if (isListItem && effectiveIlvl > 0) {
            pStyles.push(`margin-left:${effectiveIlvl * 24}px`);
          } else if (mergedPPr.indLeftPx && !isListItem && tag !== 'blockquote') {
            pStyles.push(`margin-left:${mergedPPr.indLeftPx}px`);
          }

          // In Word, table cells default to 0pt before/after spacing unless explicitly set on the paragraph
          if (inTableCell) {
            pStyles.push(`margin-top:${ownPPr.spaceBeforePt !== undefined ? ownPPr.spaceBeforePt : 0}pt`);
            pStyles.push(`margin-bottom:${ownPPr.spaceAfterPt !== undefined ? ownPPr.spaceAfterPt : 0}pt`);
          } else {
            pStyles.push(`margin-top:${mergedPPr.spaceBeforePt !== undefined ? mergedPPr.spaceBeforePt : 0}pt`);
            pStyles.push(`margin-bottom:${mergedPPr.spaceAfterPt !== undefined ? mergedPPr.spaceAfterPt : 0}pt`);
          }
          if (mergedPPr.lineHeightCss) pStyles.push(`line-height:${mergedPPr.lineHeightCss}`);

          // Preserve exact Word heading styling so browser h1..h4 defaults don't distort size/weight/color/font
          if (tag !== 'p' && tag !== 'blockquote') {
            if (inheritedRPr.fontFamily) {
              const fb = /times|georgia|cambria|garamond|serif/i.test(inheritedRPr.fontFamily) ? 'serif' : 'sans-serif';
              pStyles.push(`font-family:'${inheritedRPr.fontFamily}', ${fb}`);
            }
            if (inheritedRPr.sizePt) pStyles.push(`font-size:${inheritedRPr.sizePt}pt`);
            if (inheritedRPr.color) pStyles.push(`color:${inheritedRPr.color}`);
            if (inheritedRPr.bold === true && pLevelRPr.bold !== false) pStyles.push('font-weight:700');
            else pStyles.push('font-weight:400');
          } else if (pLevelRPr.sizePt) {
            // Preserve exact font-size on spacer/empty paragraphs (e.g. 2pt gap between tables)
            pStyles.push(`font-size:${pLevelRPr.sizePt}pt`);
          }

          const inner = renderParagraphContent(pNode, inheritedRPr);

          if (!inTableCell && inner === '__PAGE_BREAK__') {
            closeList();
            parts.push('<div class="doc-page-break" contenteditable="false">Page Break</div>');
            return;
          }

          if (hasBottomRule && !inner.trim()) {
            closeList();
            parts.push('<hr>');
            return;
          }

          const cleanInner = inner.replace(/__PAGE_BREAK__/g, '');

          // Header / Footer layout alignment: handle tabs, left-anchored logos + right text, and right-aligned page numbers
          if (isHeaderFooter && !inTableCell && cleanInner) {
            const hasRightFrame = Boolean(
              (pPr && getFirstChildByLocalName(pPr, 'framePr') && (getFirstChildByLocalName(pPr, 'framePr').getAttribute('w:xAlign') === 'right')) ||
              getElementsByLocalName(pNode, 'align').some((a) => (a.textContent || '').trim().toLowerCase() === 'right')
            );

            // Case A: Split on __HF_TAB__ (e.g. [Logo] + TAB + Form APC-R1/LS, or TAB + Page Number)
            if (cleanInner.includes('__HF_TAB__')) {
              const segs = cleanInner.split(/__HF_TAB__+/);
              const nonEmptySegs = segs.map((s) => s.trim()).filter(Boolean);
              const startsWithTab = segs[0].trim() === '';
              if (startsWithTab && nonEmptySegs.length === 1) {
                // Leading tab(s) push content (like page number or form code) to the right
                const tabsNode = pPr && getFirstChildByLocalName(pPr, 'tabs');
                const hasOnlyCenterTab = tabsNode &&
                  getDirectChildrenByLocalName(tabsNode, 'tab').every((t) => (t.getAttribute('w:val') || t.getAttribute('val')) === 'center');
                const alignDir = hasOnlyCenterTab && segs.length === 2 ? 'center' : 'right';
                const hfStyles = pStyles.filter((s) => !s.startsWith('text-align:'));
                hfStyles.push(`text-align:${alignDir}`);
                closeList();
                parts.push(`<${tag} style="${hfStyles.join(';')}">${nonEmptySegs[0]}</${tag}>`);
                return;
              } else if (nonEmptySegs.length >= 2) {
                const leftHtml = nonEmptySegs[0];
                const rightHtml = nonEmptySegs.slice(1).join(' ');
                closeList();
                parts.push(
                  `<table class="word-tbl word-hf-layout" style="width:100%;border-collapse:collapse;border:none">` +
                  `<tbody><tr>` +
                  `<td style="border:none;padding:0;text-align:left;vertical-align:middle"><p style="margin:0;text-align:left">${leftHtml}</p></td>` +
                  `<td style="border:none;padding:0;text-align:right;vertical-align:middle"><p style="margin:0;text-align:right">${rightHtml}</p></td>` +
                  `</tr></tbody></table>`
                );
                return;
              }
            }

            // Case B: Right-aligned header/footer paragraph containing an anchored/floating logo image + right text
            const hasAnchoredOrPictImg =
              cleanInner.includes('<img ') &&
              (getElementsByLocalName(pNode, 'anchor').length > 0 || getElementsByLocalName(pNode, 'pict').length > 0);
            if (hasAnchoredOrPictImg && mergedPPr.align === 'right') {
              const imgMatches = cleanInner.match(/<img\b[^>]*>/gi) || [];
              const textOnly = cleanInner.replace(/<img\b[^>]*>/gi, '').replace(/<span[^>]*>\s*<\/span>/gi, '').trim();
              if (imgMatches.length > 0 && textOnly) {
                closeList();
                parts.push(
                  `<table class="word-tbl word-hf-layout" style="width:100%;border-collapse:collapse;border:none">` +
                  `<tbody><tr>` +
                  `<td style="border:none;padding:0;text-align:left;vertical-align:middle"><p style="margin:0;text-align:left">${imgMatches.join(' ')}</p></td>` +
                  `<td style="border:none;padding:0;text-align:right;vertical-align:middle"><p style="margin:0;text-align:right">${textOnly}</p></td>` +
                  `</tr></tbody></table>`
                );
                return;
              }
            }

            // Case C: Page number in a right-aligned frame or anchor
            if (hasRightFrame && !mergedPPr.align) {
              pStyles.push('text-align:right');
            }
          }

          const finalInner = cleanInner.replace(/__HF_TAB__/g, '&emsp;');
          const styleAttr = pStyles.length ? ` style="${pStyles.join(';')}"` : '';

          if (isListItem) {
            const listKey = `${listTag}:${listStyleType}`;
            if (openListType !== listKey) {
              closeList();
              openListType = listKey;
              parts.push(`<${listTag} style="list-style-type:${listStyleType}">`);
            }
            parts.push(`<li${styleAttr}>${finalInner || '<br>'}</li>`);
          } else {
            closeList();
            parts.push(`<${tag}${styleAttr}>${finalInner || '<br>'}</${tag}>`);
          }

          if (!inTableCell && inner.includes('__PAGE_BREAK__')) {
            parts.push('<div class="doc-page-break" contenteditable="false">Page Break</div>');
          }
        }

        function renderTable(tblNode) {
          closeList();
          const tblPr = getFirstChildByLocalName(tblNode, 'tblPr');
          const tblStyleNode = tblPr && getFirstChildByLocalName(tblPr, 'tblStyle');
          const tblStyleId = tblStyleNode && (tblStyleNode.getAttribute('w:val') || tblStyleNode.getAttribute('val'));
          const inheritedTbl = getResolvedTableStyle(tblStyleId);
          const ownTblBorders = tblPr ? parseBordersObj(getFirstChildByLocalName(tblPr, 'tblBorders')) : {};
          const tblBorders = Object.assign({}, inheritedTbl.borders, ownTblBorders);
          const ownCellMar = tblPr ? parseCellMarObj(getFirstChildByLocalName(tblPr, 'tblCellMar')) : {};
          const tblCellMar = Object.assign({}, inheritedTbl.cellMar, ownCellMar);

          // Column widths from <w:tblGrid><w:gridCol w:w="..."/>
          const tblGrid = getFirstChildByLocalName(tblNode, 'tblGrid');
          const gridCols = tblGrid
            ? getDirectChildrenByLocalName(tblGrid, 'gridCol').map((gc) => parseInt(gc.getAttribute('w:w') || gc.getAttribute('w') || '0', 10))
            : [];
          const totalGridW = gridCols.reduce((sum, w) => sum + (w > 0 ? w : 0), 0);

          const rows = getDirectChildrenByLocalName(tblNode, 'tr');
          const rowCount = rows.length;

          // Build virtual cell grid to resolve <w:gridSpan> (colspan) and <w:vMerge> (rowspan)
          const parsedRows = [];
          const activeVMergeByCol = {};

          rows.forEach((trNode, rIdx) => {
            const trPr = getFirstChildByLocalName(trNode, 'trPr');
            let rowHeightPx = null;
            let rowHeightTwips = null;
            if (trPr) {
              const trH = getFirstChildByLocalName(trPr, 'trHeight');
              if (trH) {
                const hVal = parseInt(trH.getAttribute('w:val') || trH.getAttribute('val') || '0', 10);
                if (hVal > 0) {
                  rowHeightTwips = hVal;
                  rowHeightPx = Math.round(hVal / 15);
                }
              }
            }

            const cellEntries = [];
            let colIdx = 0;
            const tcNodes = getDirectChildrenByLocalName(trNode, 'tc');

            tcNodes.forEach((tcNode) => {
              const tcPr = getFirstChildByLocalName(tcNode, 'tcPr');
              let colspan = 1;
              let vMergeState = null; // 'restart' | 'continue' | null
              let bgColor = null;
              let vAlign = null;
              let tcWTwips = null;
              let tcBorders = {};

              if (tcPr) {
                const gs = getFirstChildByLocalName(tcPr, 'gridSpan');
                if (gs) {
                  const spanVal = parseInt(gs.getAttribute('w:val') || gs.getAttribute('val') || '1', 10);
                  if (spanVal > 1) colspan = spanVal;
                }
                const vm = getFirstChildByLocalName(tcPr, 'vMerge');
                if (vm) {
                  const vmVal = (vm.getAttribute('w:val') || vm.getAttribute('val') || '').toLowerCase();
                  vMergeState = vmVal === 'restart' ? 'restart' : 'continue';
                }
                const shd = getFirstChildByLocalName(tcPr, 'shd');
                if (shd) {
                  const fill = shd.getAttribute('w:fill') || shd.getAttribute('fill');
                  if (fill && fill.toLowerCase() !== 'auto' && /^[0-9a-fA-F]{6}$/.test(fill)) {
                    bgColor = '#' + fill;
                  }
                }
                const va = getFirstChildByLocalName(tcPr, 'vAlign');
                if (va) {
                  const vaVal = (va.getAttribute('w:val') || va.getAttribute('val') || '').toLowerCase();
                  if (vaVal === 'center') vAlign = 'middle';
                  else if (vaVal === 'bottom') vAlign = 'bottom';
                  else if (vaVal === 'top') vAlign = 'top';
                }
                const tcW = getFirstChildByLocalName(tcPr, 'tcW');
                if (tcW) {
                  const wType = (tcW.getAttribute('w:type') || tcW.getAttribute('type') || 'dxa').toLowerCase();
                  const wVal = parseInt(tcW.getAttribute('w:w') || tcW.getAttribute('w') || '0', 10);
                  if (wType === 'dxa' && wVal > 0) tcWTwips = wVal;
                }
                tcBorders = parseBordersObj(getFirstChildByLocalName(tcPr, 'tcBorders'));
              }

              if (vMergeState === 'continue' && activeVMergeByCol[colIdx]) {
                const origin = activeVMergeByCol[colIdx];
                origin.rowspan += 1;
                origin.endRowIdx = rIdx;
                // In OOXML, a vertically merged cell's bottom border comes from its last continuation cell
                if (tcBorders.bottom !== undefined) {
                  origin.tcBorders.bottom = tcBorders.bottom;
                }
                colIdx += colspan;
                return;
              }

              const entry = {
                tcNode,
                rIdx,
                endRowIdx: rIdx,
                colIdx,
                colspan,
                rowspan: 1,
                bgColor,
                vAlign,
                tcWTwips,
                tcBorders
              };

              if (vMergeState === 'restart') {
                for (let c = colIdx; c < colIdx + colspan; c++) {
                  activeVMergeByCol[c] = entry;
                }
              } else {
                for (let c = colIdx; c < colIdx + colspan; c++) {
                  delete activeVMergeByCol[c];
                }
              }

              cellEntries.push(entry);
              colIdx += colspan;
            });

            parsedRows.push({ rowHeightPx, rowHeightTwips, cells: cellEntries, totalCols: colIdx });
          });

          const maxCols = Math.max(gridCols.length, ...parsedRows.map((r) => r.totalCols), 1);

          let colgroupHtml = '';
          if (totalGridW > 0 && gridCols.length > 0) {
            colgroupHtml = '<colgroup>' +
              gridCols.map((w) => `<col style="width:${((w / totalGridW) * 100).toFixed(2)}%">`).join('') +
              '</colgroup>';
          }

          const tblStyles = ['width:100%', 'border-collapse:collapse'];
          if (colgroupHtml) tblStyles.push('table-layout:fixed');
          if (tblBorders.top) tblStyles.push(`border-top:${tblBorders.top}`);
          if (tblBorders.bottom) tblStyles.push(`border-bottom:${tblBorders.bottom}`);
          if (tblBorders.left) tblStyles.push(`border-left:${tblBorders.left}`);
          if (tblBorders.right) tblStyles.push(`border-right:${tblBorders.right}`);

          let tblHtml = `<table class="word-tbl" style="${tblStyles.join(';')}">${colgroupHtml}<tbody>`;

          parsedRows.forEach((row) => {
            const trAttrs = [];
            if (row.rowHeightPx) trAttrs.push(`style="height:${row.rowHeightPx}px"`);
            if (row.rowHeightTwips) trAttrs.push(`data-tr-height="${row.rowHeightTwips}"`);
            const trAttrStr = trAttrs.length ? ' ' + trAttrs.join(' ') : '';
            tblHtml += `<tr${trAttrStr}>`;

            row.cells.forEach((cell) => {
              const cellStyles = [];
              if (cell.bgColor) cellStyles.push(`background-color:${cell.bgColor}`);
              if (cell.vAlign) cellStyles.push(`vertical-align:${cell.vAlign}`);

              if (Object.keys(tblCellMar).length > 0) {
                const pT = tblCellMar.top !== undefined ? tblCellMar.top : 3;
                const pR = tblCellMar.right !== undefined ? tblCellMar.right : 6;
                const pB = tblCellMar.bottom !== undefined ? tblCellMar.bottom : 3;
                const pL = tblCellMar.left !== undefined ? tblCellMar.left : 6;
                cellStyles.push(`padding:${pT}px ${pR}px ${pB}px ${pL}px`);
              }

              // Resolve per-side borders: tcBorders override tblBorders (outer vs inside)
              const bTop = cell.tcBorders.top !== undefined
                ? cell.tcBorders.top
                : (cell.rIdx === 0 ? tblBorders.top : tblBorders.insideH);
              const bBottom = cell.tcBorders.bottom !== undefined
                ? cell.tcBorders.bottom
                : (cell.endRowIdx === rowCount - 1 ? tblBorders.bottom : tblBorders.insideH);
              const bLeft = cell.tcBorders.left !== undefined
                ? cell.tcBorders.left
                : (cell.colIdx === 0 ? tblBorders.left : tblBorders.insideV);
              const bRight = cell.tcBorders.right !== undefined
                ? cell.tcBorders.right
                : (cell.colIdx + cell.colspan >= maxCols ? tblBorders.right : tblBorders.insideV);

              if (bTop !== undefined) cellStyles.push(`border-top:${bTop}`);
              if (bBottom !== undefined) cellStyles.push(`border-bottom:${bBottom}`);
              if (bLeft !== undefined) cellStyles.push(`border-left:${bLeft}`);
              if (bRight !== undefined) cellStyles.push(`border-right:${bRight}`);

              const attrs = [];
              if (cell.colspan > 1) attrs.push(`colspan="${cell.colspan}"`);
              if (cell.rowspan > 1) attrs.push(`rowspan="${cell.rowspan}"`);
              if (cell.tcWTwips) attrs.push(`data-tc-w="${cell.tcWTwips}"`);
              if (cellStyles.length) attrs.push(`style="${cellStyles.join(';')}"`);
              const attrStr = attrs.length ? ' ' + attrs.join(' ') : '';

              const cellHtml = renderBlocks(cell.tcNode, true);
              tblHtml += `<td${attrStr}>${cellHtml || '<p><br></p>'}</td>`;
            });

            tblHtml += '</tr>';
          });

          tblHtml += '</tbody></table>';
          parts.push(tblHtml);
        }

        for (let i = 0; i < container.childNodes.length; i++) {
          const node = container.childNodes[i];
          if (node.localName === 'p') {
            renderParagraph(node);
          } else if (node.localName === 'tbl') {
            renderTable(node);
          } else if (node.localName === 'sdt') {
            const sdtContent = getFirstChildByLocalName(node, 'sdtContent');
            if (sdtContent) parts.push(renderBlocks(sdtContent, inTableCell));
          }
        }
        closeList();
        return parts.join('');
      }

      return { renderBlocks };
    }

    // 6. Parse section layout (<w:sectPr>) + Rich Header / Footer + docDefaults typography
    const normalResolved = getResolvedStyle(defaultParaStyleId);
    const layout = await extractSectionLayout(body, relsMap, zip, xmlParser, loadPartRelsAndMedia, createRenderer, normalResolved);

    const docRenderer = createRenderer(mediaMap, relsMap, true);
    const bodyHtml = docRenderer.renderBlocks(body, false);

    // Trim captured quotes
    commentsList.forEach((c) => {
      c.quote = (c.quote || '').trim().slice(0, 140);
    });

    return {
      html: bodyHtml || '<p></p>',
      comments: commentsList,
      format: '.docx',
      notice: null,
      layout
    };
  }

  /**
   * Extract Word section layout (page size, orientation, margins, columns, rich header & footer)
   */
  async function extractSectionLayout(body, relsMap, zip, xmlParser, loadPartRelsAndMedia, createRenderer, normalResolved) {
    const defLine = normalResolved && normalResolved.pPr && normalResolved.pPr.lineHeightCss
      ? parseFloat(normalResolved.pPr.lineHeightCss)
      : 1.0;
    const layout = {
      pageSize: 'letter',
      pageSizeTwips: null,
      orientation: 'portrait',
      margins: 'normal',
      marginsTwips: null,
      columns: 1,
      lineSpacing: !isNaN(defLine) && defLine > 0 ? defLine : 1.0,
      spaceBefore: (normalResolved && normalResolved.pPr && normalResolved.pPr.spaceBeforePt) || 0,
      spaceAfter: (normalResolved && normalResolved.pPr && normalResolved.pPr.spaceAfterPt !== undefined) ? normalResolved.pPr.spaceAfterPt : 0,
      defaultFont: (normalResolved && normalResolved.rPr && normalResolved.rPr.fontFamily) || 'Calibri',
      defaultFontSizePt: (normalResolved && normalResolved.rPr && normalResolved.rPr.sizePt) || 11,
      headerText: '',
      footerText: '',
      headerHtml: '',
      footerHtml: ''
    };

    const allSectPrs = getElementsByLocalName(body, 'sectPr');
    const sectPr = getFirstChildByLocalName(body, 'sectPr') || allSectPrs[0];
    if (sectPr) {
      const pgSz = getFirstChildByLocalName(sectPr, 'pgSz');
      if (pgSz) {
        const w = parseInt(pgSz.getAttribute('w:w') || '12240', 10);
        const h = parseInt(pgSz.getAttribute('w:h') || '15840', 10);
        const orient = pgSz.getAttribute('w:orient');
        layout.orientation = orient === 'landscape' || w > h ? 'landscape' : 'portrait';
        layout.pageSizeTwips = { w, h };
        const shortSide = Math.min(w, h);
        const longSide = Math.max(w, h);
        if (Math.abs(longSide - 20160) < 600) layout.pageSize = 'legal';
        else if (Math.abs(shortSide - 8391) < 350 && Math.abs(longSide - 11906) < 400) layout.pageSize = 'a5';
        else if (Math.abs(shortSide - 9979) < 350 && Math.abs(longSide - 14175) < 400) layout.pageSize = 'b5';
        else if (Math.abs(shortSide - 10440) < 400) layout.pageSize = 'executive';
        else if (Math.abs(shortSide - 11906) < 250 && Math.abs(longSide - 16838) < 350) layout.pageSize = 'a4';
        else layout.pageSize = 'letter';
      }

      const pgMar = getFirstChildByLocalName(sectPr, 'pgMar');
      if (pgMar) {
        const top = parseInt(pgMar.getAttribute('w:top') || '1440', 10);
        const right = parseInt(pgMar.getAttribute('w:right') || '1440', 10);
        const bottom = parseInt(pgMar.getAttribute('w:bottom') || '1440', 10);
        const left = parseInt(pgMar.getAttribute('w:left') || '1440', 10);
        const header = parseInt(pgMar.getAttribute('w:header') || '720', 10);
        const footer = parseInt(pgMar.getAttribute('w:footer') || '720', 10);
        layout.marginsTwips = { top, right, bottom, left, header, footer };
        const near = (a, b) => Math.abs(a - b) <= 35;
        if (near(top, 1440) && near(bottom, 1440) && near(left, 1440) && near(right, 1440)) layout.margins = 'normal';
        else if (near(top, 720) && near(bottom, 720) && near(left, 720) && near(right, 720)) layout.margins = 'narrow';
        else if (near(top, 1440) && near(bottom, 1440) && near(left, 1080) && near(right, 1080)) layout.margins = 'moderate';
        else if (near(top, 1440) && near(bottom, 1440) && near(left, 2880) && near(right, 2880)) layout.margins = 'wide';
        else layout.margins = 'custom';
      }

      const cols = getFirstChildByLocalName(sectPr, 'cols');
      if (cols) {
        const num = parseInt(cols.getAttribute('w:num') || '1', 10);
        if (num === 2 || num === 3) layout.columns = num;
      }
    }

    async function renderPartFile(partPath) {
      const partFile = zip.file(partPath);
      if (!partFile) return null;
      const partXml = xmlParser.parseFromString(await partFile.async('text'), 'application/xml');
      const rootEl = partXml.documentElement;
      const plainText = getElementsByLocalName(partXml, 't').map((t) => t.textContent || '').join('').trim();
      const hasImages = getElementsByLocalName(partXml, 'blip').length > 0 || getElementsByLocalName(partXml, 'imagedata').length > 0;
      if (!plainText && !hasImages) return null;

      const partAssets = await loadPartRelsAndMedia(partPath);
      const partRenderer = createRenderer(partAssets.mediaMap, partAssets.relsMap, false, true);
      const richHtml = partRenderer.renderBlocks(rootEl, false);
      return { text: plainText, html: richHtml };
    }

    async function extractHeaderOrFooter(refLocalName, fallbackPrefix) {
      const candidatePaths = [];

      // Collect references across ALL sectPr nodes (handles multi-section docs)
      allSectPrs.forEach((sp) => {
        const hasTitlePg = Boolean(getFirstChildByLocalName(sp, 'titlePg'));
        const refs = getDirectChildrenByLocalName(sp, refLocalName);
        const order = hasTitlePg ? ['first', 'default', 'even'] : ['default', 'first', 'even'];
        refs.sort((a, b) => {
          const ta = (a.getAttribute('w:type') || a.getAttribute('type') || 'default').toLowerCase();
          const tb = (b.getAttribute('w:type') || b.getAttribute('type') || 'default').toLowerCase();
          return (order.indexOf(ta) === -1 ? 99 : order.indexOf(ta)) - (order.indexOf(tb) === -1 ? 99 : order.indexOf(tb));
        });
        refs.forEach((ref) => {
          const rId =
            ref.getAttribute('r:id') ||
            ref.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
          if (rId && relsMap[rId]) {
            const target = relsMap[rId].target;
            const p = target.startsWith('/') ? target.slice(1) : 'word/' + target.replace(/^\.\//, '');
            if (!candidatePaths.includes(p)) candidatePaths.push(p);
          }
        });
      });

      // Fallback: scan any word/header*.xml or word/footer*.xml directly in the archive
      Object.keys(zip.files)
        .filter((name) => new RegExp(`^word/${fallbackPrefix}\\d*\\.xml$`, 'i').test(name))
        .sort()
        .forEach((name) => {
          if (!candidatePaths.includes(name)) candidatePaths.push(name);
        });

      for (const path of candidatePaths) {
        const res = await renderPartFile(path);
        if (res) return res;
      }
      return { text: '', html: '' };
    }

    const hdr = await extractHeaderOrFooter('headerReference', 'header');
    layout.headerText = hdr.text;
    layout.headerHtml = hdr.html;

    const ftr = await extractHeaderOrFooter('footerReference', 'footer');
    layout.footerText = ftr.text;
    layout.footerHtml = ftr.html;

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
