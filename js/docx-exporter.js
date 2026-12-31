/**
 * WordLite Document Exporter (Strict Microsoft Word OOXML Compatible)
 * Exports the edited HTML document + page layout + headers/footers + comments to:
 *  - .docx (Standards-compliant OOXML verified for Microsoft Word 2013-365 without distortion)
 *  - .doc  (Word-compatible HTML .doc with page setup & comments appendix)
 *  - .html (Standalone styled HTML with comments)
 */
(function (global) {
  'use strict';

  // OOXML Page Sizes in twips (1 inch = 1440 twips)
  const PAGE_SIZES_TWIPS = {
    letter:    { w: 12240, h: 15840 }, // 8.5" x 11"
    a4:        { w: 11906, h: 16838 }, // 210mm x 297mm
    legal:     { w: 12240, h: 20160 }, // 8.5" x 14"
    executive: { w: 10440, h: 15120 }  // 7.25" x 10.5"
  };

  // OOXML Margin Presets in twips
  const MARGIN_PRESETS_TWIPS = {
    normal:   { top: 1440, right: 1440, bottom: 1440, left: 1440 },
    narrow:   { top: 720,  right: 720,  bottom: 720,  left: 720  },
    moderate: { top: 1440, right: 1080, bottom: 1440, left: 1080 },
    wide:     { top: 1440, right: 2880, bottom: 1440, left: 2880 }
  };

  function xmlEscape(str) {
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  function sanitizeFilename(name) {
    return (name || 'Untitled Document')
      .replace(/[\\/:*?"<>|]+/g, '')
      .trim() || 'Untitled Document';
  }

  function triggerDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => {
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }, 200);
  }

  function cssColorToHex(colorStr) {
    if (!colorStr || colorStr === 'transparent' || colorStr === 'inherit') return null;
    const hexMatch = colorStr.trim().match(/^#([0-9a-f]{3}|[0-9a-f]{6})$/i);
    if (hexMatch) {
      let h = hexMatch[1];
      if (h.length === 3) h = h[0] + h[0] + h[1] + h[1] + h[2] + h[2];
      return h.toUpperCase();
    }
    const rgbMatch = colorStr.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
    if (rgbMatch) {
      const r = parseInt(rgbMatch[1], 10).toString(16).padStart(2, '0');
      const g = parseInt(rgbMatch[2], 10).toString(16).padStart(2, '0');
      const b = parseInt(rgbMatch[3], 10).toString(16).padStart(2, '0');
      return (r + g + b).toUpperCase();
    }
    return null;
  }

  function cssFontSizeToHalfPoints(sizeStr) {
    if (!sizeStr) return null;
    const ptMatch = sizeStr.match(/([\d.]+)\s*pt/i);
    if (ptMatch) return Math.round(parseFloat(ptMatch[1]) * 2);
    const pxMatch = sizeStr.match(/([\d.]+)\s*px/i);
    if (pxMatch) return Math.round(parseFloat(pxMatch[1]) * 0.75 * 2);
    return null;
  }

  function resolveLayoutTwips(layout) {
    const cfg = Object.assign({
      pageSize: 'letter',
      orientation: 'portrait',
      margins: 'normal',
      columns: 1,
      lineSpacing: 1.15,
      spaceBefore: 0,
      spaceAfter: 8,
      headerText: '',
      footerText: ''
    }, layout || {});

    const baseSize = PAGE_SIZES_TWIPS[cfg.pageSize] || PAGE_SIZES_TWIPS.letter;
    const isLandscape = cfg.orientation === 'landscape';
    const pageW = isLandscape ? baseSize.h : baseSize.w;
    const pageH = isLandscape ? baseSize.w : baseSize.h;
    const mar = MARGIN_PRESETS_TWIPS[cfg.margins] || MARGIN_PRESETS_TWIPS.normal;
    const contentW = Math.max(2880, pageW - mar.left - mar.right);

    return { cfg, pageW, pageH, isLandscape, mar, contentW };
  }

  /**
   * Export editor content + layout + comments as a valid OOXML .docx file
   */
  async function exportToDocx(editorEl, comments, title, layout) {
    if (typeof JSZip === 'undefined') {
      throw new Error('JSZip is not loaded. Cannot generate .docx file.');
    }

    const { cfg, pageW, pageH, isLandscape, mar, contentW } = resolveLayoutTwips(layout);
    const maxImgWidthEmu = contentW * 635; // 1 twip = 635 EMUs

    const zip = new JSZip();
    const images = [];
    const hyperlinks = [];
    // Reserve rId1=styles, rId2=numbering, rId3=settings, rId4=comments, rId5=header, rId6=footer
    let nextRelId = 7;

    const commentIdMap = new Map();
    const anchoredCommentIds = new Set();
    (comments || []).forEach((c, idx) => {
      commentIdMap.set(c.id, idx);
    });

    function registerImage(src, el) {
      const dataMatch = src && src.match(/^data:image\/(png|jpeg|jpg|gif|webp);base64,(.+)$/i);
      if (!dataMatch) return null;
      const ext = dataMatch[1].toLowerCase() === 'jpeg' ? 'jpg' : dataMatch[1].toLowerCase();
      const base64 = dataMatch[2];
      const rId = 'rId' + nextRelId++;
      const filename = `image${images.length + 1}.${ext}`;

      const natW = el.naturalWidth || el.width || 400;
      const natH = el.naturalHeight || el.height || 260;
      const aspect = natW > 0 ? natH / natW : 0.65;

      let widthEmu = Math.round(natW * 9525);
      if (widthEmu > maxImgWidthEmu) {
        widthEmu = maxImgWidthEmu;
      }
      const heightEmu = Math.max(95250, Math.round(widthEmu * aspect));

      const img = { rId, filename, ext, base64, widthEmu, heightEmu };
      images.push(img);
      return img;
    }

    function registerHyperlink(url) {
      const rId = 'rId' + nextRelId++;
      hyperlinks.push({ rId, url });
      return rId;
    }

    /**
     * Build <w:rPr> strictly following OOXML EG_RPrBase child sequence:
     * rFonts -> b -> i -> strike -> color -> sz -> szCs -> u -> shd
     */
    function buildRunProps(fmt) {
      const parts = [];
      if (fmt.fontFamily) {
        const cleanFont = fmt.fontFamily.split(',')[0].replace(/['"]/g, '').trim();
        if (cleanFont) {
          parts.push(`<w:rFonts w:ascii="${xmlEscape(cleanFont)}" w:hAnsi="${xmlEscape(cleanFont)}" w:cs="${xmlEscape(cleanFont)}"/>`);
        }
      }
      if (fmt.bold) parts.push('<w:b/><w:bCs/>');
      if (fmt.italic) parts.push('<w:i/><w:iCs/>');
      if (fmt.strike) parts.push('<w:strike/>');
      if (fmt.color) parts.push(`<w:color w:val="${fmt.color}"/>`);
      if (fmt.sizeHalfPts) {
        parts.push(`<w:sz w:val="${fmt.sizeHalfPts}"/><w:szCs w:val="${fmt.sizeHalfPts}"/>`);
      }
      if (fmt.underline) parts.push('<w:u w:val="single"/>');
      if (fmt.bgColor && fmt.bgColor !== 'FFFFFF') {
        parts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${fmt.bgColor}"/>`);
      }
      if (fmt.vertAlign === 'superscript' || fmt.vertAlign === 'subscript') {
        parts.push(`<w:vertAlign w:val="${fmt.vertAlign}"/>`);
      }
      return parts.length ? `<w:rPr>${parts.join('')}</w:rPr>` : '';
    }

    function buildDrawingXml(img) {
      const docPrId = images.indexOf(img) + 1;
      return `<w:r><w:drawing>` +
        `<wp:inline distT="0" distB="0" distL="0" distR="0">` +
        `<wp:extent cx="${img.widthEmu}" cy="${img.heightEmu}"/>` +
        `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
        `<wp:docPr id="${docPrId}" name="Picture ${docPrId}"/>` +
        `<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
        `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
        `<pic:pic>` +
        `<pic:nvPicPr><pic:cNvPr id="${docPrId}" name="${img.filename}"/><pic:cNvPicPr/></pic:nvPicPr>` +
        `<pic:blipFill><a:blip r:embed="${img.rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
        `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${img.widthEmu}" cy="${img.heightEmu}"/></a:xfrm>` +
        `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
        `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
    }

    function serializeInlineNodes(node, fmt) {
      let xml = '';
      node.childNodes.forEach((child) => {
        if (child.nodeType === Node.TEXT_NODE) {
          const text = child.nodeValue.replace(/\u200B/g, '');
          if (text) {
            const rPr = buildRunProps(fmt);
            xml += `<w:r>${rPr}<w:t xml:space="preserve">${xmlEscape(text)}</w:t></w:r>`;
          }
          return;
        }
        if (child.nodeType !== Node.ELEMENT_NODE) return;

        const tag = child.tagName.toUpperCase();
        if (tag === 'BR') {
          xml += '<w:r><w:br/></w:r>';
          return;
        }
        if (tag === 'IMG') {
          const img = registerImage(child.getAttribute('src'), child);
          if (img) xml += buildDrawingXml(img);
          return;
        }

        const nextFmt = { ...fmt };
        if (tag === 'STRONG' || tag === 'B') nextFmt.bold = true;
        if (tag === 'EM' || tag === 'I') nextFmt.italic = true;
        if (tag === 'U') nextFmt.underline = true;
        if (tag === 'S' || tag === 'STRIKE' || tag === 'DEL') nextFmt.strike = true;
        if (tag === 'SUP') nextFmt.vertAlign = 'superscript';
        if (tag === 'SUB') nextFmt.vertAlign = 'subscript';

        const st = child.style;
        if (st) {
          if (st.fontWeight === 'bold' || parseInt(st.fontWeight, 10) >= 600) nextFmt.bold = true;
          if (st.fontStyle === 'italic') nextFmt.italic = true;
          if (st.textDecoration && st.textDecoration.includes('underline')) nextFmt.underline = true;
          if (st.textDecoration && st.textDecoration.includes('line-through')) nextFmt.strike = true;
          if (st.fontFamily) nextFmt.fontFamily = st.fontFamily;
          if (st.fontSize) {
            const hp = cssFontSizeToHalfPoints(st.fontSize);
            if (hp) nextFmt.sizeHalfPts = hp;
          }
          if (st.color) {
            const hex = cssColorToHex(st.color);
            if (hex) nextFmt.color = hex;
          }
          if (st.backgroundColor && !child.classList.contains('doc-comment-anchor')) {
            const bgHex = cssColorToHex(st.backgroundColor);
            if (bgHex) nextFmt.bgColor = bgHex;
          }
        }
        if (tag === 'FONT') {
          if (child.getAttribute('face')) nextFmt.fontFamily = child.getAttribute('face');
          if (child.getAttribute('color')) {
            const hex = cssColorToHex(child.getAttribute('color'));
            if (hex) nextFmt.color = hex;
          }
          const fSize = parseInt(child.getAttribute('size') || '', 10);
          const sizeMap = { 1: 16, 2: 20, 3: 24, 4: 28, 5: 36, 6: 48, 7: 72 };
          if (sizeMap[fSize]) nextFmt.sizeHalfPts = sizeMap[fSize];
        }

        if (child.classList.contains('doc-comment-anchor')) {
          const cidStr = child.getAttribute('data-comment-id');
          if (cidStr && commentIdMap.has(cidStr)) {
            const numId = commentIdMap.get(cidStr);
            anchoredCommentIds.add(cidStr);
            xml += `<w:commentRangeStart w:id="${numId}"/>`;
            xml += serializeInlineNodes(child, nextFmt);
            xml += `<w:commentRangeEnd w:id="${numId}"/>`;
            xml += `<w:r><w:commentReference w:id="${numId}"/></w:r>`;
            return;
          }
        }

        if (tag === 'A' && child.getAttribute('href')) {
          const rId = registerHyperlink(child.getAttribute('href'));
          const linkFmt = { ...nextFmt, color: nextFmt.color || '2563EB', underline: true };
          xml += `<w:hyperlink r:id="${rId}">${serializeInlineNodes(child, linkFmt)}</w:hyperlink>`;
          return;
        }

        xml += serializeInlineNodes(child, nextFmt);
      });
      return xml;
    }

    /**
     * Build <w:p> strictly following OOXML CT_PPr child sequence:
     * pStyle -> numPr -> pBdr -> shd -> spacing -> ind -> jc
     */
    function buildParagraphXml(el, extraOpts) {
      const opts = extraOpts || {};
      const pPrParts = [];

      if (opts.styleId) {
        pPrParts.push(`<w:pStyle w:val="${opts.styleId}"/>`);
      }
      if (opts.listNumId) {
        pPrParts.push(`<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${opts.listNumId}"/></w:numPr>`);
      }
      if (opts.isQuote) {
        pPrParts.push('<w:pBdr><w:left w:val="single" w:sz="18" w:space="10" w:color="2563EB"/></w:pBdr>');
        pPrParts.push('<w:shd w:val="clear" w:color="auto" w:fill="F8FAFC"/>');
      }

      // Paragraph & line spacing (240 = single spacing, 20 twips = 1pt)
      const beforeTwips = opts.spaceBeforeTwips !== undefined ? opts.spaceBeforeTwips : Math.round((cfg.spaceBefore || 0) * 20);
      const afterTwips = opts.spaceAfterTwips !== undefined ? opts.spaceAfterTwips : Math.round((cfg.spaceAfter !== undefined ? cfg.spaceAfter : 8) * 20);
      const lineVal = Math.round((cfg.lineSpacing || 1.15) * 240);
      pPrParts.push(`<w:spacing w:before="${beforeTwips}" w:after="${afterTwips}" w:line="${lineVal}" w:lineRule="auto"/>`);

      if (opts.isQuote) {
        pPrParts.push('<w:ind w:left="540" w:right="360"/>');
      } else if (el.style && (el.style.marginLeft || el.style.paddingLeft)) {
        const px = parseFloat(el.style.marginLeft || el.style.paddingLeft);
        if (!isNaN(px) && px > 0) {
          pPrParts.push(`<w:ind w:left="${Math.round(px * 15)}"/>`);
        }
      }

      const align = el.style && el.style.textAlign;
      if (align === 'center') pPrParts.push('<w:jc w:val="center"/>');
      else if (align === 'right') pPrParts.push('<w:jc w:val="right"/>');
      else if (align === 'justify') pPrParts.push('<w:jc w:val="both"/>');

      const baseFmt = {};
      if (opts.defaultSizeHalfPts) baseFmt.sizeHalfPts = opts.defaultSizeHalfPts;
      if (opts.defaultBold) baseFmt.bold = true;
      if (opts.defaultItalic) baseFmt.italic = true;
      if (opts.defaultColor) baseFmt.color = opts.defaultColor;

      const pPr = pPrParts.length ? `<w:pPr>${pPrParts.join('')}</w:pPr>` : '';
      const runs = serializeInlineNodes(el, baseFmt);
      return `<w:p>${pPr}${runs}</w:p>`;
    }

    /**
     * Build Word-compatible <w:tbl> with explicit <w:tblGrid>, <w:tcW>,
     * <w:gridSpan> (colspan), <w:vMerge> (rowspan), <w:trHeight>, and cell shading.
     */
    function buildTableXml(tblEl) {
      const rows = Array.from(tblEl.querySelectorAll(':scope > tbody > tr, :scope > tr'));
      const colEls = Array.from(tblEl.querySelectorAll(':scope > colgroup > col'));

      // Calculate total grid columns accounting for colspan/rowspan
      const occupied = [];
      let maxCols = colEls.length || 1;
      rows.forEach((tr, rIdx) => {
        if (!occupied[rIdx]) occupied[rIdx] = [];
        let cIdx = 0;
        Array.from(tr.children).forEach((cell) => {
          while (occupied[rIdx][cIdx]) cIdx++;
          const cs = Math.max(1, parseInt(cell.getAttribute('colspan') || '1', 10));
          const rs = Math.max(1, parseInt(cell.getAttribute('rowspan') || '1', 10));
          for (let r = 0; r < rs; r++) {
            if (!occupied[rIdx + r]) occupied[rIdx + r] = [];
            for (let c = 0; c < cs; c++) {
              occupied[rIdx + r][cIdx + c] = { cell, isOrigin: r === 0 && c === 0, cs, rs };
            }
          }
          cIdx += cs;
        });
        maxCols = Math.max(maxCols, occupied[rIdx].length);
      });

      // Compute column widths in twips from <colgroup> percentages if available
      const colWidths = [];
      if (colEls.length === maxCols) {
        const pcts = colEls.map((col) => parseFloat(col.style.width) || 0);
        const sumPct = pcts.reduce((a, b) => a + b, 0);
        if (sumPct > 0) {
          pcts.forEach((p) => colWidths.push(Math.max(360, Math.round((p / sumPct) * contentW))));
        }
      }
      if (colWidths.length !== maxCols) {
        const evenW = Math.floor(contentW / maxCols);
        for (let c = 0; c < maxCols; c++) colWidths.push(evenW);
      }

      let tblGrid = '<w:tblGrid>';
      colWidths.forEach((w) => { tblGrid += `<w:gridCol w:w="${w}"/>`; });
      tblGrid += '</w:tblGrid>';

      let xml =
        `<w:tbl><w:tblPr>` +
        `<w:tblW w:w="${contentW}" w:type="dxa"/>` +
        `<w:tblBorders>` +
        `<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>` +
        `<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>` +
        `<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>` +
        `<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>` +
        `<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>` +
        `<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>` +
        `</w:tblBorders>` +
        `<w:tblLayout w:type="fixed"/>` +
        `<w:tblCellMar><w:top w:w="90" w:type="dxa"/><w:left w:w="120" w:type="dxa"/><w:bottom w:w="90" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar>` +
        `</w:tblPr>${tblGrid}`;

      rows.forEach((tr, rIdx) => {
        let trPr = '';
        if (tr.style && tr.style.height) {
          const hPx = parseFloat(tr.style.height);
          if (!isNaN(hPx) && hPx > 0) {
            trPr = `<w:trPr><w:trHeight w:val="${Math.round(hPx * 15)}" w:hRule="atLeast"/></w:trPr>`;
          }
        }
        xml += `<w:tr>${trPr}`;

        let cIdx = 0;
        while (cIdx < maxCols) {
          const slot = occupied[rIdx] && occupied[rIdx][cIdx];
          if (!slot) {
            xml += `<w:tc><w:tcPr><w:tcW w:w="${colWidths[cIdx]}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`;
            cIdx += 1;
            continue;
          }
          const spanW = colWidths.slice(cIdx, cIdx + slot.cs).reduce((a, b) => a + b, 0);
          if (!slot.isOrigin) {
            // Vertical merge continuation cell
            const gsXml = slot.cs > 1 ? `<w:gridSpan w:val="${slot.cs}"/>` : '';
            xml += `<w:tc><w:tcPr><w:tcW w:w="${spanW}" w:type="dxa"/>${gsXml}<w:vMerge/></w:tcPr><w:p/></w:tc>`;
            cIdx += slot.cs;
            continue;
          }

          const cell = slot.cell;
          const isHeader = cell.tagName.toUpperCase() === 'TH';
          let tcPr = `<w:tcW w:w="${spanW}" w:type="dxa"/>`;
          if (slot.cs > 1) tcPr += `<w:gridSpan w:val="${slot.cs}"/>`;
          if (slot.rs > 1) tcPr += '<w:vMerge w:val="restart"/>';

          const bgHex = cell.style && cell.style.backgroundColor ? cssColorToHex(cell.style.backgroundColor) : null;
          if (bgHex) tcPr += `<w:shd w:val="clear" w:color="auto" w:fill="${bgHex}"/>`;
          else if (isHeader) tcPr += '<w:shd w:val="clear" w:color="auto" w:fill="F1F5F9"/>';

          if (cell.style && cell.style.verticalAlign) {
            const va = cell.style.verticalAlign;
            if (va === 'middle') tcPr += '<w:vAlign w:val="center"/>';
            else if (va === 'bottom') tcPr += '<w:vAlign w:val="bottom"/>';
            else if (va === 'top') tcPr += '<w:vAlign w:val="top"/>';
          }

          xml += `<w:tc><w:tcPr>${tcPr}</w:tcPr>`;
          const cellBlocks = Array.from(cell.children).filter((c) => /^(P|DIV|H[1-4])$/i.test(c.tagName));
          if (cellBlocks.length > 0) {
            cellBlocks.forEach((b) => {
              xml += buildParagraphXml(b, { defaultBold: isHeader, spaceBeforeTwips: 0, spaceAfterTwips: 60 });
            });
          } else {
            xml += buildParagraphXml(cell, { defaultBold: isHeader, spaceBeforeTwips: 0, spaceAfterTwips: 60 });
          }
          xml += '</w:tc>';
          cIdx += slot.cs;
        }
        xml += '</w:tr>';
      });

      xml += '</w:tbl>';
      return xml;
    }

    function serializeBlocks(container) {
      let bodyXml = '';
      container.childNodes.forEach((node) => {
        if (node.nodeType === Node.TEXT_NODE) {
          const txt = node.nodeValue.trim();
          if (txt) {
            bodyXml += `<w:p><w:r><w:t xml:space="preserve">${xmlEscape(txt)}</w:t></w:r></w:p>`;
          }
          return;
        }
        if (node.nodeType !== Node.ELEMENT_NODE) return;

        if (node.classList && node.classList.contains('doc-page-break')) {
          bodyXml += '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
          return;
        }

        const tag = node.tagName.toUpperCase();
        if (tag === 'HR') {
          bodyXml += '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="CBD5E1"/></w:pBdr></w:pPr></w:p>';
        } else if (tag === 'H1') {
          bodyXml += buildParagraphXml(node, { styleId: 'Heading1', defaultBold: true, defaultSizeHalfPts: 40, spaceBeforeTwips: 240, spaceAfterTwips: 120 });
        } else if (tag === 'H2') {
          bodyXml += buildParagraphXml(node, { styleId: 'Heading2', defaultBold: true, defaultSizeHalfPts: 32, spaceBeforeTwips: 200, spaceAfterTwips: 100 });
        } else if (tag === 'H3') {
          bodyXml += buildParagraphXml(node, { styleId: 'Heading3', defaultBold: true, defaultSizeHalfPts: 26, spaceBeforeTwips: 160, spaceAfterTwips: 80 });
        } else if (tag === 'H4') {
          bodyXml += buildParagraphXml(node, { styleId: 'Heading4', defaultBold: true, defaultSizeHalfPts: 22, spaceBeforeTwips: 120, spaceAfterTwips: 60 });
        } else if (tag === 'BLOCKQUOTE') {
          bodyXml += buildParagraphXml(node, { styleId: 'Quote', isQuote: true, defaultItalic: true, defaultColor: '334155', spaceBeforeTwips: 120, spaceAfterTwips: 120 });
        } else if (tag === 'UL') {
          Array.from(node.children).forEach((li) => {
            if (li.tagName.toUpperCase() === 'LI') {
              bodyXml += buildParagraphXml(li, { listNumId: 1, spaceBeforeTwips: 0, spaceAfterTwips: 80 });
            }
          });
        } else if (tag === 'OL') {
          Array.from(node.children).forEach((li) => {
            if (li.tagName.toUpperCase() === 'LI') {
              bodyXml += buildParagraphXml(li, { listNumId: 2, spaceBeforeTwips: 0, spaceAfterTwips: 80 });
            }
          });
        } else if (tag === 'TABLE') {
          bodyXml += buildTableXml(node);
        } else if (tag === 'DIV' || tag === 'SECTION' || tag === 'ARTICLE') {
          const hasBlockChildren = Array.from(node.children).some((c) =>
            /^(P|DIV|SECTION|ARTICLE|H[1-4]|UL|OL|TABLE|BLOCKQUOTE|HR)$/i.test(c.tagName) ||
            (c.classList && c.classList.contains('doc-page-break'))
          );
          if (hasBlockChildren) {
            bodyXml += serializeBlocks(node);
          } else {
            bodyXml += buildParagraphXml(node);
          }
        } else {
          bodyXml += buildParagraphXml(node);
        }
      });
      return bodyXml;
    }

    let bodyXml = serializeBlocks(editorEl);
    if (!bodyXml) {
      bodyXml = '<w:p/>';
    }

    // Attach any general (unanchored) comments to a trailing paragraph so they appear in Word's Review pane
    const unanchored = (comments || []).filter((c) => !anchoredCommentIds.has(c.id));
    if (unanchored.length > 0) {
      let refs = '';
      unanchored.forEach((c) => {
        const numId = commentIdMap.get(c.id);
        refs += `<w:commentRangeStart w:id="${numId}"/><w:r><w:t xml:space="preserve"> </w:t></w:r><w:commentRangeEnd w:id="${numId}"/><w:r><w:commentReference w:id="${numId}"/></w:r>`;
      });
      bodyXml += `<w:p>${refs}</w:p>`;
    }

    const hasHeader = Boolean(cfg.headerText && cfg.headerText.trim());
    const hasFooter = Boolean(cfg.footerText && cfg.footerText.trim());
    const hasComments = Boolean(comments && comments.length > 0);

    // Build <w:sectPr> strictly in OOXML CT_SectPr order:
    // headerReference -> footerReference -> pgSz -> pgMar -> cols
    const sectPrParts = [];
    if (hasHeader) sectPrParts.push('<w:headerReference w:type="default" r:id="rId5"/>');
    if (hasFooter) sectPrParts.push('<w:footerReference w:type="default" r:id="rId6"/>');
    sectPrParts.push(
      isLandscape
        ? `<w:pgSz w:w="${pageW}" w:h="${pageH}" w:orient="landscape"/>`
        : `<w:pgSz w:w="${pageW}" w:h="${pageH}"/>`
    );
    sectPrParts.push(
      `<w:pgMar w:top="${mar.top}" w:right="${mar.right}" w:bottom="${mar.bottom}" w:left="${mar.left}" w:header="720" w:footer="720" w:gutter="0"/>`
    );
    const colCount = [1, 2, 3].includes(Number(cfg.columns)) ? Number(cfg.columns) : 1;
    sectPrParts.push(`<w:cols w:num="${colCount}" w:space="720"/>`);

    const documentXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ` +
      `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ` +
      `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ` +
      `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
      `xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
      `<w:body>${bodyXml}<w:sectPr>${sectPrParts.join('')}</w:sectPr></w:body></w:document>`;

    // Header & Footer XML
    if (hasHeader) {
      const headerXml =
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
        `<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t xml:space="preserve">${xmlEscape(cfg.headerText.trim())}</w:t></w:r></w:p>` +
        `</w:hdr>`;
      zip.file('word/header1.xml', headerXml);
    }

    if (hasFooter) {
      const footerXml =
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
        `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t xml:space="preserve">${xmlEscape(cfg.footerText.trim())}</w:t></w:r></w:p>` +
        `</w:ftr>`;
      zip.file('word/footer1.xml', footerXml);
    }

    // Comments XML
    if (hasComments) {
      let commentsInner = '';
      comments.forEach((c) => {
        const numId = commentIdMap.get(c.id);
        const initials = (c.author || 'R').slice(0, 2).toUpperCase();
        const statusPrefix = c.resolved ? '[Resolved] ' : '';
        let fullText = statusPrefix + (c.text || '');
        if (c.replies && c.replies.length > 0) {
          c.replies.forEach((r) => {
            fullText += `\n— ${r.author}: ${r.text}`;
          });
        }
        const commentParas = fullText
          .split('\n')
          .map((line) => `<w:p><w:r><w:t xml:space="preserve">${xmlEscape(line)}</w:t></w:r></w:p>`)
          .join('');
        commentsInner += `<w:comment w:id="${numId}" w:author="${xmlEscape(c.author || 'Reviewer')}" w:date="${xmlEscape(c.createdAt || new Date().toISOString())}" w:initials="${xmlEscape(initials)}">${commentParas}</w:comment>`;
      });
      const commentsXml =
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${commentsInner}</w:comments>`;
      zip.file('word/comments.xml', commentsXml);
    }

    // Content Types
    const imageExts = new Set(images.map((img) => img.ext));
    let extraDefaults = '';
    if (imageExts.has('png')) extraDefaults += '<Default Extension="png" ContentType="image/png"/>';
    if (imageExts.has('jpg')) extraDefaults += '<Default Extension="jpg" ContentType="image/jpeg"/>';
    if (imageExts.has('gif')) extraDefaults += '<Default Extension="gif" ContentType="image/gif"/>';
    if (imageExts.has('webp')) extraDefaults += '<Default Extension="webp" ContentType="image/webp"/>';

    const contentTypesXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      extraDefaults +
      `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
      `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>` +
      `<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>` +
      `<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>` +
      (hasComments ? `<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>` : '') +
      (hasHeader ? `<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>` : '') +
      (hasFooter ? `<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>` : '') +
      `</Types>`;

    const rootRelsXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
      `</Relationships>`;

    let docRelsItems =
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
      `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>` +
      `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>`;
    if (hasComments) {
      docRelsItems += `<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>`;
    }
    if (hasHeader) {
      docRelsItems += `<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>`;
    }
    if (hasFooter) {
      docRelsItems += `<Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>`;
    }
    images.forEach((img) => {
      docRelsItems += `<Relationship Id="${img.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${img.filename}"/>`;
      zip.file(`word/media/${img.filename}`, img.base64, { base64: true });
    });
    hyperlinks.forEach((hl) => {
      docRelsItems += `<Relationship Id="${hl.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${xmlEscape(hl.url)}" TargetMode="External"/>`;
    });

    const docRelsXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${docRelsItems}</Relationships>`;

    const stylesXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
      `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>` +
      `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>` +
      `<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:b/><w:sz w:val="40"/><w:szCs w:val="40"/></w:rPr></w:style>` +
      `<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:rPr><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>` +
      `<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:rPr><w:b/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr></w:style>` +
      `<w:style w:type="paragraph" w:styleId="Heading4"><w:name w:val="heading 4"/><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style>` +
      `<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:pPr><w:ind w:left="540"/></w:pPr><w:rPr><w:i/><w:color w:val="334155"/></w:rPr></w:style>` +
      `</w:styles>`;

    const numberingXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
      `<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="&#x2022;"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>` +
      `<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>` +
      `<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>` +
      `<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>` +
      `</w:numbering>`;

    // Modern Word 2013-365 layout engine compatibility setting
    const settingsXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
      `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>` +
      `</w:settings>`;

    zip.file('[Content_Types].xml', contentTypesXml);
    zip.file('_rels/.rels', rootRelsXml);
    zip.file('word/document.xml', documentXml);
    zip.file('word/_rels/document.xml.rels', docRelsXml);
    zip.file('word/styles.xml', stylesXml);
    zip.file('word/numbering.xml', numberingXml);
    zip.file('word/settings.xml', settingsXml);

    const blob = await zip.generateAsync({
      type: 'blob',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    });

    triggerDownload(blob, sanitizeFilename(title) + '.docx');
  }

  function buildCommentsAppendixHtml(comments) {
    if (!comments || comments.length === 0) return '';
    const items = comments
      .map((c, i) => {
        const quote = c.quote ? `<blockquote style="margin:4px 0;padding:4px 10px;border-left:3px solid #eab308;color:#475569;font-style:italic;">"${xmlEscape(c.quote)}"</blockquote>` : '';
        const replies = (c.replies || [])
          .map((r) => `<div style="margin-top:6px;padding-left:12px;border-left:2px solid #cbd5e1;font-size:0.9em;"><strong>${xmlEscape(r.author)}</strong>: ${xmlEscape(r.text)}</div>`)
          .join('');
        return `<div style="margin-bottom:14px;padding:10px 14px;border:1px solid #e2e8f0;border-radius:6px;background:#f8fafc;">` +
          `<div style="font-weight:600;margin-bottom:4px;">#${i + 1} ${xmlEscape(c.author)} ${c.resolved ? '<span style="color:#16a34a;">(Resolved)</span>' : ''}</div>` +
          quote +
          `<div>${xmlEscape(c.text)}</div>${replies}</div>`;
      })
      .join('');
    return `<hr style="margin:32px 0 20px;border:none;border-top:1px solid #cbd5e1;"/><h3>Document Comments (${comments.length})</h3>${items}`;
  }

  /**
   * Export as legacy Word-compatible .doc file with matching @page setup
   */
  function exportToDoc(editorEl, comments, title, layout) {
    const { cfg, pageW, pageH, mar } = resolveLayoutTwips(layout);
    const wIn = (pageW / 1440).toFixed(2);
    const hIn = (pageH / 1440).toFixed(2);
    const mT = (mar.top / 1440).toFixed(2);
    const mR = (mar.right / 1440).toFixed(2);
    const mB = (mar.bottom / 1440).toFixed(2);
    const mL = (mar.left / 1440).toFixed(2);

    const headerHtml = cfg.headerText ? `<div style="text-align:right;color:#64748b;font-size:9pt;margin-bottom:12pt;">${xmlEscape(cfg.headerText)}</div>` : '';
    const footerHtml = cfg.footerText ? `<div style="text-align:center;color:#64748b;font-size:9pt;margin-top:18pt;">${xmlEscape(cfg.footerText)}</div>` : '';

    const html =
      `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">` +
      `<head><meta charset="utf-8"><title>${xmlEscape(title)}</title>` +
      `<style>@page Section1{size:${wIn}in ${hIn}in;margin:${mT}in ${mR}in ${mB}in ${mL}in;}div.Section1{page:Section1;}body{font-family:Calibri,Arial,sans-serif;font-size:11pt;line-height:${cfg.lineSpacing};color:#111827;}table{border-collapse:collapse;width:100%;}td,th{border:1px solid #cbd5e1;padding:6px 8px;}.doc-comment-anchor{background:#fef08a;}.doc-page-break{page-break-after:always;visibility:hidden;height:0;}</style>` +
      `</head><body><div class="Section1">${headerHtml}${editorEl.innerHTML}${footerHtml}${buildCommentsAppendixHtml(comments)}</div></body></html>`;

    const blob = new Blob(['\ufeff', html], { type: 'application/msword' });
    triggerDownload(blob, sanitizeFilename(title) + '.doc');
  }

  /**
   * Export as standalone styled .html file
   */
  function exportToHtml(editorEl, comments, title, layout) {
    const { cfg } = resolveLayoutTwips(layout);
    const headerHtml = cfg.headerText ? `<header style="text-align:right;color:#64748b;font-size:0.85rem;border-bottom:1px solid #e2e8f0;padding-bottom:8px;margin-bottom:20px;">${xmlEscape(cfg.headerText)}</header>` : '';
    const footerHtml = cfg.footerText ? `<footer style="text-align:center;color:#64748b;font-size:0.85rem;border-top:1px solid #e2e8f0;padding-top:10px;margin-top:24px;">${xmlEscape(cfg.footerText)}</footer>` : '';

    const html =
      `<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1.0">` +
      `<title>${xmlEscape(title)}</title>` +
      `<style>body{font-family:Calibri,Inter,Arial,sans-serif;max-width:816px;margin:40px auto;padding:0 24px;line-height:${cfg.lineSpacing};color:#111827;}table{border-collapse:collapse;width:100%;margin:1em 0;}td,th{border:1px solid #cbd5e1;padding:8px 10px;}th{background:#f1f5f9;}blockquote{border-left:3.5px solid #2563eb;padding:8px 16px;background:#f8fafc;color:#334155;}img{max-width:100%;height:auto;}.doc-comment-anchor{background:rgba(250,204,21,0.4);border-bottom:2px solid #eab308;}.doc-page-break{border-top:1px dashed #94a3b8;margin:20px 0;text-align:center;color:#94a3b8;font-size:0.75rem;}</style>` +
      `</head><body>${headerHtml}${editorEl.innerHTML}${footerHtml}${buildCommentsAppendixHtml(comments)}</body></html>`;

    const blob = new Blob([html], { type: 'text/html;charset=utf-8' });
    triggerDownload(blob, sanitizeFilename(title) + '.html');
  }

  global.WordLiteExporter = {
    exportToDocx,
    exportToDoc,
    exportToHtml,
    PAGE_SIZES_TWIPS,
    MARGIN_PRESETS_TWIPS
  };
})(window);
