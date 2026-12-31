/**
 * WordLite Main Editor Controller
 * Wires Microsoft Word-style tabbed ribbon (Home, Import & Insert, Layout, Review),
 * formatting controls, file open/merge/drag-drop, Word-compatible layout engine,
 * download/export, floating selection toolbar, zoom, dark mode, autosave, and comments.
 */
(function () {
  'use strict';

  const STORAGE_KEY = 'wordlite_autosave_v2';
  const PX_PER_CM = 96 / 2.54;       // 37.7952756 px per cm at 96 dpi
  const TWIPS_PER_CM = 1440 / 2.54;  // 566.9291339 twips per cm (OOXML standard)

  // Exact 96dpi CSS pixel dimensions corresponding to Word OOXML twips (1in = 96px = 1440twips)
  const PAGE_SIZES_PX = {
    letter:    { w: 816, h: 1056, label: 'Letter' },
    a4:        { w: 794, h: 1123, label: 'A4' },
    legal:     { w: 816, h: 1344, label: 'Legal' },
    executive: { w: 696, h: 1008, label: 'Executive' },
    a5:        { w: 559, h: 794,  label: 'A5' },
    b5:        { w: 665, h: 945,  label: 'B5' }
  };

  const MARGIN_PRESETS_PX = {
    normal:   { top: 96, right: 96,  bottom: 96, left: 96,  label: 'Normal' },
    narrow:   { top: 48, right: 48,  bottom: 48, left: 48,  label: 'Narrow' },
    moderate: { top: 96, right: 72,  bottom: 96, left: 72,  label: 'Moderate' },
    wide:     { top: 96, right: 192, bottom: 96, left: 192, label: 'Wide' },
    custom:   { top: 96, right: 96,  bottom: 96, left: 96,  label: 'Custom' }
  };

  const DEFAULT_LAYOUT = {
    pageSize: 'letter',
    pageSizeTwips: null,
    orientation: 'portrait',
    margins: 'normal',
    marginsTwips: null,
    columns: 1,
    lineSpacing: 1.15,
    spaceBefore: 0,
    spaceAfter: 8,
    defaultFont: 'Calibri',
    defaultFontSizePt: 11,
    headerText: '',
    footerText: '',
    headerHtml: '',
    footerHtml: ''
  };

  const SAMPLE_DOC_HTML = `
    <h1 style="text-align:left"><span style="color:#1e3a8a">Quarterly Product Roadmap</span></h1>
    <p><span style="color:#475569;font-size:10pt">Prepared by Product Team &middot; Editable Word Document Sample</span></p>
    <p>Welcome to <strong>WordLite</strong> — a responsive, browser-based Microsoft Word document viewer and editor built with pure HTML, CSS, and JavaScript. You can <span class="doc-comment-anchor" data-comment-id="c-sample-1">open any existing .docx, .doc, .rtf, .odt, or .txt file</span> directly from your computer, tablet, or phone, customize page layout (margins, orientation, size, columns, headers &amp; footers), add comments, and download as a Word-compatible <strong>.docx</strong> file.</p>
    <h2>Key Capabilities</h2>
    <ul>
      <li><strong>Word-Style Ribbon:</strong> Switch between <em>Home</em>, <em>Import &amp; Insert</em>, <em>Layout</em>, and <em>Review</em> tabs just like Microsoft Word.</li>
      <li><strong>Zero-Distortion .docx Export:</strong> Page size, margins, orientation, columns, headers, footers, fixed-grid tables, images, and comments export to standards-compliant OOXML.</li>
      <li><strong>Review &amp; Comments:</strong> Select any text to attach an anchored comment, reply in threads, and resolve feedback.</li>
    </ul>
    <h2>Milestone Overview</h2>
    <table>
      <tbody>
        <tr>
          <th>Phase</th>
          <th>Deliverable</th>
          <th>Status</th>
        </tr>
        <tr>
          <td><p>Phase 1</p></td>
          <td><p>Responsive Word Viewer &amp; Core Formatting</p></td>
          <td><p><span style="color:#15803d"><strong>Completed</strong></span></p></td>
        </tr>
        <tr>
          <td><p>Phase 2</p></td>
          <td><p><span class="doc-comment-anchor" data-comment-id="c-sample-2">Import &amp; Layout Ribbon + Native OOXML Export</span></p></td>
          <td><p><span style="color:#1d4ed8"><strong>Ready for Review</strong></span></p></td>
        </tr>
      </tbody>
    </table>
    <blockquote>Tip: Use the <strong>Layout</strong> tab to adjust margins, orientation, or columns, or use <strong>Import &amp; Insert</strong> to merge another Word file directly into this document.</blockquote>
  `;

  const SAMPLE_COMMENTS = [
    {
      id: 'c-sample-1',
      author: 'Alex Chen',
      createdAt: new Date(Date.now() - 1000 * 60 * 42).toISOString(),
      text: 'All file parsing happens locally in the browser — no documents are uploaded to an external server.',
      quote: 'open any existing .docx, .doc, .rtf, .odt, or .txt file',
      resolved: false,
      replies: [
        {
          id: 'r-sample-1',
          author: 'Reviewer',
          createdAt: new Date(Date.now() - 1000 * 60 * 18).toISOString(),
          text: 'Great for privacy and works smoothly on mobile and tablet too!'
        }
      ]
    },
    {
      id: 'c-sample-2',
      author: 'Maya Lin',
      createdAt: new Date(Date.now() - 1000 * 60 * 12).toISOString(),
      text: 'When downloaded as .docx, both the page layout and these comments are written as native OOXML so Microsoft Word opens them cleanly.',
      quote: 'Import & Layout Ribbon + Native OOXML Export',
      resolved: false,
      replies: []
    }
  ];

  // DOM References
  const editorEl = document.getElementById('editor');
  const docTitleInput = document.getElementById('docTitleInput');
  const fileFormatBadge = document.getElementById('fileFormatBadge');
  const saveStatusEl = document.getElementById('saveStatus');
  const fileInput = document.getElementById('fileInput');
  const mergeFileInput = document.getElementById('mergeFileInput');
  const imageInsertInput = document.getElementById('imageInsertInput');
  const downloadMenuBtn = document.getElementById('btnDownloadMenu');
  const downloadDropdown = document.getElementById('downloadDropdown');
  const floatingToolbar = document.getElementById('floatingToolbar');
  const dropOverlay = document.getElementById('dropOverlay');
  const docInfoBanner = document.getElementById('docInfoBanner');
  const docInfoBannerText = document.getElementById('docInfoBannerText');
  const paperWrapper = document.getElementById('paperWrapper');
  const zoomLabel = document.getElementById('zoomLabel');
  const statLayoutSummary = document.getElementById('statLayoutSummary');

  const docHeaderArea = document.getElementById('docHeaderArea');
  const docHeaderInput = document.getElementById('docHeaderInput');
  const docFooterArea = document.getElementById('docFooterArea');
  const docFooterInput = document.getElementById('docFooterInput');

  const selectBlockStyle = document.getElementById('selectBlockStyle');
  const selectFontFamily = document.getElementById('selectFontFamily');
  const selectFontSize = document.getElementById('selectFontSize');
  const inputTextColor = document.getElementById('inputTextColor');
  const textColorSwatch = document.getElementById('textColorSwatch');
  const inputHighlightColor = document.getElementById('inputHighlightColor');
  const highlightColorSwatch = document.getElementById('highlightColorSwatch');

  // Layout ribbon controls
  const selectMargins = document.getElementById('selectMargins');
  const selectOrientation = document.getElementById('selectOrientation');
  const selectPageSize = document.getElementById('selectPageSize');
  const selectColumns = document.getElementById('selectColumns');
  const selectLineSpacing = document.getElementById('selectLineSpacing');
  const selectSpaceBefore = document.getElementById('selectSpaceBefore');
  const selectSpaceAfter = document.getElementById('selectSpaceAfter');

  const tabTableTools = document.getElementById('tabTableTools');
  const tabPictureTools = document.getElementById('tabPictureTools');

  let docLayout = { ...DEFAULT_LAYOUT };
  let savedSelectionRange = null;
  let activeTableCell = null;
  let selectedImage = null;
  let replacingImageTarget = null;
  let wasInTable = false;
  let currentZoom = 100;
  let autosaveTimer = null;

  // Snapshot Undo/Redo history stack (tracks editor HTML + page layout + header/footer)
  const HISTORY_LIMIT = 80;
  let historyStack = [];
  let historyIndex = -1;
  let historyDebounce = null;
  let isApplyingHistory = false;

  function captureStateSnapshot() {
    return {
      html: editorEl.innerHTML,
      layout: JSON.parse(JSON.stringify(docLayout))
    };
  }

  function snapshotsEqual(a, b) {
    if (!a || !b) return false;
    return a.html === b.html && JSON.stringify(a.layout) === JSON.stringify(b.layout);
  }

  function pushHistorySnapshot(force) {
    if (isApplyingHistory) return;
    const snap = captureStateSnapshot();
    if (!force && historyIndex >= 0 && snapshotsEqual(historyStack[historyIndex], snap)) return;
    if (historyIndex < historyStack.length - 1) {
      historyStack = historyStack.slice(0, historyIndex + 1);
    }
    historyStack.push(snap);
    if (historyStack.length > HISTORY_LIMIT) {
      historyStack.shift();
    }
    historyIndex = historyStack.length - 1;
  }

  function commitImmediateHistory() {
    if (isApplyingHistory) return;
    clearTimeout(historyDebounce);
    pushHistorySnapshot(false);
  }

  function scheduleHistorySnapshot() {
    if (isApplyingHistory) return;
    clearTimeout(historyDebounce);
    historyDebounce = setTimeout(() => pushHistorySnapshot(false), 300);
  }

  function restoreHistorySnapshot(snap) {
    isApplyingHistory = true;
    editorEl.innerHTML = snap.html;
    if (snap.layout) {
      docLayout = Object.assign({ ...DEFAULT_LAYOUT }, snap.layout);
      applyLayoutToCanvas();
    }
    isApplyingHistory = false;
    activeTableCell = null;
    selectImageElement(null);
    updateContextualState(null);
    updateDocumentStats();
    scheduleAutosave(true);
  }

  function performUndo() {
    clearTimeout(historyDebounce);
    pushHistorySnapshot(false);
    if (historyIndex > 0) {
      historyIndex -= 1;
      restoreHistorySnapshot(historyStack[historyIndex]);
      showToast('Undo');
    } else {
      document.execCommand('undo');
    }
  }

  function performRedo() {
    clearTimeout(historyDebounce);
    if (historyIndex < historyStack.length - 1) {
      historyIndex += 1;
      restoreHistorySnapshot(historyStack[historyIndex]);
      showToast('Redo');
    } else {
      document.execCommand('redo');
    }
  }

  // Initialize Comments Manager
  const commentsManager = new window.WordLiteComments({
    editorEl,
    sidebarEl: document.getElementById('commentsSidebar'),
    backdropEl: document.getElementById('commentsBackdrop'),
    listEl: document.getElementById('commentsList'),
    composerEl: document.getElementById('commentComposer'),
    composerQuoteEl: document.getElementById('composerQuote'),
    composerTextarea: document.getElementById('composerTextarea'),
    authorInput: document.getElementById('commentAuthorInput'),
    countBadgeEl: document.getElementById('commentCountBadge'),
    toggleBtnEl: document.getElementById('btnToggleComments'),
    onChange: scheduleAutosave,
    onToast: showToast
  });

  /* ========================================================================
     Initialization & Autosave
     ======================================================================== */
  function init() {
    initTheme();
    try {
      document.execCommand('styleWithCSS', false, true);
    } catch (_e) {}

    const restored = restoreAutosave();
    if (!restored) {
      loadSampleDocument(false);
    }

    bindRibbonTabs();
    bindHeaderActions();
    bindToolbarActions();
    bindImportAndLayoutActions();
    bindContextualRibbons();
    bindSelectionAndFloatingBar();
    bindDragAndDrop();
    bindKeyboardShortcuts();
    bindZoomControls();
    applyLayoutToCanvas();
    updateDocumentStats();
    pushHistorySnapshot(true);
  }

  function loadSampleDocument(notify) {
    docTitleInput.value = 'Quarterly Product Roadmap';
    fileFormatBadge.textContent = '.docx';
    editorEl.innerHTML = SAMPLE_DOC_HTML.trim();
    docLayout = { ...DEFAULT_LAYOUT };
    applyLayoutToCanvas();
    commentsManager.setComments(JSON.parse(JSON.stringify(SAMPLE_COMMENTS)));
    hideBanner();
    updateDocumentStats();
    scheduleAutosave();
    if (notify) showToast('Sample document loaded');
  }

  function scheduleAutosave(skipHistory) {
    if (!skipHistory) scheduleHistorySnapshot();
    saveStatusEl.textContent = 'Saving...';
    clearTimeout(autosaveTimer);
    autosaveTimer = setTimeout(() => {
      try {
        const payload = {
          title: docTitleInput.value,
          format: fileFormatBadge.textContent,
          html: editorEl.innerHTML,
          comments: commentsManager.getComments(),
          layout: docLayout
        };
        localStorage.setItem(STORAGE_KEY, JSON.stringify(payload));
        saveStatusEl.textContent = 'Saved';
      } catch (_e) {
        saveStatusEl.textContent = 'Unsaved';
      }
    }, 450);
  }

  function restoreAutosave() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return false;
      const data = JSON.parse(raw);
      if (!data || typeof data.html !== 'string') return false;
      docTitleInput.value = data.title || 'Untitled Document';
      fileFormatBadge.textContent = data.format || '.docx';
      editorEl.innerHTML = data.html || '<p><br></p>';
      docLayout = Object.assign({ ...DEFAULT_LAYOUT }, data.layout || {});
      commentsManager.setComments(Array.isArray(data.comments) ? data.comments : []);
      return true;
    } catch (_e) {
      return false;
    }
  }

  /* ========================================================================
     Ribbon Tabs
     ======================================================================== */
  function activateRibbonTab(target) {
    const tabs = document.querySelectorAll('.ribbon-tab');
    const panels = document.querySelectorAll('.ribbon-panel');
    tabs.forEach((t) => {
      const active = t.dataset.ribbonTab === target;
      t.classList.toggle('active', active);
      t.setAttribute('aria-selected', String(active));
    });
    panels.forEach((p) => {
      p.hidden = p.id !== `ribbon-panel-${target}`;
    });
  }

  function getActiveRibbonTab() {
    const active = document.querySelector('.ribbon-tab.active');
    return active ? active.dataset.ribbonTab : 'home';
  }

  function bindRibbonTabs() {
    document.querySelectorAll('.ribbon-tab').forEach((tab) => {
      tab.addEventListener('click', () => {
        activateRibbonTab(tab.dataset.ribbonTab);
      });
    });
  }

  /* ========================================================================
     Page Layout Engine (Canvas <-> Ribbon Controls <-> OOXML Exporter)
     ======================================================================== */
  function applyLayoutToCanvas() {
    const sizeSpec = PAGE_SIZES_PX[docLayout.pageSize] || PAGE_SIZES_PX.letter;
    const isLandscape = docLayout.orientation === 'landscape';
    let pageW = isLandscape ? sizeSpec.h : sizeSpec.w;
    let pageH = isLandscape ? sizeSpec.w : sizeSpec.h;
    if (docLayout.pageSizeTwips && typeof docLayout.pageSizeTwips.w === 'number' && typeof docLayout.pageSizeTwips.h === 'number') {
      const sPx = Math.round(Math.min(docLayout.pageSizeTwips.w, docLayout.pageSizeTwips.h) / 15);
      const lPx = Math.round(Math.max(docLayout.pageSizeTwips.w, docLayout.pageSizeTwips.h) / 15);
      pageW = isLandscape ? lPx : sPx;
      pageH = isLandscape ? sPx : lPx;
    }
    const presetMar = MARGIN_PRESETS_PX[docLayout.margins] || MARGIN_PRESETS_PX.normal;
    const mar = (docLayout.marginsTwips && typeof docLayout.marginsTwips.left === 'number')
      ? {
          top: Math.round(docLayout.marginsTwips.top / 15),
          right: Math.round(docLayout.marginsTwips.right / 15),
          bottom: Math.round(docLayout.marginsTwips.bottom / 15),
          left: Math.round(docLayout.marginsTwips.left / 15),
          label: docLayout.margins === 'custom'
            ? `Custom (${(docLayout.marginsTwips.top / 567).toFixed(1)}/${(docLayout.marginsTwips.left / 567).toFixed(1)}cm)`
            : presetMar.label
        }
      : presetMar;

    paperWrapper.style.setProperty('--page-width', `${pageW}px`);
    paperWrapper.style.setProperty('--page-min-height', `${pageH}px`);
    paperWrapper.style.setProperty('--page-margin-top', `${mar.top}px`);
    paperWrapper.style.setProperty('--page-margin-right', `${mar.right}px`);
    paperWrapper.style.setProperty('--page-margin-bottom', `${mar.bottom}px`);
    paperWrapper.style.setProperty('--page-margin-left', `${mar.left}px`);
    paperWrapper.style.setProperty('--doc-columns', String(docLayout.columns || 1));
    paperWrapper.style.setProperty('--doc-line-height', String(docLayout.lineSpacing || 1.15));
    paperWrapper.style.setProperty('--doc-space-before', `${docLayout.spaceBefore || 0}pt`);
    paperWrapper.style.setProperty('--doc-space-after', `${docLayout.spaceAfter !== undefined ? docLayout.spaceAfter : 8}pt`);
    if (docLayout.defaultFont) {
      const fb = /times|georgia|cambria|garamond|serif/i.test(docLayout.defaultFont) ? 'serif' : 'sans-serif';
      editorEl.style.fontFamily = `'${docLayout.defaultFont}', ${fb}`;
    } else {
      editorEl.style.fontFamily = '';
    }
    editorEl.style.fontSize = docLayout.defaultFontSizePt ? `${docLayout.defaultFontSizePt}pt` : '';

    // Sync ribbon selects
    selectPageSize.value = docLayout.pageSize;
    selectOrientation.value = docLayout.orientation;
    selectMargins.value = docLayout.margins;
    selectColumns.value = String(docLayout.columns || 1);
    selectLineSpacing.value = String(docLayout.lineSpacing || 1.15);
    selectSpaceBefore.value = String(docLayout.spaceBefore || 0);
    selectSpaceAfter.value = String(docLayout.spaceAfter !== undefined ? docLayout.spaceAfter : 8);

    // Sync Header & Footer areas (supports both rich Word HTML with logos and plain text)
    if (docLayout.headerHtml) {
      docHeaderInput.innerHTML = docLayout.headerHtml;
    } else if (docLayout.headerText) {
      docHeaderInput.textContent = docLayout.headerText;
    } else {
      docHeaderInput.innerHTML = '';
    }

    if (docLayout.footerHtml) {
      docFooterInput.innerHTML = docLayout.footerHtml;
    } else if (docLayout.footerText) {
      docFooterInput.textContent = docLayout.footerText;
    } else {
      docFooterInput.innerHTML = '';
    }

    const hasHeader = Boolean(docLayout.headerHtml || docLayout.headerText);
    const hasFooter = Boolean(docLayout.footerHtml || docLayout.footerText);
    docHeaderArea.hidden = !hasHeader;
    docFooterArea.hidden = !hasFooter;
    document.getElementById('btnToggleHeader').classList.toggle('active', !docHeaderArea.hidden);
    document.getElementById('btnToggleFooter').classList.toggle('active', !docFooterArea.hidden);

    // Update status bar summary
    const orientLabel = isLandscape ? 'Landscape' : 'Portrait';
    const colText = docLayout.columns > 1 ? ` \u00b7 ${docLayout.columns} Cols` : '';
    statLayoutSummary.textContent = `${sizeSpec.label} \u00b7 ${orientLabel} \u00b7 ${mar.label}${colText}`;

    // Sync @page print rules so Print / Save as PDF matches current page size & margins
    let printStyleEl = document.getElementById('printPageStyle');
    if (!printStyleEl) {
      printStyleEl = document.createElement('style');
      printStyleEl.id = 'printPageStyle';
      document.head.appendChild(printStyleEl);
    }
    const wIn = (pageW / 96).toFixed(2);
    const hIn = (pageH / 96).toFixed(2);
    const mT = (mar.top / 96).toFixed(2);
    const mR = (mar.right / 96).toFixed(2);
    const mB = (mar.bottom / 96).toFixed(2);
    const mL = (mar.left / 96).toFixed(2);
    printStyleEl.textContent = `@media print { @page { size: ${wIn}in ${hIn}in; margin: ${mT}in ${mR}in ${mB}in ${mL}in; } }`;
  }

  function bindImportAndLayoutActions() {
    // Import & Insert Tab
    document.getElementById('btnRibbonImportOpen').addEventListener('click', () => {
      fileInput.value = '';
      fileInput.click();
    });

    document.getElementById('btnRibbonImportMerge').addEventListener('click', () => {
      saveCurrentSelection();
      mergeFileInput.value = '';
      mergeFileInput.click();
    });

    mergeFileInput.addEventListener('change', async (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      try {
        showToast(`Importing "${file.name}" into document...`);
        const result = await window.WordLiteParser.parseFile(file);
        editorEl.focus();
        restoreSavedSelection();
        document.execCommand('insertHTML', false, result.html || '');
        if (result.comments && result.comments.length > 0) {
          const existing = commentsManager.getComments();
          commentsManager.setComments([...result.comments, ...existing]);
        }
        updateDocumentStats();
        scheduleAutosave();
        showToast(`Inserted content from "${file.name}"`);
      } catch (err) {
        console.error(err);
        showToast(err.message || 'Failed to import file.', true);
      }
    });

    function insertPageBreak() {
      execFormat('insertHTML', '<div class="doc-page-break" contenteditable="false">Page Break</div><p><br></p>');
      showToast('Page break inserted');
    }

    document.getElementById('btnInsertPageBreak').addEventListener('click', insertPageBreak);
    document.getElementById('btnLayoutPageBreak').addEventListener('click', insertPageBreak);

    document.getElementById('btnInsertHr').addEventListener('click', () => {
      execFormat('insertHTML', '<hr><p><br></p>');
    });

    document.getElementById('btnInsertDate').addEventListener('click', () => {
      const today = new Date().toLocaleDateString(undefined, {
        year: 'numeric',
        month: 'long',
        day: 'numeric'
      });
      execFormat('insertText', today);
    });

    // Insert Dynamic Page Number (bottom-right footer or at cursor)
    document.getElementById('btnInsertPageNumber').addEventListener('click', () => {
      docFooterArea.hidden = false;
      document.getElementById('btnToggleFooter').classList.add('active');
      const existing = docFooterInput.innerHTML.trim();
      const pageFieldHtml = '<span class="word-page-num" data-field="PAGE">1</span>';
      if (!existing) {
        docFooterInput.innerHTML = `<p style="margin:0;text-align:right">Page ${pageFieldHtml}</p>`;
      } else {
        docFooterInput.insertAdjacentHTML('beforeend', `<p style="margin:0;text-align:right">Page ${pageFieldHtml}</p>`);
      }
      docLayout.footerText = (docFooterInput.innerText || '').trim();
      docLayout.footerHtml = docFooterInput.innerHTML;
      scheduleAutosave();
      showToast('Dynamic page number added to footer');
    });

    // Table Row / Column / Merge / Border / Shading Helpers
    function getActiveTableCell() {
      const sel = window.getSelection();
      if (sel && sel.rangeCount > 0 && editorEl.contains(sel.anchorNode)) {
        const node = sel.anchorNode.nodeType === Node.ELEMENT_NODE ? sel.anchorNode : sel.anchorNode.parentElement;
        const found = node ? node.closest('td, th') : null;
        if (found) {
          activeTableCell = found;
          return found;
        }
      }
      if (activeTableCell && editorEl.contains(activeTableCell)) return activeTableCell;
      return null;
    }

    function insertTableRow(position) {
      const cell = getActiveTableCell();
      if (!cell) { showToast('Place cursor inside a table cell first.', true); return; }
      const tr = cell.closest('tr');
      const newTr = document.createElement('tr');
      Array.from(tr.children).forEach((c) => {
        const td = document.createElement('td');
        if (c.getAttribute('colspan')) td.setAttribute('colspan', c.getAttribute('colspan'));
        td.innerHTML = '<p><br></p>';
        newTr.appendChild(td);
      });
      tr.insertAdjacentElement(position, newTr);
      commitImmediateHistory();
      updateDocumentStats();
      scheduleAutosave(true);
      showToast(position === 'beforebegin' ? 'Inserted row above' : 'Inserted row below');
    }

    function insertTableCol(position) {
      const cell = getActiveTableCell();
      if (!cell) { showToast('Place cursor inside a table cell first.', true); return; }
      const tr = cell.closest('tr');
      const tbl = cell.closest('table');
      const colIndex = Array.from(tr.children).indexOf(cell);
      tbl.querySelectorAll('tr').forEach((row) => {
        const td = document.createElement('td');
        td.innerHTML = '<p><br></p>';
        const refCell = row.children[colIndex];
        if (refCell) refCell.insertAdjacentElement(position, td);
        else row.appendChild(td);
      });
      const colgroup = tbl.querySelector('colgroup');
      if (colgroup) colgroup.remove();
      commitImmediateHistory();
      updateDocumentStats();
      scheduleAutosave(true);
      showToast(position === 'beforebegin' ? 'Inserted column left' : 'Inserted column right');
    }

    // Delete dropdown: Delete Cell, Delete Column, Delete Row, Delete Table
    const selectTableDelete = document.getElementById('selectTableDelete');
    selectTableDelete.addEventListener('change', () => {
      const action = selectTableDelete.value;
      selectTableDelete.value = '';
      if (!action) return;
      const cell = getActiveTableCell();
      if (!cell) { showToast('Place cursor inside a table cell first.', true); return; }
      const tr = cell.closest('tr');
      const tbl = cell.closest('table');

      if (action === 'cell') {
        if (tr.children.length <= 1) {
          if (tbl.querySelectorAll('tr').length <= 1) {
            tbl.remove();
            activeTableCell = null;
            updateContextualState(null);
            showToast('Removed table');
          } else {
            tr.remove();
            activeTableCell = null;
            showToast('Deleted cell and empty row');
          }
        } else {
          cell.remove();
          activeTableCell = null;
          showToast('Deleted cell');
        }
      } else if (action === 'row') {
        if (tbl.querySelectorAll('tr').length <= 1) {
          tbl.remove();
          activeTableCell = null;
          updateContextualState(null);
          showToast('Removed table');
        } else {
          tr.remove();
          activeTableCell = null;
          showToast('Deleted table row');
        }
      } else if (action === 'col') {
        const colIndex = Array.from(tr.children).indexOf(cell);
        if (tr.children.length <= 1) {
          tbl.remove();
          activeTableCell = null;
          updateContextualState(null);
          showToast('Removed table');
        } else {
          tbl.querySelectorAll('tr').forEach((row) => {
            if (row.children[colIndex]) row.children[colIndex].remove();
          });
          const colgroup = tbl.querySelector('colgroup');
          if (colgroup) colgroup.remove();
          activeTableCell = null;
          showToast('Deleted table column');
        }
      } else if (action === 'table') {
        tbl.remove();
        activeTableCell = null;
        updateContextualState(null);
        showToast('Deleted table');
      }
      commitImmediateHistory();
      updateDocumentStats();
      scheduleAutosave(true);
    });

    // Insert buttons (Insert Above, Insert Below, Insert Left, Insert Right)
    document.getElementById('btnTableRowAbove').addEventListener('click', () => insertTableRow('beforebegin'));
    document.getElementById('btnTableRowBelow').addEventListener('click', () => insertTableRow('afterend'));
    document.getElementById('btnTableColLeft').addEventListener('click', () => insertTableCol('beforebegin'));
    document.getElementById('btnTableColRight').addEventListener('click', () => insertTableCol('afterend'));

    document.getElementById('btnTableMergeRight').addEventListener('click', () => {
      const cell = getActiveTableCell();
      if (!cell) return;
      const next = cell.nextElementSibling;
      if (!next) { showToast('No cell to the right to merge.', true); return; }
      const cs1 = parseInt(cell.getAttribute('colspan') || '1', 10);
      const cs2 = parseInt(next.getAttribute('colspan') || '1', 10);
      cell.setAttribute('colspan', String(cs1 + cs2));
      if (next.innerText.trim()) {
        cell.insertAdjacentHTML('beforeend', next.innerHTML);
      }
      next.remove();
      commitImmediateHistory();
      scheduleAutosave(true);
      showToast('Merged cells');
    });

    document.getElementById('btnTableSplitCell').addEventListener('click', () => {
      const cell = getActiveTableCell();
      if (!cell) return;
      const cs = parseInt(cell.getAttribute('colspan') || '1', 10);
      if (cs <= 1) { showToast('Current cell is not horizontally merged.', true); return; }
      cell.removeAttribute('colspan');
      for (let i = 1; i < cs; i++) {
        const td = document.createElement('td');
        td.innerHTML = '<p><br></p>';
        cell.insertAdjacentElement('afterend', td);
      }
      commitImmediateHistory();
      scheduleAutosave(true);
      showToast('Split cell');
    });

    // Cell Size: Auto Adjust, Height, Width, Average Height, Average Width
    const selectTableAutoFit = document.getElementById('selectTableAutoFit');
    selectTableAutoFit.addEventListener('change', () => {
      const mode = selectTableAutoFit.value;
      selectTableAutoFit.value = '';
      const cell = getActiveTableCell();
      if (!mode || !cell) return;
      const tbl = cell.closest('table');
      if (mode === 'contents') {
        const cg = tbl.querySelector(':scope > colgroup');
        if (cg) cg.remove();
        tbl.style.tableLayout = 'auto';
        tbl.style.width = 'auto';
        tbl.querySelectorAll('td, th').forEach((c) => { c.style.width = ''; });
        showToast('AutoFit to Contents applied');
      } else if (mode === 'window') {
        const cg = tbl.querySelector(':scope > colgroup');
        if (cg) cg.remove();
        tbl.style.tableLayout = 'auto';
        tbl.style.width = '100%';
        tbl.querySelectorAll('td, th').forEach((c) => { c.style.width = ''; });
        showToast('AutoFit to Window applied');
      } else if (mode === 'fixed') {
        tbl.style.tableLayout = 'fixed';
        tbl.style.width = '100%';
        showToast('Fixed Column Width enabled');
      }
      commitImmediateHistory();
      scheduleAutosave(true);
    });

    const inputRowHeightPx = document.getElementById('inputRowHeightPx');
    inputRowHeightPx.addEventListener('change', () => {
      const cell = getActiveTableCell();
      if (!cell) return;
      commitImmediateHistory();
      const tr = cell.closest('tr');
      const cm = parseFloat(inputRowHeightPx.value);
      if (!isNaN(cm) && cm >= 0.4) {
        const px = Math.round(cm * PX_PER_CM);
        const twips = Math.round(cm * TWIPS_PER_CM);
        tr.style.height = `${px}px`;
        tr.setAttribute('data-tr-height', String(twips));
        inputRowHeightPx.value = cm.toFixed(2);
      } else {
        tr.style.height = '';
        tr.removeAttribute('data-tr-height');
      }
      commitImmediateHistory();
      scheduleAutosave(true);
    });

    const inputColWidthPx = document.getElementById('inputColWidthPx');
    inputColWidthPx.addEventListener('change', () => {
      const cell = getActiveTableCell();
      if (!cell) return;
      commitImmediateHistory();
      const tbl = cell.closest('table');
      const tr = cell.closest('tr');
      const colIndex = Array.from(tr.children).indexOf(cell);
      const cm = parseFloat(inputColWidthPx.value);
      if (!isNaN(cm) && cm >= 0.5) {
        const px = Math.round(cm * PX_PER_CM);
        const twips = Math.round(cm * TWIPS_PER_CM);
        const tblW = tbl.clientWidth || 600;
        const pct = Math.min(95, Math.max(4, (px / tblW) * 100));
        const colgroup = tbl.querySelector(':scope > colgroup');
        if (colgroup && colgroup.children[colIndex]) {
          colgroup.children[colIndex].style.width = `${pct.toFixed(2)}%`;
        } else {
          tbl.querySelectorAll('tr').forEach((row) => {
            if (row.children[colIndex]) row.children[colIndex].style.width = `${px}px`;
          });
        }
        tbl.querySelectorAll('tr').forEach((row) => {
          if (row.children[colIndex]) row.children[colIndex].setAttribute('data-tc-w', String(twips));
        });
        inputColWidthPx.value = cm.toFixed(2);
      } else {
        cell.style.width = '';
        cell.removeAttribute('data-tc-w');
      }
      commitImmediateHistory();
      scheduleAutosave(true);
    });

    document.getElementById('btnTableDistRows').addEventListener('click', () => {
      const cell = getActiveTableCell();
      if (!cell) return;
      commitImmediateHistory();
      const tbl = cell.closest('table');
      const rows = Array.from(tbl.querySelectorAll(':scope > tbody > tr, :scope > tr'));
      if (!rows.length) return;
      const totalH = rows.reduce((sum, r) => sum + (r.getBoundingClientRect().height || 32), 0);
      const avgPx = Math.max(24, Math.round(totalH / rows.length));
      const avgCm = (avgPx / PX_PER_CM).toFixed(2);
      const avgTwips = Math.round((avgPx / PX_PER_CM) * TWIPS_PER_CM);
      rows.forEach((r) => {
        r.style.height = `${avgPx}px`;
        r.setAttribute('data-tr-height', String(avgTwips));
      });
      inputRowHeightPx.value = avgCm;
      commitImmediateHistory();
      scheduleAutosave(true);
      showToast(`Distributed rows evenly (${avgCm} cm)`);
    });

    document.getElementById('btnTableDistCols').addEventListener('click', () => {
      const cell = getActiveTableCell();
      if (!cell) return;
      commitImmediateHistory();
      const tbl = cell.closest('table');
      const rows = Array.from(tbl.querySelectorAll(':scope > tbody > tr, :scope > tr'));
      const maxCols = rows.reduce((max, r) => {
        const count = Array.from(r.children).reduce((s, c) => s + Math.max(1, parseInt(c.getAttribute('colspan') || '1', 10)), 0);
        return Math.max(max, count);
      }, 1);
      const evenPct = (100 / maxCols).toFixed(2);
      let colgroup = tbl.querySelector(':scope > colgroup');
      if (colgroup) colgroup.remove();
      colgroup = document.createElement('colgroup');
      for (let i = 0; i < maxCols; i++) {
        const col = document.createElement('col');
        col.style.width = `${evenPct}%`;
        colgroup.appendChild(col);
      }
      tbl.insertBefore(colgroup, tbl.firstChild);
      tbl.style.width = '100%';
      tbl.style.tableLayout = 'fixed';
      const evenPx = (tbl.clientWidth || 600) / maxCols;
      const evenCm = (evenPx / PX_PER_CM).toFixed(2);
      const evenTwips = Math.round((evenPx / PX_PER_CM) * TWIPS_PER_CM);
      tbl.querySelectorAll('td, th').forEach((c) => {
        c.style.width = '';
        c.setAttribute('data-tc-w', String(evenTwips));
      });
      inputColWidthPx.value = evenCm;
      commitImmediateHistory();
      scheduleAutosave(true);
      showToast(`Distributed ${maxCols} columns evenly (${evenCm} cm)`);
    });

    // Microsoft Word 9-Position Cell Alignment Grid
    document.querySelectorAll('.align-cell-btn').forEach((btn) => {
      btn.addEventListener('mousedown', (e) => e.preventDefault());
      btn.addEventListener('click', () => {
        const cell = getActiveTableCell();
        if (!cell) return;
        commitImmediateHistory();
        const vAlign = btn.dataset.cellValign;
        const hAlign = btn.dataset.cellHalign;
        cell.style.verticalAlign = vAlign;
        cell.style.textAlign = hAlign;
        cell.querySelectorAll('p, h1, h2, h3, h4, div, li').forEach((b) => {
          b.style.textAlign = hAlign;
        });
        document.querySelectorAll('.align-cell-btn').forEach((b) => {
          b.classList.toggle('active', b === btn);
        });
        commitImmediateHistory();
        scheduleAutosave(true);
      });
    });

    const inputCellFill = document.getElementById('inputCellFill');
    const cellFillSwatch = document.getElementById('cellFillSwatch');
    inputCellFill.addEventListener('input', () => {
      const cell = getActiveTableCell();
      cellFillSwatch.style.background = inputCellFill.value;
      if (!cell) return;
      cell.style.backgroundColor = inputCellFill.value;
      scheduleAutosave();
    });
    inputCellFill.addEventListener('change', () => {
      commitImmediateHistory();
    });

    document.getElementById('btnClearCellFill').addEventListener('click', () => {
      const cell = getActiveTableCell();
      if (!cell) return;
      commitImmediateHistory();
      cell.style.backgroundColor = '';
      cellFillSwatch.style.background = '#ffffff';
      commitImmediateHistory();
      scheduleAutosave(true);
      showToast('Cleared cell fill');
    });

    const selectTableBorderPreset = document.getElementById('selectTableBorderPreset');
    selectTableBorderPreset.addEventListener('change', () => {
      const val = selectTableBorderPreset.value;
      const cell = getActiveTableCell();
      selectTableBorderPreset.value = '';
      if (!val || !cell) return;
      commitImmediateHistory();
      const tbl = cell.closest('table');
      const rows = Array.from(tbl.querySelectorAll(':scope > tbody > tr, :scope > tr'));
      if (val === 'none') {
        tbl.style.border = 'none';
        rows.forEach((r) => Array.from(r.children).forEach((c) => { c.style.border = 'none'; }));
      } else if (val === 'all') {
        tbl.style.border = '1px solid #000000';
        rows.forEach((r) => Array.from(r.children).forEach((c) => { c.style.border = '1px solid #000000'; }));
      } else if (val === 'thick-outer') {
        tbl.style.border = '2px solid #000000';
        rows.forEach((r, ri) => Array.from(r.children).forEach((c, ci, arr) => {
          c.style.borderTop = ri === 0 ? '2px solid #000000' : '1px solid #000000';
          c.style.borderBottom = ri === rows.length - 1 ? '2px solid #000000' : '1px solid #000000';
          c.style.borderLeft = ci === 0 ? '2px solid #000000' : '1px solid #000000';
          c.style.borderRight = ci === arr.length - 1 ? '2px solid #000000' : '1px solid #000000';
        }));
      } else if (val === 'outer') {
        tbl.style.border = '1px solid #000000';
        rows.forEach((r, ri) => Array.from(r.children).forEach((c, ci, arr) => {
          c.style.borderTop = ri === 0 ? '1px solid #000000' : 'none';
          c.style.borderBottom = ri === rows.length - 1 ? '1px solid #000000' : 'none';
          c.style.borderLeft = ci === 0 ? '1px solid #000000' : 'none';
          c.style.borderRight = ci === arr.length - 1 ? '1px solid #000000' : 'none';
        }));
      }
      commitImmediateHistory();
      scheduleAutosave(true);
      showToast('Updated table borders');
    });

    // Header & Footer toggles
    document.getElementById('btnToggleHeader').addEventListener('click', () => {
      const willShow = docHeaderArea.hidden;
      docHeaderArea.hidden = !willShow;
      document.getElementById('btnToggleHeader').classList.toggle('active', willShow);
      if (willShow) {
        docHeaderInput.focus();
      } else {
        docLayout.headerText = '';
        docLayout.headerHtml = '';
        docHeaderInput.innerHTML = '';
        scheduleAutosave();
      }
    });

    document.getElementById('btnToggleFooter').addEventListener('click', () => {
      const willShow = docFooterArea.hidden;
      docFooterArea.hidden = !willShow;
      document.getElementById('btnToggleFooter').classList.toggle('active', willShow);
      if (willShow) {
        docFooterInput.focus();
      } else {
        docLayout.footerText = '';
        docLayout.footerHtml = '';
        docFooterInput.innerHTML = '';
        scheduleAutosave();
      }
    });

    docHeaderInput.addEventListener('input', () => {
      docLayout.headerText = (docHeaderInput.innerText || '').trim();
      docLayout.headerHtml = docHeaderInput.innerHTML;
      scheduleAutosave();
    });

    docFooterInput.addEventListener('input', () => {
      docLayout.footerText = (docFooterInput.innerText || '').trim();
      docLayout.footerHtml = docFooterInput.innerHTML;
      scheduleAutosave();
    });

    // Custom Margins Modal logic (supports cm and inches with exact OOXML twip conversion)
    const customMarginsModal = document.getElementById('customMarginsModal');
    const selectMarginUnit = document.getElementById('selectMarginUnit');
    const inputMarginTop = document.getElementById('inputMarginTop');
    const inputMarginBottom = document.getElementById('inputMarginBottom');
    const inputMarginLeft = document.getElementById('inputMarginLeft');
    const inputMarginRight = document.getElementById('inputMarginRight');
    const inputMarginHeader = document.getElementById('inputMarginHeader');
    const inputMarginFooter = document.getElementById('inputMarginFooter');

    function getActiveMarginsTwips() {
      if (docLayout.marginsTwips && typeof docLayout.marginsTwips.left === 'number') {
        return Object.assign({ header: 720, footer: 720 }, docLayout.marginsTwips);
      }
      const p = window.WordLiteExporter.MARGIN_PRESETS_TWIPS[docLayout.margins] || window.WordLiteExporter.MARGIN_PRESETS_TWIPS.normal;
      return { top: p.top, bottom: p.bottom, left: p.left, right: p.right, header: 720, footer: 720 };
    }

    function populateMarginInputs() {
      const tw = getActiveMarginsTwips();
      const divisor = selectMarginUnit.value === 'in' ? 1440 : 566.929;
      inputMarginTop.value = (tw.top / divisor).toFixed(2);
      inputMarginBottom.value = (tw.bottom / divisor).toFixed(2);
      inputMarginLeft.value = (tw.left / divisor).toFixed(2);
      inputMarginRight.value = (tw.right / divisor).toFixed(2);
      inputMarginHeader.value = ((tw.header || 720) / divisor).toFixed(2);
      inputMarginFooter.value = ((tw.footer || 720) / divisor).toFixed(2);
    }

    function openCustomMarginsModal() {
      populateMarginInputs();
      customMarginsModal.hidden = false;
      inputMarginTop.focus();
    }

    function closeCustomMarginsModal() {
      customMarginsModal.hidden = true;
      selectMargins.value = docLayout.margins;
    }

    selectMarginUnit.addEventListener('change', populateMarginInputs);
    document.getElementById('btnCustomMargins').addEventListener('click', openCustomMarginsModal);
    document.getElementById('btnCloseMarginsModal').addEventListener('click', closeCustomMarginsModal);
    document.getElementById('btnCancelMargins').addEventListener('click', closeCustomMarginsModal);
    customMarginsModal.addEventListener('click', (e) => {
      if (e.target === customMarginsModal) closeCustomMarginsModal();
    });

    document.getElementById('btnApplyMargins').addEventListener('click', () => {
      const mult = selectMarginUnit.value === 'in' ? 1440 : 566.929;
      const toTwips = (el, fallback) => {
        const v = parseFloat(el.value);
        return isNaN(v) || v < 0 ? fallback : Math.round(v * mult);
      };
      docLayout.margins = 'custom';
      docLayout.marginsTwips = {
        top: toTwips(inputMarginTop, 1440),
        bottom: toTwips(inputMarginBottom, 1440),
        left: toTwips(inputMarginLeft, 1440),
        right: toTwips(inputMarginRight, 1440),
        header: toTwips(inputMarginHeader, 720),
        footer: toTwips(inputMarginFooter, 720)
      };
      customMarginsModal.hidden = true;
      applyLayoutToCanvas();
      scheduleAutosave();
      showToast('Custom page margins applied');
    });

    // Layout Tab dropdowns
    selectMargins.addEventListener('change', () => {
      if (selectMargins.value === 'custom') {
        openCustomMarginsModal();
        return;
      }
      docLayout.margins = selectMargins.value;
      docLayout.marginsTwips = null;
      applyLayoutToCanvas();
      commitImmediateHistory();
      scheduleAutosave(true);
    });

    selectOrientation.addEventListener('change', () => {
      docLayout.orientation = selectOrientation.value;
      applyLayoutToCanvas();
      commitImmediateHistory();
      scheduleAutosave(true);
    });

    selectPageSize.addEventListener('change', () => {
      docLayout.pageSize = selectPageSize.value;
      docLayout.pageSizeTwips = null;
      applyLayoutToCanvas();
      commitImmediateHistory();
      scheduleAutosave(true);
    });

    selectColumns.addEventListener('change', () => {
      docLayout.columns = parseInt(selectColumns.value, 10) || 1;
      applyLayoutToCanvas();
      commitImmediateHistory();
      scheduleAutosave(true);
    });

    selectLineSpacing.addEventListener('change', () => {
      docLayout.lineSpacing = parseFloat(selectLineSpacing.value) || 1.15;
      applyLayoutToCanvas();
      commitImmediateHistory();
      scheduleAutosave(true);
    });

    selectSpaceBefore.addEventListener('change', () => {
      docLayout.spaceBefore = parseInt(selectSpaceBefore.value, 10) || 0;
      applyLayoutToCanvas();
      commitImmediateHistory();
      scheduleAutosave(true);
    });

    selectSpaceAfter.addEventListener('change', () => {
      const parsed = parseInt(selectSpaceAfter.value, 10);
      docLayout.spaceAfter = Number.isNaN(parsed) ? 8 : parsed;
      applyLayoutToCanvas();
      commitImmediateHistory();
      scheduleAutosave(true);
    });

    document.getElementById('btnResetLayout').addEventListener('click', () => {
      docLayout = {
        ...DEFAULT_LAYOUT,
        headerText: docLayout.headerText,
        footerText: docLayout.footerText,
        headerHtml: docLayout.headerHtml,
        footerHtml: docLayout.footerHtml
      };
      applyLayoutToCanvas();
      scheduleAutosave();
      showToast('Page layout reset to Word defaults');
    });

    // Review Tab actions
    document.getElementById('btnReviewNewComment').addEventListener('click', () => {
      commentsManager.startNewComment(savedSelectionRange);
      hideFloatingToolbar();
    });

    document.getElementById('btnReviewTogglePane').addEventListener('click', () => {
      commentsManager.toggleSidebar();
    });

    document.getElementById('btnReviewWordCount').addEventListener('click', () => {
      const text = (editorEl.innerText || '').trim();
      const words = text ? text.split(/\s+/).filter(Boolean).length : 0;
      const chars = text.length;
      const commentCount = commentsManager.getComments().length;
      showToast(`${words.toLocaleString()} words \u00b7 ${chars.toLocaleString()} characters \u00b7 ${commentCount} comments`);
    });

    document.getElementById('btnReviewExportDocx').addEventListener('click', () => {
      handleExport('docx');
    });
  }

  /* ========================================================================
     Theme (Light / Dark UI)
     ======================================================================== */
  function initTheme() {
    let savedTheme = null;
    try {
      savedTheme = localStorage.getItem('wordlite_theme');
    } catch (_e) {}
    if (savedTheme === 'dark') {
      document.documentElement.setAttribute('data-theme', 'dark');
    }
    document.getElementById('btnThemeToggle').addEventListener('click', () => {
      const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
      if (isDark) {
        document.documentElement.removeAttribute('data-theme');
        try {
          localStorage.setItem('wordlite_theme', 'light');
        } catch (_e) {}
      } else {
        document.documentElement.setAttribute('data-theme', 'dark');
        try {
          localStorage.setItem('wordlite_theme', 'dark');
        } catch (_e) {}
      }
    });
  }

  /* ========================================================================
     Header Actions: Open, New, Download, Banner, Sample
     ======================================================================== */
  function bindHeaderActions() {
    docTitleInput.addEventListener('input', scheduleAutosave);

    document.getElementById('btnOpenFile').addEventListener('click', () => {
      fileInput.value = '';
      fileInput.click();
    });

    fileInput.addEventListener('change', (e) => {
      const file = e.target.files && e.target.files[0];
      if (file) openDocumentFile(file);
    });

    document.getElementById('btnNewDoc').addEventListener('click', () => {
      const hasContent = (editorEl.innerText || '').trim().length > 0 || commentsManager.getComments().length > 0;
      if (hasContent && !window.confirm('Start a new blank document? Unexported changes will be replaced.')) {
        return;
      }
      docTitleInput.value = 'Untitled Document';
      fileFormatBadge.textContent = '.docx';
      editorEl.innerHTML = '<p><br></p>';
      docLayout = { ...DEFAULT_LAYOUT };
      applyLayoutToCanvas();
      commentsManager.setComments([]);
      hideBanner();
      updateDocumentStats();
      scheduleAutosave();
      editorEl.focus();
      showToast('Created new blank document');
    });

    document.getElementById('btnLoadSample').addEventListener('click', () => {
      loadSampleDocument(true);
    });

    document.getElementById('btnCloseBanner').addEventListener('click', hideBanner);

    downloadMenuBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      const willOpen = downloadDropdown.hidden;
      downloadDropdown.hidden = !willOpen;
      downloadMenuBtn.setAttribute('aria-expanded', String(willOpen));
    });

    document.addEventListener('click', (e) => {
      if (!downloadDropdown.hidden && !e.target.closest('.dropdown-wrap')) {
        downloadDropdown.hidden = true;
        downloadMenuBtn.setAttribute('aria-expanded', 'false');
      }
    });

    downloadDropdown.querySelectorAll('[data-export]').forEach((item) => {
      item.addEventListener('click', async () => {
        const format = item.dataset.export;
        downloadDropdown.hidden = true;
        downloadMenuBtn.setAttribute('aria-expanded', 'false');
        await handleExport(format);
      });
    });
  }

  async function openDocumentFile(file) {
    try {
      showToast(`Opening "${file.name}"...`);
      const result = await window.WordLiteParser.parseFile(file);
      const baseName = file.name.replace(/\.[^.]+$/, '') || 'Untitled Document';
      docTitleInput.value = baseName;
      fileFormatBadge.textContent = result.format || '.docx';
      editorEl.innerHTML = result.html || '<p><br></p>';
      activeTableCell = null;
      wasInTable = false;
      selectImageElement(null);
      updateContextualState(null);
      docLayout = Object.assign({ ...DEFAULT_LAYOUT }, result.layout || {});
      applyLayoutToCanvas();
      commentsManager.setComments(result.comments || []);

      if (result.notice) {
        showBanner(result.notice);
      } else {
        hideBanner();
      }

      updateDocumentStats();
      scheduleAutosave();
      historyStack = [];
      historyIndex = -1;
      pushHistorySnapshot(true);
      showToast(`Loaded "${file.name}"`);
    } catch (err) {
      console.error(err);
      showToast(err.message || 'Failed to open document.', true);
    }
  }

  async function handleExport(format) {
    const title = docTitleInput.value.trim() || 'Untitled Document';
    const comments = commentsManager.getComments();

    try {
      if (format === 'docx') {
        await window.WordLiteExporter.exportToDocx(editorEl, comments, title, docLayout);
        showToast(`Downloaded "${title}.docx"`);
      } else if (format === 'doc') {
        window.WordLiteExporter.exportToDoc(editorEl, comments, title, docLayout);
        showToast(`Downloaded "${title}.doc"`);
      } else if (format === 'html') {
        window.WordLiteExporter.exportToHtml(editorEl, comments, title, docLayout);
        showToast(`Downloaded "${title}.html"`);
      } else if (format === 'print') {
        window.print();
      }
    } catch (err) {
      console.error(err);
      showToast(err.message || 'Export failed.', true);
    }
  }

  /* ========================================================================
     Formatting Toolbar (Home & Insert Controls)
     ======================================================================== */
  function saveCurrentSelection() {
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0 && editorEl.contains(sel.anchorNode)) {
      savedSelectionRange = sel.getRangeAt(0).cloneRange();
    }
  }

  function restoreSavedSelection() {
    if (!savedSelectionRange) return;
    const sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(savedSelectionRange);
  }

  function execFormat(cmd, value) {
    commitImmediateHistory();
    editorEl.focus();
    restoreSavedSelection();
    document.execCommand(cmd, false, value === undefined ? null : value);
    saveCurrentSelection();
    syncToolbarState();
    commitImmediateHistory();
    updateDocumentStats();
    scheduleAutosave(true);
  }

  function applyInlineStyle(prop, value) {
    editorEl.focus();
    restoreSavedSelection();
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return;
    const range = sel.getRangeAt(0);

    if (range.collapsed) {
      const span = document.createElement('span');
      span.style[prop] = value;
      span.innerHTML = '&#8203;';
      range.insertNode(span);
      const newRange = document.createRange();
      newRange.setStart(span.firstChild, 1);
      newRange.collapse(true);
      sel.removeAllRanges();
      sel.addRange(newRange);
    } else {
      const marker = '__wordlite_style_marker__';
      document.execCommand('fontName', false, marker);
      editorEl.querySelectorAll('span, font').forEach((el) => {
        const isMarked =
          (el.style && el.style.fontFamily && el.style.fontFamily.includes(marker)) ||
          (el.getAttribute('face') === marker);
        if (isMarked) {
          if (el.tagName === 'FONT') {
            el.removeAttribute('face');
          } else {
            el.style.fontFamily = '';
          }
          el.style[prop] = value;
        }
      });
    }

    saveCurrentSelection();
    commitImmediateHistory();
    scheduleAutosave(true);
  }

  function bindToolbarActions() {
    document.querySelectorAll('.tool-btn, .ft-btn').forEach((btn) => {
      btn.addEventListener('mousedown', (e) => {
        e.preventDefault();
        saveCurrentSelection();
      });
    });

    document.querySelectorAll('[data-cmd]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const cmd = btn.dataset.cmd;
        if (cmd === 'undo') {
          performUndo();
        } else if (cmd === 'redo') {
          performRedo();
        } else {
          execFormat(cmd);
        }
      });
    });

    selectBlockStyle.addEventListener('focus', saveCurrentSelection);
    selectBlockStyle.addEventListener('change', () => {
      execFormat('formatBlock', '<' + selectBlockStyle.value + '>');
    });

    selectFontFamily.addEventListener('focus', saveCurrentSelection);
    selectFontFamily.addEventListener('change', () => {
      applyInlineStyle('fontFamily', selectFontFamily.value);
    });

    selectFontSize.addEventListener('focus', saveCurrentSelection);
    selectFontSize.addEventListener('change', () => {
      applyInlineStyle('fontSize', selectFontSize.value);
    });

    inputTextColor.addEventListener('focus', saveCurrentSelection);
    inputTextColor.addEventListener('input', () => {
      textColorSwatch.style.background = inputTextColor.value;
      execFormat('foreColor', inputTextColor.value);
    });

    inputHighlightColor.addEventListener('focus', saveCurrentSelection);
    inputHighlightColor.addEventListener('input', () => {
      highlightColorSwatch.style.background = inputHighlightColor.value;
      execFormat('hiliteColor', inputHighlightColor.value);
    });

    document.getElementById('btnClearHighlight').addEventListener('click', () => {
      execFormat('hiliteColor', 'transparent');
    });

    // Insert Blank Table Helper + Visual 10x8 Grid Picker + Custom Insert Table Dialog
    function insertBlankTable(rows, cols) {
      const rCount = Math.min(100, Math.max(1, parseInt(rows, 10) || 3));
      const cCount = Math.min(30, Math.max(1, parseInt(cols, 10) || 3));
      const evenPct = (100 / cCount).toFixed(2);
      let colgroup = '<colgroup>';
      for (let c = 0; c < cCount; c++) colgroup += `<col style="width:${evenPct}%">`;
      colgroup += '</colgroup>';

      let bodyRows = '';
      for (let r = 0; r < rCount; r++) {
        let cells = '';
        for (let c = 0; c < cCount; c++) cells += '<td><p><br></p></td>';
        bodyRows += `<tr>${cells}</tr>`;
      }

      const tableHtml = `<table class="word-tbl" style="width:100%;border-collapse:collapse;table-layout:fixed">${colgroup}<tbody>${bodyRows}</tbody></table><p><br></p>`;
      execFormat('insertHTML', tableHtml);
      showToast(`Inserted blank ${rCount} \u00d7 ${cCount} table (${rCount} rows, ${cCount} cols)`);
    }

    const btnInsertTableMenu = document.getElementById('btnInsertTableMenu');
    const tablePickerPopover = document.getElementById('tablePickerPopover');
    const tablePickerGrid = document.getElementById('tablePickerGrid');
    const tablePickerLabel = document.getElementById('tablePickerLabel');
    const insertTableModal = document.getElementById('insertTableModal');
    const inputModalTableRows = document.getElementById('inputModalTableRows');
    const inputModalTableCols = document.getElementById('inputModalTableCols');

    const GRID_MAX_ROWS = 10;
    const GRID_MAX_COLS = 8;
    const tpCells = [];

    function highlightTableGrid(rHover, cHover) {
      tpCells.forEach((cellEl) => {
        const r = parseInt(cellEl.dataset.r, 10);
        const c = parseInt(cellEl.dataset.c, 10);
        cellEl.classList.toggle('active', r <= rHover && c <= cHover);
      });
      if (rHover > 0 && cHover > 0) {
        tablePickerLabel.textContent = `${rHover} \u00d7 ${cHover} Table (${rHover} Row${rHover > 1 ? 's' : ''} \u00d7 ${cHover} Col${cHover > 1 ? 's' : ''})`;
      } else {
        tablePickerLabel.textContent = 'Insert Table';
      }
    }

    function closeTablePicker() {
      tablePickerPopover.hidden = true;
      btnInsertTableMenu.setAttribute('aria-expanded', 'false');
      highlightTableGrid(0, 0);
    }

    for (let r = 1; r <= GRID_MAX_ROWS; r++) {
      for (let c = 1; c <= GRID_MAX_COLS; c++) {
        const sq = document.createElement('div');
        sq.className = 'tp-cell';
        sq.dataset.r = String(r);
        sq.dataset.c = String(c);
        sq.addEventListener('mouseenter', () => highlightTableGrid(r, c));
        sq.addEventListener('mousedown', (e) => e.preventDefault());
        sq.addEventListener('click', () => {
          closeTablePicker();
          insertBlankTable(r, c);
        });
        tablePickerGrid.appendChild(sq);
        tpCells.push(sq);
      }
    }

    tablePickerGrid.addEventListener('mouseleave', () => highlightTableGrid(0, 0));

    btnInsertTableMenu.addEventListener('click', (e) => {
      e.stopPropagation();
      saveCurrentSelection();
      const willOpen = tablePickerPopover.hidden;
      if (!willOpen) {
        closeTablePicker();
        return;
      }
      const rect = btnInsertTableMenu.getBoundingClientRect();
      const left = Math.min(window.innerWidth - 234, Math.max(8, rect.left));
      tablePickerPopover.style.top = `${rect.bottom + 6}px`;
      tablePickerPopover.style.left = `${left}px`;
      tablePickerPopover.hidden = false;
      btnInsertTableMenu.setAttribute('aria-expanded', 'true');
      highlightTableGrid(0, 0);
    });

    document.addEventListener('click', (e) => {
      if (!tablePickerPopover.hidden && !e.target.closest('#tablePickerPopover') && !e.target.closest('#btnInsertTableMenu')) {
        closeTablePicker();
      }
    });

    function closeInsertTableModal() {
      insertTableModal.hidden = true;
    }

    document.getElementById('btnOpenInsertTableModal').addEventListener('click', () => {
      closeTablePicker();
      insertTableModal.hidden = false;
      inputModalTableRows.focus();
      inputModalTableRows.select();
    });

    document.getElementById('btnCloseInsertTableModal').addEventListener('click', closeInsertTableModal);
    document.getElementById('btnCancelInsertTable').addEventListener('click', closeInsertTableModal);
    insertTableModal.addEventListener('click', (e) => {
      if (e.target === insertTableModal) closeInsertTableModal();
    });

    document.getElementById('btnConfirmInsertTable').addEventListener('click', () => {
      const r = parseInt(inputModalTableRows.value, 10) || 5;
      const c = parseInt(inputModalTableCols.value, 10) || 5;
      closeInsertTableModal();
      insertBlankTable(r, c);
    });

    [inputModalTableRows, inputModalTableCols].forEach((inp) => {
      inp.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') {
          e.preventDefault();
          document.getElementById('btnConfirmInsertTable').click();
        }
      });
    });

    // Insert Image
    document.getElementById('btnInsertImage').addEventListener('click', () => {
      saveCurrentSelection();
      imageInsertInput.value = '';
      imageInsertInput.click();
    });

    imageInsertInput.addEventListener('change', (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        const safeAlt = window.WordLiteParser.escapeHtml(file.name);
        if (replacingImageTarget) {
          replacingImageTarget.src = reader.result;
          replacingImageTarget.alt = file.name;
          replacingImageTarget = null;
          scheduleAutosave();
          showToast('Picture replaced');
        } else {
          execFormat('insertHTML', `<img src="${reader.result}" alt="${safeAlt}" />`);
          showToast('Image inserted');
        }
      };
      reader.readAsDataURL(file);
    });

    // Insert Link
    document.getElementById('btnInsertLink').addEventListener('click', () => {
      saveCurrentSelection();
      const url = window.prompt('Enter link URL (https://...):', 'https://');
      if (url && url.trim()) {
        const cleanUrl = /^https?:\/\//i.test(url.trim()) ? url.trim() : 'https://' + url.trim();
        execFormat('createLink', cleanUrl);
      }
    });

    document.getElementById('btnAddCommentToolbar').addEventListener('click', () => {
      commentsManager.startNewComment(savedSelectionRange);
      hideFloatingToolbar();
    });

    document.getElementById('ftHighlightBtn').addEventListener('click', () => {
      execFormat('hiliteColor', inputHighlightColor.value || '#FEF08A');
      hideFloatingToolbar();
    });

    document.getElementById('ftCommentBtn').addEventListener('click', () => {
      commentsManager.startNewComment(savedSelectionRange);
      hideFloatingToolbar();
    });
  }

  function syncToolbarState() {
    const commands = ['bold', 'italic', 'underline', 'strikeThrough', 'superscript', 'subscript', 'justifyLeft', 'justifyCenter', 'justifyRight', 'justifyFull', 'insertUnorderedList', 'insertOrderedList'];
    commands.forEach((cmd) => {
      let active = false;
      try {
        active = document.queryCommandState(cmd);
      } catch (_e) {}
      document.querySelectorAll(`.tool-btn[data-cmd="${cmd}"]`).forEach((btn) => {
        btn.classList.toggle('active', active);
      });
    });

    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0 && editorEl.contains(sel.anchorNode)) {
      let node = sel.anchorNode.nodeType === Node.ELEMENT_NODE ? sel.anchorNode : sel.anchorNode.parentElement;
      const block = node && node.closest('h1, h2, h3, h4, blockquote, p');
      if (block) {
        const tag = block.tagName.toUpperCase();
        if ([...selectBlockStyle.options].some((o) => o.value === tag)) {
          selectBlockStyle.value = tag;
        }
      }
      if (node) {
        const computed = window.getComputedStyle(node);
        const ptSize = Math.round(parseFloat(computed.fontSize) * 0.75) + 'pt';
        if ([...selectFontSize.options].some((o) => o.value === ptSize)) {
          selectFontSize.value = ptSize;
        }
      }
    }
  }

  /* ========================================================================
     Contextual Ribbons: Table Tools & Picture Format
     ======================================================================== */
  function selectImageElement(imgEl) {
    if (selectedImage && selectedImage !== imgEl) {
      selectedImage.classList.remove('img-selected');
    }
    selectedImage = imgEl || null;
    if (selectedImage) {
      selectedImage.classList.add('img-selected');
      tabPictureTools.hidden = false;
      const wInput = document.getElementById('inputImgWidthPx');
      const wPx = selectedImage.clientWidth || parseFloat(selectedImage.style.width) || 200;
      wInput.value = (wPx / PX_PER_CM).toFixed(2);
      document.getElementById('btnImgBorder').classList.toggle('active', Boolean(selectedImage.style.border && selectedImage.style.border !== 'none'));
      document.getElementById('btnImgRounded').classList.toggle('active', selectedImage.style.borderRadius === '8px');
      activateRibbonTab('picture');
    } else {
      tabPictureTools.hidden = true;
      if (getActiveRibbonTab() === 'picture') {
        activateRibbonTab('home');
      }
    }
  }

  function updateContextualState(explicitCell) {
    let inTableCell = explicitCell && editorEl.contains(explicitCell) ? explicitCell : null;
    if (!inTableCell) {
      const sel = window.getSelection();
      if (sel && sel.rangeCount > 0 && editorEl.contains(sel.anchorNode)) {
        const node = sel.anchorNode.nodeType === Node.ELEMENT_NODE ? sel.anchorNode : sel.anchorNode.parentElement;
        inTableCell = node ? node.closest('td, th') : null;
      }
    }

    if (inTableCell) {
      activeTableCell = inTableCell;
      tabTableTools.hidden = false;
      tabTableTools.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      const tr = inTableCell.closest('tr');
      const vAlign = inTableCell.style.verticalAlign || 'top';
      const firstBlock = inTableCell.querySelector('p, h1, h2, h3, h4, div');
      const hAlign = (firstBlock && firstBlock.style.textAlign) || inTableCell.style.textAlign || 'left';
      document.querySelectorAll('.align-cell-btn').forEach((b) => {
        b.classList.toggle('active', b.dataset.cellValign === vAlign && b.dataset.cellHalign === hAlign);
      });
      const rhInput = document.getElementById('inputRowHeightPx');
      const exactTrTwips = tr ? parseInt(tr.getAttribute('data-tr-height') || '0', 10) : 0;
      if (exactTrTwips > 0) {
        rhInput.value = (exactTrTwips / TWIPS_PER_CM).toFixed(2);
      } else {
        const hPx = tr && tr.style.height ? parseFloat(tr.style.height) : (tr ? tr.getBoundingClientRect().height : 0);
        rhInput.value = hPx > 0 ? (hPx / PX_PER_CM).toFixed(2) : '';
      }
      const cwInput = document.getElementById('inputColWidthPx');
      const exactTcTwips = parseInt(inTableCell.getAttribute('data-tc-w') || '0', 10);
      if (exactTcTwips > 0) {
        cwInput.value = (exactTcTwips / TWIPS_PER_CM).toFixed(2);
      } else {
        const wPx = inTableCell.getBoundingClientRect().width;
        cwInput.value = wPx > 0 ? (wPx / PX_PER_CM).toFixed(2) : '';
      }
      const fillSwatch = document.getElementById('cellFillSwatch');
      if (fillSwatch) {
        fillSwatch.style.background = inTableCell.style.backgroundColor || '#ffffff';
      }
      if (!wasInTable && !selectedImage) {
        activateRibbonTab('table');
      }
      wasInTable = true;
    } else {
      wasInTable = false;
      // Keep Table tab visible if user is interacting with controls inside #ribbon-panel-table
      const activeEl = document.activeElement;
      if (activeEl && activeEl.closest && activeEl.closest('#ribbon-panel-table')) return;
      activeTableCell = null;
      tabTableTools.hidden = true;
      if (getActiveRibbonTab() === 'table') {
        activateRibbonTab('home');
      }
    }
  }

  function bindContextualRibbons() {
    // Tapping/clicking an image or table in the document, header, or footer opens its contextual ribbon
    [editorEl, docHeaderInput, docFooterInput].forEach((zone) => {
      zone.addEventListener('pointerdown', (e) => {
        const img = e.target.closest('img');
        if (img) return;
        const cell = zone === editorEl ? e.target.closest('td, th') : null;
        if (cell) {
          updateContextualState(cell);
        }
      });

      zone.addEventListener('click', (e) => {
        const img = e.target.closest('img');
        if (img) {
          selectImageElement(img);
          return;
        }
        if (selectedImage) {
          selectImageElement(null);
        }
        const cell = zone === editorEl ? e.target.closest('td, th') : null;
        updateContextualState(cell);
      });
    });

    // Clicking outside canvas & ribbon deselects image
    document.addEventListener('click', (e) => {
      if (selectedImage && !e.target.closest('img') && !e.target.closest('.ribbon-shell')) {
        selectImageElement(null);
      }
    });

    // Picture Format controls
    document.querySelectorAll('[data-img-pct]').forEach((btn) => {
      btn.addEventListener('click', () => {
        if (!selectedImage) return;
        const pct = parseInt(btn.dataset.imgPct, 10);
        const containerW = editorEl.clientWidth ? editorEl.clientWidth - 140 : 620;
        const targetPx = Math.max(24, Math.round((containerW * pct) / 100));
        selectedImage.style.width = `${targetPx}px`;
        selectedImage.style.height = 'auto';
        document.getElementById('inputImgWidthPx').value = (targetPx / PX_PER_CM).toFixed(2);
        syncHfIfNeeded(selectedImage);
        scheduleAutosave();
      });
    });

    document.getElementById('inputImgWidthPx').addEventListener('change', (e) => {
      if (!selectedImage) return;
      commitImmediateHistory();
      const cm = Math.max(0.4, Math.min(30, parseFloat(e.target.value) || 4));
      const px = Math.round(cm * PX_PER_CM);
      selectedImage.style.width = `${px}px`;
      selectedImage.style.height = 'auto';
      e.target.value = cm.toFixed(2);
      syncHfIfNeeded(selectedImage);
      scheduleAutosave(true);
    });

    document.getElementById('btnImgResetSize').addEventListener('click', () => {
      if (!selectedImage) return;
      commitImmediateHistory();
      selectedImage.style.width = '';
      selectedImage.style.height = 'auto';
      const wPx = selectedImage.clientWidth || selectedImage.naturalWidth || 200;
      document.getElementById('inputImgWidthPx').value = (wPx / PX_PER_CM).toFixed(2);
      syncHfIfNeeded(selectedImage);
      scheduleAutosave(true);
    });

    document.querySelectorAll('[data-img-align]').forEach((btn) => {
      btn.addEventListener('click', () => {
        if (!selectedImage) return;
        const block = selectedImage.closest('p, div, td, th');
        if (block && block !== editorEl) {
          block.style.textAlign = btn.dataset.imgAlign;
        }
        syncHfIfNeeded(selectedImage);
        scheduleAutosave();
      });
    });

    document.getElementById('btnImgBorder').addEventListener('click', (e) => {
      if (!selectedImage) return;
      const hasBorder = Boolean(selectedImage.style.border && selectedImage.style.border !== 'none');
      selectedImage.style.border = hasBorder ? 'none' : '1.5px solid #94a3b8';
      e.currentTarget.classList.toggle('active', !hasBorder);
      syncHfIfNeeded(selectedImage);
      scheduleAutosave();
    });

    document.getElementById('btnImgRounded').addEventListener('click', (e) => {
      if (!selectedImage) return;
      const isRounded = selectedImage.style.borderRadius === '8px';
      selectedImage.style.borderRadius = isRounded ? '2px' : '8px';
      e.currentTarget.classList.toggle('active', !isRounded);
      syncHfIfNeeded(selectedImage);
      scheduleAutosave();
    });

    document.getElementById('btnImgReplace').addEventListener('click', () => {
      if (!selectedImage) return;
      replacingImageTarget = selectedImage;
      imageInsertInput.value = '';
      imageInsertInput.click();
    });

    document.getElementById('btnImgDelete').addEventListener('click', () => {
      if (!selectedImage) return;
      const target = selectedImage;
      selectImageElement(null);
      const inHeader = docHeaderInput.contains(target);
      const inFooter = docFooterInput.contains(target);
      target.remove();
      if (inHeader) {
        docLayout.headerHtml = docHeaderInput.innerHTML;
        docLayout.headerText = (docHeaderInput.innerText || '').trim();
      } else if (inFooter) {
        docLayout.footerHtml = docFooterInput.innerHTML;
        docLayout.footerText = (docFooterInput.innerText || '').trim();
      }
      scheduleAutosave();
      showToast('Picture deleted');
    });

    function syncHfIfNeeded(img) {
      if (docHeaderInput.contains(img)) {
        docLayout.headerHtml = docHeaderInput.innerHTML;
      } else if (docFooterInput.contains(img)) {
        docLayout.footerHtml = docFooterInput.innerHTML;
      }
      commitImmediateHistory();
    }
  }

  /* ========================================================================
     Selection Tracking & Floating Toolbar
     ======================================================================== */
  function bindSelectionAndFloatingBar() {
    editorEl.addEventListener('input', () => {
      updateDocumentStats();
      scheduleAutosave();
    });

    editorEl.addEventListener('keyup', () => {
      saveCurrentSelection();
      syncToolbarState();
      updateFloatingToolbar();
    });

    editorEl.addEventListener('mouseup', () => {
      saveCurrentSelection();
      syncToolbarState();
      setTimeout(updateFloatingToolbar, 10);
    });

    document.addEventListener('selectionchange', () => {
      const sel = window.getSelection();
      if (sel && sel.rangeCount > 0 && editorEl.contains(sel.anchorNode)) {
        saveCurrentSelection();
        syncToolbarState();
        updateFloatingToolbar();
        updateContextualState();
      } else {
        hideFloatingToolbar();
      }
    });

    document.getElementById('canvasContainer').addEventListener('scroll', hideFloatingToolbar);
  }

  function updateFloatingToolbar() {
    const sel = window.getSelection();
    if (!sel || sel.isCollapsed || sel.rangeCount === 0 || !editorEl.contains(sel.anchorNode)) {
      hideFloatingToolbar();
      return;
    }

    const text = sel.toString().trim();
    if (!text) {
      hideFloatingToolbar();
      return;
    }

    const range = sel.getRangeAt(0);
    const rect = range.getBoundingClientRect();
    if (!rect || (rect.width === 0 && rect.height === 0)) {
      hideFloatingToolbar();
      return;
    }

    const top = Math.max(64, rect.top - 10);
    const left = Math.min(window.innerWidth - 110, Math.max(110, rect.left + rect.width / 2));

    floatingToolbar.style.top = `${top}px`;
    floatingToolbar.style.left = `${left}px`;
    floatingToolbar.hidden = false;
  }

  function hideFloatingToolbar() {
    floatingToolbar.hidden = true;
  }

  /* ========================================================================
     Drag & Drop File Open
     ======================================================================== */
  function bindDragAndDrop() {
    let dragCounter = 0;

    window.addEventListener('dragenter', (e) => {
      if (e.dataTransfer && e.dataTransfer.types.includes('Files')) {
        e.preventDefault();
        dragCounter++;
        dropOverlay.hidden = false;
      }
    });

    window.addEventListener('dragover', (e) => {
      if (e.dataTransfer && e.dataTransfer.types.includes('Files')) {
        e.preventDefault();
      }
    });

    window.addEventListener('dragleave', () => {
      dragCounter = Math.max(0, dragCounter - 1);
      if (dragCounter === 0) dropOverlay.hidden = true;
    });

    window.addEventListener('drop', (e) => {
      e.preventDefault();
      dragCounter = 0;
      dropOverlay.hidden = true;
      const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      if (file) openDocumentFile(file);
    });
  }

  /* ========================================================================
     Keyboard Shortcuts & Zoom & Stats
     ======================================================================== */
  function bindKeyboardShortcuts() {
    document.addEventListener('keydown', (e) => {
      const mod = e.ctrlKey || e.metaKey;
      const key = e.key.toLowerCase();
      const target = e.target;
      const isTextInput = target && (
        target.tagName === 'TEXTAREA' ||
        (target.tagName === 'INPUT' && target.type !== 'color' && target.type !== 'file' && target.type !== 'checkbox' && target.type !== 'radio')
      );
      const inEditor = editorEl.contains(target);

      // Escape: close dialogs/menus or deselect selected image
      if (e.key === 'Escape') {
        const marginsModal = document.getElementById('customMarginsModal');
        if (marginsModal && !marginsModal.hidden) {
          marginsModal.hidden = true;
          return;
        }
        const tblModal = document.getElementById('insertTableModal');
        if (tblModal && !tblModal.hidden) {
          tblModal.hidden = true;
          return;
        }
        const tblPopover = document.getElementById('tablePickerPopover');
        if (tblPopover && !tblPopover.hidden) {
          tblPopover.hidden = true;
          return;
        }
        if (!downloadDropdown.hidden) {
          downloadDropdown.hidden = true;
          downloadMenuBtn.setAttribute('aria-expanded', 'false');
          return;
        }
        if (selectedImage) {
          selectImageElement(null);
          return;
        }
      }

      // Delete / Backspace on a selected image
      if ((e.key === 'Delete' || e.key === 'Backspace') && selectedImage && !isTextInput) {
        e.preventDefault();
        document.getElementById('btnImgDelete').click();
        return;
      }

      // Tab / Shift+Tab inside a table cell moves to next/previous cell (just like Microsoft Word)
      if (e.key === 'Tab' && inEditor) {
        const cell = getActiveTableCell();
        if (cell) {
          e.preventDefault();
          const tbl = cell.closest('table');
          const allCells = Array.from(tbl.querySelectorAll('td, th'));
          const idx = allCells.indexOf(cell);
          const nextIdx = e.shiftKey ? idx - 1 : idx + 1;
          if (nextIdx >= 0 && nextIdx < allCells.length) {
            const targetCell = allCells[nextIdx];
            const range = document.createRange();
            range.selectNodeContents(targetCell);
            range.collapse(true);
            const sel = window.getSelection();
            sel.removeAllRanges();
            sel.addRange(range);
            updateContextualState(targetCell);
          }
          return;
        }
      }

      if (!mod) return;

      // Global File & Review Shortcuts
      if (key === 's') {
        e.preventDefault();
        handleExport('docx');
        return;
      }
      if (key === 'o') {
        e.preventDefault();
        fileInput.value = '';
        fileInput.click();
        return;
      }
      if (key === 'p') {
        e.preventDefault();
        window.print();
        return;
      }
      if (e.altKey && key === 'm') {
        e.preventDefault();
        saveCurrentSelection();
        commentsManager.startNewComment(savedSelectionRange);
        return;
      }

      // Do not hijack native text-input shortcuts inside plain text inputs/textareas
      if (isTextInput) return;

      // Undo / Redo (Ctrl/Cmd+Z, Ctrl/Cmd+Y, Ctrl/Cmd+Shift+Z)
      if (key === 'z' && !e.shiftKey) {
        e.preventDefault();
        performUndo();
        return;
      }
      if (key === 'y' || (key === 'z' && e.shiftKey)) {
        e.preventDefault();
        performRedo();
        return;
      }

      if (!inEditor) return;

      // Word Formatting, Alignment, Lists & Insert Shortcuts
      if (key === 'b' && !e.shiftKey) {
        e.preventDefault();
        execFormat('bold');
      } else if (key === 'i' && !e.shiftKey) {
        e.preventDefault();
        execFormat('italic');
      } else if (key === 'u' && !e.shiftKey) {
        e.preventDefault();
        execFormat('underline');
      } else if (key === 'x' && e.shiftKey) {
        e.preventDefault();
        execFormat('strikeThrough');
      } else if ((e.key === '+' || e.key === '=') && e.shiftKey) {
        e.preventDefault();
        execFormat('superscript');
      } else if (e.key === '=' && !e.shiftKey) {
        e.preventDefault();
        execFormat('subscript');
      } else if (e.key === '\\') {
        e.preventDefault();
        execFormat('removeFormat');
      } else if (key === 'l' && e.shiftKey) {
        e.preventDefault();
        execFormat('insertUnorderedList');
      } else if (e.key === '7' && e.shiftKey) {
        e.preventDefault();
        execFormat('insertOrderedList');
      } else if (key === 'l' && !e.shiftKey) {
        e.preventDefault();
        execFormat('justifyLeft');
      } else if (key === 'e' && !e.shiftKey) {
        e.preventDefault();
        execFormat('justifyCenter');
      } else if (key === 'r' && !e.shiftKey) {
        e.preventDefault();
        execFormat('justifyRight');
      } else if (key === 'j' && !e.shiftKey) {
        e.preventDefault();
        execFormat('justifyFull');
      } else if (key === 'k' && !e.shiftKey) {
        e.preventDefault();
        document.getElementById('btnInsertLink').click();
      } else if (e.key === 'Enter' && !e.shiftKey) {
        e.preventDefault();
        document.getElementById('btnInsertPageBreak').click();
      }
    });
  }

  function bindZoomControls() {
    function applyZoom(val) {
      currentZoom = Math.min(150, Math.max(60, val));
      zoomLabel.textContent = `${currentZoom}%`;
      paperWrapper.style.transform = currentZoom === 100 ? '' : `scale(${currentZoom / 100})`;
    }

    document.getElementById('btnZoomIn').addEventListener('click', () => applyZoom(currentZoom + 10));
    document.getElementById('btnZoomOut').addEventListener('click', () => applyZoom(currentZoom - 10));
    document.getElementById('btnZoomReset').addEventListener('click', () => applyZoom(100));
  }

  function updateDocumentStats() {
    const text = (editorEl.innerText || '').trim();
    const words = text ? text.split(/\s+/).filter(Boolean).length : 0;
    const chars = text.length;
    const readMins = Math.max(1, Math.ceil(words / 200));

    document.getElementById('statWords').textContent = `${words.toLocaleString()} ${words === 1 ? 'word' : 'words'}`;
    document.getElementById('statChars').textContent = `${chars.toLocaleString()} ${chars === 1 ? 'character' : 'characters'}`;
    document.getElementById('statReadTime').textContent = `${readMins} min read`;
  }

  /* ========================================================================
     UI Helpers: Banner & Toast
     ======================================================================== */
  function showBanner(message) {
    docInfoBannerText.textContent = message;
    docInfoBanner.hidden = false;
  }

  function hideBanner() {
    docInfoBanner.hidden = true;
  }

  function showToast(message, isError) {
    const container = document.getElementById('toastContainer');
    const toast = document.createElement('div');
    toast.className = 'toast' + (isError ? ' toast-error' : '');
    toast.textContent = message;
    container.appendChild(toast);
    setTimeout(() => {
      toast.style.opacity = '0';
      toast.style.transition = 'opacity 250ms ease';
      setTimeout(() => toast.remove(), 260);
    }, 2600);
  }

  init();
})();
