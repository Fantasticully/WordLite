/**
 * WordLite Comments Manager
 * Handles anchored inline comments, general comments, replies, resolve/reopen,
 * filtering, and bidirectional highlight synchronization with the editor.
 */
(function (global) {
  'use strict';

  class CommentsManager {
    constructor(opts) {
      this.editorEl = opts.editorEl;
      this.sidebarEl = opts.sidebarEl;
      this.backdropEl = opts.backdropEl;
      this.listEl = opts.listEl;
      this.composerEl = opts.composerEl;
      this.composerQuoteEl = opts.composerQuoteEl;
      this.composerTextarea = opts.composerTextarea;
      this.authorInput = opts.authorInput;
      this.countBadgeEl = opts.countBadgeEl;
      this.toggleBtnEl = opts.toggleBtnEl;
      this.onChange = opts.onChange || (() => {});
      this.onToast = opts.onToast || (() => {});

      this.comments = [];
      this.activeCommentId = null;
      this.filter = 'all';
      this.pendingRange = null;
      this.pendingQuote = '';

      this._initAuthor();
      this._bindEvents();
      this._applyInitialSidebarState();
    }

    _initAuthor() {
      let saved = null;
      try {
        saved = localStorage.getItem('wordlite_author');
      } catch (_e) {}
      if (saved) this.authorInput.value = saved;
      this.authorInput.addEventListener('change', () => {
        const val = this.authorInput.value.trim() || 'Reviewer';
        this.authorInput.value = val;
        try {
          localStorage.setItem('wordlite_author', val);
        } catch (_e) {}
      });
    }

    _applyInitialSidebarState() {
      if (window.innerWidth <= 1024) {
        this.closeSidebar();
      } else {
        this.openSidebar();
      }
    }

    _bindEvents() {
      // Filter tabs
      this.sidebarEl.querySelectorAll('.filter-tab').forEach((tab) => {
        tab.addEventListener('click', () => {
          this.filter = tab.dataset.filter;
          this.sidebarEl.querySelectorAll('.filter-tab').forEach((t) => {
            const active = t === tab;
            t.classList.toggle('active', active);
            t.setAttribute('aria-selected', String(active));
          });
          this.render();
        });
      });

      // Toggle / Close sidebar
      this.toggleBtnEl.addEventListener('click', () => this.toggleSidebar());
      const closeBtn = document.getElementById('btnCloseComments');
      if (closeBtn) closeBtn.addEventListener('click', () => this.closeSidebar());
      this.backdropEl.addEventListener('click', () => this.closeSidebar());
      window.addEventListener('resize', () => {
        if (window.innerWidth > 1024) {
          this.backdropEl.hidden = true;
        } else if (this.isOpen()) {
          this.backdropEl.hidden = false;
        }
      });

      // Sidebar "+ Add" button
      const sidebarAddBtn = document.getElementById('btnNewCommentSidebar');
      if (sidebarAddBtn) {
        sidebarAddBtn.addEventListener('click', () => this.startNewComment(null));
      }

      // Composer actions
      document.getElementById('btnCancelComment').addEventListener('click', () => this.cancelComposer());
      document.getElementById('btnSubmitComment').addEventListener('click', () => this.submitComposer());
      this.composerTextarea.addEventListener('keydown', (e) => {
        if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
          e.preventDefault();
          this.submitComposer();
        } else if (e.key === 'Escape') {
          this.cancelComposer();
        }
      });

      // Click on anchored comment highlight inside editor
      this.editorEl.addEventListener('click', (e) => {
        const anchor = e.target.closest('.doc-comment-anchor');
        if (anchor) {
          const cid = anchor.getAttribute('data-comment-id');
          if (cid) {
            this.openSidebar();
            this.focusComment(cid, false);
          }
        }
      });
    }

    isOpen() {
      return !this.sidebarEl.classList.contains('collapsed');
    }

    openSidebar() {
      this.sidebarEl.classList.remove('collapsed');
      this.toggleBtnEl.setAttribute('aria-expanded', 'true');
      if (window.innerWidth <= 1024) {
        this.backdropEl.hidden = false;
      }
    }

    closeSidebar() {
      this.sidebarEl.classList.add('collapsed');
      this.toggleBtnEl.setAttribute('aria-expanded', 'false');
      this.backdropEl.hidden = true;
    }

    toggleSidebar() {
      if (this.isOpen()) this.closeSidebar();
      else this.openSidebar();
    }

    getComments() {
      return this.comments;
    }

    setComments(list) {
      this.comments = Array.isArray(list) ? list : [];
      this.activeCommentId = null;
      this.syncAnchorStates();
      this.render();
    }

    /**
     * Begin composing a new comment, optionally anchored to a saved DOM Range
     */
    startNewComment(savedRange) {
      let range = savedRange;
      if (!range) {
        const sel = window.getSelection();
        if (sel && sel.rangeCount > 0 && !sel.isCollapsed && this.editorEl.contains(sel.anchorNode)) {
          range = sel.getRangeAt(0).cloneRange();
        }
      }

      this.pendingRange = range;
      this.pendingQuote = range ? range.toString().trim().slice(0, 140) : '';

      if (this.pendingQuote) {
        this.composerQuoteEl.textContent = `"${this.pendingQuote}"`;
        this.composerQuoteEl.hidden = false;
      } else {
        this.composerQuoteEl.hidden = true;
      }

      this.composerEl.hidden = false;
      this.composerTextarea.value = '';
      this.openSidebar();
      setTimeout(() => this.composerTextarea.focus(), 40);
    }

    cancelComposer() {
      this.composerEl.hidden = true;
      this.pendingRange = null;
      this.pendingQuote = '';
      this.composerTextarea.value = '';
    }

    submitComposer() {
      const text = this.composerTextarea.value.trim();
      if (!text) {
        this.onToast('Please enter a comment before posting.', true);
        this.composerTextarea.focus();
        return;
      }

      const id = 'c-' + Date.now() + '-' + Math.random().toString(36).slice(2, 6);
      const author = this.authorInput.value.trim() || 'Reviewer';

      if (this.pendingRange) {
        this._wrapRangeWithAnchor(this.pendingRange, id);
      }

      const comment = {
        id,
        author,
        createdAt: new Date().toISOString(),
        text,
        quote: this.pendingQuote,
        resolved: false,
        replies: []
      };

      this.comments.unshift(comment);
      this.cancelComposer();
      this.activeCommentId = id;
      this.syncAnchorStates();
      this.render();
      this.onChange();
      this.onToast('Comment added');
    }

    /**
     * Safely wraps a DOM Range in one or more <span class="doc-comment-anchor"> elements
     */
    _wrapRangeWithAnchor(range, commentId) {
      try {
        if (!this.editorEl.contains(range.commonAncestorContainer)) return;

        // Fast path: single text node or simple inline range
        const span = document.createElement('span');
        span.className = 'doc-comment-anchor';
        span.setAttribute('data-comment-id', commentId);
        range.surroundContents(span);
      } catch (_err) {
        // Cross-element range fallback: wrap individual text nodes inside the range
        try {
          const textNodes = [];
          const walker = document.createTreeWalker(
            range.commonAncestorContainer,
            NodeFilter.SHOW_TEXT,
            {
              acceptNode: (node) => {
                if (!node.nodeValue || !node.nodeValue.trim()) return NodeFilter.FILTER_REJECT;
                const nodeRange = document.createRange();
                nodeRange.selectNodeContents(node);
                const intersects =
                  range.compareBoundaryPoints(Range.END_TO_START, nodeRange) < 0 &&
                  range.compareBoundaryPoints(Range.START_TO_END, nodeRange) > 0;
                return intersects ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_REJECT;
              }
            }
          );
          let current;
          while ((current = walker.nextNode())) {
            textNodes.push(current);
          }

          textNodes.forEach((tNode) => {
            const subRange = document.createRange();
            subRange.selectNodeContents(tNode);
            if (tNode === range.startContainer) subRange.setStart(tNode, range.startOffset);
            if (tNode === range.endContainer) subRange.setEnd(tNode, range.endOffset);
            if (!subRange.collapsed) {
              const span = document.createElement('span');
              span.className = 'doc-comment-anchor';
              span.setAttribute('data-comment-id', commentId);
              subRange.surroundContents(span);
            }
          });
        } catch (_fallbackErr) {
          // If wrapping still fails, keep as a general comment with quote
        }
      }
    }

    focusComment(commentId, scrollToAnchor) {
      this.activeCommentId = commentId;
      this.syncAnchorStates();
      this.render();

      const card = this.listEl.querySelector(`.comment-card[data-id="${CSS.escape(commentId)}"]`);
      if (card) {
        card.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
      }

      if (scrollToAnchor) {
        const anchors = this.editorEl.querySelectorAll(`.doc-comment-anchor[data-comment-id="${CSS.escape(commentId)}"]`);
        if (anchors.length > 0) {
          anchors[0].scrollIntoView({ behavior: 'smooth', block: 'center' });
          anchors.forEach((a) => {
            a.classList.remove('pulse');
            void a.offsetWidth;
            a.classList.add('pulse');
          });
        }
      }
    }

    toggleResolve(commentId) {
      const c = this.comments.find((item) => item.id === commentId);
      if (!c) return;
      c.resolved = !c.resolved;
      this.syncAnchorStates();
      this.render();
      this.onChange();
      this.onToast(c.resolved ? 'Comment resolved' : 'Comment reopened');
    }

    deleteComment(commentId) {
      this.comments = this.comments.filter((item) => item.id !== commentId);
      if (this.activeCommentId === commentId) this.activeCommentId = null;

      // Unwrap anchor spans in editor while keeping their text/formatting intact
      const anchors = this.editorEl.querySelectorAll(`.doc-comment-anchor[data-comment-id="${CSS.escape(commentId)}"]`);
      anchors.forEach((span) => {
        const parent = span.parentNode;
        while (span.firstChild) {
          parent.insertBefore(span.firstChild, span);
        }
        parent.removeChild(span);
        parent.normalize();
      });

      this.render();
      this.onChange();
      this.onToast('Comment deleted');
    }

    addReply(commentId, text) {
      const c = this.comments.find((item) => item.id === commentId);
      if (!c || !text.trim()) return;
      if (!Array.isArray(c.replies)) c.replies = [];
      c.replies.push({
        id: 'r-' + Date.now(),
        author: this.authorInput.value.trim() || 'Reviewer',
        createdAt: new Date().toISOString(),
        text: text.trim()
      });
      this.render();
      this.onChange();
    }

    syncAnchorStates() {
      const map = new Map(this.comments.map((c) => [c.id, c]));
      this.editorEl.querySelectorAll('.doc-comment-anchor').forEach((span) => {
        const cid = span.getAttribute('data-comment-id');
        const c = map.get(cid);
        span.classList.toggle('active', cid === this.activeCommentId);
        span.classList.toggle('resolved', Boolean(c && c.resolved));
      });
    }

    render() {
      const openCount = this.comments.filter((c) => !c.resolved).length;
      this.countBadgeEl.textContent = String(openCount);

      const visible = this.comments.filter((c) => {
        if (this.filter === 'open') return !c.resolved;
        if (this.filter === 'resolved') return c.resolved;
        return true;
      });

      if (visible.length === 0) {
        this.listEl.innerHTML =
          `<div class="comments-empty">` +
          `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6"><path d="M5 6.5A2.5 2.5 0 0 1 7.5 4h9A2.5 2.5 0 0 1 19 6.5v7A2.5 2.5 0 0 1 16.5 16H10l-4.5 3.5V16H7.5A2.5 2.5 0 0 1 5 13.5v-7Z" stroke-linejoin="round"/></svg>` +
          `<p>${this.comments.length === 0 ? 'No comments yet' : 'No matching comments'}</p>` +
          `<small>Select any text in the document and click <strong>Comment</strong>, or tap <strong>+ Add</strong> above.</small>` +
          `</div>`;
        return;
      }

      this.listEl.innerHTML = '';
      visible.forEach((c) => {
        const card = document.createElement('article');
        card.className = 'comment-card' +
          (c.id === this.activeCommentId ? ' active' : '') +
          (c.resolved ? ' resolved' : '');
        card.dataset.id = c.id;

        const initials = (c.author || 'R')
          .split(/\s+/)
          .map((w) => w[0])
          .join('')
          .slice(0, 2)
          .toUpperCase();

        const timeLabel = formatRelativeTime(c.createdAt);

        card.innerHTML =
          `<div class="comment-card-header">` +
          `  <div class="comment-meta">` +
          `    <span class="comment-avatar">${escapeHtml(initials)}</span>` +
          `    <div class="comment-author-wrap">` +
          `      <span class="comment-author">${escapeHtml(c.author || 'Reviewer')}</span>` +
          `      <span class="comment-time">${escapeHtml(timeLabel)}</span>` +
          `    </div>` +
          `  </div>` +
          `  <div class="comment-card-actions">` +
          `    <button class="icon-action-btn resolve-btn" title="${c.resolved ? 'Reopen comment' : 'Resolve comment'}" aria-label="${c.resolved ? 'Reopen comment' : 'Resolve comment'}">` +
          `      <svg viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="1.8"><path d="m5 10.5 3.2 3.2L15 6.8" stroke-linecap="round" stroke-linejoin="round"/></svg>` +
          `    </button>` +
          `    <button class="icon-action-btn delete-btn" title="Delete comment" aria-label="Delete comment">` +
          `      <svg viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="1.7"><path d="M5.5 6.5h9m-7.5 0V5a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v1.5m-6.5 0 .6 8.5a1 1 0 0 0 1 .9h4.8a1 1 0 0 0 1-.9l.6-8.5" stroke-linecap="round" stroke-linejoin="round"/></svg>` +
          `    </button>` +
          `  </div>` +
          `</div>` +
          (c.resolved ? `<span class="resolved-pill">&#10003; Resolved</span>` : '') +
          (c.quote ? `<div class="comment-quote-chip" title="${escapeHtml(c.quote)}">"${escapeHtml(c.quote)}"</div>` : '') +
          `<div class="comment-body">${escapeHtml(c.text)}</div>` +
          `<div class="comment-replies">${renderRepliesHtml(c.replies || [])}</div>` +
          `<form class="reply-form">` +
          `  <input type="text" class="reply-input" placeholder="Reply..." aria-label="Reply to comment" />` +
          `  <button type="submit" class="btn btn-sm btn-ghost">Send</button>` +
          `</form>`;

        card.addEventListener('click', (e) => {
          if (e.target.closest('button') || e.target.closest('input') || e.target.closest('form')) return;
          this.focusComment(c.id, true);
        });

        card.querySelector('.resolve-btn').addEventListener('click', (e) => {
          e.stopPropagation();
          this.toggleResolve(c.id);
        });

        card.querySelector('.delete-btn').addEventListener('click', (e) => {
          e.stopPropagation();
          this.deleteComment(c.id);
        });

        const replyForm = card.querySelector('.reply-form');
        const replyInput = card.querySelector('.reply-input');
        replyForm.addEventListener('submit', (e) => {
          e.preventDefault();
          const val = replyInput.value.trim();
          if (val) {
            this.addReply(c.id, val);
          }
        });

        if (!c.replies || c.replies.length === 0) {
          card.querySelector('.comment-replies').hidden = true;
        }

        this.listEl.appendChild(card);
      });
    }
  }

  function renderRepliesHtml(replies) {
    return replies
      .map(
        (r) =>
          `<div class="reply-item">` +
          `  <div class="reply-header">` +
          `    <span class="reply-author">${escapeHtml(r.author)}</span>` +
          `    <span class="reply-time">${escapeHtml(formatRelativeTime(r.createdAt))}</span>` +
          `  </div>` +
          `  <div class="reply-text">${escapeHtml(r.text)}</div>` +
          `</div>`
      )
      .join('');
  }

  function formatRelativeTime(iso) {
    try {
      const date = new Date(iso);
      const diffSec = Math.max(0, Math.floor((Date.now() - date.getTime()) / 1000));
      if (diffSec < 60) return 'Just now';
      if (diffSec < 3600) return `${Math.floor(diffSec / 60)}m ago`;
      if (diffSec < 86400) return `${Math.floor(diffSec / 3600)}h ago`;
      return date.toLocaleDateString(undefined, { month: 'short', day: 'numeric' });
    } catch (_e) {
      return '';
    }
  }

  function escapeHtml(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  global.WordLiteComments = CommentsManager;
})(window);
