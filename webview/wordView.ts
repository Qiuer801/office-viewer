import DOMPurify from 'dompurify';
import { icons } from './icons';
import {
  hideState,
  renderEmptyState,
  renderErrorState,
  renderLoadingState,
} from './stateView';
import {
  HostToWebviewMessage,
  Labels,
  OfficeInfo,
  PreviewTheme,
  ScrollSyncMessage,
  WebviewToHostMessage,
  WordDiffPayload,
} from '../src/shared/types';
import {
  applyVersionAccent,
  applyPreviewTheme,
  clamp,
  detectHostTheme,
  escapeHtml,
  formatBytes,
  formatTemplate,
  normalizeExternalUrl,
} from './util';

type WordMessage = Extract<HostToWebviewMessage, { type: 'word' }>;

const BASE_PAGE_WIDTH = 794;
const MIN_ZOOM = 0.4;
const MAX_ZOOM = 2.5;
const ZOOM_STEP = 0.1;
const FIT_LIMIT = 1;

interface OutlineEntry {
  id: string;
  level: number;
  text: string;
}

export class WordView {
  private readonly labels: Labels;
  private readonly scroll: HTMLElement;
  private readonly workspace: HTMLElement;
  private readonly paper: HTMLElement;
  private readonly content: HTMLElement;
  private readonly state: HTMLElement;
  private readonly notices: HTMLElement;
  private readonly outlineDrawer: HTMLElement;
  private readonly outlineList: HTMLElement;
  private readonly outlineButton: HTMLButtonElement;
  private readonly themeButton: HTMLButtonElement;
  private readonly zoomLabel: HTMLElement;
  private readonly zoomInButton: HTMLButtonElement;
  private readonly zoomOutButton: HTMLButtonElement;
  private readonly diffBadge: HTMLElement;

  private theme: PreviewTheme;
  private zoom = 1;
  private fitMode = true;
  private entries: OutlineEntry[] = [];
  private resizeObserver: ResizeObserver | undefined;
  private scrollSyncRafId = 0;
  private remoteScrollUntil = 0;
  private disposed = false;

  constructor(
    root: HTMLElement,
    private readonly info: OfficeInfo,
    private readonly post: (message: WebviewToHostMessage) => void,
  ) {
    this.labels = info.labels;
    this.theme = info.theme ?? detectHostTheme();
    root.innerHTML = this.renderShell();
    applyVersionAccent(root, info.versionAccent);

    this.scroll = requireElement(root, 'docxScroll');
    this.workspace = requireElement(root, 'docxWorkspace');
    this.paper = requireElement(root, 'docxPaper');
    this.content = requireElement(root, 'docxContent');
    this.state = requireElement(root, 'wordState');
    this.notices = requireElement(root, 'noticeBar');
    this.outlineDrawer = requireElement(root, 'outlineDrawer');
    this.outlineList = requireElement(root, 'outlineList');
    this.outlineButton = requireElement(root, 'outlineBtn');
    this.zoomLabel = requireElement(root, 'zoomLabel');
    this.zoomInButton = requireElement(root, 'zoomInBtn');
    this.zoomOutButton = requireElement(root, 'zoomOutBtn');
    this.diffBadge = requireElement(root, 'diffBadge');
    this.themeButton = requireElement<HTMLButtonElement>(root, 'themeBtn');

    this.bindToolbar();
    this.bindContent();
    this.bindOutline();
    this.setTheme(this.theme);
    this.scroll.addEventListener('scroll', this.onScroll, { passive: true });
    this.showLoading();

    if (typeof ResizeObserver !== 'undefined') {
      this.resizeObserver = new ResizeObserver(() => {
        if (this.fitMode) {
          this.fitToWidth();
        }
      });
      this.resizeObserver.observe(this.scroll);
    }
    window.addEventListener('keydown', this.onKeyDown);
  }

  dispose(): void {
    if (this.disposed) {
      return;
    }
    this.disposed = true;
    if (this.scrollSyncRafId !== 0) {
      cancelAnimationFrame(this.scrollSyncRafId);
      this.scrollSyncRafId = 0;
    }
    this.resizeObserver?.disconnect();
    this.scroll.removeEventListener('scroll', this.onScroll);
    window.removeEventListener('keydown', this.onKeyDown);
  }

  setContent(message: WordMessage): void {
    this.renderNotices(message.notices);

    const sanitized = DOMPurify.sanitize(message.html, {
      USE_PROFILES: { html: true },
      FORBID_TAGS: [
        'style',
        'form',
        'input',
        'button',
        'textarea',
        'select',
        'option',
        'iframe',
        'frame',
        'object',
        'embed',
        'link',
        'meta',
        'base',
        'script',
        'noscript',
      ],
      FORBID_ATTR: ['style'],
    });

    this.content.innerHTML = sanitized;
    this.buildOutline();

    const hasVisibleContent =
      Boolean(this.content.textContent?.trim()) ||
      Boolean(this.content.querySelector('img, table, svg, hr'));

    if (!hasVisibleContent) {
      renderEmptyState(this.state, this.labels.emptyDocument, this.labels, {
        onOpenDefault: () => this.post({ type: 'openWithDefault' }),
        onRetry: () => this.reload(),
      });
      this.paper.hidden = true;
      return;
    }

    this.paper.hidden = false;
    hideState(this.state);
    this.applyZoom(this.zoom, false);

    requestAnimationFrame(() => {
      if (this.disposed) {
        return;
      }
      this.fitMode = true;
      this.fitToWidth();
    });
  }

  showError(message: string, detail?: string): void {
    this.outlineDrawer.hidden = true;
    renderErrorState(this.state, message, detail, this.labels, {
      onOpenDefault: () => this.post({ type: 'openWithDefault' }),
      onRetry: () => this.reload(),
    });
  }

  showLoading(): void {
    hideState(this.state);
    renderLoadingState(this.state, this.labels.loading);
  }

  applyDiff(message: WordDiffPayload): void {
    const container =
      message.blockParent === 'legacy'
        ? this.content.querySelector<HTMLElement>('.legacy-doc')
        : this.content;
    const blocks = container ? Array.from(container.children) : [];

    for (const block of blocks) {
      block.classList.remove('diff-added', 'diff-removed', 'diff-changed');
    }

    if (blocks.length === message.blockCount) {
      for (const change of message.changes) {
        blocks[change.index]?.classList.add(`diff-${change.kind}`);
      }
    }

    if (message.reveal) {
      const firstChanged = blocks.find(
        (block) =>
          block.classList.contains('diff-added') ||
          block.classList.contains('diff-removed') ||
          block.classList.contains('diff-changed'),
      );
      if (firstChanged) {
        requestAnimationFrame(() => this.revealBlock(firstChanged));
      }
    }

    if (message.total > 0) {
      const sideLabel =
        message.side === 'original' ? this.labels.diffOriginalSide : this.labels.diffModifiedSide;
      this.diffBadge.textContent =
        message.badge ??
        `${sideLabel} · ${formatTemplate(this.labels.diffChanges, {
          count: message.total,
        })}`;
      this.diffBadge.hidden = false;
    } else {
      this.diffBadge.hidden = true;
    }
  }

  applyScrollSync(message: ScrollSyncMessage): void {
    if (message.kind !== 'word' || this.disposed) {
      return;
    }

    this.remoteScrollUntil = performance.now() + 140;
    const maxTop = Math.max(0, this.scroll.scrollHeight - this.scroll.clientHeight);
    const maxLeft = Math.max(0, this.scroll.scrollWidth - this.scroll.clientWidth);
    const ratioTop = clamp(Number.isFinite(message.ratioTop) ? message.ratioTop : 0, 0, 1);
    const ratioLeft = clamp(Number.isFinite(message.ratioLeft) ? message.ratioLeft : 0, 0, 1);
    this.scroll.scrollTop = ratioTop * maxTop;
    this.scroll.scrollLeft = ratioLeft * maxLeft;
  }

  private revealBlock(block: Element): void {
    if (this.disposed) {
      return;
    }
    const box = this.scroll.getBoundingClientRect();
    const rect = block.getBoundingClientRect();
    if (box.height <= 0 || rect.height <= 0) {
      return;
    }

    // The local reveal should be allowed to propagate to the other version
    // panes, unlike an incoming scroll update.
    this.remoteScrollUntil = 0;
    const top =
      this.scroll.scrollTop +
      rect.top -
      box.top -
      Math.max(0, (box.height - rect.height) / 2);
    const left =
      this.scroll.scrollLeft +
      rect.left -
      box.left -
      Math.max(0, (box.width - rect.width) / 2);
    this.scroll.scrollTop = Math.max(0, top);
    this.scroll.scrollLeft = Math.max(0, left);
  }

  private reload(): void {
    this.showLoading();
    this.post({ type: 'reload' });
  }

  private renderShell(): string {
    const { info, labels } = this;
    const size = formatBytes(info.size);
    const sizePart = size
      ? `<span class="meta-sep meta-optional-sep">·</span><span class="meta-optional">${escapeHtml(size)}</span>`
      : '';
    const openDefaultHidden = info.canOpenWithDefault ? '' : ' hidden';
    const versionBadge = info.versionLabel
      ? `<span class="version-badge" id="versionBadge" title="${escapeHtml(
          info.versionDetail ?? info.versionLabel,
        )}">${escapeHtml(info.versionLabel)}</span>`
      : '<span class="version-badge" id="versionBadge" hidden></span>';

    return `
      <div class="app word-app">
        <header class="toolbar">
          <div class="file-id">
            <span class="file-badge word" aria-hidden="true">W</span>
            <div class="file-text">
              <div class="file-name" title="${escapeHtml(info.fileName)}">${escapeHtml(info.fileName)}</div>
              <div class="file-meta">
                <span>${escapeHtml(labels.wordDoc)}</span>
                <span class="meta-sep">·</span>
                <span class="pill">${escapeHtml(labels.readOnly)}</span>
                ${sizePart}
              </div>
            </div>
            ${versionBadge}
            <span class="diff-badge" id="diffBadge" hidden></span>
          </div>
          <div class="toolbar-spacer"></div>
          <div class="toolbar-group">
            <button type="button" id="outlineBtn" class="icon-btn" title="${escapeHtml(labels.outline)}" aria-label="${escapeHtml(labels.outline)}" hidden>${icons.outline}</button>
            <button type="button" id="themeBtn" class="icon-btn theme-btn" title="${escapeHtml(labels.themeToDark)}" aria-label="${escapeHtml(labels.themeToDark)}">${icons.moon}</button>
            <div class="toolbar-group zoom-group">
              <button type="button" id="zoomOutBtn" class="icon-btn" title="${escapeHtml(labels.zoomOut)}" aria-label="${escapeHtml(labels.zoomOut)}">${icons.zoomOut}</button>
              <span id="zoomLabel" class="zoom-label" aria-live="polite">100%</span>
              <button type="button" id="zoomInBtn" class="icon-btn" title="${escapeHtml(labels.zoomIn)}" aria-label="${escapeHtml(labels.zoomIn)}">${icons.zoomIn}</button>
              <button type="button" id="fitBtn" class="icon-btn zoom-fit" title="${escapeHtml(labels.fitWidth)}" aria-label="${escapeHtml(labels.fitWidth)}">${icons.fitWidth}</button>
            </div>
            <span class="toolbar-divider" aria-hidden="true"></span>
            <button type="button" id="reloadBtn" class="icon-btn" title="${escapeHtml(labels.reload)}" aria-label="${escapeHtml(labels.reload)}">${icons.reload}</button>
            <button type="button" id="openDefaultBtn" class="btn" title="${escapeHtml(labels.openExternal)}" aria-label="${escapeHtml(labels.openExternal)}"${openDefaultHidden}>
              ${icons.external}<span class="btn-label">${escapeHtml(labels.openExternal)}</span>
            </button>
          </div>
        </header>
        <div class="word-body">
          <div class="notice-bar" id="noticeBar" hidden></div>
          <aside class="outline-drawer" id="outlineDrawer" hidden aria-label="${escapeHtml(labels.outline)}">
            <div class="outline-head">
              <span class="outline-title">${escapeHtml(labels.outline)}</span>
              <button type="button" id="outlineCloseBtn" class="icon-btn" title="${escapeHtml(labels.close)}" aria-label="${escapeHtml(labels.close)}">${icons.close}</button>
            </div>
            <div class="outline-list" id="outlineList"></div>
          </aside>
          <main class="docx-scroll" id="docxScroll" tabindex="0">
            <div class="docx-workspace" id="docxWorkspace">
              <article class="paper" id="docxPaper">
                <div class="docx-content" id="docxContent"></div>
              </article>
            </div>
          </main>
          <div class="state-overlay" id="wordState" aria-live="polite"></div>
        </div>
      </div>`;
  }

  private bindToolbar(): void {
    const root = this.content.ownerDocument;
    requireElement<HTMLButtonElement>(root, 'zoomInBtn').addEventListener('click', () => {
      this.applyZoom(clamp(this.zoom + ZOOM_STEP, MIN_ZOOM, MAX_ZOOM), true);
    });
    requireElement<HTMLButtonElement>(root, 'zoomOutBtn').addEventListener('click', () => {
      this.applyZoom(clamp(this.zoom - ZOOM_STEP, MIN_ZOOM, MAX_ZOOM), true);
    });
    requireElement<HTMLButtonElement>(root, 'fitBtn').addEventListener('click', () => {
      this.fitMode = true;
      this.fitToWidth();
    });
    requireElement<HTMLButtonElement>(root, 'reloadBtn').addEventListener('click', () => {
      this.reload();
    });
    requireElement<HTMLButtonElement>(root, 'openDefaultBtn').addEventListener('click', () => {
      this.post({ type: 'openWithDefault' });
    });
    this.themeButton.addEventListener('click', () => {
      this.post({ type: 'setTheme', theme: this.theme === 'dark' ? 'light' : 'dark' });
    });

    this.outlineButton.addEventListener('click', () => {
      this.outlineDrawer.hidden = !this.outlineDrawer.hidden;
    });
    requireElement<HTMLButtonElement>(root, 'outlineCloseBtn').addEventListener('click', () => {
      this.outlineDrawer.hidden = true;
    });
  }

  private bindContent(): void {
    this.content.addEventListener('click', (event) => {
      const target = event.target as Element | null;
      const anchor = target?.closest('a');
      if (!anchor) {
        return;
      }

      event.preventDefault();
      const href = anchor.getAttribute('href') ?? '';
      if (href.startsWith('#')) {
        this.scrollToAnchor(href.slice(1));
        return;
      }

      const url = normalizeExternalUrl(href);
      if (url) {
        this.post({ type: 'openExternal', url });
      }
    });
  }

  private bindOutline(): void {
    this.outlineList.addEventListener('click', (event) => {
      const target = event.target as Element | null;
      const button = target?.closest<HTMLButtonElement>('button[data-index]');
      if (!button) {
        return;
      }
      const index = Number(button.dataset.index);
      const entry = this.entries[index];
      if (!entry) {
        return;
      }
      const heading = this.content.querySelector<HTMLElement>(`#${cssEscape(entry.id)}`);
      if (heading) {
        heading.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }
      this.outlineDrawer.hidden = true;
    });
  }

  private buildOutline(): void {
    const headings = Array.from(
      this.content.querySelectorAll<HTMLElement>('h1, h2, h3'),
    );

    this.entries = headings.map((heading, index) => {
      const id = `office-heading-${index}`;
      heading.id = id;
      return {
        id,
        level: Number(heading.tagName.slice(1)),
        text: (heading.textContent ?? '').replace(/\s+/g, ' ').trim() || '—',
      };
    });

    if (this.entries.length === 0) {
      this.outlineButton.hidden = true;
      this.outlineDrawer.hidden = true;
      this.outlineList.replaceChildren();
      return;
    }

    this.outlineButton.hidden = false;
    this.outlineList.innerHTML = this.entries
      .map(
        (entry, index) =>
          `<button type="button" class="outline-item level-${entry.level}" data-index="${index}" title="${escapeHtml(entry.text)}">${escapeHtml(entry.text)}</button>`,
      )
      .join('');
  }

  private renderNotices(notices: string[]): void {
    if (!notices || notices.length === 0) {
      this.notices.hidden = true;
      this.notices.replaceChildren();
      return;
    }

    this.notices.replaceChildren(
      ...notices.map((notice) => {
        const item = document.createElement('div');
        item.className = 'notice-item';
        item.innerHTML = `${icons.info}<span></span>`;
        const text = item.querySelector('span');
        if (text) {
          text.textContent = notice;
        }
        return item;
      }),
    );
    this.notices.hidden = false;
  }

  private applyZoom(zoom: number, manual: boolean): void {
    this.zoom = clamp(zoom, MIN_ZOOM, MAX_ZOOM);
    if (manual) {
      this.fitMode = false;
    }
    this.workspace.style.setProperty('--zoom', this.zoom.toFixed(3));
    this.zoomLabel.textContent = `${Math.round(this.zoom * 100)}%`;
    this.zoomInButton.disabled = this.zoom >= MAX_ZOOM - 0.001;
    this.zoomOutButton.disabled = this.zoom <= MIN_ZOOM + 0.001;
  }

  setTheme(theme: PreviewTheme): void {
    this.theme = theme;
    applyPreviewTheme(theme);
    const target = theme === 'dark' ? 'light' : 'dark';
    const label = target === 'dark' ? this.labels.themeToDark : this.labels.themeToLight;
    this.themeButton.innerHTML = target === 'dark' ? icons.moon : icons.sun;
    this.themeButton.title = label;
    this.themeButton.setAttribute('aria-label', label);
  }

  private fitToWidth(): void {
    const available = this.scroll.clientWidth - 64;
    if (available <= 0) {
      return;
    }
    const zoom = clamp(available / BASE_PAGE_WIDTH, MIN_ZOOM, FIT_LIMIT);
    this.applyZoom(zoom, false);
  }

  private scrollToAnchor(rawId: string): void {
    let id = rawId;
    try {
      id = decodeURIComponent(rawId);
    } catch {
      // Keep the raw fragment if it is not valid percent-encoding.
    }
    const target =
      this.content.querySelector<HTMLElement>(`#${cssEscape(id)}`) ??
      this.content.querySelector<HTMLElement>(`[name="${cssEscape(id)}"]`);
    target?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  private readonly onKeyDown = (event: KeyboardEvent): void => {
    if (event.key === 'Escape' && !this.outlineDrawer.hidden) {
      this.outlineDrawer.hidden = true;
      this.outlineButton.focus();
    }
  };

  private readonly onScroll = (): void => {
    if (this.disposed || performance.now() < this.remoteScrollUntil) {
      return;
    }
    if (this.scrollSyncRafId !== 0) {
      return;
    }
    this.scrollSyncRafId = requestAnimationFrame(() => {
      this.scrollSyncRafId = 0;
      if (this.disposed || performance.now() < this.remoteScrollUntil) {
        return;
      }

      const maxTop = Math.max(0, this.scroll.scrollHeight - this.scroll.clientHeight);
      const maxLeft = Math.max(0, this.scroll.scrollWidth - this.scroll.clientWidth);
      this.post({
        type: 'syncScroll',
        kind: 'word',
        top: this.scroll.scrollTop,
        left: this.scroll.scrollLeft,
        ratioTop: maxTop > 0 ? clamp(this.scroll.scrollTop / maxTop, 0, 1) : 0,
        ratioLeft: maxLeft > 0 ? clamp(this.scroll.scrollLeft / maxLeft, 0, 1) : 0,
      });
    });
  };
}

function requireElement<T extends HTMLElement = HTMLElement>(
  root: ParentNode,
  id: string,
): T {
  const element = root.querySelector<T>(`#${id}`);
  if (!element) {
    throw new Error(`Missing webview element #${id}`);
  }
  return element;
}

function cssEscape(value: string): string {
  if (typeof CSS !== 'undefined' && typeof CSS.escape === 'function') {
    return CSS.escape(value);
  }
  return value.replace(/([^\w-])/g, '\\$1');
}
