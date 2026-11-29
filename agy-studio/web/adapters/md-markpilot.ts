import type { EditorTabInstance, JumpTarget, SelectionTargetPayload } from '../shared/types';
import type { StudioApiClient } from '../shared/api';

export interface MarkpilotAdapterCallbacks {
  onDirtyChange: (dirty: boolean) => void;
  onRevisionChange: (revision: string) => void;
  onQuoteSelection: (payload: SelectionTargetPayload) => void;
  onEditSelection: (payload: SelectionTargetPayload) => void;
  onDirectChatPrompt: (promptText: string) => void;
}

/**
 * Hosts the 100% untouched MarkPilot CM6 renderer (`renderer-cm6/index.html`)
 * and implements the full `__dshmd` v2 bidirectional postMessage contract.
 */
export class MarkpilotMarkdownTab implements EditorTabInstance {
  readonly id: string;
  readonly filePath: string;
  readonly fileName: string;
  readonly category = 'markdown' as const;
  dirty = false;
  revision = '';

  private api: StudioApiClient;
  private cb: MarkpilotAdapterCallbacks;
  private iframe: HTMLIFrameElement | null = null;
  private docToken: string;
  private applySerial = 0;
  private opened = false;
  private booting = false;
  private initialContent = '';
  private rootPath = '';
  private liveTicket: {
    client: string;
    epoch: string;
    version: number;
    savedVersion: number;
    diskHash: string;
  } | null = null;
  private currentDark = true;
  private currentTransparent = false;
  private pendingJump: JumpTarget | null = null;
  private snapshotWaiters = new Map<string, (text: string) => void>();
  private autosaveTimer: number | null = null;
  private boundMessageListener: ((ev: MessageEvent) => void) | null = null;

  constructor(
    id: string,
    filePath: string,
    fileName: string,
    api: StudioApiClient,
    cb: MarkpilotAdapterCallbacks,
    dark: boolean,
    transparent: boolean
  ) {
    this.id = id;
    this.filePath = filePath;
    this.fileName = fileName;
    this.api = api;
    this.cb = cb;
    this.currentDark = dark;
    this.currentTransparent = transparent;
    this.docToken = `mpdoc-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
  }

  private postDown(type: string, content: any) {
    if (!this.iframe?.contentWindow) return;
    this.iframe.contentWindow.postMessage({ __dshmd: true, dir: 'down', type, content }, '*');
  }

  private rewriteFileUrlToHttpRoute(rawUrl: string): string {
    if (!rawUrl || !/^file:\/\//i.test(rawUrl)) return rawUrl;
    try {
      const u = new URL(rawUrl);
      let decodedPath = decodeURIComponent(u.pathname || '');
      if (/^\/[A-Za-z]:\//.test(decodedPath)) {
        decodedPath = decodedPath.slice(1);
      }
      const encoded = decodedPath
        .split('/')
        .filter(Boolean)
        .map((seg) => encodeURIComponent(seg))
        .join('/');
      if (!encoded) return rawUrl;
      return `${this.api.config.baseUrl}/markpilot/img/${encoded}`;
    } catch {
      return rawUrl;
    }
  }

  /**
   * Keeps MarkPilot's `cm6/*` and `dsh-bridge.js` 100% untouched (0 bytes modified),
   * while transparently routing `file:///` image URLs produced by `cm6/app.js` through
   * the capability-authenticated HTTP `/markpilot/img/` endpoint!
   */
  private installSameOriginImageInterceptor() {
    try {
      const win = this.iframe?.contentWindow as any;
      if (!win || win.__agyImgIntercepted) return;
      win.__agyImgIntercepted = true;

      const rewrite = (val: any) => (typeof val === 'string' ? this.rewriteFileUrlToHttpRoute(val) : val);

      const ImgProto = win.HTMLImageElement?.prototype;
      if (ImgProto) {
        const desc = Object.getOwnPropertyDescriptor(ImgProto, 'src');
        if (desc?.set && desc?.get) {
          Object.defineProperty(ImgProto, 'src', {
            configurable: true,
            enumerable: desc.enumerable,
            get() {
              return desc.get!.call(this);
            },
            set(v: string) {
              desc.set!.call(this, rewrite(v));
            },
          });
        }
        const origSetAttr = ImgProto.setAttribute;
        if (typeof origSetAttr === 'function') {
          ImgProto.setAttribute = function (name: string, value: string) {
            if (typeof name === 'string' && name.toLowerCase() === 'src') {
              return origSetAttr.call(this, name, rewrite(value));
            }
            return origSetAttr.call(this, name, value);
          };
        }
      }

      const scrubDom = () => {
        try {
          const doc = win.document as Document;
          if (!doc) return;
          doc.querySelectorAll('base[data-mp-docbase]').forEach((b) => {
            if (/^file:/i.test(b.getAttribute('href') || '')) b.remove();
          });
          doc.querySelectorAll('img[src^="file:"]').forEach((img) => {
            const cur = img.getAttribute('src') || '';
            const next = rewrite(cur);
            if (next !== cur) img.setAttribute('src', next);
          });
        } catch {
          // ignore
        }
      };

      scrubDom();
      if (typeof win.MutationObserver === 'function' && win.document?.documentElement) {
        const mo = new win.MutationObserver(() => scrubDom());
        mo.observe(win.document.documentElement, {
          childList: true,
          subtree: true,
          attributes: true,
          attributeFilter: ['src', 'href'],
        });
      }
    } catch {
      // ignore if cross-origin
    }
  }

  async mount(container: HTMLElement): Promise<void> {
    container.innerHTML = '';
    const openData = await this.api.post('md/open', { filePath: this.filePath });
    this.initialContent = openData.content ?? '';
    this.rootPath = openData.rootPath ?? '';
    this.revision = openData.revision ?? '';
    this.liveTicket = openData.live ?? null;
    this.cb.onRevisionChange(this.revision);

    const wrap = document.createElement('div');
    wrap.className = 'studio-mp-wrap';

    const bar = document.createElement('div');
    bar.className = 'studio-subtoolbar';
    bar.innerHTML = `
      <div class="studio-subtoolbar-left">
        <span class="studio-chip-badge">MARKPILOT CM6</span>
        <button type="button" class="studio-rbtn" data-mpact="tpl-block" title="插入行间公式 $$...$$">∑ 公式块</button>
        <button type="button" class="studio-rbtn" data-mpact="tpl-aligned" title="插入多行对齐推导 aligned">aligned 推导</button>
        <button type="button" class="studio-rbtn" data-mpact="tpl-matrix" title="插入矩阵 pmatrix">pmatrix 矩阵</button>
        <button type="button" class="studio-rbtn" data-mpact="eq-num" title="为光标所在公式自动添加 \\tag{n} 编号">\\tag{n} 编号</button>
      </div>
      <div class="studio-subtoolbar-right">
        <button type="button" class="studio-btn studio-btn-ghost" data-mpact="ai-check" title="让右侧 AI 逐步核验公式推导">📐 AI 查错推导</button>
        <button type="button" class="studio-btn studio-btn-accent" data-mpact="ai-edit" title="选中内容或对当前章节发起 AI 协同修改">✨ 修改此处</button>
        <button type="button" class="studio-btn studio-btn-ghost" data-mpact="pdf" title="通过本机无头浏览器离线导出印刷级 A4 PDF">📄 导出 PDF</button>
        <button type="button" class="studio-btn studio-btn-ghost" data-mpact="save" title="立即保存到磁盘 (Ctrl+S)">💾 保存</button>
      </div>
    `;

    const iframe = document.createElement('iframe');
    iframe.className = 'studio-mp-iframe';
    iframe.setAttribute('allow', 'clipboard-read; clipboard-write; fullscreen');
    iframe.src = `${this.api.config.baseUrl}/markpilot/renderer-cm6/index.html`;
    this.iframe = iframe;

    iframe.addEventListener('load', () => {
      this.installSameOriginImageInterceptor();
    });

    this.boundMessageListener = (ev: MessageEvent) => {
      if (!this.iframe || ev.source !== this.iframe.contentWindow) return;
      const data = ev.data;
      if (!data || data.__dshmd !== true || data.dir !== 'up') return;
      void this.handleUpwardMessage(data.type, data.content);
    };
    window.addEventListener('message', this.boundMessageListener);

    bar.addEventListener('click', (ev) => {
      const btn = (ev.target as HTMLElement).closest('button[data-mpact]') as HTMLElement | null;
      if (!btn?.dataset.mpact) return;
      void this.handleSubtoolbarAction(btn.dataset.mpact);
    });

    wrap.appendChild(bar);
    wrap.appendChild(iframe);
    container.appendChild(wrap);
  }

  private async handleSubtoolbarAction(act: string) {
    if (act === 'tpl-block') {
      this.postDown('cmd', { kind: 'template', key: 'block' });
    } else if (act === 'tpl-aligned') {
      this.postDown('cmd', { kind: 'template', key: 'aligned' });
    } else if (act === 'tpl-matrix') {
      this.postDown('cmd', { kind: 'template', key: 'matrix' });
    } else if (act === 'eq-num') {
      this.postDown('cmd', { kind: 'number' });
    } else if (act === 'ai-check') {
      this.postDown('cmd', { kind: 'ai', intent: 'check' });
    } else if (act === 'ai-edit') {
      if (this.dirty) await this.save().catch(() => {});
      let l0 = 1;
      let l1 = 1;
      let selectedText = '';
      try {
        const win = this.iframe?.contentWindow as any;
        const view = win?.mpEngine?._view?.();
        if (view?.state) {
          const doc = view.state.doc;
          const sel = view.state.selection.main;
          if (sel.to > sel.from) {
            l0 = doc.lineAt(sel.from).number;
            l1 = doc.lineAt(sel.to).number;
            selectedText = doc.sliceString(sel.from, sel.to);
          } else {
            const curLine = doc.lineAt(sel.from).number;
            l0 = Math.max(1, curLine - 5);
            l1 = Math.min(doc.lines, curLine + 10);
            selectedText = doc.sliceString(doc.line(l0).from, doc.line(l1).to);
          }
        }
      } catch {
        selectedText = this.initialContent.slice(0, 1200);
      }
      this.cb.onEditSelection({
        filePath: this.filePath,
        fileKind: 'markdown',
        revision: this.revision,
        locationLabel: `${this.fileName} 第 ${l0}–${l1} 行`,
        selectedText,
        lineStart: l0,
        lineEnd: l1,
      });
    } else if (act === 'pdf') {
      try {
        const win = this.iframe?.contentWindow as any;
        if (win?.mpHost?.exportPdf) {
          await win.mpHost.exportPdf();
        }
      } catch (err: any) {
        this.api.toast(`PDF 导出失败: ${err?.message || err}`);
      }
    } else if (act === 'save') {
      await this.save();
      this.api.toast('Markdown 文档已保存');
    }
  }

  private maybeSendOpen() {
    if (this.opened || this.booting) return;
    this.booting = true;
    this.installSameOriginImageInterceptor();
    this.postDown('theme', { dark: this.currentDark, mode: this.currentDark ? 'dark' : 'light' });
    this.postDown('appearance', {
      transparent: this.currentTransparent,
      workbenchCollapsed: false,
    });
    const applyId = `open-${++this.applySerial}-${Date.now()}`;
    this.postDown('open', {
      protocol: 2,
      docToken: this.docToken,
      applyId,
      serial: this.applySerial,
      content: this.initialContent,
      rootPath: this.rootPath,
      expected: null,
      kind: 'open',
    });
  }

  private async handleUpwardMessage(type: string, content: any) {
    if (type === 'bridge-ready') {
      this.installSameOriginImageInterceptor();
      this.postDown('theme', { dark: this.currentDark, mode: this.currentDark ? 'dark' : 'light' });
      this.postDown('appearance', {
        transparent: this.currentTransparent,
        workbenchCollapsed: false,
      });
      return;
    }

    if (type === 'init') {
      this.maybeSendOpen();
      return;
    }

    if (type === 'apply-result') {
      this.booting = false;
      if (content?.applied) {
        this.opened = true;
        this.installSameOriginImageInterceptor();
        if (this.liveTicket) {
          this.postDown('live-bind', {
            protocol: 2,
            docToken: this.docToken,
            text: this.initialContent,
            live: this.liveTicket,
          });
        }
        if (this.pendingJump?.line) {
          this.scrollToLine(this.pendingJump.line);
          this.pendingJump = null;
        }
      }
      return;
    }

    if (type === 'live-exchange') {
      try {
        const res = await this.api.post('md/live', {
          action: 'exchange',
          client: content.client,
          request: content.request,
        });
        if (res?.value?.version !== undefined && this.liveTicket) {
          this.liveTicket.version = res.value.version;
        }
        this.postDown('live-exchange-result', {
          protocol: 2,
          docToken: this.docToken,
          id: content.id,
          response: res,
        });
      } catch (err: any) {
        this.postDown('live-exchange-result', {
          protocol: 2,
          docToken: this.docToken,
          id: content.id,
          response: { ok: false, error: String(err?.message || err), code: 'MP_LIVE_TRANSPORT' },
        });
      }
      return;
    }

    if (type === 'live-leave') {
      if (content?.client) {
        await this.api.post('md/live', { action: 'leave', client: content.client }).catch(() => {});
      }
      return;
    }

    if (type === 'document-delta') {
      if (!this.dirty) {
        this.dirty = true;
        this.cb.onDirtyChange(true);
      }
      if (this.autosaveTimer) window.clearTimeout(this.autosaveTimer);
      this.autosaveTimer = window.setTimeout(() => {
        void this.save();
      }, 1500);
      return;
    }

    if (type === 'text') {
      const waiter = content?.id && this.snapshotWaiters.get(content.id);
      if (waiter) {
        this.snapshotWaiters.delete(content.id);
        waiter(String(content.text ?? ''));
      }
      return;
    }

    if (type === 'manual-save') {
      await this.save();
      this.postDown('toast', '已保存到磁盘');
      return;
    }

    if (type === 'insert-quote') {
      const l0 = content?.lineStart || 1;
      const l1 = content?.lineEnd || l0;
      this.cb.onQuoteSelection({
        filePath: this.filePath,
        fileKind: 'markdown',
        revision: this.revision,
        locationLabel: `${this.fileName} 第 ${l0}–${l1} 行`,
        selectedText: String(content?.text || ''),
        lineStart: l0,
        lineEnd: l1,
      });
      return;
    }

    if (type === 'edit-target') {
      const l0 = content?.lineStart || 1;
      const l1 = content?.lineEnd || l0;
      if (this.dirty) await this.save().catch(() => {});
      this.cb.onEditSelection({
        filePath: this.filePath,
        fileKind: 'markdown',
        revision: this.revision,
        locationLabel: `${this.fileName} 第 ${l0}–${l1} 行`,
        selectedText: String(content?.text || ''),
        lineStart: l0,
        lineEnd: l1,
      });
      return;
    }

    if (type === 'insert-to-chat') {
      const text = String(content?.text || '').trim();
      if (!text) return;
      if (this.dirty) await this.save().catch(() => {});
      const wrapped = [
        `[MarkPilot Studio 数学/文档协同请求]`,
        `目标文件: ${this.filePath}`,
        `当前版本: ${this.revision}`,
        '',
        text,
      ].join('\n');
      this.cb.onDirectChatPrompt(wrapped);
      return;
    }

    if (type === 'openLink') {
      const href = typeof content === 'string' ? content : content?.href || content?.url;
      if (href && /^https?:\/\//i.test(href)) {
        this.api.openExternalUrl(href);
      }
      return;
    }

    if (type === 'host-invoke') {
      await this.handleHostInvoke(content);
    }
  }

  private async handleHostInvoke(req: { id: string; cmd: string; args?: any }) {
    const reply = (result: any, error?: string) => {
      this.postDown('host-result', {
        id: req.id,
        ...(error ? { error } : { result }),
      });
    };

    try {
      if (req.cmd === 'read-file-base64') {
        const res = await this.api.post('md/read-image-base64', { path: req.args?.path });
        reply({
          ok: true,
          base64: res.base64,
          mime: res.mime,
          bytes: res.bytes,
        });
        return;
      }

      if (req.cmd === 'export-pdf') {
        this.api.toast('正在通过本机 Chromium 渲染 A4 印刷级 PDF…');
        const res = await this.api.post('pdf/export', {
          html: req.args?.html,
          title: req.args?.title || this.fileName.replace(/\.md$/i, ''),
          name: req.args?.name || this.fileName.replace(/\.md$/i, ''),
          jobId: req.args?.jobId,
          markdownPath: this.filePath,
        });
        this.api.toast(`PDF 导出成功（${res.pages} 页）：${res.outputPath}`);
        reply({ ok: true, path: res.outputPath, bytes: res.bytes, pages: res.pages });
        return;
      }

      if (req.cmd === 'export-pdf-cancel') {
        const res = await this.api.post('pdf/cancel', { jobId: req.args?.jobId });
        reply(res);
        return;
      }

      if (req.cmd === 'aiStatus') {
        reply({ ok: true, available: true, provider: 'antigravity-studio' });
        return;
      }

      if (req.cmd === 'aiRewrite') {
        const p = req.args?.payload || {};
        const selected = p.selectedText || p.text || '';
        const instruction = p.instruction || p.prompt || '请润色并优化这段内容';
        if (this.dirty) await this.save().catch(() => {});
        this.cb.onDirectChatPrompt(
          [
            `[MarkPilot Studio · 修改此处]`,
            `文件路径: ${this.filePath}`,
            `基准版本 (baseRevision): ${this.revision}`,
            `修改要求: ${instruction}`,
            '选区原文:',
            '```markdown',
            selected,
            '```',
            '请调用 `studio_edit_markdown` 直接在文档原位应用修改。',
          ].join('\n')
        );
        reply({
          ok: false,
          code: 'delegated-to-antigravity',
          message: '已发送至右侧反重力 AI 对话框实时协同修改（修改将自动热更新至当前编辑器）',
        });
        return;
      }

      reply(null);
    } catch (err: any) {
      reply(null, String(err?.message || err));
    }
  }

  private requestCurrentText(timeoutMs = 5000): Promise<string> {
    if (!this.opened) return Promise.resolve(this.initialContent);
    return new Promise((resolve) => {
      const reqId = `snap-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
      const timer = window.setTimeout(() => {
        this.snapshotWaiters.delete(reqId);
        resolve(this.initialContent);
      }, timeoutMs);
      this.snapshotWaiters.set(reqId, (txt) => {
        window.clearTimeout(timer);
        this.initialContent = txt;
        resolve(txt);
      });
      this.postDown('requestText', {
        protocol: 2,
        docToken: this.docToken,
        id: reqId,
      });
    });
  }

  async save(): Promise<void> {
    if (this.autosaveTimer) {
      window.clearTimeout(this.autosaveTimer);
      this.autosaveTimer = null;
    }
    const text = await this.requestCurrentText();
    const res = await this.api.post('md/save', {
      filePath: this.filePath,
      content: text,
      client: this.liveTicket?.client,
      epoch: this.liveTicket?.epoch,
      version: this.liveTicket?.version,
    });
    if (res.revision) {
      this.revision = res.revision;
      this.cb.onRevisionChange(this.revision);
    }
    if (this.liveTicket && Number.isSafeInteger(res.savedVersion)) {
      this.liveTicket.savedVersion = res.savedVersion;
    }
    this.dirty = false;
    this.cb.onDirtyChange(false);
  }

  onLiveRefresh(event: any): void {
    if (event.revision) {
      this.revision = event.revision;
      this.cb.onRevisionChange(this.revision);
    }
    if (this.opened && this.liveTicket) {
      if (Number.isSafeInteger(event.version)) {
        this.liveTicket.version = event.version;
      }
      this.postDown('live-refresh', {
        protocol: 2,
        docToken: this.docToken,
      });
      if (this.autosaveTimer) window.clearTimeout(this.autosaveTimer);
      this.autosaveTimer = window.setTimeout(() => {
        void this.save().catch(() => {});
      }, 650);
    } else if (this.opened) {
      void this.reloadFromDisk();
    }
  }

  async reloadFromDisk(): Promise<void> {
    const openData = await this.api.post('md/open', { filePath: this.filePath });
    this.initialContent = openData.content ?? '';
    this.revision = openData.revision ?? '';
    this.cb.onRevisionChange(this.revision);
    try {
      const win = this.iframe?.contentWindow as any;
      if (win?.mpEngine) {
        const view = win.mpEngine._view?.();
        if (view) {
          const cur = view.state.doc.toString();
          if (cur !== this.initialContent) {
            view.dispatch({
              changes: { from: 0, to: cur.length, insert: this.initialContent },
            });
          }
        }
      }
    } catch {
      // ignore cross-frame edge cases
    }
    this.dirty = false;
    this.cb.onDirtyChange(false);
  }

  applyTheme(dark: boolean, transparent: boolean): void {
    this.currentDark = dark;
    this.currentTransparent = transparent;
    this.postDown('theme', { dark, mode: dark ? 'dark' : 'light' });
    this.postDown('appearance', { transparent, workbenchCollapsed: false });
  }

  jumpTo(target: JumpTarget): void {
    if (!target.line) return;
    if (!this.opened) {
      this.pendingJump = target;
      return;
    }
    this.scrollToLine(target.line);
  }

  private scrollToLine(lineNumber: number) {
    try {
      const win = this.iframe?.contentWindow as any;
      const view = win?.mpEngine?._view?.();
      if (!view) return;
      const clamped = Math.max(1, Math.min(view.state.doc.lines, lineNumber));
      const line = view.state.doc.line(clamped);
      view.dispatch({
        selection: { anchor: line.from },
        scrollIntoView: true,
      });
      view.focus();
    } catch {
      // ignore
    }
  }

  insertMarkdownSnippet(snippet: string): boolean {
    try {
      const win = this.iframe?.contentWindow as any;
      const view = win?.mpEngine?._view?.();
      if (!view) return false;
      const sel = view.state.selection.main;
      const insert = `\n${snippet}\n`;
      view.dispatch({
        changes: { from: sel.to, to: sel.to, insert },
        selection: { anchor: sel.to + insert.length },
        scrollIntoView: true,
      });
      this.dirty = true;
      this.cb.onDirtyChange(true);
      void this.save();
      return true;
    } catch {
      return false;
    }
  }

  destroy(): void {
    if (this.autosaveTimer) window.clearTimeout(this.autosaveTimer);
    if (this.boundMessageListener) {
      window.removeEventListener('message', this.boundMessageListener);
    }
    if (this.liveTicket?.client) {
      void this.api.post('md/live', { action: 'leave', client: this.liveTicket.client }).catch(() => {});
    }
    this.iframe?.remove();
    this.iframe = null;
  }
}
