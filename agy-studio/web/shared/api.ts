import type { SelectionTargetPayload } from './types';

export interface StudioRuntimeConfig {
  baseUrl: string;
  wsUrl: string;
  bridgeNonce: string;
  initialWorkspace: string;
  initialFile: string;
  initialTheme: 'dark' | 'light';
}

export function resolveRuntimeConfig(): StudioRuntimeConfig {
  const params = new URLSearchParams(window.location.search);
  // Path is /s/<token>/workbench/index.html
  const match = /^(.*\/s\/[^/]+)\/workbench(?:\/.*)?$/.exec(window.location.pathname);
  const baseUrl = params.get('baseUrl') || (match ? `${window.location.origin}${match[1]}` : window.location.origin);
  const wsProto = window.location.protocol === 'https:' ? 'wss:' : 'ws:';
  const wsPath = match ? `${match[1]}/ws` : '/ws';
  const wsUrl = params.get('wsUrl') || `${wsProto}//${window.location.host}${wsPath}`;

  return {
    baseUrl,
    wsUrl,
    bridgeNonce: params.get('nonce') || '',
    initialWorkspace: params.get('workspace') || '',
    initialFile: params.get('file') || '',
    initialTheme: params.get('theme') === 'light' ? 'light' : 'dark',
  };
}

export class StudioApiClient {
  readonly config: StudioRuntimeConfig;
  private ws: WebSocket | null = null;
  private wsListeners = new Set<(event: any) => void>();
  private hostCapabilities: { message: boolean; updateModelContext: boolean; openLinks: boolean } = {
    message: true,
    updateModelContext: true,
    openLinks: true,
  };
  private toastHandler: ((msg: string) => void) | null = null;
  private promptHandler: ((opts: { title: string; defaultValue?: string; placeholder?: string }) => Promise<string | null>) | null = null;

  constructor(config = resolveRuntimeConfig()) {
    this.config = config;
    this.setupParentBridge();
    this.connectWebSocket();
  }

  onToast(fn: (msg: string) => void) {
    this.toastHandler = fn;
  }

  toast(msg: string) {
    if (this.toastHandler) this.toastHandler(msg);
  }

  onPromptInput(fn: (opts: { title: string; defaultValue?: string; placeholder?: string }) => Promise<string | null>) {
    this.promptHandler = fn;
  }

  async promptInput(title: string, defaultValue = '', placeholder = ''): Promise<string | null> {
    if (this.promptHandler) {
      return this.promptHandler({ title, defaultValue, placeholder });
    }
    try {
      return window.prompt(title, defaultValue);
    } catch {
      return defaultValue || null;
    }
  }

  private setupParentBridge() {
    window.addEventListener('message', (ev) => {
      const data = ev.data;
      if (!data || data.__agyStudio !== true || data.dir !== 'down') return;
      if (data.type === 'capabilities' && data.capabilities) {
        this.hostCapabilities = {
          message: !!data.capabilities.message,
          updateModelContext: !!data.capabilities.updateModelContext,
          openLinks: !!data.capabilities.openLinks,
        };
      }
      for (const fn of this.wsListeners) {
        fn({ type: `host:${data.type}`, payload: data });
      }
    });

    if (window.parent && window.parent !== window) {
      window.parent.postMessage(
        { __agyStudio: true, dir: 'up', nonce: this.config.bridgeNonce, type: 'workbench-ready' },
        '*'
      );
    }
  }

  private connectWebSocket() {
    try {
      const ws = new WebSocket(this.config.wsUrl);
      this.ws = ws;
      ws.addEventListener('message', (ev) => {
        try {
          const parsed = JSON.parse(String(ev.data));
          for (const fn of this.wsListeners) fn(parsed);
        } catch {
          // ignore malformed event
        }
      });
      ws.addEventListener('close', () => {
        setTimeout(() => this.connectWebSocket(), 2000);
      });
    } catch {
      // retry later
    }
  }

  onEvent(fn: (event: any) => void): () => void {
    this.wsListeners.add(fn);
    return () => this.wsListeners.delete(fn);
  }

  async get<T = any>(route: string, params?: Record<string, string | number | undefined>): Promise<T> {
    const qs = new URLSearchParams();
    if (params) {
      for (const [k, v] of Object.entries(params)) {
        if (v !== undefined && v !== null && v !== '') qs.set(k, String(v));
      }
    }
    const url = `${this.config.baseUrl}/api/${route}${qs.toString() ? '?' + qs.toString() : ''}`;
    const res = await fetch(url, { cache: 'no-store' });
    const json = await res.json();
    if (!res.ok || json?.ok === false) {
      throw new Error(json?.error || `HTTP ${res.status} on ${route}`);
    }
    return json as T;
  }

  async post<T = any>(route: string, body: Record<string, any> = {}): Promise<T> {
    const url = `${this.config.baseUrl}/api/${route}`;
    const res = await fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(body),
    });
    const json = await res.json();
    if (!res.ok || json?.ok === false) {
      throw new Error(json?.error || `HTTP ${res.status} on ${route}`);
    }
    return json as T;
  }

  /**
   * Attaches selected content as a native context pill on Antigravity's chat input (`app.updateModelContext`),
   * or copies to clipboard when opened in standalone/global mode.
   */
  async attachQuoteToChat(target: SelectionTargetPayload) {
    const contextText = [
      `[MarkPilot Studio 引用 · ${target.locationLabel}]`,
      `文件: ${target.filePath}`,
      target.revision ? `版本: ${target.revision}` : '',
      '```',
      target.selectedText,
      '```',
    ]
      .filter(Boolean)
      .join('\n');

    if (window.parent && window.parent !== window && this.hostCapabilities.updateModelContext) {
      window.parent.postMessage(
        {
          __agyStudio: true,
          dir: 'up',
          nonce: this.config.bridgeNonce,
          type: 'update-context',
          text: contextText,
        },
        '*'
      );
      this.toast(`已挂载引用到右侧 AI 输入框（${target.locationLabel}）`);
      return;
    }

    try {
      await navigator.clipboard.writeText(contextText);
      this.toast('当前为独立全屏视图，已将结构化引用复制到剪贴板，可直接粘贴到对话');
    } catch {
      this.toast('引用已准备就绪');
    }
  }

  /**
   * Sends a structured co-editing instruction straight into Antigravity's active AI conversation (`app.sendMessage`).
   */
  async sendPromptToChat(promptText: string, startBackgroundConversation = false) {
    if (window.parent && window.parent !== window && this.hostCapabilities.message) {
      window.parent.postMessage(
        {
          __agyStudio: true,
          dir: 'up',
          nonce: this.config.bridgeNonce,
          type: 'send-message',
          text: promptText,
          newConversation: startBackgroundConversation,
        },
        '*'
      );
      this.toast('已提交给右侧反重力 AI 协同执行');
      return;
    }

    // In global full-screen mode (no active chat pane), can start a background conversation in same project or copy!
    if (window.parent && window.parent !== window) {
      window.parent.postMessage(
        {
          __agyStudio: true,
          dir: 'up',
          nonce: this.config.bridgeNonce,
          type: 'send-message',
          text: promptText,
          newConversation: true,
        },
        '*'
      );
      this.toast('已在当前项目发起后台 AI 协同修改任务');
      return;
    }

    try {
      await navigator.clipboard.writeText(promptText);
      this.toast('独立浏览器模式：已复制 AI 协同指令到剪贴板');
    } catch {
      this.toast('指令已生成');
    }
  }

  openExternalUrl(url: string) {
    if (window.parent && window.parent !== window && this.hostCapabilities.openLinks) {
      window.parent.postMessage(
        {
          __agyStudio: true,
          dir: 'up',
          nonce: this.config.bridgeNonce,
          type: 'open-link',
          url,
        },
        '*'
      );
      return;
    }
    window.open(url, '_blank', 'noopener');
  }
}
