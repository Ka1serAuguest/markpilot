import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from '@modelcontextprotocol/ext-apps';

declare global {
  interface Window {
    __STUDIO_BOOTSTRAP__?: {
      daemonOrigin: string;
      baseUrl: string;
      wsUrl: string;
      workbenchUrl: string;
      defaultWorkspace: string;
    };
  }
}

const bridgeNonce = Math.random().toString(36).slice(2) + Date.now().toString(36);
const frame = document.getElementById('studio-frame') as HTMLIFrameElement;
const statusEl = document.getElementById('boot-status') as HTMLElement;

let currentBootstrap = window.__STUDIO_BOOTSTRAP__ || null;
let currentTheme: 'dark' | 'light' = 'dark';
let frameReady = false;
const pendingDownward: any[] = [];

function postDown(payload: Record<string, any>) {
  const msg = { __agyStudio: true, dir: 'down', ...payload };
  if (!frameReady || !frame?.contentWindow) {
    pendingDownward.push(msg);
    return;
  }
  const targetOrigin = currentBootstrap?.daemonOrigin || '*';
  frame.contentWindow.postMessage(msg, targetOrigin);
}

function mountIframe(params: Record<string, any> = {}) {
  const boot = currentBootstrap;
  if (!boot || !boot.baseUrl) {
    if (statusEl) statusEl.textContent = 'Waiting for Studio Daemon connection…';
    return;
  }
  const url = new URL(`${boot.baseUrl}/workbench/index.html`);
  url.searchParams.set('nonce', bridgeNonce);
  url.searchParams.set('theme', currentTheme);
  if (params.workspaceRoot || boot.defaultWorkspace) {
    url.searchParams.set('workspace', params.workspaceRoot || boot.defaultWorkspace);
  }
  if (params.filePath) url.searchParams.set('file', params.filePath);
  if (params.jump?.line) url.searchParams.set('line', String(params.jump.line));
  if (params.jump?.sheet) url.searchParams.set('sheet', String(params.jump.sheet));
  if (params.jump?.range) url.searchParams.set('range', String(params.jump.range));
  if (params.jump?.slideIndex) url.searchParams.set('slide', String(params.jump.slideIndex));
  if (params.jump?.timeSeconds !== undefined && params.jump?.timeSeconds !== null) {
    url.searchParams.set('t', String(params.jump.timeSeconds));
  }

  if (!frame.src) {
    frame.src = url.toString();
    frame.addEventListener('load', () => {
      if (statusEl) statusEl.style.display = 'none';
    });
  } else if (params.filePath) {
    postDown({ type: 'open-target', ...params });
  }
}

const app = new App({ name: 'MarkPilot Studio', version: '1.0.0' }, {});

// Register handlers BEFORE app.connect() per Antigravity MCP Apps spec
app.ontoolinput = ({ arguments: args }) => {
  if (args && typeof args === 'object') {
    postDown({ type: 'tool-input', args });
  }
};

app.ontoolresult = (result) => {
  const sc = (result?.structuredContent || {}) as Record<string, any>;
  if (sc.baseUrl && sc.daemonOrigin) {
    currentBootstrap = {
      daemonOrigin: sc.daemonOrigin,
      baseUrl: sc.baseUrl,
      wsUrl: sc.wsUrl,
      workbenchUrl: sc.workbenchUrl,
      defaultWorkspace: sc.workspaceRoot || '',
    };
  }
  mountIframe(sc);
};

app.onhostcontextchanged = (ctx) => {
  if (ctx.theme) {
    applyDocumentTheme(ctx.theme);
    currentTheme = ctx.theme === 'light' ? 'light' : 'dark';
    postDown({ type: 'theme', theme: currentTheme });
  }
  if (ctx.styles?.variables) {
    applyHostStyleVariables(ctx.styles.variables);
  }
};

window.addEventListener('message', async (ev) => {
  const data = ev.data;
  if (!data || data.__agyStudio !== true || data.dir !== 'up') return;
  if (data.nonce !== bridgeNonce) return;

  if (data.type === 'workbench-ready') {
    frameReady = true;
    const caps = app.getHostCapabilities() || {};
    postDown({
      type: 'capabilities',
      capabilities: {
        message: !!caps.message,
        updateModelContext: !!caps.updateModelContext,
        openLinks: !!caps.openLinks,
        serverTools: !!caps.serverTools,
      },
    });
    postDown({ type: 'theme', theme: currentTheme });
    while (pendingDownward.length > 0) {
      const next = pendingDownward.shift();
      frame.contentWindow?.postMessage(next, currentBootstrap?.daemonOrigin || '*');
    }
    return;
  }

  if (data.type === 'update-context' && typeof data.text === 'string') {
    try {
      await app.updateModelContext({
        content: [{ type: 'text', text: data.text }],
      });
    } catch (err) {
      console.warn('[mcp-shell] updateModelContext failed:', err);
    }
    return;
  }

  if (data.type === 'send-message' && typeof data.text === 'string') {
    try {
      const req: any = {
        role: 'user',
        content: [{ type: 'text', text: data.text }],
      };
      if (data.newConversation) {
        req._meta = { 'com.google.antigravity/message': { target: 'new' } };
      }
      await app.sendMessage(req);
    } catch (err) {
      console.warn('[mcp-shell] sendMessage failed:', err);
    }
    return;
  }

  if (data.type === 'open-link' && typeof data.url === 'string') {
    try {
      await app.openLink({ url: data.url });
    } catch {
      window.open(data.url, '_blank', 'noopener');
    }
  }
});

async function boot() {
  // Mount immediately using server-injected __STUDIO_BOOTSTRAP__ so there is zero blank delay
  if (currentBootstrap) {
    mountIframe({});
  }

  try {
    await app.connect();
    const ctx = app.getHostContext();
    if (ctx?.theme) {
      applyDocumentTheme(ctx.theme);
      currentTheme = ctx.theme === 'light' ? 'light' : 'dark';
    }
    if (ctx?.styles?.variables) {
      applyHostStyleVariables(ctx.styles.variables);
    }
    const caps = app.getHostCapabilities() || {};
    postDown({
      type: 'capabilities',
      capabilities: {
        message: !!caps.message,
        updateModelContext: !!caps.updateModelContext,
        openLinks: !!caps.openLinks,
        serverTools: !!caps.serverTools,
      },
    });
    postDown({ type: 'theme', theme: currentTheme });
  } catch (err) {
    // Standalone browser preview mode
    console.info('[mcp-shell] Running outside MCP host:', err);
    mountIframe({});
  }
}

void boot();
