import './styles.css';
import { EditorState } from '@codemirror/state';
import { lineNumbers } from '@codemirror/view';
import { oneDark } from '@codemirror/theme-one-dark';
import { MergeView } from '@codemirror/merge';

import { StudioApiClient, resolveRuntimeConfig } from '../shared/api';
import type {
  DiffDetail,
  DiffEntry,
  EditorTabInstance,
  FileCategory,
  JumpTarget,
  SelectionTargetPayload,
  WorkspaceFileItem,
} from '../shared/types';
import { MarkpilotMarkdownTab } from '../adapters/md-markpilot';
import { CodeEditorTab } from '../adapters/code-cm6';
import { UniverSheetTab } from '../adapters/sheet-univer';
import { WordCanvasTab } from '../adapters/word-canvas';
import { SlideCanvasTab } from '../adapters/slide-canvas';
import { ProVideoTab } from '../adapters/video-pro';

function iconForCategory(cat: FileCategory, fileName = ''): string {
  const lower = fileName.toLowerCase();
  if (/\.(png|jpe?g|gif|webp|svg|bmp|ico|avif)$/.test(lower)) return '🖼️';
  if (/\.(vtt|srt)$/.test(lower)) return '💬';
  if (/\.pyw?$/.test(lower)) return '🐍';
  switch (cat) {
    case 'markdown': return '📝';
    case 'xlsx': return '📊';
    case 'docx': return '📘';
    case 'pptx': return '📽️';
    case 'media': return '🎬';
    default: return '💻';
  }
}

function detectCatClient(filePath: string): FileCategory {
  const m = /\.([a-z0-9]+)$/i.exec(filePath);
  const ext = m ? `.${m[1].toLowerCase()}` : '';
  if (['.md', '.markdown', '.mdx'].includes(ext)) return 'markdown';
  if (['.xlsx', '.xls', '.csv', '.tsv'].includes(ext)) return 'xlsx';
  if (ext === '.docx') return 'docx';
  if (ext === '.pptx') return 'pptx';
  if (['.mp4', '.webm', '.mkv', '.mov', '.avi', '.m4v', '.mp3', '.wav', '.ogg', '.m4a', '.flac'].includes(ext)) {
    return 'media';
  }
  return 'code';
}

function normalizeSlash(p: string): string {
  return String(p || '').replace(/\\/g, '/').toLowerCase();
}

const PRESET_CHIPS: Record<FileCategory, string[]> = {
  markdown: [
    '润色并提升学术/技术表达流畅度',
    '校验这段公式推导并在下方补充详细步骤',
    '翻译成地道英文并附在原段下方',
    '提炼要点整理为清晰的 Markdown 表格',
    '根据上下文补全一段 Mermaid 架构流程图',
  ],
  code: [
    '重构优化这段代码的可读性与性能',
    '补充完整的类型注解与边界异常处理',
    '修复潜在 Bug 并添加关键注释',
    '为这段函数补充单元测试逻辑',
  ],
  xlsx: [
    '为当前表格自动填充汇总/均值/占比 Excel 公式',
    '清洗规范化数据格式并美化表头背景配色',
    '新增一个「数据分析汇总」Sheet 并建立跨表公式',
    '根据已有季度数据预测下一季度趋势列',
  ],
  docx: [
    '按正式方案书风格润色并扩写这段内容',
    '在这段下方插入一张结构化的对比分析表格',
    '提炼核心结论并优化小标题层级结构',
    '精简冗余表述，保留关键指标与行动项',
  ],
  pptx: [
    '重写优化本页幻灯片文案，使其更具演讲冲击力',
    '在本页后新增一页架构亮点与数据指标对比页',
    '为本页补充一份自然流畅的 1 分钟演讲者备注词',
    '把这段大纲拆分为 3 页图文并茂的汇报幻灯片',
  ],
  media: [
    '总结这段视频的画面演示步骤与核心结论',
  ],
};

class MarkpilotStudioWorkbench {
  private api: StudioApiClient;
  private workspaceRoot = '';
  private allFiles: WorkspaceFileItem[] = [];
  private filterCat: 'all' | 'markdown' | 'office' | 'code' | 'media' = 'all';
  private searchQuery = '';
  private dark = true;
  private transparent = false;
  private sidebarCollapsed = false;

  private tabs = new Map<string, { tab: EditorTabInstance; paneEl: HTMLElement; tabBtnEl: HTMLElement }>();
  private activeTabId: string | null = null;
  private pendingEditTarget: SelectionTargetPayload | null = null;
  private diffMergeView: MergeView | null = null;

  // DOM refs
  private sidebarEl!: HTMLElement;
  private wsInputEl!: HTMLInputElement;
  private searchInputEl!: HTMLInputElement;
  private fileListEl!: HTMLElement;
  private tabsBarEl!: HTMLElement;
  private stageEl!: HTMLElement;
  private welcomeEl!: HTMLElement;
  private savePillEl!: HTMLElement;
  private diffCountEl!: HTMLElement;
  private editModalBackdrop!: HTMLElement;
  private promptModalBackdrop!: HTMLElement;
  private promptResolver: ((val: string | null) => void) | null = null;
  private diffDrawerEl!: HTMLElement;
  private toastEl!: HTMLElement;
  private toastTimer: number | null = null;

  constructor() {
    const cfg = resolveRuntimeConfig();
    this.api = new StudioApiClient(cfg);
    this.dark = cfg.initialTheme !== 'light';
    this.workspaceRoot = cfg.initialWorkspace;
    this.applyRootAttributes();
    this.buildLayout();
    this.api.onToast((m) => this.showToast(m));
    this.api.onPromptInput((opts) => this.openPromptModal(opts));
    this.bindRealtimeEvents();
    void this.bootstrap(cfg.initialFile);
  }

  private applyRootAttributes() {
    document.documentElement.setAttribute('data-studio-theme', this.dark ? 'dark' : 'light');
    document.documentElement.setAttribute('data-studio-transparent', this.transparent ? 'on' : 'off');
  }

  private showToast(msg: string) {
    if (!this.toastEl) return;
    this.toastEl.textContent = msg;
    this.toastEl.classList.add('is-visible');
    if (this.toastTimer) window.clearTimeout(this.toastTimer);
    this.toastTimer = window.setTimeout(() => {
      this.toastEl.classList.remove('is-visible');
    }, 3200);
  }

  private buildLayout() {
    const root = document.getElementById('app')!;
    root.innerHTML = `
      <div class="studio-app">
        <aside class="studio-sidebar" data-role="sidebar">
          <div class="studio-brand">
            <div class="studio-brand-title">
              <span class="studio-brand-dot"></span>
              <span>MarkPilot Studio</span>
            </div>
            <button type="button" class="studio-rbtn" data-ui="refresh-tree" title="刷新目录树">↻</button>
          </div>
          <div class="studio-ws-bar">
            <div class="studio-ws-row">
              <input type="text" class="studio-input" data-role="ws-input" placeholder="工作区绝对路径…" title="输入目录回车切换工作区" />
              <button type="button" class="studio-rbtn" data-ui="switch-ws">进入</button>
            </div>
            <input type="text" class="studio-input" data-role="search-input" placeholder="🔍 搜索文件名 / 路径…" />
            <div class="studio-filter-pills" data-role="filter-pills">
              <button type="button" class="studio-pill is-active" data-filter="all">全部</button>
              <button type="button" class="studio-pill" data-filter="markdown">MD</button>
              <button type="button" class="studio-pill" data-filter="office">Office</button>
              <button type="button" class="studio-pill" data-filter="code">代码</button>
              <button type="button" class="studio-pill" data-filter="media">视频</button>
            </div>
          </div>
          <div class="studio-new-bar">
            <button type="button" class="studio-new-chip" data-new=".md">＋MD</button>
            <button type="button" class="studio-new-chip" data-new=".xlsx">＋Excel</button>
            <button type="button" class="studio-new-chip" data-new=".docx">＋Word</button>
            <button type="button" class="studio-new-chip" data-new=".pptx">＋PPT</button>
            <button type="button" class="studio-new-chip" data-new=".py">＋Code</button>
          </div>
          <div class="studio-file-list" data-role="file-list"></div>
        </aside>

        <section class="studio-workspace-col">
          <header class="studio-topbar">
            <button type="button" class="studio-rbtn" data-ui="toggle-sidebar" title="展开/收起工作区文件树">☰ 文件</button>
            <div class="studio-tabs-scroll" data-role="tabs-bar"></div>
            <div class="studio-top-actions">
              <span class="studio-save-pill" data-role="save-pill">就绪</span>
              <button type="button" class="studio-btn studio-btn-ghost" data-ui="toggle-transparent" title="开启透明背景透出反重力壁纸">✨ 透明底</button>
              <button type="button" class="studio-btn studio-btn-ghost" data-ui="toggle-theme" title="切换深浅色主题">🌓</button>
              <button type="button" class="studio-btn studio-btn-ghost" data-ui="open-diff" title="查看多轮人机协同修改记录与一键回退">🕓 Diff 台账 <span data-role="diff-count"></span></button>
            </div>
          </header>

          <main class="studio-main-stage" data-role="stage">
            <div class="studio-welcome" data-role="welcome">
              <h2>MarkPilot Studio · 全能人机协同工作台</h2>
              <p>原装零改动集成 MarkPilot CM6 Markdown/公式/Mermaid 内核，内置多语言代码编辑器、Univer Excel 表格、A4 分页 Word、可视化画布 PPT 与 HTTP 206 流媒体播放器。与右侧反重力 AI 同屏实时共编。</p>
              <div class="studio-welcome-cards">
                <div class="studio-welcome-card" data-quick-new=".md">
                  <strong>📝 新建 Markdown / 公式笔记</strong>
                  <span>点击渲染公式跳源码、表格内独立编辑公式、A4 PDF 导出</span>
                </div>
                <div class="studio-welcome-card" data-quick-new=".xlsx">
                  <strong>📊 新建 Excel 电子表格</strong>
                  <span>Univer 多表实时公式重算 + AI 批量写公式填表</span>
                </div>
                <div class="studio-welcome-card" data-quick-new=".docx">
                  <strong>📘 新建 Word 分页文档</strong>
                  <span>真实 A4 纸张页眉页脚排版 + OpenXML 节点保真回写</span>
                </div>
                <div class="studio-welcome-card" data-quick-new=".pptx">
                  <strong>📽️ 新建 PPT 演示文稿</strong>
                  <span>缩放旋转对齐吸附画布 + AI 按大纲生成/改写幻灯片</span>
                </div>
              </div>
            </div>
          </main>
        </section>
      </div>

      <!-- 「修改此处」AI Co-Editing Modal -->
      <div class="studio-modal-backdrop" data-role="edit-modal">
        <div class="studio-modal">
          <div class="studio-modal-head">
            <span data-role="modal-title">✨ 修改此处 · 提交给右侧反重力 AI</span>
            <button type="button" class="studio-rbtn" data-ui="close-modal">✕</button>
          </div>
          <div class="studio-modal-preview" data-role="modal-preview"></div>
          <div class="studio-chip-row" data-role="modal-chips"></div>
          <textarea class="studio-textarea" data-role="modal-input" placeholder="输入具体修改要求（回车或点击下方提交，AI 修改后将实时热更新回当前画布，并记入可一键撤回的 Diff 台账）…"></textarea>
          <div class="studio-modal-foot">
            <button type="button" class="studio-btn studio-btn-ghost" data-ui="close-modal">取消</button>
            <button type="button" class="studio-btn studio-btn-accent" data-ui="submit-edit">🚀 发送给当前对话协同修改</button>
          </div>
        </div>
      </div>

      <!-- Sandbox-Safe Input Prompt Modal (replaces window.prompt inside MCP App iframes) -->
      <div class="studio-modal-backdrop" data-role="prompt-modal">
        <div class="studio-modal" style="max-width:440px;">
          <div class="studio-modal-head">
            <span data-role="prompt-title">请输入</span>
            <button type="button" class="studio-rbtn" data-ui="cancel-prompt">✕</button>
          </div>
          <input type="text" class="studio-input" style="height:34px;font-size:13px;" data-role="prompt-input" />
          <div class="studio-modal-foot">
            <button type="button" class="studio-btn studio-btn-ghost" data-ui="cancel-prompt">取消</button>
            <button type="button" class="studio-btn studio-btn-accent" data-ui="confirm-prompt">确定</button>
          </div>
        </div>
      </div>

      <!-- Multi-Round Diff & 1-Click Rollback Drawer -->
      <aside class="studio-diff-drawer" data-role="diff-drawer">
        <div class="studio-diff-head">
          <span>🕓 多轮人机修改历史与 Diff 回滚台账</span>
          <div style="display:flex;gap:6px;">
            <button type="button" class="studio-rbtn" data-ui="refresh-diffs">↻ 刷新</button>
            <button type="button" class="studio-rbtn" data-ui="close-diff">✕ 关闭</button>
          </div>
        </div>
        <div class="studio-diff-body">
          <div class="studio-diff-list" data-role="diff-list"></div>
          <div class="studio-diff-viewer">
            <div class="studio-diff-viewer-bar">
              <span class="studio-subtoolbar-hint" data-role="diff-summary">选择左侧一条记录查看修改前后双栏对比</span>
              <button type="button" class="studio-btn studio-btn-accent" data-ui="rollback-selected" style="display:none">⏪ 一键撤回此轮修改</button>
            </div>
            <div class="studio-diff-merge-host" data-role="diff-merge"></div>
          </div>
        </div>
      </aside>

      <div class="studio-toast" data-role="toast"></div>
    `;

    this.sidebarEl = root.querySelector('[data-role="sidebar"]')!;
    this.wsInputEl = root.querySelector('[data-role="ws-input"]')!;
    this.searchInputEl = root.querySelector('[data-role="search-input"]')!;
    this.fileListEl = root.querySelector('[data-role="file-list"]')!;
    this.tabsBarEl = root.querySelector('[data-role="tabs-bar"]')!;
    this.stageEl = root.querySelector('[data-role="stage"]')!;
    this.welcomeEl = root.querySelector('[data-role="welcome"]')!;
    this.savePillEl = root.querySelector('[data-role="save-pill"]')!;
    this.diffCountEl = root.querySelector('[data-role="diff-count"]')!;
    this.editModalBackdrop = root.querySelector('[data-role="edit-modal"]')!;
    this.promptModalBackdrop = root.querySelector('[data-role="prompt-modal"]')!;
    this.diffDrawerEl = root.querySelector('[data-role="diff-drawer"]')!;
    this.toastEl = root.querySelector('[data-role="toast"]')!;

    // Auto-collapse sidebar on narrow panes (< 760px) so editors & tabs get maximum room, expandable anytime as overlay!
    if (window.innerWidth < 760) {
      this.sidebarCollapsed = true;
      this.sidebarEl.classList.add('is-collapsed');
    }
    window.addEventListener('resize', () => {
      if (window.innerWidth < 760 && !this.sidebarCollapsed) {
        this.sidebarCollapsed = true;
        this.sidebarEl.classList.add('is-collapsed');
      }
    });

    this.wireChromeEvents(root);
  }

  private wireChromeEvents(root: HTMLElement) {
    root.addEventListener('click', (ev) => {
      const target = ev.target as HTMLElement;

      const uiBtn = target.closest('[data-ui]') as HTMLElement | null;
      if (uiBtn) {
        const act = uiBtn.dataset.ui;
        if (act === 'toggle-sidebar') {
          this.sidebarCollapsed = !this.sidebarCollapsed;
          this.sidebarEl.classList.toggle('is-collapsed', this.sidebarCollapsed);
        } else if (act === 'refresh-tree') {
          void this.refreshWorkspaceTree();
        } else if (act === 'switch-ws') {
          const val = this.wsInputEl.value.trim();
          if (val) {
            this.workspaceRoot = val;
            void this.refreshWorkspaceTree();
          }
        } else if (act === 'toggle-transparent') {
          this.transparent = !this.transparent;
          uiBtn.classList.toggle('is-active', this.transparent);
          this.applyRootAttributes();
          this.tabs.forEach(({ tab }) => tab.applyTheme?.(this.dark, this.transparent));
        } else if (act === 'toggle-theme') {
          this.dark = !this.dark;
          this.applyRootAttributes();
          this.tabs.forEach(({ tab }) => tab.applyTheme?.(this.dark, this.transparent));
        } else if (act === 'open-diff') {
          this.diffDrawerEl.classList.toggle('is-open');
          if (this.diffDrawerEl.classList.contains('is-open')) {
            void this.loadDiffDrawer();
          }
        } else if (act === 'close-diff') {
          this.diffDrawerEl.classList.remove('is-open');
        } else if (act === 'refresh-diffs') {
          void this.loadDiffDrawer();
        } else if (act === 'close-modal') {
          this.editModalBackdrop.classList.remove('is-open');
        } else if (act === 'submit-edit') {
          void this.submitEditModal();
        } else if (act === 'cancel-prompt') {
          this.settlePromptModal(null);
        } else if (act === 'confirm-prompt') {
          const inp = this.promptModalBackdrop.querySelector('[data-role="prompt-input"]') as HTMLInputElement;
          this.settlePromptModal(inp.value);
        }
      }

      const filterBtn = target.closest('button[data-filter]') as HTMLElement | null;
      if (filterBtn) {
        this.filterCat = (filterBtn.dataset.filter as any) || 'all';
        root.querySelectorAll('button[data-filter]').forEach((b) => b.classList.toggle('is-active', b === filterBtn));
        this.renderFileTree();
      }

      const newBtn = target.closest('[data-new], [data-quick-new]') as HTMLElement | null;
      if (newBtn) {
        const ext = newBtn.dataset.new || newBtn.dataset.quickNew || '.md';
        void this.promptCreateNewFile(ext);
      }
    });

    this.wsInputEl.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && this.wsInputEl.value.trim()) {
        this.workspaceRoot = this.wsInputEl.value.trim();
        void this.refreshWorkspaceTree();
      }
    });

    this.searchInputEl.addEventListener('input', () => {
      this.searchQuery = this.searchInputEl.value.trim().toLowerCase();
      this.renderFileTree();
    });

    const promptInp = this.promptModalBackdrop.querySelector('[data-role="prompt-input"]') as HTMLInputElement;
    promptInp.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        this.settlePromptModal(promptInp.value);
      } else if (e.key === 'Escape') {
        e.preventDefault();
        this.settlePromptModal(null);
      }
    });

    const modalInp = this.editModalBackdrop.querySelector('[data-role="modal-input"]') as HTMLTextAreaElement;
    modalInp.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) {
        e.preventDefault();
        void this.submitEditModal();
      } else if (e.key === 'Escape') {
        this.editModalBackdrop.classList.remove('is-open');
      }
    });
  }

  private openPromptModal(opts: { title: string; defaultValue?: string; placeholder?: string }): Promise<string | null> {
    if (this.promptResolver) {
      this.promptResolver(null);
      this.promptResolver = null;
    }
    const titleEl = this.promptModalBackdrop.querySelector('[data-role="prompt-title"]') as HTMLElement;
    const inpEl = this.promptModalBackdrop.querySelector('[data-role="prompt-input"]') as HTMLInputElement;
    titleEl.textContent = opts.title;
    inpEl.value = opts.defaultValue ?? '';
    inpEl.placeholder = opts.placeholder ?? '';
    this.promptModalBackdrop.classList.add('is-open');
    setTimeout(() => {
      inpEl.focus();
      inpEl.select();
    }, 20);
    return new Promise((resolve) => {
      this.promptResolver = resolve;
    });
  }

  private settlePromptModal(val: string | null) {
    this.promptModalBackdrop.classList.remove('is-open');
    const r = this.promptResolver;
    this.promptResolver = null;
    if (r) r(val);
  }

  private bindRealtimeEvents() {
    this.api.onEvent((ev) => {
      if (ev.type === 'host:theme') {
        const wantDark = ev.payload?.theme !== 'light';
        if (wantDark !== this.dark) {
          this.dark = wantDark;
          this.applyRootAttributes();
          this.tabs.forEach(({ tab }) => tab.applyTheme?.(this.dark, this.transparent));
        }
      } else if (ev.type === 'host:open-target' || ev.type === 'open-file') {
        const data = ev.type === 'host:open-target' ? ev.payload : ev;
        if (data.workspaceRoot && data.workspaceRoot !== this.workspaceRoot) {
          this.workspaceRoot = data.workspaceRoot;
          void this.refreshWorkspaceTree();
        }
        if (data.filePath) {
          void this.openFileTab(data.filePath, {
            line: data.line ?? data.jump?.line ?? null,
            sheet: data.sheet ?? data.jump?.sheet ?? null,
            range: data.range ?? data.jump?.range ?? null,
            slideIndex: data.slideIndex ?? data.jump?.slideIndex ?? null,
            timeSeconds: data.timeSeconds ?? data.jump?.timeSeconds ?? null,
          });
        }
      } else if (ev.type === 'live-refresh' || ev.type === 'file-updated' || ev.type === 'disk-changed') {
        const targetNorm = normalizeSlash(ev.filePath || '');
        for (const { tab } of this.tabs.values()) {
          if (normalizeSlash(tab.filePath) === targetNorm) {
            if (ev.type === 'disk-changed' && tab.dirty) continue;
            tab.onLiveRefresh?.(ev);
          }
        }
        if (ev.type === 'file-updated') {
          void this.refreshDiffBadge();
          if (this.diffDrawerEl.classList.contains('is-open')) {
            void this.loadDiffDrawer();
          }
        }
      } else if (ev.type === 'diff-recorded') {
        void this.refreshDiffBadge();
      }
    });
  }

  private async bootstrap(initialFile: string) {
    await this.refreshWorkspaceTree();
    await this.refreshDiffBadge();

    const params = new URLSearchParams(window.location.search);
    const jump: JumpTarget = {
      line: params.get('line') ? Number(params.get('line')) : null,
      sheet: params.get('sheet') || null,
      range: params.get('range') || null,
      slideIndex: params.get('slide') ? Number(params.get('slide')) : null,
      timeSeconds: params.get('t') ? Number(params.get('t')) : null,
    };

    if (initialFile) {
      await this.openFileTab(initialFile, jump);
    }
  }

  private async refreshWorkspaceTree() {
    try {
      const res = await this.api.get('workspace/tree', {
        root: this.workspaceRoot || undefined,
      });
      this.workspaceRoot = res.workspaceRoot || this.workspaceRoot;
      this.wsInputEl.value = this.workspaceRoot;
      this.allFiles = res.files || [];
      this.renderFileTree();
    } catch (err: any) {
      this.showToast(`读取工作区失败: ${err?.message || err}`);
    }
  }

  private renderFileTree() {
    const filtered = this.allFiles.filter((f) => {
      if (this.filterCat === 'markdown' && f.category !== 'markdown') return false;
      if (this.filterCat === 'office' && !['xlsx', 'docx', 'pptx'].includes(f.category)) return false;
      if (this.filterCat === 'code' && f.category !== 'code') return false;
      if (this.filterCat === 'media' && f.category !== 'media') return false;
      if (this.searchQuery && !f.relativePath.toLowerCase().includes(this.searchQuery)) return false;
      return true;
    });

    if (!filtered.length) {
      this.fileListEl.innerHTML = `<div class="studio-empty-hint">无匹配文件，点击上方 ＋MD / ＋Excel / ＋Word / ＋PPT 快速创建</div>`;
      return;
    }

    const activePath = this.activeTabId ? this.tabs.get(this.activeTabId)?.tab.filePath : '';
    const activeNorm = normalizeSlash(activePath || '');

    this.fileListEl.innerHTML = '';
    for (const f of filtered) {
      const row = document.createElement('div');
      row.className = `studio-file-item${normalizeSlash(f.filePath) === activeNorm ? ' is-active' : ''}`;
      row.innerHTML = `
        <span class="studio-file-icon">${iconForCategory(f.category, f.name)}</span>
        <div class="studio-file-meta">
          <span class="studio-file-name">${f.name}</span>
          <span class="studio-file-rel">${f.relativePath}</span>
        </div>
      `;
      row.addEventListener('click', () => {
        void this.openFileTab(f.filePath);
        if (window.innerWidth < 620) {
          this.sidebarCollapsed = true;
          this.sidebarEl.classList.add('is-collapsed');
        }
      });
      this.fileListEl.appendChild(row);
    }
  }

  private async promptCreateNewFile(defaultExt: string) {
    const defaults: Record<string, string> = {
      '.md': 'untitled-note.md',
      '.xlsx': 'financial-sheet.xlsx',
      '.docx': 'proposal-doc.docx',
      '.pptx': 'project-slides.pptx',
      '.py': 'script.py',
    };
    const name = await this.api.promptInput(
      '新建协同文档（相对于当前工作区）',
      defaults[defaultExt] || `new-file${defaultExt}`,
      '例如 docs/notes.md 或 report.xlsx'
    );
    if (!name?.trim()) return;
    const sep = this.workspaceRoot.includes('\\') ? '\\' : '/';
    const fullPath = /^[A-Za-z]:[\\/]/.test(name) || name.startsWith('/')
      ? name.trim()
      : `${this.workspaceRoot.replace(/[\\/]+$/, '')}${sep}${name.trim()}`;

    try {
      const res = await this.api.post('fs/create', { filePath: fullPath });
      await this.refreshWorkspaceTree();
      await this.openFileTab(res.filePath);
      this.showToast(`已创建并打开 ${name}`);
    } catch (err: any) {
      this.showToast(`新建失败: ${err?.message || err}`);
    }
  }

  async openFileTab(filePath: string, jump?: JumpTarget) {
    const norm = normalizeSlash(filePath);
    for (const [id, entry] of this.tabs.entries()) {
      if (normalizeSlash(entry.tab.filePath) === norm) {
        this.activateTab(id);
        if (jump) entry.tab.jumpTo?.(jump);
        return;
      }
    }

    const tabId = `tab-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
    const fileName = filePath.split(/[\\/]/).pop() || filePath;
    const cat = detectCatClient(filePath);

    const commonCallbacks = {
      onDirtyChange: (dirty: boolean) => {
        const item = this.tabs.get(tabId);
        if (item) {
          item.tabBtnEl.classList.toggle('is-dirty', dirty);
          this.savePillEl.textContent = dirty ? '未保存 ●' : '已同步 ✓';
        }
      },
      onRevisionChange: () => {
        this.savePillEl.textContent = '已同步 ✓';
      },
      onQuoteSelection: (payload: SelectionTargetPayload) => {
        void this.api.attachQuoteToChat(payload);
      },
      onEditSelection: (payload: SelectionTargetPayload) => {
        this.openEditModal(payload);
      },
    };

    let instance: EditorTabInstance;
    if (cat === 'markdown') {
      instance = new MarkpilotMarkdownTab(
        tabId,
        filePath,
        fileName,
        this.api,
        {
          ...commonCallbacks,
          onDirectChatPrompt: (p) => void this.api.sendPromptToChat(p),
        },
        this.dark,
        this.transparent
      );
    } else if (cat === 'xlsx') {
      instance = new UniverSheetTab(tabId, filePath, fileName, this.api, commonCallbacks, this.dark);
    } else if (cat === 'docx') {
      instance = new WordCanvasTab(tabId, filePath, fileName, this.api, commonCallbacks);
    } else if (cat === 'pptx') {
      instance = new SlideCanvasTab(tabId, filePath, fileName, this.api, commonCallbacks);
    } else if (cat === 'media') {
      instance = new ProVideoTab(tabId, filePath, fileName, this.api, {
        getActiveMarkdownTarget: () => {
          for (const entry of this.tabs.values()) {
            if (entry.tab.category === 'markdown' && entry.tab.insertMarkdownSnippet) {
              return {
                filePath: entry.tab.filePath,
                insertSnippet: (md: string) => entry.tab.insertMarkdownSnippet!(md),
              };
            }
          }
          return null;
        },
        onSendMultimodalClipPrompt: (p) => void this.api.sendPromptToChat(p),
      });
    } else {
      instance = new CodeEditorTab(tabId, filePath, fileName, this.api, commonCallbacks, this.dark);
    }

    const tabBtn = document.createElement('div');
    tabBtn.className = 'studio-tab';
    tabBtn.title = filePath;
    tabBtn.innerHTML = `
      <span>${iconForCategory(cat)}</span>
      <span style="overflow:hidden;text-overflow:ellipsis;">${fileName}</span>
      <span class="studio-tab-dirty"></span>
      <button type="button" class="studio-tab-close" title="关闭标签页">×</button>
    `;

    tabBtn.addEventListener('click', (ev) => {
      if ((ev.target as HTMLElement).closest('.studio-tab-close')) {
        ev.stopPropagation();
        void this.closeTab(tabId);
        return;
      }
      this.activateTab(tabId);
    });

    const pane = document.createElement('div');
    pane.className = 'studio-tab-pane';

    this.tabsBarEl.appendChild(tabBtn);
    this.stageEl.appendChild(pane);
    this.tabs.set(tabId, { tab: instance, paneEl: pane, tabBtnEl: tabBtn });

    this.activateTab(tabId);
    try {
      await instance.mount(pane);
      if (jump) instance.jumpTo?.(jump);
    } catch (err: any) {
      this.showToast(`打开失败: ${err?.message || err}`);
    }
  }

  private activateTab(tabId: string) {
    this.activeTabId = tabId;
    this.welcomeEl.style.display = this.tabs.size > 0 ? 'none' : 'flex';
    for (const [id, entry] of this.tabs.entries()) {
      const active = id === tabId;
      entry.paneEl.classList.toggle('is-active', active);
      entry.tabBtnEl.classList.toggle('is-active', active);
      if (active) {
        this.savePillEl.textContent = entry.tab.dirty ? '未保存 ●' : '已同步 ✓';
      }
    }
    this.renderFileTree();
  }

  private async closeTab(tabId: string) {
    const entry = this.tabs.get(tabId);
    if (!entry) return;
    if (entry.tab.dirty) {
      await entry.tab.save().catch(() => {});
    }
    entry.tab.destroy();
    entry.paneEl.remove();
    entry.tabBtnEl.remove();
    this.tabs.delete(tabId);

    if (this.activeTabId === tabId) {
      const remaining = Array.from(this.tabs.keys());
      if (remaining.length > 0) {
        this.activateTab(remaining[remaining.length - 1]);
      } else {
        this.activeTabId = null;
        this.welcomeEl.style.display = 'flex';
        this.renderFileTree();
      }
    }
  }

  private openEditModal(payload: SelectionTargetPayload) {
    this.pendingEditTarget = payload;
    const titleEl = this.editModalBackdrop.querySelector('[data-role="modal-title"]') as HTMLElement;
    const prevEl = this.editModalBackdrop.querySelector('[data-role="modal-preview"]') as HTMLElement;
    const chipsEl = this.editModalBackdrop.querySelector('[data-role="modal-chips"]') as HTMLElement;
    const inputEl = this.editModalBackdrop.querySelector('[data-role="modal-input"]') as HTMLTextAreaElement;

    titleEl.textContent = `✨ 修改此处 · ${payload.locationLabel}`;
    prevEl.textContent = payload.selectedText.slice(0, 1200) || '(当前文档/画布目标)';
    inputEl.value = '';

    chipsEl.innerHTML = '';
    for (const chipText of PRESET_CHIPS[payload.fileKind] || PRESET_CHIPS.markdown) {
      const chip = document.createElement('button');
      chip.type = 'button';
      chip.className = 'studio-prompt-chip';
      chip.textContent = chipText;
      chip.addEventListener('click', () => {
        inputEl.value = chipText;
        inputEl.focus();
      });
      chipsEl.appendChild(chip);
    }

    this.editModalBackdrop.classList.add('is-open');
    setTimeout(() => inputEl.focus(), 30);
  }

  private async submitEditModal() {
    const target = this.pendingEditTarget;
    if (!target) return;
    const inputEl = this.editModalBackdrop.querySelector('[data-role="modal-input"]') as HTMLTextAreaElement;
    const instruction = inputEl.value.trim() || '请优化并完善此处内容';
    this.editModalBackdrop.classList.remove('is-open');

    const toolMap: Record<FileCategory, string> = {
      markdown: 'studio_edit_markdown',
      code: 'studio_edit_code',
      xlsx: 'studio_edit_xlsx',
      docx: 'studio_edit_docx',
      pptx: 'studio_edit_pptx',
      media: 'studio_video_clip',
    };

    const promptLines = [
      `[MarkPilot Studio · 修改此处]`,
      `- 文件路径: \`${target.filePath}\``,
      `- 文件类型: \`${target.fileKind}\``,
      `- 目标位置: ${target.locationLabel}`,
      target.revision ? `- 基准版本 (baseRevision): \`${target.revision}\`` : '',
      target.lineStart ? `- 行号范围: ${target.lineStart}..${target.lineEnd || target.lineStart}` : '',
      target.sheetName ? `- 工作表与区域: ${target.sheetName}!${target.cellRange || 'A1'}` : '',
      target.slideIndex ? `- 幻灯片页码: 第 ${target.slideIndex} 页${target.elementId ? ` (元素 ${target.elementId})` : ''}` : '',
      '',
      `### 修改要求`,
      instruction,
      '',
      `### 目标内容快照`,
      '```',
      target.selectedText.slice(0, 8000),
      '```',
      '',
      `请调用 \`${toolMap[target.fileKind]}\` 工具直接应用修改（带上 \`baseRevision\`），编辑器会自动热更新并记录到 Studio Diff 台账。`,
    ].filter(Boolean);

    await this.api.sendPromptToChat(promptLines.join('\n'));
  }

  private async refreshDiffBadge() {
    try {
      const res = await this.api.get<{ diffs: DiffEntry[] }>('diff/list');
      const activeCount = (res.diffs || []).filter((d) => !d.undoneAt).length;
      this.diffCountEl.textContent = activeCount > 0 ? `(${activeCount})` : '';
    } catch {
      // ignore
    }
  }

  private async loadDiffDrawer() {
    const listEl = this.diffDrawerEl.querySelector('[data-role="diff-list"]') as HTMLElement;
    const summaryEl = this.diffDrawerEl.querySelector('[data-role="diff-summary"]') as HTMLElement;
    const rollbackBtn = this.diffDrawerEl.querySelector('[data-ui="rollback-selected"]') as HTMLButtonElement;
    const mergeHost = this.diffDrawerEl.querySelector('[data-role="diff-merge"]') as HTMLElement;

    const res = await this.api.get<{ diffs: DiffEntry[] }>('diff/list');
    const diffs = res.diffs || [];
    if (!diffs.length) {
      listEl.innerHTML = `<div class="studio-empty-hint">暂无 AI / 协同修改历史</div>`;
      mergeHost.innerHTML = '';
      rollbackBtn.style.display = 'none';
      return;
    }

    listEl.innerHTML = '';
    const selectDiff = async (entry: DiffEntry, itemDom: HTMLElement) => {
      listEl.querySelectorAll('.studio-diff-item').forEach((n) => n.classList.toggle('is-active', n === itemDom));
      const detailRes = await this.api.get<{ detail: DiffDetail }>('diff/detail', { id: entry.id });
      const d = detailRes.detail;
      summaryEl.textContent = `${d.fileName} · ${d.summary}${d.undoneAt ? '（已撤回）' : ''}`;
      rollbackBtn.style.display = d.undoneAt ? 'none' : 'inline-flex';
      rollbackBtn.onclick = async () => {
        await this.api.post('diff/rollback', { id: d.id });
        this.showToast(`已一键撤回修改：${d.summary}`);
        await this.loadDiffDrawer();
        await this.refreshDiffBadge();
      };

      this.diffMergeView?.destroy();
      mergeHost.innerHTML = '';
      const exts = [lineNumbers(), EditorState.readOnly.of(true), ...(this.dark ? [oneDark] : [])];
      this.diffMergeView = new MergeView({
        a: { doc: d.beforePreview || '', extensions: exts },
        b: { doc: d.afterPreview || '', extensions: exts },
        parent: mergeHost,
        collapseUnchanged: { margin: 3, minSize: 4 },
      });
    };

    diffs.forEach((d, idx) => {
      const card = document.createElement('div');
      card.className = `studio-diff-item${d.undoneAt ? ' is-undone' : ''}`;
      const timeStr = new Date(d.createdAt).toLocaleTimeString('zh-CN', { hour12: false });
      card.innerHTML = `
        <strong style="font-size:12px;">${iconForCategory(d.fileKind)} ${d.fileName}</strong>
        <span style="font-size:11.5px;color:var(--st-fg-muted);">${d.summary}</span>
        <span style="font-size:10.5px;color:var(--st-fg-muted);">${timeStr} · ${d.actor.toUpperCase()}${d.undoneAt ? ' · 已回滚' : ''}</span>
      `;
      card.addEventListener('click', () => void selectDiff(d, card));
      listEl.appendChild(card);
      if (idx === 0) void selectDiff(d, card);
    });
  }
}

window.addEventListener('DOMContentLoaded', () => {
  new MarkpilotStudioWorkbench();
});
