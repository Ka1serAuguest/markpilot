import Editor, {
  ElementType,
  PageMode,
  RowFlex,
  TitleLevel,
  ListType,
  ListStyle,
} from '@hufe921/canvas-editor';

import type { EditorTabInstance, SelectionTargetPayload } from '../shared/types';
import type { StudioApiClient } from '../shared/api';

export interface WordTabCallbacks {
  onDirtyChange: (dirty: boolean) => void;
  onRevisionChange: (revision: string) => void;
  onQuoteSelection: (payload: SelectionTargetPayload) => void;
  onEditSelection: (payload: SelectionTargetPayload) => void;
}

export class WordCanvasTab implements EditorTabInstance {
  readonly id: string;
  readonly filePath: string;
  readonly fileName: string;
  readonly category = 'docx' as const;
  dirty = false;
  revision = '';

  private api: StudioApiClient;
  private cb: WordTabCallbacks;
  private instance: any = null;
  private canvasMountEl: HTMLElement | null = null;
  private outlineListEl: HTMLElement | null = null;
  private headerText = '';
  private footerText = '';
  private zoom = 1;
  private autosaveTimer: number | null = null;
  private resizeObserver: ResizeObserver | null = null;

  constructor(
    id: string,
    filePath: string,
    fileName: string,
    api: StudioApiClient,
    cb: WordTabCallbacks
  ) {
    this.id = id;
    this.filePath = filePath;
    this.fileName = fileName;
    this.api = api;
    this.cb = cb;
  }

  async mount(container: HTMLElement): Promise<void> {
    container.innerHTML = '';
    const loaded = await this.api.post('docx/open', { filePath: this.filePath });
    this.revision = loaded.revision || '';
    this.headerText = loaded.headerText || '';
    this.footerText = loaded.footerText || '';
    this.cb.onRevisionChange(this.revision);

    const wrap = document.createElement('div');
    wrap.className = 'studio-word-wrap';

    // Word Ribbon Toolbar
    const ribbon = document.createElement('div');
    ribbon.className = 'studio-word-ribbon';
    ribbon.innerHTML = `
      <div class="studio-ribbon-group">
        <button type="button" class="studio-rbtn" data-cmd="undo" title="撤销 (Ctrl+Z)">↶</button>
        <button type="button" class="studio-rbtn" data-cmd="redo" title="重做 (Ctrl+Y)">↷</button>
        <button type="button" class="studio-rbtn" data-cmd="toggle-outline" title="显示/隐藏大纲">📑 大纲</button>
      </div>
      <div class="studio-ribbon-group">
        <select class="studio-rselect" data-cmd="heading" title="段落层级">
          <option value="">正文</option>
          <option value="first">标题 1</option>
          <option value="second">标题 2</option>
          <option value="third">标题 3</option>
          <option value="fourth">标题 4</option>
        </select>
        <select class="studio-rselect" data-cmd="size" title="字号">
          <option value="14">14px</option>
          <option value="16" selected>16px</option>
          <option value="18">18px</option>
          <option value="22">22px</option>
          <option value="28">28px</option>
          <option value="36">36px</option>
        </select>
      </div>
      <div class="studio-ribbon-group">
        <button type="button" class="studio-rbtn" data-cmd="bold" title="加粗"><b>B</b></button>
        <button type="button" class="studio-rbtn" data-cmd="italic" title="斜体"><i>I</i></button>
        <button type="button" class="studio-rbtn" data-cmd="underline" title="下划线"><u>U</u></button>
        <button type="button" class="studio-rbtn" data-cmd="strikeout" title="删除线"><s>S</s></button>
        <input type="color" class="studio-rcolor" data-cmd="color" value="#0F172A" title="文字颜色" />
        <input type="color" class="studio-rcolor" data-cmd="highlight" value="#FEF08A" title="高亮底色" />
      </div>
      <div class="studio-ribbon-group">
        <button type="button" class="studio-rbtn" data-cmd="align-left" title="左对齐">⫷</button>
        <button type="button" class="studio-rbtn" data-cmd="align-center" title="居中">⫸</button>
        <button type="button" class="studio-rbtn" data-cmd="align-right" title="右对齐">⫸|</button>
        <button type="button" class="studio-rbtn" data-cmd="list-ul" title="无序列表">• 列表</button>
        <button type="button" class="studio-rbtn" data-cmd="list-ol" title="有序列表">1. 列表</button>
      </div>
      <div class="studio-ribbon-group">
        <button type="button" class="studio-rbtn" data-cmd="insert-table" title="插入 3×3 表格">⊞ 表格</button>
        <button type="button" class="studio-rbtn" data-cmd="insert-latex" title="插入 LaTeX 数学公式">∑ 公式</button>
        <button type="button" class="studio-rbtn" data-cmd="page-break" title="插入分页符">⌸ 分页</button>
        <button type="button" class="studio-rbtn" data-cmd="page-mode" title="切换 A4 分页 / 连续视图">📄 A4</button>
      </div>
      <div class="studio-ribbon-group studio-ribbon-right">
        <button type="button" class="studio-btn studio-btn-ghost" data-cmd="quote">＋ 引用选中</button>
        <button type="button" class="studio-btn studio-btn-accent" data-cmd="ai-doc">✨ AI 润色/改写</button>
        <button type="button" class="studio-btn studio-btn-ghost" data-cmd="save">💾 保存</button>
      </div>
    `;

    const body = document.createElement('div');
    body.className = 'studio-word-body';

    const outlinePane = document.createElement('aside');
    outlinePane.className = 'studio-word-outline';
    outlinePane.innerHTML = `<div class="studio-word-outline-head">文档目录</div><div class="studio-word-outline-list"></div>`;
    this.outlineListEl = outlinePane.querySelector('.studio-word-outline-list') as HTMLElement;

    const stageScroller = document.createElement('div');
    stageScroller.className = 'studio-word-scroller';

    const canvasMount = document.createElement('div');
    canvasMount.className = 'studio-word-canvas-host';
    this.canvasMountEl = canvasMount;

    stageScroller.appendChild(canvasMount);
    body.appendChild(outlinePane);
    body.appendChild(stageScroller);
    wrap.appendChild(ribbon);
    wrap.appendChild(body);
    container.appendChild(wrap);

    this.initCanvasEditor(loaded.canvasData);
    this.renderOutline(loaded.outline || []);

    if (wrap.clientWidth > 0 && wrap.clientWidth < 700) {
      outlinePane.classList.add('is-collapsed');
    }

    // Responsive auto-scale so A4 794px paper fits comfortably even inside narrow 480px side panes!
    this.resizeObserver = new ResizeObserver((entries) => {
      if (wrap.clientWidth > 0 && wrap.clientWidth < 680 && !outlinePane.dataset.userToggled) {
        outlinePane.classList.add('is-collapsed');
      }
      const w = entries[0]?.contentRect?.width || 820;
      if (!this.instance) return;
      const idealScale = w < 820 ? Math.max(0.52, Math.min(1, (w - 32) / 794)) : 1;
      if (Math.abs(idealScale - this.zoom) > 0.04) {
        this.zoom = Math.round(idealScale * 100) / 100;
        try { this.instance.command.executePageScale(this.zoom); } catch {}
      }
    });
    this.resizeObserver.observe(stageScroller);

    this.wireRibbonEvents(ribbon, outlinePane);
  }

  private initCanvasEditor(canvasData: any) {
    if (!this.canvasMountEl) return;
    this.canvasMountEl.innerHTML = '';

    this.instance = new Editor(
      this.canvasMountEl,
      {
        header: canvasData?.header || [],
        main: canvasData?.main || [{ value: '' }],
        footer: canvasData?.footer || [],
      },
      {
        width: 794,
        height: 1123,
        margins: [72, 72, 72, 72],
        pageMode: PageMode.PAGING,
        pageNumber: {
          disabled: false,
          format: '第 {pageNo} / {pageCount} 页',
        },
      }
    );

    if (this.instance?.listener) {
      this.instance.listener.contentChange = () => {
        if (!this.dirty) {
          this.dirty = true;
          this.cb.onDirtyChange(true);
        }
        if (this.autosaveTimer) window.clearTimeout(this.autosaveTimer);
        this.autosaveTimer = window.setTimeout(() => {
          void this.save();
        }, 1800);
      };

      this.instance.listener.saved = () => {
        void this.save().then(() => this.api.toast('Word 文档 (.docx) 已无损回写'));
      };
    }
  }

  private renderOutline(outline: Array<{ id?: string; level: number; text: string }>) {
    if (!this.outlineListEl) return;
    if (!outline.length) {
      this.outlineListEl.innerHTML = `<div class="studio-empty-hint">暂无标题目录</div>`;
      return;
    }
    this.outlineListEl.innerHTML = '';
    for (const item of outline) {
      const row = document.createElement('div');
      row.className = 'studio-word-outline-item';
      row.style.paddingLeft = `${(item.level - 1) * 12 + 10}px`;
      row.textContent = item.text;
      row.addEventListener('click', async () => {
        try {
          const catalog = await this.instance?.command?.getCatalog?.();
          const hit = (catalog || []).find((c: any) => c.name?.trim() === item.text?.trim());
          if (hit?.id) this.instance.command.executeLocationCatalog(hit.id);
        } catch {
          // ignore
        }
      });
      this.outlineListEl.appendChild(row);
    }
  }

  private wireRibbonEvents(ribbon: HTMLElement, outlinePane: HTMLElement) {
    let isPaging = true;

    ribbon.addEventListener('click', (ev) => {
      const btn = (ev.target as HTMLElement).closest('button[data-cmd]') as HTMLElement | null;
      if (!btn || !this.instance) return;
      const cmd = this.instance.command;
      const act = btn.dataset.cmd;

      switch (act) {
        case 'undo':
          cmd.executeUndo();
          break;
        case 'redo':
          cmd.executeRedo();
          break;
        case 'toggle-outline':
          outlinePane.dataset.userToggled = '1';
          outlinePane.classList.toggle('is-collapsed');
          break;
        case 'bold':
          cmd.executeBold();
          break;
        case 'italic':
          cmd.executeItalic();
          break;
        case 'underline':
          cmd.executeUnderline();
          break;
        case 'strikeout':
          cmd.executeStrikeout();
          break;
        case 'align-left':
          cmd.executeRowFlex(RowFlex.LEFT);
          break;
        case 'align-center':
          cmd.executeRowFlex(RowFlex.CENTER);
          break;
        case 'align-right':
          cmd.executeRowFlex(RowFlex.RIGHT);
          break;
        case 'list-ul':
          cmd.executeList(ListType.UL, ListStyle.DISC);
          break;
        case 'list-ol':
          cmd.executeList(ListType.OL, ListStyle.DECIMAL);
          break;
        case 'insert-table':
          cmd.executeInsertTable(3, 3);
          break;
        case 'insert-latex': {
          void this.api
            .promptInput(
              '插入 LaTeX 数学公式',
              '\\sum_{i=1}^{n} x_i^2 = \\int_0^\\infty e^{-t}\\,\\mathrm{d}t',
              '输入标准 LaTeX 公式源码…'
            )
            .then((tex) => {
              if (tex?.trim()) {
                cmd.executeInsertElementList([{ type: ElementType.LATEX, value: tex.trim() }]);
              }
            });
          break;
        }
        case 'page-break':
          cmd.executePageBreak();
          break;
        case 'page-mode':
          isPaging = !isPaging;
          cmd.executePageMode(isPaging ? PageMode.PAGING : PageMode.CONTINUITY);
          btn.textContent = isPaging ? '📄 A4' : '📜 连页';
          break;
        case 'quote':
          void this.emitWordSelection('quote');
          break;
        case 'ai-doc':
          void this.emitWordSelection('edit');
          break;
        case 'save':
          void this.save().then(() => this.api.toast('Word 文档已保存'));
          break;
      }
    });

    ribbon.addEventListener('change', (ev) => {
      const target = ev.target as HTMLInputElement | HTMLSelectElement;
      if (!target || !this.instance) return;
      const cmd = this.instance.command;
      const act = target.dataset.cmd;

      if (act === 'heading') {
        const val = target.value as TitleLevel | '';
        cmd.executeTitle(val || null);
      } else if (act === 'size') {
        cmd.executeSize(Number(target.value) || 16);
      } else if (act === 'color') {
        cmd.executeColor(target.value);
      } else if (act === 'highlight') {
        cmd.executeHighlight(target.value);
      }
    });
  }

  private async emitWordSelection(mode: 'quote' | 'edit') {
    if (this.dirty) {
      await this.save().catch(() => {});
    }
    let selectedText = '';
    try {
      selectedText = this.instance?.command?.getRangeText?.() || '';
    } catch {
      selectedText = '';
    }
    if (!selectedText.trim()) {
      try {
        const val = this.instance?.command?.getValue?.();
        selectedText = (val?.data?.main || [])
          .map((e: any) => e.value || (e.valueList || []).map((v: any) => v.value).join(''))
          .join('')
          .slice(0, 1800);
      } catch {
        selectedText = '(当前 Word 文档内容)';
      }
    }

    const payload: SelectionTargetPayload = {
      filePath: this.filePath,
      fileKind: 'docx',
      revision: this.revision,
      locationLabel: `${this.fileName} 选中段落`,
      selectedText,
    };
    if (mode === 'quote') this.cb.onQuoteSelection(payload);
    else this.cb.onEditSelection(payload);
  }

  async save(): Promise<void> {
    if (this.autosaveTimer) {
      window.clearTimeout(this.autosaveTimer);
      this.autosaveTimer = null;
    }
    if (!this.instance) return;
    const val = this.instance.command.getValue();
    const res = await this.api.post('docx/save', {
      filePath: this.filePath,
      canvasData: val.data,
      headerText: this.headerText,
      footerText: this.footerText,
    });
    this.revision = res.revision || this.revision;
    this.cb.onRevisionChange(this.revision);
    if (res.outline) this.renderOutline(res.outline);
    this.dirty = false;
    this.cb.onDirtyChange(false);
  }

  async reloadFromDisk(): Promise<void> {
    const loaded = await this.api.post('docx/open', { filePath: this.filePath });
    this.revision = loaded.revision || '';
    this.headerText = loaded.headerText || '';
    this.footerText = loaded.footerText || '';
    this.cb.onRevisionChange(this.revision);
    this.initCanvasEditor(loaded.canvasData);
    this.renderOutline(loaded.outline || []);
    this.dirty = false;
    this.cb.onDirtyChange(false);
  }

  onLiveRefresh(): void {
    void this.reloadFromDisk();
  }

  destroy(): void {
    if (this.autosaveTimer) window.clearTimeout(this.autosaveTimer);
    this.resizeObserver?.disconnect();
    try {
      this.instance?.destroy?.();
    } catch {
      // ignore
    }
    this.instance = null;
  }
}
