import { EditorState, Compartment } from '@codemirror/state';
import {
  EditorView,
  keymap,
  lineNumbers,
  highlightActiveLine,
  highlightActiveLineGutter,
  drawSelection,
} from '@codemirror/view';
import { defaultKeymap, history, historyKeymap, indentWithTab } from '@codemirror/commands';
import { searchKeymap, openSearchPanel } from '@codemirror/search';
import {
  bracketMatching,
  foldGutter,
  foldKeymap,
  indentOnInput,
  syntaxHighlighting,
  defaultHighlightStyle,
} from '@codemirror/language';
import { closeBrackets, closeBracketsKeymap, autocompletion } from '@codemirror/autocomplete';
import { oneDark } from '@codemirror/theme-one-dark';
import { MergeView } from '@codemirror/merge';

import { javascript } from '@codemirror/lang-javascript';
import { python } from '@codemirror/lang-python';
import { json } from '@codemirror/lang-json';
import { html } from '@codemirror/lang-html';
import { css } from '@codemirror/lang-css';
import { cpp } from '@codemirror/lang-cpp';
import { rust } from '@codemirror/lang-rust';
import { go } from '@codemirror/lang-go';
import { java } from '@codemirror/lang-java';
import { sql } from '@codemirror/lang-sql';
import { xml } from '@codemirror/lang-xml';
import { yaml } from '@codemirror/lang-yaml';
import { markdown } from '@codemirror/lang-markdown';

import type { EditorTabInstance, JumpTarget, SelectionTargetPayload } from '../shared/types';
import type { StudioApiClient } from '../shared/api';

function languageForExtension(ext: string) {
  switch (ext.toLowerCase()) {
    case '.js':
    case '.mjs':
    case '.cjs':
      return javascript();
    case '.jsx':
      return javascript({ jsx: true });
    case '.ts':
    case '.mts':
    case '.cts':
      return javascript({ typescript: true });
    case '.tsx':
      return javascript({ typescript: true, jsx: true });
    case '.py':
    case '.pyw':
      return python();
    case '.json':
    case '.jsonc':
      return json();
    case '.html':
    case '.htm':
      return html();
    case '.css':
    case '.scss':
    case '.less':
      return css();
    case '.c':
    case '.h':
    case '.cpp':
    case '.cc':
    case '.cxx':
    case '.hpp':
      return cpp();
    case '.rs':
      return rust();
    case '.go':
      return go();
    case '.java':
      return java();
    case '.sql':
      return sql();
    case '.xml':
    case '.svg':
    case '.xaml':
      return xml();
    case '.yaml':
    case '.yml':
      return yaml();
    case '.md':
    case '.tex':
      return markdown();
    default:
      return [];
  }
}

export interface CodeTabCallbacks {
  onDirtyChange: (dirty: boolean) => void;
  onRevisionChange: (revision: string) => void;
  onQuoteSelection: (payload: SelectionTargetPayload) => void;
  onEditSelection: (payload: SelectionTargetPayload) => void;
}

export class CodeEditorTab implements EditorTabInstance {
  readonly id: string;
  readonly filePath: string;
  readonly fileName: string;
  readonly category = 'code' as const;
  dirty = false;
  revision = '';

  private api: StudioApiClient;
  private cb: CodeTabCallbacks;
  private view: EditorView | null = null;
  private mergeView: MergeView | null = null;
  private themeCompartment = new Compartment();
  private dark: boolean;
  private ext = '';
  private baselineText = '';
  private previousAiBeforeText = '';
  private diffMode = false;
  private hostEl: HTMLElement | null = null;
  private editorMountEl: HTMLElement | null = null;
  private mergeMountEl: HTMLElement | null = null;
  private floatBarEl: HTMLElement | null = null;
  private autosaveTimer: number | null = null;

  constructor(
    id: string,
    filePath: string,
    fileName: string,
    api: StudioApiClient,
    cb: CodeTabCallbacks,
    dark: boolean
  ) {
    this.id = id;
    this.filePath = filePath;
    this.fileName = fileName;
    this.api = api;
    this.cb = cb;
    this.dark = dark;
  }

  async mount(container: HTMLElement): Promise<void> {
    container.innerHTML = '';
    this.hostEl = container;

    const data = await this.api.post('code/open', { filePath: this.filePath });
    this.ext = data.ext || '';
    this.revision = data.revision || '';
    this.baselineText = data.content || '';
    this.previousAiBeforeText = this.baselineText;
    this.cb.onRevisionChange(this.revision);

    const wrapper = document.createElement('div');
    wrapper.className = 'studio-code-wrap';

    // Top mini-toolbar
    const toolbar = document.createElement('div');
    toolbar.className = 'studio-subtoolbar';
    toolbar.innerHTML = `
      <div class="studio-subtoolbar-left">
        <span class="studio-chip-badge">${this.ext ? this.ext.slice(1).toUpperCase() : 'TEXT'}</span>
        <span class="studio-subtoolbar-hint" data-role="cursor-info">Ln 1, Col 1</span>
      </div>
      <div class="studio-subtoolbar-right">
        <button type="button" class="studio-btn studio-btn-ghost" data-act="search" title="查找替换 (Ctrl+F)">🔍 查找</button>
        <button type="button" class="studio-btn studio-btn-ghost" data-act="toggle-diff" title="双栏对比修改前后差异">🔀 Diff 对比</button>
        <button type="button" class="studio-btn studio-btn-ghost" data-act="quote-sel">＋ 引用选区</button>
        <button type="button" class="studio-btn studio-btn-accent" data-act="ai-edit">✨ AI 修改此处</button>
        <button type="button" class="studio-btn studio-btn-ghost" data-act="save">💾 保存</button>
      </div>
    `;

    const editorMount = document.createElement('div');
    editorMount.className = 'studio-code-mount';
    this.editorMountEl = editorMount;

    const mergeMount = document.createElement('div');
    mergeMount.className = 'studio-code-merge';
    mergeMount.style.display = 'none';
    this.mergeMountEl = mergeMount;

    // Floating selection bar (matches MarkPilot Markdown experience!)
    const floatBar = document.createElement('div');
    floatBar.className = 'studio-floating-selbar';
    floatBar.style.display = 'none';
    floatBar.innerHTML = `
      <button type="button" class="studio-float-btn" data-float="quote">＋ 引用</button>
      <button type="button" class="studio-float-btn studio-float-btn-primary" data-float="edit">修改此处</button>
    `;
    this.floatBarEl = floatBar;

    wrapper.appendChild(toolbar);
    wrapper.appendChild(editorMount);
    wrapper.appendChild(mergeMount);
    wrapper.appendChild(floatBar);
    container.appendChild(wrapper);

    const cursorInfo = toolbar.querySelector('[data-role="cursor-info"]') as HTMLElement;

    const state = EditorState.create({
      doc: this.baselineText,
      extensions: [
        lineNumbers(),
        highlightActiveLineGutter(),
        highlightActiveLine(),
        drawSelection(),
        foldGutter(),
        indentOnInput(),
        bracketMatching(),
        closeBrackets(),
        autocompletion(),
        history(),
        syntaxHighlighting(defaultHighlightStyle, { fallback: true }),
        languageForExtension(this.ext),
        this.themeCompartment.of(this.dark ? oneDark : []),
        keymap.of([
          {
            key: 'Mod-s',
            run: () => {
              void this.save();
              this.api.toast('已保存代码文件');
              return true;
            },
          },
          {
            key: 'Mod-Shift-Enter',
            run: () => {
              this.emitSelectionAction('quote');
              return true;
            },
          },
          indentWithTab,
          ...closeBracketsKeymap,
          ...defaultKeymap,
          ...searchKeymap,
          ...historyKeymap,
          ...foldKeymap,
        ]),
        EditorView.updateListener.of((u) => {
          if (u.docChanged) {
            if (!this.dirty) {
              this.dirty = true;
              this.cb.onDirtyChange(true);
            }
            if (this.autosaveTimer) window.clearTimeout(this.autosaveTimer);
            this.autosaveTimer = window.setTimeout(() => void this.save(), 1500);
          }
          if (u.selectionSet || u.docChanged || u.viewportChanged) {
            const head = u.state.selection.main.head;
            const ln = u.state.doc.lineAt(head);
            if (cursorInfo) {
              cursorInfo.textContent = `Ln ${ln.number}, Col ${head - ln.from + 1}`;
            }
            this.updateFloatingBar();
          }
        }),
      ],
    });

    this.view = new EditorView({
      state,
      parent: editorMount,
    });

    toolbar.addEventListener('click', (ev) => {
      const btn = (ev.target as HTMLElement).closest('button[data-act]') as HTMLElement | null;
      if (!btn) return;
      const act = btn.dataset.act;
      if (act === 'search' && this.view) openSearchPanel(this.view);
      else if (act === 'toggle-diff') this.toggleDiffView(btn);
      else if (act === 'quote-sel') this.emitSelectionAction('quote');
      else if (act === 'ai-edit') this.emitSelectionAction('edit');
      else if (act === 'save') {
        void this.save().then(() => this.api.toast('代码已保存'));
      }
    });

    floatBar.addEventListener('mousedown', (e) => e.preventDefault());
    floatBar.addEventListener('click', (ev) => {
      const btn = (ev.target as HTMLElement).closest('button[data-float]') as HTMLElement | null;
      if (!btn) return;
      this.emitSelectionAction(btn.dataset.float === 'quote' ? 'quote' : 'edit');
    });
  }

  private updateFloatingBar() {
    if (!this.view || !this.floatBarEl || this.diffMode) return;
    const sel = this.view.state.selection.main;
    if (sel.empty) {
      this.floatBarEl.style.display = 'none';
      return;
    }
    const coords = this.view.coordsAtPos(sel.to) || this.view.coordsAtPos(sel.from);
    const hostRect = this.hostEl?.getBoundingClientRect();
    if (!coords || !hostRect) {
      this.floatBarEl.style.display = 'none';
      return;
    }
    this.floatBarEl.style.display = 'inline-flex';
    const top = Math.max(44, coords.top - hostRect.top - 38);
    const left = Math.min(Math.max(12, coords.left - hostRect.left - 40), Math.max(12, hostRect.width - 180));
    this.floatBarEl.style.transform = `translate3d(${Math.round(left)}px, ${Math.round(top)}px, 0)`;
  }

  private emitSelectionAction(mode: 'quote' | 'edit') {
    if (!this.view) return;
    const doc = this.view.state.doc;
    const sel = this.view.state.selection.main;
    const hasSel = !sel.empty;
    const l0 = doc.lineAt(sel.from).number;
    const l1 = doc.lineAt(sel.to).number;
    const selectedText = hasSel
      ? doc.sliceString(sel.from, sel.to)
      : doc.sliceString(0, Math.min(doc.length, 2400));

    const payload: SelectionTargetPayload = {
      filePath: this.filePath,
      fileKind: 'code',
      revision: this.revision,
      locationLabel: hasSel ? `${this.fileName} 第 ${l0}–${l1} 行` : `${this.fileName} 全文/光标处`,
      selectedText,
      lineStart: hasSel ? l0 : 1,
      lineEnd: hasSel ? l1 : doc.lines,
    };

    if (mode === 'quote') this.cb.onQuoteSelection(payload);
    else this.cb.onEditSelection(payload);
  }

  private async toggleDiffView(btnEl: HTMLElement) {
    if (!this.editorMountEl || !this.mergeMountEl || !this.view) return;
    this.diffMode = !this.diffMode;
    btnEl.classList.toggle('is-active', this.diffMode);

    if (!this.diffMode) {
      this.mergeView?.destroy();
      this.mergeView = null;
      this.mergeMountEl.style.display = 'none';
      this.editorMountEl.style.display = 'block';
      return;
    }

    // Fetch latest Diff record for this file if available
    let beforeCode = this.previousAiBeforeText;
    try {
      const list = await this.api.get('diff/list', { path: this.filePath });
      if (list.diffs?.length > 0) {
        const detail = await this.api.get('diff/detail', { id: list.diffs[0].id });
        if (detail.detail?.beforePreview !== undefined) {
          beforeCode = detail.detail.beforePreview;
        }
      }
    } catch {
      // use cached baseline
    }

    const currentCode = this.view.state.doc.toString();
    this.editorMountEl.style.display = 'none';
    this.mergeMountEl.style.display = 'block';
    this.mergeMountEl.innerHTML = '';

    const exts = [
      lineNumbers(),
      syntaxHighlighting(defaultHighlightStyle, { fallback: true }),
      languageForExtension(this.ext),
      ...(this.dark ? [oneDark] : []),
    ];

    this.mergeView = new MergeView({
      a: {
        doc: beforeCode,
        extensions: [...exts, EditorState.readOnly.of(true)],
      },
      b: {
        doc: currentCode,
        extensions: [
          ...exts,
          EditorView.updateListener.of((u) => {
            if (u.docChanged && this.view) {
              const updated = u.state.doc.toString();
              this.view.dispatch({
                changes: { from: 0, to: this.view.state.doc.length, insert: updated },
              });
            }
          }),
        ],
      },
      parent: this.mergeMountEl,
      collapseUnchanged: { margin: 3, minSize: 4 },
    });
  }

  async save(): Promise<void> {
    if (this.autosaveTimer) {
      window.clearTimeout(this.autosaveTimer);
      this.autosaveTimer = null;
    }
    if (!this.view) return;
    const content = this.view.state.doc.toString();
    const res = await this.api.post('code/save', {
      filePath: this.filePath,
      content,
    });
    this.baselineText = content;
    this.revision = res.revision || this.revision;
    this.cb.onRevisionChange(this.revision);
    this.dirty = false;
    this.cb.onDirtyChange(false);
  }

  async reloadFromDisk(): Promise<void> {
    if (!this.view) return;
    this.previousAiBeforeText = this.view.state.doc.toString();
    const data = await this.api.post('code/open', { filePath: this.filePath });
    this.revision = data.revision || '';
    this.baselineText = data.content || '';
    this.cb.onRevisionChange(this.revision);

    const cur = this.view.state.doc.toString();
    if (cur !== this.baselineText) {
      this.view.dispatch({
        changes: { from: 0, to: cur.length, insert: this.baselineText },
      });
    }
    this.dirty = false;
    this.cb.onDirtyChange(false);
  }

  onLiveRefresh(): void {
    void this.reloadFromDisk();
  }

  applyTheme(dark: boolean): void {
    this.dark = dark;
    if (this.view) {
      this.view.dispatch({
        effects: this.themeCompartment.reconfigure(dark ? oneDark : []),
      });
    }
  }

  jumpTo(target: JumpTarget): void {
    if (!this.view || !target.line) return;
    const clamped = Math.max(1, Math.min(this.view.state.doc.lines, target.line));
    const ln = this.view.state.doc.line(clamped);
    this.view.dispatch({
      selection: { anchor: ln.from },
      scrollIntoView: true,
    });
    this.view.focus();
  }

  destroy(): void {
    if (this.autosaveTimer) window.clearTimeout(this.autosaveTimer);
    this.mergeView?.destroy();
    this.view?.destroy();
    this.mergeView = null;
    this.view = null;
  }
}
