import { createUniver, LocaleType, defaultTheme } from '@univerjs/presets';
import { UniverSheetsCorePreset } from '@univerjs/preset-sheets-core';
import UniverPresetSheetsCoreZhCN from '@univerjs/preset-sheets-core/locales/zh-CN';
import '@univerjs/preset-sheets-core/lib/index.css';

import type { EditorTabInstance, JumpTarget, SelectionTargetPayload } from '../shared/types';
import type { StudioApiClient } from '../shared/api';

function colToLetter(col0: number): string {
  let n = col0 + 1;
  let s = '';
  while (n > 0) {
    const mod = (n - 1) % 26;
    s = String.fromCharCode(65 + mod) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export interface SheetTabCallbacks {
  onDirtyChange: (dirty: boolean) => void;
  onRevisionChange: (revision: string) => void;
  onQuoteSelection: (payload: SelectionTargetPayload) => void;
  onEditSelection: (payload: SelectionTargetPayload) => void;
}

export class UniverSheetTab implements EditorTabInstance {
  readonly id: string;
  readonly filePath: string;
  readonly fileName: string;
  readonly category = 'xlsx' as const;
  dirty = false;
  revision = '';

  private api: StudioApiClient;
  private cb: SheetTabCallbacks;
  private dark: boolean;
  private univerInstance: any = null;
  private univerAPI: any = null;
  private sheetOuterEl: HTMLElement | null = null;
  private sheetHostEl: HTMLElement | null = null;
  private rangeBadgeEl: HTMLElement | null = null;
  private lastSelectionRange = {
    sheetName: 'Sheet1',
    startRow: 0,
    endRow: 0,
    startColumn: 0,
    endColumn: 0,
    a1: 'A1',
  };
  private keydownHandler: ((e: KeyboardEvent) => void) | null = null;

  constructor(
    id: string,
    filePath: string,
    fileName: string,
    api: StudioApiClient,
    cb: SheetTabCallbacks,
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
    const loaded = await this.api.post('xlsx/open', { filePath: this.filePath });
    this.revision = loaded.revision || '';
    this.cb.onRevisionChange(this.revision);

    const wrap = document.createElement('div');
    wrap.className = 'studio-sheet-wrap';

    const bar = document.createElement('div');
    bar.className = 'studio-subtoolbar';
    bar.innerHTML = `
      <div class="studio-subtoolbar-left">
        <span class="studio-chip-badge studio-chip-excel">EXCEL / UNIVER</span>
        <span class="studio-subtoolbar-hint" data-role="sheet-sel">当前选区: A1</span>
      </div>
      <div class="studio-subtoolbar-right">
        <button type="button" class="studio-btn studio-btn-ghost" data-act="quote">＋ 引用选区数据</button>
        <button type="button" class="studio-btn studio-btn-accent" data-act="ai-sheet">🤖 AI 写公式 / 处理表格</button>
        <button type="button" class="studio-btn studio-btn-ghost" data-act="save">💾 保存 .xlsx (Ctrl+S)</button>
      </div>
    `;

    const sheetHost = document.createElement('div');
    sheetHost.className = 'studio-sheet-host';
    this.sheetOuterEl = sheetHost;
    this.rangeBadgeEl = bar.querySelector('[data-role="sheet-sel"]') as HTMLElement;

    wrap.appendChild(bar);
    wrap.appendChild(sheetHost);
    container.appendChild(wrap);

    this.initUniver(loaded.univerData);

    bar.addEventListener('click', (ev) => {
      const btn = (ev.target as HTMLElement).closest('button[data-act]') as HTMLElement | null;
      if (!btn) return;
      const act = btn.dataset.act;
      if (act === 'quote') this.emitSheetSelection('quote');
      else if (act === 'ai-sheet') this.emitSheetSelection('edit');
      else if (act === 'save') {
        void this.save().then(() => this.api.toast('Excel 工作簿已无损保存'));
      }
    });

    this.keydownHandler = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
        if (container.offsetParent !== null) {
          e.preventDefault();
          void this.save().then(() => this.api.toast('Excel 工作簿已保存'));
        }
      }
    };
    window.addEventListener('keydown', this.keydownHandler);
  }

  private initUniver(workbookData: any) {
    if (!this.sheetOuterEl) return;
    const prevInstance = this.univerInstance;
    const prevMount = this.sheetHostEl;
    this.univerInstance = null;
    this.univerAPI = null;
    if (prevInstance) {
      setTimeout(() => {
        try { prevInstance.dispose(); } catch {}
        prevMount?.remove();
      }, 0);
    } else if (prevMount) {
      prevMount.remove();
    }

    const mountEl = document.createElement('div');
    mountEl.className = 'studio-sheet-canvas';
    mountEl.id = `univer-host-${this.id}-${Date.now()}`;
    this.sheetOuterEl.appendChild(mountEl);
    this.sheetHostEl = mountEl;

    const { univer, univerAPI } = createUniver({
      locale: LocaleType.ZH_CN,
      locales: {
        [LocaleType.ZH_CN]: UniverPresetSheetsCoreZhCN,
      },
      theme: defaultTheme,
      darkMode: this.dark,
      presets: [
        UniverSheetsCorePreset({
          container: this.sheetHostEl,
          header: true,
          toolbar: true,
          formulaBar: true,
          footer: true,
        }),
      ],
    });

    this.univerInstance = univer;
    this.univerAPI = univerAPI;
    const fWorkbook = univerAPI.createWorkbook(workbookData);

    // Track active cell / range selection
    try {
      const fSheet = fWorkbook?.getActiveSheet?.();
      if (fSheet) {
        this.lastSelectionRange.sheetName = fSheet.getSheetName?.() || 'Sheet1';
        this.updateRangeLabel();
      }
      univerAPI.addEvent?.(univerAPI.Event?.SelectionChanged || 'SelectionChanged', (params: any) => {
        const selections = params?.selections || [];
        const ws = params?.worksheet || univerAPI.getActiveWorkbook?.()?.getActiveSheet?.();
        const sName = ws?.getSheetName?.() || this.lastSelectionRange.sheetName;
        if (selections.length > 0) {
          const r = selections[selections.length - 1];
          const sr = r.startRow ?? 0;
          const er = r.endRow ?? sr;
          const sc = r.startColumn ?? 0;
          const ec = r.endColumn ?? sc;
          const a1 = sr === er && sc === ec
            ? `${colToLetter(sc)}${sr + 1}`
            : `${colToLetter(sc)}${sr + 1}:${colToLetter(ec)}${er + 1}`;
          this.lastSelectionRange = { sheetName: sName, startRow: sr, endRow: er, startColumn: sc, endColumn: ec, a1 };
          this.updateRangeLabel();
        }
      });

      const readyAfter = Date.now() + 900;
      univerAPI.addEvent?.(univerAPI.Event?.SheetValueChanged || 'SheetValueChanged', () => {
        if (Date.now() < readyAfter) return;
        if (!this.dirty) {
          this.dirty = true;
          this.cb.onDirtyChange(true);
        }
      });
    } catch {
      // fallback: poll-free manual snapshot read on click
    }
  }

  private updateRangeLabel() {
    if (this.rangeBadgeEl) {
      this.rangeBadgeEl.textContent = `${this.lastSelectionRange.sheetName} ! ${this.lastSelectionRange.a1}`;
    }
  }

  private extractSelectedMarkdown(): { sheetName: string; a1: string; md: string } {
    try {
      const wb = this.univerAPI?.getActiveWorkbook?.();
      const snapshot = wb?.save?.();
      const activeSheet = wb?.getActiveSheet?.();
      const sheetName = activeSheet?.getSheetName?.() || this.lastSelectionRange.sheetName;
      const sel = activeSheet?.getSelection?.()?.getActiveRange?.();
      if (sel) {
        const sr = sel.getRow?.() ?? this.lastSelectionRange.startRow;
        const sc = sel.getColumn?.() ?? this.lastSelectionRange.startColumn;
        const h = sel.getHeight?.() ?? 1;
        const w = sel.getWidth?.() ?? 1;
        const er = sr + h - 1;
        const ec = sc + w - 1;
        this.lastSelectionRange = {
          sheetName,
          startRow: sr,
          endRow: er,
          startColumn: sc,
          endColumn: ec,
          a1: sr === er && sc === ec ? `${colToLetter(sc)}${sr + 1}` : `${colToLetter(sc)}${sr + 1}:${colToLetter(ec)}${er + 1}`,
        };
        this.updateRangeLabel();
      }

      const sheetObj = Object.values(snapshot?.sheets || {}).find((s: any) => s.name === sheetName) as any;
      const cellData = sheetObj?.cellData || {};
      const { startRow, endRow, startColumn, endColumn, a1 } = this.lastSelectionRange;

      const lines: string[] = [];
      const cols = Array.from({ length: endColumn - startColumn + 1 }, (_, i) => colToLetter(startColumn + i));
      lines.push(`| Row | ${cols.join(' | ')} |`);
      lines.push(`| --- | ${cols.map(() => '---').join(' | ')} |`);
      for (let r = startRow; r <= Math.min(endRow, startRow + 40); r++) {
        const rowCells: string[] = [String(r + 1)];
        for (let c = startColumn; c <= endColumn; c++) {
          const cell = cellData?.[r]?.[c];
          if (!cell) rowCells.push('');
          else if (cell.f) rowCells.push(`${cell.v ?? ''} (${cell.f})`);
          else rowCells.push(String(cell.v ?? ''));
        }
        lines.push(`| ${rowCells.join(' | ')} |`);
      }
      return { sheetName, a1, md: lines.join('\n') };
    } catch {
      return {
        sheetName: this.lastSelectionRange.sheetName,
        a1: this.lastSelectionRange.a1,
        md: `(选区 ${this.lastSelectionRange.sheetName}!${this.lastSelectionRange.a1})`,
      };
    }
  }

  private async emitSheetSelection(mode: 'quote' | 'edit') {
    if (this.dirty) {
      await this.save().catch(() => {});
    }
    const { sheetName, a1, md } = this.extractSelectedMarkdown();
    const payload: SelectionTargetPayload = {
      filePath: this.filePath,
      fileKind: 'xlsx',
      revision: this.revision,
      locationLabel: `${this.fileName} [${sheetName}!${a1}]`,
      selectedText: md,
      sheetName,
      cellRange: a1,
    };
    if (mode === 'quote') this.cb.onQuoteSelection(payload);
    else this.cb.onEditSelection(payload);
  }

  async save(): Promise<void> {
    if (!this.univerAPI) return;
    const wb = this.univerAPI.getActiveWorkbook?.();
    if (!wb) return;
    const snapshot = wb.save();
    const res = await this.api.post('xlsx/save', {
      filePath: this.filePath,
      univerData: snapshot,
    });
    this.revision = res.revision || this.revision;
    this.cb.onRevisionChange(this.revision);
    this.dirty = false;
    this.cb.onDirtyChange(false);
  }

  async reloadFromDisk(): Promise<void> {
    const loaded = await this.api.post('xlsx/open', { filePath: this.filePath });
    this.revision = loaded.revision || '';
    this.cb.onRevisionChange(this.revision);
    this.initUniver(loaded.univerData);
    this.dirty = false;
    this.cb.onDirtyChange(false);
  }

  onLiveRefresh(): void {
    void this.reloadFromDisk();
  }

  applyTheme(dark: boolean): void {
    this.dark = dark;
    try {
      this.univerAPI?.setDarkMode?.(dark);
    } catch {
      // ignore
    }
  }

  jumpTo(target: JumpTarget): void {
    try {
      const wb = this.univerAPI?.getActiveWorkbook?.();
      if (!wb) return;
      if (target.sheet) {
        const sheet = wb.getSheetByName?.(target.sheet);
        if (sheet) wb.setActiveSheet?.(sheet);
      }
      if (target.range) {
        const active = wb.getActiveSheet?.();
        const rg = active?.getRange?.(target.range);
        rg?.activate?.();
      }
    } catch {
      // ignore
    }
  }

  destroy(): void {
    if (this.keydownHandler) window.removeEventListener('keydown', this.keydownHandler);
    try {
      this.univerInstance?.dispose?.();
    } catch {
      // ignore
    }
    this.univerInstance = null;
    this.univerAPI = null;
  }
}
