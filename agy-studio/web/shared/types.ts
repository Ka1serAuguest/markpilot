export type FileCategory = 'markdown' | 'xlsx' | 'docx' | 'pptx' | 'media' | 'code';

export interface WorkspaceFileItem {
  name: string;
  filePath: string;
  relativePath: string;
  category: FileCategory;
  bytes: number;
  mtimeMs: number;
}

export interface RecentFileItem {
  filePath: string;
  fileName: string;
  fileKind: FileCategory;
  workspacePath?: string;
  position?: JumpTarget | null;
  openedAt: number;
}

export interface JumpTarget {
  line?: number | null;
  sheet?: string | null;
  range?: string | null;
  slideIndex?: number | null;
  timeSeconds?: number | null;
}

export interface DiffEntry {
  id: string;
  filePath: string;
  fileName: string;
  fileKind: FileCategory;
  actor: string;
  summary: string;
  baseRevision: string;
  resultRevision: string;
  createdAt: number;
  undoneAt: number | null;
}

export interface DiffDetail extends DiffEntry {
  beforePreview: string;
  afterPreview: string;
}

export interface SelectionTargetPayload {
  filePath: string;
  fileKind: FileCategory;
  revision?: string;
  locationLabel: string;
  selectedText: string;
  lineStart?: number;
  lineEnd?: number;
  sheetName?: string;
  cellRange?: string;
  blockId?: string;
  slideIndex?: number;
  elementId?: string;
}

export interface EditorTabInstance {
  id: string;
  filePath: string;
  fileName: string;
  category: FileCategory;
  dirty: boolean;
  revision: string;
  mount(container: HTMLElement): Promise<void>;
  save(): Promise<void>;
  reloadFromDisk?(): Promise<void>;
  onLiveRefresh?(event: any): void;
  applyTheme?(dark: boolean, transparent: boolean): void;
  jumpTo?(target: JumpTarget): void;
  insertMarkdownSnippet?(snippet: string): boolean;
  destroy(): void;
}
