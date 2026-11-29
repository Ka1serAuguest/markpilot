import type { EditorTabInstance, JumpTarget, SelectionTargetPayload } from '../shared/types';
import type { StudioApiClient } from '../shared/api';

interface SlideElementStyle {
  fill?: string;
  stroke?: string;
  strokeWidth?: number;
  color?: string;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  align?: 'left' | 'center' | 'right';
  borderRadius?: number;
}

interface SlideElement {
  id: string;
  type: 'text' | 'shape' | 'table' | 'image';
  shapeType?: 'rect' | 'roundRect' | 'ellipse' | 'triangle' | 'line';
  x: number;
  y: number;
  w: number;
  h: number;
  rotate?: number;
  text?: string;
  src?: string;
  rows?: Array<Array<{ text: string; bold?: boolean; color?: string; fill?: string }>>;
  style: SlideElementStyle;
}

interface SlideItem {
  id: string;
  index: number;
  background: string;
  elements: SlideElement[];
  notes: string;
}

interface PresentationDeck {
  title: string;
  layout: '16:9' | '4:3';
  stageWidth: number;
  stageHeight: number;
  slides: SlideItem[];
}

export interface SlideTabCallbacks {
  onDirtyChange: (dirty: boolean) => void;
  onRevisionChange: (revision: string) => void;
  onQuoteSelection: (payload: SelectionTargetPayload) => void;
  onEditSelection: (payload: SelectionTargetPayload) => void;
}

export class SlideCanvasTab implements EditorTabInstance {
  readonly id: string;
  readonly filePath: string;
  readonly fileName: string;
  readonly category = 'pptx' as const;
  dirty = false;
  revision = '';

  private api: StudioApiClient;
  private cb: SlideTabCallbacks;
  private deck: PresentationDeck = {
    title: 'Presentation',
    layout: '16:9',
    stageWidth: 960,
    stageHeight: 540,
    slides: [],
  };
  private activeSlideIdx = 0;
  private selectedElementId: string | null = null;
  private editingElementId: string | null = null;
  private scale = 1;
  private undoStack: string[] = [];
  private redoStack: string[] = [];

  private thumbListEl: HTMLElement | null = null;
  private stageViewportEl: HTMLElement | null = null;
  private stageEl: HTMLElement | null = null;
  private guideVEl: HTMLElement | null = null;
  private guideHEl: HTMLElement | null = null;
  private notesInputEl: HTMLTextAreaElement | null = null;
  private inspectorBarEl: HTMLElement | null = null;
  private resizeObserver: ResizeObserver | null = null;
  private keyHandler: ((e: KeyboardEvent) => void) | null = null;
  private autosaveTimer: number | null = null;

  constructor(
    id: string,
    filePath: string,
    fileName: string,
    api: StudioApiClient,
    cb: SlideTabCallbacks
  ) {
    this.id = id;
    this.filePath = filePath;
    this.fileName = fileName;
    this.api = api;
    this.cb = cb;
  }

  private currentSlide(): SlideItem {
    if (!this.deck.slides.length) {
      this.deck.slides.push({
        id: 'slide-1',
        index: 1,
        background: '#FFFFFF',
        elements: [],
        notes: '',
      });
    }
    this.activeSlideIdx = Math.max(0, Math.min(this.deck.slides.length - 1, this.activeSlideIdx));
    return this.deck.slides[this.activeSlideIdx];
  }

  private selectedElement(): SlideElement | null {
    const s = this.currentSlide();
    return s.elements.find((e) => e.id === this.selectedElementId) || null;
  }

  private pushHistory() {
    this.undoStack.push(JSON.stringify(this.deck));
    if (this.undoStack.length > 40) this.undoStack.shift();
    this.redoStack = [];
    this.markDirty();
  }

  private markDirty() {
    if (!this.dirty) {
      this.dirty = true;
      this.cb.onDirtyChange(true);
    }
    if (this.autosaveTimer) window.clearTimeout(this.autosaveTimer);
    this.autosaveTimer = window.setTimeout(() => void this.save(), 1600);
  }

  async mount(container: HTMLElement): Promise<void> {
    container.innerHTML = '';
    const loaded = await this.api.post('pptx/open', { filePath: this.filePath });
    this.revision = loaded.revision || '';
    this.deck = loaded.deck;
    this.cb.onRevisionChange(this.revision);

    const wrap = document.createElement('div');
    wrap.className = 'studio-ppt-wrap';

    // Top Ribbon
    const ribbon = document.createElement('div');
    ribbon.className = 'studio-word-ribbon studio-ppt-ribbon';
    ribbon.innerHTML = `
      <div class="studio-ribbon-group">
        <button type="button" class="studio-rbtn" data-pact="undo" title="撤销 (Ctrl+Z)">↶</button>
        <button type="button" class="studio-rbtn" data-pact="redo" title="重做 (Ctrl+Y)">↷</button>
      </div>
      <div class="studio-ribbon-group">
        <button type="button" class="studio-rbtn" data-pact="add-text" title="插入富文本框">T 文本</button>
        <button type="button" class="studio-rbtn" data-pact="add-rect" title="插入矩形">▭ 矩形</button>
        <button type="button" class="studio-rbtn" data-pact="add-round" title="插入圆角卡片">▢ 圆角</button>
        <button type="button" class="studio-rbtn" data-pact="add-circle" title="插入圆形">◯ 圆形</button>
        <button type="button" class="studio-rbtn" data-pact="add-triangle" title="插入三角形">△ 三角</button>
        <button type="button" class="studio-rbtn" data-pact="add-table" title="插入数据表">⊞ 表格</button>
        <button type="button" class="studio-rbtn" data-pact="add-img" title="插入本地图片">🖼 图片</button>
        <input type="file" accept="image/*" style="display:none" data-role="ppt-img-input" />
      </div>
      <div class="studio-ribbon-group" data-role="el-inspector">
        <select class="studio-rselect" data-pprop="fontSize" title="字号">
          <option value="14">14</option>
          <option value="18">18</option>
          <option value="22" selected>22</option>
          <option value="28">28</option>
          <option value="36">36</option>
          <option value="46">46</option>
        </select>
        <button type="button" class="studio-rbtn" data-pact="bold" title="加粗"><b>B</b></button>
        <button type="button" class="studio-rbtn" data-pact="italic" title="斜体"><i>I</i></button>
        <button type="button" class="studio-rbtn" data-pact="align-left" title="左对齐">L</button>
        <button type="button" class="studio-rbtn" data-pact="align-center" title="居中">C</button>
        <button type="button" class="studio-rbtn" data-pact="align-right" title="右对齐">R</button>
        <label class="studio-vlabel" title="文字色">字<input type="color" class="studio-rcolor" data-pprop="color" value="#0F172A" /></label>
        <label class="studio-vlabel" title="填充色">填<input type="color" class="studio-rcolor" data-pprop="fill" value="#E0F2FE" /></label>
        <label class="studio-vlabel" title="幻灯片背景色">底<input type="color" class="studio-rcolor" data-pprop="slideBg" value="#FFFFFF" /></label>
        <button type="button" class="studio-rbtn" data-pact="front" title="置于顶层">⬆</button>
        <button type="button" class="studio-rbtn" data-pact="back" title="置于底层">⬇</button>
        <button type="button" class="studio-rbtn" data-pact="del-el" title="删除选中元素 (Delete)">🗑</button>
      </div>
      <div class="studio-ribbon-group studio-ribbon-right">
        <button type="button" class="studio-btn studio-btn-ghost" data-pact="present" title="全屏演示放映">▶ 放映</button>
        <button type="button" class="studio-btn studio-btn-ghost" data-pact="quote">＋ 引用本页</button>
        <button type="button" class="studio-btn studio-btn-accent" data-pact="ai-ppt">🤖 AI 改本页 / 加页</button>
        <button type="button" class="studio-btn studio-btn-ghost" data-pact="save">💾 保存</button>
      </div>
    `;
    this.inspectorBarEl = ribbon;

    const mainRow = document.createElement('div');
    mainRow.className = 'studio-ppt-main';

    // Left Thumbnail Rail
    const rail = document.createElement('aside');
    rail.className = 'studio-ppt-rail';
    rail.innerHTML = `
      <div class="studio-ppt-rail-actions">
        <button type="button" class="studio-rbtn" data-pact="new-slide" title="新建幻灯片">＋ 新建页</button>
        <button type="button" class="studio-rbtn" data-pact="dup-slide" title="复制当前页">⧉</button>
        <button type="button" class="studio-rbtn" data-pact="move-up" title="上移本页">↑</button>
        <button type="button" class="studio-rbtn" data-pact="move-down" title="下移本页">↓</button>
        <button type="button" class="studio-rbtn" data-pact="del-slide" title="删除当前页">✕</button>
      </div>
      <div class="studio-ppt-thumbs" data-role="thumbs"></div>
    `;
    this.thumbListEl = rail.querySelector('[data-role="thumbs"]') as HTMLElement;

    // Center Canvas + Bottom Notes
    const centerCol = document.createElement('div');
    centerCol.className = 'studio-ppt-center';

    const viewport = document.createElement('div');
    viewport.className = 'studio-ppt-viewport';
    this.stageViewportEl = viewport;

    const stage = document.createElement('div');
    stage.className = 'studio-ppt-stage';
    stage.style.width = `${this.deck.stageWidth || 960}px`;
    stage.style.height = `${this.deck.stageHeight || 540}px`;
    this.stageEl = stage;

    const guideV = document.createElement('div');
    guideV.className = 'studio-ppt-guide-v';
    guideV.style.display = 'none';
    this.guideVEl = guideV;

    const guideH = document.createElement('div');
    guideH.className = 'studio-ppt-guide-h';
    guideH.style.display = 'none';
    this.guideHEl = guideH;

    viewport.appendChild(stage);

    const notesDrawer = document.createElement('div');
    notesDrawer.className = 'studio-ppt-notes';
    notesDrawer.innerHTML = `
      <div class="studio-ppt-notes-label">🎤 演讲者备注 (Speaker Notes)</div>
      <textarea class="studio-ppt-notes-input" placeholder="在此输入当前页演讲词备注（自动随 .pptx 保存）…"></textarea>
    `;
    this.notesInputEl = notesDrawer.querySelector('textarea') as HTMLTextAreaElement;

    centerCol.appendChild(viewport);
    centerCol.appendChild(notesDrawer);
    mainRow.appendChild(rail);
    mainRow.appendChild(centerCol);
    wrap.appendChild(ribbon);
    wrap.appendChild(mainRow);
    container.appendChild(wrap);

    // Click empty stage area to deselect
    viewport.addEventListener('mousedown', (ev) => {
      if (ev.target === viewport || ev.target === stage) {
        this.selectedElementId = null;
        this.editingElementId = null;
        this.renderStage();
      }
    });

    this.notesInputEl.addEventListener('input', () => {
      this.currentSlide().notes = this.notesInputEl?.value || '';
      this.markDirty();
    });

    this.resizeObserver = new ResizeObserver((entries) => {
      const box = entries[0]?.contentRect;
      if (!box || !this.stageEl) return;
      const sw = this.deck.stageWidth || 960;
      const sh = this.deck.stageHeight || 540;
      const pad = 36;
      const scaleX = Math.max(0.25, (box.width - pad) / sw);
      const scaleY = Math.max(0.25, (box.height - pad) / sh);
      this.scale = Math.min(1.15, scaleX, scaleY);
      this.stageEl.style.transform = `scale(${this.scale})`;
    });
    this.resizeObserver.observe(viewport);

    this.wireActions(wrap);
    this.renderAll();
  }

  private renderAll() {
    this.renderThumbnails();
    this.renderStage();
    this.syncInspector();
  }

  private renderThumbnails() {
    if (!this.thumbListEl) return;
    this.thumbListEl.innerHTML = '';
    const sw = this.deck.stageWidth || 960;
    const sh = this.deck.stageHeight || 540;
    const thumbScale = 132 / sw;

    this.deck.slides.forEach((slide, idx) => {
      const card = document.createElement('div');
      card.className = `studio-ppt-thumb-card${idx === this.activeSlideIdx ? ' is-active' : ''}`;

      const num = document.createElement('span');
      num.className = 'studio-ppt-thumb-num';
      num.textContent = String(idx + 1);

      const frame = document.createElement('div');
      frame.className = 'studio-ppt-thumb-frame';
      frame.style.width = '132px';
      frame.style.height = `${Math.round(sh * thumbScale)}px`;

      const mini = document.createElement('div');
      mini.className = 'studio-ppt-thumb-mini';
      mini.style.width = `${sw}px`;
      mini.style.height = `${sh}px`;
      mini.style.transform = `scale(${thumbScale})`;
      mini.style.background = slide.background || '#FFFFFF';

      for (const el of slide.elements) {
        const node = this.buildStaticElementDom(el);
        mini.appendChild(node);
      }

      frame.appendChild(mini);
      card.appendChild(num);
      card.appendChild(frame);
      card.addEventListener('click', () => {
        this.activeSlideIdx = idx;
        this.selectedElementId = null;
        this.editingElementId = null;
        this.renderAll();
      });
      this.thumbListEl!.appendChild(card);
    });
  }

  private buildStaticElementDom(el: SlideElement): HTMLElement {
    const box = document.createElement('div');
    box.className = 'studio-ppt-el';
    box.style.left = `${el.x}px`;
    box.style.top = `${el.y}px`;
    box.style.width = `${el.w}px`;
    box.style.height = `${el.h}px`;
    if (el.rotate) box.style.transform = `rotate(${el.rotate}deg)`;

    const st = el.style || {};
    if (el.type === 'image' && el.src) {
      const img = document.createElement('img');
      img.src = el.src;
      img.style.width = '100%';
      img.style.height = '100%';
      img.style.objectFit = 'contain';
      img.draggable = false;
      box.appendChild(img);
      return box;
    }

    if (el.type === 'table' && Array.isArray(el.rows)) {
      const tbl = document.createElement('table');
      tbl.className = 'studio-ppt-table';
      tbl.style.fontSize = `${st.fontSize || 14}px`;
      el.rows.forEach((row, rIdx) => {
        const tr = document.createElement('tr');
        row.forEach((c) => {
          const td = document.createElement(rIdx === 0 ? 'th' : 'td');
          td.textContent = c.text || '';
          if (c.fill) td.style.background = c.fill;
          if (c.color) td.style.color = c.color;
          tr.appendChild(td);
        });
        tbl.appendChild(tr);
      });
      box.appendChild(tbl);
      return box;
    }

    if (el.type === 'shape' && el.shapeType === 'triangle') {
      box.style.background = 'transparent';
      const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
      svg.setAttribute('viewBox', '0 0 100 100');
      svg.setAttribute('preserveAspectRatio', 'none');
      svg.style.width = '100%';
      svg.style.height = '100%';
      svg.style.position = 'absolute';
      svg.style.inset = '0';
      const poly = document.createElementNS('http://www.w3.org/2000/svg', 'polygon');
      poly.setAttribute('points', '50,4 96,96 4,96');
      poly.setAttribute('fill', st.fill && st.fill !== 'transparent' ? st.fill : '#E0F2FE');
      if (st.stroke && st.stroke !== 'transparent') {
        poly.setAttribute('stroke', st.stroke);
        poly.setAttribute('stroke-width', String(st.strokeWidth || 2));
      }
      svg.appendChild(poly);
      box.appendChild(svg);
    } else {
      if (st.fill && st.fill !== 'transparent') box.style.background = st.fill;
      if (st.stroke && st.stroke !== 'transparent' && (st.strokeWidth ?? 1) > 0) {
        box.style.border = `${st.strokeWidth || 1.5}px solid ${st.stroke}`;
      }
      if (el.shapeType === 'ellipse') box.style.borderRadius = '50%';
      else if (el.shapeType === 'roundRect' || st.borderRadius) {
        box.style.borderRadius = `${st.borderRadius || 12}px`;
      }
    }

    const txtDiv = document.createElement('div');
    txtDiv.className = 'studio-ppt-el-text';
    txtDiv.style.color = st.color || '#0F172A';
    txtDiv.style.fontSize = `${st.fontSize || 20}px`;
    txtDiv.style.fontWeight = st.bold ? '700' : '400';
    txtDiv.style.fontStyle = st.italic ? 'italic' : 'normal';
    txtDiv.style.textAlign = st.align || (el.type === 'shape' ? 'center' : 'left');
    if (el.type === 'shape') {
      txtDiv.style.display = 'flex';
      txtDiv.style.alignItems = 'center';
      txtDiv.style.justifyContent = st.align === 'left' ? 'flex-start' : st.align === 'right' ? 'flex-end' : 'center';
    }
    txtDiv.textContent = el.text || '';
    box.appendChild(txtDiv);
    return box;
  }

  private renderStage() {
    if (!this.stageEl) return;
    const slide = this.currentSlide();
    this.stageEl.innerHTML = '';
    this.stageEl.style.background = slide.background || '#FFFFFF';

    if (this.guideVEl) this.stageEl.appendChild(this.guideVEl);
    if (this.guideHEl) this.stageEl.appendChild(this.guideHEl);

    if (this.notesInputEl && document.activeElement !== this.notesInputEl) {
      this.notesInputEl.value = slide.notes || '';
    }

    for (const el of slide.elements) {
      const dom = this.buildStaticElementDom(el);
      const isSelected = el.id === this.selectedElementId;
      const isEditing = el.id === this.editingElementId;
      if (isSelected) dom.classList.add('is-selected');

      // Inline editing for text/shape or table
      if (isEditing) {
        if (el.type === 'table' && Array.isArray(el.rows)) {
          const cells = dom.querySelectorAll('th, td');
          let ptr = 0;
          el.rows.forEach((row) => {
            row.forEach((cObj) => {
              const td = cells[ptr++] as HTMLElement | undefined;
              if (!td) return;
              td.contentEditable = 'true';
              td.addEventListener('input', () => {
                cObj.text = td.innerText;
                this.markDirty();
                this.renderThumbnails();
              });
            });
          });
        } else {
          const txtNode = dom.querySelector('.studio-ppt-el-text') as HTMLElement | null;
          if (txtNode) {
            txtNode.contentEditable = 'true';
            txtNode.style.cursor = 'text';
            setTimeout(() => txtNode.focus(), 0);
            txtNode.addEventListener('input', () => {
              el.text = txtNode.innerText;
              this.markDirty();
              this.renderThumbnails();
            });
          }
        }
      }

      dom.addEventListener('mousedown', (ev) => {
        if (this.editingElementId === el.id) {
          ev.stopPropagation();
          return;
        }
        ev.stopPropagation();
        ev.preventDefault();
        this.selectedElementId = el.id;
        this.syncInspector();
        this.startDragElement(ev, el, dom);
      });

      dom.addEventListener('dblclick', (ev) => {
        ev.stopPropagation();
        this.selectedElementId = el.id;
        this.editingElementId = el.id;
        this.pushHistory();
        this.renderStage();
      });

      if (isSelected && !isEditing) {
        // 8 resize handles + 1 top rotate handle
        const handles = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'] as const;
        for (const dir of handles) {
          const h = document.createElement('div');
          h.className = `studio-ppt-handle handle-${dir}`;
          h.addEventListener('mousedown', (ev) => {
            ev.stopPropagation();
            ev.preventDefault();
            this.startResizeElement(ev, el, dom, dir);
          });
          dom.appendChild(h);
        }
        const rotHandle = document.createElement('div');
        rotHandle.className = 'studio-ppt-rot-handle';
        rotHandle.title = '拖拽旋转';
        rotHandle.addEventListener('mousedown', (ev) => {
          ev.stopPropagation();
          ev.preventDefault();
          this.startRotateElement(ev, el, dom);
        });
        dom.appendChild(rotHandle);
      }

      this.stageEl.appendChild(dom);
    }
  }

  private startDragElement(startEv: MouseEvent, el: SlideElement, dom: HTMLElement) {
    this.renderStage(); // refresh selection chrome
    const activeDom = Array.from(this.stageEl?.querySelectorAll('.studio-ppt-el') || [])[
      this.currentSlide().elements.indexOf(el)
    ] as HTMLElement | undefined || dom;

    const startX = startEv.clientX;
    const startY = startEv.clientY;
    const origX = el.x;
    const origY = el.y;
    let moved = false;
    const sw = this.deck.stageWidth || 960;
    const sh = this.deck.stageHeight || 540;
    const siblings = this.currentSlide().elements.filter((s) => s.id !== el.id);

    const onMove = (ev: MouseEvent) => {
      const dx = (ev.clientX - startX) / this.scale;
      const dy = (ev.clientY - startY) / this.scale;
      if (!moved && Math.hypot(dx, dy) > 2) {
        moved = true;
        this.pushHistory();
      }
      if (!moved) return;

      let nx = Math.round(origX + dx);
      let ny = Math.round(origY + dy);

      // Smart alignment snapping (center & sibling edges within 6px)
      let snapV: number | null = null;
      let snapH: number | null = null;
      const cx = nx + el.w / 2;
      const cy = ny + el.h / 2;

      if (Math.abs(cx - sw / 2) < 6) {
        nx = Math.round(sw / 2 - el.w / 2);
        snapV = sw / 2;
      }
      if (Math.abs(cy - sh / 2) < 6) {
        ny = Math.round(sh / 2 - el.h / 2);
        snapH = sh / 2;
      }
      for (const sib of siblings) {
        if (Math.abs(nx - sib.x) < 5) { nx = sib.x; snapV = sib.x; }
        else if (Math.abs(nx + el.w - (sib.x + sib.w)) < 5) { nx = sib.x + sib.w - el.w; snapV = sib.x + sib.w; }
        if (Math.abs(ny - sib.y) < 5) { ny = sib.y; snapH = sib.y; }
        else if (Math.abs(ny + el.h - (sib.y + sib.h)) < 5) { ny = sib.y + sib.h - el.h; snapH = sib.y + sib.h; }
      }

      el.x = nx;
      el.y = ny;
      activeDom.style.left = `${nx}px`;
      activeDom.style.top = `${ny}px`;

      if (this.guideVEl) {
        this.guideVEl.style.display = snapV !== null ? 'block' : 'none';
        if (snapV !== null) this.guideVEl.style.left = `${snapV}px`;
      }
      if (this.guideHEl) {
        this.guideHEl.style.display = snapH !== null ? 'block' : 'none';
        if (snapH !== null) this.guideHEl.style.top = `${snapH}px`;
      }
    };

    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
      if (this.guideVEl) this.guideVEl.style.display = 'none';
      if (this.guideHEl) this.guideHEl.style.display = 'none';
      if (moved) {
        this.renderThumbnails();
      }
    };

    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  }

  private startResizeElement(startEv: MouseEvent, el: SlideElement, dom: HTMLElement, dir: string) {
    this.pushHistory();
    const startX = startEv.clientX;
    const startY = startEv.clientY;
    const orig = { x: el.x, y: el.y, w: el.w, h: el.h };

    const onMove = (ev: MouseEvent) => {
      const dx = (ev.clientX - startX) / this.scale;
      const dy = (ev.clientY - startY) / this.scale;
      let { x, y, w, h } = orig;

      if (dir.includes('e')) w = Math.max(32, Math.round(orig.w + dx));
      if (dir.includes('s')) h = Math.max(24, Math.round(orig.h + dy));
      if (dir.includes('w')) {
        const nw = Math.max(32, Math.round(orig.w - dx));
        x = orig.x + (orig.w - nw);
        w = nw;
      }
      if (dir.includes('n')) {
        const nh = Math.max(24, Math.round(orig.h - dy));
        y = orig.y + (orig.h - nh);
        h = nh;
      }

      el.x = x; el.y = y; el.w = w; el.h = h;
      dom.style.left = `${x}px`;
      dom.style.top = `${y}px`;
      dom.style.width = `${w}px`;
      dom.style.height = `${h}px`;
    };

    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
      this.renderAll();
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  }

  private startRotateElement(startEv: MouseEvent, el: SlideElement, dom: HTMLElement) {
    this.pushHistory();
    const rect = dom.getBoundingClientRect();
    const cx = rect.left + rect.width / 2;
    const cy = rect.top + rect.height / 2;
    void startEv;

    const onMove = (ev: MouseEvent) => {
      const rad = Math.atan2(ev.clientY - cy, ev.clientX - cx);
      let deg = Math.round((rad * 180) / Math.PI + 90);
      if (deg < 0) deg += 360;
      if (Math.abs(deg % 90) < 4) deg = Math.round(deg / 90) * 90;
      el.rotate = deg % 360;
      dom.style.transform = `rotate(${el.rotate}deg)`;
    };

    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
      this.renderThumbnails();
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  }

  private syncInspector() {
    if (!this.inspectorBarEl) return;
    const slide = this.currentSlide();
    const el = this.selectedElement();
    const bgInput = this.inspectorBarEl.querySelector('[data-pprop="slideBg"]') as HTMLInputElement | null;
    if (bgInput && /^#[0-9A-Fa-f]{6}$/.test(slide.background)) {
      bgInput.value = slide.background;
    }
    if (!el) return;
    const fsSelect = this.inspectorBarEl.querySelector('[data-pprop="fontSize"]') as HTMLSelectElement | null;
    if (fsSelect && el.style?.fontSize) fsSelect.value = String(el.style.fontSize);
    const colInput = this.inspectorBarEl.querySelector('[data-pprop="color"]') as HTMLInputElement | null;
    if (colInput && el.style?.color && /^#[0-9A-Fa-f]{6}$/.test(el.style.color)) colInput.value = el.style.color;
    const fillInput = this.inspectorBarEl.querySelector('[data-pprop="fill"]') as HTMLInputElement | null;
    if (fillInput && el.style?.fill && /^#[0-9A-Fa-f]{6}$/.test(el.style.fill)) fillInput.value = el.style.fill;
  }

  private wireActions(wrap: HTMLElement) {
    const imgInput = wrap.querySelector('[data-role="ppt-img-input"]') as HTMLInputElement;

    wrap.addEventListener('click', (ev) => {
      const btn = (ev.target as HTMLElement).closest('button[data-pact]') as HTMLElement | null;
      if (!btn?.dataset.pact) return;
      const act = btn.dataset.pact;
      const slide = this.currentSlide();
      const el = this.selectedElement();

      switch (act) {
        case 'undo': {
          const prev = this.undoStack.pop();
          if (prev) {
            this.redoStack.push(JSON.stringify(this.deck));
            this.deck = JSON.parse(prev);
            this.markDirty();
            this.renderAll();
          }
          break;
        }
        case 'redo': {
          const next = this.redoStack.pop();
          if (next) {
            this.undoStack.push(JSON.stringify(this.deck));
            this.deck = JSON.parse(next);
            this.markDirty();
            this.renderAll();
          }
          break;
        }
        case 'new-slide': {
          this.pushHistory();
          const n = this.deck.slides.length + 1;
          const newSlide: SlideItem = {
            id: `slide-${n}`,
            index: n,
            background: '#FFFFFF',
            notes: '',
            elements: [
              {
                id: `el-${n}-1`,
                type: 'text',
                x: 60,
                y: 44,
                w: 840,
                h: 58,
                text: `第 ${n} 页标题 · 双击编辑`,
                style: { color: '#0F172A', fontSize: 30, bold: true, align: 'left', fill: 'transparent' },
              },
              {
                id: `el-${n}-2`,
                type: 'text',
                x: 60,
                y: 128,
                w: 840,
                h: 340,
                text: '• 核心论点与数据支撑一\n\n• 核心论点与数据支撑二\n\n• 双击文本框直接编辑，或点击顶栏「🤖 AI 改本页 / 加页」',
                style: { color: '#334155', fontSize: 20, align: 'left', fill: 'transparent' },
              },
            ],
          };
          this.deck.slides.splice(this.activeSlideIdx + 1, 0, newSlide);
          this.activeSlideIdx++;
          this.selectedElementId = newSlide.elements[0].id;
          this.renderAll();
          break;
        }
        case 'dup-slide': {
          this.pushHistory();
          const cloned = JSON.parse(JSON.stringify(slide)) as SlideItem;
          cloned.id = `slide-${Date.now()}`;
          cloned.elements.forEach((e, i) => { e.id = `el-dup-${Date.now()}-${i}`; });
          this.deck.slides.splice(this.activeSlideIdx + 1, 0, cloned);
          this.activeSlideIdx++;
          this.renderAll();
          break;
        }
        case 'move-up': {
          if (this.activeSlideIdx > 0) {
            this.pushHistory();
            const [item] = this.deck.slides.splice(this.activeSlideIdx, 1);
            this.deck.slides.splice(this.activeSlideIdx - 1, 0, item);
            this.activeSlideIdx--;
            this.renderAll();
          }
          break;
        }
        case 'move-down': {
          if (this.activeSlideIdx < this.deck.slides.length - 1) {
            this.pushHistory();
            const [item] = this.deck.slides.splice(this.activeSlideIdx, 1);
            this.deck.slides.splice(this.activeSlideIdx + 1, 0, item);
            this.activeSlideIdx++;
            this.renderAll();
          }
          break;
        }
        case 'del-slide': {
          if (this.deck.slides.length > 1) {
            this.pushHistory();
            this.deck.slides.splice(this.activeSlideIdx, 1);
            this.activeSlideIdx = Math.max(0, this.activeSlideIdx - 1);
            this.selectedElementId = null;
            this.renderAll();
          }
          break;
        }
        case 'add-text': {
          this.pushHistory();
          const item: SlideElement = {
            id: `el-${Date.now()}`,
            type: 'text',
            x: 120,
            y: 140,
            w: 420,
            h: 84,
            text: '双击输入文本内容',
            style: { color: '#0F172A', fontSize: 24, bold: false, align: 'left', fill: 'transparent' },
          };
          slide.elements.push(item);
          this.selectedElementId = item.id;
          this.renderAll();
          break;
        }
        case 'add-rect':
        case 'add-round':
        case 'add-circle':
        case 'add-triangle': {
          this.pushHistory();
          const shapeMap: Record<string, SlideElement['shapeType']> = {
            'add-rect': 'rect',
            'add-round': 'roundRect',
            'add-circle': 'ellipse',
            'add-triangle': 'triangle',
          };
          const shapeType = shapeMap[act] || 'rect';
          const item: SlideElement = {
            id: `el-${Date.now()}`,
            type: 'shape',
            shapeType,
            x: 220,
            y: 160,
            w: shapeType === 'ellipse' ? 180 : 240,
            h: 140,
            text: shapeType === 'triangle' ? '' : '模块卡片',
            style: {
              fill: '#E0F2FE',
              stroke: '#0284C7',
              strokeWidth: 2,
              color: '#0369A1',
              fontSize: 18,
              bold: true,
              align: 'center',
              borderRadius: shapeType === 'roundRect' ? 14 : 0,
            },
          };
          slide.elements.push(item);
          this.selectedElementId = item.id;
          this.renderAll();
          break;
        }
        case 'add-table': {
          this.pushHistory();
          const item: SlideElement = {
            id: `el-${Date.now()}`,
            type: 'table',
            x: 100,
            y: 160,
            w: 560,
            h: 180,
            rows: [
              [{ text: '指标维度', bold: true }, { text: '当前基线', bold: true }, { text: '目标提升', bold: true }],
              [{ text: '研发效率' }, { text: '1.0x' }, { text: '2.8x (+180%)' }],
              [{ text: '文档准确率' }, { text: '89%' }, { text: '99.4%' }],
            ],
            style: { fontSize: 15 },
          };
          slide.elements.push(item);
          this.selectedElementId = item.id;
          this.renderAll();
          break;
        }
        case 'add-img':
          imgInput.click();
          break;
        case 'bold':
          if (el) { this.pushHistory(); el.style.bold = !el.style.bold; this.renderAll(); }
          break;
        case 'italic':
          if (el) { this.pushHistory(); el.style.italic = !el.style.italic; this.renderAll(); }
          break;
        case 'align-left':
        case 'align-center':
        case 'align-right':
          if (el) {
            this.pushHistory();
            el.style.align = act.replace('align-', '') as 'left' | 'center' | 'right';
            this.renderAll();
          }
          break;
        case 'front':
          if (el) {
            this.pushHistory();
            const idx = slide.elements.indexOf(el);
            if (idx >= 0) { slide.elements.splice(idx, 1); slide.elements.push(el); this.renderAll(); }
          }
          break;
        case 'back':
          if (el) {
            this.pushHistory();
            const idx = slide.elements.indexOf(el);
            if (idx >= 0) { slide.elements.splice(idx, 1); slide.elements.unshift(el); this.renderAll(); }
          }
          break;
        case 'del-el':
          if (el) {
            this.pushHistory();
            slide.elements = slide.elements.filter((x) => x.id !== el.id);
            this.selectedElementId = null;
            this.renderAll();
          }
          break;
        case 'present':
          this.openFullscreenPresentation();
          break;
        case 'quote':
          void this.emitSlideSelection('quote');
          break;
        case 'ai-ppt':
          void this.emitSlideSelection('edit');
          break;
        case 'save':
          void this.save().then(() => this.api.toast('PPT 演示文稿 (.pptx) 已保存'));
          break;
      }
    });

    wrap.addEventListener('change', (ev) => {
      const target = ev.target as HTMLInputElement | HTMLSelectElement;
      const prop = target?.dataset?.pprop;
      if (!prop) return;
      const slide = this.currentSlide();
      const el = this.selectedElement();

      if (prop === 'slideBg') {
        this.pushHistory();
        slide.background = target.value;
        this.renderAll();
        return;
      }
      if (!el) return;
      this.pushHistory();
      if (prop === 'fontSize') el.style.fontSize = Number(target.value) || 20;
      else if (prop === 'color') el.style.color = target.value;
      else if (prop === 'fill') el.style.fill = target.value;
      this.renderAll();
    });

    imgInput.addEventListener('change', () => {
      const file = imgInput.files?.[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        this.pushHistory();
        const item: SlideElement = {
          id: `el-${Date.now()}`,
          type: 'image',
          x: 180,
          y: 110,
          w: 420,
          h: 280,
          src: String(reader.result || ''),
          style: {},
        };
        this.currentSlide().elements.push(item);
        this.selectedElementId = item.id;
        this.renderAll();
      };
      reader.readAsDataURL(file);
    });

    this.keyHandler = (e: KeyboardEvent) => {
      if (wrap.offsetParent === null) return;
      const tag = (e.target as HTMLElement)?.tagName;
      if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || (e.target as HTMLElement)?.isContentEditable) {
        return;
      }
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
        e.preventDefault();
        void this.save().then(() => this.api.toast('PPT 已保存'));
      } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z') {
        e.preventDefault();
        const prev = this.undoStack.pop();
        if (prev) {
          this.redoStack.push(JSON.stringify(this.deck));
          this.deck = JSON.parse(prev);
          this.markDirty();
          this.renderAll();
        }
      } else if ((e.key === 'Delete' || e.key === 'Backspace') && this.selectedElementId) {
        e.preventDefault();
        this.pushHistory();
        const s = this.currentSlide();
        s.elements = s.elements.filter((x) => x.id !== this.selectedElementId);
        this.selectedElementId = null;
        this.renderAll();
      }
    };
    window.addEventListener('keydown', this.keyHandler);
  }

  private openFullscreenPresentation() {
    const overlay = document.createElement('div');
    overlay.className = 'studio-ppt-player-overlay';
    let idx = this.activeSlideIdx;
    const sw = this.deck.stageWidth || 960;
    const sh = this.deck.stageHeight || 540;

    const renderSlide = () => {
      overlay.innerHTML = '';
      const slide = this.deck.slides[idx];
      const scale = Math.min((window.innerWidth - 40) / sw, (window.innerHeight - 60) / sh);
      const stage = document.createElement('div');
      stage.className = 'studio-ppt-stage';
      stage.style.width = `${sw}px`;
      stage.style.height = `${sh}px`;
      stage.style.background = slide.background || '#FFFFFF';
      stage.style.transform = `scale(${scale})`;
      for (const el of slide.elements) {
        stage.appendChild(this.buildStaticElementDom(el));
      }

      const hud = document.createElement('div');
      hud.className = 'studio-ppt-player-hud';
      hud.innerHTML = `
        <button type="button" data-nav="prev">◀ 上一页</button>
        <span>${idx + 1} / ${this.deck.slides.length}</span>
        <button type="button" data-nav="next">下一页 ▶</button>
        <button type="button" data-nav="exit">✕ 退出放映 (Esc)</button>
      `;
      hud.addEventListener('click', (ev) => {
        const b = (ev.target as HTMLElement).closest('button[data-nav]') as HTMLElement | null;
        if (!b) return;
        if (b.dataset.nav === 'prev' && idx > 0) { idx--; renderSlide(); }
        else if (b.dataset.nav === 'next' && idx < this.deck.slides.length - 1) { idx++; renderSlide(); }
        else if (b.dataset.nav === 'exit') closePlayer();
      });

      overlay.appendChild(stage);
      overlay.appendChild(hud);
    };

    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') closePlayer();
      else if ((e.key === 'ArrowRight' || e.key === ' ' || e.key === 'PageDown') && idx < this.deck.slides.length - 1) {
        e.preventDefault(); idx++; renderSlide();
      } else if ((e.key === 'ArrowLeft' || e.key === 'PageUp') && idx > 0) {
        e.preventDefault(); idx--; renderSlide();
      }
    };

    const closePlayer = () => {
      window.removeEventListener('keydown', onKey);
      overlay.remove();
    };

    window.addEventListener('keydown', onKey);
    document.body.appendChild(overlay);
    renderSlide();
    overlay.requestFullscreen?.().catch(() => {});
  }

  private async emitSlideSelection(mode: 'quote' | 'edit') {
    if (this.dirty) await this.save().catch(() => {});
    const slide = this.currentSlide();
    const selEl = this.selectedElement();
    const summary = selEl
      ? `选中元素 [${selEl.id}]: ${selEl.text || selEl.type}`
      : slide.elements
          .map((e) => `[${e.id} · ${e.type}] ${e.text || (e.rows ? '(表格)' : '(图形)')}`)
          .join('\n');

    const payload: SelectionTargetPayload = {
      filePath: this.filePath,
      fileKind: 'pptx',
      revision: this.revision,
      locationLabel: `${this.fileName} 第 ${this.activeSlideIdx + 1} 页${selEl ? ` (${selEl.id})` : ''}`,
      selectedText: summary,
      slideIndex: this.activeSlideIdx + 1,
      elementId: selEl?.id,
    };
    if (mode === 'quote') this.cb.onQuoteSelection(payload);
    else this.cb.onEditSelection(payload);
  }

  async save(): Promise<void> {
    if (this.autosaveTimer) {
      window.clearTimeout(this.autosaveTimer);
      this.autosaveTimer = null;
    }
    this.deck.slides.forEach((s, i) => { s.index = i + 1; });
    const res = await this.api.post('pptx/save', {
      filePath: this.filePath,
      deck: this.deck,
    });
    this.revision = res.revision || this.revision;
    this.cb.onRevisionChange(this.revision);
    this.dirty = false;
    this.cb.onDirtyChange(false);
  }

  async reloadFromDisk(): Promise<void> {
    const loaded = await this.api.post('pptx/open', { filePath: this.filePath });
    this.revision = loaded.revision || '';
    this.deck = loaded.deck;
    this.cb.onRevisionChange(this.revision);
    this.selectedElementId = null;
    this.editingElementId = null;
    this.renderAll();
    this.dirty = false;
    this.cb.onDirtyChange(false);
  }

  onLiveRefresh(): void {
    void this.reloadFromDisk();
  }

  jumpTo(target: JumpTarget): void {
    if (target.slideIndex && target.slideIndex >= 1 && target.slideIndex <= this.deck.slides.length) {
      this.activeSlideIdx = target.slideIndex - 1;
      this.selectedElementId = null;
      this.renderAll();
    }
  }

  destroy(): void {
    if (this.autosaveTimer) window.clearTimeout(this.autosaveTimer);
    if (this.keyHandler) window.removeEventListener('keydown', this.keyHandler);
    this.resizeObserver?.disconnect();
  }
}
