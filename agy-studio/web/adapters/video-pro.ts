import type { EditorTabInstance, JumpTarget } from '../shared/types';
import type { StudioApiClient } from '../shared/api';

export interface VideoBookmark {
  time: number;
  label: string;
  note: string;
}

export interface VideoTabCallbacks {
  getActiveMarkdownTarget: () => { filePath: string; insertSnippet: (md: string) => boolean } | null;
  onSendMultimodalClipPrompt: (promptText: string) => void;
}

function fmtSec(sec: number): string {
  const s = Math.max(0, Number(sec) || 0);
  const m = Math.floor(s / 60);
  const r = Math.floor(s % 60);
  const ms = Math.floor((s - Math.floor(s)) * 10);
  return `${String(m).padStart(2, '0')}:${String(r).padStart(2, '0')}.${ms}`;
}

export class ProVideoTab implements EditorTabInstance {
  readonly id: string;
  readonly filePath: string;
  readonly fileName: string;
  readonly category = 'media' as const;
  dirty = false;
  revision = '';

  private api: StudioApiClient;
  private cb: VideoTabCallbacks;
  private videoEl: HTMLVideoElement | null = null;
  private fps = 30;
  private loopA: number | null = null;
  private loopB: number | null = null;
  private bookmarks: VideoBookmark[] = [];
  private keyHandler: ((e: KeyboardEvent) => void) | null = null;

  constructor(
    id: string,
    filePath: string,
    fileName: string,
    api: StudioApiClient,
    cb: VideoTabCallbacks
  ) {
    this.id = id;
    this.filePath = filePath;
    this.fileName = fileName;
    this.api = api;
    this.cb = cb;
  }

  async mount(container: HTMLElement): Promise<void> {
    container.innerHTML = '';
    const info = await this.api.post('media/info', { filePath: this.filePath });
    this.fps = info.fps || 30;

    const wrap = document.createElement('div');
    wrap.className = 'studio-video-wrap';

    const topBar = document.createElement('div');
    topBar.className = 'studio-subtoolbar';
    topBar.innerHTML = `
      <div class="studio-subtoolbar-left">
        <span class="studio-chip-badge studio-chip-media">${info.hasVideo ? 'PRO VIDEO 206' : 'AUDIO STUDIO'}</span>
        <span class="studio-subtoolbar-hint">${info.width ? `${info.width}×${info.height} · ${this.fps}fps` : ''} · ${(info.bytes / 1048576).toFixed(1)} MB</span>
      </div>
      <div class="studio-subtoolbar-right">
        <button type="button" class="studio-btn studio-btn-ghost" data-vact="capture-md" title="截取当前高清帧保存到 assets/ 并直接插入打开的 Markdown 笔记">📸 截帧入笔记</button>
        <button type="button" class="studio-btn studio-btn-ghost" data-vact="bookmark" title="在当前秒数打一条可点击跳转的时间轴笔记">🔖 打时间书签</button>
        <button type="button" class="studio-btn studio-btn-accent" data-vact="ai-watch" title="用 FFmpeg 切出 [A, B] 片段发给右侧反重力多模态 AI 直接看画面听声音">🤖 切片发给 AI 看片</button>
      </div>
    `;

    const stage = document.createElement('div');
    stage.className = 'studio-video-stage';

    const video = document.createElement('video');
    video.className = 'studio-video-el';
    video.controls = true;
    video.preload = 'metadata';
    video.crossOrigin = 'anonymous';
    video.src = info.streamUrl;
    this.videoEl = video;

    // Attach sidecar subtitles (.srt/.vtt auto-converted by server!)
    for (let i = 0; i < (info.subtitles || []).length; i++) {
      const sub = info.subtitles[i];
      const blob = new Blob([sub.vtt], { type: 'text/vtt' });
      const track = document.createElement('track');
      track.kind = 'subtitles';
      track.label = sub.name;
      track.srclang = 'zh';
      track.src = URL.createObjectURL(blob);
      if (i === 0) track.default = true;
      video.appendChild(track);
    }

    stage.appendChild(video);

    // Precision Pro Deck Controls
    const deck = document.createElement('div');
    deck.className = 'studio-video-deck';
    deck.innerHTML = `
      <div class="studio-vdeck-group">
        <button type="button" class="studio-rbtn" data-vact="step-back" title="上一帧 (,)">⏮ -1帧</button>
        <button type="button" class="studio-rbtn" data-vact="back-5" title="快退 5 秒">-5s</button>
        <button type="button" class="studio-rbtn" data-vact="fwd-5" title="快进 5 秒">+5s</button>
        <button type="button" class="studio-rbtn" data-vact="step-fwd" title="下一帧 (.)">+1帧 ⏭</button>
      </div>
      <div class="studio-vdeck-group">
        <label class="studio-vlabel">倍速</label>
        <select class="studio-rselect" data-vact="rate">
          <option value="0.25">0.25x</option>
          <option value="0.5">0.5x</option>
          <option value="0.75">0.75x</option>
          <option value="1" selected>1.0x</option>
          <option value="1.25">1.25x</option>
          <option value="1.5">1.5x</option>
          <option value="2">2.0x</option>
          <option value="3">3.0x</option>
          <option value="4">4.0x</option>
        </select>
      </div>
      <div class="studio-vdeck-group">
        <button type="button" class="studio-rbtn" data-vact="set-a" title="设当前点为 A 点 ([)">[ 设 A 点</button>
        <button type="button" class="studio-rbtn" data-vact="set-b" title="设当前点为 B 点 (])">设 B 点 ]</button>
        <button type="button" class="studio-rbtn" data-vact="clear-ab">清除循环</button>
        <span class="studio-subtoolbar-hint" data-role="ab-badge">A-B: 未开启</span>
      </div>
      <div class="studio-vdeck-group">
        <button type="button" class="studio-rbtn" data-vact="load-sub">💬 挂载本地字幕 (.srt/.vtt)</button>
        <input type="file" accept=".srt,.vtt" style="display:none" data-role="sub-input" />
      </div>
    `;

    const notesPanel = document.createElement('div');
    notesPanel.className = 'studio-video-notes';
    notesPanel.innerHTML = `
      <div class="studio-video-notes-head">
        <span>📌 视频时间轴书签与截帧记录（点击时间戳直跳画面）</span>
        <button type="button" class="studio-btn studio-btn-ghost" data-vact="copy-notes">复制全部笔记为 Markdown</button>
      </div>
      <div class="studio-video-notes-list" data-role="bm-list">
        <div class="studio-empty-hint">按「🔖 打时间书签」或「📸 截帧入笔记」记录视频关键节点</div>
      </div>
    `;

    wrap.appendChild(topBar);
    wrap.appendChild(stage);
    wrap.appendChild(deck);
    wrap.appendChild(notesPanel);
    container.appendChild(wrap);

    const abBadge = deck.querySelector('[data-role="ab-badge"]') as HTMLElement;
    const bmList = notesPanel.querySelector('[data-role="bm-list"]') as HTMLElement;
    const subInput = deck.querySelector('[data-role="sub-input"]') as HTMLInputElement;

    const updateAbLabel = () => {
      if (!abBadge) return;
      if (this.loopA === null && this.loopB === null) {
        abBadge.textContent = 'A-B: 未开启';
      } else {
        abBadge.textContent = `A-B: ${this.loopA !== null ? fmtSec(this.loopA) : '?'} → ${this.loopB !== null ? fmtSec(this.loopB) : '?'}`;
      }
    };

    video.addEventListener('timeupdate', () => {
      if (this.loopA !== null && this.loopB !== null && this.loopB > this.loopA) {
        if (video.currentTime >= this.loopB) {
          video.currentTime = this.loopA;
        }
      }
    });

    const renderBookmarks = () => {
      if (!this.bookmarks.length) {
        bmList.innerHTML = `<div class="studio-empty-hint">按「🔖 打时间书签」或「📸 截帧入笔记」记录视频关键节点</div>`;
        return;
      }
      bmList.innerHTML = '';
      for (const bm of this.bookmarks) {
        const row = document.createElement('div');
        row.className = 'studio-video-bm-row';
        row.innerHTML = `
          <button type="button" class="studio-bm-time">▶ ${bm.label}</button>
          <span class="studio-bm-note">${bm.note}</span>
        `;
        row.querySelector('button')?.addEventListener('click', () => {
          video.currentTime = bm.time;
          void video.play().catch(() => {});
        });
        bmList.appendChild(row);
      }
    };

    const handleAction = async (act: string) => {
      const frameStep = 1 / Math.max(1, this.fps);
      if (act === 'step-back') {
        video.pause();
        video.currentTime = Math.max(0, video.currentTime - frameStep);
      } else if (act === 'step-fwd') {
        video.pause();
        video.currentTime = Math.min(video.duration || Infinity, video.currentTime + frameStep);
      } else if (act === 'back-5') {
        video.currentTime = Math.max(0, video.currentTime - 5);
      } else if (act === 'fwd-5') {
        video.currentTime = Math.min(video.duration || Infinity, video.currentTime + 5);
      } else if (act === 'set-a') {
        this.loopA = video.currentTime;
        updateAbLabel();
      } else if (act === 'set-b') {
        this.loopB = video.currentTime;
        if (this.loopA === null) this.loopA = Math.max(0, this.loopB - 5);
        updateAbLabel();
      } else if (act === 'clear-ab') {
        this.loopA = null;
        this.loopB = null;
        updateAbLabel();
      } else if (act === 'load-sub') {
        subInput.click();
      } else if (act === 'bookmark') {
        const t = video.currentTime;
        const note = await this.api.promptInput(`为 ${fmtSec(t)} 添加时间轴书签备注`, '关键画面 / 讲解要点', '输入备注说明…');
        if (note !== null) {
          this.bookmarks.push({ time: t, label: fmtSec(t), note: note.trim() || '书签' });
          this.bookmarks.sort((a, b) => a.time - b.time);
          renderBookmarks();
        }
      } else if (act === 'copy-notes') {
        const md = this.bookmarks.map((b) => `- **[${b.label}]** ${b.note}`).join('\n');
        await navigator.clipboard.writeText(md || '').catch(() => {});
        this.api.toast('已复制时间轴书签为 Markdown');
      } else if (act === 'capture-md') {
        const mdTarget = this.cb.getActiveMarkdownTarget();
        this.api.toast('正在通过 FFmpeg 截取高清视频帧…');
        const res = await this.api.post('media/capture-frame', {
          videoPath: this.filePath,
          timeSeconds: video.currentTime,
          targetMarkdownPath: mdTarget?.filePath || '',
        });
        this.bookmarks.push({
          time: video.currentTime,
          label: res.timestampLabel,
          note: `📸 已截帧: ${res.markdownSnippet}`,
        });
        renderBookmarks();
        if (mdTarget && mdTarget.insertSnippet(res.markdownSnippet)) {
          this.api.toast(`已截帧并自动插入笔记：${res.relativePath}`);
        } else {
          await navigator.clipboard.writeText(res.markdownSnippet).catch(() => {});
          this.api.toast(`截帧已保存至 ${res.outputPath}（Markdown 语法已复制）`);
        }
      } else if (act === 'ai-watch') {
        const start = this.loopA !== null ? this.loopA : Math.max(0, video.currentTime - 5);
        const end = this.loopB !== null && this.loopB > start ? this.loopB : start + 15;
        this.api.toast(`正在用 FFmpeg 切取 [${fmtSec(start)} – ${fmtSec(end)}] 多模态片段…`);
        const clip = await this.api.post('media/clip', {
          videoPath: this.filePath,
          startSeconds: start,
          endSeconds: end,
        });
        const prompt = [
          `[MarkPilot Studio · 视频片段多模态精看请求]`,
          `原视频: ${this.filePath}`,
          `截取区间: ${clip.rangeLabel}`,
          `切片文件: ${clip.outputPath}`,
          '',
          `请直接调用 \`read_file\` 读取视频切片 \`${clip.outputPath}\`（原生观看画面与音频），帮我详细拆解这段视频中的核心内容、画面细节与关键结论。`,
        ].join('\n');
        this.cb.onSendMultimodalClipPrompt(prompt);
      }
    };

    wrap.addEventListener('click', (ev) => {
      const btn = (ev.target as HTMLElement).closest('button[data-vact]') as HTMLElement | null;
      if (!btn?.dataset.vact) return;
      void handleAction(btn.dataset.vact);
    });

    deck.querySelector('[data-vact="rate"]')?.addEventListener('change', (ev) => {
      const val = Number((ev.target as HTMLSelectElement).value) || 1;
      video.playbackRate = val;
    });

    subInput.addEventListener('change', async () => {
      const file = subInput.files?.[0];
      if (!file) return;
      let text = await file.text();
      if (file.name.toLowerCase().endsWith('.srt')) {
        text = 'WEBVTT\n\n' + text.replace(/\r\n?/g, '\n').replace(/(\d{2}:\d{2}:\d{2}),(\d{3})/g, '$1.$2');
      }
      const blob = new Blob([text], { type: 'text/vtt' });
      const track = document.createElement('track');
      track.kind = 'subtitles';
      track.label = file.name;
      track.srclang = 'zh';
      track.default = true;
      track.src = URL.createObjectURL(blob);
      video.appendChild(track);
      this.api.toast(`已挂载字幕：${file.name}`);
    });

    this.keyHandler = (e: KeyboardEvent) => {
      if (container.offsetParent === null) return;
      const tag = (e.target as HTMLElement)?.tagName;
      if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return;
      if (e.key === ',') { e.preventDefault(); void handleAction('step-back'); }
      else if (e.key === '.') { e.preventDefault(); void handleAction('step-fwd'); }
      else if (e.key === '[') { e.preventDefault(); void handleAction('set-a'); }
      else if (e.key === ']') { e.preventDefault(); void handleAction('set-b'); }
    };
    window.addEventListener('keydown', this.keyHandler);
  }

  async save(): Promise<void> {
    // Media files are streamed read-only; frame captures & clips save directly
  }

  jumpTo(target: JumpTarget): void {
    if (this.videoEl && target.timeSeconds !== undefined && target.timeSeconds !== null) {
      this.videoEl.currentTime = Math.max(0, Number(target.timeSeconds) || 0);
    }
  }

  destroy(): void {
    if (this.keyHandler) window.removeEventListener('keydown', this.keyHandler);
    if (this.videoEl) {
      this.videoEl.pause();
      this.videoEl.removeAttribute('src');
      this.videoEl.load();
    }
    this.videoEl = null;
  }
}
