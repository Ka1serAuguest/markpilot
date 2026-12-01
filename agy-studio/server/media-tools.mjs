import fs from 'node:fs';
import fsp from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { spawn } from 'node:child_process';
import { randomUUID } from 'node:crypto';
import { makeRevision, normalizeLf, sha256Hex, studioError, withPathLock, writeFileAtomic } from './live-hub.mjs';

const MEDIA_MIMES = {
  '.mp4': 'video/mp4',
  '.m4v': 'video/mp4',
  '.webm': 'video/webm',
  '.mkv': 'video/x-matroska',
  '.mov': 'video/quicktime',
  '.avi': 'video/x-msvideo',
  '.mp3': 'audio/mpeg',
  '.wav': 'audio/wav',
  '.ogg': 'audio/ogg',
  '.m4a': 'audio/mp4',
  '.flac': 'audio/flac',
};

export function resolveFfmpegBinaries() {
  const home = os.homedir();
  const localAppData = process.env.LOCALAPPDATA || 'C:\\Users\\Administrator\\AppData\\Local';
  const wingetLinks = path.join(localAppData, 'Microsoft', 'WinGet', 'Links');
  const ffmpegCandidates = [
    process.env.FFMPEG_PATH,
    ...(process.platform === 'win32'
      ? [
          path.join(wingetLinks, 'ffmpeg.exe'),
          'D:\\tool\\ffmpeg\\bin\\ffmpeg.exe',
          'C:\\ffmpeg\\bin\\ffmpeg.exe',
        ]
      : [
          path.join(home, '.local', 'bin', 'ffmpeg'),
          '/opt/homebrew/bin/ffmpeg',
          '/usr/local/bin/ffmpeg',
          '/usr/bin/ffmpeg',
        ]),
    'ffmpeg',
  ].filter(Boolean);

  const ffprobeCandidates = [
    process.env.FFPROBE_PATH,
    ...(process.platform === 'win32'
      ? [
          path.join(wingetLinks, 'ffprobe.exe'),
          'D:\\tool\\ffmpeg\\bin\\ffprobe.exe',
          'C:\\ffmpeg\\bin\\ffprobe.exe',
        ]
      : [
          path.join(home, '.local', 'bin', 'ffprobe'),
          '/opt/homebrew/bin/ffprobe',
          '/usr/local/bin/ffprobe',
          '/usr/bin/ffprobe',
        ]),
    'ffprobe',
  ].filter(Boolean);

  const pick = (list) => {
    for (const item of list) {
      if (!item.includes('\\') && !item.includes('/')) return item;
      if (fs.existsSync(item)) return item;
    }
    return list[list.length - 1];
  };

  return {
    ffmpeg: pick(ffmpegCandidates),
    ffprobe: pick(ffprobeCandidates),
  };
}

function runProcess(cmd, args, timeoutMs = 60_000, { binary = false, stdoutFd } = {}) {
  return new Promise((resolve, reject) => {
    const child = spawn(cmd, args, {
      windowsHide: true,
      stdio: ['ignore', stdoutFd ?? 'pipe', 'pipe'],
    });
    let stdout = '';
    const chunks = [];
    let stderr = '';
    const timer = setTimeout(() => {
      try { child.kill('SIGKILL'); } catch {}
      reject(new Error(`Command timed out after ${timeoutMs}ms: ${cmd}`));
    }, timeoutMs);

    child.stdout?.on('data', (d) => {
      if (binary) chunks.push(d);
      else stdout += d.toString('utf8');
    });
    child.stderr.on('data', (d) => {
      if (stderr.length < 32_768) stderr += d.toString('utf8');
    });
    child.on('error', (err) => {
      clearTimeout(timer);
      reject(err);
    });
    child.on('close', (code) => {
      clearTimeout(timer);
      if (code === 0) resolve({ stdout: binary ? Buffer.concat(chunks) : stdout, stderr });
      else reject(new Error(`${path.basename(cmd)} exited with code ${code}: ${stderr.slice(-600)}`));
    });
  });
}

export function formatTimestamp(sec) {
  const s = Math.max(0, Number(sec) || 0);
  const hrs = Math.floor(s / 3600);
  const mins = Math.floor((s % 3600) / 60);
  const secs = Math.floor(s % 60);
  const ms = Math.round((s - Math.floor(s)) * 100);
  const base = hrs > 0
    ? `${String(hrs).padStart(2, '0')}:${String(mins).padStart(2, '0')}:${String(secs).padStart(2, '0')}`
    : `${String(mins).padStart(2, '0')}:${String(secs).padStart(2, '0')}`;
  return ms > 0 ? `${base}.${String(ms).padStart(2, '0')}` : base;
}

export async function probeMedia(filePath) {
  const stat = await fsp.stat(filePath);
  const { ffprobe } = resolveFfmpegBinaries();
  try {
    const { stdout } = await runProcess(ffprobe, [
      '-v', 'quiet',
      '-print_format', 'json',
      '-show_format',
      '-show_streams',
      filePath,
    ], 15_000);
    const parsed = JSON.parse(stdout);
    const vStream = (parsed.streams || []).find((s) => s.codec_type === 'video');
    const aStream = (parsed.streams || []).find((s) => s.codec_type === 'audio');
    let fps = 30;
    if (vStream?.r_frame_rate && vStream.r_frame_rate.includes('/')) {
      const [n, d] = vStream.r_frame_rate.split('/').map(Number);
      if (n > 0 && d > 0) fps = Math.round((n / d) * 100) / 100;
    }
    return {
      filePath,
      fileName: path.basename(filePath),
      bytes: stat.size,
      duration: Number(parsed.format?.duration || vStream?.duration || aStream?.duration || 0),
      width: Number(vStream?.width || 0),
      height: Number(vStream?.height || 0),
      fps,
      videoCodec: vStream?.codec_name || null,
      audioCodec: aStream?.codec_name || null,
      hasVideo: !!vStream,
      hasAudio: !!aStream,
    };
  } catch {
    return {
      filePath,
      fileName: path.basename(filePath),
      bytes: stat.size,
      duration: 0,
      width: 0,
      height: 0,
      fps: 30,
      videoCodec: null,
      audioCodec: null,
      hasVideo: !['.mp3', '.wav', '.ogg', '.m4a', '.flac'].includes(path.extname(filePath).toLowerCase()),
      hasAudio: true,
    };
  }
}

/**
 * Zero-copy RFC 7233 HTTP 206 Partial Content streaming for instant scrubbing on large videos.
 */
export async function streamMediaHttp(req, res, filePath) {
  let stat;
  try {
    stat = await fsp.stat(filePath);
  } catch {
    res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
    res.end('Media file not found');
    return;
  }
  if (!stat.isFile()) {
    res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
    res.end('Not a regular file');
    return;
  }

  const total = stat.size;
  const ext = path.extname(filePath).toLowerCase();
  const contentType = MEDIA_MIMES[ext] || 'application/octet-stream';
  const range = req.headers.range;

  if (!range) {
    res.writeHead(200, {
      'Content-Type': contentType,
      'Content-Length': total,
      'Accept-Ranges': 'bytes',
      'Cache-Control': 'no-cache',
    });
    if (req.method === 'HEAD') {
      res.end();
      return;
    }
    const stream = fs.createReadStream(filePath);
    req.on('close', () => stream.destroy());
    stream.pipe(res);
    return;
  }

  const match = /^bytes=(\d*)-(\d*)$/i.exec(String(range).trim());
  if (!match) {
    res.writeHead(416, { 'Content-Range': `bytes */${total}` });
    res.end();
    return;
  }

  let start = match[1] ? parseInt(match[1], 10) : 0;
  let end = match[2] ? parseInt(match[2], 10) : total - 1;
  if (!match[1] && match[2]) {
    // suffix-byte-range-spec: bytes=-500
    start = Math.max(0, total - parseInt(match[2], 10));
    end = total - 1;
  }
  if (start >= total || end >= total || start > end) {
    res.writeHead(416, { 'Content-Range': `bytes */${total}` });
    res.end();
    return;
  }

  const chunkSize = end - start + 1;
  res.writeHead(206, {
    'Content-Range': `bytes ${start}-${end}/${total}`,
    'Accept-Ranges': 'bytes',
    'Content-Length': chunkSize,
    'Content-Type': contentType,
    'Cache-Control': 'no-cache',
  });
  if (req.method === 'HEAD') {
    res.end();
    return;
  }
  const stream = fs.createReadStream(filePath, { start, end });
  req.on('close', () => stream.destroy());
  stream.pipe(res);
}

/**
 * Captures a crisp video frame via FFmpeg and writes it to `<markdownDir>/assets/` (or `outputDir`),
 * returning ready-to-insert Markdown syntax with timestamp metadata.
 */
export async function captureVideoFrame({
  videoPath,
  timeSeconds = 0,
  targetMarkdownPath = '',
  outputDir = '',
}) {
  const { ffmpeg } = resolveFfmpegBinaries();
  const sec = Math.max(0, Number(timeSeconds) || 0);
  const baseDir = outputDir
    ? path.resolve(outputDir)
    : targetMarkdownPath
      ? path.join(path.dirname(path.resolve(targetMarkdownPath)), 'assets')
      : path.join(path.dirname(path.resolve(videoPath)), 'assets');

  await fsp.mkdir(baseDir, { recursive: true });
  const stem = path.basename(videoPath, path.extname(videoPath)).replace(/[^A-Za-z0-9_\u4e00-\u9fa5-]+/g, '_').slice(0, 40);
  const stamp = `${Math.floor(sec / 60)}m${String(Math.floor(sec % 60)).padStart(2, '0')}s-${Date.now().toString(36).slice(-4)}`;
  const fileName = `${stem}-frame-${stamp}.png`;
  const outputPath = path.join(baseDir, fileName);

  await runProcess(ffmpeg, [
    '-y',
    '-ss', sec.toFixed(3),
    '-i', videoPath,
    '-frames:v', '1',
    '-q:v', '2',
    outputPath,
  ], 30_000);

  const stat = await fsp.stat(outputPath);
  const relPath = targetMarkdownPath
    ? path.relative(path.dirname(path.resolve(targetMarkdownPath)), outputPath).replace(/\\/g, '/')
    : `assets/${fileName}`;
  const label = formatTimestamp(sec);
  const markdownSnippet = `![${path.basename(videoPath)} @ ${label}](${relPath})`;

  return {
    ok: true,
    outputPath,
    relativePath: relPath,
    bytes: stat.size,
    timeSeconds: sec,
    timestampLabel: label,
    markdownSnippet,
  };
}

/**
 * Slices an `[startSeconds, endSeconds]` multimodal MP4 clip via FFmpeg so Antigravity AI can natively watch & listen to it.
 */
export async function clipVideoSegment({
  videoPath,
  startSeconds = 0,
  endSeconds = 15,
  outputDir = '',
  maxWidth = 1280,
}) {
  const { ffmpeg } = resolveFfmpegBinaries();
  const start = Math.max(0, Number(startSeconds) || 0);
  const end = Math.max(start + 0.5, Number(endSeconds) || start + 15);
  const duration = Math.min(180, end - start); // Cap at 3 mins per clip for crisp multimodal context

  const baseDir = outputDir
    ? path.resolve(outputDir)
    : path.join(path.dirname(path.resolve(videoPath)), '.studio-clips');
  await fsp.mkdir(baseDir, { recursive: true });

  const stem = path.basename(videoPath, path.extname(videoPath)).replace(/[^A-Za-z0-9_\u4e00-\u9fa5-]+/g, '_').slice(0, 36);
  const fileName = `${stem}-clip-${Math.floor(start)}s-${Math.floor(start + duration)}s-${Date.now().toString(36).slice(-4)}.mp4`;
  const outputPath = path.join(baseDir, fileName);

  await runProcess(ffmpeg, [
    '-y',
    '-ss', start.toFixed(3),
    '-t', duration.toFixed(3),
    '-i', videoPath,
    '-vf', `scale='min(${maxWidth},iw)':-2`,
    '-c:v', 'libx264',
    '-preset', 'veryfast',
    '-crf', '23',
    '-c:a', 'aac',
    '-b:a', '128k',
    '-movflags', '+faststart',
    outputPath,
  ], 90_000);

  const stat = await fsp.stat(outputPath);
  return {
    ok: true,
    outputPath,
    bytes: stat.size,
    startSeconds: start,
    endSeconds: start + duration,
    duration,
    rangeLabel: `${formatTimestamp(start)} – ${formatTimestamp(start + duration)}`,
  };
}

export function srtToVtt(srtText) {
  const norm = String(srtText || '').replace(/\r\n?/g, '\n').replace(/^\uFEFF/, '');
  const body = norm.replace(/(\d{2}:\d{2}:\d{2}),(\d{3})/g, '$1.$2');
  return `WEBVTT\n\n${body}`;
}

export async function findSidecarSubtitles(videoPath) {
  const dir = path.dirname(videoPath);
  const stem = path.basename(videoPath, path.extname(videoPath));
  const out = [];
  try {
    const entries = await fsp.readdir(dir);
    for (const name of entries) {
      const ext = path.extname(name).toLowerCase();
      if (ext !== '.vtt' && ext !== '.srt') continue;
      if (!name.toLowerCase().startsWith(stem.toLowerCase())) continue;
      const fullPath = path.join(dir, name);
      const raw = await fsp.readFile(fullPath, 'utf8');
      out.push({
        name,
        filePath: fullPath,
        vtt: ext === '.srt' ? srtToVtt(raw) : raw,
      });
    }
  } catch {
    // ignore unreadable directory
  }
  return out;
}

function mediaInteger(value, name, max) {
  const number = Number(value);
  if (!Number.isSafeInteger(number) || number < 1 || number > max) {
    throw studioError('STUDIO_BAD_REQUEST', `${name} must be an integer from 1 to ${max}.`);
  }
  return number;
}

async function mediaCacheKey(filePath, cacheDir, options) {
  const source = await fsp.realpath(filePath);
  const stat = await fsp.stat(source, { bigint: true });
  if (!stat.isFile()) throw studioError('STUDIO_BAD_REQUEST', 'Media source must be a regular file.');
  const dir = path.resolve(cacheDir ?? path.join(os.tmpdir(), 'markpilot-studio-media-cache'));
  await fsp.mkdir(dir, { recursive: true });
  const identity = [source, ...[stat.dev, stat.ino, stat.size, stat.mtimeNs, stat.ctimeNs].map(String)];
  return { source, dir, key: sha256Hex(JSON.stringify([1, identity, options])) };
}

async function readMediaCache(filePath) {
  try {
    return JSON.parse(await fsp.readFile(filePath, 'utf8'));
  } catch (error) {
    if (error.code === 'ENOENT' || error instanceof SyntaxError) return null;
    throw error;
  }
}

async function waveformBuckets(pcm, buckets, samples) {
  const peaks = Array(buckets).fill(0);
  const rms = Array(buckets).fill(0);
  if (!samples) return { peaks, rms };
  const normalized = (value) => Math.round(value / 32768 * 10_000) / 10_000;
  let bucket = 0;
  let end = Math.floor(samples / buckets);
  let peak = 0;
  let totalSquares = 0;
  let count = 0;
  let position = 0;
  let carry;
  const flush = () => {
    if (count) {
      peaks[bucket] = normalized(peak);
      rms[bucket] = normalized(Math.sqrt(totalSquares / count));
    }
    peak = 0;
    totalSquares = 0;
    count = 0;
    end = Math.floor((++bucket + 1) * samples / buckets);
  };
  for await (const chunk of pcm.createReadStream({ start: 0, end: samples * 2 - 1, autoClose: false })) {
    const bytes = carry ? Buffer.concat([carry, chunk]) : chunk;
    for (let offset = 0; offset + 1 < bytes.length; offset += 2) {
      while (position === end) flush();
      const sample = bytes.readInt16LE(offset);
      peak = Math.max(peak, Math.abs(sample));
      totalSquares += sample * sample;
      count++;
      position++;
    }
    carry = bytes.length % 2 ? bytes.subarray(-1) : undefined;
  }
  flush();
  return { peaks, rms };
}

async function decodeWaveform(source, workDir, count, sampleRate) {
  const { ffmpeg } = resolveFfmpegBinaries();
  const name = path.join(workDir, `.waveform-${randomUUID()}.pcm`);
  const file = await fsp.open(name, 'wx+', 0o600);
  try {
    await runProcess(ffmpeg, [
      '-v', 'error', '-nostdin', '-i', source, '-map', '0:a:0',
      '-ac', '1', '-ar', String(sampleRate), '-f', 's16le', '-',
    ], 120_000, { stdoutFd: file.fd });
    const samples = Math.floor((await file.stat()).size / 2);
    return { samples, ...await waveformBuckets(file, count, samples) };
  } finally {
    await file.close();
    await fsp.unlink(name);
  }
}

export async function extractAudioWaveform(filePath, { buckets = 240, cacheDir } = {}) {
  const count = mediaInteger(buckets, 'buckets', 10_000);
  const { source, dir, key } = await mediaCacheKey(filePath, cacheDir, ['waveform', count]);
  const cachePath = path.join(dir, `waveform-${key}.json`);
  return withPathLock(cachePath, async () => {
    const cached = await readMediaCache(cachePath);
    if (cached?.peaks?.length === count && cached.rms?.length === count) return cached;
    const info = await probeMedia(source);
    const sampleRate = 2000;
    let hasAudio = info.hasAudio;
    let waveform;
    if (info.hasAudio) {
      try {
        waveform = await decodeWaveform(source, dir, count, sampleRate);
      } catch (error) {
        if (!/stream map .* matches no streams/i.test(error.message)) throw error;
        hasAudio = false;
      }
    }
    const { samples, ...amplitude } = waveform ?? { samples: 0, ...await waveformBuckets(null, count, 0) };
    const result = {
      filePath: source, buckets: count, sampleRate, hasAudio,
      duration: info.duration || samples / sampleRate, ...amplitude,
    };
    await writeFileAtomic(cachePath, Buffer.from(JSON.stringify(result)));
    return result;
  });
}

async function hasCachedFrame(filePath) {
  try {
    const stat = await fsp.lstat(filePath);
    return stat.isFile() && stat.size > 0;
  } catch (error) {
    if (error.code === 'ENOENT') return false;
    throw error;
  }
}

export async function extractMediaThumbnails(filePath, { count = 8, width = 240, cacheDir } = {}) {
  count = mediaInteger(count, 'count', 120);
  width = mediaInteger(width, 'width', 1920);
  const { source, dir, key } = await mediaCacheKey(filePath, cacheDir, ['thumbnails', count, width]);
  const manifest = path.join(dir, `thumbnails-${key}.json`);
  const frameName = (index) => `thumb-${key}-${index}.jpg`;
  const result = (times) => ({
    frames: times.map((timeSeconds, index) => ({
      index, timeSeconds, filePath: path.join(dir, frameName(index)),
      url: `/api/media/thumb-file?file=${encodeURIComponent(frameName(index))}`,
    })),
  });
  return withPathLock(manifest, async () => {
    const cached = await readMediaCache(manifest);
    if (Array.isArray(cached) && (cached.length === 0 || cached.length === count) &&
        (await Promise.all(cached.map((_, index) => hasCachedFrame(path.join(dir, frameName(index)))))).every(Boolean)) {
      return result(cached);
    }
    const info = await probeMedia(source);
    const duration = Math.max(0, info.duration || 0);
    const times = info.hasVideo ? Array.from({ length: count }, (_, index) =>
      Math.round(duration * index / count * 1000) / 1000) : [];
    const { ffmpeg } = resolveFfmpegBinaries();
    const frame = async (time) => (await runProcess(ffmpeg, [
      '-v', 'error', '-nostdin', '-ss', time.toFixed(3), '-i', source,
      '-map', '0:v:0', '-frames:v', '1', '-vf', `scale=${width}:-2`,
      '-c:v', 'mjpeg', '-threads:v', '1', '-f', 'image2pipe', '-',
    ], 30_000, { binary: true })).stdout;
    let firstFrame;
    const frameAtStart = () => firstFrame ??= frame(0);
    for (let start = 0; start < times.length; start += 4) {
      await Promise.all(times.slice(start, start + 4).map(async (time, offset) => {
        const index = start + offset;
        const filePath = path.join(dir, frameName(index));
        if (await hasCachedFrame(filePath)) return;
        let bytes = time === 0 ? await frameAtStart() : await frame(time);
        if (!bytes.length && time > 0) {
          const lastPossibleFrame = Math.max(0, duration - 1 / (info.fps || 30));
          const retryAt = Math.min(time, lastPossibleFrame);
          bytes = retryAt < time ? await frame(retryAt) : Buffer.alloc(0);
          if (!bytes.length) bytes = await frameAtStart();
        }
        if (!bytes.length) throw new Error(`FFmpeg produced no preview frame for ${source}`);
        await writeFileAtomic(filePath, bytes);
      }));
    }
    await writeFileAtomic(manifest, Buffer.from(JSON.stringify(times)));
    return result(times);
  });
}

const SUBTITLE_TIMESTAMP = /^(?:(\d+):)?([0-5]?\d):([0-5]\d)[.,](\d{1,3})$/;

function subtitleSeconds(label) {
  const match = SUBTITLE_TIMESTAMP.exec(String(label ?? ''));
  if (!match) return NaN;
  const [, hours = '0', minutes, seconds, fraction] = match;
  return Number(hours) * 3600 + Number(minutes) * 60 + Number(seconds) + Number(fraction.padEnd(3, '0')) / 1000;
}

function subtitleLabel(seconds, format) {
  const millis = Math.round(seconds * 1000);
  const hh = String(Math.floor(millis / 3_600_000)).padStart(2, '0');
  const mm = String(Math.floor(millis / 60_000) % 60).padStart(2, '0');
  const ss = String(Math.floor(millis / 1000) % 60).padStart(2, '0');
  return `${hh}:${mm}:${ss}${format === 'srt' ? ',' : '.'}${String(millis % 1000).padStart(3, '0')}`;
}

function parseSubtitleText(text) {
  const cues = [];
  for (const block of normalizeLf(text).replace(/^\uFEFF/, '').split(/\n[ \t]*\n+/)) {
    const lines = block.replace(/^\n+|\n+$/g, '').split('\n');
    const head = lines[0].trim();
    if (!head || /^(?:WEBVTT|NOTE|STYLE|REGION)(?:\s|$)/.test(head)) continue;
    const timeLine = head.includes('-->') ? 0 : 1;
    const timing = /^\s*(\S+)\s+-->\s+(\S+)(?:[ \t]+(.*?))?\s*$/.exec(lines[timeLine] || '');
    if (!timing) continue;
    const [, startLabel, endLabel, settings] = timing;
    const startSeconds = subtitleSeconds(startLabel);
    const endSeconds = subtitleSeconds(endLabel);
    if (!Number.isFinite(startSeconds) || !Number.isFinite(endSeconds) || endSeconds < startSeconds) continue;
    const index = cues.length + 1;
    cues.push({
      id: timeLine ? head : String(index), index, startSeconds, endSeconds, startLabel, endLabel,
      text: lines.slice(timeLine + 1).join('\n'),
      ...(settings ? { settings } : {}),
    });
  }
  return cues;
}

export async function parseSubtitles(textOrPath) {
  let text = textOrPath;
  if (typeof textOrPath === 'string' && !/[\r\n]|-->|^\uFEFF?WEBVTT(?:\s|$)/.test(textOrPath) &&
      /\.(?:srt|vtt)$/i.test(textOrPath)) {
    text = await fsp.readFile(textOrPath);
  }
  if (Buffer.isBuffer(text)) {
    const encoding = text[0] === 0xff && text[1] === 0xfe ? 'utf-16le' :
      text[0] === 0xfe && text[1] === 0xff ? 'utf-16be' : 'utf-8';
    text = new TextDecoder(encoding).decode(text);
  }
  if (typeof text !== 'string') throw studioError('STUDIO_BAD_REQUEST', 'Subtitle text or a local subtitle path is required.');
  return parseSubtitleText(text);
}

export async function writeSubtitles(filePath, cues, format = path.extname(filePath).slice(1)) {
  const kind = String(format).toLowerCase().replace(/^\./, '');
  if (!['vtt', 'srt'].includes(kind) || !Array.isArray(cues)) {
    throw studioError('STUDIO_BAD_REQUEST', 'Subtitle cues must be an array and the format must be vtt or srt.');
  }
  const blocks = cues.map((cue, i) => {
    if (!cue || typeof cue !== 'object' || Array.isArray(cue)) {
      throw studioError('STUDIO_BAD_REQUEST', `Invalid subtitle cue ${i + 1}.`);
    }
    const start = cue.startSeconds ?? subtitleSeconds(cue.startLabel);
    const end = cue.endSeconds ?? subtitleSeconds(cue.endLabel);
    if (!Number.isFinite(start) || !Number.isFinite(end) || start < 0 || end < start ||
        !Number.isSafeInteger(Math.round(end * 1000))) {
      throw studioError('STUDIO_BAD_REQUEST', `Invalid subtitle times for cue ${i + 1}.`);
    }
    const id = String(cue.id ?? '').trim();
    const safeId = id && !/[\r\n]|-->|^(?:WEBVTT|NOTE|STYLE|REGION)(?:\s|$)/.test(id);
    const cueId = kind === 'srt' ? (/^\d+$/.test(id) ? id : String(i + 1)) : (safeId ? id : String(i + 1));
    const settings = kind === 'vtt' && cue.settings ? ' ' + String(cue.settings).replace(/[\r\n]+/g, ' ').trim() : '';
    const text = normalizeLf(cue.text).replace(/^\n+|\n+$/g, '').replace(/\n[ \t]*\n+/g, '\n');
    return `${cueId}\n${subtitleLabel(start, kind)} --> ${subtitleLabel(end, kind)}${settings}\n${text}`;
  });
  const content = (kind === 'vtt' ? 'WEBVTT\n\n' : '') + (blocks.length ? blocks.join('\n\n') + '\n' : '');
  const fullPath = path.resolve(filePath);
  const bytes = Buffer.from(content);
  await writeFileAtomic(fullPath, bytes);
  return { filePath: fullPath, format: kind, bytes: bytes.length, revision: makeRevision('subtitles', bytes), cues: parseSubtitleText(content) };
}
