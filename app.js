'use strict';
/* =========================================================================
   현장 사진대지 (Site Photo Ledger) — Android Chrome PWA
   촬영 → 10초 음성설명(STT) → GPS/평면도 위치 → 사진대지 초안 → 엑셀(.xlsx)
   모든 데이터는 기기 내부(IndexedDB)에만 저장됩니다.
   ========================================================================= */

const APP_VERSION = '1.0.0';
const EXCELJS_URL = 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js';
const PDFJS_URL = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.min.js';
const PDFJS_WORKER = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js';

/* ------------------------------------------------------------------ 유틸 */
const $ = (s, el = document) => el.querySelector(s);
const pad = n => String(n).padStart(2, '0');
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
const fmtDT = ts => { const d = new Date(ts); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`; };
const today = () => fmtDT(Date.now()).slice(0, 10);
const sleep = ms => new Promise(r => setTimeout(r, ms));
const debounce = (fn, ms) => { let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; };
const chunk = (arr, n) => { const out = []; for (let i = 0; i < arr.length; i += n) out.push(arr.slice(i, i + n)); return out; };
const clamp = (v, a, b) => Math.max(a, Math.min(b, v));

function h(tag, props, ...kids) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(props || {})) {
    if (v == null || v === false) continue;
    if (k === 'class') el.className = v;
    else if (k === 'style' && typeof v === 'object') Object.assign(el.style, v);
    else if (k.startsWith('on') && typeof v === 'function') el.addEventListener(k.slice(2).toLowerCase(), v);
    else if (k === 'html') el.innerHTML = v;
    else if (k.startsWith('data-') || k.startsWith('aria-') || k === 'for' || k === 'list') el.setAttribute(k, v);
    else if (k in el) { try { el[k] = v; } catch { el.setAttribute(k, v); } }
    else el.setAttribute(k, v);
  }
  for (const c of kids.flat(Infinity)) if (c != null && c !== false) el.append(c.nodeType ? c : String(c));
  return el;
}

const URLS = new Set();
function objURL(blob) { const u = URL.createObjectURL(blob); URLS.add(u); return u; }
function revokeAll() { URLS.forEach(u => URL.revokeObjectURL(u)); URLS.clear(); }

let toastTimer;
function toast(msg, ms = 2200) {
  const t = $('#toast'); t.textContent = msg; t.classList.add('on');
  clearTimeout(toastTimer); toastTimer = setTimeout(() => t.classList.remove('on'), ms);
}

function loadScript(src) {
  return new Promise((res, rej) => {
    const s = document.createElement('script'); s.src = src; s.onload = res;
    s.onerror = () => rej(new Error('스크립트를 불러오지 못했습니다: ' + src)); document.head.append(s);
  });
}
async function ensureExcelJS() {
  for (let i = 0; i < 50 && !window.ExcelJS; i++) await sleep(100);
  if (!window.ExcelJS) await loadScript(EXCELJS_URL);
  if (!window.ExcelJS) throw new Error('엑셀 모듈(ExcelJS)을 불러오지 못했습니다. 처음 한 번은 인터넷 연결이 필요합니다.');
  return window.ExcelJS;
}

/* ------------------------------------------------------------------ DB */
const DB = (() => {
  let dbp;
  const open = () => dbp || (dbp = new Promise((res, rej) => {
    const r = indexedDB.open('site-photo-ledger', 1);
    r.onupgradeneeded = () => {
      const db = r.result;
      db.createObjectStore('projects', { keyPath: 'id' });
      db.createObjectStore('photos', { keyPath: 'id' }).createIndex('projectId', 'projectId');
      db.createObjectStore('plans', { keyPath: 'id' });
      db.createObjectStore('settings', { keyPath: 'key' });
    };
    r.onsuccess = () => res(r.result);
    r.onerror = () => rej(r.error);
  }));
  async function tx(store, mode, fn) {
    const db = await open();
    return new Promise((res, rej) => {
      const t = db.transaction(store, mode); const req = fn(t.objectStore(store));
      t.oncomplete = () => res(req && req.result); t.onerror = () => rej(t.error); t.onabort = () => rej(t.error);
    });
  }
  return {
    get: (s, k) => tx(s, 'readonly', st => st.get(k)),
    put: (s, v) => tx(s, 'readwrite', st => st.put(v)),
    del: (s, k) => tx(s, 'readwrite', st => st.delete(k)),
    all: s => tx(s, 'readonly', st => st.getAll()),
    byIndex: (s, i, v) => tx(s, 'readonly', st => st.index(i).getAll(v)),
    count: (s, i, v) => tx(s, 'readonly', st => st.index(i).count(v)),
  };
})();

const Settings = {
  defaults: { template: 'six', recSeconds: 10, lang: 'ko-KR', autoRecord: true, excelPhotoMax: 1280, activePlanId: null, customTemplate: null },
  cache: {},
  async load() { for (const r of await DB.all('settings')) this.cache[r.key] = r.value; },
  get(k) { return k in this.cache ? this.cache[k] : this.defaults[k]; },
  async set(k, v) { this.cache[k] = v; await DB.put('settings', { key: k, value: v }); },
};

async function projectPhotos(pid) {
  return (await DB.byIndex('photos', 'projectId', pid)).sort((a, b) => a.order - b.order);
}
async function touchProject(pid) {
  const p = await DB.get('projects', pid); if (p) { p.updatedAt = Date.now(); await DB.put('projects', p); }
}

/* ------------------------------------------------------------------ 이미지 */
async function decodeImage(blob) {
  try { return await createImageBitmap(blob, { imageOrientation: 'from-image' }); }
  catch { return await createImageBitmap(blob); }
}
function canvasOf(w, h2) { const c = document.createElement('canvas'); c.width = w; c.height = h2; return c; }
const canvasBlob = (c, type = 'image/jpeg', q = 0.88) => new Promise(r => c.toBlob(r, type, q));
async function resizeBlob(src, maxDim, q = 0.88, rotateDeg = 0) {
  const bmp = src instanceof Blob ? await decodeImage(src) : src;
  const s = Math.min(1, maxDim / Math.max(bmp.width, bmp.height));
  const tw = Math.max(1, Math.round(bmp.width * s)), th = Math.max(1, Math.round(bmp.height * s));
  const rot = ((rotateDeg % 360) + 360) % 360;
  const c = canvasOf(rot % 180 ? th : tw, rot % 180 ? tw : th);
  const ctx = c.getContext('2d');
  ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
  ctx.translate(c.width / 2, c.height / 2); ctx.rotate(rot * Math.PI / 180);
  ctx.drawImage(bmp, -tw / 2, -th / 2, tw, th);
  if (src instanceof Blob && bmp.close) bmp.close();
  return { blob: await canvasBlob(c, 'image/jpeg', q), w: c.width, h: c.height };
}
const blobToDataURL = blob => new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = rej; r.readAsDataURL(blob); });

/* ------------------------------------------------------------------ GPS */
const Geo = {
  last: null, error: null, watchId: null, refs: 0, listeners: new Set(),
  acquire(listener) {
    if (listener) this.listeners.add(listener);
    if (++this.refs === 1 && 'geolocation' in navigator) {
      this.watchId = navigator.geolocation.watchPosition(p => {
        this.error = null;
        this.last = { lat: p.coords.latitude, lon: p.coords.longitude, acc: p.coords.accuracy, ts: Date.now() };
        this.listeners.forEach(f => f(this.last));
      }, err => { this.error = err; this.listeners.forEach(f => f(null, err)); },
      { enableHighAccuracy: true, maximumAge: 2000, timeout: 30000 });
    }
    return () => {
      if (listener) this.listeners.delete(listener);
      if (--this.refs === 0 && this.watchId != null) { navigator.geolocation.clearWatch(this.watchId); this.watchId = null; }
    };
  },
  fresh(maxAge = 30000) { return this.last && Date.now() - this.last.ts < maxAge ? this.last : null; },
  sample(ms = 5000) {
    return new Promise((res, rej) => {
      if (!('geolocation' in navigator)) return rej(new Error('이 기기는 위치 기능을 지원하지 않습니다'));
      const pts = [];
      const id = navigator.geolocation.watchPosition(p => pts.push(p.coords), () => {}, { enableHighAccuracy: true, maximumAge: 0, timeout: ms + 10000 });
      setTimeout(() => {
        navigator.geolocation.clearWatch(id);
        if (!pts.length) return rej(new Error('GPS 신호를 받지 못했습니다. 위치 권한과 실외 여부를 확인하세요.'));
        const best = pts.slice().sort((a, b) => a.accuracy - b.accuracy).slice(0, Math.max(1, Math.ceil(pts.length / 2)));
        let sw = 0, la = 0, lo = 0;
        for (const c of best) { const w = 1 / Math.max(1, c.accuracy) ** 2; sw += w; la += c.latitude * w; lo += c.longitude * w; }
        res({ lat: la / sw, lon: lo / sw, acc: best[0].accuracy, n: pts.length });
      }, ms);
    });
  },
};

/* 평면도 GPS 보정: 기준점 2개(평면도 좌표 ↔ GPS) → 닮음변환(이동·회전·축척) */
function planTransform(plan) {
  const c = plan && plan.calib; if (!c) return null;
  const { p1, p2 } = c;
  if (!p1 || !p2 || p1.x == null || p2.x == null || p1.lat == null || p2.lat == null) return null;
  const lat0 = (p1.lat + p2.lat) / 2, lon0 = (p1.lon + p2.lon) / 2, k = Math.cos(lat0 * Math.PI / 180);
  const toM = (lat, lon) => [(lon - lon0) * 111320 * k, (lat - lat0) * 110540];
  const z1 = toM(p1.lat, p1.lon), z2 = toM(p2.lat, p2.lon);
  const w1 = [p1.x * plan.w, -p1.y * plan.h], w2 = [p2.x * plan.w, -p2.y * plan.h];
  const dz = [z2[0] - z1[0], z2[1] - z1[1]], dw = [w2[0] - w1[0], w2[1] - w1[1]];
  const den = dz[0] ** 2 + dz[1] ** 2, pxLen = Math.hypot(dw[0], dw[1]);
  if (den < 4 || pxLen < 5) return null; // 기준점 간격 2m 미만이면 불가
  const a = [(dw[0] * dz[0] + dw[1] * dz[1]) / den, (dw[1] * dz[0] - dw[0] * dz[1]) / den];
  const b = [w1[0] - (a[0] * z1[0] - a[1] * z1[1]), w1[1] - (a[0] * z1[1] + a[1] * z1[0])];
  const fn = (lat, lon) => {
    const [e, n] = toM(lat, lon);
    const wx = a[0] * e - a[1] * n + b[0], wy = a[0] * n + a[1] * e + b[1];
    return { x: wx / plan.w, y: -wy / plan.h };
  };
  fn.metersPerPx = Math.sqrt(den) / pxLen;
  fn.distance = Math.sqrt(den);
  return fn;
}
const inPlan = p => p && p.x >= 0 && p.x <= 1 && p.y >= 0 && p.y <= 1;

/* ------------------------------------------------------------------ 음성인식 (STT) */
const Speech = {
  SR: window.SpeechRecognition || window.webkitSpeechRecognition,
  get supported() { return !!this.SR; },
  current: null,
  record({ lang, seconds, onUpdate, onTick, onError }) {
    if (this.current) this.current.stop();
    const SR = this.SR, isAndroid = /Android/i.test(navigator.userAgent);
    let committed = '', curFinal = '', curInterim = '', stopped = false, cancelled = false, fatal = false, done = false, rec = null, resolveFn;
    const endAt = Date.now() + seconds * 1000;
    const promise = new Promise(r => { resolveFn = r; });
    const text = () => [committed, curFinal, curInterim].filter(Boolean).join(' ').replace(/\s+/g, ' ').trim();
    const finish = () => {
      if (done) return; done = true; clearInterval(timer);
      if (Speech.current === ctl) Speech.current = null;
      resolveFn(cancelled ? null : text());
    };
    const ctl = {
      promise,
      get active() { return !done; },
      stop() { if (stopped) return; stopped = true; clearInterval(timer); try { rec && rec.stop(); } catch { /* noop */ } setTimeout(finish, 1500); },
      cancel() { cancelled = true; try { rec && rec.abort(); } catch { /* noop */ } this.stop(); },
    };
    const timer = setInterval(() => {
      const left = Math.max(0, endAt - Date.now()); onTick && onTick(left / 1000);
      if (left <= 0) ctl.stop();
    }, 200);
    const start = () => {
      rec = new SR(); rec.lang = lang; rec.interimResults = true; rec.continuous = !isAndroid; rec.maxAlternatives = 1;
      rec.onresult = e => {
        let f = '', i = '';
        for (let k = 0; k < e.results.length; k++) { const t = e.results[k][0].transcript; if (e.results[k].isFinal) f += t + ' '; else i += t + ' '; }
        curFinal = f.trim(); curInterim = i.trim(); onUpdate && onUpdate(text());
      };
      rec.onerror = e => {
        if (['not-allowed', 'service-not-allowed', 'audio-capture', 'network', 'language-not-supported'].includes(e.error)) { fatal = true; onError && onError(e.error); }
      };
      rec.onend = () => {
        committed = [committed, curFinal || curInterim].filter(Boolean).join(' '); curFinal = ''; curInterim = '';
        if (!stopped && !fatal && Date.now() < endAt - 400) { try { start(); return; } catch { /* fallthrough */ } }
        finish();
      };
      try { rec.start(); } catch (err) { fatal = true; onError && onError(String(err.message || err)); finish(); }
    };
    this.current = ctl; start();
    return ctl;
  },
};
const SPEECH_ERR = {
  'not-allowed': '마이크 권한이 거부되었습니다. 브라우저 설정에서 마이크를 허용하세요.',
  'service-not-allowed': '음성인식 서비스를 사용할 수 없습니다.',
  'audio-capture': '마이크를 사용할 수 없습니다.',
  network: '음성인식에 인터넷 연결이 필요합니다.',
  'language-not-supported': '선택한 언어를 지원하지 않습니다.',
};
const langLabel = l => (l === 'en-US' ? 'EN' : '한');

/* ------------------------------------------------------------------ 사진 생성 */
async function createPhoto(pid, srcBlob, { geo, planId, createdAt } = {}) {
  const full = await resizeBlob(srcBlob, 2560, 0.9);
  const thumb = await resizeBlob(full.blob, 420, 0.8);
  const photo = {
    id: uid(), projectId: pid, blob: full.blob, thumb: thumb.blob, w: full.w, h: full.h,
    createdAt: createdAt || Date.now(), order: Date.now() + Math.random(), desc: '', included: true,
    lat: geo ? geo.lat : null, lon: geo ? geo.lon : null, acc: geo ? geo.acc : null,
    planId: planId || null, mapX: null, mapY: null, mapSrc: null,
  };
  await applyGpsToMap(photo);
  await DB.put('photos', photo); await touchProject(pid);
  return photo;
}
async function applyGpsToMap(photo) {
  if (photo.lat == null || !photo.planId) return false;
  const plan = await DB.get('plans', photo.planId); const tf = planTransform(plan);
  if (!tf) return false;
  const p = tf(photo.lat, photo.lon);
  photo.mapX = p.x; photo.mapY = p.y; photo.mapSrc = 'gps';
  return true;
}
function locText(photo, plansById) {
  const parts = [];
  const plan = photo.planId && plansById[photo.planId];
  if (photo.mapX != null && plan) {
    parts.push(plan.name);
    parts.push(photo.mapSrc === 'manual' ? '수동 지정' : 'GPS 자동');
    if (!inPlan({ x: photo.mapX, y: photo.mapY })) parts.push('평면도 범위 밖');
  } else parts.push('평면도 위치 미지정');
  if (photo.lat != null && photo.mapSrc !== 'manual') parts.push(`±${Math.round(photo.acc)}m`);
  return parts.join(' · ');
}

/* ------------------------------------------------------------------ 키맵 렌더링 */
function drawMarker(ctx, x, y, r, label) {
  ctx.save();
  ctx.beginPath(); ctx.arc(x, y, r, 0, Math.PI * 2);
  ctx.fillStyle = '#e53935'; ctx.fill();
  ctx.lineWidth = Math.max(2, r * 0.18); ctx.strokeStyle = '#fff'; ctx.stroke();
  ctx.fillStyle = '#fff'; ctx.font = `bold ${Math.round(r * (String(label).length > 2 ? 0.85 : 1.1))}px sans-serif`;
  ctx.textAlign = 'center'; ctx.textBaseline = 'middle'; ctx.fillText(String(label), x, y + r * 0.05);
  ctx.restore();
}
/* markers: [{x,y,label}] (0..1).  crop: {cx, cy, aspect} → 해당 위치 주변만 잘라낸 미니 키맵 */
async function renderKeymap(bmp, markers, { maxDim = 2000, crop = null, outW = 640 } = {}) {
  let c, ctx, mapPt;
  if (crop) {
    const W = bmp.width, H = bmp.height;
    let cw = Math.max(W, H) * 0.4, ch = cw / crop.aspect;
    if (ch > H) { ch = H; cw = ch * crop.aspect; }
    if (cw > W) { cw = W; ch = cw / crop.aspect; }
    const sx = clamp(crop.cx * W - cw / 2, 0, W - cw), sy = clamp(crop.cy * H - ch / 2, 0, H - ch);
    const outH = Math.round(outW / crop.aspect);
    c = canvasOf(outW, outH); ctx = c.getContext('2d');
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, outW, outH);
    ctx.drawImage(bmp, sx, sy, cw, ch, 0, 0, outW, outH);
    mapPt = m => [(m.x * W - sx) * outW / cw, (m.y * H - sy) * outH / ch];
    ctx.strokeStyle = '#9aa4ae'; ctx.lineWidth = 2; ctx.strokeRect(1, 1, outW - 2, outH - 2);
  } else {
    const s = Math.min(1, maxDim / Math.max(bmp.width, bmp.height));
    c = canvasOf(Math.round(bmp.width * s), Math.round(bmp.height * s)); ctx = c.getContext('2d');
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
    ctx.drawImage(bmp, 0, 0, c.width, c.height);
    mapPt = m => [m.x * c.width, m.y * c.height];
  }
  const r = crop ? Math.max(14, c.width * 0.035) : Math.max(14, Math.max(c.width, c.height) * 0.016);
  for (const m of markers) {
    if (!inPlan(m)) continue;
    const [x, y] = mapPt(m); drawMarker(ctx, x, y, r, m.label);
  }
  return { dataURL: c.toDataURL('image/jpeg', 0.88), w: c.width, h: c.height };
}
async function renderNoMap(w, h2, text) {
  const c = canvasOf(w, h2), ctx = c.getContext('2d');
  ctx.fillStyle = '#f3f4f6'; ctx.fillRect(0, 0, w, h2);
  ctx.fillStyle = '#6b7280'; ctx.font = `${Math.round(h2 * 0.09)}px sans-serif`; ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
  ctx.fillText(text, w / 2, h2 / 2);
  return { dataURL: c.toDataURL('image/png'), w, h: h2 };
}

/* ==================================================================
   엑셀 양식 엔진
   양식 시트의 셀에 {{자리표시자}}를 넣어 두면 자동으로 채움.
   ================================================================== */
const TOKEN_RE = /\{\{\s*([^{}]+?)\s*\}\}/g;
const TOKEN_KEYS = {
  '제목': 'title', TITLE: 'title', '현장명': 'site', SITE: 'site', '작성자': 'author', AUTHOR: 'author',
  '작성일': 'rdate', REPORTDATE: 'rdate', '페이지': 'page', PAGE: 'page',
  '사진': 'photo', PHOTO: 'photo', '설명': 'desc', DESC: 'desc', '번호': 'no', NO: 'no',
  '일시': 'date', DATE: 'date', '위치': 'loc', LOC: 'loc', '좌표': 'gps', GPS: 'gps', '키맵': 'keymap', KEYMAP: 'keymap',
};
const SLOT_KINDS = new Set(['photo', 'desc', 'no', 'date', 'loc', 'gps', 'keymap']);
function classifyToken(raw) {
  const m = raw.trim().match(/^(.*?)\s*(\d*)$/); if (!m) return null;
  const base = m[1].trim(); const kind = TOKEN_KEYS[base] || TOKEN_KEYS[base.toUpperCase()];
  if (!kind) return null;
  const idx = m[2] ? parseInt(m[2], 10) : 0;
  if (kind === 'date' && !idx) return { kind: 'rdate', idx: 0 };
  return { kind, idx };
}
const BUILTIN_TEMPLATES = {
  six: { name: '기본 6장 (2×3)', slots: 6, cols: 2 },
  four: { name: '기본 4장 (2×2)', slots: 4, cols: 2 },
  fourmap: { name: '기본 4장 + 사진별 키맵', slots: 4, cols: 1 },
};
function currentTemplateInfo() {
  const t = Settings.get('template'), ct = Settings.get('customTemplate');
  if (t === 'custom' && ct) return { kind: 'custom', name: `사용자 양식: ${ct.name}`, slots: ct.slots, cols: ct.cols || 2 };
  const k = BUILTIN_TEMPLATES[t] ? t : 'six';
  return { kind: k, ...BUILTIN_TEMPLATES[k] };
}

const colLetter = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };

function buildBuiltinTemplate(ExcelJS, kind) {
  const wb = new ExcelJS.Workbook(); wb.creator = '현장 사진대지';
  const ws = wb.addWorksheet('양식', {
    views: [{ showGridLines: false }],
    pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 1, horizontalCentered: true,
      margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.2 } },
  });
  [1.5, 10.5, 10.5, 10.5, 10.5, 1.5, 10.5, 10.5, 10.5, 10.5, 1.5].forEach((w, i) => { ws.getColumn(i + 1).width = w; });
  const F = '맑은 고딕', thin = { style: 'thin', color: { argb: 'FF808080' } };
  const put = (c1, r1, c2, r2, value, { font, align, fill, border = true } = {}) => {
    if (c1 !== c2 || r1 !== r2) ws.mergeCells(r1, c1, r2, c2);
    ws.getCell(r1, c1).value = value;
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
      const cell = ws.getCell(r, c);
      cell.font = { name: F, size: 10, ...(font || {}) };
      cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true, ...(align || {}) };
      if (fill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fill } };
      if (border) {
        const b = {};
        if (r === r1) b.top = thin; if (r === r2) b.bottom = thin; if (c === c1) b.left = thin; if (c === c2) b.right = thin;
        cell.border = b;
      }
    }
  };
  ws.getRow(1).height = 36;
  put(2, 1, 10, 1, '{{제목}}', { font: { size: 20, bold: true }, align: { horizontal: 'center' }, border: false });
  for (let c = 2; c <= 10; c++) ws.getCell(1, c).border = { bottom: { style: 'medium', color: { argb: 'FF1F2A37' } } };
  ws.getRow(2).height = 20;
  put(2, 2, 5, 2, '현장명 : {{현장명}}', { border: false });
  put(7, 2, 10, 2, '작성일 : {{작성일}}    ( {{페이지}} )', { align: { horizontal: 'right' }, border: false });
  ws.getRow(3).height = 6;
  let r = 4;
  const HEAD = 'FFE8EEF4';
  if (kind === 'fourmap') {
    for (let n = 1; n <= 4; n++) {
      put(2, r, 3, r, `No. {{번호${n}}}`, { fill: HEAD, font: { bold: true } });
      put(4, r, 5, r, `{{일시${n}}}`, { fill: HEAD, font: { size: 9 }, align: { horizontal: 'right' } });
      put(7, r, 10, r, `위치 : {{위치${n}}}`, { fill: HEAD, font: { size: 8 } });
      put(2, r + 1, 5, r + 2, `{{사진${n}}}`, { align: { horizontal: 'center' } });
      put(7, r + 1, 10, r + 1, `{{키맵${n}}}`, { align: { horizontal: 'center' } });
      put(7, r + 2, 10, r + 2, `{{설명${n}}}`, { align: { vertical: 'top' } });
      ws.getRow(r).height = 18; ws.getRow(r + 1).height = 105; ws.getRow(r + 2).height = 50; ws.getRow(r + 3).height = 6;
      r += 4;
    }
  } else {
    const rows = kind === 'four' ? 2 : 3, photoH = kind === 'four' ? 235 : 150, descH = kind === 'four' ? 52 : 42;
    let n = 1;
    for (let k = 0; k < rows; k++) {
      for (const c0 of [2, 7]) {
        put(c0, r, c0 + 1, r, `No. {{번호${n}}}`, { fill: HEAD, font: { bold: true } });
        put(c0 + 2, r, c0 + 3, r, `{{일시${n}}}`, { fill: HEAD, font: { size: 9 }, align: { horizontal: 'right' } });
        put(c0, r + 1, c0 + 3, r + 1, `{{사진${n}}}`, { align: { horizontal: 'center' } });
        put(c0, r + 2, c0 + 3, r + 2, `{{설명${n}}}`, { align: { vertical: 'top' } });
        put(c0, r + 3, c0 + 3, r + 3, `위치 : {{위치${n}}}`, { font: { size: 8, color: { argb: 'FF595959' } } });
        n++;
      }
      ws.getRow(r).height = 18; ws.getRow(r + 1).height = photoH; ws.getRow(r + 2).height = descH; ws.getRow(r + 3).height = 16; ws.getRow(r + 4).height = 8;
      r += 5;
    }
  }
  ws.pageSetup.printArea = `A1:K${r - 1}`;
  return { wb, ws };
}

function addUsageSheet(wb) {
  const ws = wb.addWorksheet('사용법');
  ws.getColumn(1).width = 22; ws.getColumn(2).width = 70;
  const rows = [
    ['자리표시자', '설명'],
    ['{{사진1}} … {{사진N}}', '사진이 들어갈 자리. 이 셀(또는 병합영역) 크기에 맞춰 비율 유지로 삽입됩니다. N = 한 페이지 사진 수'],
    ['{{설명N}}', '음성/직접 입력한 사진설명'],
    ['{{번호N}}', '사진 번호 (전체 일련번호, 키맵 번호와 동일)'],
    ['{{일시N}}', '촬영 일시'],
    ['{{위치N}}', '평면도 이름 · GPS/수동 구분'],
    ['{{좌표N}}', 'GPS 위도, 경도'],
    ['{{키맵N}}', 'N번 사진 위치를 확대한 미니 키맵 이미지'],
    ['{{키맵}}', '페이지 전체 사진 위치를 표시한 평면도 이미지'],
    ['{{제목}} {{현장명}} {{작성자}} {{작성일}} {{페이지}}', '표지 정보 (페이지 = "1 / 3")'],
    ['', ''],
    ['규칙', '① 첫 번째 시트가 양식으로 사용됩니다 (이 사용법 시트는 무시됨).'],
    ['', '② 사진 수만큼 양식 시트가 복제되어 페이지가 만들어집니다.'],
    ['', '③ 사진/키맵 자리는 셀 병합으로 크기를 잡아 주세요. 인쇄 설정(A4, 여백, 한 페이지에 맞춤)도 양식 그대로 복사됩니다.'],
    ['', '④ 영문 자리표시자도 가능: {{PHOTO1}} {{DESC1}} {{NO1}} {{DATE1}} {{LOC1}} {{GPS1}} {{KEYMAP1}} {{TITLE}} {{SITE}} {{AUTHOR}} {{REPORTDATE}} {{PAGE}}'],
  ];
  rows.forEach((row, i) => {
    const r = ws.addRow(row); r.alignment = { wrapText: true, vertical: 'top' };
    if (i === 0) { r.font = { bold: true }; r.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8EEF4' } }; }
  });
}

function mergesOf(ws) {
  if (ws._merges) return Object.values(ws._merges).map(m => m.model);
  return ((ws.model && ws.model.merges) || []).map(s => {
    const [a, b] = s.split(':'); const A = ws.getCell(a), B = ws.getCell(b);
    return { top: A.row, left: A.col, bottom: B.row, right: B.col };
  });
}
function cellText(v) {
  if (v == null) return '';
  if (typeof v === 'string') return v;
  if (v.richText) return v.richText.map(t => t.text).join('');
  return '';
}
function parseTemplate(ws) {
  const merges = mergesOf(ws);
  const cells = []; let slots = 0; let pageKeymap = false; const photoCols = new Set();
  ws.eachRow({ includeEmpty: false }, row => {
    row.eachCell({ includeEmpty: false }, cell => {
      if (cell.isMerged && cell.master && cell.master.address !== cell.address) return;
      const text = cellText(cell.value); if (!text.includes('{{')) return;
      const m = merges.find(g => g.top === cell.row && g.left === cell.col);
      const box = m ? { r1: m.top, c1: m.left, r2: m.bottom, c2: m.right } : { r1: cell.row, c1: cell.col, r2: cell.row, c2: cell.col };
      let hit = false;
      text.replace(TOKEN_RE, (_, raw) => {
        const t = classifyToken(raw); if (!t) return '';
        hit = true;
        if (SLOT_KINDS.has(t.kind) && t.idx) slots = Math.max(slots, t.idx);
        if (t.kind === 'keymap' && !t.idx) pageKeymap = true;
        if (t.kind === 'photo') photoCols.add(box.c1);
        return '';
      });
      if (hit) cells.push({ addr: cell.address, text, box });
    });
  });
  return { cells, slots, pageKeymap, cols: Math.max(1, Math.min(3, photoCols.size || 1)) };
}

function cloneSheet(wb, src, name) {
  const J = o => JSON.parse(JSON.stringify(o || {}));
  const ws = wb.addWorksheet(name, {
    properties: J(src.properties), pageSetup: J(src.pageSetup), headerFooter: J(src.headerFooter),
    views: JSON.parse(JSON.stringify(src.views || [])),
  });
  const nCols = Math.max(src.columnCount || 0, (src.columns || []).length);
  for (let c = 1; c <= nCols; c++) {
    const sc = src.getColumn(c), dc = ws.getColumn(c);
    if (sc.width != null) dc.width = sc.width;
    if (sc.hidden) dc.hidden = true;
  }
  for (const m of mergesOf(src)) ws.mergeCells(m.top, m.left, m.bottom, m.right);
  src.eachRow({ includeEmpty: true }, (row, r) => {
    const nr = ws.getRow(r);
    if (row.height != null) nr.height = row.height;
    if (row.hidden) nr.hidden = true;
    row.eachCell({ includeEmpty: true }, (cell, c) => {
      const nc = nr.getCell(c);
      if (cell.style) nc.style = JSON.parse(JSON.stringify(cell.style));
      const isMaster = !cell.isMerged || (cell.master && cell.master.address === cell.address);
      if (isMaster) {
        let v = cell.value;
        if (v && typeof v === 'object' && v.sharedFormula) v = v.result != null ? v.result : null;
        nc.value = v;
      }
    });
  });
  for (const img of (src.getImages ? src.getImages() : [])) {
    try {
      const rg = img.range, A = a => a && { nativeCol: a.nativeCol, nativeColOff: a.nativeColOff, nativeRow: a.nativeRow, nativeRowOff: a.nativeRowOff };
      ws.addImage(img.imageId, { tl: A(rg.tl), br: A(rg.br), ext: rg.ext, editAs: rg.editAs });
    } catch (e) { console.warn('양식 이미지 복사 실패', e); }
  }
  return ws;
}

/* 열 너비(문자 단위) → 픽셀. 한국어 Excel 기본 글꼴(맑은 고딕 11)의 최대 숫자 폭(MDW)은 8px. */
const MDW = 8;
const colPx = (ws, c) => { const w = ws.getColumn(c).width; return Math.trunc(((256 * (w == null ? 9.140625 : w) + Math.trunc(128 / MDW)) / 256) * MDW); };
const rowPx = (ws, r) => { const ht = ws.getRow(r).height; return Math.round((ht == null ? 15 : ht) * 96 / 72); };
function boxPx(ws, b) {
  let w = 0, hh = 0;
  for (let c = b.c1; c <= b.c2; c++) w += colPx(ws, c);
  for (let r = b.r1; r <= b.r2; r++) hh += rowPx(ws, r);
  return { w, h: hh };
}
function placeImage(ws, imageId, b, imgW, imgH, pad2 = 4) {
  const { w: bw, h: bh } = boxPx(ws, b);
  const s = Math.min((bw - 2 * pad2) / imgW, (bh - 2 * pad2) / imgH);
  const w = Math.max(1, Math.floor(imgW * s)), hh = Math.max(1, Math.floor(imgH * s));
  let ox = (bw - w) / 2, oy = (bh - hh) / 2, c = b.c1, r = b.r1;
  while (c < b.c2 && ox >= colPx(ws, c)) { ox -= colPx(ws, c); c++; }
  while (r < b.r2 && oy >= rowPx(ws, r)) { oy -= rowPx(ws, r); r++; }
  ws.addImage(imageId, {
    tl: { nativeCol: c - 1, nativeColOff: Math.round(ox * 9525), nativeRow: r - 1, nativeRowOff: Math.round(oy * 9525) },
    ext: { width: w, height: hh }, editAs: 'oneCell',
  });
}
const safeSheetName = (s, used) => {
  let base = String(s).replace(/[\\/?*[\]:]/g, ' ').slice(0, 31).trim() || 'Sheet', n = base, i = 2;
  while (used.has(n)) n = (base.slice(0, 27) + ' (' + i++ + ')');
  used.add(n); return n;
};

async function loadTemplateWorkbook(ExcelJS) {
  const info = currentTemplateInfo();
  if (info.kind === 'custom') {
    const ct = Settings.get('customTemplate');
    const wb = new ExcelJS.Workbook(); await wb.xlsx.load(ct.buf);
    try { wb.definedNames.model = []; } catch { /* noop */ }
    return { wb, tpl: wb.worksheets[0] };
  }
  const { wb, ws } = buildBuiltinTemplate(ExcelJS, info.kind);
  return { wb, tpl: ws };
}

async function exportProject(project, onProgress = () => {}) {
  const ExcelJS = await ensureExcelJS();
  const all = await projectPhotos(project.id);
  const photos = all.filter(p => p.included !== false);
  const plans = await DB.all('plans'); const plansById = Object.fromEntries(plans.map(p => [p.id, p]));
  const { wb, tpl } = await loadTemplateWorkbook(ExcelJS);
  if (!tpl) throw new Error('양식 시트를 찾을 수 없습니다');
  const info = parseTemplate(tpl);
  const per = info.slots || 1;
  const pages = Math.max(1, Math.ceil(photos.length / per));
  const originals = wb.worksheets.slice();
  const used = new Set(originals.map(s => s.name));
  const maxDim = Settings.get('excelPhotoMax') || 1280;
  const bmpCache = {};
  const planBmp = async id => { if (!bmpCache[id]) bmpCache[id] = await decodeImage(plansById[id].blob); return bmpCache[id]; };
  const numbered = photos.map((p, i) => ({ p, no: i + 1 }));
  const glob = { title: project.title || '사 진 대 지', site: project.name || '', author: project.author || '', rdate: project.reportDate || today() };

  for (let pg = 0; pg < pages; pg++) {
    onProgress(`페이지 ${pg + 1}/${pages} 작성 중…`);
    const ws = cloneSheet(wb, tpl, safeSheetName(`사진대지 ${pg + 1}`, used));
    const items = numbered.slice(pg * per, pg * per + per);
    const imgReqs = [];
    for (const ph of info.cells) {
      let req = null;
      const out = ph.text.replace(TOKEN_RE, (m, raw) => {
        const t = classifyToken(raw); if (!t) return m;
        if (t.kind === 'page') return `${pg + 1} / ${pages}`;
        if (glob[t.kind] != null && !SLOT_KINDS.has(t.kind)) return glob[t.kind];
        if (t.kind === 'keymap' && !t.idx) { req = { type: 'pagemap' }; return ''; }
        const it = items[t.idx - 1]; if (!it) return '';
        const p = it.p;
        switch (t.kind) {
          case 'photo': req = { type: 'photo', it }; return '';
          case 'keymap': req = { type: 'minimap', it }; return '';
          case 'no': return String(it.no);
          case 'date': return fmtDT(p.createdAt);
          case 'desc': return p.desc || '';
          case 'loc': return locText(p, plansById);
          case 'gps': return p.lat != null ? `${p.lat.toFixed(6)}, ${p.lon.toFixed(6)} (±${Math.round(p.acc)}m)` : '';
          default: return '';
        }
      });
      const cell = ws.getCell(ph.addr);
      cell.value = out.trim() === '' ? null : out;
      if (req) imgReqs.push({ ...req, box: ph.box });
    }
    for (const rq of imgReqs) {
      const { w: bw, h: bh } = boxPx(ws, rq.box);
      let img = null;
      if (rq.type === 'photo') {
        const rs = await resizeBlob(rq.it.p.blob, maxDim, 0.82);
        img = { dataURL: await blobToDataURL(rs.blob), w: rs.w, h: rs.h };
      } else if (rq.type === 'minimap') {
        const p = rq.it.p;
        if (p.mapX != null && plansById[p.planId]) {
          img = await renderKeymap(await planBmp(p.planId), [{ x: p.mapX, y: p.mapY, label: rq.it.no }],
            { crop: { cx: p.mapX, cy: p.mapY, aspect: Math.max(0.3, bw / Math.max(1, bh)) }, outW: 700 });
        } else img = await renderNoMap(600, Math.round(600 * bh / Math.max(1, bw)), '위치 미지정');
      } else if (rq.type === 'pagemap') {
        const withPos = items.filter(it => it.p.mapX != null && plansById[it.p.planId]);
        if (withPos.length) {
          const pid = withPos[0].p.planId;
          img = await renderKeymap(await planBmp(pid), withPos.filter(it => it.p.planId === pid).map(it => ({ x: it.p.mapX, y: it.p.mapY, label: it.no })), { maxDim: 1600 });
        }
      }
      if (!img) continue;
      const ext = img.dataURL.startsWith('data:image/png') ? 'png' : 'jpeg';
      const id = wb.addImage({ base64: img.dataURL, extension: ext });
      placeImage(ws, id, rq.box, img.w, img.h);
    }
  }

  // Key Map 시트 (평면도별)
  const byPlan = {};
  for (const it of numbered) if (it.p.mapX != null && plansById[it.p.planId]) (byPlan[it.p.planId] = byPlan[it.p.planId] || []).push(it);
  for (const [pid, its] of Object.entries(byPlan)) {
    onProgress(`키맵 작성 중… (${plansById[pid].name})`);
    const plan = plansById[pid];
    const ks = wb.addWorksheet(safeSheetName(`Key Map ${plan.name}`, used), {
      views: [{ showGridLines: false }],
      pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 1, horizontalCentered: true,
        margins: { left: 0.4, right: 0.4, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 } },
    });
    ks.getColumn(1).width = 1.5; for (let c = 2; c <= 13; c++) ks.getColumn(c).width = 11; ks.getColumn(14).width = 1.5;
    ks.mergeCells(1, 2, 1, 13); ks.getRow(1).height = 30;
    Object.assign(ks.getCell(1, 2), { value: `KEY MAP  —  ${plan.name}`, font: { name: '맑은 고딕', size: 16, bold: true }, alignment: { vertical: 'middle' } });
    ks.mergeCells(2, 2, 2, 13); ks.getRow(2).height = 18;
    Object.assign(ks.getCell(2, 2), { value: `현장명 : ${glob.site}     작성일 : ${glob.rdate}     (● 번호 = 사진대지 사진 No.)`, font: { name: '맑은 고딕', size: 10 } });
    ks.mergeCells(3, 2, 3, 13); ks.getRow(3).height = 400;
    const thin = { style: 'thin', color: { argb: 'FF808080' } };
    for (let c = 2; c <= 13; c++) ks.getCell(3, c).border = { top: thin, bottom: thin, ...(c === 2 ? { left: thin } : {}), ...(c === 13 ? { right: thin } : {}) };
    const km = await renderKeymap(await planBmp(pid), its.map(it => ({ x: it.p.mapX, y: it.p.mapY, label: it.no })), { maxDim: 2400 });
    placeImage(ks, wb.addImage({ base64: km.dataURL, extension: 'jpeg' }), { r1: 3, c1: 2, r2: 3, c2: 13 }, km.w, km.h);
    ks.pageSetup.printArea = 'A1:N3';
  }

  // 사진목록 시트
  const ls = wb.addWorksheet(safeSheetName('사진목록', used), {
    views: [{ state: 'frozen', ySplit: 1 }],
    pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });
  ls.columns = [
    { header: 'No', key: 'no', width: 6 }, { header: '페이지', key: 'page', width: 7 }, { header: '사진설명', key: 'desc', width: 50 },
    { header: '촬영일시', key: 'dt', width: 17 }, { header: '평면도', key: 'plan', width: 16 }, { header: '위치구분', key: 'src', width: 10 },
    { header: '위도', key: 'lat', width: 12 }, { header: '경도', key: 'lon', width: 12 }, { header: 'GPS 정확도(m)', key: 'acc', width: 13 },
  ];
  for (const it of numbered) {
    const p = it.p;
    ls.addRow({
      no: it.no, page: Math.floor((it.no - 1) / per) + 1, desc: p.desc || '', dt: fmtDT(p.createdAt),
      plan: p.planId && plansById[p.planId] && p.mapX != null ? plansById[p.planId].name : '',
      src: p.mapX == null ? '미지정' : p.mapSrc === 'manual' ? '수동' : 'GPS',
      lat: p.lat != null ? +p.lat.toFixed(7) : null, lon: p.lon != null ? +p.lon.toFixed(7) : null, acc: p.acc != null ? Math.round(p.acc) : null,
    });
  }
  ls.getRow(1).font = { bold: true }; ls.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8EEF4' } };
  ls.getColumn('desc').alignment = { wrapText: true, vertical: 'top' };
  ls.autoFilter = { from: 'A1', to: 'I1' };

  for (const s of originals) wb.removeWorksheet(s.id);
  wb.views = [{ x: 0, y: 0, width: 12000, height: 20000, firstSheet: 0, activeTab: 0, visibility: 'visible' }];
  onProgress('파일 저장 중…');
  const buf = await wb.xlsx.writeBuffer();
  for (const b of Object.values(bmpCache)) b.close && b.close();
  return new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

function downloadBlob(blob, name) {
  const a = h('a', { href: URL.createObjectURL(blob), download: name });
  document.body.append(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 30000);
}

/* ------------------------------------------------------------------ 공통 UI */
function openModal({ title, body, actions = [], cls = '' }) {
  return new Promise(resolve => {
    let closed = false;
    const close = v => { if (closed) return; closed = true; wrap.remove(); resolve(v); };
    const wrap = h('div', { class: 'modal-wrap', onclick: e => { if (e.target === wrap) close(null); } },
      h('div', { class: 'modal ' + cls },
        h('div', { class: 'modal-h' }, h('b', {}, title), h('button', { class: 'x', onclick: () => close(null), 'aria-label': '닫기' }, '✕')),
        h('div', { class: 'modal-b' }, body),
        actions.length ? h('div', { class: 'modal-f' }, actions.map(a => h('button', { class: 'btn ' + (a.cls || ''), onclick: () => a.onClick ? a.onClick(close) : close(a.value) }, a.label))) : null));
    document.body.append(wrap);
  });
}
const confirmDialog = (msg, okLabel = '확인', danger = false) => openModal({
  title: '확인', body: h('p', {}, msg),
  actions: [{ label: '취소', value: false }, { label: okLabel, cls: danger ? 'danger' : 'primary', value: true }],
});
async function formDialog(title, fields, okLabel = '저장') {
  const inputs = {};
  const body = h('div', { class: 'form' }, fields.map(f => h('label', {}, h('span', {}, f.label),
    inputs[f.name] = h('input', { type: f.type || 'text', value: f.value ?? '', placeholder: f.placeholder || '', step: f.step || null, inputMode: f.inputMode || null }))));
  setTimeout(() => { const first = inputs[fields[0].name]; first && first.focus(); }, 50);
  return openModal({
    title, body, actions: [{ label: '취소', value: null }, {
      label: okLabel, cls: 'primary', onClick: close => close(Object.fromEntries(Object.entries(inputs).map(([k, el]) => [k, el.value.trim()]))),
    }],
  });
}
function busy(msg) {
  const t = h('div', { class: 'busy-t' }, msg);
  const el = h('div', { class: 'busy' }, h('div', { class: 'spin' }), t);
  document.body.append(el);
  return { set: m => { t.textContent = m; }, close: () => el.remove() };
}
function topbar(title, back, ...right) {
  return h('header', { class: 'top' },
    back ? h('button', { class: 'ib', onclick: () => go(back), 'aria-label': '뒤로' }, '←') : h('span', { class: 'logo' }, '📋'),
    h('div', { class: 'tt' }, title), h('div', { class: 'tr' }, right));
}
function screen(...kids) { const app = $('#app'); app.replaceChildren(...kids.flat()); }
function filePick(accept, multiple = false, capture = null) {
  return new Promise(res => {
    const inp = h('input', { type: 'file', accept, multiple, style: { display: 'none' } });
    if (capture) inp.setAttribute('capture', capture);
    inp.onchange = () => { res([...inp.files]); inp.remove(); };
    document.body.append(inp); inp.click();
  });
}
function menu(anchor, items) {
  const wrap = h('div', { class: 'menu-wrap', onclick: () => wrap.remove() },
    h('div', { class: 'menu', style: { top: (anchor.getBoundingClientRect().bottom + 4) + 'px' } },
      items.map(it => h('button', { class: it.danger ? 'danger' : '', onclick: () => { wrap.remove(); it.onClick(); } }, it.label))));
  document.body.append(wrap);
}

/* 평면도 뷰어 (확대/축소·탭 지정·마커) */
function planViewer(plan, { onTap, height = '55vh' } = {}) {
  let zoom = 1;
  const img = h('img', { src: objURL(plan.blob), draggable: false, alt: plan.name });
  const layer = h('div', { class: 'pv-layer' });
  const inner = h('div', { class: 'pv-inner' }, img, layer);
  const scroller = h('div', { class: 'pv-scroll', style: { height } }, inner);
  const setZoom = (z, fx = 0.5, fy = 0.5) => {
    const ax = (scroller.scrollLeft + scroller.clientWidth * fx) / inner.offsetWidth;
    const ay = (scroller.scrollTop + scroller.clientHeight * fy) / Math.max(1, inner.offsetHeight);
    zoom = clamp(z, 1, 8); inner.style.width = (zoom * 100) + '%';
    scroller.scrollLeft = ax * inner.offsetWidth - scroller.clientWidth * fx;
    scroller.scrollTop = ay * inner.offsetHeight - scroller.clientHeight * fy;
  };
  let pinch = null, moved = false;
  scroller.addEventListener('touchstart', e => {
    moved = false;
    if (e.touches.length === 2) { const [a, b] = e.touches; pinch = { d: Math.hypot(a.clientX - b.clientX, a.clientY - b.clientY), z: zoom }; }
  }, { passive: true });
  scroller.addEventListener('touchmove', e => {
    moved = true;
    if (pinch && e.touches.length === 2) {
      e.preventDefault(); const [a, b] = e.touches; const r = scroller.getBoundingClientRect();
      const d = Math.hypot(a.clientX - b.clientX, a.clientY - b.clientY);
      setZoom(pinch.z * d / pinch.d, ((a.clientX + b.clientX) / 2 - r.left) / r.width, ((a.clientY + b.clientY) / 2 - r.top) / r.height);
    }
  }, { passive: false });
  scroller.addEventListener('touchend', e => { if (e.touches.length < 2) pinch = null; });
  inner.addEventListener('click', e => {
    if (!onTap) return;
    const r = img.getBoundingClientRect(); const x = (e.clientX - r.left) / r.width, y = (e.clientY - r.top) / r.height;
    if (x < 0 || x > 1 || y < 0 || y > 1) return; onTap({ x, y });
  });
  const el = h('div', { class: 'pv' }, scroller,
    h('div', { class: 'pv-ctrl' },
      h('button', { onclick: () => setZoom(zoom * 1.6), 'aria-label': '확대' }, '＋'),
      h('button', { onclick: () => setZoom(zoom / 1.6), 'aria-label': '축소' }, '－')));
  return {
    el,
    setMarkers(ms) {
      layer.replaceChildren(...ms.filter(m => m && m.x != null).map(m => h('div', {
        class: 'pv-mk ' + (m.cls || '') + (inPlan(m) ? '' : ' out'),
        style: { left: (clamp(m.x, 0, 1) * 100) + '%', top: (clamp(m.y, 0, 1) * 100) + '%' },
      }, m.label != null ? String(m.label) : '')));
    },
    center(x, y, z = 2.5) {
      setZoom(z);
      requestAnimationFrame(() => {
        scroller.scrollLeft = x * inner.offsetWidth - scroller.clientWidth / 2;
        scroller.scrollTop = y * inner.offsetHeight - scroller.clientHeight / 2;
      });
    },
  };
}

/* 위치 보정 모달: GPS 자동 위치 확인 + 탭으로 수동 보정 */
async function openLocationPicker(photo) {
  const plans = (await DB.all('plans')).sort((a, b) => a.createdAt - b.createdAt);
  if (!plans.length) {
    const goPlans = await confirmDialog('등록된 평면도가 없습니다. 평면도를 먼저 등록할까요?', '평면도 등록');
    if (goPlans) go('#/plans'); return false;
  }
  let planId = photo.planId && plans.find(p => p.id === photo.planId) ? photo.planId : (Settings.get('activePlanId') || plans[0].id);
  let pos = photo.mapX != null && photo.planId === planId ? { x: photo.mapX, y: photo.mapY, src: photo.mapSrc } : null;
  const holder = h('div');
  const info = h('div', { class: 'hint' });
  const gpsCandidate = () => {
    if (photo.lat == null) return null;
    const tf = planTransform(plans.find(p => p.id === planId)); return tf ? tf(photo.lat, photo.lon) : null;
  };
  let pv;
  const draw = () => {
    const g = gpsCandidate();
    const ms = [];
    if (g && !(pos && pos.src === 'gps')) ms.push({ ...g, cls: 'gps', label: 'G' });
    if (pos) ms.push({ ...pos, cls: pos.src === 'manual' ? 'manual' : '', label: '●' });
    pv.setMarkers(ms);
    info.textContent = pos
      ? (pos.src === 'manual' ? '수동으로 지정한 위치입니다.' : 'GPS로 자동 지정된 위치입니다.') + (inPlan(pos) ? '' : ' (평면도 범위 밖)') + ' 평면도를 탭하면 위치를 바꿉니다.'
      : (photo.lat == null ? '이 사진에는 GPS 정보가 없습니다. ' : g ? '' : '이 평면도는 GPS 보정이 안 되어 있습니다. ') + '평면도를 탭해 위치를 지정하세요.';
  };
  const mount = () => {
    const plan = plans.find(p => p.id === planId);
    pv = planViewer(plan, { onTap: ({ x, y }) => { pos = { x, y, src: 'manual' }; draw(); }, height: '58vh' });
    holder.replaceChildren(pv.el); draw();
    if (pos && inPlan(pos)) setTimeout(() => pv.center(pos.x, pos.y, 2), 60);
  };
  const sel = h('select', { onchange: () => {
    planId = sel.value; pos = photo.mapX != null && photo.planId === planId ? { x: photo.mapX, y: photo.mapY, src: photo.mapSrc } : null; mount();
  } }, plans.map(p => h('option', { value: p.id, selected: p.id === planId }, p.name)));
  const body = h('div', {}, h('div', { class: 'row' }, h('span', {}, '평면도'), sel), holder, info);
  setTimeout(mount, 0);
  const res = await openModal({
    title: '위치 확인 / 보정', body, cls: 'wide',
    actions: [
      { label: 'GPS 위치로', onClick: () => { const g = gpsCandidate(); if (!g) return toast('사용할 수 있는 GPS 위치가 없습니다'); pos = { ...g, src: 'gps' }; draw(); } },
      { label: '위치 삭제', cls: 'danger', onClick: close => close('clear') },
      { label: '저장', cls: 'primary', onClick: close => close('save') },
    ],
  });
  if (res === 'clear') { photo.mapX = photo.mapY = photo.mapSrc = null; photo.planId = planId; }
  else if (res === 'save') {
    photo.planId = planId;
    if (pos) { photo.mapX = pos.x; photo.mapY = pos.y; photo.mapSrc = pos.src || 'manual'; }
  } else return false;
  await DB.put('photos', photo); return true;
}

/* ------------------------------------------------------------------ 라우터 */
const App = { cleanup: [] };
async function route() {
  for (const f of App.cleanup.splice(0)) { try { f(); } catch (e) { console.warn(e); } }
  revokeAll();
  document.body.classList.remove('dark');
  const [, name, id] = (location.hash || '#/').slice(1).split('/');
  try {
    if (name === 'p' && id) await viewProject(id);
    else if (name === 'cam' && id) await viewCamera(id);
    else if (name === 'plans') await viewPlans();
    else if (name === 'plan' && id) await viewPlan(id);
    else if (name === 'settings') await viewSettings();
    else await viewHome();
  } catch (e) {
    console.error(e);
    screen(topbar('오류', '#/'), h('main', {}, h('p', { class: 'err' }, String(e.message || e))));
  }
}
function go(hash) { if (location.hash === hash) route(); else location.hash = hash; }
async function rerender() { const y = window.scrollY; await route(); window.scrollTo(0, y); }

/* ------------------------------------------------------------------ 홈 */
async function newProjectDialog() {
  const v = await formDialog('새 사진대지', [
    { name: 'name', label: '현장명', placeholder: '예) ○○아파트 신축공사' },
    { name: 'title', label: '제목', value: '사 진 대 지' },
    { name: 'author', label: '작성자', placeholder: '선택 입력' },
    { name: 'reportDate', label: '작성일', type: 'date', value: today() },
  ], '만들고 촬영 시작');
  if (!v) return;
  const p = { id: uid(), name: v.name || '현장', title: v.title || '사 진 대 지', author: v.author, reportDate: v.reportDate || today(), createdAt: Date.now(), updatedAt: Date.now() };
  await DB.put('projects', p); go('#/cam/' + p.id);
}
async function viewHome() {
  const projects = (await DB.all('projects')).sort((a, b) => b.updatedAt - a.updatedAt);
  const list = h('div', { class: 'list' });
  for (const p of projects) {
    const cnt = await DB.count('photos', 'projectId', p.id);
    list.append(h('div', { class: 'card proj', onclick: () => go('#/p/' + p.id) },
      h('div', { class: 'grow' }, h('div', { class: 't' }, p.name), h('div', { class: 's' }, `${p.title} · ${p.reportDate} · 사진 ${cnt}장`)),
      h('button', { class: 'btn cam-btn', onclick: e => { e.stopPropagation(); go('#/cam/' + p.id); } }, '📷 촬영')));
  }
  const tpl = currentTemplateInfo(); const plans = await DB.all('plans');
  screen(
    topbar('현장 사진대지', null,
      h('button', { class: 'ib', onclick: () => go('#/plans'), title: '평면도' }, '🗺'),
      h('button', { class: 'ib', onclick: () => go('#/settings'), title: '설정' }, '⚙')),
    h('main', {},
      h('button', { class: 'btn primary big', onclick: newProjectDialog }, '＋ 새 사진대지 만들기'),
      h('div', { class: 'chips' },
        h('button', { class: 'chip', onclick: () => go('#/settings') }, '양식: ' + tpl.name),
        h('button', { class: 'chip', onclick: () => go('#/plans') }, '평면도 ' + plans.length + '개')),
      projects.length ? list : h('div', { class: 'empty' },
        h('p', {}, '아직 사진대지가 없습니다.'),
        h('ol', {}, h('li', {}, '🗺 평면도를 등록하고 GPS 기준점 2개를 보정합니다 (선택).'),
          h('li', {}, '＋ 새 사진대지를 만들고 촬영합니다.'),
          h('li', {}, '촬영 직후 10초간 사진 설명을 말하면 자동 입력됩니다.'),
          h('li', {}, '초안에서 제외/수정 후 📊 엑셀로 내보냅니다.'))),
      h('p', { class: 'ver' }, `v${APP_VERSION} · 데이터는 이 기기에만 저장됩니다`)));
}

/* ------------------------------------------------------------------ 카메라 */
async function viewCamera(pid) {
  const project = await DB.get('projects', pid); if (!project) return go('#/');
  document.body.classList.add('dark');
  const plans = (await DB.all('plans')).sort((a, b) => a.createdAt - b.createdAt);
  let activePlanId = Settings.get('activePlanId');
  if (activePlanId && !plans.find(p => p.id === activePlanId)) activePlanId = null;
  if (!activePlanId && plans[0]) { activePlanId = plans[0].id; Settings.set('activePlanId', activePlanId); }
  let count = (await projectPhotos(pid)).filter(p => p.included !== false).length;

  const video = h('video', { playsInline: true, autoplay: true, muted: true });
  const flashEl = h('div', { class: 'flash' });
  const msgEl = h('div', { class: 'cam-msg' });
  const gpsChip = h('span', { class: 'chip gps' }, '📍 GPS…');
  const planSel = h('select', { class: 'chip', onchange: () => { activePlanId = planSel.value || null; Settings.set('activePlanId', activePlanId); } },
    h('option', { value: '' }, '평면도 없음'), plans.map(p => h('option', { value: p.id, selected: p.id === activePlanId }, '🗺 ' + p.name)));
  const torchBtn = h('button', { class: 'ib cam-ib', style: { display: 'none' } }, '🔦');
  const zoomIn = h('input', { type: 'range', class: 'zoom', style: { display: 'none' } });
  const countBadge = h('span', { class: 'badge' }, count);
  const lastThumb = h('img', { alt: '' });
  const langBtn = h('button', { class: 'ib cam-ib lang' }, langLabel(Settings.get('lang')));
  const shutter = h('button', { class: 'shutter', 'aria-label': '촬영' });

  // 촬영 후 시트
  const sThumb = h('img', { class: 's-thumb', alt: '' });
  const sStatus = h('div', { class: 's-status' });
  const sBar = h('div', { class: 's-bar' }, h('i'));
  const sText = h('textarea', { class: 's-text', rows: 2, placeholder: '사진 설명' });
  const sLoc = h('div', { class: 's-loc' });
  const sheet = h('div', { class: 'sheet hidden' },
    h('div', { class: 's-top' }, sThumb, h('div', { class: 'grow' }, sStatus, sBar, sText, sLoc)),
    h('div', { class: 's-btns' },
      h('button', { class: 'btn', onclick: () => current && startRec(current) }, '🎤 다시 녹음'),
      h('button', { class: 'btn', onclick: async () => { if (!current) return; await openLocationPicker(current); showLoc(current); } }, '📍 위치'),
      h('button', { class: 'btn', onclick: async () => { if (!current) return; recCtl && recCtl.cancel(); current.included = false; await DB.put('photos', current); count--; countBadge.textContent = count; hideSheet(); toast('이 사진은 사진대지에서 제외됩니다'); } }, '🚫 제외'),
      h('button', { class: 'btn primary', onclick: () => { recCtl && recCtl.stop(); hideSheet(); } }, '✓ 완료')));

  let current = null, recCtl = null, stream = null, track = null, busyShot = false, wakeLock = null, plansById = Object.fromEntries(plans.map(p => [p.id, p]));
  const hideSheet = () => sheet.classList.add('hidden');
  const showLoc = p => { sLoc.textContent = '📍 ' + locText(p, plansById); };
  sText.addEventListener('input', debounce(async () => { if (current) { current.desc = sText.value; await DB.put('photos', current); } }, 400));
  sText.addEventListener('focus', () => { if (recCtl && recCtl.active) recCtl.stop(); });

  function startRec(photo) {
    if (!Speech.supported) { sStatus.textContent = '이 브라우저는 음성인식을 지원하지 않습니다. 직접 입력하세요.'; return; }
    if (recCtl && recCtl.active) recCtl.cancel();
    const secs = Settings.get('recSeconds');
    sheet.classList.add('rec'); sStatus.textContent = `🎤 사진 설명을 말씀하세요 (${langLabel(Settings.get('lang'))})`;
    const prev = photo.desc;
    const ctl = Speech.record({
      lang: Settings.get('lang'), seconds: secs,
      onUpdate: t => { if (current === photo) sText.value = t; },
      onTick: left => { if (current === photo) { sBar.firstChild.style.width = (left / secs * 100) + '%'; sStatus.textContent = `🎤 녹음 중… ${Math.ceil(left)}초`; } },
      onError: err => { if (current === photo) sStatus.textContent = '⚠ ' + (SPEECH_ERR[err] || err); },
    });
    recCtl = ctl;
    ctl.promise.then(async text => {
      if (text === null) return; // 취소됨
      if (text) { photo.desc = text; await DB.put('photos', photo); }
      if (current === photo) {
        sheet.classList.remove('rec'); sBar.firstChild.style.width = '0';
        sText.value = photo.desc || '';
        if (!sStatus.textContent.startsWith('⚠')) sStatus.textContent = text ? '✓ 설명이 입력되었습니다' : (prev ? '인식된 내용이 없어 기존 설명을 유지합니다' : '인식된 내용이 없습니다. 다시 녹음하거나 직접 입력하세요.');
      }
    });
  }

  async function afterCapture(photo) {
    current = photo; count++; countBadge.textContent = count;
    lastThumb.src = objURL(photo.thumb); sThumb.src = lastThumb.src;
    sText.value = ''; showLoc(photo); sheet.classList.remove('hidden');
    if (Settings.get('autoRecord')) startRec(photo);
    else { sStatus.textContent = '🎤 다시 녹음 버튼으로 설명을 녹음하세요'; sheet.classList.remove('rec'); }
  }

  async function shoot() {
    if (busyShot) return;
    if (!video.videoWidth) return toast('카메라 준비 중입니다');
    busyShot = true;
    try {
      if (recCtl && recCtl.active) recCtl.stop();
      flashEl.classList.remove('on'); void flashEl.offsetWidth; flashEl.classList.add('on');
      if (navigator.vibrate) navigator.vibrate(30);
      const c = canvasOf(video.videoWidth, video.videoHeight);
      c.getContext('2d').drawImage(video, 0, 0, c.width, c.height);
      const blob = await canvasBlob(c, 'image/jpeg', 0.92);
      const photo = await createPhoto(pid, blob, { geo: Geo.fresh(30000), planId: activePlanId });
      await afterCapture(photo);
    } catch (e) { console.error(e); toast('촬영 실패: ' + e.message); }
    finally { busyShot = false; }
  }
  async function fallbackShoot() {
    const [f] = await filePick('image/*', false, 'environment');
    if (!f) return;
    const photo = await createPhoto(pid, f, { geo: Geo.fresh(60000), planId: activePlanId });
    await afterCapture(photo);
  }

  async function startCamera() {
    msgEl.textContent = '';
    try {
      stream = await navigator.mediaDevices.getUserMedia({ audio: false, video: { facingMode: { ideal: 'environment' }, width: { ideal: 4096 }, height: { ideal: 3072 } } });
      video.srcObject = stream; track = stream.getVideoTracks()[0];
      const caps = track.getCapabilities ? track.getCapabilities() : {};
      if (caps.torch) {
        let on = false; torchBtn.style.display = '';
        torchBtn.onclick = async () => { on = !on; try { await track.applyConstraints({ advanced: [{ torch: on }] }); torchBtn.classList.toggle('on', on); } catch { toast('플래시를 켤 수 없습니다'); } };
      }
      if (caps.zoom && caps.zoom.max > caps.zoom.min) {
        Object.assign(zoomIn, { min: caps.zoom.min, max: Math.min(caps.zoom.max, 10), step: caps.zoom.step || 0.1, value: caps.zoom.min });
        zoomIn.style.display = '';
        zoomIn.oninput = () => track.applyConstraints({ advanced: [{ zoom: +zoomIn.value }] }).catch(() => {});
      }
    } catch (e) {
      console.warn(e);
      msgEl.replaceChildren(h('p', {}, '카메라를 열 수 없습니다. (' + (e.name || e.message) + ')'), h('p', {}, '카메라 권한을 허용했는지, HTTPS 주소인지 확인하세요.'),
        h('button', { class: 'btn primary', onclick: fallbackShoot }, '기본 카메라 앱으로 촬영'));
    }
  }
  const stopCamera = () => { if (stream) stream.getTracks().forEach(t => t.stop()); stream = null; };
  const onVis = () => { if (document.visibilityState === 'visible') { if (!stream || track.readyState === 'ended') startCamera(); reqWake(); } };
  const reqWake = async () => { try { wakeLock = await navigator.wakeLock.request('screen'); } catch { /* 미지원 */ } };

  const updateGps = (g, err) => {
    if (err && !g) { gpsChip.textContent = '📍 GPS 없음'; gpsChip.className = 'chip gps bad'; return; }
    if (!g) return;
    const acc = Math.round(g.acc);
    gpsChip.textContent = `📍 ±${acc}m`;
    gpsChip.className = 'chip gps ' + (acc <= 15 ? 'good' : acc <= 40 ? 'mid' : 'bad');
  };
  const releaseGeo = Geo.acquire(updateGps); updateGps(Geo.fresh(60000));
  shutter.onclick = shoot;
  langBtn.onclick = () => {
    const nl = Settings.get('lang') === 'ko-KR' ? 'en-US' : 'ko-KR'; Settings.set('lang', nl); langBtn.textContent = langLabel(nl);
    toast(nl === 'ko-KR' ? '음성인식: 한국어' : 'Speech: English');
    if (recCtl && recCtl.active && current) startRec(current);
  };
  const onKey = e => { if (e.key === 'AudioVolumeUp' || e.key === 'AudioVolumeDown' || e.key === ' ') { e.preventDefault(); shoot(); } };
  document.addEventListener('visibilitychange', onVis); document.addEventListener('keydown', onKey);
  App.cleanup.push(() => {
    if (recCtl && recCtl.active) recCtl.stop();
    stopCamera(); releaseGeo(); document.removeEventListener('visibilitychange', onVis); document.removeEventListener('keydown', onKey);
    if (wakeLock) wakeLock.release().catch(() => {});
  });

  const last = (await projectPhotos(pid)).filter(p => p.included !== false).pop();
  if (last) lastThumb.src = objURL(last.thumb);
  screen(h('div', { class: 'cam' },
    video, flashEl, msgEl,
    h('div', { class: 'cam-top' },
      h('button', { class: 'ib cam-ib', onclick: () => go('#/p/' + pid), 'aria-label': '사진대지로' }, '←'),
      h('div', { class: 'cam-title' }, project.name), gpsChip, planSel, torchBtn),
    sheet,
    h('div', { class: 'cam-bottom' }, zoomIn,
      h('div', { class: 'cam-row' },
        h('button', { class: 'last', onclick: () => go('#/p/' + pid), 'aria-label': '사진대지 초안 보기' }, lastThumb, countBadge),
        shutter, langBtn))));
  await startCamera(); reqWake();
}

/* ------------------------------------------------------------------ 사진대지 초안 */
async function viewProject(pid) {
  const project = await DB.get('projects', pid); if (!project) return go('#/');
  const tpl = currentTemplateInfo();
  const all = await projectPhotos(pid);
  const inc = all.filter(p => p.included !== false), exc = all.filter(p => p.included === false);
  const plans = await DB.all('plans'); const plansById = Object.fromEntries(plans.map(p => [p.id, p]));
  const per = tpl.slots || 1, pages = chunk(inc, per);
  let rec = null;
  App.cleanup.push(() => { if (rec && rec.active) rec.stop(); });

  const swap = async (i, j) => {
    if (j < 0 || j >= inc.length) return;
    const a = inc[i], b = inc[j]; [a.order, b.order] = [b.order, a.order];
    await DB.put('photos', a); await DB.put('photos', b); rerender();
  };

  const slotCard = (p, idx) => {
    const no = idx + 1;
    const ta = h('textarea', { class: 'desc', rows: 2, placeholder: '사진 설명 — 🎤 녹음 또는 직접 입력', value: p.desc || '' });
    ta.addEventListener('input', debounce(async () => { p.desc = ta.value; await DB.put('photos', p); }, 400));
    const mic = h('button', { class: 'tb', title: '다시 녹음 (덮어쓰기)' }, '🎤');
    mic.onclick = () => {
      if (!Speech.supported) return toast('이 브라우저는 음성인식을 지원하지 않습니다');
      if (rec && rec.active && rec.photo === p) { rec.stop(); return; }
      if (rec && rec.active) rec.stop();
      const secs = Settings.get('recSeconds'); mic.classList.add('on');
      const ctl = Speech.record({
        lang: Settings.get('lang'), seconds: secs,
        onUpdate: t => { ta.value = t; },
        onTick: left => { mic.textContent = '■ ' + Math.ceil(left); },
        onError: err => toast(SPEECH_ERR[err] || err, 3500),
      });
      ctl.photo = p; rec = ctl;
      ctl.promise.then(async text => {
        mic.classList.remove('on'); mic.textContent = '🎤';
        if (text) { p.desc = text; await DB.put('photos', p); toast('설명을 덮어썼습니다'); }
        ta.value = p.desc || '';
        if (text === '') toast('인식된 내용이 없어 기존 설명을 유지합니다');
      });
    };
    const loc = locText(p, plansById);
    return h('div', { class: 'slot' },
      h('div', { class: 'slot-h' }, h('b', {}, 'No. ' + no), h('span', {}, fmtDT(p.createdAt))),
      h('div', { class: 'ph' }, h('img', { src: objURL(p.thumb), alt: '사진 ' + no, loading: 'lazy', onclick: () => viewPhoto(p) })),
      ta,
      h('div', { class: 'loc' + (p.mapX == null ? ' warn' : '') }, '📍 ' + loc),
      h('div', { class: 'tools' },
        mic,
        h('button', { class: 'tb', title: '위치 보정', onclick: async () => { if (await openLocationPicker(p)) rerender(); } }, '📍'),
        h('button', { class: 'tb', title: '90° 회전', onclick: async () => {
          const b = busy('회전 중…');
          try { const r = await resizeBlob(p.blob, 4096, 0.92, 90); p.blob = r.blob; p.w = r.w; p.h = r.h; p.thumb = (await resizeBlob(r.blob, 420, 0.8)).blob; await DB.put('photos', p); }
          finally { b.close(); } rerender();
        } }, '↻'),
        h('button', { class: 'tb', title: '앞으로', onclick: () => swap(idx, idx - 1), disabled: idx === 0 }, '◀'),
        h('button', { class: 'tb', title: '뒤로', onclick: () => swap(idx, idx + 1), disabled: idx === inc.length - 1 }, '▶'),
        h('button', { class: 'tb ex', title: '사진대지에서 제외', onclick: async () => { p.included = false; await DB.put('photos', p); rerender(); } }, '제외')));
  };

  const pageEls = pages.map((pg, pi) => h('section', { class: 'page' },
    h('div', { class: 'page-h' }, h('b', {}, project.title), h('span', {}, `${pi + 1} / ${pages.length} 페이지`)),
    h('div', { class: 'grid', style: { gridTemplateColumns: `repeat(${tpl.cols}, 1fr)` } },
      pg.map((p, k) => slotCard(p, pi * per + k)),
      Array.from({ length: per - pg.length }, () => h('div', { class: 'slot empty-slot' }, '빈 칸')))));

  const excEl = exc.length ? h('section', { class: 'excluded' },
    h('h3', {}, `제외된 사진 ${exc.length}장`, h('small', {}, ' — 엑셀에 포함되지 않습니다')),
    h('div', { class: 'ex-list' }, exc.map(p => h('div', { class: 'ex-item' },
      h('img', { src: objURL(p.thumb), alt: '', onclick: () => viewPhoto(p) }),
      h('div', { class: 'ex-desc' }, p.desc || '(설명 없음)'),
      h('div', { class: 'ex-btns' },
        h('button', { class: 'btn sm', onclick: async () => { p.included = true; await DB.put('photos', p); rerender(); } }, '복원'),
        h('button', { class: 'btn sm danger', onclick: async () => { if (await confirmDialog('이 사진을 기기에서 완전히 삭제합니다. 되돌릴 수 없습니다.', '삭제', true)) { await DB.del('photos', p.id); rerender(); } } }, '삭제')))))) : null;

  const moreBtn = h('button', { class: 'ib', 'aria-label': '메뉴' }, '⋯');
  moreBtn.onclick = () => menu(moreBtn, [
    { label: '정보 수정 (현장명·제목·작성자)', onClick: () => editProject(project) },
    { label: '갤러리에서 사진 추가', onClick: () => addFromGallery(pid) },
    { label: '양식 변경', onClick: () => go('#/settings') },
    { label: '사진대지 삭제', danger: true, onClick: async () => {
      if (!await confirmDialog(`"${project.name}" 사진대지와 사진 ${all.length}장을 모두 삭제합니다. 되돌릴 수 없습니다.`, '삭제', true)) return;
      for (const p of all) await DB.del('photos', p.id); await DB.del('projects', pid); go('#/');
    } },
  ]);

  screen(
    topbar(project.name, '#/', moreBtn),
    h('main', { class: 'draft' },
      h('div', { class: 'sum' },
        h('div', {}, h('b', {}, project.title), ` · ${project.reportDate}${project.author ? ' · ' + project.author : ''}`),
        h('div', { class: 'chips' },
          h('button', { class: 'chip', onclick: () => go('#/settings') }, tpl.name),
          h('span', { class: 'chip plain' }, `포함 ${inc.length}장 · ${pages.length}페이지`),
          exc.length ? h('span', { class: 'chip plain' }, `제외 ${exc.length}장`) : null)),
      inc.length ? pageEls : h('div', { class: 'empty' }, h('p', {}, '사진대지에 들어갈 사진이 없습니다.'), h('button', { class: 'btn primary', onclick: () => go('#/cam/' + pid) }, '📷 촬영 시작')),
      excEl),
    h('footer', { class: 'actions' },
      h('button', { class: 'btn', onclick: () => go('#/cam/' + pid) }, '📷 촬영'),
      h('button', { class: 'btn', onclick: () => showKeymaps(inc, plansById) }, '🗺 키맵'),
      h('button', { class: 'btn primary', onclick: () => doExport(project), disabled: !inc.length }, '📊 엑셀 만들기')));
}

async function editProject(project) {
  const v = await formDialog('사진대지 정보', [
    { name: 'name', label: '현장명', value: project.name }, { name: 'title', label: '제목', value: project.title },
    { name: 'author', label: '작성자', value: project.author || '' }, { name: 'reportDate', label: '작성일', type: 'date', value: project.reportDate },
  ]);
  if (!v) return;
  Object.assign(project, v, { updatedAt: Date.now() }); await DB.put('projects', project); rerender();
}
async function addFromGallery(pid) {
  const files = await filePick('image/*', true); if (!files.length) return;
  const b = busy('사진 추가 중…');
  try {
    let i = 0;
    for (const f of files) { b.set(`사진 추가 중… ${++i}/${files.length}`); await createPhoto(pid, f, { createdAt: f.lastModified || Date.now(), planId: Settings.get('activePlanId') }); }
  } finally { b.close(); }
  toast(`${files.length}장 추가됨 (GPS 정보 없음 — 📍로 위치 지정)`, 3500); rerender();
}
function viewPhoto(p) {
  openModal({ title: '사진', cls: 'wide', body: h('img', { class: 'full', src: objURL(p.blob), alt: '' }) });
}
async function showKeymaps(inc, plansById) {
  const groups = {};
  inc.forEach((p, i) => { if (p.mapX != null && plansById[p.planId]) (groups[p.planId] = groups[p.planId] || []).push({ x: p.mapX, y: p.mapY, label: i + 1 }); });
  const ids = Object.keys(groups);
  if (!ids.length) return toast('평면도 위치가 지정된 사진이 없습니다', 3000);
  const b = busy('키맵 그리는 중…');
  const body = h('div');
  try {
    for (const id of ids) {
      const bmp = await decodeImage(plansById[id].blob);
      const km = await renderKeymap(bmp, groups[id], { maxDim: 2000 }); bmp.close && bmp.close();
      body.append(h('h4', {}, plansById[id].name), h('img', { class: 'full', src: km.dataURL, alt: '키맵' }));
    }
  } finally { b.close(); }
  openModal({ title: 'Key Map 미리보기', body, cls: 'wide' });
}
async function doExport(project) {
  const b = busy('엑셀 생성 준비 중…');
  let blob;
  try { blob = await exportProject(project, m => b.set(m)); }
  catch (e) { console.error(e); b.close(); return openModal({ title: '엑셀 생성 실패', body: h('p', { class: 'err' }, String(e.message || e)), actions: [{ label: '닫기' }] }); }
  b.close();
  const name = `사진대지_${(project.name || '현장').replace(/[\\/:*?"<>|\s]+/g, '_')}_${(project.reportDate || today()).replace(/-/g, '')}.xlsx`;
  const file = new File([blob], name, { type: blob.type });
  const canShare = navigator.canShare && navigator.canShare({ files: [file] });
  openModal({
    title: '엑셀 생성 완료',
    body: h('div', {}, h('p', {}, h('b', {}, name)), h('p', { class: 'hint' }, `크기 ${(blob.size / 1048576).toFixed(1)}MB · PC의 Excel에서 그대로 열어 수정할 수 있습니다.`)),
    actions: [
      canShare ? { label: '공유 (메일·메신저·드라이브)', onClick: async close => { try { await navigator.share({ files: [file], title: name }); close(); } catch (e) { if (e.name !== 'AbortError') toast('공유 실패: ' + e.message); } } } : null,
      { label: '기기에 저장', cls: 'primary', onClick: close => { downloadBlob(blob, name); toast('다운로드 폴더에 저장했습니다'); close(); } },
    ].filter(Boolean),
  });
}

/* ------------------------------------------------------------------ 평면도 */
async function pdfToBlob(file) {
  if (!window.pdfjsLib) await loadScript(PDFJS_URL);
  window.pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS_WORKER;
  const pdf = await window.pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise;
  let pageNo = 1;
  if (pdf.numPages > 1) {
    const v = await formDialog(`PDF ${pdf.numPages}페이지 중 사용할 페이지`, [{ name: 'n', label: '페이지 번호', type: 'number', value: 1, inputMode: 'numeric' }], '확인');
    if (!v) return null; pageNo = clamp(parseInt(v.n, 10) || 1, 1, pdf.numPages);
  }
  const page = await pdf.getPage(pageNo);
  const vp0 = page.getViewport({ scale: 1 }); const scale = 3500 / Math.max(vp0.width, vp0.height);
  const vp = page.getViewport({ scale });
  const c = canvasOf(Math.round(vp.width), Math.round(vp.height)); const ctx = c.getContext('2d');
  ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
  await page.render({ canvasContext: ctx, viewport: vp }).promise;
  return canvasBlob(c, 'image/jpeg', 0.92);
}
async function addPlan() {
  const [f] = await filePick('image/*,application/pdf'); if (!f) return;
  const v = await formDialog('평면도 이름', [{ name: 'name', label: '이름 (예: 1F, B1 주차장)', value: f.name.replace(/\.[^.]+$/, '') }], '등록');
  if (!v) return;
  const b = busy('평면도 처리 중…');
  try {
    let src = f;
    if (f.type === 'application/pdf' || /\.pdf$/i.test(f.name)) { src = await pdfToBlob(f); if (!src) return; }
    const full = await resizeBlob(src, 4000, 0.9); const thumb = await resizeBlob(full.blob, 480, 0.8);
    const plan = { id: uid(), name: v.name || '평면도', blob: full.blob, w: full.w, h: full.h, thumb: thumb.blob, calib: {}, createdAt: Date.now() };
    await DB.put('plans', plan);
    if (!Settings.get('activePlanId')) await Settings.set('activePlanId', plan.id);
    go('#/plan/' + plan.id);
  } catch (e) { toast('평면도 등록 실패: ' + e.message, 4000); }
  finally { b.close(); }
}
async function viewPlans() {
  const plans = (await DB.all('plans')).sort((a, b) => a.createdAt - b.createdAt);
  const active = Settings.get('activePlanId');
  screen(topbar('평면도 (Key Map)', '#/', h('button', { class: 'ib', onclick: addPlan, 'aria-label': '추가' }, '＋')),
    h('main', {},
      h('p', { class: 'hint' }, '평면도 이미지(JPG/PNG) 또는 PDF를 등록하고, 기준점 2곳에서 GPS를 측정하면 촬영 위치가 평면도에 자동 표시됩니다. 층별로 여러 장 등록할 수 있습니다.'),
      h('button', { class: 'btn primary big', onclick: addPlan }, '＋ 평면도 등록'),
      h('div', { class: 'list' }, plans.map(p => {
        const tf = planTransform(p);
        return h('div', { class: 'card plan', onclick: () => go('#/plan/' + p.id) },
          h('img', { src: objURL(p.thumb), alt: '' }),
          h('div', { class: 'grow' }, h('div', { class: 't' }, p.name),
            h('div', { class: 's' + (tf ? ' ok' : ' warn') }, tf ? `GPS 보정 완료 (기준점 간격 ${tf.distance.toFixed(0)}m)` : 'GPS 보정 필요 — 수동 위치 지정만 가능'),
            h('label', { class: 'radio', onclick: e => e.stopPropagation() },
              h('input', { type: 'radio', name: 'act', checked: p.id === active, onchange: () => { Settings.set('activePlanId', p.id); toast(`촬영 시 "${p.name}" 사용`); } }), ' 촬영 시 사용')));
      }))));
}
async function viewPlan(id) {
  const plan = await DB.get('plans', id); if (!plan) return go('#/plans');
  plan.calib = plan.calib || {};
  let target = 'p1', live = null;
  const save = () => DB.put('plans', plan);
  const pv = planViewer(plan, { onTap: async ({ x, y }) => { plan.calib[target] = { ...(plan.calib[target] || {}), x, y }; await save(); update(); toast(`기준점 ${target === 'p1' ? '①' : '②'} 위치를 지정했습니다`); } });
  const status = h('div', { class: 'calib-status' });
  const ptCards = {};
  const targetBtns = {};
  const update = () => {
    const tf = planTransform(plan);
    const ms = ['p1', 'p2'].map((k, i) => plan.calib[k] && plan.calib[k].x != null ? { x: plan.calib[k].x, y: plan.calib[k].y, label: i ? '②' : '①', cls: 'ref' } : null);
    if (live && tf) ms.push({ ...tf(live.lat, live.lon), cls: 'me', label: '' });
    pv.setMarkers(ms);
    for (const k of ['p1', 'p2']) {
      const c = plan.calib[k] || {};
      ptCards[k].querySelector('.pxy').textContent = c.x != null ? `평면도: 지정됨 (${(c.x * 100).toFixed(1)}%, ${(c.y * 100).toFixed(1)}%)` : '평면도: 미지정 — 이 카드를 선택하고 평면도를 탭';
      ptCards[k].querySelector('.pgps').textContent = c.lat != null ? `GPS: ${c.lat.toFixed(6)}, ${c.lon.toFixed(6)}${c.acc != null ? ` (±${Math.round(c.acc)}m)` : ''}` : 'GPS: 미측정';
      ptCards[k].classList.toggle('sel', target === k); targetBtns[k].checked = target === k;
    }
    status.className = 'calib-status ' + (tf ? 'ok' : 'warn');
    status.textContent = tf
      ? `✓ 보정 완료 — 기준점 간격 ${tf.distance.toFixed(1)}m, 축척 약 ${tf.metersPerPx.toFixed(3)} m/px.${live ? ' 파란 점 = 현재 위치' : ''}`
      : '보정 미완료 — 기준점 ①②의 평면도 위치와 GPS를 모두 지정하세요. 두 점은 20m 이상 떨어진 실외(건물 모서리 등)가 좋습니다.';
  };
  const mkCard = (k, label) => {
    targetBtns[k] = h('input', { type: 'radio', name: 'tgt', onchange: () => { target = k; update(); } });
    const card = h('div', { class: 'card pt', onclick: () => { target = k; update(); } },
      h('label', { class: 'radio' }, targetBtns[k], h('b', {}, ' 기준점 ' + label)),
      h('div', { class: 's pxy' }), h('div', { class: 's pgps' }),
      h('div', { class: 'btns' },
        h('button', { class: 'btn sm primary', onclick: async e => {
          e.stopPropagation(); const b = busy('GPS 측정 중… (5초간 평균)');
          try { const g = await Geo.sample(5000); plan.calib[k] = { ...(plan.calib[k] || {}), lat: g.lat, lon: g.lon, acc: g.acc }; await save(); toast(`GPS 측정 완료 ±${Math.round(g.acc)}m (${g.n}회)`); }
          catch (err) { toast(err.message, 4000); } finally { b.close(); } update();
        } }, '📍 현재 위치 측정'),
        h('button', { class: 'btn sm', onclick: async e => {
          e.stopPropagation(); const c = plan.calib[k] || {};
          const v = await formDialog(`기준점 ${label} 좌표 직접 입력`, [
            { name: 'lat', label: '위도 (예: 37.566535)', value: c.lat ?? '', inputMode: 'decimal' },
            { name: 'lon', label: '경도 (예: 126.977969)', value: c.lon ?? '', inputMode: 'decimal' }]);
          if (!v) return; const lat = parseFloat(v.lat), lon = parseFloat(v.lon);
          if (!isFinite(lat) || !isFinite(lon) || Math.abs(lat) > 90 || Math.abs(lon) > 180) return toast('좌표 형식이 올바르지 않습니다');
          plan.calib[k] = { ...c, lat, lon, acc: null }; await save(); update();
        } }, '좌표 입력'),
        h('button', { class: 'btn sm', onclick: async e => { e.stopPropagation(); delete plan.calib[k]; await save(); update(); } }, '초기화')));
    ptCards[k] = card; return card;
  };
  const releaseGeo = Geo.acquire(g => { if (g) { live = g; update(); } });
  App.cleanup.push(releaseGeo);
  const moreBtn = h('button', { class: 'ib', 'aria-label': '메뉴' }, '⋯');
  moreBtn.onclick = () => menu(moreBtn, [
    { label: '이름 변경', onClick: async () => { const v = await formDialog('평면도 이름', [{ name: 'name', label: '이름', value: plan.name }]); if (v && v.name) { plan.name = v.name; await save(); rerender(); } } },
    { label: '촬영 시 이 평면도 사용', onClick: () => { Settings.set('activePlanId', plan.id); toast('설정했습니다'); } },
    { label: '이 평면도의 사진 위치를 GPS로 다시 계산', onClick: async () => {
      const ps = (await DB.all('photos')).filter(p => p.planId === plan.id && p.lat != null && p.mapSrc !== 'manual');
      let n = 0; for (const p of ps) if (await applyGpsToMap(p)) { await DB.put('photos', p); n++; }
      toast(`${n}장 위치를 다시 계산했습니다 (수동 지정 사진 제외)`, 3000);
    } },
    { label: '평면도 삭제', danger: true, onClick: async () => {
      if (!await confirmDialog(`"${plan.name}" 평면도를 삭제합니다. 사진의 평면도 위치 정보도 표시되지 않습니다.`, '삭제', true)) return;
      await DB.del('plans', plan.id); if (Settings.get('activePlanId') === plan.id) await Settings.set('activePlanId', null); go('#/plans');
    } },
  ]);
  screen(topbar(plan.name, '#/plans', moreBtn),
    h('main', { class: 'plan-detail' },
      pv.el,
      h('p', { class: 'hint' }, '① 아래에서 기준점을 선택 → ② 평면도에서 그 지점을 탭 → ③ 실제 그 지점에 서서 "현재 위치 측정". 두 기준점을 모두 마치면 이후 촬영 사진이 자동으로 평면도에 표시됩니다.'),
      status, mkCard('p1', '①'), mkCard('p2', '②')));
  update();
}

/* ------------------------------------------------------------------ 설정 */
async function viewSettings() {
  const cur = Settings.get('template'), ct = Settings.get('customTemplate');
  const radio = (val, label, sub, disabled) => h('label', { class: 'card opt' + (disabled ? ' dis' : '') },
    h('input', { type: 'radio', name: 'tpl', checked: cur === val, disabled, onchange: async () => { await Settings.set('template', val); toast('양식: ' + label); } }),
    h('div', {}, h('b', {}, label), sub ? h('div', { class: 's' }, sub) : null));
  const uploadTpl = async () => {
    const [f] = await filePick('.xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'); if (!f) return;
    const b = busy('양식 분석 중…');
    try {
      const ExcelJS = await ensureExcelJS(); const buf = await f.arrayBuffer();
      const wb = new ExcelJS.Workbook(); await wb.xlsx.load(buf);
      const ws = wb.worksheets[0]; if (!ws) throw new Error('시트가 없습니다');
      const info = parseTemplate(ws);
      if (!info.slots) throw new Error('첫 번째 시트에서 {{사진1}} 같은 자리표시자를 찾지 못했습니다. "샘플 양식 받기"로 형식을 확인하세요.');
      await Settings.set('customTemplate', { name: f.name, buf, slots: info.slots, cols: info.cols, uploadedAt: Date.now() });
      await Settings.set('template', 'custom');
      toast(`양식 등록 완료: 페이지당 사진 ${info.slots}장`, 3000); rerender();
    } catch (e) { openModal({ title: '양식 등록 실패', body: h('p', { class: 'err' }, e.message), actions: [{ label: '닫기' }] }); }
    finally { b.close(); }
  };
  const sampleTpl = async () => {
    const kind = BUILTIN_TEMPLATES[Settings.get('template')] ? Settings.get('template') : 'six';
    const ExcelJS = await ensureExcelJS();
    const { wb } = buildBuiltinTemplate(ExcelJS, kind); addUsageSheet(wb);
    downloadBlob(new Blob([await wb.xlsx.writeBuffer()]), `사진대지_양식샘플_${BUILTIN_TEMPLATES[kind].slots}장.xlsx`);
    toast('샘플 양식을 저장했습니다. PC에서 수정 후 업로드하세요.', 3500);
  };
  const sel = (key, opts, fmt) => h('select', { onchange: e => { const v = opts.find(o => String(o[0]) === e.target.value)[0]; Settings.set(key, v); } },
    opts.map(([v, l]) => h('option', { value: v, selected: Settings.get(key) === v }, fmt ? fmt(l) : l)));
  let est = '';
  try { const e = await navigator.storage.estimate(); est = `사용 중 ${(e.usage / 1048576).toFixed(0)}MB / 가능 ${(e.quota / 1048576 / 1024).toFixed(1)}GB`; } catch { /* noop */ }
  screen(topbar('설정', '#/'),
    h('main', { class: 'settings' },
      h('h3', {}, '사진대지 양식 (A4)'),
      radio('six', '기본 6장 (2×3)', '사진 6장 · 번호/일시/설명/위치'),
      radio('four', '기본 4장 (2×2)', '사진 4장 · 큰 사진'),
      radio('fourmap', '기본 4장 + 사진별 키맵', '사진 옆에 평면도 위치(미니 키맵) 표시'),
      radio('custom', ct ? `사용자 양식 — ${ct.name}` : '사용자 양식 (업로드 필요)', ct ? `페이지당 사진 ${ct.slots}장 · ${fmtDT(ct.uploadedAt)} 등록` : '엑셀 양식(.xlsx)을 업로드하세요', !ct),
      h('div', { class: 'btns' },
        h('button', { class: 'btn', onclick: sampleTpl }, '⬇ 샘플 양식 받기'),
        h('button', { class: 'btn primary', onclick: uploadTpl }, '⬆ 양식 업로드 (.xlsx)')),
      h('details', { class: 'help' }, h('summary', {}, '사용자 양식 만드는 법'),
        h('p', {}, '샘플 양식을 받아 PC Excel에서 회사 양식대로 꾸민 뒤 업로드하세요. 첫 번째 시트가 1페이지 양식이 되고, 사진 수만큼 복제됩니다.'),
        h('ul', {},
          h('li', {}, h('code', {}, '{{사진1}}…{{사진N}}'), ' 사진 자리 (셀 병합으로 크기 지정)'),
          h('li', {}, h('code', {}, '{{설명N}} {{번호N}} {{일시N}} {{위치N}} {{좌표N}}')),
          h('li', {}, h('code', {}, '{{키맵N}}'), ' 사진별 미니 키맵, ', h('code', {}, '{{키맵}}'), ' 페이지 전체 키맵'),
          h('li', {}, h('code', {}, '{{제목}} {{현장명}} {{작성자}} {{작성일}} {{페이지}}'))),
        h('p', {}, '로고 이미지·테두리·인쇄 설정은 유지됩니다. 도형/텍스트상자는 유지되지 않을 수 있으니 셀로 만드세요.')),
      h('h3', {}, '음성 설명 (STT)'),
      h('label', { class: 'row' }, h('span', {}, '촬영 후 자동 녹음'), h('input', { type: 'checkbox', checked: Settings.get('autoRecord'), onchange: e => Settings.set('autoRecord', e.target.checked) })),
      h('label', { class: 'row' }, h('span', {}, '녹음 시간'), sel('recSeconds', [[5, '5초'], [10, '10초'], [15, '15초'], [20, '20초']])),
      h('label', { class: 'row' }, h('span', {}, '기본 인식 언어'), sel('lang', [['ko-KR', '한국어'], ['en-US', 'English']])),
      h('p', { class: 'hint' }, Speech.supported
        ? '촬영 화면의 [한/EN] 버튼으로 언어를 바로 바꿀 수 있습니다. 음성인식은 Android Chrome의 Google 음성인식을 사용하므로 인터넷 연결이 필요하고, 음성이 Google 서버로 전송됩니다. 사내 보안정책을 확인하세요.'
        : '⚠ 이 브라우저는 음성인식을 지원하지 않습니다. Android Chrome을 사용하세요.'),
      h('h3', {}, '엑셀 출력'),
      h('label', { class: 'row' }, h('span', {}, '엑셀 사진 해상도'), sel('excelPhotoMax', [[960, '960px (용량 작게)'], [1280, '1280px (권장)'], [1600, '1600px'], [2048, '2048px (고화질)']])),
      h('h3', {}, '데이터'),
      h('p', { class: 'hint' }, `사진·평면도·양식은 이 기기 브라우저 저장소(IndexedDB)에만 저장되며 서버로 전송되지 않습니다. ${est}`),
      h('p', { class: 'hint' }, '⚠ 브라우저의 "사이트 데이터 삭제"나 앱 삭제 시 데이터가 지워집니다. 완료된 사진대지는 엑셀로 내보내 보관하세요.'),
      h('p', { class: 'ver' }, `현장 사진대지 v${APP_VERSION}`)));
}

/* ------------------------------------------------------------------ 시작 */
(async function boot() {
  try {
    await Settings.load();
    if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});
    if ('serviceWorker' in navigator && location.protocol.startsWith('http')) navigator.serviceWorker.register('sw.js').catch(e => console.warn('SW', e));
    window.addEventListener('hashchange', route);
    await route();
  } catch (e) {
    console.error(e);
    $('#app').textContent = '앱을 시작할 수 없습니다: ' + e.message;
  }
})();

// 테스트/디버그용 노출
window.SPL = { DB, Settings, exportProject, createPhoto, planTransform, buildBuiltinTemplate, parseTemplate, renderKeymap };
