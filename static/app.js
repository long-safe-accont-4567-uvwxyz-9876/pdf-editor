/* PDF 编辑器前端 —— 无框架，直接操作 DOM */

const $ = (id) => document.getElementById(id);

const FONT_CSS = {
  '微软雅黑': '"Microsoft YaHei", "PingFang SC", sans-serif',
  '黑体': 'SimHei, "Heiti SC", sans-serif',
  '宋体': 'SimSun, "Songti SC", serif',
  '楷体': 'KaiTi, "Kaiti SC", serif',
  '仿宋': 'FangSong, "Fangsong SC", serif',
  '等线': 'DengXian, "Microsoft YaHei", sans-serif',
  'Arial': 'Arial, Helvetica, sans-serif',
  'Times New Roman': '"Times New Roman", Times, serif',
  'Calibri': 'Calibri, sans-serif',
  'Courier New': '"Courier New", monospace',
  'Georgia': 'Georgia, serif',
  'Verdana': 'Verdana, sans-serif',
  'Cambria': 'Cambria, Georgia, serif',
};

const FONT_OPTIONS = Object.keys(FONT_CSS);

const state = {
  docId: null,
  name: '',
  pageCount: 0,
  pages: [],
  cur: 0,
  zoom: 1,
  dpi: 150,
  items: [],
  opMap: new Map(),
  images: [],
  selected: null,
  selectedImage: null,
  editing: null,
  busy: false,
  hits: [],
  hitIndex: -1,
  thumbObserver: null,
  suppressClick: false,
};

/* ------------------------------------------------------------ 基础工具 */

let toastTimer = null;
function toast(msg, isErr = false, holdMs = 2400) {
  const el = $('toast');
  el.textContent = msg;
  el.className = 'toast show' + (isErr ? ' err' : '');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { el.className = 'toast'; }, holdMs);
}

function setBusy(on, text) {
  state.busy = on;
  $('loading').hidden = !on;
  $('loadingText').textContent = on ? (text || '') : '';
}

const rgbCss = (a) => `rgb(${a[0]}, ${a[1]}, ${a[2]})`;
const rgbHex = (a) => '#' + a.map((v) => Math.max(0, Math.min(255, v | 0)).toString(16).padStart(2, '0')).join('');
const hexToRgb = (h) => [parseInt(h.slice(1, 3), 16), parseInt(h.slice(3, 5), 16), parseInt(h.slice(5, 7), 16)];
const fontCss = (label) => FONT_CSS[label] || FONT_CSS['微软雅黑'];
const pxPerPt = () => (state.dpi / 72) * state.zoom;
const ptToPx = (pt) => pt * pxPerPt();

function debounce(fn, ms) {
  let t = null;
  return (...args) => { clearTimeout(t); t = setTimeout(() => fn(...args), ms); };
}

async function apiGet(path) {
  const r = await fetch(path);
  if (!r.ok) {
    let msg = '请求失败';
    try { msg = (await r.json()).error || msg; } catch (e) { /* ignore */ }
    throw new Error(msg);
  }
  return r.json();
}

async function apiPost(path, body) {
  const r = await fetch(path, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(body || {}),
  });
  let data = null;
  try { data = await r.json(); } catch (e) { data = { ok: false, error: '返回解析失败' }; }
  if (!r.ok || data.ok === false) {
    const err = new Error(data.error || '操作失败');
    err.cancelled = !!data.cancelled;
    throw err;
  }
  return data;
}

/* ------------------------------------------------------------ 动效 */

/** anime.js 只用于需要 JS 编排的动画；失败即静默降级到 CSS */
function floatArt() {
  const el = $('emptyArt');
  if (!el) return;
  try {
    if (window.anime && anime.animate) {
      anime.animate(el, {
        opacity: [0, 1],
        translateY: [10, 0],
        scale: [0.97, 1],
        duration: 520,
        ease: 'outQuad',
      });
      anime.animate(el, {
        translateY: [-4, 4],
        duration: 2800,
        loop: true,
        alternate: true,
        ease: 'inOutSine',
        delay: 600,
      });
    }
  } catch (e) {
    el.style.opacity = '1';
  }
}

/** 面板字段依次浮现 */
function animatePanel(el) {
  if (!el) return;
  el.classList.remove('is-anim');
  void el.offsetWidth;
  el.classList.add('is-anim');
}

/** 页面切换时的轻微入场 */
function animatePage() {
  const page = $('page');
  page.classList.remove('is-fresh');
  void page.offsetWidth;
  page.classList.add('is-fresh');
}

/* ------------------------------------------------------------ 打开文档 */

async function openViaDialog() {
  if (state.busy) return;
  setBusy(true);
  try {
    const d = await apiPost('/api/dialog/open');
    await adoptDocument(d);
  } catch (e) {
    if (!e.cancelled) $('filePdf').click();
  } finally {
    setBusy(false);
  }
}

async function openViaFile(file) {
  if (!file) return;
  if (!/\.pdf$/i.test(file.name)) { toast('请选择 PDF 文件', true); return; }
  setBusy(true);
  try {
    const r = await fetch('/api/upload?name=' + encodeURIComponent(file.name), { method: 'POST', body: file });
    const d = await r.json();
    if (!r.ok || d.ok === false) throw new Error(d.error || '打开失败');
    await adoptDocument(d);
  } catch (e) {
    toast(e.message, true);
  } finally {
    setBusy(false);
  }
}

async function adoptDocument(d) {
  state.docId = d.docId;
  state.name = d.name;
  state.pageCount = d.pageCount;
  state.pages = d.pages || [];
  state.cur = 0;
  state.selected = null;
  state.selectedImage = null;
  state.editing = null;
  state.hits = [];

  document.body.classList.add('has-doc');
  $('empty').hidden = true;
  $('stage').hidden = false;
  $('btnExport').disabled = false;
  $('btnAddText').disabled = false;
  $('btnMosaic').disabled = false;
  $('btnFind').disabled = false;
  $('btnPage').disabled = false;
  $('pageCount').textContent = d.pageCount;

  buildThumbs();
  await fitToWidth();
  showInspector(null);
  refreshHistory();
}

async function reloadDoc(keepPage = true, refit = false) {
  const d = await apiGet(`/api/info?doc=${state.docId}`);
  const old = state.cur;
  state.pageCount = d.pageCount;
  state.pages = d.pages;
  $('pageCount').textContent = d.pageCount;
  state.cur = keepPage ? Math.max(0, Math.min(old, d.pageCount - 1)) : 0;
  state.selected = null;
  state.selectedImage = null;
  buildThumbs();
  markThumbActive();
  if (refit) await fitToWidth();
  else await renderPage();
  showInspector(null);
  refreshHistory();
}

function buildThumbs() {
  const box = $('thumbs');
  box.innerHTML = '';
  if (state.thumbObserver) state.thumbObserver.disconnect();
  state.thumbObserver = new IntersectionObserver((entries) => {
    entries.forEach((en) => {
      if (!en.isIntersecting) return;
      const el = en.target;
      state.thumbObserver.unobserve(el);
      const img = el.querySelector('img');
      if (img && !img.src) img.src = `/api/page?doc=${state.docId}&n=${el.dataset.n}&dpi=36&t=${Date.now()}`;
    });
  }, { root: box, rootMargin: '220px' });

  for (let i = 0; i < state.pageCount; i++) {
    const el = document.createElement('div');
    el.className = 'thumb' + (i === state.cur ? ' active' : '');
    el.dataset.n = i;
    const sz = state.pages[i] || state.pages[0];
    if (sz && sz[1]) el.style.setProperty('--ar', String(sz[0] / sz[1]));
    el.innerHTML = `<img alt="第 ${i + 1} 页"><span class="num">${i + 1}</span>`;
    el.addEventListener('click', () => gotoPage(i));
    box.appendChild(el);
    state.thumbObserver.observe(el);
  }
}

function markThumbActive() {
  document.querySelectorAll('.thumb').forEach((el) => {
    el.classList.toggle('active', +el.dataset.n === state.cur);
  });
}

/* ------------------------------------------------------------ 页面渲染 */

function pickDpi() {
  const dpr = window.devicePixelRatio || 1;
  return Math.max(110, Math.min(300, Math.round(96 * state.zoom * dpr)));
}

async function gotoPage(n) {
  if (!state.docId || n < 0 || n >= state.pageCount) return;
  if (state.editing) cancelEdit();
  state.cur = n;
  state.selected = null;
  state.selectedImage = null;
  markThumbActive();
  await renderPage();
  showInspector(null);
  const t = document.querySelector(`.thumb[data-n="${n}"]`);
  if (t) t.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
}

async function renderPage() {
  if (!state.docId) return;
  const n = state.cur;
  state.dpi = pickDpi();
  // 切页 / 重渲染时清掉尚未提交的马赛克涂抹数据，否则会把上一页的轨迹画到新页面上
  if (typeof mosaic !== 'undefined' && mosaic) {
    mosaic.pts = [];
    mosaic.rect = null;
    mosaic.drawing = false;
    const mr = document.getElementById('mosaicRect');
    if (mr) mr.hidden = true;
  }

  const info = await apiGet(`/api/spans?doc=${state.docId}&n=${n}`);

  // 已删除 / 已被遮盖 / 已被马赛克盖住的块都不再参与交互，
  // 否则双击热区会把原文又改回来（马赛克的隐私保护就失效了）
  const gone = new Set(
    (info.ops || [])
      .filter((o) => (o.type === 'delete' || o.type === 'redact') && o.spanId)
      .map((o) => o.spanId),
  );
  (info.mosaicSpans || []).forEach((id) => gone.add(id));
  state.items = (info.spans || [])
    .filter((s) => !gone.has(s.id))
    .map((s) => ({ ...s, kind: 'span' }));
  (info.freeTexts || []).forEach((f) => {
    state.items.push({
      id: f.id, kind: 'free', text: f.text, bbox: f.rect, origin: f.origin,
      size: f.size, color: f.color, font: f.font, fontLabel: guessLabel(f.font),
      bold: f.bold, italic: f.italic, align: f.align || 'left',
      offset: [0, 0], lineHeight: f.lineHeight || 1.2, page: f.page,
    });
  });

  state.opMap = new Map();
  (info.ops || []).forEach((o) => {
    if (o.type === 'text' && o.spanId) state.opMap.set(o.spanId, o);
    if (o.type === 'freeText' && o.id) state.opMap.set(o.id, o);
  });
  state.images = (info.images || []).filter((i) => i.rect[2] - i.rect[0] > 1 && i.rect[3] - i.rect[1] > 1);

  const page = $('page');
  page.style.width = ptToPx(info.width) + 'px';
  page.style.height = ptToPx(info.height) + 'px';

  const img = $('pageImg');
  await swapPageImage(img, `/api/page?doc=${state.docId}&n=${n}&dpi=${state.dpi}&t=${Date.now()}`);

  buildSpanLayer();
  buildObjectLayer();
  buildBgSampler(img);
  refreshThumb(n);
  animatePage();
  if (mosaic.on) sizeMosaicCanvas();
}

/** 编辑后同步当前页缩略图，避免左侧还是旧画面 */
function refreshThumb(n) {
  const im = document.querySelector(`.thumb[data-n="${n}"] img`);
  if (im) im.src = `/api/page?doc=${state.docId}&n=${n}&dpi=36&t=${Date.now()}`;
}

/** 先在后台把新页面图画好，再替换上去：旧画面保持到新画面就绪，不会闪白 */
function swapPageImage(img, url) {
  return new Promise((resolve) => {
    const pre = new Image();
    const done = () => {
      img.src = url;
      // 解码完成后再继续，避免尺寸抖动
      if (img.decode) img.decode().then(resolve).catch(resolve);
      else resolve();
    };
    pre.onload = done;
    pre.onerror = done;
    pre.src = url;
  });
}

function guessLabel(font) {
  const s = String(font || '').toLowerCase();
  if (/yahei|msyh/.test(s)) return '微软雅黑';
  if (/simsun|song/.test(s)) return '宋体';
  if (/simhei|heiti|hei/.test(s)) return '黑体';
  if (/kai/.test(s)) return '楷体';
  if (/fang/.test(s)) return '仿宋';
  if (/times/.test(s)) return 'Times New Roman';
  if (/arial|helv/.test(s)) return 'Arial';
  return '微软雅黑';
}

function findItem(id) {
  return state.items.find((it) => it.id === id) || null;
}

function itemText(it) {
  const op = state.opMap.get(it.id);
  if (!op) return it.text;
  return op.text !== undefined ? op.text : it.text;
}

function buildSpanLayer() {
  const layer = $('spanLayer');
  layer.innerHTML = '';

  state.items.forEach((it) => {
    const op = state.opMap.get(it.id);
    const div = document.createElement('div');
    div.className = 'span';
    div.dataset.id = it.id;

    if (op) div.classList.add('edited');
    if (state.selected === it.id) div.classList.add('sel');
    if (state.hits.some((h) => h.spanId === it.id)) div.classList.add('hit');

    const off = (op && op.offset) || [0, 0];
    const text = op && op.text !== undefined ? op.text : it.text;
    const size = (op && op.size) || it.size;

    let x0 = it.bbox[0] + off[0], y0 = it.bbox[1] + off[1];
    let x1 = it.bbox[2] + off[0], y1 = it.bbox[3] + off[1];

    if (it.kind === 'free') {
      x1 = Math.max(x1, x0 + 8);
      y1 = Math.max(y1, y0 + size * 1.2);
    } else if (op && op.text !== undefined) {
      x1 = Math.max(x1, x0 + estimateWidth(op.text, size, it.fontLabel));
    }

    const pad = 1.4;
    div.style.left = ptToPx(x0 - pad) + 'px';
    div.style.top = ptToPx(y0 - pad) + 'px';
    div.style.width = ptToPx(x1 - x0 + pad * 2) + 'px';
    div.style.height = ptToPx(y1 - y0 + pad * 2) + 'px';
    div.title = String(text || '').slice(0, 80);

    attachSpanEvents(div, it);
    layer.appendChild(div);
  });
}

function estimateWidth(text, size, fontLabel) {
  const cv = estimateWidth._cv || (estimateWidth._cv = document.createElement('canvas'));
  const ctx = cv.getContext('2d');
  ctx.font = `${size}px ${fontCss(fontLabel)}`;
  const lines = String(text || '').split('\n');
  return Math.max(...lines.map((l) => ctx.measureText(l).width), 0);
}

let bgSampler = null;
function buildBgSampler(img) {
  try {
    const cv = document.createElement('canvas');
    cv.width = img.naturalWidth;
    cv.height = img.naturalHeight;
    const ctx = cv.getContext('2d', { willReadFrequently: true });
    ctx.drawImage(img, 0, 0);
    bgSampler = { cv, ctx };
  } catch (e) {
    bgSampler = null;
  }
}

function sampleBg(bbox) {
  if (!bgSampler) return '#ffffff';
  const s = pxPerPt();
  const x0 = Math.max(0, Math.floor(bbox[0] * s));
  const y0 = Math.max(0, Math.floor(bbox[1] * s));
  const x1 = Math.min(bgSampler.cv.width, Math.ceil(bbox[2] * s));
  const y1 = Math.min(bgSampler.cv.height, Math.ceil(bbox[3] * s));
  if (x1 <= x0 || y1 <= y0) return '#ffffff';

  try {
    const pad = Math.max(2, Math.round(1.5 * s));
    const counts = new Map();
    const put = (px, py) => {
      if (px < 0 || py < 0 || px >= bgSampler.cv.width || py >= bgSampler.cv.height) return;
      const d = bgSampler.ctx.getImageData(px, py, 1, 1).data;
      // 保留完整色值，量化会让遮挡色和页面差出一档，露出方块边界
      const k = (d[0] << 16) | (d[1] << 8) | d[2];
      counts.set(k, (counts.get(k) || 0) + 1);
    };
    for (let x = x0; x < x1; x += 2) { put(x, y0 - pad); put(x, y1 + pad); }
    for (let y = y0; y < y1; y += 2) { put(x0 - pad, y); put(x1 + pad, y); }
    if (!counts.size) return '#ffffff';
    let best = 0, bestN = -1;
    for (const [k, v] of counts) if (v > bestN) { bestN = v; best = k; }
    return `rgb(${(best >> 16) & 255},${(best >> 8) & 255},${best & 255})`;
  } catch (e) {
    return '#ffffff';
  }
}

/* ------------------------------------------------------------ 图片对象层 */

function buildObjectLayer() {
  const layer = $('objectLayer');
  layer.innerHTML = '';

  state.images.forEach((img) => {
    const box = document.createElement('div');
    box.className = 'imgbox' + (state.selectedImage === img.id ? ' sel' : '');
    box.dataset.id = img.id;
    const [x0, y0, x1, y1] = img.rect;
    box.style.left = ptToPx(x0) + 'px';
    box.style.top = ptToPx(y0) + 'px';
    box.style.width = ptToPx(x1 - x0) + 'px';
    box.style.height = ptToPx(y1 - y0) + 'px';

    const handle = document.createElement('div');
    handle.className = 'handle';
    box.appendChild(handle);

    box.addEventListener('mousedown', (e) => {
      if (e.target === handle) return;
      e.preventDefault();
      e.stopPropagation();
      startImageDrag(e, img, box, 'move');
    });
    handle.addEventListener('mousedown', (e) => {
      e.preventDefault();
      e.stopPropagation();
      startImageDrag(e, img, box, 'resize');
    });
    box.addEventListener('click', (e) => {
      e.stopPropagation();
      selectImage(img.id);
    });

    layer.appendChild(box);
  });
}

function startImageDrag(e, img, box, mode) {
  const startX = e.clientX, startY = e.clientY;
  const rect = img.rect.slice();
  const scale = pxPerPt();
  let moved = false;

  const onMove = (ev) => {
    const dxPx = ev.clientX - startX;
    const dyPx = ev.clientY - startY;
    if (!moved && Math.hypot(dxPx, dyPx) < 2) return;
    moved = true;

    const dx = dxPx / scale;
    const dy = dyPx / scale;

    if (mode === 'move') {
      img.rect = [rect[0] + dx, rect[1] + dy, rect[2] + dx, rect[3] + dy];
    } else {
      const ratio = (rect[3] - rect[1]) / Math.max(1, rect[2] - rect[0]);
      const w = Math.max(8, (rect[2] - rect[0]) + dx);
      img.rect = [rect[0], rect[1], rect[0] + w, rect[1] + w * ratio];
    }

    box.style.left = ptToPx(img.rect[0]) + 'px';
    box.style.top = ptToPx(img.rect[1]) + 'px';
    box.style.width = ptToPx(img.rect[2] - img.rect[0]) + 'px';
    box.style.height = ptToPx(img.rect[3] - img.rect[1]) + 'px';
  };

  const onUp = async () => {
    window.removeEventListener('mousemove', onMove);
    if (!moved) return;
    try {
      await apiPost('/api/edit', {
        doc: state.docId,
        op: { type: 'imageUpdate', id: img.id, page: state.cur, rect: img.rect },
      });
      await renderPage();
      selectImage(img.id);
      refreshHistory();
    } catch (err) {
      toast(err.message, true);
    }
  };

  window.addEventListener('mousemove', onMove);
  window.addEventListener('mouseup', onUp, { once: true });
}

/* ------------------------------------------------------------ 选中状态 */

function selectSpan(id) {
  state.selected = id;
  state.selectedImage = null;
  document.querySelectorAll('.span').forEach((el) => el.classList.toggle('sel', el.dataset.id === id));
  document.querySelectorAll('.imgbox').forEach((el) => el.classList.remove('sel'));
  showInspector(id, null);
}

function selectImage(id) {
  state.selectedImage = id;
  state.selected = null;
  document.querySelectorAll('.span').forEach((el) => el.classList.remove('sel'));
  document.querySelectorAll('.imgbox').forEach((el) => el.classList.toggle('sel', el.dataset.id === id));
  showInspector(null, id);
}

function showInspector(itemId, imageId) {
  $('insEmpty').hidden = true;
  $('insText').hidden = true;
  $('insImage').hidden = true;

  if (imageId) {
    const img = state.images.find((i) => i.id === imageId);
    if (!img) { $('insEmpty').hidden = false; return; }
    $('insImage').hidden = false;
    $('imgW').value = Math.round(img.rect[2] - img.rect[0]);
    $('imgH').value = Math.round(img.rect[3] - img.rect[1]);
    $('imgMeta').textContent = `x ${img.rect[0].toFixed(1)} · y ${img.rect[1].toFixed(1)}`;
    return;
  }

  const it = itemId ? findItem(itemId) : null;
  if (!it) { $('insEmpty').hidden = false; return; }

  $('insText').hidden = false;
  animatePanel($('insText'));

  const op = state.opMap.get(it.id);
  const size = (op && op.size) || it.size;
  const color = (op && op.color) || it.color;
  const bold = op ? !!op.bold : it.bold;
  const italic = op ? !!op.italic : it.italic;
  const align = (op && op.align) || it.align || 'left';
  const lh = (op && op.lineHeight) || it.lineHeight || 1.2;
  const off = (op && op.offset) || [0, 0];

  const sel = $('selFont');
  if (!sel.options.length) {
    FONT_OPTIONS.forEach((f) => {
      const o = document.createElement('option');
      o.value = f; o.textContent = f;
      sel.appendChild(o);
    });
  }
  sel.value = FONT_OPTIONS.includes(it.fontLabel) ? it.fontLabel : '微软雅黑';

  $('textContent').value = itemText(it);
  $('inpSize').value = size;
  $('inpColor').value = rgbHex(color);
  $('inpLineH').value = lh;
  $('inpX').value = Math.round((it.bbox[0] + off[0]) * 10) / 10;
  $('inpY').value = Math.round((it.bbox[1] + off[1]) * 10) / 10;

  $('btnBold').classList.toggle('on', bold);
  $('btnItalic').classList.toggle('on', italic);
  document.querySelectorAll('#alignSeg button').forEach((b) => b.classList.toggle('on', b.dataset.align === align));
  $('editFlag').hidden = !op;
}

/* ------------------------------------------------------------ 拖动 / 编辑 */

function attachSpanEvents(div, it) {
  div.addEventListener('mousedown', (e) => beginSpanDrag(e, it, div));
  div.addEventListener('dblclick', (e) => {
    e.preventDefault();
    e.stopPropagation();
    startEdit(it, e.clientX);
  });
  div.addEventListener('click', (e) => {
    e.stopPropagation();
    if (state.suppressClick) return;
    selectSpan(it.id);
  });
}

function beginSpanDrag(e, it, div) {
  if (e.button !== 0 || state.editing) return;

  const startX = e.clientX, startY = e.clientY;
  const scale = pxPerPt();
  const op = state.opMap.get(it.id);
  const baseOff = (op && op.offset) || [0, 0];
  let running = false;

  const onMove = (ev) => {
    const dxPx = ev.clientX - startX;
    const dyPx = ev.clientY - startY;
    if (!running && Math.hypot(dxPx, dyPx) < 4) return;
    if (!running) {
      running = true;
      state.suppressClick = true;
      enterDragVisual(div, it);
      document.body.style.cursor = 'grabbing';
    }
    div.style.transform = `translate(${dxPx}px, ${dyPx}px)`;
  };

  const onUp = async (ev) => {
    window.removeEventListener('mousemove', onMove);
    document.body.style.cursor = '';
    if (!running) {
      state.suppressClick = false;
      selectSpan(it.id);
      return;
    }

    const dxPt = (ev.clientX - startX) / scale;
    const dyPt = (ev.clientY - startY) / scale;
    div.style.transform = '';
    exitDragVisual(div, it);

    setTimeout(() => { state.suppressClick = false; }, 60);

    if (Math.abs(dxPt) < 0.3 && Math.abs(dyPt) < 0.3) return;

    // 先把元素就地落到新位置（视觉即时），再后台提交
    div.style.left = (parseFloat(div.style.left) + dxPt * scale) + 'px';
    div.style.top = (parseFloat(div.style.top) + dyPt * scale) + 'px';

    applyItemOp(it, { offset: [baseOff[0] + dxPt, baseOff[1] + dyPt] });
  };

  window.addEventListener('mousemove', onMove);
  window.addEventListener('mouseup', onUp, { once: true });
}

function enterDragVisual(div, it) {
  const op = state.opMap.get(it.id);
  const text = op && op.text !== undefined ? op.text : it.text;
  const size = (op && op.size) || it.size;
  const color = (op && op.color) || it.color;
  div.classList.add('dragging');
  div.textContent = text;
  div.style.background = sampleBg(it.bbox);
  div.style.font = `${ptToPx(size)}px/1.2 ${fontCss(it.fontLabel)}`;
  div.style.color = rgbCss(color);
  div.style.width = 'auto';
  div.style.height = 'auto';
  div.style.padding = '1px 3px';
}

function exitDragVisual(div) {
  div.classList.remove('dragging');
  div.textContent = '';
  div.style.padding = '';
  div.style.width = '';
  div.style.height = '';
  div.style.font = '';
  div.style.color = '';
  div.style.background = '';
}

/** 根据鼠标横坐标估算 textarea 内的插入位置 */
function caretIndexAt(ta, clientX) {
  const rect = ta.getBoundingClientRect();
  const x = clientX - rect.left;
  const text = ta.value || '';
  if (x <= 0) return 0;
  let acc = 0;
  for (let i = 0; i < text.length; i++) {
    const w = measureTextW(text[i], ta);
    if (acc + w / 2 > x) return i;
    acc += w;
  }
  return text.length;
}

function startEdit(it, caretClientX) {
  cancelEdit();
  selectSpan(it.id);

  const op = state.opMap.get(it.id);
  const text = itemText(it);
  const size = (op && op.size) || it.size;
  const color = (op && op.color) || it.color;
  const bold = op ? !!op.bold : it.bold;
  const italic = op ? !!op.italic : it.italic;
  const align = (op && op.align) || it.align || 'left';

  const ta = document.createElement('textarea');
  ta.className = 'editbox';
  ta.value = text;

  const off = (op && op.offset) || [0, 0];
  // 无边框后，内容起点不再被 border 推移，补偿量从 2 降到 0.5，文字才不会跳
  const left = ptToPx(it.bbox[0] + off[0]) - 0.5;
  const top = ptToPx(it.bbox[1] + off[1]) - 0.5;
  const baseH = Math.max(ptToPx(it.bbox[3] - it.bbox[1]) + 1, 14);

  Object.assign(ta.style, {
    left: Math.max(0, left) + 'px',
    top: Math.max(0, top) + 'px',
    minHeight: baseH + 'px',
    font: `${ptToPx(size)}px/1.2 ${fontCss(it.fontLabel)}`,
    color: rgbCss(color),
    background: sampleBg(it.bbox),
    textAlign: align,
    fontWeight: bold ? '700' : '400',
    fontStyle: italic ? 'italic' : 'normal',
  });

  // 宽度贴合文字本身：PDF 的文字块边框常比实际文字宽，照搬会让框右侧多出一截空白
  const baseW = Math.max(60, measureTextW(text, ta) + 8);
  ta.style.width = baseW + 'px';

  $('page').appendChild(ta);
  const spanEl = document.querySelector(`.span[data-id="${it.id}"]`);
  if (spanEl) spanEl.classList.add('editing');
  state.editing = { item: it, ta, original: text, baseW, baseH, spanEl };

  ta.addEventListener('input', autoGrow);
  ta.addEventListener('blur', () => {
    // 点到别处（工具栏、侧栏）时自动保存，别把用户改的字丢了
    setTimeout(() => {
      if (state.editing && state.editing.ta === ta) commitEdit();
    }, 140);
  });
  ta.addEventListener('keydown', (e) => {
    e.stopPropagation();
    if (e.key === 'Escape') { e.preventDefault(); cancelEdit(); }
    else if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); commitEdit(); }
  });

  requestAnimationFrame(() => {
    autoGrow();
    ta.focus();
    if (ta.dataset.caret) {
      const p = Math.min(Number(ta.dataset.caret) || 0, ta.value.length);
      ta.setSelectionRange(p, p);
    } else if (caretClientX != null) {
      // 双击落点即光标位置，不整段选中，避免一打字把整行覆盖掉
      const p = caretIndexAt(ta, caretClientX);
      ta.setSelectionRange(p, p);
    } else {
      ta.select();
    }
  });
}

let _measCtx = null;
function measureTextW(text, el) {
  if (!_measCtx) _measCtx = document.createElement('canvas').getContext('2d');
  const cs = getComputedStyle(el);
  _measCtx.font = `${cs.fontStyle} ${cs.fontWeight} ${cs.fontSize} ${cs.fontFamily}`;
  let w = 0;
  String(text || '').split('\n').forEach((line) => {
    w = Math.max(w, _measCtx.measureText(line).width);
  });
  return w;
}

function autoGrow() {
  if (!state.editing) return;
  const { ta, baseW, baseH } = state.editing;
  // 用实测文本宽度定宽，否则 textarea 先折行、scrollWidth 永远不比容器宽，字会被竖排挤成两行
  const pageW = ptToPx((state.pages[state.cur] || [595])[0]);
  const left = parseFloat(ta.style.left) || 0;
  const cap = Math.max(baseW, pageW - left - 6);
  const want = Math.max(baseW, measureTextW(ta.value, ta) + 6);
  ta.style.width = Math.min(want, cap) + 'px';
  ta.style.height = 'auto';
  ta.style.height = Math.max(ta.scrollHeight, baseH) + 'px';
}

function cancelEdit() {
  if (!state.editing) return;
  state.editing.ta.remove();
  if (state.editing.spanEl) state.editing.spanEl.classList.remove('editing');
  state.editing = null;
}

async function commitEdit() {
  const ed = state.editing;
  if (!ed) return;
  // 编辑过程中选中项可能被侧栏/查找切换，这里用编辑开始时绑定的 item，不能依赖 state.selected
  const it = ed.item;
  const text = ed.ta.value;
  // 用「已提交的文字」对比：拖动/换行/切字体后原文已被 op 替换，再比对打开时的 original
  // 会误判为「没有改动」而丢弃用户的输入
  const cur = state.opMap.get(it.id);
  const applied = (cur && cur.text !== undefined) ? cur.text : (it.text || '');
  if (text === applied) { cancelEdit(); return; }
  state.editing = null;
  ed.ta.remove();
  if (ed.spanEl) ed.spanEl.classList.remove('editing');

  // 内容删光了就直接移除这一块，不留空白热区
  if (!text.trim()) {
    try {
      const op = it.kind === 'free'
        ? { type: 'remove', id: it.id }
        : { type: 'delete', page: state.cur, spanId: it.id };
      await apiPost('/api/edit', { doc: state.docId, op });
      state.selected = null;
      await renderPage();
      showInspector(null);
      refreshHistory();
    } catch (e) {
      toast('删除失败：' + e.message, true);
    }
    return;
  }

  await applyItemOp(it, { text });
}

/* ------------------------------------------------------------ 操作构建 */

function buildOp(it, patch) {
  const op = state.opMap.get(it.id) || {};
  const text = patch.text !== undefined ? patch.text : (op.text !== undefined ? op.text : it.text);
  const size = patch.size !== undefined ? patch.size : (op.size || it.size);
  const color = patch.color !== undefined ? patch.color : (op.color || it.color);
  const bold = patch.bold !== undefined ? patch.bold : (op.bold !== undefined ? op.bold : it.bold);
  const italic = patch.italic !== undefined ? patch.italic : (op.italic !== undefined ? op.italic : it.italic);
  const align = patch.align !== undefined ? patch.align : (op.align || it.align || 'left');
  const lh = patch.lineHeight !== undefined ? patch.lineHeight : (op.lineHeight || it.lineHeight || 1.2);
  const off = patch.offset !== undefined ? patch.offset : (op.offset || [0, 0]);

  if (it.kind === 'free') {
    const rect = patch.rect || it.bbox;
    return {
      type: 'freeText', id: it.id, page: state.cur,
      rect: [rect[0] + off[0], rect[1] + off[1], rect[2] + off[0], rect[3] + off[1]],
      text, size, color, bold, italic, align,
      font: patch.font !== undefined ? patch.font : it.font,
      lineHeight: lh,
    };
  }

  return {
    type: 'text', page: state.cur, spanId: it.id,
    text, size, color, bold, italic, align,
    font: patch.font !== undefined ? patch.font : it.font,
    lineHeight: lh,
    offset: off,
    // 竖排 / 旋转文字保持原书写方向，改字后不会突然横过来
    dir: (op && op.dir) || it.dir || [1, 0],
  };
}

async function applyItemOp(it, patch, opts = {}) {
  // 编辑是高频操作，不显示全屏遮罩——原地更新即可，否则每次都像卡住
  try {
    await apiPost('/api/edit', { doc: state.docId, op: buildOp(it, patch) });
    await renderPage();
    if (opts.keepSelection !== false) selectSpan(it.id);
    refreshHistory();
  } catch (e) {
    toast(e.message, true);
  }
}

/* ------------------------------------------------------------ 属性面板 */

const pushText = debounce(async () => {
  const it = findItem(state.selected);
  if (!it) return;
  await applyItemOp(it, { text: $('textContent').value });
}, 650);

$('textContent').addEventListener('input', pushText);
$('textContent').addEventListener('blur', () => {
  const it = findItem(state.selected);
  if (!it) return;
  const cur = state.opMap.get(it.id);
  const now = (cur && cur.text !== undefined) ? cur.text : it.text;
  if ($('textContent').value !== now) applyItemOp(it, { text: $('textContent').value });
});

$('selFont').addEventListener('change', (e) => {
  const it = findItem(state.selected);
  if (!it) return;
  // 选择的是展示名（如「微软雅黑」），原文档里存的可能是内部名；统一用展示名，
  // 后端 resolve_font 会按关键词重新解析到对应字体文件
  applyItemOp(it, { font: e.target.value, fontLabel: e.target.value });
});
$('inpSize').addEventListener('change', (e) => {
  const v = parseFloat(e.target.value);
  const it = findItem(state.selected);
  if (it && v >= 4 && v <= 300) applyItemOp(it, { size: v });
});
$('inpColor').addEventListener('input', (e) => {
  const it = findItem(state.selected);
  if (it) applyItemOp(it, { color: hexToRgb(e.target.value) });
});
$('inpLineH').addEventListener('change', (e) => {
  const v = parseFloat(e.target.value);
  const it = findItem(state.selected);
  if (it && v >= 0.6 && v <= 4) applyItemOp(it, { lineHeight: v });
});
$('inpX').addEventListener('change', (e) => {
  const it = findItem(state.selected);
  if (!it) return;
  const op = state.opMap.get(it.id);
  const off = (op && op.offset) || [0, 0];
  const target = parseFloat(e.target.value);
  if (Number.isFinite(target)) applyItemOp(it, { offset: [target - it.bbox[0], off[1]] });
});
$('inpY').addEventListener('change', (e) => {
  const it = findItem(state.selected);
  if (!it) return;
  const op = state.opMap.get(it.id);
  const off = (op && op.offset) || [0, 0];
  const target = parseFloat(e.target.value);
  if (Number.isFinite(target)) applyItemOp(it, { offset: [off[0], target - it.bbox[1]] });
});
$('btnBold').addEventListener('click', () => {
  const it = findItem(state.selected);
  if (!it) return;
  const op = state.opMap.get(it.id);
  applyItemOp(it, { bold: !(op ? op.bold : it.bold) });
});
$('btnItalic').addEventListener('click', () => {
  const it = findItem(state.selected);
  if (!it) return;
  const op = state.opMap.get(it.id);
  applyItemOp(it, { italic: !(op ? op.italic : it.italic) });
});
document.querySelectorAll('#alignSeg button').forEach((b) => {
  b.addEventListener('click', () => {
    const it = findItem(state.selected);
    if (it) applyItemOp(it, { align: b.dataset.align });
  });
});

$('btnRedact').addEventListener('click', async () => {
  const it = findItem(state.selected);
  if (!it) return;
  // 取样当前底色，盖上去才不会在白纸之外的地方露馅
  const bg = sampleBg(it.bbox);
  const m = bg.match(/(\d+)\D+(\d+)\D+(\d+)/);
  const fill = m ? [Number(m[1]) / 255, Number(m[2]) / 255, Number(m[3]) / 255] : [1, 1, 1];
  setBusy(true);
  try {
    const op = it.kind === 'free'
      ? { type: 'remove', id: it.id }
      : { type: 'redact', page: state.cur, spanId: it.id, fill };
    await apiPost('/api/edit', { doc: state.docId, op });
    state.selected = null;
    await renderPage();
    showInspector(null);
    refreshHistory();
    toast('已遮盖');
  } catch (e) {
    toast('遮盖失败：' + e.message, true);
  } finally {
    setBusy(false);
  }
});

$('btnDelete').addEventListener('click', async () => {
  const it = findItem(state.selected);
  if (!it) return;
  if (!confirm('删除这段文字？')) return;
  setBusy(true);
  try {
    const op = it.kind === 'free'
      ? { type: 'remove', id: it.id }
      : { type: 'delete', page: state.cur, spanId: it.id };
    await apiPost('/api/edit', { doc: state.docId, op });
    state.selected = null;
    await renderPage();
    showInspector(null);
    refreshHistory();
    toast('已删除');
  } catch (e) {
    toast(e.message, true);
  } finally {
    setBusy(false);
  }
});

$('btnDelImage').addEventListener('click', async () => {
  const img = state.images.find((i) => i.id === state.selectedImage);
  if (!img) return;
  if (!confirm('删除这张图片？')) return;
  try {
    setBusy(true);
    await apiPost('/api/edit', { doc: state.docId, op: { type: 'remove', id: img.id } });
    state.selectedImage = null;
    await renderPage();
    showInspector(null);
    refreshHistory();
    toast('已删除图片');
  } catch (e) {
    toast(e.message, true);
  } finally {
    setBusy(false);
  }
});

async function resizeImage(targetW, targetH) {
  const img = state.images.find((i) => i.id === state.selectedImage);
  if (!img) return;
  const rect = [img.rect[0], img.rect[1], img.rect[0] + targetW, img.rect[1] + targetH];
  await apiPost('/api/edit', { doc: state.docId, op: { type: 'imageUpdate', id: img.id, page: state.cur, rect } });
  await renderPage();
  selectImage(img.id);
}

$('imgW').addEventListener('change', (e) => {
  const img = state.images.find((i) => i.id === state.selectedImage);
  if (!img) return;
  const w = Math.max(8, parseFloat(e.target.value) || 8);
  const ratio = (img.rect[3] - img.rect[1]) / Math.max(1, img.rect[2] - img.rect[0]);
  resizeImage(w, w * ratio);
});
$('imgH').addEventListener('change', (e) => {
  const img = state.images.find((i) => i.id === state.selectedImage);
  if (!img) return;
  const h = Math.max(8, parseFloat(e.target.value) || 8);
  resizeImage(img.rect[2] - img.rect[0], h);
});

/* ------------------------------------------------------------ 视图 */

async function setZoom(z) {
  state.zoom = Math.max(0.2, Math.min(6, z));
  $('zoomLabel').textContent = Math.round(state.zoom * 100) + '%';
  if (state.docId) await renderPage();
}

async function fitToWidth() {
  if (!state.docId) return;
  const avail = $('viewport').clientWidth - 64;
  const pw = state.pages[state.cur][0];
  const dpi = pickDpi();
  state.zoom = Math.max(0.2, Math.min(3, avail / (pw * (dpi / 72))));
  $('zoomLabel').textContent = Math.round(state.zoom * 100) + '%';
  await renderPage();
}

$('zoomIn').addEventListener('click', () => setZoom(state.zoom * 1.15));
$('zoomOut').addEventListener('click', () => setZoom(state.zoom / 1.15));
$('zoomFit').addEventListener('click', () => fitToWidth());

$('viewport').addEventListener('wheel', (e) => {
  if (!e.ctrlKey || !state.docId) return;
  e.preventDefault();
  setZoom(state.zoom * (e.deltaY < 0 ? 1.1 : 0.9));
}, { passive: false });

$('page').addEventListener('click', (e) => {
  if (e.target === $('page') || e.target === $('pageImg') || e.target === $('spanLayer')) {
    if (state.editing) commitEdit();
    selectSpan(null);
  }
});

/* ------------------------------------------------------------ 新增内容 */

$('btnAddText').addEventListener('click', async () => {
  const w = state.pages[state.cur][0];
  const h = state.pages[state.cur][1];
  const size = 16;
  const rect = [w * 0.2, h * 0.42, w * 0.8, h * 0.42 + size * 1.6];
  try {
    const r = await apiPost('/api/edit', {
      doc: state.docId,
      op: { type: 'freeText', page: state.cur, rect, text: '新建文字，双击修改', size, color: [30, 30, 30], font: '微软雅黑' },
    });
    await renderPage();
    refreshHistory();
    const it = findItem((r.op && r.op.id) || r.id);
    if (it) { selectSpan(it.id); startEdit(it); }
    else toast('已新增文字，请点击选中后修改', true);
  } catch (e) {
    toast(e.message, true);
  }
});

$('fileImage').addEventListener('change', async (e) => {
  const f = e.target.files && e.target.files[0];
  e.target.value = '';
  if (!f || !state.docId) return;
  const data = await new Promise((resolve) => {
    const fr = new FileReader();
    fr.onload = () => resolve(fr.result);
    fr.readAsDataURL(f);
  });
  const pw = state.pages[state.cur][0];
  const ph = state.pages[state.cur][1];
  const w = Math.min(pw * 0.5, 260);
  const rect = [(pw - w) / 2, ph * 0.3, (pw + w) / 2, ph * 0.3 + w * 0.72];
  try {
    setBusy(true);
    await apiPost('/api/edit', {
      doc: state.docId,
      // keepRatio 已不再影响后端：导出严格贴合 rect，避免图案在选框内缩小错位
      op: { type: 'image', page: state.cur, rect, data },
    });
    await renderPage();
    refreshHistory();
    toast('图片已插入，可拖动或缩放');
  } catch (err) {
    toast(err.message, true);
  } finally {
    setBusy(false);
  }
});

/* ------------------------------------------------------------ 查找替换 */

function toggleFind(show) {
  const bar = $('findbar');
  const on = show === undefined ? bar.hidden : show;
  bar.hidden = !on;
  if (on) { $('findInput').focus(); $('findInput').select(); }
  else clearHits();
}

function clearHits() {
  state.hits = [];
  state.hitIndex = -1;
  $('findCount').textContent = '0';
  document.querySelectorAll('.span').forEach((el) => el.classList.remove('hit', 'hit-current'));
}

const runFind = debounce(async () => {
  const q = $('findInput').value.trim();
  if (!state.docId || !q) { clearHits(); return; }
  try {
    const r = await apiGet(`/api/find?doc=${state.docId}&q=${encodeURIComponent(q)}`);
    state.hits = r.hits || [];
    state.hitIndex = state.hits.length ? 0 : -1;
    $('findCount').textContent = state.hits.length ? `1/${state.hits.length}` : '0';
    if (state.hits.length) await renderPageAndHighlight(0);
    else await renderPage();
  } catch (e) {
    toast(e.message, true);
  }
}, 320);

async function renderPageAndHighlight(idx) {
  const h = state.hits[idx];
  if (!h) return;
  if (h.page !== state.cur) {
    state.cur = h.page;
    markThumbActive();
  }
  await renderPage();
  document.querySelectorAll('.span').forEach((el) => {
    el.classList.toggle('hit-current', el.dataset.id === h.spanId);
  });
  selectSpan(h.spanId);
  const el = document.querySelector(`.span[data-id="${h.spanId}"]`);
  if (el) el.scrollIntoView({ block: 'center', behavior: 'smooth' });
}

$('findInput').addEventListener('input', runFind);
$('findInput').addEventListener('keydown', (e) => {
  if (e.key === 'Enter') { e.preventDefault(); stepHit(e.shiftKey ? -1 : 1); }
  if (e.key === 'Escape') toggleFind(false);
});

async function stepHit(dir) {
  if (!state.hits.length) return;
  state.hitIndex = (state.hitIndex + dir + state.hits.length) % state.hits.length;
  $('findCount').textContent = `${state.hitIndex + 1}/${state.hits.length}`;
  await renderPageAndHighlight(state.hitIndex);
}

$('findNext').addEventListener('click', () => stepHit(1));
$('findPrev').addEventListener('click', () => stepHit(-1));
$('findClose').addEventListener('click', () => toggleFind(false));
$('btnFind').addEventListener('click', () => toggleFind());

$('replOne').addEventListener('click', async () => {
  if (state.hitIndex < 0 || !state.hits.length) { toast('没有选中的匹配项', true); return; }
  const h = state.hits[state.hitIndex];
  const it = findItem(h.spanId);
  if (!it) return;
  const from = $('findInput').value;
  const cur = itemText(it);
  if (!cur.includes(from)) { toast('该处已不包含查找内容', true); return; }
  await applyItemOp(it, { text: cur.replace(from, $('replInput').value) });
  await runFind();
});

$('replAll').addEventListener('click', async () => {
  const from = $('findInput').value.trim();
  if (!from) return;
  if (!confirm(`把全文中的「${from}」全部替换？`)) return;
  try {
    setBusy(true);
    const r = await apiPost('/api/replace', { doc: state.docId, find: from, replace: $('replInput').value });
    await renderPage();
    refreshHistory();
    clearHits();
    toast(`已替换 ${r.count} 处`);
  } catch (e) {
    toast(e.message, true);
  } finally {
    setBusy(false);
  }
});

/* ------------------------------------------------------------ 页面操作 */

$('btnPage').addEventListener('click', (e) => {
  e.stopPropagation();
  $('pageMenu').classList.toggle('open');
});
document.addEventListener('click', () => $('pageMenu').classList.remove('open'));

/* ------------------------------------------------------------ 格式转换 */
$('btnConvert').addEventListener('click', (e) => {
  e.stopPropagation();
  // 没打开文档时「当前文档转 Word」不可选
  const cur = $('miCur2Word');
  if (cur) cur.disabled = !state.docId;
  $('convertMenu').classList.toggle('open');
});
document.addEventListener('click', () => $('convertMenu').classList.remove('open'));

$('convertMenu').addEventListener('click', async (e) => {
  const btn = e.target.closest('button');
  if (!btn || btn.disabled) return;
  $('convertMenu').classList.remove('open');
  await runConvert(btn.dataset.mode);
});

async function runConvert(mode) {
  if (state.busy) return;
  const label = mode === 'word2pdf' ? 'Word 转 PDF' : 'PDF 转 Word';
  setBusy(true, `正在转换，请稍候…（${label}）`);
  try {
    const url = mode === 'cur2word' ? '/api/convert/current' : '/api/convert/pick';
    const r = await apiPost(url, mode === 'cur2word' ? { doc: state.docId } : { mode });
    if (!r || r.cancelled) return;
    if (!r.ok) throw new Error(r.error || '转换失败');
    const name = String(r.path || '').split(/[\\/]/).pop();
    const stat = r.pages ? ` · ${r.pages} 页` : '';
    toast(`${label}完成：${name}（用时 ${r.seconds}s${stat}）`, false, 4500);
    // 扫描件没有文字层，转出来是整页图片，得说清楚否则用户会以为转坏了
    if (r.scanned) {
      toast('这是扫描版 PDF（无可提取文字），已按页转成图片放进 Word', true, 8000);
    }
    apiPost('/api/reveal', { path: r.path }).catch(() => {});
  } catch (err) {
    toast(`${label}失败：${err.message}`, true, 6500);
  } finally {
    setBusy(false);
  }
}

$('pageMenu').addEventListener('click', async (e) => {
  const btn = e.target.closest('button');
  if (!btn) return;
  $('pageMenu').classList.remove('open');
  const act = btn.dataset.act;

  if (act === 'delete') {
    if (state.pageCount <= 1) { toast('至少保留一页', true); return; }
    if (!confirm(`删除第 ${state.cur + 1} 页？（可用 Ctrl+Z 撤销）`)) return;
  }

  try {
    setBusy(true);
    const body = {
      doc: state.docId,
      action: act,
      page: state.cur,
      width: state.pages[state.cur] ? state.pages[state.cur][0] : undefined,
      height: state.pages[state.cur] ? state.pages[state.cur][1] : undefined,
    };
    await apiPost('/api/pageop', body);
    await reloadDoc(act !== 'delete', true);
    toast(act === 'rotate' ? '已旋转 90°' : act === 'insert' ? '已添加空白页' : '已删除页面');
  } catch (err) {
    toast(err.message, true);
  } finally {
    setBusy(false);
  }
});

/* ------------------------------------------------------------ 历史 */

async function refreshHistory() {
  if (!state.docId) return;
  try {
    const d = await apiGet(`/api/info?doc=${state.docId}`);
    $('btnUndo').disabled = !d.canUndo;
    $('btnRedo').disabled = !d.canRedo;
    $('docStat').textContent = `${d.name} · ${d.pageCount} 页` + (d.opCount ? ` · ${d.opCount} 处修改` : '');
    if (d.pageCount !== state.pageCount) {
      state.pageCount = d.pageCount;
      $('pageCount').textContent = d.pageCount;
    }
  } catch (e) { /* ignore */ }
}

$('btnUndo').addEventListener('click', async () => {
  try {
    setBusy(true);
    const r = await apiPost('/api/undo', { doc: state.docId });
    if (!r.ok) { toast('没有可撤销的操作'); return; }
    await reloadDoc();
    toast('已撤销');
  } catch (e) {
    toast(e.message, true);
  } finally {
    setBusy(false);
  }
});

$('btnRedo').addEventListener('click', async () => {
  try {
    setBusy(true);
    const r = await apiPost('/api/redo', { doc: state.docId });
    if (!r.ok) { toast('没有可重做的操作'); return; }
    await reloadDoc();
    toast('已重做');
  } catch (e) {
    toast(e.message, true);
  } finally {
    setBusy(false);
  }
});

/* ------------------------------------------------------------ 导出 */

async function doExport() {
  if (!state.docId) return;
  try {
    setBusy(true);
    const r = await apiPost('/api/export', { doc: state.docId });
    toast('已导出：' + r.path);
    if (r.path) apiPost('/api/reveal', { path: r.path }).catch(() => {});
  } catch (e) {
    if (e.cancelled) return;
    if (/dialog|tk|保存/i.test(e.message)) await downloadFallback();
    else toast(e.message, true);
  } finally {
    setBusy(false);
  }
}

async function downloadFallback() {
  const r = await fetch('/api/download', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ doc: state.docId }),
  });
  if (!r.ok) { toast('导出失败', true); return; }
  const blob = await r.blob();
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = state.name.replace(/\.pdf$/i, '') + '_已编辑.pdf';
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  toast('已下载导出文件');
}

/** Ctrl+Shift+S：不弹保存框，直接覆盖到原文件同目录 */
async function quickExport() {
  if (!state.docId) return;
  try {
    setBusy(true);
    const r = await apiPost('/api/quickexport', { doc: state.docId });
    toast('已保存：' + r.path);
    apiPost('/api/reveal', { path: r.path }).catch(() => {});
  } catch (e) {
    toast(e.message, true);
  } finally {
    setBusy(false);
  }
}

/* ------------------------------------------------------------ 事件绑定 */

$('btnOpen').addEventListener('click', openViaDialog);
$('emptyOpen').addEventListener('click', openViaDialog);
$('filePdf').addEventListener('change', async (e) => {
  const f = e.target.files && e.target.files[0];
  e.target.value = '';
  if (f) await openViaFile(f);
});
$('btnExport').addEventListener('click', doExport);

document.addEventListener('keydown', (e) => {
  const mod = e.ctrlKey || e.metaKey;
  const k = e.key.toLowerCase();

  if (mod && k === 'o') { e.preventDefault(); openViaDialog(); return; }
  if (mod && k === 's') {
    e.preventDefault();
    if (!state.docId) return;
    if (e.shiftKey) quickExport();
    else doExport();
    return;
  }
  if (mod && k === 'f') { e.preventDefault(); if (state.docId) toggleFind(true); return; }
  if (mod && k === 'y') { e.preventDefault(); if (state.docId && !state.editing) $('btnRedo').click(); return; }
  if (mod && k === 'z') {
    e.preventDefault();
    if (!state.docId || state.editing) return;
    if (e.shiftKey) $('btnRedo').click();
    else $('btnUndo').click();
    return;
  }
  if (e.key === 'Escape') {
    if (mosaic.on) { setMosaicMode(false); return; }
    if (state.editing) { e.preventDefault(); cancelEdit(); return; }
    if (!$('findbar').hidden) { toggleFind(false); return; }
  }

  if (state.editing) return;
  const tag = (e.target.tagName || '').toLowerCase();
  if (tag === 'input' || tag === 'textarea' || tag === 'select') return;

  if ((e.key === 'Delete' || e.key === 'Backspace') && (state.selected || state.selectedImage)) {
    e.preventDefault();
    if (state.selectedImage) $('btnDelImage').click();
    else $('btnDelete').click();
    return;
  }

  // 选中文字后直接敲键就改字，和 Word / 微信一样，不用先双击
  if (state.selected && !mod && !e.altKey && e.key.length === 1) {
    const it = findItem(state.selected);
    if (!it) return;
    e.preventDefault();
    startEdit(it);
    const ta = state.editing && state.editing.ta;
    if (ta) {
      ta.value = e.key;
      ta.dataset.caret = String(e.key.length);
      autoGrow();
    }
    return;
  }

  if (state.selected && ['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight'].includes(e.key)) {
    e.preventDefault();
    const step = e.shiftKey ? 10 : 1;
    const it = findItem(state.selected);
    if (!it) return;
    const op = state.opMap.get(it.id);
    const off = (op && op.offset) || [0, 0];
    const dx = e.key === 'ArrowLeft' ? -step : e.key === 'ArrowRight' ? step : 0;
    const dy = e.key === 'ArrowUp' ? -step : e.key === 'ArrowDown' ? step : 0;
    applyItemOp(it, { offset: [off[0] + dx, off[1] + dy] });
    return;
  }

  if (!state.selected && (e.key === 'PageDown' || e.key === 'PageUp')) {
    e.preventDefault();
    gotoPage(state.cur + (e.key === 'PageDown' ? 1 : -1));
  }
});

let dragDepth = 0;
window.addEventListener('dragenter', (e) => { e.preventDefault(); dragDepth++; $('dropzone').classList.add('show'); });
window.addEventListener('dragover', (e) => { e.preventDefault(); });
window.addEventListener('dragleave', () => { dragDepth--; if (dragDepth <= 0) { dragDepth = 0; $('dropzone').classList.remove('show'); } });
window.addEventListener('drop', (e) => {
  e.preventDefault();
  dragDepth = 0;
  $('dropzone').classList.remove('show');
  const f = e.dataTransfer.files && e.dataTransfer.files[0];
  if (f) openViaFile(f);
});

let resizeTimer = null;
window.addEventListener('resize', () => {
  if (!state.docId) return;
  clearTimeout(resizeTimer);
  resizeTimer = setTimeout(() => fitToWidth(), 240);
});

/* ------------------------------------------------------------ 马赛克涂抹 */
const mosaic = {
  on: false,
  drawing: false,
  mode: 'brush',   // brush | rect
  pts: [],         // 屏幕坐标轨迹（笔刷）
  rect: null,      // 矩形选区 {x0,y0,x1,y1}（屏幕像素）
  sizePx: 46,      // 笔刷直径（屏幕像素）
  blockPt: 8,      // 马赛克块大小（PDF 点）
  preview: document.createElement('canvas'), // 预览画布（按页面真实像素块渲染）
  previewCtx: null,
};

/** 屏幕像素 → PDF 点 的比例，用页面图像的实际显示宽度换算 */
function mosaicScale() {
  const img = $('pageImg');
  const pw = (state.pages[state.cur] || [595])[0];
  return img.clientWidth ? img.clientWidth / pw : pxPerPt();
}

function sizeMosaicCanvas() {
  const cv = $('mosaicCanvas');
  const img = $('pageImg');
  const w = img.clientWidth;
  const h = img.clientHeight;
  if (!w || !h) return;
  const dpr = Math.min(2, window.devicePixelRatio || 1);
  cv.width = Math.round(w * dpr);
  cv.height = Math.round(h * dpr);
  cv.style.width = w + 'px';
  cv.style.height = h + 'px';
  const ctx = cv.getContext('2d');
  ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
  ctx.imageSmoothingEnabled = false;
  mosaic.preview.width = Math.round(w * dpr);
  mosaic.preview.height = Math.round(h * dpr);
  mosaic.previewCtx = mosaic.preview.getContext('2d');
  mosaic.previewCtx.setTransform(dpr, 0, 0, dpr, 0, 0);
  mosaic.previewCtx.imageSmoothingEnabled = false;
}

/**
 * 用与导出同一套算法画预览：
 *  - 整页按统一像素网格量化，1 块 = blockPt 个 PDF 点，块内取平均、块间锐利；
 *  - 块网格锚定页面原点（0,0），与后端 _mosaic_render 一致；
 *  - 笔刷/矩形只决定「哪些块被打码」，边界沿块走。
 */
function redrawMosaic() {
  const cv = $('mosaicCanvas');
  const img = $('pageImg');
  const pts = mosaic.pts;
  const W = img.clientWidth;
  const H = img.clientHeight;
  if (!W || !H) return;

  const ctx = cv.getContext('2d');
  ctx.save();
  ctx.setTransform(1, 0, 0, 1, 0, 0);
  ctx.clearRect(0, 0, cv.width, cv.height);
  ctx.restore();
  if (!img.naturalWidth) return;

  const hasBrush = mosaic.mode === 'brush' && pts.length > 0;
  const hasRect = mosaic.mode === 'rect' && mosaic.rect;
  if (!hasBrush && !hasRect) return;

  const s = mosaicScale();                            // 屏幕 px / pt
  const blockCss = Math.max(2, mosaic.blockPt * s);   // 一个马赛克块的 CSS px
  // 用 ceil：每块严格等于 blockCss（右侧/底部允许被页面边界裁掉半块），
  // 与后端「块网格锚定页面原点」一致，预览和导出不会越到后面越错位
  const nx = Math.max(1, Math.ceil(W / blockCss));
  const ny = Math.max(1, Math.ceil(H / blockCss));

  // 1) 整页块平均：缩到块分辨率（浏览器高质量下采样≈面积平均）
  const small = document.createElement('canvas');
  small.width = nx;
  small.height = ny;
  const sc = small.getContext('2d');
  sc.imageSmoothingEnabled = true;
  sc.imageSmoothingQuality = 'high';
  sc.drawImage(img, 0, 0, img.naturalWidth, img.naturalHeight, 0, 0, nx, ny);

  // 2) 计算涉及的块范围（只重绘这些块）
  let bx0 = nx, by0 = ny, bx1 = -1, by1 = -1;
  if (hasRect) {
    const r = mosaic.rect;
    bx0 = Math.floor(Math.min(r.x0, r.x1) / blockCss);
    by0 = Math.floor(Math.min(r.y0, r.y1) / blockCss);
    bx1 = Math.ceil(Math.max(r.x0, r.x1) / blockCss);
    by1 = Math.ceil(Math.max(r.y0, r.y1) / blockCss);
  }
  if (hasBrush) {
    const rad = mosaic.sizePx / 2;
    for (const p of pts) {
      bx0 = Math.min(bx0, Math.floor((p.x - rad) / blockCss));
      by0 = Math.min(by0, Math.floor((p.y - rad) / blockCss));
      bx1 = Math.max(bx1, Math.ceil((p.x + rad) / blockCss));
      by1 = Math.max(by1, Math.ceil((p.y + rad) / blockCss));
    }
  }
  bx0 = Math.max(0, bx0); by0 = Math.max(0, by0);
  bx1 = Math.min(nx, bx1); by1 = Math.min(ny, by1);
  if (bx1 <= bx0 || by1 <= by0) return;

  // 3) 块分辨率遮罩：块中心被覆盖才打码 → 边界沿块走
  const mask = document.createElement('canvas');
  mask.width = nx;
  mask.height = ny;
  const mc = mask.getContext('2d');
  mc.fillStyle = '#fff';
  if (hasRect) {
    const x0 = Math.min(mosaic.rect.x0, mosaic.rect.x1);
    const y0 = Math.min(mosaic.rect.y0, mosaic.rect.y1);
    const x1 = Math.max(mosaic.rect.x0, mosaic.rect.x1);
    const y1 = Math.max(mosaic.rect.y0, mosaic.rect.y1);
    // 与后端一致：矩形选区向外对齐到整块（覆盖到的块全部打码，边界整齐）
    const gx0 = Math.floor(x0 / blockCss);
    const gy0 = Math.floor(y0 / blockCss);
    const gx1 = Math.ceil(x1 / blockCss) - 1;
    const gy1 = Math.ceil(y1 / blockCss) - 1;
    for (let by = gy0; by <= gy1; by++) {
      for (let bx = gx0; bx <= gx1; bx++) {
        if (bx >= 0 && by >= 0 && bx < nx && by < ny) mc.fillRect(bx, by, 1, 1);
      }
    }
  } else {
    // 笔刷：与后端同一判据——块内被圆覆盖过半（4×4 采样 ≥8/16）才打码
    const rBlk = mosaic.sizePx / 2 / blockCss;
    for (const p of pts) {
      const cx = p.x / blockCss, cy = p.y / blockCss;
      const bx0i = Math.max(0, Math.floor(cx - rBlk));
      const bx1i = Math.min(nx - 1, Math.ceil(cx + rBlk));
      const by0i = Math.max(0, Math.floor(cy - rBlk));
      const by1i = Math.min(ny - 1, Math.ceil(cy + rBlk));
      for (let by = by0i; by <= by1i; by++) {
        for (let bx = bx0i; bx <= bx1i; bx++) {
          let hit = 0;
          for (let sy = 0; sy < 4; sy++) {
            for (let sx = 0; sx < 4; sx++) {
              const dx = bx + (sx + 0.5) / 4 - cx;
              const dy = by + (sy + 0.5) / 4 - cy;
              if (dx * dx + dy * dy <= rBlk * rBlk) hit++;
            }
          }
          if (hit >= 8) mc.fillRect(bx, by, 1, 1);
        }
      }
    }
  }

  // 4) 把块平均结果放大铺到预览画布，再用遮罩裁剪
  const tmp = mosaic.preview;
  const tctx = mosaic.previewCtx;
  const dpr = Math.min(2, window.devicePixelRatio || 1);
  tctx.save();
  tctx.setTransform(1, 0, 0, 1, 0, 0);
  tctx.clearRect(0, 0, tmp.width, tmp.height);
  tctx.restore();
  tctx.imageSmoothingEnabled = false;
  tctx.drawImage(small, bx0, by0, bx1 - bx0, by1 - by0,
    bx0 * blockCss, by0 * blockCss, (bx1 - bx0) * blockCss, (by1 - by0) * blockCss);

  const scaledMask = document.createElement('canvas');
  scaledMask.width = tmp.width;
  scaledMask.height = tmp.height;
  const smc = scaledMask.getContext('2d');
  smc.imageSmoothingEnabled = false;
  smc.setTransform(dpr, 0, 0, dpr, 0, 0);
  smc.drawImage(mask, 0, 0, nx, ny, 0, 0, nx * blockCss, ny * blockCss);

  tctx.save();
  tctx.setTransform(1, 0, 0, 1, 0, 0);
  tctx.globalCompositeOperation = 'destination-in';
  tctx.drawImage(scaledMask, 0, 0);
  tctx.globalCompositeOperation = 'source-over';
  tctx.restore();

  // 5) 铺到显示画布
  ctx.save();
  ctx.setTransform(1, 0, 0, 1, 0, 0);
  ctx.drawImage(tmp, 0, 0);
  ctx.restore();
}

function addMosaicPoint(clientX, clientY) {
  const cv = $('mosaicCanvas');
  const box = cv.getBoundingClientRect();
  const x = clientX - box.left;
  const y = clientY - box.top;
  if (x < 0 || y < 0 || x > box.width || y > box.height) return;
  const last = mosaic.pts[mosaic.pts.length - 1];
  if (last && Math.hypot(x - last.x, y - last.y) < 2) return;
  mosaic.pts.push({ x, y });
  redrawMosaic();
}

function clearMosaicPreview() {
  const cv = $('mosaicCanvas');
  const ctx = cv.getContext('2d');
  ctx.save(); ctx.setTransform(1, 0, 0, 1, 0, 0);
  ctx.clearRect(0, 0, cv.width, cv.height); ctx.restore();
}

async function commitMosaic() {
  const pts = mosaic.pts.slice();
  const rect = mosaic.rect ? { ...mosaic.rect } : null;
  const mode = mosaic.mode;
  mosaic.pts = [];
  mosaic.rect = null;
  $('mosaicRect').hidden = true;
  const s = mosaicScale();
  let op = null;
  if (mode === 'rect' && rect) {
    const x0 = Math.min(rect.x0, rect.x1) / s;
    const y0 = Math.min(rect.y0, rect.y1) / s;
    const x1 = Math.max(rect.x0, rect.x1) / s;
    const y1 = Math.max(rect.y0, rect.y1) / s;
    if (x1 - x0 < 1 || y1 - y0 < 1) { clearMosaicPreview(); return; }
    op = { type: 'mosaic', mode: 'rect', page: state.cur, rect: [x0, y0, x1, y1], block: mosaic.blockPt };
  } else if (pts.length) {
    const r = mosaic.sizePx / 2 / s;
    const strokes = pts.map((p) => ({ x: p.x / s, y: p.y / s, r }));
    op = { type: 'mosaic', mode: 'brush', page: state.cur, strokes, block: mosaic.blockPt };
  }
  if (!op) { clearMosaicPreview(); return; }
  clearMosaicPreview();
  setBusy(true);
  try {
    await apiPost('/api/edit', { doc: state.docId, op });
    await renderPage();
    refreshHistory();
  } catch (e) {
    toast('马赛克失败：' + e.message, true);
  } finally {
    setBusy(false);
    if (mosaic.on) sizeMosaicCanvas();
  }
}

function updateBrushRing(clientX, clientY) {
  const ring = $('brushRing');
  if (!mosaic.on || mosaic.mode !== 'brush') { ring.hidden = true; return; }
  const pg = $('page').getBoundingClientRect();
  const size = mosaic.sizePx;
  ring.style.width = size + 'px';
  ring.style.height = size + 'px';
  ring.style.left = (clientX - pg.left) + 'px';
  ring.style.top = (clientY - pg.top) + 'px';
  ring.hidden = false;
}

function updateMosaicRectBox(clientX, clientY) {
  if (!mosaic.rect) return;
  const cv = $('mosaicCanvas');
  const box = cv.getBoundingClientRect();
  const x1 = Math.max(0, Math.min(box.width, clientX - box.left));
  const y1 = Math.max(0, Math.min(box.height, clientY - box.top));
  mosaic.rect.x1 = x1;
  mosaic.rect.y1 = y1;
  const el = $('mosaicRect');
  const x0 = Math.min(mosaic.rect.x0, x1);
  const y0 = Math.min(mosaic.rect.y0, y1);
  el.hidden = false;
  el.style.left = x0 + 'px';
  el.style.top = y0 + 'px';
  el.style.width = Math.abs(x1 - mosaic.rect.x0) + 'px';
  el.style.height = Math.abs(y1 - mosaic.rect.y0) + 'px';
  redrawMosaic();
}

function setMosaicMode(on) {
  mosaic.on = !!on;
  $('btnMosaic').classList.toggle('active', mosaic.on);
  $('page').classList.toggle('mosaic-mode', mosaic.on);
  $('mosaicCanvas').hidden = !mosaic.on;
  $('mosaicBar').hidden = !mosaic.on;
  $('brushRing').hidden = !mosaic.on || mosaic.mode !== 'brush';
  $('mosaicRect').hidden = true;
  if (mosaic.on) {
    if (state.editing) cancelEdit();
    selectSpan(null);
    sizeMosaicCanvas();
    applyMosaicToolUI();
  } else {
    mosaic.pts = [];
    mosaic.rect = null;
  }
}

function applyMosaicToolUI() {
  document.querySelectorAll('#mbTool button').forEach((b) => {
    b.classList.toggle('on', b.dataset.tool === mosaic.mode);
  });
  $('mosaicBar').dataset.tool = mosaic.mode;
  $('mosaicCanvas').style.cursor = mosaic.mode === 'rect' ? 'cell' : 'crosshair';
  $('brushRing').hidden = !mosaic.on || mosaic.mode !== 'brush';
  $('mosaicRect').hidden = true;
  if (mosaic.mode === 'brush') mosaic.rect = null;
  else mosaic.pts = [];
  clearMosaicPreview();
}

$('btnMosaic').addEventListener('click', () => setMosaicMode(!mosaic.on));

$('mbTool').addEventListener('click', (e) => {
  const b = e.target.closest('button');
  if (!b) return;
  mosaic.mode = b.dataset.tool === 'rect' ? 'rect' : 'brush';
  applyMosaicToolUI();
});

$('mbSize').addEventListener('input', (e) => {
  mosaic.sizePx = Number(e.target.value) || 46;
  $('mbSizeVal').textContent = String(mosaic.sizePx);
  if (mosaic.pts.length) redrawMosaic();
  if (mosaic.on) updateBrushRing(e.clientX, e.clientY);
});

$('mbBlock').addEventListener('input', (e) => {
  mosaic.blockPt = Number(e.target.value) || 8;
  $('mbBlockVal').textContent = String(mosaic.blockPt);
  redrawMosaic();
});

$('mosaicCanvas').addEventListener('mousedown', (e) => {
  if (!mosaic.on || e.button !== 0) return;
  e.preventDefault();
  if (mosaic.mode === 'rect') {
    const cv = $('mosaicCanvas');
    const box = cv.getBoundingClientRect();
    const x = Math.max(0, Math.min(box.width, e.clientX - box.left));
    const y = Math.max(0, Math.min(box.height, e.clientY - box.top));
    mosaic.rect = { x0: x, y0: y, x1: x, y1: y };
    mosaic.drawing = true;
    updateMosaicRectBox(e.clientX, e.clientY);
    return;
  }
  mosaic.drawing = true;
  mosaic.pts = [];
  addMosaicPoint(e.clientX, e.clientY);
});

window.addEventListener('mousemove', (e) => {
  if (!mosaic.drawing) return;
  if (mosaic.mode === 'rect') { updateMosaicRectBox(e.clientX, e.clientY); return; }
  addMosaicPoint(e.clientX, e.clientY);
});

window.addEventListener('mouseup', () => {
  if (!mosaic.drawing) return;
  mosaic.drawing = false;
  if (mosaic.mode === 'rect') {
    const r = mosaic.rect;
    if (!r || Math.abs(r.x1 - r.x0) < 4 || Math.abs(r.y1 - r.y0) < 4) {
      mosaic.rect = null;
      $('mosaicRect').hidden = true;
      clearMosaicPreview();
      return;
    }
  }
  commitMosaic();
});

$('mosaicCanvas').addEventListener('mousemove', (e) => {
  updateBrushRing(e.clientX, e.clientY);
});

$('mosaicCanvas').addEventListener('mouseleave', () => {
  $('brushRing').hidden = true;
});

$('mosaicCanvas').addEventListener('wheel', (e) => {
  if (!mosaic.on) return;
  e.preventDefault();
  if (mosaic.mode === 'brush') {
    mosaic.sizePx = Math.max(12, Math.min(240, mosaic.sizePx + (e.deltaY < 0 ? 8 : -8)));
    $('mbSize').value = mosaic.sizePx;
    $('mbSizeVal').textContent = String(mosaic.sizePx);
    if (mosaic.pts.length) redrawMosaic();
    updateBrushRing(e.clientX, e.clientY);
  } else {
    mosaic.blockPt = Math.max(3, Math.min(40, mosaic.blockPt + (e.deltaY < 0 ? 1 : -1)));
    $('mbBlock').value = mosaic.blockPt;
    $('mbBlockVal').textContent = String(mosaic.blockPt);
    redrawMosaic();
  }
}, { passive: false });


$('zoomLabel').textContent = '100%';
floatArt();

/* 双击 PDF / 拖到 exe 图标上启动时，URL 会带 file 参数，直接打开 */
(async function openFromQuery() {
  const q = new URLSearchParams(location.search);
  const file = q.get('file');
  if (!file) return;
  setBusy(true);
  try {
    const d = await apiPost('/api/openlocal', { path: file });
    await adoptDocument(d);
  } catch (e) {
    toast('无法打开该文件：' + e.message, true);
  } finally {
    setBusy(false);
  }
})();
