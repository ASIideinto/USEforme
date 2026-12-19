/* 审阅文本汇总工作台 - 前端逻辑 */
const state = {
  files: [],
  selected: new Set(),
  active: null,
  summaries: {},
  records: [],
  filter: 'all',
  search: '',
  selectedKey: null,
  previews: new Map(),
  zoom: 1,
  autoScale: 1,
  compare: null,
  compareFilter: 'all',
  diff: null,
  diffFilter: 'all',
  revMode: 'markup',
  similarLevel: 'standard',
  dispositions: loadDispositions(),
  audit: {},
  classifications: {},   // {file: {shapeId: category}} manual overrides
  editingShape: null,    // {page, shapeId, category, x, y} while the category popover is open
  pendingMerge: null,    // docx names awaiting confirmation in the merge preview modal
  templates: [],         // saved eddx category templates
  currentPv: null,       // preview payload currently rendered (docx comment authoring)
  pendingCommentSelection: null, // {file, paragraph, start, end, text} from a docx selection
  pendingComment: null,  // selection awaiting the new-comment modal
};

const $ = (sel, root = document) => root.querySelector(sel);

/* ---------- disposition persistence (review workflow state) ---------- */
const DISPO_STORE_KEY = 'reviewhub.dispositions.v1';

function loadDispositions() {
  try {
    const raw = localStorage.getItem(DISPO_STORE_KEY);
    const data = raw ? JSON.parse(raw) : {};
    return data && typeof data === 'object' && !Array.isArray(data) ? data : {};
  } catch (_) {
    return {};
  }
}

function saveDispositions() {
  try {
    localStorage.setItem(DISPO_STORE_KEY, JSON.stringify(state.dispositions));
  } catch (_) { /* storage disabled (private mode / quota) */ }
}

function inlineApi(path) {
  const data = window.__INLINE__;
  const [p, qs] = path.split('?');
  const params = new URLSearchParams(qs || '');
  if (p === '/api/files') return Promise.resolve({ files: data.files || [] });
  if (p === '/api/extract') {
    const names = params.getAll('files');
    const recs = (data.records || []).filter(r => !names.length || names.includes(r.file));
    const sums = (data.summaries || []).filter(s => !names.length || names.includes(s.name));
    return Promise.resolve({ files: sums, records: recs });
  }
  if (p === '/api/preview') {
    const name = params.get('file') || '';
    const pv = (data.previews || {})[name];
    return pv ? Promise.resolve(pv) : Promise.reject(new Error('离线快照中未包含该文件的预览数据'));
  }
  if (p === '/api/compare') {
    if (data.compare) return Promise.resolve(data.compare);
    return Promise.reject(new Error('该离线快照未包含文档对比数据（导出时需勾选至少两份 Word 文档）'));
  }
  if (p === '/api/diff') {
    return Promise.reject(new Error('离线快照不支持文本对比，请使用本地工作台服务'));
  }
  return Promise.reject(new Error('离线快照不支持该操作，请使用本地工作台服务'));
}

async function api(path, options) {
  if (window.__INLINE__) return inlineApi(path);
  const res = await fetch(path, options);
  if (!res.ok) {
    let msg = `请求失败 (${res.status})`;
    try {
      const data = await res.json();
      if (data.detail) msg = typeof data.detail === 'string' ? data.detail : JSON.stringify(data.detail);
    } catch (_) {}
    throw new Error(msg);
  }
  return res.json();
}

function toast(msg) {
  const el = $('#toast');
  el.textContent = msg;
  el.classList.add('show');
  clearTimeout(toast._t);
  toast._t = setTimeout(() => el.classList.remove('show'), 2600);
}

function filenameFromDisposition(header) {
  if (!header) return '';
  const star = /filename\*=utf-8''([^;]+)/i.exec(header);
  if (star) {
    try { return decodeURIComponent(star[1].trim().replace(/^"|"$/g, '')); } catch (_) {}
  }
  const plain = /filename="?([^";]+)"?/i.exec(header);
  return plain ? plain[1] : '';
}

function saveBlob(blob, name) {
  const objUrl = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = objUrl;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(objUrl), 4000);
}

function dataUrlToBlob(dataUrl) {
  const [head, b64] = String(dataUrl).split(',');
  const mime = (/data:([^;]+)/.exec(head) || [])[1] || 'application/octet-stream';
  const bin = atob(b64 || '');
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return new Blob([bytes], { type: mime });
}

/* Fetch the generated export into memory first, then download it as a blob.
   Retries once on network errors / empty bodies so an aborted stream (the old
   IncompleteRead problem) does not surface to the user as a 0-byte download. */
async function downloadFromUrl(url, fallbackName, onResponse) {
  let lastErr;
  for (let attempt = 0; attempt < 2; attempt++) {
    try {
      const res = await fetch(url, { cache: 'no-store' });
      if (!res.ok) {
        let msg = `导出失败 (${res.status})`;
        try {
          const data = await res.json();
          if (data.detail) msg = typeof data.detail === 'string' ? data.detail : JSON.stringify(data.detail);
        } catch (_) {}
        const err = new Error(msg);
        err.retryable = res.status >= 500;
        throw err;
      }
      if (onResponse) { try { onResponse(res); } catch (_) {} }
      const blob = await res.blob();
      if (!blob.size) {
        const err = new Error('导出文件为空');
        err.retryable = true;
        throw err;
      }
      const name = filenameFromDisposition(res.headers.get('Content-Disposition')) || fallbackName;
      saveBlob(blob, name);
      return name;
    } catch (e) {
      lastErr = e;
      if (e && e.retryable === false) break;
      if (attempt === 0) await new Promise(r => setTimeout(r, 400));
    }
  }
  throw lastErr;
}

function normalizeHex(value) {
  if (!value) return null;
  let v = String(value).trim().replace(/^#/, '').toLowerCase();
  if (/^[0-9a-f]{8}$/.test(v)) v = v.slice(2);
  return /^[0-9a-f]{6}$/.test(v) ? '#' + v : null;
}

function isRed(value) {
  const c = normalizeHex(value);
  if (!c) return false;
  const r = parseInt(c.slice(1, 3), 16), g = parseInt(c.slice(3, 5), 16), b = parseInt(c.slice(5, 7), 16);
  return r >= 120 && r - g >= 60 && r - b >= 60 && g <= 110 && b <= 110;
}

/* ---------- files ---------- */
async function loadFiles() {
  const data = await api('/api/files');
  state.files = data.files || [];
}

function fmtSize(n) {
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`;
  return `${(n / 1024 / 1024).toFixed(1)} MB`;
}

function renderFiles() {
  const box = $('#fileList');
  box.innerHTML = '';
  $('#fileCount').textContent = `${state.files.length} 个文件`;
  if (!state.files.length) {
    box.innerHTML = '<div class="empty" style="padding:24px 8px">暂无文件，点击右上角上传</div>';
    return;
  }
  for (const f of state.files) {
    const item = document.createElement('div');
    item.className = 'file-item' + (f.name === state.active ? ' active' : '');
    const cb = document.createElement('input');
    cb.type = 'checkbox';
    cb.checked = state.selected.has(f.name);
    cb.addEventListener('click', (ev) => ev.stopPropagation());
    cb.addEventListener('change', async () => {
      if (cb.checked) state.selected.add(f.name); else state.selected.delete(f.name);
      await refreshAll();
    });
    const meta = document.createElement('div');
    meta.className = 'file-meta';
    const name = document.createElement('div');
    name.className = 'file-name';
    const badge = document.createElement('span');
    badge.className = 'ext-badge ' + f.ext.replace('.', '');
    badge.textContent = f.ext.replace('.', '');
    name.appendChild(badge);
    name.appendChild(document.createTextNode(f.name));
    const sub = document.createElement('div');
    sub.className = 'file-sub';
    const sum = state.summaries[f.name];
    sub.textContent = sum
      ? (sum.supported
          ? `${fmtSize(f.size)} · ${sum.recordCount} 条 · 标红 ${sum.markedCount}` + (sum.commentCount ? ` · 批注 ${sum.commentCount}` : '') + (sum.revisionCount ? ` · 修订 ${sum.revisionCount}` : '')
          : `${fmtSize(f.size)} · 待接入`)
      : fmtSize(f.size);
    meta.appendChild(name);
    meta.appendChild(sub);
    item.appendChild(cb);
    item.appendChild(meta);
    // 仅在线工作台、且为用户上传的文件（source === 'uploads'）可删除；
    // 内置示例与离线快照只读。
    if (!window.__INLINE__ && f.source === 'uploads') {
      const del = document.createElement('button');
      del.className = 'file-del';
      del.type = 'button';
      del.title = '删除该文件';
      del.textContent = '×';
      del.addEventListener('click', async (ev) => {
        ev.stopPropagation();
        if (!confirm(`确定删除文件「${f.name}」吗？此操作不可恢复。`)) return;
        try {
          await api('/api/delete?file=' + encodeURIComponent(f.name), { method: 'DELETE' });
          state.selected.delete(f.name);
          state.previews.delete(f.name);
          delete state.summaries[f.name];
          if (state.active === f.name) state.active = null;
          await loadFiles();
          await refreshAll();
          toast('已删除：' + f.name);
        } catch (e) {
          toast('删除失败：' + e.message);
        }
      });
      item.appendChild(del);
    }
    item.addEventListener('click', async () => {
      if (!state.selected.has(f.name)) state.selected.add(f.name);
      state.active = f.name;
      await refreshAll();
    });
    box.appendChild(item);
  }
}

/* ---------- extract ---------- */
function selectedNames() {
  return state.files.filter(f => state.selected.has(f.name)).map(f => f.name);
}

function qsFiles(names) {
  const p = new URLSearchParams();
  for (const n of names) p.append('files', n);
  return p.toString();
}

async function refreshAll() {
  const names = selectedNames();
  let data;
  if (!names.length) {
    state.records = [];
    state.summaries = {};
  } else {
    data = await api('/api/extract?' + qsFiles(names) + '&similar=' + state.similarLevel);
    state.records = data.records || [];
    state.audit = data.audit || {};
    state.summaries = {};
    for (const s of data.files || []) state.summaries[s.name] = s;
  }
  // Keep the current file only while it is still selected: unchecking the
  // active file should fall back to the first selected one, otherwise the
  // record list filters everything out (0 / 0 条).
  const activeStillSelected = !names.length || names.includes(state.active);
  if (!state.active || !state.files.some(f => f.name === state.active) || !activeStillSelected) {
    state.active = names[0] || (state.files[0] && state.files[0].name) || null;
  }
  if (state.active && !window.__INLINE__) await loadClassifications();
  renderFiles();
  renderRecords();
  if (state.active) await renderPreview(state.active);
  else clearPreview('选择左侧文件查看预览');
}

async function loadClassifications() {
  if (window.__INLINE__) return;
  try {
    const d = await api('/api/classifications?file=' + encodeURIComponent(state.active));
    state.classifications[state.active] = d.classifications || {};
  } catch (_) {
    state.classifications[state.active] = {};
  }
}

/* ---------- preview ---------- */
function clearPreview(text) {
  const wrap = $('#previewWrap');
  wrap.innerHTML = '';
  const div = document.createElement('div');
  div.className = 'empty';
  div.textContent = text || '暂无可预览内容';
  wrap.appendChild(div);
  $('#previewTitle').textContent = '预览';
}

async function getPreview(name) {
  if (!state.previews.has(name)) {
    const p = api('/api/preview?file=' + encodeURIComponent(name));
    state.previews.set(name, p);
    try { state.previews.set(name, await p); } catch (e) { state.previews.delete(name); throw e; }
  }
  return await state.previews.get(name);
}

function renderPreview(name) {
  state.currentPv = null;
  hideSelBtn();
  return getPreview(name).then((pv) => {
    const wrap = $('#previewWrap');
    wrap.innerHTML = '';
    const title = $('#previewTitle');
    const revBox = $('#revMode');
    if (revBox) revBox.hidden = !(pv.type === 'docx' && pv.supported !== false);
    if (!pv.supported) {
      const div = document.createElement('div');
      div.className = 'empty';
      div.textContent = pv.message || '该格式将在后续版本接入';
      wrap.appendChild(div);
      title.textContent = `${pv.name} · 待接入`;
      return;
    }
    if (pv.type === 'pdf') {
      renderPdfPreview(pv, wrap, title);
      return;
    }
    if (pv.type === 'docx') {
      renderDocxPreview(pv, wrap, title);
      return;
    }
    if (!pv.pages || !pv.pages.length) {
      clearPreview('文件没有可预览的页面');
      return;
    }
    title.textContent = `${pv.name} · 共 ${pv.pages.length} 页`;

    // bbox over all pages to compute shared fit scale
    let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
    for (const pg of pv.pages) {
      for (const s of pg.shapes) {
        if (![s.x, s.y, s.w, s.h].every(Number.isFinite)) continue;
        minX = Math.min(minX, s.x); minY = Math.min(minY, s.y);
        maxX = Math.max(maxX, s.x + s.w); maxY = Math.max(maxY, s.y + s.h);
      }
    }
    if (!Number.isFinite(minX)) { clearPreview('文件中没有可绘制的形状'); return; }
    const pad = 30;
    const pageW = maxX - minX + pad * 2;
    const pageH = maxY - minY + pad * 2;
    const availW = Math.max(320, wrap.clientWidth - 44);
    // 大画布（如思维导图）若按宽度硬缩到极小，文字会挤成一团无法辨认。
    // 因此设一个可读性下限，超出部分交给 preview-wrap 滚动 + 用户缩放。
    const fit = Math.max(0.35, Math.min(1.6, availW / pageW));
    state.autoScale = fit;
    const scale = fit * state.zoom;
    $('#zoomLabel').textContent = Math.round(scale * 100) + '%';

    for (const pg of pv.pages) {
      const canvas = document.createElement('div');
      canvas.className = 'page-canvas';
      canvas.dataset.page = String(pg.page);
      canvas.style.width = Math.round(pageW * scale) + 'px';
      canvas.style.height = Math.round(pageH * scale) + 'px';
      canvas.style.marginBottom = '18px';

      // connectors svg
      const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
      svg.setAttribute('class', 'connectors');
      svg.setAttribute('width', Math.round(pageW * scale));
      svg.setAttribute('height', Math.round(pageH * scale));
      const defs = document.createElementNS('http://www.w3.org/2000/svg', 'defs');
      defs.innerHTML = '<marker id="arrow" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse"><path d="M 0 0 L 10 5 L 0 10 z" fill="#101843"/></marker>';
      svg.appendChild(defs);

      const nodeFrag = document.createDocumentFragment();
      for (const s of pg.shapes) {
        if (s.kind === 'connector') {
          if (s.points && s.points.length >= 2) {
            const line = document.createElementNS('http://www.w3.org/2000/svg', 'line');
            const [p1, p2] = s.points;
            line.setAttribute('x1', (p1[0] - minX + pad) * scale);
            line.setAttribute('y1', (p1[1] - minY + pad) * scale);
            line.setAttribute('x2', (p2[0] - minX + pad) * scale);
            line.setAttribute('y2', (p2[1] - minY + pad) * scale);
            line.setAttribute('stroke', s.line || '#333');
            line.setAttribute('stroke-width', Math.max(1, (s.lineWidth || 1) * scale * 0.75));
            if (s.dash) line.setAttribute('stroke-dasharray', s.dash);
            line.setAttribute('marker-end', 'url(#arrow)');
            svg.appendChild(line);
          }
          continue;
        }
        const el = document.createElement('div');
        el.className = 'node' + (s.type === 'TextBlock' ? ' textblock' : '');
        el.dataset.shapeId = s.id;
        el.dataset.page = String(pg.page);
        el.style.left = ((s.x - minX + pad) * scale) + 'px';
        el.style.top = ((s.y - minY + pad) * scale) + 'px';
        el.style.width = Math.max(1, s.w * scale) + 'px';
        el.style.height = Math.max(1, s.h * scale) + 'px';
        if (s.fill) el.style.background = s.fill;
        if (s.hasLine && s.line) {
          el.style.border = `1px solid ${s.line}`;
          if (s.dash) el.style.borderStyle = 'dashed';
        }
        if (s.type === 'Ellipse') el.style.borderRadius = '50%';
        else if (s.type === 'Shape') el.style.borderRadius = Math.min(8, Math.max(2, s.h * scale * 0.14)) + 'px';
        else if (s.type === 'TextBlock') el.style.borderRadius = '0';
        else el.style.borderRadius = '4px';
        el.style.padding = Math.max(2, 4 * scale) + 'px';
        // Low-confidence auto category (fuzzy colour match / built-in fallback):
        // yellow dashed outline + tooltip so a human can double-check it.
        if (s.categorySource === 'near' || s.categorySource === 'default' || s.categorySource === 'shared-near') {
          el.classList.add('low-conf');
          const why = s.categorySource === 'near' ? '近似颜色匹配'
            : s.categorySource === 'shared-near' ? '共用图例的近似颜色匹配'
            : '内置默认图例（该文件未识别到图例）';
          el.title = `分类：${s.category || '未分类'}（${why}，低置信度，建议复核）`;
        }
        renderRunsInto(el, (s.blocks || []).map(b => b.paragraphs), { maxFont: 22 });

        if (s.text || s.fill) {
          el.addEventListener('click', (ev) => onShapeClick(pg.page, s.id, ev));
        }
        nodeFrag.appendChild(el);
      }

      canvas.appendChild(svg);
      canvas.appendChild(nodeFrag);
      wrap.appendChild(canvas);
    }

    // restore selected highlight
    if (state.selectedKey) {
      const rec = state.records.find(r => r.key === state.selectedKey);
      if (rec && rec.file === name) markShapeSelected(rec, false);
    }
  }).catch((e) => {
    clearPreview('预览加载失败：' + e.message);
  });
}

function pdfPageSrc(name, page) {
  const inline = window.__INLINE__;
  const hit = inline && inline.pdfImages && inline.pdfImages[name] && inline.pdfImages[name][String(page)];
  if (hit) return hit;
  return `/api/pdf_page?file=${encodeURIComponent(name)}&page=${page}&scale=2`;
}

function renderPdfPreview(pv, wrap, title) {
  const pages = pv.pdfPages || [];
  title.textContent = `${pv.name} · PDF · 共 ${pages.length} 页`;
  $('#zoomLabel').textContent = Math.round(state.zoom * 100) + '%';
  const width = Math.round(820 * state.zoom);

  for (const pg of pages) {
    const page = document.createElement('div');
    page.className = 'pdf-page';
    page.dataset.page = String(pg.page);
    page.style.width = width + 'px';
    page.style.aspectRatio = `${pg.width} / ${pg.height}`;

    const img = document.createElement('img');
    img.src = pdfPageSrc(pv.name, pg.page);
    img.alt = `第 ${pg.page} 页`;
    img.loading = 'lazy';
    page.appendChild(img);

    const layer = document.createElement('div');
    layer.className = 'pdf-layer';
    const recs = state.records.filter(r =>
      r.file === pv.name && Number(r.page) === Number(pg.page) && r.rects && r.rects.length);
    for (const rec of recs) {
      for (const rect of rec.rects) {
        if (!rect || rect.length < 4) continue;
        const ov = document.createElement('div');
        ov.className = 'pdf-overlay ' + (rec.locatorType === 'comment' ? 'pdf-ov-comment' : 'pdf-ov-red');
        ov.dataset.locator = rec.locator;
        const x0 = (rect[0] / pg.width) * 100;
        const y0 = (rect[1] / pg.height) * 100;
        const x1 = (rect[2] / pg.width) * 100;
        const y1 = (rect[3] / pg.height) * 100;
        ov.style.left = x0 + '%';
        ov.style.top = y0 + '%';
        ov.style.width = Math.max(0.4, x1 - x0) + '%';
        ov.style.height = Math.max(0.6, y1 - y0) + '%';
        ov.title = rec.locatorType === 'comment'
          ? `${rec.author || '批注'}：${rec.note || ''}`
          : `标红：${rec.markedText || ''}`;
        ov.addEventListener('click', (ev) => {
          ev.stopPropagation();
          selectRecord(rec);
        });
        layer.appendChild(ov);
      }
    }
    page.appendChild(layer);
    wrap.appendChild(page);
  }

  if (state.selectedKey) {
    const rec = state.records.find(r => r.key === state.selectedKey);
    if (rec && rec.file === pv.name) markShapeSelected(rec, false);
  }
}

function syncRevModeButtons() {
  document.querySelectorAll('#revMode [data-revmode]').forEach((b) => {
    b.classList.toggle('active', b.dataset.revmode === state.revMode);
  });
}

function setRevMode(mode) {
  if (state.revMode === mode) return Promise.resolve();
  state.revMode = mode;
  syncRevModeButtons();
  if (state.active && state.selected.has(state.active)) return renderPreview(state.active);
  return Promise.resolve();
}

function renderDocxPreview(pv, wrap, title) {
  title.textContent = `${pv.name} · Word 文档`;
  $('#zoomLabel').textContent = Math.round(state.zoom * 100) + '%';
  const revMode = state.revMode;
  const page = document.createElement('div');
  page.className = 'doc-page';
  page.style.zoom = state.zoom;
  const commentMap = pv.comments || {};
  state.currentPv = pv;

  for (let blockNo = 0; blockNo < (pv.blocks || []).length; blockNo++) {
    const b = pv.blocks[blockNo];
    const p = document.createElement('div');
    p.className = 'doc-para' + (b.style ? ' doc-' + b.style : '') + (b.list ? ' doc-list' : '');
    p.dataset.blockIdx = String(blockNo);
    p.dataset.paraIndex = String(b.index);
    if (b.align) p.style.textAlign = b.align === 'both' ? 'justify' : b.align;
    if (!b.runs || !b.runs.length) {
      p.classList.add('doc-empty');
      page.appendChild(p);
      continue;
    }
    if (b.list) {
      const mk = document.createElement('span');
      mk.className = 'doc-list-mark';
      mk.textContent = '• ';
      p.appendChild(mk);
    }
    for (let runIdx = 0; runIdx < b.runs.length; runIdx++) {
      const run = b.runs[runIdx];
      if (!run.text) continue;
      const isIns = run.revType === 'insert';
      const isDel = run.revType === 'delete';
      // 原稿=拒绝全部修订（隐藏插入），终稿=接受全部修订（隐藏删除）
      if (revMode === 'original' && isIns) continue;
      if (revMode === 'final' && isDel) continue;
      const el = document.createElement('span');
      el.dataset.runIdx = String(runIdx);
      el.textContent = run.text;
      const red = isRed(run.color);
      if (run.color) {
        const c = normalizeHex(run.color);
        if (c) el.style.color = c;
      }
      if (red) el.classList.add('red-run');
      if (run.bold) el.style.fontWeight = '700';
      if (run.italic) el.style.fontStyle = 'italic';
      if (run.underline) el.style.textDecoration = 'underline';
      if (run.size) el.style.fontSize = run.size + 'pt';
      if (revMode === 'markup') {
        if (isIns) el.classList.add('rev-run', 'rev-ins');
        else if (isDel) el.classList.add('rev-run', 'rev-del');
        if (run.revLocator) {
          el.classList.add('doc-rev');
          el.dataset.locator = run.revLocator;
          el.title = `${isDel ? '删除' : '插入'}修订${run.revAuthor ? ' · ' + run.revAuthor : ''}${run.revDate ? ' · ' + run.revDate : ''}：${run.text}`;
        }
      }
      if (run.redLocator) {
        el.classList.add('doc-mark');
        el.dataset.locator = run.redLocator;
      }
      const cid = (run.commentIds || [])[0];
      if (cid != null && commentMap[cid]) {
        const outer = document.createElement('span');
        outer.className = 'comment-anchor';
        outer.dataset.locator = commentMap[cid].locator || ('comment-' + cid);
        const info = commentMap[cid];
        let tip = `${info.author || '批注'}${info.date ? ' · ' + info.date : ''}：${info.note || ''}`;
        if (info.replies > 0) tip += `（该线程另有 ${info.replies} 条回复）`;
        if (info.done) tip += '（线程已解决）';
        outer.title = tip;
        outer.appendChild(el);
        p.appendChild(outer);
      } else {
        p.appendChild(el);
      }
    }
    page.appendChild(p);
  }
  wrap.appendChild(page);

  page.querySelectorAll('[data-locator]').forEach(el => {
    el.addEventListener('click', (ev) => {
      ev.stopPropagation();
      const loc = el.dataset.locator;
      const rec = state.records.find(r => r.file === state.active && String(r.locator) === loc);
      if (rec) selectRecord(rec);
    });
  });

  if (state.selectedKey) {
    const rec = state.records.find(r => r.key === state.selectedKey);
    if (rec && rec.file === pv.name) markShapeSelected(rec, false);
  }
}

function renderRunsInto(el, blocks, opts = {}) {
  let maxSize = 0;
  blocks.forEach((paras) => paras.forEach((para) => para.forEach((r) => {
    maxSize = Math.max(maxSize, r.size || 10);
  })));
  if (maxSize > 0 && opts.maxFont) {
    // 字号下限提到 10px，避免大画布缩放后中文挤到看不清（"缩成一团"）。
    el.style.fontSize = Math.max(10, Math.min(opts.maxFont, maxSize * state.autoScale * state.zoom * 1.12)) + 'px';
  }
  for (const paras of blocks) {
    for (const para of paras) {
      const line = document.createElement('div');
      line.className = 'para';
      for (const run of para) {
        const span = document.createElement('span');
        span.textContent = run.text;
        if (isRed(run.color)) {
          span.className = 'red-run';
        } else if (run.color) {
          span.style.color = normalizeHex(run.color) || run.color;
        }
        if (run.bold) span.style.fontWeight = '700';
        line.appendChild(span);
      }
      el.appendChild(line);
    }
  }
}

function onShapeClick(pageNo, shapeId, ev) {
  const rec = state.records.find(r => r.file === state.active && r.page === pageNo && String(r.locator) === String(shapeId));
  if (rec) selectRecord(rec);
  openClassifyPop(pageNo, shapeId, ev);
}

/* ---------- manual classification ---------- */
function shapeCategory(pageNo, shapeId) {
  const file = state.active;
  const overrides = state.classifications[file] || {};
  if (String(shapeId) in overrides) return overrides[String(shapeId)];
  // fall back to the auto-detected category from the record
  const rec = state.records.find(r => r.file === file && r.page === pageNo && String(r.locator) === String(shapeId));
  return rec ? (rec.category || '未分类') : '未分类';
}

function knownCategories() {
  const set = new Set(['未分类']);
  for (const r of state.records) {
    // Only shape-type records (EDDX nodes) carry real legend categories;
    // docx/pdf records use "标红"/"批注"/"修订-*" as locator-type markers, not categories.
    if (r.file !== state.active || r.locatorType !== 'shape') continue;
    if (r.category && r.category !== '未分类') set.add(r.category);
  }
  // plus any manual categories already assigned
  const overrides = state.classifications[state.active] || {};
  for (const sid in overrides) set.add(overrides[sid]);
  return [...set];
}

function openClassifyPop(pageNo, shapeId, ev) {
  if (window.__INLINE__) return; // offline snapshots are read-only
  const rec = state.records.find(r => r.file === state.active && r.page === pageNo && String(r.locator) === String(shapeId));
  if (!rec || rec.locatorType !== 'shape') return;
  const current = shapeCategory(pageNo, shapeId);
  state.editingShape = { page: pageNo, shapeId: String(shapeId), current };
  const pop = $('#classifyPop');
  $('#classifyShapeId').textContent = `#${shapeId}`;
  const list = $('#classifyList');
  list.innerHTML = '';
  knownCategories().forEach((cat) => {
    const chip = document.createElement('button');
    chip.type = 'button';
    chip.className = 'classify-chip' + (cat === current ? ' active' : '');
    chip.textContent = cat;
    chip.addEventListener('click', () => applyClassify(pageNo, shapeId, cat));
    list.appendChild(chip);
  });
  $('#classifyInput').value = '';
  pop.hidden = false;
  // position near the clicked shape (or centre of preview if no event)
  const wrap = $('#previewWrap');
  const wr = wrap.getBoundingClientRect();
  let left, top;
  if (ev && ev.clientX) {
    left = ev.clientX - wr.left + 8;
    top = ev.clientY - wr.top + 8;
  } else {
    left = wr.clientWidth / 2 - 80;
    top = 40;
  }
  // clamp inside the preview wrap
  left = Math.max(4, Math.min(left, wr.clientWidth - 200));
  top = Math.max(4, Math.min(top, wr.clientHeight - 200));
  pop.style.left = left + 'px';
  pop.style.top = top + 'px';
  $('#classifyInput').focus();
}

function closeClassifyPop() {
  $('#classifyPop').hidden = true;
  state.editingShape = null;
}

async function applyClassify(pageNo, shapeId, category) {
  const file = state.active;
  try {
    await api('/api/classify', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ file, shape: String(shapeId), category }),
    });
    state.classifications[file] = state.classifications[file] || {};
    if (category === '未分类') {
      delete state.classifications[file][String(shapeId)];
    } else {
      state.classifications[file][String(shapeId)] = category;
    }
    closeClassifyPop();
    await refreshAll();
    toast(category === '未分类' ? '已恢复自动识别' : `已归类为「${category}」`);
  } catch (e) {
    toast('设置分类失败：' + e.message);
  }
}

/* ---------- category templates (EDDX) ---------- */
function activeEddx() {
  return state.active && /\.eddx$/i.test(state.active) ? state.active : null;
}

function selectedEddx() {
  return selectedNames().filter(n => /\.eddx$/i.test(n));
}

async function openTemplateModal() {
  if (window.__INLINE__) { toast('离线快照不含分类模板功能，请使用本地工作台服务'); return; }
  const modal = $('#templateModal');
  if (!modal) return;
  modal.hidden = false;
  await renderTemplateModal();
}

function closeTemplateModal() {
  const modal = $('#templateModal');
  if (modal) modal.hidden = true;
}

async function renderTemplateModal() {
  const body = $('#tplBody');
  const sub = $('#tplSubtitle');
  const stats = $('#tplStats');
  if (!body) return;
  try {
    const d = await api('/api/templates');
    state.templates = d.templates || [];
  } catch (e) {
    state.templates = [];
  }
  const active = activeEddx();
  const sel = selectedEddx();
  if (sub) sub.textContent = active ? `当前文件：${active}` : '当前文件不是 EDDX';
  if (stats) {
    stats.innerHTML = `<span><b>${state.templates.length}</b> 个模板</span>`
      + `<span>当前文件 <b>${active ? active : '—'}</b></span>`
      + `<span>所选 EDDX <b>${sel.length}</b> 个</span>`;
  }
  body.innerHTML = '';

  // 1) save the current file's rules as a template
  const saveSec = document.createElement('div');
  saveSec.className = 'merge-section';
  const saveTitle = document.createElement('div');
  saveTitle.className = 'merge-sec-title';
  saveTitle.textContent = '保存为模板（从当前文件）';
  saveSec.appendChild(saveTitle);
  const saveRow = document.createElement('div');
  saveRow.className = 'tpl-save-row';
  const nameInput = document.createElement('input');
  nameInput.type = 'text';
  nameInput.id = 'tplName';
  nameInput.placeholder = active ? '模板名称，如：启动流程图模板' : '请先选择一份 .eddx 文件';
  nameInput.value = active ? `${active.replace(/\.eddx$/i, '')} 模板` : '';
  nameInput.disabled = !active;
  const autoLabel = document.createElement('label');
  const autoCb = document.createElement('input');
  autoCb.type = 'checkbox';
  autoCb.id = 'tplAuto';
  autoLabel.appendChild(autoCb);
  autoLabel.appendChild(document.createTextNode('新上传的 EDDX 自动套用'));
  const saveBtn = document.createElement('button');
  saveBtn.type = 'button';
  saveBtn.className = 'btn primary';
  saveBtn.id = 'btnTplSave';
  saveBtn.textContent = '保存为模板';
  saveBtn.disabled = !active;
  saveBtn.addEventListener('click', () => saveTemplate(nameInput.value.trim(), autoCb.checked));
  saveRow.appendChild(nameInput);
  saveRow.appendChild(autoLabel);
  saveRow.appendChild(saveBtn);
  saveSec.appendChild(saveRow);
  const saveHint = document.createElement('div');
  saveHint.className = 'tpl-hint';
  saveHint.textContent = '模板记录当前文件「填充颜色 → 分类」的规则（同色冲突的规则自动忽略）以及你手动设置的图形分类；套用到其他 EDDX 时，已有的手动分类优先。';
  saveSec.appendChild(saveHint);
  body.appendChild(saveSec);

  // 2) saved templates
  const listSec = document.createElement('div');
  listSec.className = 'merge-section';
  const listTitle = document.createElement('div');
  listTitle.className = 'merge-sec-title';
  listTitle.textContent = `已有模板（${state.templates.length}）`;
  listSec.appendChild(listTitle);
  if (!state.templates.length) {
    const empty = document.createElement('div');
    empty.className = 'tpl-empty';
    empty.textContent = '还没有保存任何模板。先给当前 EDDX 设置好分类，再在上方保存为模板。';
    listSec.appendChild(empty);
  } else {
    for (const t of state.templates) {
      const row = document.createElement('div');
      row.className = 'tpl-row';
      const nm = document.createElement('span');
      nm.className = 'tpl-name';
      nm.textContent = t.name;
      row.appendChild(nm);
      if (t.auto) {
        const tag = document.createElement('span');
        tag.className = 'tpl-auto-tag';
        tag.textContent = '自动套用';
        row.appendChild(tag);
      }
      const meta = document.createElement('span');
      meta.className = 'tpl-meta';
      meta.textContent = `颜色规则 ${t.colorCount} 条 · 形状规则 ${t.shapeCount} 条` + (t.source ? ` · 来自 ${t.source}` : '');
      row.appendChild(meta);
      const acts = document.createElement('div');
      acts.className = 'tpl-actions';
      const applyCur = document.createElement('button');
      applyCur.type = 'button';
      applyCur.className = 'mini-btn';
      applyCur.textContent = '套用到当前文件';
      applyCur.disabled = !active;
      applyCur.addEventListener('click', () => applyTemplate(t.name, active ? [active] : []));
      const applySel = document.createElement('button');
      applySel.type = 'button';
      applySel.className = 'mini-btn';
      applySel.textContent = '套用到所选 EDDX';
      applySel.disabled = !sel.length;
      applySel.addEventListener('click', () => applyTemplate(t.name, sel));
      const del = document.createElement('button');
      del.type = 'button';
      del.className = 'mini-btn';
      del.textContent = '删除';
      del.addEventListener('click', () => deleteTemplate(t.name));
      acts.appendChild(applyCur);
      acts.appendChild(applySel);
      acts.appendChild(del);
      row.appendChild(acts);
      listSec.appendChild(row);
    }
  }
  body.appendChild(listSec);

  // 3) copy current file's classification to other eddx files
  const copySec = document.createElement('div');
  copySec.className = 'merge-section';
  const copyTitle = document.createElement('div');
  copyTitle.className = 'merge-sec-title';
  copyTitle.textContent = '复制分类到其他文件';
  copySec.appendChild(copyTitle);
  const copyRow = document.createElement('div');
  copyRow.className = 'tpl-copy-row';
  const copySel = document.createElement('button');
  copySel.type = 'button';
  copySel.className = 'mini-btn';
  const selOthers = sel.filter(n => n !== active);
  copySel.textContent = `复制到所选 EDDX（${selOthers.length} 个）`;
  copySel.disabled = !active || !selOthers.length;
  copySel.addEventListener('click', () => copyClassify(selOthers));
  const copyAll = document.createElement('button');
  copyAll.type = 'button';
  copyAll.className = 'mini-btn';
  copyAll.textContent = '复制到其他全部 EDDX';
  copyAll.disabled = !active;
  copyAll.addEventListener('click', () => copyClassify([]));
  const copyHint = document.createElement('span');
  copyHint.className = 'tpl-meta';
  copyHint.textContent = '按图形 ID 与填充颜色，把当前文件已确定的分类（自动 + 手动）套到其他 EDDX';
  copyRow.appendChild(copySel);
  copyRow.appendChild(copyAll);
  copyRow.appendChild(copyHint);
  copySec.appendChild(copyRow);
  body.appendChild(copySec);
}

async function refreshAfterClassChange() {
  state.previews.clear();
  await refreshAll();
  await renderTemplateModal();
}

async function saveTemplate(name, auto) {
  const file = activeEddx();
  if (!file) { toast('请先在左侧选择一份 .eddx 文件'); return; }
  if (!name) { toast('请输入模板名称'); return; }
  try {
    const res = await api('/api/templates', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ name, file, auto }),
    });
    toast(`${res.overwritten ? '已更新' : '已保存'}模板「${res.name}」：颜色规则 ${res.colorCount} 条、形状规则 ${res.shapeCount} 条` + (res.auto ? '（新上传自动套用）' : ''));
    await renderTemplateModal();
  } catch (e) {
    toast('保存模板失败：' + e.message);
  }
}

async function applyTemplate(name, files) {
  if (!files.length) { toast('请先勾选要套用的 .eddx 文件'); return; }
  try {
    const res = await api('/api/templates/apply', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ name, files }),
    });
    const parts = Object.entries(res.applied || {}).map(([f, n]) => `${f}：${n} 个图形`);
    toast(`已套用模板「${name}」，共 ${res.total} 个图形` + (parts.length ? `（${parts.join('，')}）` : ''));
    await refreshAfterClassChange();
  } catch (e) {
    toast('套用模板失败：' + e.message);
  }
}

async function deleteTemplate(name) {
  try {
    await api('/api/templates?name=' + encodeURIComponent(name), { method: 'DELETE' });
    toast(`已删除模板「${name}」`);
    await renderTemplateModal();
  } catch (e) {
    toast('删除模板失败：' + e.message);
  }
}

async function copyClassify(targets) {
  const file = activeEddx();
  if (!file) { toast('请先在左侧选择一份 .eddx 文件'); return; }
  try {
    const res = await api('/api/classify/copy', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ from: file, to: targets }),
    });
    const parts = Object.entries(res.applied || {}).map(([f, n]) => `${f}：${n} 个图形`);
    toast(`已把「${file}」的分类复制到 ${Object.keys(res.applied || {}).length} 个文件（共 ${res.total} 个图形）` + (parts.length ? `：${parts.join('，')}` : ''));
    await refreshAfterClassChange();
  } catch (e) {
    toast('复制分类失败：' + e.message);
  }
}

/* ---------- records ---------- */
function filteredRecords() {
  const kw = state.search.trim().toLowerCase();
  return state.records.filter((r) => {
    if (r.file !== state.active) return false;
    if (state.filter === 'red' && !(r.marked && r.marked.length)) return false;
    if (state.filter === 'comment' && r.locatorType !== 'comment') return false;
    if (state.filter === 'similar' && !r.similarGroup) return false;
    if (state.filter === 'revision' && r.locatorType !== 'revision') return false;
    if (state.filter === 'note' && r.category !== '备注信息') return false;
    if (state.filter === 'thread' && !(r.locatorType === 'comment' && (r.threadParent || r.threadReplies > 0))) return false;
    if (state.filter.startsWith('st:')) {
      if (r.locatorType !== 'comment') return false;
      if (getDisposition(r.key).status !== state.filter.slice(3)) return false;
    }
    if (kw) {
      const hay = `${r.text} ${r.markedText} ${r.category} ${r.locator} ${r.file} ${r.note || ''} ${r.author || ''} ${r.anchorText || ''} ${r.revisionText || ''} ${(r.similarTexts || []).join(' ')}`.toLowerCase();
      if (!hay.includes(kw)) return false;
    }
    return true;
  });
}

function getDisposition(key) {
  return state.dispositions[key] || { status: '待处理', disposition: '' };
}

const RESPONSE_STATUSES = ['待处理', '已处理', '需复核'];

function buildDispositionControls(rec) {
  const wrap = document.createElement('div');
  wrap.className = 'dispo-controls';
  const key = rec.key;

  const badge = document.createElement('span');
  badge.className = 'dispo-badge dispo-' + getDisposition(key).status;
  badge.textContent = getDisposition(key).status;

  function syncBadge() {
    const d = getDisposition(key);
    badge.className = 'dispo-badge dispo-' + d.status;
    badge.textContent = d.status;
  }

  const sel = document.createElement('select');
  sel.className = 'dispo-status';
  sel.title = '该批注的处理状态';
  RESPONSE_STATUSES.forEach((s) => {
    const opt = document.createElement('option');
    opt.value = s;
    opt.textContent = s;
    sel.appendChild(opt);
  });
  sel.value = getDisposition(key).status;
  sel.addEventListener('click', (ev) => ev.stopPropagation());
  sel.addEventListener('change', () => {
    const d = getDisposition(key);
    d.status = sel.value;
    state.dispositions[key] = d;
    saveDispositions();
    syncBadge();
    updateStatusProgress();
    if (state.filter.startsWith('st:')) renderRecords();
  });

  const input = document.createElement('input');
  input.type = 'text';
  input.className = 'dispo-input';
  input.placeholder = '填写处理说明（可选）';
  input.value = getDisposition(key).disposition;
  input.addEventListener('click', (ev) => ev.stopPropagation());
  input.addEventListener('input', () => {
    const d = getDisposition(key);
    d.disposition = input.value;
    state.dispositions[key] = d;
    saveDispositions();
  });

  wrap.appendChild(badge);
  wrap.appendChild(sel);
  wrap.appendChild(input);
  return wrap;
}

function buildAuditControls(rec) {
  const sug = state.audit[rec.key];
  if (!sug || !sug.suggestedStatus) return null;
  const wrap = document.createElement('div');
  wrap.className = 'audit-controls';
  const lbl = document.createElement('span');
  lbl.className = 'audit-label';
  lbl.textContent = '审计建议';
  const chip = document.createElement('span');
  chip.className = 'audit-chip audit-' + sug.evidence;
  chip.textContent = sug.suggestedStatus;
  chip.title = sug.reason || '';
  const reason = document.createElement('span');
  reason.className = 'audit-reason';
  reason.textContent = sug.reason || '';
  const adopt = document.createElement('button');
  adopt.type = 'button';
  adopt.className = 'audit-adopt';
  adopt.textContent = '采纳';
  adopt.title = '将该建议状态应用到这条批注';
  adopt.addEventListener('click', (ev) => {
    ev.stopPropagation();
    const d = getDisposition(rec.key);
    d.status = sug.suggestedStatus;
    state.dispositions[rec.key] = d;
    saveDispositions();
    updateStatusProgress();
    // re-render this card's disposition badge + select
    const card = adopt.closest('.record-card');
    if (card) {
      const sel = card.querySelector('.dispo-status');
      const badge = card.querySelector('.dispo-badge');
      if (sel) sel.value = d.status;
      if (badge) {
        badge.className = 'dispo-badge dispo-' + d.status;
        badge.textContent = d.status;
      }
    }
    toast('已采纳建议：' + sug.suggestedStatus);
  });
  wrap.appendChild(lbl);
  wrap.appendChild(chip);
  wrap.appendChild(reason);
  wrap.appendChild(adopt);
  return wrap;
}

function updateStatusProgress() {
  const box = $('#statusProgress');
  if (!box) return;
  const comments = state.records.filter((r) => r.file === state.active && r.locatorType === 'comment');
  if (!comments.length) {
    box.hidden = true;
    box.innerHTML = '';
    return;
  }
  const counts = { '待处理': 0, '已处理': 0, '需复核': 0 };
  comments.forEach((r) => {
    const s = getDisposition(r.key).status;
    counts[s] = (counts[s] || 0) + 1;
  });
  const total = comments.length;
  const done = counts['已处理'];
  const pct = (n) => Math.round((n / total) * 1000) / 10;
  box.hidden = false;
  box.innerHTML = '';
  const label = document.createElement('span');
  label.className = 'status-progress-label';
  label.textContent = `批注处理进度：已处理 ${done}/${total}`;
  const bar = document.createElement('span');
  bar.className = 'status-progress-bar';
  bar.title = `待处理 ${counts['待处理']} · 已处理 ${done} · 需复核 ${counts['需复核']}`;
  [['done', counts['已处理']], ['review', counts['需复核']], ['pending', counts['待处理']]].forEach(([cls, n]) => {
    if (!n) return;
    const seg = document.createElement('span');
    seg.className = 'seg seg-' + cls;
    seg.style.width = pct(n) + '%';
    bar.appendChild(seg);
  });
  const detail = document.createElement('span');
  detail.className = 'status-progress-detail muted';
  detail.textContent = `待处理 ${counts['待处理']} · 需复核 ${counts['需复核']}`;
  box.appendChild(label);
  box.appendChild(bar);
  box.appendChild(detail);
}

function renderRecords() {
  const list = $('#recordList');
  list.innerHTML = '';
  const rows = filteredRecords();
  const activeCount = state.records.filter(r => r.file === state.active).length;
  $('#recordCount').textContent = `${rows.length} / ${activeCount} 条`;
  updateStatusProgress();
  if (!rows.length) {
    const div = document.createElement('div');
    div.className = 'empty';
    div.style.padding = '24px 8px';
    div.textContent = state.records.length ? '当前筛选下没有条目' : '选中包含内容的文件后，这里显示抽取明细';
    list.appendChild(div);
    return;
  }
  rows.forEach((r) => {
    const card = document.createElement('div');
    card.className = 'record-card' + (state.selectedKey === r.key ? ' active' : '');
    if (r.locatorType === 'comment' && r.threadDepth > 0) {
      card.classList.add('rec-reply', 'rec-reply-' + Math.min(r.threadDepth, 3));
    }
    card.dataset.key = r.key;

    const top = document.createElement('div');
    top.className = 'record-top';
    const cat = document.createElement('span');
    cat.className = 'badge cat-' + r.category;
    if (r.categorySource === 'near' || r.categorySource === 'default' || r.categorySource === 'shared-near') {
      cat.classList.add('low-conf');
      const why = r.categorySource === 'near' ? '近似颜色匹配'
        : r.categorySource === 'shared-near' ? '共用图例的近似颜色匹配'
        : '内置默认图例（该文件未识别到图例）';
      cat.title = `低置信度分类（${why}），建议点击图形手动复核`;
    }
    cat.textContent = r.category;
    top.appendChild(cat);
    const id = document.createElement('span');
    id.className = 'badge';
    id.textContent = `#${r.locator}`;
    top.appendChild(id);
    const rid = document.createElement('span');
    rid.className = 'rec-id';
    rid.textContent = `第${r.page}页 · ${r.shapeType}`;
    top.appendChild(rid);
    if (r.locatorType === 'comment' && r.commentCount > 1) {
      const dup = document.createElement('span');
      dup.className = 'badge badge-dup';
      dup.textContent = `重复批注×${r.commentCount}` + (r.commentGroup ? `（组${r.commentGroup}）` : '');
      top.appendChild(dup);
    }
    if (r.locatorType === 'comment' && r.similarGroup) {
      const sim = document.createElement('span');
      sim.className = 'badge badge-sim';
      sim.textContent = `相似批注×${r.similarCount}（S${r.similarGroup}）`;
      sim.title = (r.similarTexts || []).join(' / ');
      top.appendChild(sim);
    }
    if (r.locatorType === 'comment' && r.threadParent) {
      const rep = document.createElement('span');
      rep.className = 'badge badge-reply';
      rep.textContent = '↳ 回复';
      rep.title = '该批注是对主批注的回复（Word 批注线程）';
      top.appendChild(rep);
    }
    if (r.locatorType === 'comment' && r.threadReplies > 0) {
      const th = document.createElement('span');
      th.className = 'badge badge-thread';
      th.textContent = `批注线程×${r.threadReplies + 1}`;
      th.title = `主批注下有 ${r.threadReplies} 条回复`;
      top.appendChild(th);
    }
    if (r.locatorType === 'comment' && r.threadDone) {
      const dn = document.createElement('span');
      dn.className = 'badge badge-thread-done';
      dn.textContent = '线程已解决';
      dn.title = 'Word 中该批注线程已标记为完成（w15:done=1）';
      top.appendChild(dn);
    }
    card.appendChild(top);

    if (r.locatorType === 'comment') {
      const meta = document.createElement('div');
      meta.className = 'rec-meta';
      meta.textContent = [r.author || '未知批注人', r.commentDate].filter(Boolean).join(' · ');
      card.appendChild(meta);
      const note = document.createElement('div');
      note.className = 'rec-note';
      note.textContent = r.note || '（空批注）';
      card.appendChild(note);
      const anchor = document.createElement('div');
      anchor.className = 'rec-anchor';
      anchor.textContent = `批注原文：${r.anchorText || '（未锚定具体文本）'}`;
      card.appendChild(anchor);
      card.appendChild(buildDispositionControls(r));
      const auditCtl = buildAuditControls(r);
      if (auditCtl) card.appendChild(auditCtl);
      const body = document.createElement('div');
      body.className = 'rec-text rec-context';
      body.textContent = r.text ? `上下文：${r.text}` : '';
      if (r.text) card.appendChild(body);
    } else if (r.locatorType === 'revision') {
      const meta = document.createElement('div');
      meta.className = 'rec-meta';
      meta.textContent = [r.author || '未知修订人', r.commentDate].filter(Boolean).join(' · ');
      card.appendChild(meta);
      const rev = document.createElement('div');
      rev.className = 'rec-rev ' + (r.revisionType === 'delete' ? 'rec-rev-del' : 'rec-rev-ins');
      rev.textContent = `${r.revisionType === 'delete' ? '删除' : '插入'}：${r.revisionText || ''}`;
      card.appendChild(rev);
      const body = document.createElement('div');
      body.className = 'rec-text rec-context';
      body.textContent = r.text ? `修订后原文：${r.text}` : '';
      if (r.text) card.appendChild(body);
    } else {
      const body = document.createElement('div');
      body.className = 'rec-text';
      renderRunsInto(body, r.runs || [], {});
      card.appendChild(body);
      if (r.markedText) {
        const m = document.createElement('div');
        m.className = 'rec-marked';
        m.textContent = `标红：${r.markedText}`;
        card.appendChild(m);
      }
    }
    if (r.locatorType === 'comment' && r.commentCount > 1 && r.commentFiles && r.commentFiles.length) {
      const d = document.createElement('div');
      d.className = 'rec-dup';
      d.textContent = `相同批注文案出现 ${r.commentCount} 处，涉及：${r.commentFiles.join('、')}`;
      card.appendChild(d);
    }
    if (r.locatorType === 'comment' && r.similarGroup) {
      const s = document.createElement('div');
      s.className = 'rec-sim';
      const variants = (r.similarTexts || []).join(' / ');
      s.textContent = `相似批注共 ${r.similarCount} 处` + (variants ? `，表述：${variants}` : '');
      card.appendChild(s);
    }
    const f = document.createElement('div');
    f.className = 'rec-file';
    f.textContent = `${r.file} · ${r.locator}`;
    card.appendChild(f);

    card.addEventListener('click', () => selectRecord(r));
    list.appendChild(card);
  });
}

function markShapeSelected(rec, scroll) {
  document.querySelectorAll('.node.selected, .doc-mark.selected, .doc-rev.selected, .comment-anchor.selected, .pdf-overlay.selected')
    .forEach(n => n.classList.remove('selected'));
  const locator = String(rec.locator);
  const pdfEls = document.querySelectorAll(`.pdf-overlay[data-locator="${CSS.escape(locator)}"]`);
  if (pdfEls.length) {
    pdfEls.forEach(el => el.classList.add('selected'));
    if (scroll !== false) pdfEls[0].scrollIntoView({ block: 'center', inline: 'center' });
    return;
  }
  const docEls = document.querySelectorAll(`.doc-page [data-locator="${CSS.escape(locator)}"]`);
  if (docEls.length) {
    docEls.forEach(el => el.classList.add('selected'));
    if (scroll !== false) docEls[0].scrollIntoView({ block: 'center', inline: 'center' });
    return;
  }
  const node = document.querySelector(`.page-canvas[data-page="${rec.page}"] .node[data-shape-id="${CSS.escape(locator)}"]`);
  if (node) {
    node.classList.add('selected');
    if (scroll !== false) node.scrollIntoView({ block: 'center', inline: 'center' });
  }
}

async function selectRecord(rec) {
  state.selectedKey = rec.key;
  document.querySelectorAll('.record-card').forEach(c => c.classList.toggle('active', c.dataset.key === rec.key));
  const card = document.querySelector(`.record-card[data-key="${CSS.escape(rec.key)}"]`);
  if (card) card.scrollIntoView({ block: 'nearest' });
  if (rec.locatorType === 'revision' && state.revMode !== 'markup') {
    // 修订记录在原稿/终稿视图下可能被隐藏，自动切回修订标记再定位
    state.revMode = 'markup';
    syncRevModeButtons();
    if (state.active === rec.file) await renderPreview(rec.file);
  }
  if (state.active !== rec.file) {
    if (state.selected.has(rec.file)) {
      state.active = rec.file;
      renderFiles();
      renderRecords();
      await renderPreview(rec.file);
    }
  }
  markShapeSelected(rec, true);
}

/* ---------- compare ---------- */
const COMPARE_FILTERS = {
  all: () => true,
  annotated: (row) => (row.annotationCount || 0) > 0,
  shared: (row) => !!row.shared,
  changed: (row) => !!row.changed,
};

function docxSelectedNames() {
  return selectedNames().filter((n) => {
    const f = state.files.find((x) => x.name === n);
    return !f || f.ext === '.docx';
  });
}

async function openCompare() {
  const names = docxSelectedNames();
  if (names.length < 2) { toast('请至少勾选两份 Word（.docx）文档后再对比'); return; }
  try {
    const data = await api('/api/compare?' + qsFiles(names) + '&similar=' + state.similarLevel);
    state.compare = data;
    state.compareFilter = 'all';
    document.querySelectorAll('#compareFilters .chip').forEach(c => c.classList.toggle('active', c.dataset.cfilter === 'all'));
    renderCompare();
    const modal = $('#compareModal');
    if (modal) modal.hidden = false;
  } catch (e) {
    toast('加载对比失败：' + e.message);
  }
}

function closeCompare() {
  const modal = $('#compareModal');
  if (modal) modal.hidden = true;
}

/* ---------- text diff ---------- */
const DIFF_FILTERS = {
  all: () => true,
  changed: (row) => row.kind === 'changed',
  added: (row) => row.kind === 'added',
  removed: (row) => row.kind === 'removed',
};

async function openDiff() {
  const names = docxSelectedNames();
  if (names.length < 2) { toast('请至少勾选两份 Word（.docx）文档：第一份为原稿，第二份为修订稿'); return; }
  try {
    const data = await api('/api/diff?' + qsFiles(names));
    state.diff = data;
    state.diffFilter = 'all';
    document.querySelectorAll('#diffFilters .chip').forEach(c => c.classList.toggle('active', c.dataset.dfilter === 'all'));
    renderDiff();
    const modal = $('#diffModal');
    if (modal) modal.hidden = false;
  } catch (e) {
    toast('加载文本对比失败：' + e.message);
  }
}

function closeDiff() {
  const modal = $('#diffModal');
  if (modal) modal.hidden = true;
}

function renderDiff() {
  const data = state.diff;
  if (!data) return;
  const st = data.stats || {};
  const subtitle = $('#diffSubtitle');
  if (subtitle) subtitle.textContent = `· 原稿：${data.original} → 修订稿：${data.revision}`;
  const statsBox = $('#diffStats');
  if (statsBox) {
    statsBox.innerHTML = '';
    [['有改动', st.changedRows || 0], ['新增段', st.addedRows || 0], ['删除段', st.removedRows || 0], ['新增字符', st.insertChars || 0], ['删除字符', st.deleteChars || 0]].forEach(([label, val]) => {
      const span = document.createElement('span');
      span.appendChild(document.createTextNode(label + ' '));
      const b = document.createElement('b');
      b.textContent = String(val);
      span.appendChild(b);
      statsBox.appendChild(span);
    });
  }
  renderDiffRows();
}

function renderDiffRows() {
  const data = state.diff;
  const body = $('#diffBody');
  if (!data || !body) return;
  body.innerHTML = '';
  const rows = (data.rows || []).filter(DIFF_FILTERS[state.diffFilter] || DIFF_FILTERS.all);
  if (!rows.length) {
    const div = document.createElement('div');
    div.className = 'empty';
    div.textContent = '当前筛选下没有差异';
    body.appendChild(div);
    return;
  }
  const list = document.createElement('div');
  list.className = 'diff-list';
  rows.forEach((row, idx) => {
    const item = document.createElement('div');
    item.className = 'diff-item diff-' + row.kind;

    if (row.kind === 'same') {
      const p = document.createElement('p');
      p.className = 'diff-same-text';
      p.textContent = row.orig;
      item.appendChild(p);
      list.appendChild(item);
      return;
    }

    const num = document.createElement('span');
    num.className = 'diff-num';
    num.textContent = String(idx + 1);
    item.appendChild(num);

    const badge = document.createElement('span');
    badge.className = 'diff-badge diff-badge-' + row.kind;
    badge.textContent = { changed: '改动', added: '新增', removed: '删除' }[row.kind] || row.kind;
    item.appendChild(badge);

    if (row.kind === 'added') {
      const p = document.createElement('p');
      p.className = 'diff-line diff-ins';
      row.segments.forEach((s) => {
        const span = document.createElement('span');
        span.className = 'diff-ins';
        span.textContent = s.text;
        p.appendChild(span);
      });
      item.appendChild(p);
    } else if (row.kind === 'removed') {
      const p = document.createElement('p');
      p.className = 'diff-line diff-del';
      row.segments.forEach((s) => {
        const span = document.createElement('span');
        span.className = 'diff-del';
        span.textContent = s.text;
        p.appendChild(span);
      });
      item.appendChild(p);
    } else {
      const p = document.createElement('p');
      p.className = 'diff-line';
      row.segments.forEach((s) => {
        const span = document.createElement('span');
        span.className = 'diff-' + s.op;
        span.textContent = s.text;
        p.appendChild(span);
      });
      item.appendChild(p);
    }
    list.appendChild(item);
  });
  body.appendChild(list);
}

function renderCompare() {
  const data = state.compare;
  if (!data) return;
  const st = data.stats || {};
  const subtitle = $('#compareSubtitle');
  if (subtitle) subtitle.textContent = `· ${data.files.length} 份文档 · ${data.rows.length} 个有效段落`;
  const statsBox = $('#compareStats');
  if (statsBox) {
    statsBox.innerHTML = '';
    [['共同关注', st.sharedRows || 0], ['有标注段落', st.annotatedRows || 0], ['文本不同', st.changedRows || 0]].forEach(([label, val]) => {
      const span = document.createElement('span');
      span.appendChild(document.createTextNode(label + ' '));
      const b = document.createElement('b');
      b.textContent = String(val);
      span.appendChild(b);
      statsBox.appendChild(span);
    });
  }
  renderCompareRows();
}

function renderCompareRows() {
  const data = state.compare;
  const body = $('#compareBody');
  if (!data || !body) return;
  body.innerHTML = '';
  const rows = (data.rows || []).filter(COMPARE_FILTERS[state.compareFilter] || COMPARE_FILTERS.all);
  if (!rows.length) {
    const div = document.createElement('div');
    div.className = 'empty';
    div.textContent = '当前筛选下没有段落';
    body.appendChild(div);
    return;
  }
  const table = document.createElement('table');
  table.className = 'compare-table';
  table.style.minWidth = (58 + data.files.length * 320) + 'px';

  const thead = document.createElement('thead');
  const htr = document.createElement('tr');
  const thIdx = document.createElement('th');
  thIdx.className = 'cmp-idx';
  thIdx.textContent = '#';
  htr.appendChild(thIdx);
  data.files.forEach((f) => {
    const th = document.createElement('th');
    th.className = 'cmp-th';
    const name = document.createElement('div');
    name.className = 'cmp-th-name';
    name.textContent = f.name;
    name.title = f.name;
    const meta = document.createElement('div');
    meta.className = 'cmp-th-meta';
    const parts = [`批注 ${f.commentCount || 0}`, `标红 ${f.markedCount || 0}`];
    if (f.revisionCount) parts.push(`修订 ${f.revisionCount}`);
    if (f.authors && f.authors.length) parts.push('审阅人：' + f.authors.join('、'));
    meta.textContent = parts.join(' · ');
    th.appendChild(name);
    th.appendChild(meta);
    htr.appendChild(th);
  });
  thead.appendChild(htr);
  table.appendChild(thead);

  const tbody = document.createElement('tbody');
  rows.forEach((row) => {
    const tr = document.createElement('tr');
    if (row.shared) tr.classList.add('cmp-row-shared');
    if (row.changed) tr.classList.add('cmp-row-changed');

    const tdIdx = document.createElement('td');
    tdIdx.className = 'cmp-idx';
    const num = document.createElement('div');
    num.textContent = String(row.n);
    tdIdx.appendChild(num);
    if (row.shared) {
      const b = document.createElement('span');
      b.className = 'badge badge-shared';
      b.textContent = '多人关注';
      tdIdx.appendChild(b);
    }
    if (row.changed) {
      const b = document.createElement('span');
      b.className = 'badge badge-changed';
      b.textContent = '文本不同';
      tdIdx.appendChild(b);
    }
    tr.appendChild(tdIdx);

    data.files.forEach((f, ci) => {
      const cell = (row.cells || [])[ci] || { missing: true };
      const td = document.createElement('td');
      td.className = 'cmp-cell';
      if (cell.missing) {
        td.classList.add('missing');
        const m = document.createElement('span');
        m.className = 'cmp-missing';
        m.textContent = '（无对应段落）';
        td.appendChild(m);
      } else {
        const textBox = document.createElement('div');
        textBox.className = 'cmp-text';
        let hasVisible = false;
        (cell.runs || []).forEach((run) => {
          if (!run.text) return;
          hasVisible = true;
          const span = document.createElement('span');
          span.textContent = run.text;
          const red = isRed(run.color);
          if (run.color) {
            const c = normalizeHex(run.color);
            if (c) span.style.color = c;
          }
          if (red) span.classList.add('red-run');
          if (run.bold) span.style.fontWeight = '700';
          if (run.italic) span.style.fontStyle = 'italic';
          if (run.underline) span.style.textDecoration = 'underline';
          if (run.revType === 'insert') span.classList.add('rev-ins');
          else if (run.revType === 'delete') span.classList.add('rev-del');
          textBox.appendChild(span);
        });
        if (!hasVisible) {
          if (cell.text && cell.text.trim()) {
            textBox.textContent = cell.text;
          } else {
            const empty = document.createElement('span');
            empty.className = 'cmp-empty-text';
            empty.textContent = '（空段落）';
            textBox.appendChild(empty);
          }
        }
        td.appendChild(textBox);

        if ((cell.annotations || []).length) {
          const box = document.createElement('div');
          box.className = 'cmp-annos';
          cell.annotations.forEach((ann) => {
            const btn = document.createElement('button');
            btn.type = 'button';
            const kind = ann.type === 'comment' ? 'comment' : ann.type === 'red' ? 'red' : 'revision';
            btn.className = 'cmp-anno cmp-anno-' + kind;
            const label = document.createElement('span');
            label.className = 'cmp-anno-label';
            let labelText = '批注';
            if (ann.type === 'red') labelText = '标红';
            else if (ann.type === 'revision') labelText = (ann.revisionType === 'delete' ? '修订-删除' : '修订-插入');
            if (ann.author) labelText += ' · ' + ann.author;
            label.textContent = labelText;
            btn.appendChild(label);
            const val = document.createElement('span');
            if (ann.type === 'comment') val.textContent = ann.note || '（空批注）';
            else if (ann.type === 'red') val.textContent = ann.markedText || ann.text || '';
            else val.textContent = ann.revisionText || '';
            btn.appendChild(val);
            if (ann.type === 'comment' && ann.commentCount > 1) {
              const dup = document.createElement('span');
              dup.className = 'cmp-anno-dup';
              dup.textContent = `重复×${ann.commentCount}`;
              btn.appendChild(dup);
            }
            if (ann.type === 'comment' && ann.similarGroup) {
              const sim = document.createElement('span');
              sim.className = 'cmp-anno-dup cmp-anno-sim';
              sim.textContent = `相似×${ann.similarCount}`;
              btn.appendChild(sim);
            }
            const tip = ann.type === 'comment'
              ? `批注原文：${ann.anchorText || ann.text || ''}\n${ann.note || ''}`
                + (ann.similarGroup && (ann.similarTexts || []).length ? `\n相似组S${ann.similarGroup}（${ann.similarTexts.join(' / ')}）` : '')
              : ann.type === 'red'
                ? `标红：${ann.markedText || ''}\n上下文：${ann.text || ''}`
                : `${ann.revisionType === 'delete' ? '删除' : '插入'}：${ann.revisionText || ''}\n修订后原文：${ann.text || ''}`;
            btn.title = tip + '\n点击在预览中定位';
            btn.addEventListener('click', (ev) => { ev.stopPropagation(); jumpToAnnotation(ann); });
            box.appendChild(btn);
          });
          td.appendChild(box);
        }
        td.title = '点击在预览中打开该文件';
        td.addEventListener('click', () => jumpToFile(f.name));
      }
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });
  table.appendChild(tbody);
  body.appendChild(table);
}

async function jumpToFile(name) {
  if (!state.selected.has(name)) state.selected.add(name);
  closeCompare();
  state.active = name;
  await refreshAll();
}

async function jumpToAnnotation(ann) {
  const name = ann.file;
  if (!state.selected.has(name)) state.selected.add(name);
  const findRec = () => state.records.find((r) => r.key === ann.key)
    || state.records.find((r) => r.file === name && r.locator === ann.locator);
  let rec = findRec();
  closeCompare();
  if (!rec) {
    state.active = name;
    await refreshAll();
    rec = findRec();
  }
  if (rec) await selectRecord(rec);
  else toast('未在明细中找到该条目：' + (ann.locator || ''));
}

/* ---------- merge preview / conflict prompt ---------- */
const MERGE_CONFLICT_LABELS = {
  'overlap-delete': '重叠删除',
  'insert-in-delete': '删除范围内插入',
  'competing-insert': '同位置多处插入',
};

function mergeEl(tag, cls, text) {
  const el = document.createElement(tag);
  if (cls) el.className = cls;
  if (text !== undefined && text !== null) el.textContent = text;
  return el;
}

function renderMergePreview(data) {
  const totals = data.totals || {};
  const conflicts = data.conflicts || [];
  const warnings = data.warnings || [];
  const skippedItems = data.skippedItems || [];
  const subtitle = $('#mergeSubtitle');
  if (subtitle) subtitle.textContent = `· 底稿：${data.base || ''}`;

  const stats = $('#mergeStats');
  if (stats) {
    stats.innerHTML = '';
    const addStat = (label, val, cls) => {
      const span = mergeEl('span', cls || '');
      span.appendChild(mergeEl('b', '', String(val)));
      span.appendChild(document.createTextNode(' ' + label));
      stats.appendChild(span);
    };
    addStat('条批注预计并入', totals.comments || 0);
    addStat('处修订预计并入', totals.revisions || 0);
    addStat('位审阅人', (totals.authors || []).length);
    addStat('处修订冲突', conflicts.length, conflicts.length ? 'merge-stat-danger' : '');
    if (totals.skipped) addStat('项预计跳过', totals.skipped, 'merge-stat-warn');
  }

  const body = $('#mergeBody');
  if (!body) return;
  body.innerHTML = '';

  // 1) conflicts
  const cSec = mergeEl('div', 'merge-section');
  const cTitle = mergeEl('div', 'merge-sec-title' + (conflicts.length ? ' merge-title-danger' : ''));
  cTitle.appendChild(mergeEl('span', '', '修订冲突'));
  cTitle.appendChild(mergeEl('span', 'merge-count', String(conflicts.length)));
  cSec.appendChild(cTitle);
  if (!conflicts.length) {
    cSec.appendChild(mergeEl('div', 'merge-ok', '未发现不同审阅人之间的修订重叠或同位置插入冲突。'));
  } else {
    conflicts.slice(0, 30).forEach((c) => {
      const item = mergeEl('div', 'merge-conflict');
      const head = mergeEl('div', 'merge-conflict-head');
      (c.types || []).forEach((t) => head.appendChild(mergeEl('span', 'merge-badge', MERGE_CONFLICT_LABELS[t] || t)));
      const pair = mergeEl('span', 'merge-pair');
      (c.files || []).forEach((f, i) => {
        if (i) pair.appendChild(document.createTextNode(' × '));
        pair.appendChild(mergeEl('b', '', f));
      });
      if ((c.authors || []).length) pair.appendChild(document.createTextNode('（' + c.authors.join('、') + '）'));
      head.appendChild(pair);
      item.appendChild(head);
      item.appendChild(mergeEl('div', 'merge-snippet', `第 ${(c.paragraph || 0) + 1} 段：${c.snippet || ''}`));
      const edits = mergeEl('div', 'merge-edits');
      (c.edits || []).forEach((ed) => {
        const row = mergeEl('div', 'merge-edit');
        const isIns = ed.action === 'insert';
        row.appendChild(mergeEl('span', 'merge-edit-who', `${ed.author || '未署名'}（${ed.file || ''}）`));
        row.appendChild(mergeEl('span', 'merge-edit-tag ' + (isIns ? 'merge-edit-insert' : 'merge-edit-delete'), isIns ? '插入' : '删除'));
        row.appendChild(mergeEl('span', '', ed.text || ''));
        edits.appendChild(row);
      });
      item.appendChild(edits);
      cSec.appendChild(item);
    });
    if (conflicts.length > 30) cSec.appendChild(mergeEl('div', 'merge-more', `另有 ${conflicts.length - 30} 处冲突未列出…`));
    cSec.appendChild(mergeEl('div', 'merge-ok', '合并仍会保留所有审阅人的修订并依次追加，请确认上方重叠/同位置修改是否需要人工复核后再继续。'));
  }
  body.appendChild(cSec);

  // 2) approximate matches
  if (warnings.length || (data.warningCount || 0) > warnings.length) {
    const wSec = mergeEl('div', 'merge-section');
    const wTitle = mergeEl('div', 'merge-sec-title merge-title-warn');
    wTitle.appendChild(mergeEl('span', '', '近似定位提示'));
    wTitle.appendChild(mergeEl('span', 'merge-count', String(data.warningCount || warnings.length)));
    wSec.appendChild(wTitle);
    warnings.forEach((w) => {
      const item = mergeEl('div', 'merge-warn-item');
      item.appendChild(mergeEl('span', 'merge-warn-file', w.file || ''));
      item.appendChild(mergeEl('span', 'merge-warn-reason', w.reason || ''));
      if (w.snippet) item.appendChild(mergeEl('span', 'merge-warn-snippet', `第 ${(w.paragraph || 0) + 1} 段：${w.snippet}`));
      wSec.appendChild(item);
    });
    if ((data.warningCount || 0) > warnings.length) {
      wSec.appendChild(mergeEl('div', 'merge-more', `另有 ${(data.warningCount || 0) - warnings.length} 条提示未列出…`));
    }
    body.appendChild(wSec);
  }

  // 3) skipped items
  if (skippedItems.length || (data.skippedTotal || 0) > skippedItems.length) {
    const sSec = mergeEl('div', 'merge-section');
    const sTitle = mergeEl('div', 'merge-sec-title merge-title-warn');
    sTitle.appendChild(mergeEl('span', '', '预计跳过'));
    sTitle.appendChild(mergeEl('span', 'merge-count', String(data.skippedTotal || skippedItems.length)));
    sSec.appendChild(sTitle);
    skippedItems.forEach((s) => {
      const item = mergeEl('div', 'merge-warn-item');
      const kind = s.kind === 'comment' ? '批注' : '修订';
      item.appendChild(mergeEl('span', 'merge-warn-file', `${s.file || ''} · ${kind}`));
      item.appendChild(mergeEl('span', 'merge-warn-reason', s.reason || ''));
      const txt = [s.author, s.text].filter(Boolean).join('：');
      if (txt) item.appendChild(mergeEl('span', 'merge-warn-snippet', txt));
      sSec.appendChild(item);
    });
    if ((data.skippedTotal || 0) > skippedItems.length) {
      sSec.appendChild(mergeEl('div', 'merge-more', `另有 ${(data.skippedTotal || 0) - skippedItems.length} 项未列出…`));
    }
    body.appendChild(sSec);
  }

  // 4) per-source summary
  const srcSec = mergeEl('div', 'merge-section');
  const srcTitle = mergeEl('div', 'merge-sec-title');
  srcTitle.appendChild(mergeEl('span', '', '各文件预计并入'));
  srcSec.appendChild(srcTitle);
  const table = mergeEl('table', 'merge-sources');
  const thead = mergeEl('thead');
  const hr = mergeEl('tr');
  ['文件', '批注', '修订', '近似定位', '跳过', '审阅人'].forEach((h) => hr.appendChild(mergeEl('th', '', h)));
  thead.appendChild(hr);
  table.appendChild(thead);
  const tbody = mergeEl('tbody');
  (data.sources || []).forEach((s) => {
    const tr = mergeEl('tr');
    tr.appendChild(mergeEl('td', '', s.file || ''));
    if (s.error) {
      const td = mergeEl('td', 'merge-src-error', s.error);
      td.colSpan = 5;
      tr.appendChild(td);
    } else {
      tr.appendChild(mergeEl('td', 'num', String(s.comments || 0)));
      tr.appendChild(mergeEl('td', 'num', String(s.revisions || 0)));
      tr.appendChild(mergeEl('td', 'num', String(s.approximate || 0)));
      tr.appendChild(mergeEl('td', 'num', String(s.skipped || 0)));
      tr.appendChild(mergeEl('td', '', (s.authors || []).join('、') || '—'));
    }
    tbody.appendChild(tr);
  });
  table.appendChild(tbody);
  srcSec.appendChild(table);
  body.appendChild(srcSec);
}

function setMergeBusy(busy) {
  const btn = $('#btnMergeDocx');
  if (btn) btn.disabled = busy;
  const confirm = $('#btnMergeConfirm');
  if (confirm) confirm.disabled = busy;
}

async function runMergeDocx(names) {
  if (window.__INLINE__) { toast('离线快照不含合并批注功能，请使用本地工作台服务'); return; }
  setMergeBusy(true);
  toast('正在合并批注与修订（以列表第一份勾选的 docx 为底稿）…');
  let summary = null;
  try {
    const name = await downloadFromUrl('/api/merge_docx?' + qsFiles(names), '合并批注.docx', (res) => {
      const h = res.headers.get('X-Merge-Summary');
      if (!h) return;
      try {
        const bin = atob(h);
        const bytes = Uint8Array.from(bin, c => c.charCodeAt(0));
        summary = JSON.parse(new TextDecoder('utf-8').decode(bytes));
      } catch (_) {}
    });
    if (summary) {
      const skipped = summary.skipped ? `，跳过 ${summary.skipped} 条批注` : '';
      const approx = summary.approximate ? `（其中 ${summary.approximate} 条定位到整段）` : '';
      const existing = summary.existing ? `＋底稿原有 ${summary.existing} 条` : '';
      const rev = summary.revMerged
        ? `，并入修订 ${summary.revMerged} 处（+${summary.revInserted || 0}/-${summary.revDeleted || 0}）`
        : '';
      const revSkip = summary.revSkipped ? `，修订跳过 ${summary.revSkipped} 处` : '';
      const conflict = summary.conflicts ? `，含 ${summary.conflicts} 处修订冲突` : '';
      toast(`已合并 ${summary.merged} 条批注${approx}${existing}${skipped}${rev}${revSkip}${conflict} → ${name}`);
    } else {
      toast('已导出：' + name);
    }
  } catch (e) {
    toast('合并失败：' + e.message);
  } finally {
    setMergeBusy(false);
  }
}

/* ---------- inline comment authoring (write back docx) ---------- */
function hideSelBtn() {
  const btn = $('#btnAddComment');
  if (btn) btn.hidden = true;
  state.pendingCommentSelection = null;
}

// Character offset of a DOM boundary inside the paragraph's plain text.
// Tracked deletions are skipped (matching the docx plain text used server-side)
// and rendered spans are matched to block.runs through data-run-idx.
function boundaryPlainOffset(pEl, block, node, offset) {
  const runs = block.runs || [];
  let cum = 0;
  for (const span of pEl.querySelectorAll('[data-run-idx]')) {
    const run = runs[Number(span.dataset.runIdx)] || { text: '' };
    const deleted = run.revType === 'delete';
    const len = deleted ? 0 : (run.text || '').length;
    const r = document.createRange();
    r.selectNodeContents(span);
    let cmp = 1;
    try { cmp = r.comparePoint(node, offset); } catch (_) { cmp = 1; }
    if (cmp <= 0) {
      if (cmp === 0) {
        const pre = document.createRange();
        pre.selectNodeContents(span);
        try { pre.setEnd(node, offset); } catch (_) { return cum; }
        return cum + (deleted ? 0 : Math.min(pre.toString().length, len));
      }
      return cum;
    }
    cum += len;
  }
  return cum;
}

function captureDocxSelection() {
  const btn = $('#btnAddComment');
  if (!btn) return;
  const cmodal = $('#commentModal');
  if (cmodal && !cmodal.hidden) { hideSelBtn(); return; }
  if (window.__INLINE__ || !state.currentPv || !state.currentPv.blocks) { hideSelBtn(); return; }
  // Only the "markup" view renders every run (inserted + deleted), so plain
  // text offsets can be mapped reliably; original/final hide runs.
  if (state.revMode !== 'markup') { hideSelBtn(); return; }
  const sel = window.getSelection();
  if (!sel || sel.rangeCount === 0 || sel.isCollapsed) { hideSelBtn(); return; }
  const range = sel.getRangeAt(0);
  const wrap = $('#previewWrap');
  if (!wrap.contains(range.commonAncestorContainer)) { hideSelBtn(); return; }
  const asEl = (n) => (n && n.nodeType === 1 ? n : (n && n.parentElement) || null);
  const pEl = asEl(range.commonAncestorContainer) && asEl(range.commonAncestorContainer).closest('.doc-para');
  const aEl = asEl(sel.anchorNode) && asEl(sel.anchorNode).closest('.doc-para');
  const fEl = asEl(sel.focusNode) && asEl(sel.focusNode).closest('.doc-para');
  if (!pEl || !aEl || !fEl || aEl !== fEl || !wrap.contains(pEl)) { hideSelBtn(); return; }
  const block = state.currentPv.blocks[Number(pEl.dataset.blockIdx)];
  if (!block || !(block.runs || []).length) { hideSelBtn(); return; }
  const o1 = boundaryPlainOffset(pEl, block, sel.anchorNode, sel.anchorOffset);
  const o2 = boundaryPlainOffset(pEl, block, sel.focusNode, sel.focusOffset);
  let start = Math.min(o1, o2);
  let end = Math.max(o1, o2);
  const plain = (block.runs || [])
    .filter(r => r.revType !== 'delete')
    .map(r => r.text || '')
    .join('');
  while (start < end && /\s/.test(plain[start])) start++;
  while (end > start && /\s/.test(plain[end - 1])) end--;
  if (end <= start) { hideSelBtn(); return; }
  state.pendingCommentSelection = {
    file: state.currentPv.name,
    paragraph: block.index,
    start,
    end,
    text: plain.slice(start, end),
  };
  let rect = range.getBoundingClientRect();
  if (!rect || (!rect.width && !rect.height)) rect = pEl.getBoundingClientRect();
  btn.textContent = `＋ 新增批注（${end - start} 字）`;
  btn.hidden = false;
  const bw = btn.offsetWidth || 132;
  const left = Math.min(window.innerWidth - bw - 8, Math.max(8, rect.left + rect.width / 2 - bw / 2));
  const top = Math.min(window.innerHeight - 42, Math.max(8, rect.bottom + 6));
  btn.style.left = Math.round(left) + 'px';
  btn.style.top = Math.round(top) + 'px';
}

function openCommentModal(info) {
  state.pendingComment = info;
  const modal = $('#commentModal');
  if (!modal) return;
  const paraLabel = Number.isFinite(info.paragraph) ? `第 ${info.paragraph + 1} 段` : '';
  $('#commentSubtitle').textContent = `${info.file} · ${paraLabel} · ${info.end - info.start} 字`;
  $('#commentAnchor').textContent = `「${info.text}」`;
  let saved = '';
  try { saved = localStorage.getItem('reviewhub.commentAuthor.v1') || ''; } catch (_) {}
  $('#commentAuthor').value = saved || '审阅人';
  $('#commentNote').value = '';
  const base = info.file.replace(/\.docx$/i, '').replace(/_批注(?:_\d+)?$/, '');
  $('#commentHint').textContent = `写回方式：在 uploads 中另存为「${base}_批注.docx」（重名自动追加 _2、_3…），原文件保持不变；保存后新文件会出现在左侧列表。`;
  hideSelBtn();
  modal.hidden = false;
  setTimeout(() => { const n = $('#commentNote'); if (n) n.focus(); }, 30);
}

function closeCommentModal() {
  const modal = $('#commentModal');
  if (modal) modal.hidden = true;
  state.pendingComment = null;
  const btn = $('#btnCommentSave');
  if (btn) btn.disabled = false;
}

async function submitComment() {
  const info = state.pendingComment;
  if (!info) return;
  const noteEl = $('#commentNote');
  const note = (noteEl.value || '').trim();
  if (!note) { toast('请填写批注内容'); noteEl.focus(); return; }
  const author = ($('#commentAuthor').value || '').trim() || '审阅人';
  const btn = $('#btnCommentSave');
  if (btn && btn.disabled) return;
  if (btn) btn.disabled = true;
  try {
    const res = await api('/api/docx/comment', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        file: info.file,
        paragraph: info.paragraph,
        start: info.start,
        end: info.end,
        note,
        author,
      }),
    });
    try { localStorage.setItem('reviewhub.commentAuthor.v1', author); } catch (_) {}
    closeCommentModal();
    await loadFiles();
    state.selected.add(res.saved);
    state.previews.delete(res.saved);
    state.active = res.saved;
    await refreshAll();
    const anchor = res.anchorText || info.text;
    toast(`已新增批注并写回：${res.saved}（「${anchor.slice(0, 16)}${anchor.length > 16 ? '…' : ''}」）`);
  } catch (e) {
    toast('新增批注失败：' + e.message);
  } finally {
    if (btn) btn.disabled = false;
  }
}

/* ---------- events ---------- */
function bindEvents() {
  $('#btnUpload').addEventListener('click', () => $('#fileInput').click());
  $('#fileInput').addEventListener('change', async (ev) => {
    const files = [...ev.target.files];
    if (!files.length) return;
    const fd = new FormData();
    for (const f of files) fd.append('files', f);
    try {
      const res = await api('/api/upload', { method: 'POST', body: fd });
      await loadFiles();
      for (const n of res.saved || []) { state.selected.add(n); state.previews.delete(n); }
      if (res.saved && res.saved.length) {
        state.active = res.saved[0];
        const applied = res.templateApplied || {};
        const tplCount = Object.values(applied).reduce((a, b) => a + b, 0);
        toast(`已上传 ${res.saved.length} 个文件`
          + (res.skipped && res.skipped.length ? `，忽略 ${res.skipped.length} 个不支持的文件` : '')
          + (tplCount ? `，已自动套用分类模板（${tplCount} 个图形）` : ''));
      } else {
        toast('没有可识别的文件（仅支持 eddx / docx / pdf）');
      }
      await refreshAll();
    } catch (e) {
      toast('上传失败：' + e.message);
    }
    ev.target.value = '';
  });

  $('#btnExport').addEventListener('click', async () => {
    const names = selectedNames();
    if (!names.length) { toast('请先勾选要导出的文件'); return; }
    if (!state.records.length) { toast('当前没有可导出的条目'); return; }
    if (window.__INLINE__) {
      const x = window.__INLINE__.xlsx;
      if (!x) { toast('该离线快照未内嵌 Excel 汇总'); return; }
      saveBlob(dataUrlToBlob(x.data), x.name);
      toast('已保存快照内嵌的 Excel 汇总（包含快照内全部文件）');
      return;
    }
    const btn = $('#btnExport');
    if (btn.disabled) return;
    btn.disabled = true;
    const redact = $('#chkRedact') && $('#chkRedact').checked ? '&redact=1' : '';
    const sim = '&similar=' + state.similarLevel;
    toast(redact ? '正在生成 Excel（已脱敏，隐藏本地路径）…' : '正在生成 Excel，请稍候…');
    try {
      const name = await downloadFromUrl('/api/export?' + qsFiles(names) + redact + sim, '审阅汇总.xlsx');
      toast('已导出：' + name);
    } catch (e) {
      toast('导出失败：' + e.message + '，请重试');
    } finally {
      btn.disabled = false;
    }
  });

  const btnHtml = $('#btnExportHtml');
  if (btnHtml) btnHtml.addEventListener('click', async () => {
    if (window.__INLINE__) { toast('当前已经是离线快照'); return; }
    const names = selectedNames();
    if (!names.length) { toast('请先勾选要导出的文件'); return; }
    if (!state.records.length) { toast('当前没有可导出的条目'); return; }
    if (btnHtml.disabled) return;
    btnHtml.disabled = true;
    const redact = $('#chkRedact') && $('#chkRedact').checked ? '&redact=1' : '';
    const sim = '&similar=' + state.similarLevel;
    toast(redact
      ? '正在生成离线 HTML 工作台（已脱敏，隐藏本地路径），请稍候…'
      : '正在生成离线 HTML 工作台（含预览与 Excel），请稍候…');
    try {
      const name = await downloadFromUrl('/api/export_html?' + qsFiles(names) + redact + sim, '审阅工作台.html');
      toast('已导出：' + name);
    } catch (e) {
      toast('导出失败：' + e.message + '，请重试');
    } finally {
      btnHtml.disabled = false;
    }
  });

  const btnBrief = $('#btnBrief');
  if (btnBrief) btnBrief.addEventListener('click', async () => {
    if (window.__INLINE__) { toast('离线快照不含简报，请使用本地工作台服务导出'); return; }
    const names = selectedNames();
    if (!names.length) { toast('请先勾选要导出的文件'); return; }
    if (!state.records.length) { toast('当前没有可导出的条目'); return; }
    if (btnBrief.disabled) return;
    btnBrief.disabled = true;
    toast('正在生成审阅简报，请稍候…');
    try {
      const name = await downloadFromUrl('/api/brief_html?' + qsFiles(names) + '&similar=' + state.similarLevel, '审阅简报.html');
      toast('已导出：' + name);
    } catch (e) {
      toast('导出失败：' + e.message + '，请重试');
    } finally {
      btnBrief.disabled = false;
    }
  });

  const btnResponse = $('#btnResponse');
  if (btnResponse) btnResponse.addEventListener('click', async () => {
    if (window.__INLINE__) { toast('离线快照不含答复表，请使用本地工作台服务导出'); return; }
    const names = selectedNames();
    if (!names.length) { toast('请先勾选要导出的文件'); return; }
    const commentCount = state.records.filter(r => r.locatorType === 'comment').length;
    if (!commentCount) { toast('当前没有可答复的批注（仅批注参与答复表）'); return; }
    if (btnResponse.disabled) return;
    btnResponse.disabled = true;
    toast('正在生成逐条答复表，请稍候…');
    try {
      const res = await fetch('/api/response_html', {
        method: 'POST',
        cache: 'no-store',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ files: names, similar: state.similarLevel, dispositions: state.dispositions }),
      });
      if (!res.ok) {
        let msg = `导出失败 (${res.status})`;
        try { const d = await res.json(); if (d.detail) msg = typeof d.detail === 'string' ? d.detail : JSON.stringify(d.detail); } catch (_) {}
        throw new Error(msg);
      }
      const blob = await res.blob();
      if (!blob.size) throw new Error('导出文件为空');
      const name = filenameFromDisposition(res.headers.get('Content-Disposition')) || '审阅答复表.html';
      saveBlob(blob, name);
      toast('已导出：' + name);
    } catch (e) {
      toast('导出失败：' + e.message + '，请重试');
    } finally {
      btnResponse.disabled = false;
    }
  });

  const btnMergeDocx = $('#btnMergeDocx');
  if (btnMergeDocx) btnMergeDocx.addEventListener('click', async () => {
    if (window.__INLINE__) { toast('离线快照不含合并批注功能，请使用本地工作台服务'); return; }
    const names = selectedNames().filter(n => /\.docx$/i.test(n));
    if (names.length < 2) { toast('请至少勾选两份 .docx 文件（同一文档的不同审阅版本）'); return; }
    if (btnMergeDocx.disabled) return;
    setMergeBusy(true);
    let preview;
    try {
      toast('正在检查合并冲突…');
      preview = await api('/api/merge_preview?' + qsFiles(names));
    } catch (e) {
      setMergeBusy(false);
      toast('检查合并冲突失败：' + e.message);
      return;
    }
    const hasIssues = (preview.conflicts || []).length
      || (preview.warnings || []).length
      || (preview.warningCount || 0)
      || (preview.skippedItems || []).length
      || (preview.skippedTotal || 0);
    if (!hasIssues) {
      await runMergeDocx(names);
      return;
    }
    state.pendingMerge = names;
    setMergeBusy(false);
    renderMergePreview(preview);
    const modal = $('#mergeModal');
    if (modal) modal.hidden = false;
  });
  const btnMergeCancel = $('#btnMergeCancel');
  if (btnMergeCancel) btnMergeCancel.addEventListener('click', () => {
    const modal = $('#mergeModal');
    if (modal) modal.hidden = true;
    state.pendingMerge = null;
  });
  const btnMergeConfirm = $('#btnMergeConfirm');
  if (btnMergeConfirm) btnMergeConfirm.addEventListener('click', async () => {
    const names = state.pendingMerge;
    const modal = $('#mergeModal');
    if (modal) modal.hidden = true;
    state.pendingMerge = null;
    if (!names || names.length < 2) return;
    await runMergeDocx(names);
  });
  const mergeModal = $('#mergeModal');
  if (mergeModal) mergeModal.addEventListener('click', (ev) => {
    if (ev.target === mergeModal) { mergeModal.hidden = true; state.pendingMerge = null; }
  });

  const btnTemplates = $('#btnTemplates');
  if (btnTemplates) btnTemplates.addEventListener('click', () => openTemplateModal());
  const btnTplClose = $('#btnTplClose');
  if (btnTplClose) btnTplClose.addEventListener('click', closeTemplateModal);
  const templateModal = $('#templateModal');
  if (templateModal) templateModal.addEventListener('click', (ev) => {
    if (ev.target === templateModal) closeTemplateModal();
  });
  document.addEventListener('keydown', (ev) => {
    if (ev.key === 'Escape') closeTemplateModal();
  });

  document.querySelectorAll('.filters .chip').forEach((chip) => {
    chip.addEventListener('click', () => {
      document.querySelectorAll('.filters .chip').forEach(c => c.classList.remove('active'));
      chip.classList.add('active');
      state.filter = chip.dataset.filter;
      renderRecords();
    });
  });
  document.querySelectorAll('#similarLevelBox [data-similar]').forEach((btn) => {
    btn.addEventListener('click', async () => {
      const level = btn.dataset.similar;
      if (level === state.similarLevel) return;
      state.similarLevel = level;
      document.querySelectorAll('#similarLevelBox [data-similar]').forEach(b => b.classList.toggle('active', b.dataset.similar === level));
      toast('相似批注阈值已切换为「' + ({ strict: '严格', standard: '标准', loose: '宽松' }[level]) + '」，正在重新聚类…');
      try {
        await refreshAll();
      } catch (e) {
        toast('重新聚类失败：' + e.message);
      }
    });
  });
  document.querySelectorAll('#revMode [data-revmode]').forEach((btn) => {
    btn.addEventListener('click', () => { setRevMode(btn.dataset.revmode); });
  });
  $('#searchInput').addEventListener('input', (e) => {
    state.search = e.target.value;
    renderRecords();
  });

  const btnCompare = $('#btnCompare');
  if (btnCompare) btnCompare.addEventListener('click', openCompare);
  const btnCompareClose = $('#btnCompareClose');
  if (btnCompareClose) btnCompareClose.addEventListener('click', closeCompare);
  const btnDiff = $('#btnDiff');
  if (btnDiff) btnDiff.addEventListener('click', openDiff);
  const btnDiffClose = $('#btnDiffClose');
  if (btnDiffClose) btnDiffClose.addEventListener('click', closeDiff);
  const diffModal = $('#diffModal');
  if (diffModal) {
    diffModal.addEventListener('click', (ev) => { if (ev.target === diffModal) closeDiff(); });
  }
  document.querySelectorAll('#diffFilters .chip').forEach((chip) => {
    chip.addEventListener('click', () => {
      document.querySelectorAll('#diffFilters .chip').forEach(c => c.classList.remove('active'));
      chip.classList.add('active');
      state.diffFilter = chip.dataset.dfilter;
      renderDiffRows();
    });
  });
  const compareModal = $('#compareModal');
  if (compareModal) {
    compareModal.addEventListener('click', (ev) => { if (ev.target === compareModal) closeCompare(); });
  }
  document.querySelectorAll('#compareFilters .chip').forEach((chip) => {
    chip.addEventListener('click', () => {
      document.querySelectorAll('#compareFilters .chip').forEach(c => c.classList.remove('active'));
      chip.classList.add('active');
      state.compareFilter = chip.dataset.cfilter;
      renderCompareRows();
    });
  });
  document.addEventListener('keydown', (ev) => {
    const modal = $('#compareModal');
    if (ev.key === 'Escape' && modal && !modal.hidden) closeCompare();
    const dmodal = $('#diffModal');
    if (ev.key === 'Escape' && dmodal && !dmodal.hidden) closeDiff();
  });

  $('#zoomIn').addEventListener('click', () => { state.zoom = Math.min(2.4, state.zoom * 1.15); if (state.active) renderPreview(state.active); });
  $('#zoomOut').addEventListener('click', () => { state.zoom = Math.max(0.35, state.zoom / 1.15); if (state.active) renderPreview(state.active); });
  $('#zoomFit').addEventListener('click', () => { state.zoom = 1; if (state.active) renderPreview(state.active); });

  let rz;
  window.addEventListener('resize', () => {
    clearTimeout(rz);
    rz = setTimeout(() => { if (state.active && state.records.length) renderPreview(state.active); }, 200);
  });

  // --- manual classification popover ---
  const cpop = $('#classifyPop');
  if (cpop) {
    $('#classifyInput').addEventListener('keydown', (ev) => {
      if (ev.key === 'Enter' && state.editingShape) {
        const val = $('#classifyInput').value.trim();
        if (val) applyClassify(state.editingShape.page, state.editingShape.shapeId, val);
      }
    });
    $('#classifyClear').addEventListener('click', () => {
      if (state.editingShape) applyClassify(state.editingShape.page, state.editingShape.shapeId, '未分类');
    });
    document.addEventListener('click', (ev) => {
      if (cpop.hidden) return;
      if (!cpop.contains(ev.target) && !ev.target.closest('.node')) closeClassifyPop();
    });
    document.addEventListener('keydown', (ev) => {
      if (ev.key === 'Escape' && cpop && !cpop.hidden) closeClassifyPop();
    });
  }

  // --- inline comment authoring (docx selection -> new comment modal) ---
  const addCommentBtn = $('#btnAddComment');
  if (addCommentBtn) {
    // keep the text selection alive while pressing the floating button
    addCommentBtn.addEventListener('mousedown', (ev) => ev.preventDefault());
    addCommentBtn.addEventListener('click', () => {
      if (state.pendingCommentSelection) openCommentModal(state.pendingCommentSelection);
      else hideSelBtn();
    });
  }
  document.addEventListener('mouseup', () => setTimeout(captureDocxSelection, 0));
  document.addEventListener('keyup', (ev) => {
    if (ev.shiftKey && state.currentPv) setTimeout(captureDocxSelection, 0);
  });
  document.addEventListener('mousedown', (ev) => {
    if (ev.target !== $('#btnAddComment')) hideSelBtn();
  });
  const commentModal = $('#commentModal');
  if (commentModal) commentModal.addEventListener('click', (ev) => {
    if (ev.target === commentModal) closeCommentModal();
  });
  const btnCommentSave = $('#btnCommentSave');
  if (btnCommentSave) btnCommentSave.addEventListener('click', submitComment);
  const btnCommentCancel = $('#btnCommentCancel');
  if (btnCommentCancel) btnCommentCancel.addEventListener('click', closeCommentModal);
  document.addEventListener('keydown', (ev) => {
    if (ev.key === 'Escape') { closeCommentModal(); hideSelBtn(); }
    const cm = $('#commentModal');
    if (cm && !cm.hidden && ev.key === 'Enter' && (ev.ctrlKey || ev.metaKey)) {
      ev.preventDefault();
      submitComment();
    }
  });
}

/* ---------- boot ---------- */
async function boot() {
  syncRevModeButtons();
  if (window.__INLINE__) {
    const up = $('#btnUpload');
    if (up) up.hidden = true;
    const bh = $('#btnExportHtml');
    if (bh) bh.hidden = true;
    const br = $('#btnResponse');
    if (br) br.hidden = true;
    const bb = $('#btnBrief');
    if (bb) bb.hidden = true;
    const bd = $('#btnDiff');
    if (bd) bd.hidden = true;
    const rt = document.querySelector('.redact-toggle');
    if (rt) rt.hidden = true;
    const slb = $('#similarLevelBox');
    if (slb) slb.hidden = true;
    const h1 = document.querySelector('.brand h1');
    if (h1) h1.textContent = '审阅文本汇总工作台 · 离线快照';
    const sub = document.querySelector('.brand p');
    if (sub) {
      const at = window.__INLINE__.generatedAt ? ` · 生成于 ${window.__INLINE__.generatedAt}` : '';
      sub.textContent = `离线快照${at} · 数据与页面图已内嵌，可离线查看与定位`;
    }
    document.title = '审阅文本汇总工作台 · 离线快照';
  }
  bindEvents();
  try {
    await loadFiles();
  } catch (e) {
    clearPreview('服务连接失败：' + e.message);
    return;
  }
  const params = new URLSearchParams(location.search);
  const viewFile = params.get('file');
  const viewShape = params.get('shape');
  const revParam = params.get('rev');
  if (revParam === 'markup' || revParam === 'original' || revParam === 'final') {
    state.revMode = revParam;
    syncRevModeButtons();
  }
  state.files.forEach(f => state.selected.add(f.name));
  if (viewFile && state.files.some(f => f.name === viewFile)) state.active = viewFile;
  await refreshAll();
  if (viewFile && viewShape) {
    const target = state.records.find(r => r.file === viewFile && String(r.locator) === String(viewShape));
    if (target) {
      selectRecord(target);
    } else {
      // 可能是未抽取的条目（如连接线），仍然尝试高亮形状
      markShapeSelected({ page: Number(params.get('page') || 1), file: viewFile, locator: viewShape }, true);
    }
  }
  if (params.get('compare') === '1' || params.get('compare') === 'true') {
    await openCompare();
  }
  if (params.get('diff') === '1' || params.get('diff') === 'true') {
    await openDiff();
  }
}

boot();
