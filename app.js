'use strict';

/* =========================================================
   Face Табель — учёт прихода/ухода по распознаванию лица
   Данные: localStorage браузера. Выгрузка: Excel (.xlsx)
   ========================================================= */

const MODELS_URL = 'https://cdn.jsdelivr.net/gh/justadudewhohacks/face-api.js@0.22.2/weights';
const MATCH_THRESHOLD = 0.55;          // порог совпадения лиц (евклидово расстояние)
const CAPTURE_MS = 6000;               // длительность записи лица при регистрации
const MIN_SAMPLES = 4;                 // минимум кадров для записи лица

const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => Array.from(r.querySelectorAll(s));
const sleep = ms => new Promise(r => setTimeout(r, ms));

const detectorOpts = () => new faceapi.TinyFaceDetectorOptions({ inputSize: 416, scoreThreshold: 0.4 });

/* ---------------- Хранилище ---------------- */
const store = {
  employees: [],
  attendance: {},           // ключ: "YYYY-MM-DD|empId" -> {date, empId, in, out}

  load() {
    try {
      this.employees = JSON.parse(localStorage.getItem('ft_employees')) || [];
      this.attendance = JSON.parse(localStorage.getItem('ft_attendance')) || {};
    } catch (e) {
      console.error('storage read error', e);
    }
  },
  saveEmp() {
    try { localStorage.setItem('ft_employees', JSON.stringify(this.employees)); }
    catch (e) { toast('Недостаточно места в хранилище браузера', 'err'); }
  },
  saveAtt() {
    try { localStorage.setItem('ft_attendance', JSON.stringify(this.attendance)); }
    catch (e) { toast('Недостаточно места в хранилище браузера', 'err'); }
  },
  rec(date, empId) {
    const key = `${date}|${empId}`;
    if (!this.attendance[key]) this.attendance[key] = { date, empId, in: '', out: '' };
    return this.attendance[key];
  },
  reset() {
    this.employees = [];
    this.attendance = {};
    localStorage.removeItem('ft_employees');
    localStorage.removeItem('ft_attendance');
  },
};

/* ---------------- Состояние ---------------- */
const state = {
  modelsReady: false,
  stream: null,
  facing: 'user',
  deviceId: null,
  activeTab: 'tabel',
  busy: false,        // идёт отметка
  capturing: false,   // идёт запись лица
};

/* ---------------- Элементы ---------------- */
const videoTabel = $('#videoTabel');
const videoReg = $('#videoReg');
const overlay = $('#overlay');
const regOverlay = $('#regOverlay');
const camStart = $('#camStart');
const regStart = $('#regStart');
const btnIn = $('#btnIn');
const btnOut = $('#btnOut');

/* =========================================================
   Вспомогательные
   ========================================================= */
function pad(n) { return String(n).padStart(2, '0'); }
function todayStr(d = new Date()) { return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; }
function nowHM(d = new Date()) { return `${pad(d.getHours())}:${pad(d.getMinutes())}`; }
function fmtDate(iso) {
  const [y, m, d] = iso.split('-');
  return `${d}.${m}.${y}`;
}
const DAYS = ['Вс', 'Пн', 'Вт', 'Ср', 'Чт', 'Пт', 'Сб'];
function dayName(iso) { return DAYS[new Date(iso + 'T00:00:00').getDay()]; }
function uid() { return 'e' + Date.now().toString(36) + Math.random().toString(36).slice(2, 7); }

let toastTimer;
function toast(msg, type = '') {
  const el = $('#toast');
  el.textContent = msg;
  el.className = 'toast ' + type;
  el.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { el.hidden = true; }, 3200);
}

function vibrate(pattern) { if (navigator.vibrate) navigator.vibrate(pattern); }

function flash(main, sub = '', isErr = false) {
  const el = $('#flash');
  el.innerHTML = `<span>${escapeHtml(main)}</span>${sub ? `<small>${escapeHtml(sub)}</small>` : ''}`;
  el.classList.toggle('err', isErr);
  el.classList.add('show');
  clearTimeout(el._t);
  el._t = setTimeout(() => el.classList.remove('show'), 1900);
}

function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

/* =========================================================
   Камера
   ========================================================= */
async function startCamera() {
  if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
    toast('Камера недоступна: нужен HTTPS или localhost', 'err');
    return false;
  }
  stopCamera();
  try {
    const constraints = {
      audio: false,
      video: state.deviceId
        ? { deviceId: { exact: state.deviceId }, width: { ideal: 1280 }, height: { ideal: 720 } }
        : { facingMode: state.facing, width: { ideal: 1280 }, height: { ideal: 720 } },
    };
    const stream = await navigator.mediaDevices.getUserMedia(constraints);
    state.stream = stream;

    for (const v of [videoTabel, videoReg]) {
      v.srcObject = stream;
      try { await v.play(); } catch (e) { /* autoplay */ }
    }

    camStart.hidden = true;
    regStart.hidden = true;
    updateMarkButtons();
    await fillDeviceList();
    return true;
  } catch (err) {
    console.error(err);
    if (err.name === 'NotAllowedError') toast('Доступ к камере запрещён в настройках браузера', 'err');
    else if (err.name === 'NotFoundError') toast('Камера не найдена', 'err');
    else toast('Ошибка камеры: ' + (err.message || err.name), 'err');
    return false;
  }
}

function stopCamera() {
  if (state.stream) {
    state.stream.getTracks().forEach(t => t.stop());
    state.stream = null;
  }
  for (const v of [videoTabel, videoReg]) v.srcObject = null;
  clearCanvas(overlay);
  clearCanvas(regOverlay);
}

async function fillDeviceList() {
  try {
    const devices = await navigator.mediaDevices.enumerateDevices();
    const cams = devices.filter(d => d.kind === 'videoinput');
    const sel = $('#camSelect');
    if (cams.length > 1) {
      sel.hidden = false;
      sel.innerHTML = cams.map((c, i) =>
        `<option value="${c.deviceId}">${escapeHtml(c.label || 'Камера ' + (i + 1))}</option>`).join('');
      if (state.deviceId) sel.value = state.deviceId;
    } else {
      sel.hidden = true;
    }
  } catch (e) { /* ignore */ }
}

function clearCanvas(cv) {
  const ctx = cv.getContext('2d');
  ctx && ctx.clearRect(0, 0, cv.width, cv.height);
}

/* =========================================================
   Распознавание
   ========================================================= */
function matchEmployee(descriptor) {
  let best = null;
  for (const emp of store.employees) {
    const dist = faceapi.euclideanDistance(descriptor, new Float32Array(emp.descriptor));
    if (!best || dist < best.dist) best = { emp, dist };
  }
  if (best && best.dist <= MATCH_THRESHOLD) return best;
  return null;
}

function faceArea(det) { return det.detection.box.width * det.detection.box.height; }

/* Живой цикл: рамки + имена на видео */
async function detectionLoop() {
  for (;;) {
    try {
      if (state.modelsReady && state.stream && state.activeTab === 'tabel' &&
          !state.busy && !state.capturing && videoTabel.readyState >= 2) {
        const dets = await faceapi
          .detectAllFaces(videoTabel, detectorOpts())
          .withFaceLandmarks()
          .withFaceDescriptors();
        drawDetections(dets);
      } else if (!state.stream || state.activeTab !== 'tabel') {
        await sleep(350);
      }
    } catch (e) {
      await sleep(500);
    }
    await sleep(140);
  }
}

function drawDetections(dets) {
  const v = videoTabel;
  if (overlay.width !== v.videoWidth) {
    overlay.width = v.videoWidth || 640;
    overlay.height = v.videoHeight || 480;
  }
  const ctx = overlay.getContext('2d');
  ctx.clearRect(0, 0, overlay.width, overlay.height);
  ctx.lineWidth = Math.max(3, overlay.width / 220);
  ctx.font = `700 ${Math.max(16, overlay.width / 34)}px system-ui, sans-serif`;
  ctx.textBaseline = 'bottom';

  for (const det of dets) {
    const b = det.detection.box;
    const m = matchEmployee(det.descriptor);
    const label = m ? m.emp.name : 'неизвестный';
    ctx.strokeStyle = m ? '#22c55e' : '#f59e0b';
    ctx.strokeRect(b.x, b.y, b.width, b.height);

    const tw = ctx.measureText(label).width + 16;
    const th = ctx.measureText(label).width > 0 ? Math.max(24, overlay.width / 26) : 24;
    const ly = Math.max(0, b.y - th - 4);
    ctx.fillStyle = m ? '#16a34a' : '#d97706';
    ctx.fillRect(b.x, ly, tw, th);
    ctx.fillStyle = '#fff';
    ctx.fillText(label, b.x + 8, ly + th - 5);
  }
}

/* Один кадр -> лучшее одиночное лицо */
async function grabSingleFace(video) {
  const dets = await faceapi
    .detectAllFaces(video, detectorOpts())
    .withFaceLandmarks()
    .withFaceDescriptors();

  if (!dets.length) return { error: 'Лицо не найдено — подойдите ближе к камере' };

  dets.sort((a, b) => faceArea(b) - faceArea(a));
  if (dets.length > 1 && faceArea(dets[1]) >= faceArea(dets[0]) * 0.5) {
    return { error: 'В кадре несколько лиц — останьтесь один в кадре' };
  }
  return { det: dets[0], all: dets };
}

/* =========================================================
   Отметка прихода / ухода
   ========================================================= */
async function mark(kind) {
  if (state.busy || state.capturing) return;
  if (!state.modelsReady) { toast('Модели ещё загружаются, подождите…'); return; }
  if (!store.employees.length) { toast('Сначала добавьте сотрудников', 'err'); return; }
  if (!state.stream) { const ok = await startCamera(); if (!ok) return; }

  state.busy = true;
  updateMarkButtons();

  try {
    const res = await grabSingleFace(videoTabel);
    if (res.error) { toast(res.error, 'err'); flash('Лицо не распознано', res.error, true); return; }

    const m = matchEmployee(res.det.descriptor);
    if (!m) { toast('Лицо не зарегистрировано — добавьте сотрудника', 'err'); flash('Неизвестное лицо', 'Зарегистрируйтесь в разделе «Сотрудники»', true); return; }

    const date = todayStr();
    const rec = store.rec(date, m.emp.id);
    const now = nowHM();

    if (kind === 'in') {
      if (rec.in) { toast(`${m.emp.name} уже отмечен: приход ${rec.in}`, 'err'); flash('Уже отмечен', `Приход в ${rec.in}`, true); return; }
      rec.in = now;
      store.saveAtt();
      flash(`${m.emp.name}`, `Приход ${now}`);
      toast(`Приход: ${m.emp.name} — ${now}`, 'ok');
      vibrate(120);
    } else {
      if (rec.out) { toast(`${m.emp.name} уже отмечен: уход ${rec.out}`, 'err'); flash('Уже отмечен', `Уход в ${rec.out}`, true); return; }
      rec.out = now;
      store.saveAtt();
      flash(`${m.emp.name}`, `Уход ${now}`);
      toast(`Уход: ${m.emp.name} — ${now}`, 'ok');
      vibrate(120);
      if (!rec.in) setTimeout(() => toast('Уход отмечен без прихода', 'err'), 1800);
    }

    renderToday();
    renderReport();
  } catch (e) {
    console.error(e);
    toast('Ошибка распознавания', 'err');
  } finally {
    state.busy = false;
    updateMarkButtons();
  }
}

function updateMarkButtons() {
  const on = state.modelsReady && !!state.stream && !state.capturing;
  btnIn.disabled = !on || state.busy;
  btnOut.disabled = !on || state.busy;
  $('#markHint').textContent = state.busy
    ? 'Распознаём лицо…'
    : on ? 'Нажмите кнопку и посмотрите в камеру'
         : 'Включите камеру, чтобы отмечаться';
}

/* =========================================================
   Регистрация сотрудника
   ========================================================= */
async function captureFace() {
  if (state.capturing) return;

  const name = $('#empName').value.trim();
  const position = $('#empPos').value.trim();
  if (!name) { toast('Введите имя сотрудника', 'err'); $('#empName').focus(); return; }
  if (!state.modelsReady) { toast('Модели ещё загружаются…'); return; }
  if (!state.stream) { const ok = await startCamera(); if (!ok) return; }

  state.capturing = true;
  $('#captureBtn').disabled = true;
  $('#regProgress').hidden = false;
  $('#regStatus').textContent = 'Запись лица… смотрите в камеру';
  updateMarkButtons();

  const samples = [];
  let lastDet = null;
  const start = Date.now();

  try {
    while (Date.now() - start < CAPTURE_MS && samples.length < 16) {
      const dets = await faceapi
        .detectAllFaces(videoReg, detectorOpts())
        .withFaceLandmarks()
        .withFaceDescriptors();

      if (dets.length === 1) {
        samples.push(dets[0].descriptor);
        lastDet = dets[0];
        drawRegBox(dets[0]);
        $('#regStatus').textContent = `Запись лица… кадров: ${samples.length}`;
      } else if (dets.length > 1) {
        $('#regStatus').textContent = 'В кадре несколько лиц — останьтесь один';
        drawRegBox(dets[0]);
      } else {
        $('#regStatus').textContent = 'Лицо не найдено — подойдите к камере';
        clearCanvas(regOverlay);
      }

      const pct = Math.min(100, Math.round((Date.now() - start) / CAPTURE_MS * 100));
      $('#regFill').style.width = pct + '%';
      await sleep(320);
    }

    if (samples.length < MIN_SAMPLES) {
      toast(`Не удалось записать лицо (кадров: ${samples.length}). Попробуйте ещё раз при лучшем свете.`, 'err');
      $('#regStatus').textContent = 'Неудачно — попробуйте ещё раз';
      return;
    }

    const avg = averageDescriptor(samples);
    const photo = cropThumb(videoReg, lastDet);
    const emp = {
      id: uid(),
      name,
      position,
      descriptor: Array.from(avg),
      photo,
      createdAt: new Date().toISOString(),
    };

    store.employees.push(emp);
    store.saveEmp();

    $('#empName').value = '';
    $('#empPos').value = '';
    $('#regStatus').textContent = `Готово! Кадров записано: ${samples.length}`;
    toast(`Сотрудник «${name}» зарегистрирован`, 'ok');
    vibrate([80, 60, 80]);
    renderStaff();
    renderToday();
    renderReport();
  } catch (e) {
    console.error(e);
    toast('Ошибка при записи лица', 'err');
  } finally {
    state.capturing = false;
    $('#captureBtn').disabled = false;
    setTimeout(() => {
      $('#regProgress').hidden = true;
      $('#regFill').style.width = '0%';
    }, 1600);
    clearCanvas(regOverlay);
    updateMarkButtons();
  }
}

function drawRegBox(det) {
  const v = videoReg;
  if (regOverlay.width !== v.videoWidth) {
    regOverlay.width = v.videoWidth || 640;
    regOverlay.height = v.videoHeight || 480;
  }
  const ctx = regOverlay.getContext('2d');
  ctx.clearRect(0, 0, regOverlay.width, regOverlay.height);
  const b = det.detection.box;
  ctx.strokeStyle = '#22c55e';
  ctx.lineWidth = Math.max(3, regOverlay.width / 220);
  ctx.strokeRect(b.x, b.y, b.width, b.height);
}

function averageDescriptor(samples) {
  const out = new Float32Array(128);
  for (const s of samples) for (let i = 0; i < 128; i++) out[i] += s[i];
  for (let i = 0; i < 128; i++) out[i] /= samples.length;
  return out;
}

function cropThumb(video, det) {
  try {
    const vw = video.videoWidth, vh = video.videoHeight;
    let sx = 0, sy = 0, sw = vw, sh = vh;
    if (det) {
      const b = det.detection.box;
      const padX = b.width * 0.35, padY = b.height * 0.35;
      sx = Math.max(0, b.x - padX);
      sy = Math.max(0, b.y - padY);
      sw = Math.min(vw - sx, b.width + padX * 2);
      sh = Math.min(vh - sy, b.height + padY * 2);
    }
    const c = document.createElement('canvas');
    c.width = 128; c.height = 128;
    c.getContext('2d').drawImage(video, sx, sy, sw, sh, 0, 0, 128, 128);
    return c.toDataURL('image/jpeg', 0.72);
  } catch (e) {
    return '';
  }
}

/* =========================================================
   Рендер списков
   ========================================================= */
function avatar(emp) {
  return emp.photo
    ? `<img src="${emp.photo}" alt="">`
    : `<div style="width:42px;height:42px;border-radius:50%;background:#e2e8f0;flex:none"></div>`;
}

function renderToday() {
  const date = todayStr();
  $('#todayDate').textContent = fmtDate(date) + ', ' + dayName(date);

  const rows = store.employees.map(emp => {
    const rec = store.attendance[`${date}|${emp.id}`] || {};
    return { emp, rec };
  });

  const came = rows.filter(r => r.rec.in).length;
  const left = rows.filter(r => r.rec.out).length;
  $('#todayStat').textContent = store.employees.length
    ? `пришло ${came} · ушло ${left}`
    : '0 сотрудников';

  const list = $('#todayList');
  if (!rows.length) {
    list.innerHTML = '<div class="empty">Нет сотрудников — добавьте их в разделе «Сотрудники»</div>';
    return;
  }
  list.innerHTML = rows.map(({ emp, rec }) => `
    <div class="row">
      ${avatar(emp)}
      <div class="who">
        <b>${escapeHtml(emp.name)}</b>
        <span>${escapeHtml(emp.position || '')}</span>
      </div>
      <div class="times">
        <span class="time ${rec.in ? 'in' : 'none'}">${rec.in || '—:—'}</span>
        <span class="time ${rec.out ? 'out' : 'none'}">${rec.out || '—:—'}</span>
      </div>
    </div>`).join('');
}

function renderStaff() {
  $('#empCount').textContent = store.employees.length;
  const list = $('#empList');

  if (!store.employees.length) {
    list.innerHTML = '<div class="empty">Никто не зарегистрирован. Заполните форму слева.</div>';
    return;
  }

  list.innerHTML = store.employees.map(emp => `
    <div class="row">
      ${avatar(emp)}
      <div class="who">
        <b>${escapeHtml(emp.name)}</b>
        <span>${escapeHtml(emp.position || 'без должности')}</span>
      </div>
      <div class="row-actions">
        <button class="mini-btn" data-rename="${emp.id}" title="Переименовать">✎</button>
        <button class="mini-btn del" data-del="${emp.id}" title="Удалить">✕</button>
      </div>
    </div>`).join('');
}

function renderReport() {
  const month = $('#monthPick').value;               // "YYYY-MM"
  const body = $('#reportBody');
  if (!month) return;

  const recs = Object.values(store.attendance)
    .filter(r => r.date.startsWith(month))
    .sort((a, b) => a.date.localeCompare(b.date) || a.empId.localeCompare(b.empId));

  if (!recs.length) {
    body.innerHTML = '<tr><td colspan="6" class="empty">Нет данных за выбранный месяц</td></tr>';
    $('#reportSummary').textContent = '';
    return;
  }

  body.innerHTML = recs.map(r => {
    const emp = store.employees.find(e => e.id === r.empId);
    const name = emp ? emp.name : '(удалён)';
    let chip, cls;
    if (r.in && r.out) { chip = 'Полный день'; cls = 'full'; }
    else if (r.in) { chip = 'Нет ухода'; cls = 'nohome'; }
    else { chip = 'Нет прихода'; cls = 'nocome'; }
    return `<tr>
      <td class="num">${fmtDate(r.date)}</td>
      <td>${dayName(r.date)}</td>
      <td>${escapeHtml(name)}</td>
      <td class="num">${r.in || '—'}</td>
      <td class="num">${r.out || '—'}</td>
      <td><span class="status-chip ${cls}">${chip}</span></td>
    </tr>`;
  }).join('');

  const full = recs.filter(r => r.in && r.out).length;
  $('#reportSummary').textContent = `Всего отметок: ${recs.length} · полных дней: ${full} · за ${month.replace('-', '.')}`;
}

/* =========================================================
   Excel
   ========================================================= */
function hmToMin(hm) {
  if (!hm) return null;
  const [h, m] = hm.split(':').map(Number);
  return h * 60 + m;
}
function minToHm(min) {
  min = Math.round(min);
  return `${pad(Math.floor(min / 60) % 24)}:${pad(min % 60)}`;
}
function avg(arr) {
  const v = arr.filter(x => x != null);
  return v.length ? v.reduce((a, b) => a + b, 0) / v.length : null;
}

function exportExcel() {
  const month = $('#monthPick').value;
  if (!month) { toast('Выберите месяц', 'err'); return; }
  if (typeof XLSX === 'undefined') { toast('Модуль Excel не загрузился (нет интернета?)', 'err'); return; }

  const recs = Object.values(store.attendance)
    .filter(r => r.date.startsWith(month))
    .sort((a, b) => a.date.localeCompare(b.date) || a.empId.localeCompare(b.empId));

  if (!recs.length) { toast('Нет данных за выбранный месяц', 'err'); return; }

  const empById = id => store.employees.find(e => e.id === id);

  // Лист 1 — подробный табель
  const detail = recs.map(r => {
    const emp = empById(r.empId);
    let status;
    if (r.in && r.out) status = 'Полный день';
    else if (r.in) status = 'Нет ухода';
    else status = 'Нет прихода';
    return {
      'Дата': fmtDate(r.date),
      'День недели': dayName(r.date),
      'Сотрудник': emp ? emp.name : '(удалён)',
      'Должность': emp && emp.position ? emp.position : '',
      'Приход': r.in || '',
      'Уход': r.out || '',
      'Статус': status,
    };
  });

  // Лист 2 — сводка по сотрудникам
  const byEmp = {};
  for (const r of recs) (byEmp[r.empId] = byEmp[r.empId] || []).push(r);

  const summary = Object.entries(byEmp).map(([id, rows]) => {
    const emp = empById(id);
    const ins = rows.map(r => hmToMin(r.in));
    const outs = rows.map(r => hmToMin(r.out));
    return {
      'Сотрудник': emp ? emp.name : '(удалён)',
      'Должность': emp && emp.position ? emp.position : '',
      'Дней с приходом': rows.filter(r => r.in).length,
      'Приходов': rows.filter(r => r.in).length,
      'Уходов': rows.filter(r => r.out).length,
      'Без ухода': rows.filter(r => r.in && !r.out).length,
      'Без прихода': rows.filter(r => !r.in && r.out).length,
      'Средний приход': avg(ins) != null ? minToHm(avg(ins)) : '—',
      'Средний уход': avg(outs) != null ? minToHm(avg(outs)) : '—',
    };
  }).sort((a, b) => a['Сотрудник'].localeCompare(b['Сотрудник'], 'ru'));

  const wb = XLSX.utils.book_new();
  const ws1 = XLSX.utils.json_to_sheet(detail);
  ws1['!cols'] = [{ wch: 12 }, { wch: 12 }, { wch: 24 }, { wch: 18 }, { wch: 10 }, { wch: 10 }, { wch: 14 }];
  XLSX.utils.book_append_sheet(wb, ws1, 'Табель');

  const ws2 = XLSX.utils.json_to_sheet(summary);
  ws2['!cols'] = [{ wch: 24 }, { wch: 18 }, { wch: 16 }, { wch: 10 }, { wch: 10 }, { wch: 12 }, { wch: 13 }, { wch: 15 }, { wch: 15 }];
  XLSX.utils.book_append_sheet(wb, ws2, 'Сводка');

  const fname = `Табель_${month}.xlsx`;
  XLSX.writeFile(wb, fname);
  toast(`Файл ${fname} скачан`, 'ok');
}

/* =========================================================
   События UI
   ========================================================= */
function switchTab(name) {
  state.activeTab = name;
  $$('.nav-btn').forEach(b => b.classList.toggle('active', b.dataset.tab === name));
  $$('.tab').forEach(t => t.classList.toggle('active', t.id === 'tab-' + name));

  if (name === 'report') renderReport();
  if (name === 'staff' && state.stream) {
    // поток уже прикреплён к обеим видео-элементам
    videoReg.play().catch(() => {});
  }
  if (name === 'tabel' && state.stream) videoTabel.play().catch(() => {});
}

function bindEvents() {
  $$('.nav-btn').forEach(b => b.addEventListener('click', () => switchTab(b.dataset.tab)));

  $('#startCamBtn').addEventListener('click', startCamera);
  $('#startRegCamBtn').addEventListener('click', startCamera);
  btnIn.addEventListener('click', () => mark('in'));
  btnOut.addEventListener('click', () => mark('out'));
  $('#captureBtn').addEventListener('click', captureFace);

  $('#flipCam').addEventListener('click', () => {
    state.deviceId = null;
    state.facing = state.facing === 'user' ? 'environment' : 'user';
    startCamera();
  });

  $('#camSelect').addEventListener('change', e => {
    state.deviceId = e.target.value;
    startCamera();
  });

  // Enter в форме регистрации
  $('#empPos').addEventListener('keydown', e => { if (e.key === 'Enter') captureFace(); });

  // Список сотрудников: удаление / переименование
  $('#empList').addEventListener('click', e => {
    const del = e.target.closest('[data-del]');
    const ren = e.target.closest('[data-rename]');
    if (del) {
      const emp = store.employees.find(x => x.id === del.dataset.del);
      if (!emp) return;
      if (confirm(`Удалить сотрудника «${emp.name}»? Его отметки в табеле останутся, но распознавание будет отключено.`)) {
        store.employees = store.employees.filter(x => x.id !== emp.id);
        store.saveEmp();
        renderStaff(); renderToday(); renderReport();
        toast('Сотрудник удалён');
      }
    }
    if (ren) {
      const emp = store.employees.find(x => x.id === ren.dataset.rename);
      if (!emp) return;
      const name = prompt('Новое имя:', emp.name);
      if (name && name.trim()) {
        emp.name = name.trim();
        store.saveEmp();
        renderStaff(); renderToday(); renderReport();
      }
    }
  });

  $('#monthPick').addEventListener('change', renderReport);
  $('#exportBtn').addEventListener('click', exportExcel);

  $('#clearBtn').addEventListener('click', () => {
    if (!confirm('Удалить ВСЕ данные (сотрудников и историю)? Это действие необратимо.')) return;
    if (!confirm('Точно удалить? Нажмите ОК.')) return;
    store.reset();
    renderStaff(); renderToday(); renderReport();
    toast('Все данные удалены');
  });
}

/* =========================================================
   Загрузка
   ========================================================= */
function setStatus(kind, text) {
  const bar = $('#statusBar');
  bar.className = 'status-bar ' + kind;
  bar.querySelector('.dot').className = 'dot ' + (kind === 'ready' ? '' : 'loading');
  $('#statusText').textContent = text;
}

async function loadModels() {
  if (typeof faceapi === 'undefined') {
    setStatus('error', 'Библиотека распознавания не загрузилась — проверьте интернет и обновите страницу');
    return;
  }
  try {
    setStatus('loading', 'Загрузка моделей распознавания…');
    await Promise.all([
      faceapi.nets.tinyFaceDetector.loadFromUri(MODELS_URL),
      faceapi.nets.faceLandmark68Net.loadFromUri(MODELS_URL),
      faceapi.nets.faceRecognitionNet.loadFromUri(MODELS_URL),
    ]);
    state.modelsReady = true;
    setStatus('ready', 'Готово к работе — модели загружены');
    updateMarkButtons();
  } catch (e) {
    console.error(e);
    setStatus('error', 'Не удалось загрузить модели — обновите страницу (нужен интернет)');
  }
}

function init() {
  store.load();

  // Месяц по умолчанию — текущий
  const now = new Date();
  $('#monthPick').value = `${now.getFullYear()}-${pad(now.getMonth() + 1)}`;

  bindEvents();
  renderStaff();
  renderToday();
  renderReport();
  updateMarkButtons();
  loadModels();
  detectionLoop();
}

document.addEventListener('DOMContentLoaded', init);
