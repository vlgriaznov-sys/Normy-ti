// ==============================================================================
// БЛОК 1 (из 5) app.js: Парсинг формул, геометрия, расчёт норм и localStorage
// ==============================================================================
const STORAGE_KEY = 'ti_norms_mobile_v1';

function evalCellFormula(rawText) {
  const s = String(rawText || '').trim();
  if (!s) return '';
  if (!s.startsWith('=')) {
    const val = parseStrictPositive(s);
    if (val === null) return '';
    return Number.isInteger(val) ? String(val) : String(val).replace('.', ',');
  }
  const expr = s.slice(1).trim().replace(/,/g, '.');
  if (!expr) return '';
  if (!/^[0-9+\-*/().\s]+$/.test(expr)) return '';
  try {
    const res = Function('"use strict"; return (' + expr + ');')();
    if (typeof res !== 'number' || Number.isNaN(res) || !Number.isFinite(res) || res < 0) return '';
    if (Number.isInteger(res)) return String(res);
    return Number(res.toFixed(6)).toString().replace('.', ',');
  } catch (e) {
    return '';
  }
}

function parseStrictPositive(valStr) {
  let s = String(valStr ?? '').trim();
  if (!s) return null;
  if (s.startsWith('=')) s = evalCellFormula(s);
  s = s.replace(/\s+/g, '').replace(/,/g, '.');
  const v = Number(s);
  if (!Number.isFinite(v) || v < 0) return null;
  return v;
}

function fmtRu(val, dec = 2) {
  const n = Number(val) || 0;
  return n.toFixed(dec).replace('.', ',');
}

function fmtTrunc2(val) {
  const n = Number(val) || 0;
  const s = n.toFixed(6);
  const [intPart, decPart] = s.split('.');
  return `${intPart},${decPart.slice(0, 2)}`;
}

function fmtExactCopy(val) {
  const n = Number(val) || 0;
  return n.toFixed(15).replace(/0+$/, '').replace(/\.$/, '').replace('.', ',') || '0';
}

function escHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function getElbowLengthM(dnCode) {
  const s = String(dnCode || '').trim().toUpperCase();
  if (!s.startsWith('DN')) return 0;
  const dnMm = parseFloat(s.replace('DN', ''));
  if (!Number.isFinite(dnMm)) return 0;
  return ((Math.PI * 1.5 * dnMm) / 2.0) / 1000.0;
}

function getValveAvgOdStr(dnCode) {
  const pair = VALVE_FLANGE_AVG_MAP[String(dnCode || '').trim().toUpperCase()];
  if (!pair) return '';
  const dVal = Number(pair[0]);
  return Number.isInteger(dVal) ? String(dVal) : String(dVal).replace('.', ',');
}

function getValveAvgLenM(dnCode) {
  const pair = VALVE_FLANGE_AVG_MAP[String(dnCode || '').trim().toUpperCase()];
  return pair ? Number(pair[1]) : 0;
}

function calcMinvataLayers(thMm, layersOn = true, stepMm = 100) {
  if (!layersOn || thMm <= 0 || stepMm <= 0) return 1;
  return Math.max(1, Math.ceil((thMm - 1e-9) / stepMm));
}

function makeDefaultSectionState(secKey) {
  const cfg = SECTION_DEFAULTS[secKey];
  return {
    rows: [['', '', '', '', '1,0', '', '']],
    coef_on: false, coef: '1,15',
    height_on: false, coef_height: '1,15',
    cramped_on: false, coef_cramped: '1,2',
    fab_on: false, fab_norm: cfg.fab_default,
    layers_on: true, layer_step_mm: '100',
    bulk_th: '', bulk_len: '',
    base_norm: cfg.base_norm, k_inc: cfg.k_inc,
    workers_list: new Array(2,2,2,2,2,3,3,4),
    manual_norms_1w: [null, null, null, null, null, null, null, null]
  };
}

function makeDefaultSummaryState() {
  return {
    rows: [['', '', '', '1,0', '']],
    pct_straight: '70', pct_fittings: '20', pct_valves: '10',
    mat_minvata: true, mat_cover: true, unit_mode: 'mp',
    coef_on: false, coef: '1,15',
    height_on: false, coef_height: '1,15',
    cramped_on: false, coef_cramped: '1,2',
    fab_on: false, fab_norm: '0,25',
    bulk_th: ''
  };
}

function createFreshAppState() {
  const st = {};
  Object.keys(SECTION_DEFAULTS).forEach(sk => {
    st[sk] = makeDefaultSectionState(sk);
  });
  st.summary_mix = makeDefaultSummaryState();
  return st;
}

let APP_STATE = createFreshAppState();
try {
  const saved = localStorage.getItem(STORAGE_KEY);
  if (saved) {
    const parsed = JSON.parse(saved);
    Object.assign(APP_STATE, parsed);
  }
} catch (e) {}

function saveAppState() {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(APP_STATE));
  } catch (e) {}
}

function buildSectionRanges(secKey) {
  const st = APP_STATE[secKey];
  const cfg = SECTION_DEFAULTS[secKey];
  const bNorm = parseStrictPositive(st.base_norm) || parseFloat(cfg.base_norm.replace(',', '.'));
  const kInc = parseStrictPositive(st.k_inc) || parseFloat(cfg.k_inc.replace(',', '.'));
  const wList = st.workers_list || new Array(2,2,2,2,2,3,3,4);
  const mList = st.manual_norms_1w || Array(8).fill(null);

  return DN_RANGES_BASE.map((r, idx) => {
    const workers = wList[idx] ? Number(wList[idx]) : r.workers;
    const mVal = mList[idx];
    const hasMan = mVal !== null && mVal !== undefined && Number(mVal) > 0;
    const norm1w = hasMan ? Number(mVal) : bNorm * Math.pow(kInc, idx);
    return {
      ...r,
      workers,
      manual_norm_1w: hasMan ? Number(mVal) : null,
      norm_1w: norm1w,
      norm_team: norm1w * workers
    };
  });
}

function matchDnRangeForSection(dnCode, rangesList) {
  const s = String(dnCode || '').trim().toUpperCase();
  if (!s.startsWith('DN')) return null;
  const dnVal = parseFloat(s.replace('DN', ''));
  if (!Number.isFinite(dnVal)) return null;
  return rangesList.find(r => (r.inc_min ? (r.dn_min <= dnVal && dnVal <= r.dn_max) : (r.dn_min < dnVal && dnVal <= r.dn_max))) || null;
}

function computeWeightedNormsDict(dnS, odMm, thMm, rcEff, pctS, pctF, pctV, cBase, cH, cCr, fabBaseM2) {
  const rngMs = matchDnRangeForSection(dnS, buildSectionRanges('minvata_straight'));
  if (!rngMs) return null;

  const rngCs = matchDnRangeForSection(dnS, buildSectionRanges('cover_straight'));
  const rngMf = matchDnRangeForSection(dnS, buildSectionRanges('minvata_fittings'));
  const rngCf = matchDnRangeForSection(dnS, buildSectionRanges('cover_fittings'));
  const rngMv = matchDnRangeForSection(dnS, buildSectionRanges('minvata_valves'));
  const rngCv = matchDnRangeForSection(dnS, buildSectionRanges('cover_valves'));

  const layersFor = (sk) => {
    const stk = APP_STATE[sk] || {};
    const lOn = stk.layers_on !== false;
    const lSt = parseStrictPositive(stk.layer_step_mm) || 100;
    return calcMinvataLayers(thMm, lOn, lSt);
  };

  const layMs = layersFor('minvata_straight');
  const layMf = layersFor('minvata_fittings');
  const layMv = layersFor('minvata_valves');

  const gMult = cBase * cH * cCr;
  const dM = odMm / 1000.0;
  const thM = thMm / 1000.0;

  const aStr = odMm > 0 ? Math.PI * (dM + 2 * thM) : 0;
  const vStr = (odMm > 0 && thMm > 0) ? Math.PI * (dM + thM) * thM : 0;

  const lFit = getElbowLengthM(dnS);
  const aFit = aStr * lFit;
  const vFit = vStr * lFit;

  const vfPair = VALVE_FLANGE_AVG_MAP[String(dnS || '').trim().toUpperCase()] || [odMm, 0.25];
  const dVm = Number(vfPair[0]) / 1000.0;
  const lVm = Number(vfPair[1]);
  const aVal = Math.PI * (dVm + 2 * thM) * lVm;
  const vVal = thMm > 0 ? Math.PI * (dVm + thM) * thM * lVm : 0;

  const fabEff = fabBaseM2 * cBase * rcEff;

  const weightedUnit = (items) => {
    let numSum = 0, wSum = 0;
    for (const [uNorm, geomVal, weight] of items) {
      if (geomVal > 0 && weight > 0) {
        numSum += (uNorm / geomVal) * weight;
        wSum += weight;
      }
    }
    return wSum > 0 ? numSum / wSum : 0;
  };

  const mStrU = rngMs.norm_team * layMs * gMult * rcEff;
  const mFitU = rngMf.norm_team * layMf * gMult * rcEff;
  const mValU = rngMv.norm_team * layMv * gMult * rcEff;

  const mM2 = weightedUnit([[mStrU, aStr, pctS], [mFitU, aFit, pctF], [mValU, aVal, pctV]]);
  const mM3 = weightedUnit([[mStrU, vStr, pctS], [mFitU, vFit, pctF], [mValU, vVal, pctV]]);
  const mMp = mM2 * aStr;

  const cStrU = rngCs.norm_team * gMult * rcEff + fabEff * aStr;
  const cFitU = rngCf.norm_team * gMult * rcEff + fabEff * aFit;
  const cValU = rngCv.norm_team * gMult * rcEff + fabEff * aVal;

  const cM2 = weightedUnit([[cStrU, aStr, pctS], [cFitU, aFit, pctF], [cValU, aVal, pctV]]);
  const cM3 = weightedUnit([[cStrU, vStr, pctS], [cFitU, vFit, pctF], [cValU, vVal, pctV]]);
  const cMp = cM2 * aStr;

  return {
    minvata: [mMp, mM2, mM3],
    cover: [cMp, cM2, cM3],
    total: [mMp + cMp, mM2 + cM2, mM3 + cM3]
  };
}
// --- Конец Блока 1 (из 5) ---
// ==============================================================================
// БЛОК 2 (из 5) app.js: Уведомления, копирование в буфер и боковое меню (оглавление)
// ==============================================================================
let activeSectionTitle = 'О программе / Назначение';
const undoStacks = {};

function showToast(msg) {
  const el = document.getElementById('toast');
  if (!el) return;
  el.textContent = msg;
  el.classList.add('show');
  clearTimeout(el._timer);
  el._timer = setTimeout(() => el.classList.remove('show'), 2200);
}

async function copyTextToClipboard(text, labelMsg) {
  try {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      await navigator.clipboard.writeText(text);
    } else {
      const ta = document.createElement('textarea');
      ta.value = text;
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.select();
      document.execCommand('copy');
      document.body.removeChild(ta);
    }
    showToast(labelMsg || `Скопировано: ${text}`);
  } catch (e) {
    showToast('Не удалось скопировать');
  }
}

function pushUndoSnapshot(key, rows) {
  if (!undoStacks[key]) undoStacks[key] = [];
  const snap = JSON.stringify(rows);
  const stack = undoStacks[key];
  if (!stack.length || stack[stack.length - 1] !== snap) {
    stack.push(snap);
    if (stack.length > 25) stack.shift();
  }
}

function openDrawer() {
  document.getElementById('navDrawer').classList.add('open');
  document.getElementById('drawerBackdrop').classList.add('open');
}

function closeDrawer() {
  document.getElementById('navDrawer').classList.remove('open');
  document.getElementById('drawerBackdrop').classList.remove('open');
}

const TOC_STRUCTURE = [
  { type: 'item', title: 'О программе / Назначение', icon: 'ℹ️', style: 'info' },
  { type: 'item', title: 'ИТОГО: Сводная норма', icon: '📊', style: 'summary' },
  {
    type: 'cat', title: 'ПРЯМЫЕ УЧАСТКИ', icon: '📏', bg: '#EFF6FF', fg: '#1E40AF',
    items: ['Минвата: Прямые участки', 'Покровный слой: Прямые участки']
  },
  {
    type: 'cat', title: 'ФИТИНГИ', icon: '↪️', bg: '#F0FDF4', fg: '#166534',
    items: ['Минвата: Фитинги', 'Покровный слой: Фитинги']
  },
  {
    type: 'cat', title: 'ЗРА И ФЛАНЦЕВЫЕ СОЕДИНЕНИЯ', icon: '⚙️', bg: '#F5F3FF', fg: '#5B21B6',
    items: ['Минвата: ЗРА и ФС', 'Покровный слой: ЗРА и ФС']
  },
  {
    type: 'cat', title: 'ВСПОМОГАТЕЛЬНЫЙ', icon: '📘', bg: '#FFF7ED', fg: '#C2410C',
    items: [
      'Коды изоляции (типы)',
      'Каталог материалов',
      'Конструктивные узлы',
      'Диапазоны диаметров (DN)',
      'Длины отводов',
      'Средние размеры ФС/ЗРА',
      'Слои: PIR (CINI)',
      'Слои: Пеностекло CG (CINI)',
      'Слои: Минвата'
    ]
  }
];

function renderToc() {
  const box = document.getElementById('tocContainer');
  box.innerHTML = '';

  TOC_STRUCTURE.forEach(entry => {
    if (entry.type === 'item') {
      const div = document.createElement('div');
      div.className = `toc-item ${entry.style || ''} ${activeSectionTitle === entry.title ? 'active' : ''}`;
      div.innerHTML = `<span>${entry.icon}</span><span>${escHtml(entry.title)}</span>`;
      div.onclick = () => {
        closeDrawer();
        selectSection(entry.title);
      };
      box.appendChild(div);
    } else if (entry.type === 'cat') {
      const hdr = document.createElement('div');
      hdr.className = 'toc-cat-hdr';
      hdr.style.background = entry.bg;
      hdr.style.color = entry.fg;
      hdr.innerHTML = `<span>${entry.icon} ${escHtml(entry.title)}</span><span>▾</span>`;

      const body = document.createElement('div');
      body.className = 'toc-cat-body';

      hdr.onclick = () => {
        body.classList.toggle('collapsed');
        hdr.lastElementChild.textContent = body.classList.contains('collapsed') ? '▸' : '▾';
      };

      entry.items.forEach(subTitle => {
        const sub = document.createElement('div');
        sub.className = `toc-item ${activeSectionTitle === subTitle ? 'active' : ''}`;
        sub.innerHTML = `<span>•</span><span>${escHtml(subTitle)}</span>`;
        sub.onclick = () => {
          closeDrawer();
          selectSection(subTitle);
        };
        body.appendChild(sub);
      });

      box.appendChild(hdr);
      box.appendChild(body);
    }
  });
}

function selectSection(title) {
  activeSectionTitle = title;
  document.getElementById('sectionTitle').textContent = title;
  renderToc();
  const root = document.getElementById('mainContent');
  root.innerHTML = '';

  if (title === 'О программе / Назначение') renderWelcomeView(root);
  else if (title === 'ИТОГО: Сводная норма') renderSummaryMixView(root);
  else if (title === 'Минвата: Прямые участки') renderSectionCalcView(root, 'minvata_straight');
  else if (title === 'Покровный слой: Прямые участки') renderSectionCalcView(root, 'cover_straight');
  else if (title === 'Минвата: Фитинги') renderSectionCalcView(root, 'minvata_fittings');
  else if (title === 'Покровный слой: Фитинги') renderSectionCalcView(root, 'cover_fittings');
  else if (title === 'Минвата: ЗРА и ФС') renderSectionCalcView(root, 'minvata_valves');
  else if (title === 'Покровный слой: ЗРА и ФС') renderSectionCalcView(root, 'cover_valves');
  else if (title === 'Коды изоляции (типы)') renderInsulationCodesView(root);
  else if (title === 'Каталог материалов') renderMaterialsCatalogView(root);
  else if (title === 'Конструктивные узлы') renderAssemblyNodesView(root);
  else if (title === 'Диапазоны диаметров (DN)') renderDnReferenceView(root);
  else if (title === 'Длины отводов') renderElbowLengthsView(root);
  else if (title === 'Средние размеры ФС/ЗРА') renderValveAvgView(root);
  else if (title === 'Слои: PIR (CINI)') renderLayersView(root, 'pir');
  else if (title === 'Слои: Пеностекло CG (CINI)') renderLayersView(root, 'cg');
  else if (title === 'Слои: Минвата') renderLayersView(root, 'minvata');
}
// --- Конец Блока 2 (из 5) ---
// ==============================================================================
// БЛОК 3А (из 5) app.js: Стартовый экран и рендер карточек раздела «ИТОГО»
// ==============================================================================
function renderWelcomeView(container) {
  container.innerHTML = [
    '<div class="info-banner">',
    '  <strong>Назначение программы</strong>',
    '  Мобильный справочник для расчёта нормативных трудозатрат (чел.-ч.) по видам теплоизоляционных работ.',
    '  Автоматически определяет диапазон диаметров по DN, подставляет наружный диаметр трубы, пересчитывает удельные нормы на м.п., м² и м³ и выгружает готовые расчёты в Excel.',
    '</div>',
    '<div class="card">',
    '  <div style="font-weight:700; margin-bottom:6px; color:#0F172A;">1. Прямые участки, Фитинги и ЗРА/ФС</div>',
    '  <div style="color:#334155; font-size:13px;">',
    '    • Исходные нормы, базовая ставка, послойность минваты и состав звена настраиваются в выдвижной панели вверху каждого раздела.<br><br>',
    '    • В разделах «Покровный слой» учитываются трудозатраты на изготовление элементов (по умолчанию 0,25 чел.-ч./м²).',
    '  </div>',
    '</div>',
    '<div class="card">',
    '  <div style="font-weight:700; margin-bottom:6px; color:#0F172A;">2. Работа на iPhone без интернета</div>',
    '  <div style="color:#334155; font-size:13px;">',
    '    • Все введённые данные автоматически сохраняются в памяти телефона.<br><br>',
    '    • Нажмите «Поделиться» → «На экран „Домой“» в Safari, чтобы запускать справочник как полноценное приложение с иконкой.',
    '  </div>',
    '</div>',
    '<div class="btn-row">',
    '  <button type="button" class="btn" id="btnGoSummary">📊 ИТОГО: Сводная норма</button>',
    '  <button type="button" class="btn sky" id="btnGoMinvata">📏 Минвата: Прямые</button>',
    '</div>'
  ].join('\n');

  document.getElementById('btnGoSummary').onclick = () => selectSection('ИТОГО: Сводная норма');
  document.getElementById('btnGoMinvata').onclick = () => selectSection('Минвата: Прямые участки');
}

function buildSummaryCardHtml(r, idx, st, ps, pf, pv, cb, ch, cc, fb, uIdx) {
  const dnOpts = Object.keys(DN_TO_OD_MAP);
  const [dnS, odS, thS, rcS, commS] = r;
  const odList = DN_TO_OD_MAP[dnS] || [];
  const rcVal = parseStrictPositive(rcS);
  const rcEff = (rcVal !== null && rcVal > 0) ? rcVal : 1.0;
  const odMm = parseStrictPositive(odS) || 0;
  const thMm = parseStrictPositive(thS) || 0;

  const nd = dnS
    ? computeWeightedNormsDict(dnS, odMm, thMm, rcEff, ps / 100, pf / 100, pv / 100, cb, ch, cc, fb)
    : null;

  let resHtml = '';
  if (nd) {
    const vM = nd.minvata[uIdx];
    const vC = nd.cover[uIdx];
    const vT = nd.total[uIdx];
    resHtml = '<div class="res-strip">';
    if (st.mat_minvata) {
      resHtml += `<div class="res-cell" data-copy="${fmtExactCopy(vM)}" data-lbl="Минвата"><div class="res-lbl">Минвата 📋</div><div class="res-val">${vM > 0 ? fmtTrunc2(vM) : '—'}</div></div>`;
    }
    if (st.mat_cover) {
      resHtml += `<div class="res-cell" data-copy="${fmtExactCopy(vC)}" data-lbl="Покровный"><div class="res-lbl">Покровн. 📋</div><div class="res-val">${vC > 0 ? fmtTrunc2(vC) : '—'}</div></div>`;
    }
    if (st.mat_minvata && st.mat_cover) {
      resHtml += `<div class="res-cell" data-copy="${fmtExactCopy(vT)}" data-lbl="Средняя"><div class="res-lbl">Средняя 📋</div><div class="res-val" style="color:#1D4ED8;">${vT > 0 ? fmtTrunc2(vT) : '—'}</div></div>`;
    }
    resHtml += '</div>';
  }

  return [
    `<div class="pos-card" data-ridx="${idx}">`,
    '  <div class="pos-head">',
    `    <span class="pos-num">Позиция #${idx + 1}</span>`,
    '    <button type="button" class="pos-del" data-act="del">🗑 Удалить</button>',
    '  </div>',
    '  <div class="grid-2" style="margin-bottom:7px;">',
    '    <div class="field-grp"><label>Диаметр (DN)</label>',
    `      <select data-field="dn"><option value="">— Выберите DN —</option>${dnOpts.map(d => `<option value="${d}" ${d === dnS ? 'selected' : ''}>${d}</option>`).join('')}</select>`,
    '    </div>',
    '    <div class="field-grp"><label>Ø нар., мм</label>',
    `      <select data-field="od" ${!odList.length ? 'disabled' : ''}>${odList.map(o => `<option value="${o}" ${o === odS ? 'selected' : ''}>${o}</option>`).join('')}</select>`,
    '    </div>',
    '  </div>',
    '  <div class="grid-3">',
    `    <div class="field-grp"><label>Толщ., мм</label><input type="text" inputmode="decimal" data-field="th" value="${escHtml(thS)}" placeholder="50" /></div>`,
    `    <div class="field-grp"><label>Коэф. поз.</label><input type="text" inputmode="decimal" data-field="rc" value="${escHtml(rcS)}" placeholder="1,0" /></div>`,
    `    <div class="field-grp"><label>Комментарий</label><input type="text" data-field="comm" value="${escHtml(commS)}" placeholder="Прим." /></div>`,
    '  </div>',
    resHtml,
    '</div>'
  ].join('\n');
}
// --- Конец Блока 3А (из 5) ---
// ==============================================================================
// БЛОК 3Б (из 5) app.js: Сборка интерфейса и логика сводного раздела «ИТОГО»
// ==============================================================================
function renderSummaryMixView(container) {
  const st = APP_STATE.summary_mix;
  const dnOpts = Object.keys(DN_TO_OD_MAP);

  st.rows = (st.rows || []).map(r => {
    const arr = Array.isArray(r) ? r : [];
    if (arr.length >= 7) return [arr[0] || '', arr[1] || '', arr[2] || '', arr[5] || '1,0', arr[6] || ''];
    return [arr[0] || '', arr[1] || '', arr[2] || '', arr[3] || '1,0', arr[4] || ''];
  });
  if (!st.rows.length) st.rows = [['', '', '', '1,0', '']];

  function redraw() {
    const ps = parseStrictPositive(st.pct_straight) ?? 0;
    const pf = parseStrictPositive(st.pct_fittings) ?? 0;
    const pv = parseStrictPositive(st.pct_valves) ?? 0;
    const pSum = ps + pf + pv;
    const sumOk = Math.abs(pSum - 100) < 0.01;

    const cb = st.coef_on ? (parseStrictPositive(st.coef) || 1.0) : 1.0;
    const ch = st.height_on ? (parseStrictPositive(st.coef_height) || 1.0) : 1.0;
    const cc = st.cramped_on ? (parseStrictPositive(st.coef_cramped) || 1.0) : 1.0;
    const fb = st.fab_on ? (parseStrictPositive(st.fab_norm) || 0.0) : 0.0;
    const gMult = cb * ch * cc;

    const uMode = st.unit_mode || 'mp';
    const uIdx = { mp: 0, m2: 1, m3: 2 }[uMode] ?? 0;
    const uLbl = { mp: 'чел.-ч/м.п.', m2: 'чел.-ч/м²', m3: 'чел.-ч/м³' }[uMode];

    const cardsHtml = st.rows.map((r, i) => buildSummaryCardHtml(r, i, st, ps, pf, pv, cb, ch, cc, fb, uIdx)).join('\n');

    container.innerHTML = [
      '<details class="drawer-box blue" open>',
      `  <summary><span>📊 Соотношение работ (%) и материалы</span><span style="color:${sumOk ? '#065F46' : '#B91C1C'};">${fmtRu(pSum, 0)}%</span></summary>`,
      '  <div class="drawer-inner">',
      '    <div class="grid-3" style="margin-bottom:8px;">',
      `      <div class="field-grp"><label>Прямые, %</label><input id="smPctS" type="text" inputmode="decimal" value="${escHtml(st.pct_straight)}" /></div>`,
      `      <div class="field-grp"><label>Фитинги, %</label><input id="smPctF" type="text" inputmode="decimal" value="${escHtml(st.pct_fittings)}" /></div>`,
      `      <div class="field-grp"><label>ЗРА и ФС, %</label><input id="smPctV" type="text" inputmode="decimal" value="${escHtml(st.pct_valves)}" /></div>`,
      '    </div>',
      '    <div class="grid-2" style="margin-bottom:8px;">',
      `      <label class="chk-pill" style="background:#DBEAFE; color:#1E40AF;"><input type="checkbox" id="smMatM" ${st.mat_minvata ? 'checked' : ''} /> Минвата</label>`,
      `      <label class="chk-pill" style="background:#DCFCE7; color:#166534;"><input type="checkbox" id="smMatC" ${st.mat_cover ? 'checked' : ''} /> Покровный</label>`,
      '    </div>',
      '    <div class="grid-3">',
      [['mp', 'ч / м.п.'], ['m2', 'ч / м²'], ['m3', 'ч / м³']].map(([v, t]) =>
        `<label class="chk-pill" style="background:#F1F5F9; margin-bottom:0; justify-content:center;"><input type="radio" name="smUnit" value="${v}" ${uMode === v ? 'checked' : ''} /> ${t}</label>`
      ).join(''),
      '    </div>',
      '  </div>',
      '</details>',
      '<details class="drawer-box">',
      '  <summary><span>⚙️ Коэффициенты и массовая толщина</span><span>▾</span></summary>',
      '  <div class="drawer-inner">',
      `    <label class="chk-pill" style="background:#FEF3C7; color:#B45309;"><input type="checkbox" id="smCoefOn" ${st.coef_on ? 'checked' : ''} /> Общий коэф. <input class="mini-inp" id="smCoefVal" type="text" inputmode="decimal" value="${escHtml(st.coef)}" /></label>`,
      `    <label class="chk-pill" style="background:#EFF6FF; color:#1D4ED8;"><input type="checkbox" id="smHOn" ${st.height_on ? 'checked' : ''} /> Коэф. высоты <input class="mini-inp" id="smHVal" type="text" inputmode="decimal" value="${escHtml(st.coef_height)}" /></label>`,
      `    <label class="chk-pill" style="background:#CCFBF1; color:#0F766E;"><input type="checkbox" id="smCrOn" ${st.cramped_on ? 'checked' : ''} /> Коэф. стеснён. <input class="mini-inp" id="smCrVal" type="text" inputmode="decimal" value="${escHtml(st.coef_cramped)}" /></label>`,
      `    <label class="chk-pill" style="background:#EDE9FE; color:#6D28D9;"><input type="checkbox" id="smFabOn" ${st.fab_on ? 'checked' : ''} /> Изгот. покр. (ч/м²) <input class="mini-inp" id="smFabVal" type="text" inputmode="decimal" value="${escHtml(st.fab_norm)}" /></label>`,
      `    <div style="display:flex; gap:6px; margin-top:8px;"><input id="smBulkTh" type="text" inputmode="decimal" value="${escHtml(st.bulk_th)}" placeholder="Толщина для всех, мм" /><button type="button" class="btn sky" id="smApplyBulk">Заполнить</button></div>`,
      '  </div>',
      '</details>',
      '<div class="btn-row">',
      '  <button type="button" class="btn" id="smAddRow">+ Позиция</button>',
      '  <button type="button" class="btn sky" id="smAddAll">+ Все DN</button>',
      '  <button type="button" class="btn indigo" id="smUndo">↩ Назад</button>',
      '  <button type="button" class="btn danger" id="smClearAll">Очистить</button>',
      '</div>',
      '<div class="grand-banner">',
      `  <div class="grand-title">Сводная норма (${uLbl}) • Общ. коэф. ${fmtRu(gMult, 3)}</div>`,
      '  <div style="font-size:12px;">Нажмите на ячейку результата в карточке, чтобы скопировать точное число.</div>',
      '</div>',
      cardsHtml
    ].join('\n');

    const bindVal = (id, key) => {
      const el = document.getElementById(id);
      if (el) el.onchange = () => { st[key] = evalCellFormula(el.value); saveAppState(); redraw(); };
    };
    bindVal('smPctS', 'pct_straight');
    bindVal('smPctF', 'pct_fittings');
    bindVal('smPctV', 'pct_valves');
    bindVal('smCoefVal', 'coef');
    bindVal('smHVal', 'coef_height');
    bindVal('smCrVal', 'coef_cramped');
    bindVal('smFabVal', 'fab_norm');

    document.getElementById('smMatM').onchange = (e) => {
      st.mat_minvata = e.target.checked;
      if (!st.mat_minvata && !st.mat_cover) st.mat_cover = true;
      saveAppState(); redraw();
    };
    document.getElementById('smMatC').onchange = (e) => {
      st.mat_cover = e.target.checked;
      if (!st.mat_minvata && !st.mat_cover) st.mat_minvata = true;
      saveAppState(); redraw();
    };
    container.querySelectorAll('input[name="smUnit"]').forEach(r => {
      r.onchange = () => { st.unit_mode = r.value; saveAppState(); redraw(); };
    });
    [['smCoefOn', 'coef_on'], ['smHOn', 'height_on'], ['smCrOn', 'cramped_on'], ['smFabOn', 'fab_on']].forEach(([id, k]) => {
      document.getElementById(id).onchange = (e) => { st[k] = e.target.checked; saveAppState(); redraw(); };
    });

    document.getElementById('smApplyBulk').onclick = () => {
      const v = evalCellFormula(document.getElementById('smBulkTh').value);
      st.bulk_th = v;
      if (v) { pushUndoSnapshot('summary_mix', st.rows); st.rows.forEach(r => { if (r[0]) r[2] = v; }); }
      saveAppState(); redraw();
    };
    document.getElementById('smAddRow').onclick = () => {
      pushUndoSnapshot('summary_mix', st.rows);
      st.rows.push(['', '', '', '1,0', '']);
      saveAppState(); redraw();
    };
    document.getElementById('smAddAll').onclick = () => {
      pushUndoSnapshot('summary_mix', st.rows);
      st.rows = st.rows.filter(r => r[0]);
      const thDef = evalCellFormula(document.getElementById('smBulkTh').value);
      dnOpts.forEach(d => st.rows.push([d, DN_TO_OD_MAP[d][0], thDef, '1,0', '']));
      saveAppState(); redraw();
    };
    document.getElementById('smUndo').onclick = () => {
      const stack = undoStacks.summary_mix;
      if (!stack || !stack.length) return;
      st.rows = JSON.parse(stack.pop());
      saveAppState(); redraw();
    };
    document.getElementById('smClearAll').onclick = () => {
      pushUndoSnapshot('summary_mix', st.rows);
      APP_STATE.summary_mix = makeDefaultSummaryState();
      saveAppState(); renderSummaryMixView(container);
    };

    container.querySelectorAll('.pos-card').forEach(card => {
      const idx = Number(card.dataset.ridx);
      card.querySelector('[data-act="del"]').onclick = () => {
        pushUndoSnapshot('summary_mix', st.rows);
        st.rows.splice(idx, 1);
        if (!st.rows.length) st.rows.push(['', '', '', '1,0', '']);
        saveAppState(); redraw();
      };
      card.querySelector('[data-field="dn"]').onchange = (e) => {
        pushUndoSnapshot('summary_mix', st.rows);
        const dn = e.target.value;
        st.rows[idx][0] = dn;
        st.rows[idx][1] = dn ? DN_TO_OD_MAP[dn][0] : '';
        saveAppState(); redraw();
      };
      card.querySelector('[data-field="od"]').onchange = (e) => {
        pushUndoSnapshot('summary_mix', st.rows);
        st.rows[idx][1] = e.target.value;
        saveAppState(); redraw();
      };
      card.querySelector('[data-field="th"]').onchange = (e) => {
        pushUndoSnapshot('summary_mix', st.rows);
        st.rows[idx][2] = evalCellFormula(e.target.value);
        saveAppState(); redraw();
      };
      card.querySelector('[data-field="rc"]').onchange = (e) => {
        pushUndoSnapshot('summary_mix', st.rows);
        const v = parseStrictPositive(evalCellFormula(e.target.value));
        st.rows[idx][3] = (v !== null && v > 0) ? (Number.isInteger(v) ? String(v) : String(v).replace('.', ',')) : '1,0';
        saveAppState(); redraw();
      };
      card.querySelector('[data-field="comm"]').onchange = (e) => {
        st.rows[idx][4] = e.target.value.trim();
        saveAppState();
      };
      card.querySelectorAll('.res-cell').forEach(cell => {
        cell.onclick = () => copyTextToClipboard(cell.dataset.copy, `${cell.dataset.lbl}: ${cell.dataset.copy}`);
      });
    });
  }
  redraw();
}
// --- Конец Блока 3Б (из 5) ---
// ==============================================================================
// БЛОК 4А (из 5) app.js: Расчёт и рендер карточек для 6 разделов
// ==============================================================================
function buildSectionCardHtml(r, idx, ctx) {
  const dnOpts = Object.keys(DN_TO_OD_MAP);
  const [dnS, odS, thS, qtyS, rcS, manFabS, commS] = r;
  const odList = DN_TO_OD_MAP[dnS] || [];
  const rng = dnS ? matchDnRangeForSection(dnS, ctx.secRanges) : null;
  const rcVal = parseStrictPositive(rcS);
  const rcEff = (rcVal !== null && rcVal > 0) ? rcVal : 1.0;
  const odMm = parseStrictPositive(odS) || 0;
  const thMm = parseStrictPositive(thS) || 0;
  const qtyVal = parseStrictPositive(qtyS) || 0;

  let resHtml = '';
  if (rng) {
    const layersCnt = ctx.isMinvata ? calcMinvataLayers(thMm, ctx.lOn, ctx.lStep) : 1;
    const dM = odMm / 1000.0;
    const thM = thMm / 1000.0;
    const uLen = ctx.secMode === 'fittings' ? getElbowLengthM(dnS) : (ctx.secMode === 'valves' ? getValveAvgLenM(dnS) : 1.0);
    const area1u = odMm > 0 ? Math.PI * (dM + 2 * thM) * uLen : 0;
    const vol1u = (odMm > 0 && thMm > 0) ? Math.PI * (dM + thM) * thM * uLen : 0;

    const manFVal = String(manFabS || '').trim() !== '' ? parseStrictPositive(manFabS) : null;
    const fabEffM2 = (ctx.hasFab && manFVal !== null) ? manFVal : (ctx.fabBaseM2 * ctx.cBase * rcEff);
    const lUnitFab = ctx.hasFab ? fabEffM2 * area1u : 0;
    const lUnit = (rng.norm_team * layersCnt * ctx.gMult * rcEff) + lUnitFab;
    const lM2 = area1u > 0 ? lUnit / area1u : 0;
    const lM3 = vol1u > 0 ? lUnit / vol1u : 0;

    const areaTot = area1u * qtyVal;
    const volTot = vol1u * qtyVal;
    const hrsTot = lUnit * qtyVal;

    ctx.totQ += qtyVal;
    ctx.totA += areaTot;
    ctx.totV += volTot;
    ctx.totH += hrsTot;
    ctx.totFabH += lUnitFab * qtyVal;

    if (qtyVal > 0) {
      if (!ctx.sumMap[rng.label]) ctx.sumMap[rng.label] = new Array(0,0,0,0);
      ctx.sumMap[rng.label][0] += qtyVal;
      ctx.sumMap[rng.label][1] += areaTot;
      ctx.sumMap[rng.label][2] += volTot;
      ctx.sumMap[rng.label][3] += hrsTot;
    }

    resHtml = [
      '<div class="res-strip">',
      `  <div class="res-cell" data-copy="${fmtExactCopy(lUnit)}" data-lbl="Чел.-ч/${ctx.unitShort}"><div class="res-lbl">Чел.-ч/${ctx.unitShort} 📋</div><div class="res-val">${fmtTrunc2(lUnit)}</div></div>`,
      `  <div class="res-cell" data-copy="${fmtExactCopy(lM2)}" data-lbl="Чел.-ч/м²"><div class="res-lbl">Чел.-ч/м² 📋</div><div class="res-val">${lM2 > 0 ? fmtTrunc2(lM2) : '—'}</div></div>`,
      `  <div class="res-cell" data-copy="${fmtExactCopy(lM3)}" data-lbl="Чел.-ч/м³"><div class="res-lbl">Чел.-ч/м³ 📋</div><div class="res-val">${lM3 > 0 ? fmtTrunc2(lM3) : '—'}</div></div>`,
      '</div>',
      '<div class="res-meta">',
      ctx.isMinvata ? `<span>Слоёв: <b>${layersCnt}</b></span>` : '',
      `  <span>S: <b>${fmtRu(areaTot, 2)} м²</b></span>`,
      `  <span>V: <b>${fmtRu(volTot, 3)} м³</b></span>`,
      `  <span>Итого: <strong>${fmtRu(hrsTot, 2)} чел.-ч.</strong></span>`,
      '</div>'
    ].join('\n');
  }

  const odFieldHtml = ctx.isValve
    ? `<input type="text" inputmode="decimal" data-field="od" value="${escHtml(odS)}" placeholder="Ø ср." />`
    : `<select data-field="od" ${!odList.length ? 'disabled' : ''}>${odList.map(o => `<option value="${o}" ${o === odS ? 'selected' : ''}>${o}</option>`).join('')}</select>`;

  return [
    `<div class="pos-card" data-ridx="${idx}">`,
    '  <div class="pos-head">',
    `    <span class="pos-num">Позиция #${idx + 1} ${rng ? `• ${rng.label}` : ''}</span>`,
    '    <button type="button" class="pos-del" data-act="del">🗑 Удалить</button>',
    '  </div>',
    '  <div class="grid-3" style="margin-bottom:7px;">',
    '    <div class="field-grp"><label>DN</label>',
    `      <select data-field="dn"><option value="">— DN —</option>${dnOpts.map(d => `<option value="${d}" ${d === dnS ? 'selected' : ''}>${d}</option>`).join('')}</select>`,
    '    </div>',
    `    <div class="field-grp"><label>${ctx.isValve ? 'Ø ср., мм' : 'Ø нар., мм'}</label>${odFieldHtml}</div>`,
    `    <div class="field-grp"><label>Толщ., мм</label><input type="text" inputmode="decimal" data-field="th" value="${escHtml(thS)}" placeholder="50" /></div>`,
    '  </div>',
    `  <div class="grid-${ctx.hasFab ? '3' : '2'}" style="margin-bottom:7px;">`,
    `    <div class="field-grp"><label>${ctx.isPiece ? 'Кол-во, шт.' : 'Длина, м.п.'}</label><input type="text" inputmode="decimal" data-field="qty" value="${escHtml(qtyS)}" placeholder="0" /></div>`,
    `    <div class="field-grp"><label>Коэф. поз.</label><input type="text" inputmode="decimal" data-field="rc" value="${escHtml(rcS)}" placeholder="1,0" /></div>`,
    ctx.hasFab ? `<div class="field-grp"><label>Изгот. ч/м²</label><input type="text" inputmode="decimal" data-field="fab" value="${escHtml(manFabS)}" placeholder="${escHtml(ctx.fabDefault)}" /></div>` : '',
    '  </div>',
    `  <div class="field-grp"><label>Комментарий</label><input type="text" data-field="comm" value="${escHtml(commS)}" placeholder="Примечание" /></div>`,
    resHtml,
    '</div>'
  ].join('\n');
}
// --- Конец Блока 4А (из 5) ---
// ==============================================================================
// БЛОК 4Б-1 (из 5) app.js: Отрисовка интерфейса 6 разделов
// ==============================================================================
function renderSectionCalcView(container, secKey) {
  const st = APP_STATE[secKey];
  const cfg = SECTION_DEFAULTS[secKey];
  const secMode = cfg.mode || 'straight';
  const isMinvata = Boolean(cfg.is_minvata);
  const isPiece = secMode === 'fittings' || secMode === 'valves';
  const isValve = secMode === 'valves';
  const hasFab = Boolean(cfg.has_fabrication);
  const unitShort = isPiece ? 'шт.' : 'м.п.';
  const dnOpts = Object.keys(DN_TO_OD_MAP);

  st.rows = (st.rows || []).map(r => {
    const arr = Array.isArray(r) ? r : [];
    if (arr.length === 6) {
      return [arr.at(0) || '', arr.at(1) || '', arr.at(2) || '', arr.at(3) || '', arr.at(4) || '1,0', '', arr.at(5) || ''];
    }
    return [arr.at(0) || '', arr.at(1) || '', arr.at(2) || '', arr.at(3) || '', arr.at(4) || '1,0', arr.at(5) || '', arr.at(6) || ''];
  });
  if (!st.rows.length) {
    st.rows = new Array(['', '', '', '', '1,0', '', '']);
  }

  function redraw() {
    const secRanges = buildSectionRanges(secKey);
    const cBase = st.coef_on ? (parseStrictPositive(st.coef) || 1.0) : 1.0;
    const cH = st.height_on ? (parseStrictPositive(st.coef_height) || 1.0) : 1.0;
    const cCr = st.cramped_on ? (parseStrictPositive(st.coef_cramped) || 1.0) : 1.0;
    const gMult = cBase * cH * cCr;
    const fabBaseM2 = (hasFab && st.fab_on) ? (parseStrictPositive(st.fab_norm) || 0.0) : 0.0;
    const lOn = isMinvata ? (st.layers_on !== false) : false;
    const lStep = parseStrictPositive(st.layer_step_mm) || 100;

    const ctx = {
      secRanges, secMode, isMinvata, isPiece, isValve, hasFab, unitShort,
      fabDefault: cfg.fab_default, cBase, gMult, fabBaseM2, lOn, lStep,
      totQ: 0, totA: 0, totV: 0, totH: 0, totFabH: 0, sumMap: {}
    };

    const cardsHtml = st.rows.map((r, i) => buildSectionCardHtml(r, i, ctx)).join('\n');

    const refRowsHtml = secRanges.map((r, rIdx) => {
      const n1Str = fmtRu(r.norm_1w, 4).replace(/0+$/, '').replace(/,$/, '');
      return '<tr>' +
        '<td style="font-weight:700;">' + r.label + '</td>' +
        '<td><input type="text" inputmode="numeric" class="ref-wrk-inp" data-ri="' + rIdx + '" value="' + r.workers + '" style="width:52px; text-align:center; padding:4px;" /></td>' +
        '<td><input type="text" inputmode="decimal" class="ref-n1-inp" data-ri="' + rIdx + '" value="' + n1Str + '" style="width:74px; text-align:center; padding:4px;" /></td>' +
        '<td style="font-weight:700; color:#1E3A8A;">' + fmtRu(r.norm_team, 4) + '</td>' +
        '</tr>';
    }).join('\n');

    const sumRowsHtml = secRanges.filter(r => ctx.sumMap[r.label]).map(r => {
      const item = ctx.sumMap[r.label];
      const sq = item.at(0);
      const sa = item.at(1);
      const sv = item.at(2);
      const sh = item.at(3);
      const qTxt = (isPiece && Number.isInteger(sq)) ? sq : fmtRu(sq, 2);
      return '<tr>' +
        '<td style="text-align:left; font-weight:700;">' + r.label + '</td>' +
        '<td>' + qTxt + '</td>' +
        '<td>' + fmtRu(sa, 2) + '</td>' +
        '<td>' + fmtRu(sv, 3) + '</td>' +
        '<td style="font-weight:700; color:#065F46;">' + fmtRu(sh, 2) + '</td>' +
        '</tr>';
    }).join('\n');

    const layersBlock = isMinvata
      ? '<label class="chk-pill" style="background:#FEF9C3; color:#854D0E;"><input type="checkbox" id="scLayersOn" ' + (lOn ? 'checked' : '') + ' /> Послойность (шаг, мм) <input class="mini-inp" id="scLayerStep" type="text" inputmode="decimal" value="' + escHtml(st.layer_step_mm) + '" /></label>'
      : '';

    const fabBlock = hasFab
      ? '<label class="chk-pill" style="background:#EDE9FE; color:#6D28D9;"><input type="checkbox" id="scFabOn" ' + (st.fab_on ? 'checked' : '') + ' /> Изготовление (ч/м²) <input class="mini-inp" id="scFabVal" type="text" inputmode="decimal" value="' + escHtml(st.fab_norm) + '" /></label>'
      : '';

    const fabInfo = (hasFab && ctx.totFabH > 0)
      ? '<div style="font-size:11.5px; margin-top:6px;">В т.ч. изготовление: <b>' + fmtRu(ctx.totFabH, 2) + ' чел.-ч.</b></div>'
      : '';

    const sumDrawer = sumRowsHtml
      ? '<details class="drawer-box"><summary><span>📑 Итоги по диапазонам DN</span><span>▾</span></summary><div class="drawer-inner"><div class="tbl-scroll"><table class="ref-tbl"><thead><tr><th>Диапазон</th><th>' + (isPiece ? 'Шт.' : 'М.п.') + '</th><th>S, м²</th><th>V, м³</th><th>Чел.-ч.</th></tr></thead><tbody>' + sumRowsHtml + '</tbody></table></div></div></details>'
      : '';

    const totQTxt = (isPiece && Number.isInteger(ctx.totQ)) ? ctx.totQ : fmtRu(ctx.totQ, 2);

    container.innerHTML = [
      '<details class="drawer-box blue">',
      '  <summary><span>📘 Исходные нормы и состав звена</span><span>▾</span></summary>',
      '  <div class="drawer-inner">',
      '    <div class="grid-2" style="margin-bottom:8px;">',
      '      <div class="field-grp"><label>База (1-й диап.), ч/' + unitShort + '</label><input id="scBaseNorm" type="text" inputmode="decimal" value="' + escHtml(st.base_norm) + '" /></div>',
      '      <div class="field-grp"><label>Коэф. увеличения</label><input id="scKInc" type="text" inputmode="decimal" value="' + escHtml(st.k_inc) + '" /></div>',
      '    </div>',
      layersBlock,
      '    <div class="tbl-scroll" style="margin-top:6px;">',
      '      <table class="ref-tbl"><thead><tr><th>Диапазон DN</th><th>Чел.</th><th>На 1 чел.</th><th>На звено</th></tr></thead>',
      '      <tbody>' + refRowsHtml + '</tbody></table>',
      '    </div>',
      '  </div>',
      '</details>',
      '<details class="drawer-box">',
      '  <summary><span>⚙️ Коэффициенты и массовое заполнение</span><span>▾</span></summary>',
      '  <div class="drawer-inner">',
      '    <label class="chk-pill" style="background:#FEF3C7; color:#B45309;"><input type="checkbox" id="scCoefOn" ' + (st.coef_on ? 'checked' : '') + ' /> Общий коэф. <input class="mini-inp" id="scCoefVal" type="text" inputmode="decimal" value="' + escHtml(st.coef) + '" /></label>',
      '    <label class="chk-pill" style="background:#EFF6FF; color:#1D4ED8;"><input type="checkbox" id="scHOn" ' + (st.height_on ? 'checked' : '') + ' /> Коэф. высоты <input class="mini-inp" id="scHVal" type="text" inputmode="decimal" value="' + escHtml(st.coef_height) + '" /></label>',
      '    <label class="chk-pill" style="background:#CCFBF1; color:#0F766E;"><input type="checkbox" id="scCrOn" ' + (st.cramped_on ? 'checked' : '') + ' /> Коэф. стеснён. <input class="mini-inp" id="scCrVal" type="text" inputmode="decimal" value="' + escHtml(st.coef_cramped) + '" /></label>',
      fabBlock,
      '    <div class="grid-2" style="margin-top:8px;">',
      '      <div style="display:flex; gap:4px;"><input id="scBulkTh" type="text" inputmode="decimal" value="' + escHtml(st.bulk_th) + '" placeholder="Толщ., мм" /><button type="button" class="btn sky sm" id="scApplyTh">Ок</button></div>',
      '      <div style="display:flex; gap:4px;"><input id="scBulkQty" type="text" inputmode="decimal" value="' + escHtml(st.bulk_len) + '" placeholder="' + (isPiece ? 'Шт.' : 'М.п.') + '" /><button type="button" class="btn sky sm" id="scApplyQty">Ок</button></div>',
      '    </div>',
      '  </div>',
      '</details>',
      '<div class="btn-row">',
      '  <button type="button" class="btn" id="scAddRow">+ Позиция</button>',
      '  <button type="button" class="btn sky" id="scAddAll">+ Все DN</button>',
      '  <button type="button" class="btn indigo" id="scUndo">↩ Назад</button>',
      '  <button type="button" class="btn danger" id="scClearAll">Очистить</button>',
      '</div>',
      '<div class="grand-banner">',
      '  <div class="grand-title">Общий итог (общ. коэф. ' + fmtRu(gMult, 3) + ')</div>',
      '  <div class="grand-grid">',
      '    <div class="grand-item">' + (isPiece ? 'Кол-во' : 'Длина') + '<b>' + totQTxt + ' ' + unitShort + '</b></div>',
      '    <div class="grand-item">Площадь<b>' + fmtRu(ctx.totA, 2) + ' м²</b></div>',
      '    <div class="grand-item">Объём<b>' + fmtRu(ctx.totV, 3) + ' м³</b></div>',
      '    <div class="grand-item">Трудозатраты<b>' + fmtRu(ctx.totH, 2) + ' чел.-ч.</b></div>',
      '  </div>',
      fabInfo,
      '</div>',
      sumDrawer,
      cardsHtml
    ].join('\n');
// --- Конец Блока 4Б-1 (из 5) ---
// ==============================================================================
// БЛОК 4Б-2 (из 5) app.js: Обработчики событий 6 разделов
// ==============================================================================
    document.getElementById('scBaseNorm').onchange = (e) => {
      st.base_norm = evalCellFormula(e.target.value) || cfg.base_norm;
      st.manual_norms_1w = Array(8).fill(null);
      saveAppState(); redraw();
    };
    document.getElementById('scKInc').onchange = (e) => {
      st.k_inc = evalCellFormula(e.target.value) || cfg.k_inc;
      st.manual_norms_1w = Array(8).fill(null);
      saveAppState(); redraw();
    };
    if (isMinvata) {
      document.getElementById('scLayersOn').onchange = (e) => { st.layers_on = e.target.checked; saveAppState(); redraw(); };
      document.getElementById('scLayerStep').onchange = (e) => { st.layer_step_mm = evalCellFormula(e.target.value) || '100'; saveAppState(); redraw(); };
    }

    container.querySelectorAll('.ref-wrk-inp').forEach(inp => {
      inp.onchange = () => {
        const ri = Number(inp.dataset.ri);
        const v = parseStrictPositive(inp.value);
        if (v !== null && v > 0) st.workers_list[ri] = Math.max(1, Math.round(v));
        saveAppState(); redraw();
      };
    });
    container.querySelectorAll('.ref-n1-inp').forEach(inp => {
      inp.onchange = () => {
        const ri = Number(inp.dataset.ri);
        const raw = inp.value.trim();
        if (!raw) {
          st.manual_norms_1w[ri] = null;
        } else {
          const v = parseStrictPositive(evalCellFormula(raw));
          if (v !== null && v > 0) {
            st.manual_norms_1w[ri] = v;
            if (ri === 0) st.base_norm = String(v).replace('.', ',');
          }
        }
        saveAppState(); redraw();
      };
    });

    const chkPairs = new Array(['scCoefOn', 'coef_on'], ['scHOn', 'height_on'], ['scCrOn', 'cramped_on']);
    chkPairs.forEach(pair => {
      document.getElementById(pair.at(0)).onchange = (e) => { st[pair.at(1)] = e.target.checked; saveAppState(); redraw(); };
    });

    const valPairs = new Array(['scCoefVal', 'coef'], ['scHVal', 'coef_height'], ['scCrVal', 'coef_cramped']);
    valPairs.forEach(pair => {
      document.getElementById(pair.at(0)).onchange = (e) => { st[pair.at(1)] = evalCellFormula(e.target.value) || '1,0'; saveAppState(); redraw(); };
    });

    if (hasFab) {
      document.getElementById('scFabOn').onchange = (e) => { st.fab_on = e.target.checked; saveAppState(); redraw(); };
      document.getElementById('scFabVal').onchange = (e) => { st.fab_norm = evalCellFormula(e.target.value) || cfg.fab_default; saveAppState(); redraw(); };
    }

    document.getElementById('scApplyTh').onclick = () => {
      const v = evalCellFormula(document.getElementById('scBulkTh').value);
      st.bulk_th = v;
      if (v) { pushUndoSnapshot(secKey, st.rows); st.rows.forEach(r => { if (r.at(0)) r[2] = v; }); }
      saveAppState(); redraw();
    };
    document.getElementById('scApplyQty').onclick = () => {
      const v = evalCellFormula(document.getElementById('scBulkQty').value);
      st.bulk_len = v;
      if (v) { pushUndoSnapshot(secKey, st.rows); st.rows.forEach(r => { if (r.at(0)) r[3] = v; }); }
      saveAppState(); redraw();
    };
    document.getElementById('scAddRow').onclick = () => {
      pushUndoSnapshot(secKey, st.rows);
      st.rows.push(['', '', '', '', '1,0', '', '']);
      saveAppState(); redraw();
    };
    document.getElementById('scAddAll').onclick = () => {
      pushUndoSnapshot(secKey, st.rows);
      st.rows = st.rows.filter(r => r.at(0));
      const thDef = evalCellFormula(document.getElementById('scBulkTh').value);
      dnOpts.forEach(d => {
        const odDef = isValve ? getValveAvgOdStr(d) : DN_TO_OD_MAP[d].at(0);
        st.rows.push([d, odDef, thDef, '', '1,0', '', '']);
      });
      saveAppState(); redraw();
    };
    document.getElementById('scUndo').onclick = () => {
      const stack = undoStacks[secKey];
      if (!stack || !stack.length) return;
      st.rows = JSON.parse(stack.pop());
      saveAppState(); redraw();
    };
    document.getElementById('scClearAll').onclick = () => {
      pushUndoSnapshot(secKey, st.rows);
      APP_STATE[secKey] = makeDefaultSectionState(secKey);
      saveAppState(); renderSectionCalcView(container, secKey);
    };

    container.querySelectorAll('.pos-card').forEach(card => {
      const idx = Number(card.dataset.ridx);
      card.querySelector('[data-act="del"]').onclick = () => {
        pushUndoSnapshot(secKey, st.rows);
        st.rows.splice(idx, 1);
        if (!st.rows.length) st.rows = new Array(['', '', '', '', '1,0', '', '']);
        saveAppState(); redraw();
      };
      card.querySelector('[data-field="dn"]').onchange = (e) => {
        pushUndoSnapshot(secKey, st.rows);
        const dn = e.target.value;
        st.rows[idx][0] = dn;
        st.rows[idx][1] = dn ? (isValve ? getValveAvgOdStr(dn) : DN_TO_OD_MAP[dn].at(0)) : '';
        saveAppState(); redraw();
      };
      card.querySelector('[data-field="od"]').onchange = (e) => {
        pushUndoSnapshot(secKey, st.rows);
        st.rows[idx][1] = isValve ? evalCellFormula(e.target.value) : e.target.value;
        saveAppState(); redraw();
      };
      card.querySelector('[data-field="th"]').onchange = (e) => {
        pushUndoSnapshot(secKey, st.rows);
        st.rows[idx][2] = evalCellFormula(e.target.value);
        saveAppState(); redraw();
      };
      card.querySelector('[data-field="qty"]').onchange = (e) => {
        pushUndoSnapshot(secKey, st.rows);
        st.rows[idx][3] = evalCellFormula(e.target.value);
        saveAppState(); redraw();
      };
      card.querySelector('[data-field="rc"]').onchange = (e) => {
        pushUndoSnapshot(secKey, st.rows);
        const v = parseStrictPositive(evalCellFormula(e.target.value));
        st.rows[idx][4] = (v !== null && v > 0) ? (Number.isInteger(v) ? String(v) : String(v).replace('.', ',')) : '1,0';
        saveAppState(); redraw();
      };
      const fabInp = card.querySelector('[data-field="fab"]');
      if (fabInp) {
        fabInp.onchange = (e) => {
          pushUndoSnapshot(secKey, st.rows);
          st.rows[idx][5] = e.target.value.trim() ? evalCellFormula(e.target.value) : '';
          saveAppState(); redraw();
        };
      }
      card.querySelector('[data-field="comm"]').onchange = (e) => {
        st.rows[idx][6] = e.target.value.trim();
        saveAppState();
      };
      card.querySelectorAll('.res-cell').forEach(cell => {
        cell.onclick = () => copyTextToClipboard(cell.dataset.copy, cell.dataset.lbl + ': ' + cell.dataset.copy);
      });
    });
  }
  redraw();
}
// --- Конец Блока 4Б-2 (из 5) ---
// ==============================================================================
// БЛОК 5А (из 5) app.js: Справочники, Каталог материалов с фото и узлы
// ==============================================================================
function renderInsulationCodesView(root) {
  const tagColors = {
    cold: 'background:#E0F2FE; color:#0C4A6E;',
    hot: 'background:#FEF3C7; color:#78350F;',
    acoustic: 'background:#DCFCE7; color:#14532D;',
    safety: 'background:#F1F5F9; color:#1E293B;'
  };
  let selIdx = 0;

  function render() {
    const it = INSULATION_CODES_DATA[selIdx];
    const rowsHtml = INSULATION_CODES_DATA.map((row, idx) => {
      const cls = idx === selIdx ? 'selected' : '';
      const stl = tagColors[row.at(9)] || '';
      return '<tr data-cidx="' + idx + '" class="' + cls + '" style="' + stl + ' cursor:pointer;">' +
        '<td><b>' + escHtml(row.at(0)) + '</b></td>' +
        '<td style="text-align:left;">' + escHtml(row.at(1)) + '</td>' +
        '<td>' + escHtml(row.at(2)) + '</td>' +
        '<td>' + escHtml(row.at(8)) + '</td>' +
        '</tr>';
    }).join('\n');

    root.innerHTML = [
      '<div class="card">',
      '  <div style="font-weight:800; color:#1E3A8A; margin-bottom:6px;">Конструкция пирога: [' + escHtml(it.at(0)) + '] — ' + escHtml(it.at(1)) + '</div>',
      '  <div style="font-size:13px; color:#1E293B; line-height:1.5;">',
      '    • <b>Основной слой:</b> ' + escHtml(it.at(2)) + '<br>',
      '    • <b>Отражающий слой:</b> ' + escHtml(it.at(3)) + '<br>',
      '    • <b>Опорные конструкции:</b> ' + escHtml(it.at(4)) + '<br>',
      '    • <b>Звукоизоляция:</b> ' + escHtml(it.at(5)) + '<br>',
      '    • <b>Пароизоляция:</b> ' + escHtml(it.at(6)) + '<br>',
      '    • <b>Предохранительный слой:</b> ' + escHtml(it.at(7)) + '<br>',
      '    • <b>Наружная облицовка:</b> ' + escHtml(it.at(8)),
      '  </div>',
      '</div>',
      '<div class="tbl-scroll"><table class="ref-tbl">',
      '  <thead><tr><th>Код</th><th>Назначение изоляции</th><th>Основной материал</th><th>Облицовка</th></tr></thead>',
      '  <tbody>' + rowsHtml + '</tbody>',
      '</table></div>'
    ].join('\n');

    root.querySelectorAll('tr[data-cidx]').forEach(tr => {
      tr.onclick = () => { selIdx = Number(tr.dataset.cidx); render(); };
    });
  }
  render();
}

function renderMaterialsCatalogView(root) {
  let matIdx = 0;
  let photoIdx = 0;

  function render() {
    const item = MATERIALS_CATALOG_DATA[matIdx];
    const photos = item.photos || [];
    if (photoIdx >= photos.length) photoIdx = 0;
    const curPhoto = photos[photoIdx] || new Array('', '');
    const capTxt = curPhoto.at(0);
    const imgSrc = curPhoto.at(1);

    const photoTabsHtml = photos.length > 1
      ? '<div class="btn-row" style="margin-top:6px; margin-bottom:2px;">' +
        photos.map((p, pi) => '<button type="button" class="btn sm ' + (pi === photoIdx ? '' : 'light') + '" data-pidx="' + pi + '">' + escHtml(p.at(0)) + '</button>').join('') +
        '</div>'
      : '';

    const capCounter = photos.length > 1 ? ('Фото ' + (photoIdx + 1) + ' из ' + photos.length + ': ') : '';

    root.innerHTML = [
      '<div class="card">',
      '  <div class="field-grp" style="margin-bottom:8px;"><label>Выберите материал / элемент из каталога:</label>',
      '    <select id="matSelector">' + MATERIALS_CATALOG_DATA.map((m, i) => '<option value="' + i + '" ' + (i === matIdx ? 'selected' : '') + '>' + escHtml(m.name) + '</option>').join('') + '</select>',
      '  </div>',
      '  <div style="font-size:16px; font-weight:800; color:#0F172A;">' + escHtml(item.name) + '</div>',
      '  <div class="badge-row">',
      '    <span class="badge" style="background:#DBEAFE; color:#1E40AF;">' + escHtml(item.tag) + '</span>',
      '    <span class="badge" style="background:#FEF3C7; color:#92400E;">' + escHtml(item.temp) + '</span>',
      '    <span class="badge" style="background:#DCFCE7; color:#166534;">' + escHtml(item.unit) + '</span>',
      '  </div>',
      photoTabsHtml,
      '  <div class="mat-photo-box"><img src="' + imgSrc + '" alt="' + escHtml(capTxt) + '" onerror="this.style.display=\'none\'; this.parentElement.innerHTML=\'<span style=color:#64748B;font-size:12px;>Фото не найдено: ' + imgSrc + '</span>\';" /></div>',
      '  <div style="text-align:center; font-size:12px; font-weight:700; color:#475569; margin-bottom:8px;">' + capCounter + escHtml(capTxt) + '</div>',
      '  <div style="background:#F8FAFC; border:1px solid #E2E8F0; border-radius:9px; padding:10px; font-size:13px; white-space:pre-line; color:#1E293B;">' + escHtml(item.desc) + '</div>',
      '</div>'
    ].join('\n');

    document.getElementById('matSelector').onchange = (e) => { matIdx = Number(e.target.value); photoIdx = 0; render(); };
    root.querySelectorAll('[data-pidx]').forEach(btn => {
      btn.onclick = () => { photoIdx = Number(btn.dataset.pidx); render(); };
    });
  }
  render();
}

function renderAssemblyNodesView(root) {
  const nodes = new Array(
    new Array('1. Прямые участки', 'Цилиндры с тепловым замком или прошивные маты с разбежкой швов. На трубах свыше DN250 устанавливаются опорные кольца с шагом 950 мм. Сверху — металлические кожухи с зигами жёсткости и бандажами.'),
    new Array('2. Отводы 90°', 'Сегменты цилиндров с «заусовкой» или обёртывание матами по дуге L = (π · 1,5·DN) / 2. Покровный слой выполняется из 4–6 лепестков («рыбья чешуя») с нахлёстом 30–50 мм по стоку воды.'),
    new Array('3. Тройники', 'Подрезка утеплителя основной магистрали и врезки «в седло» без мостиков холода. Металлическая врезка-седловина герметизируется по воротниковому шву.'),
    new Array('4. Переходы', 'Клиновидная подрезка утеплителя по конусу. Конусная металлическая обечайка с зигами жёсткости и нахлёстом на примыкающие прямые участки.'),
    new Array('5. Фланцевое соединение', 'Съёмный металлический короб на замках-лягушках для ревизии болтовых соединений без демонтажа основной изоляции трубы.'),
    new Array('6. ЗРА (арматура)', 'Разборный короб или съёмный термочехол с герметизированным вырезом под шток/бугель. Габариты приняты по ГОСТ 3706 и фланцам PN16 по ГОСТ 33259.')
  );
  root.innerHTML = nodes.map(pair => '<div class="card"><div style="font-weight:800; color:#1E3A8A; margin-bottom:4px;">' + escHtml(pair.at(0)) + '</div><div style="font-size:13px; color:#334155;">' + escHtml(pair.at(1)) + '</div></div>').join('\n');
}

function renderDnReferenceView(root) {
  const rows = DN_RANGES_BASE.map((r, i) => '<tr><td>' + (i + 1) + '</td><td><b>' + r.label + '</b></td><td style="text-align:left;">' + r.dns_list + '</td><td style="text-align:left;">' + r.ods_list + '</td></tr>').join('');
  root.innerHTML = '<div class="tbl-scroll"><table class="ref-tbl"><thead><tr><th>№</th><th>Диапазон DN</th><th>Входящие DN</th><th>Наружные диаметры Ø нар.</th></tr></thead><tbody>' + rows + '</tbody></table></div>';
}

function renderElbowLengthsView(root) {
  const dnKeys = Object.keys(DN_TO_OD_MAP);
  const rows = dnKeys.map(dn => {
    const dNum = parseFloat(dn.replace('DN', ''));
    const rMm = 1.5 * dNum;
    const lenM = (Math.PI * rMm) / 2000.0;
    const copyCall = "copyTextToClipboard('" + fmtExactCopy(lenM) + "', 'Длина " + dn + ": " + fmtRu(lenM, 3) + " м')";
    return '<tr><td><b>' + dn + '</b></td><td>' + DN_TO_OD_MAP[dn].join('; ') + '</td><td>' + fmtRu(rMm, 0) + '</td><td style="cursor:pointer; color:#1D4ED8;" onclick="' + copyCall + '"><b>' + fmtRu(lenM, 3) + ' 📋</b></td></tr>';
  }).join('');

  root.innerHTML = [
    '<div class="info-banner"><strong>Методика расчёта длины отвода 90°</strong>L = (π · R) / 2 = (3,1416 · 1,5 · DN) / 2 (нажмите на длину, чтобы скопировать).</div>',
    '<div class="tbl-scroll"><table class="ref-tbl"><thead><tr><th>DN</th><th>Ø нар., мм</th><th>Радиус R, мм</th><th>Длина L, м</th></tr></thead><tbody>',
    rows,
    '</tbody></table></div>'
  ].join('\n');
}

function renderValveAvgView(root) {
  const rows = Object.entries(VALVE_FLANGE_AVG_MAP).map(entry => {
    const dn = entry.at(0);
    const pair = entry.at(1);
    const odStr = (DN_TO_OD_MAP[dn] || []).join('; ');
    return '<tr><td><b>' + dn + '</b></td><td>' + odStr + '</td><td>' + fmtRu(pair.at(0), 0) + '</td><td>' + fmtRu(pair.at(1), 2) + '</td></tr>';
  }).join('');

  root.innerHTML = [
    '<div class="info-banner"><strong>Средние размеры ФС / ЗРА</strong>Наружный диаметр фланцев (PN16, ГОСТ 33259) и строительные длины ЗРА (ГОСТ 3706).</div>',
    '<div class="tbl-scroll"><table class="ref-tbl"><thead><tr><th>DN</th><th>Ø трубы, мм</th><th>ФС/ЗРА: Ø нар., мм</th><th>ФС/ЗРА: длина, м</th></tr></thead><tbody>',
    rows,
    '</tbody></table></div>'
  ].join('\n');
}

function renderLayersView(root, kind) {
  const map = {
    pir: new Array('Послойная разбивка PIR (стандарт CINI)', LAYERS_PIR_CINI, false),
    cg: new Array('Послойная разбивка Пеностекла CG (стандарт CINI)', LAYERS_CG_CINI, false),
    minvata: new Array('Послойная разбивка Минеральной ваты', LAYERS_MINVATA, true)
  };
  const cfg = map[kind];
  const title = cfg.at(0);
  const rowsData = cfg.at(1);
  const has4 = cfg.at(2);

  const rowsHtml = rowsData.map(r => {
    const c4 = has4 ? ('<td>' + (r.at(5) || '—') + '</td>') : '';
    return '<tr><td><b>' + r.at(0) + '</b></td><td>' + r.at(1) + '</td><td>' + (r.at(2) || '—') + '</td><td>' + (r.at(3) || '—') + '</td><td>' + (r.at(4) || '—') + '</td>' + c4 + '</tr>';
  }).join('');

  root.innerHTML = [
    '<div class="info-banner"><strong>' + title + '</strong></div>',
    '<div class="tbl-scroll"><table class="ref-tbl"><thead><tr><th>Толщ., мм</th><th>Слоёв</th><th>1-й</th><th>2-й</th><th>3-й</th>' + (has4 ? '<th>4-й</th>' : '') + '</tr></thead><tbody>',
    rowsHtml,
    '</tbody></table></div>'
  ].join('\n');
}
// --- Конец Блока 5А (из 5) ---
// ==============================================================================
// БЛОК 5Б (из 5) app.js: Выгрузка/загрузка Excel (.xlsx) и запуск приложения
// ==============================================================================
function exportFullProjectToExcel() {
  if (typeof XLSX === 'undefined') {
    showToast('Нет файла xlsx.full.min.js');
    return;
  }
  const wb = XLSX.utils.book_new();
  const sm = APP_STATE.summary_mix;
  const uIdx = { mp: 0, m2: 1, m3: 2 }[sm.unit_mode || 'mp'] ?? 0;
  const uLbl = { mp: 'чел.-ч/м.п.', m2: 'чел.-ч/м²', m3: 'чел.-ч/м³' }[sm.unit_mode || 'mp'];

  const hdrSum = ['Диаметр (DN)', 'Ø нар., мм', 'Толщина, мм', 'Коэф. поз.'];
  if (sm.mat_minvata) hdrSum.push('Минвата (' + uLbl + ')');
  if (sm.mat_cover) hdrSum.push('Покровный слой (' + uLbl + ')');
  if (sm.mat_minvata && sm.mat_cover) hdrSum.push('Средняя норма (' + uLbl + ')');
  hdrSum.push('Комментарий');

  const aoaSum = new Array(hdrSum);
  const ps = (parseStrictPositive(sm.pct_straight) || 0) / 100;
  const pf = (parseStrictPositive(sm.pct_fittings) || 0) / 100;
  const pv = (parseStrictPositive(sm.pct_valves) || 0) / 100;
  const cb = sm.coef_on ? (parseStrictPositive(sm.coef) || 1) : 1;
  const ch = sm.height_on ? (parseStrictPositive(sm.coef_height) || 1) : 1;
  const cc = sm.cramped_on ? (parseStrictPositive(sm.coef_cramped) || 1) : 1;
  const fb = sm.fab_on ? (parseStrictPositive(sm.fab_norm) || 0) : 0;

  (sm.rows || []).forEach(r => {
    const dnVal = r.at(0);
    if (!dnVal) return;
    const od = parseStrictPositive(r.at(1)) || 0;
    const th = parseStrictPositive(r.at(2)) || 0;
    const rc = parseStrictPositive(r.at(3)) || 1;
    const nd = computeWeightedNormsDict(dnVal, od, th, rc, ps, pf, pv, cb, ch, cc, fb);
    if (nd) {
      const rowOut = [dnVal, od, th, rc];
      if (sm.mat_minvata) rowOut.push(nd.minvata[uIdx]);
      if (sm.mat_cover) rowOut.push(nd.cover[uIdx]);
      if (sm.mat_minvata && sm.mat_cover) rowOut.push(nd.total[uIdx]);
      rowOut.push(r.at(4) || '');
      aoaSum.push(rowOut);
    }
  });
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoaSum), 'ИТОГО (Сводная)');

  Object.entries(SECTION_DEFAULTS).forEach(entry => {
    const sk = entry.at(0);
    const cfg = entry.at(1);
    const st = APP_STATE[sk];
    const ranges = buildSectionRanges(sk);
    const isMinv = Boolean(cfg.is_minvata);
    const isPiece = cfg.mode === 'fittings' || cfg.mode === 'valves';
    const hasFab = Boolean(cfg.has_fabrication);
    const qCol = isPiece ? 'Кол-во, шт.' : 'Длина, м.п.';
    const nCol = isPiece ? 'Чел.-ч / шт.' : 'Чел.-ч / м.п.';

    const firstHdr = isMinv
      ? ['Диаметр (DN)', 'Ø нар., мм', 'Толщина, мм', 'Слои', qCol, 'Коэф. поз.', nCol, 'Чел.-ч / м²', 'Чел.-ч / м³', 'Площадь, м²', 'Объём, м³', 'Итого чел.-ч.', 'Комментарий']
      : hasFab
        ? ['Диаметр (DN)', 'Ø нар., мм', 'Толщина, мм', qCol, 'Коэф. поз.', 'Изгот. чел.-ч/м²', nCol, 'Чел.-ч / м²', 'Чел.-ч / м³', 'Площадь, м²', 'Объём, м³', 'Итого чел.-ч.', 'Комментарий']
        : ['Диаметр (DN)', 'Ø нар., мм', 'Толщина, мм', qCol, 'Коэф. поз.', nCol, 'Чел.-ч / м²', 'Чел.-ч / м³', 'Площадь, м²', 'Объём, м³', 'Итого чел.-ч.', 'Комментарий'];

    const aoa = new Array(firstHdr);
    const cB = st.coef_on ? (parseStrictPositive(st.coef) || 1) : 1;
    const cH = st.height_on ? (parseStrictPositive(st.coef_height) || 1) : 1;
    const cC = st.cramped_on ? (parseStrictPositive(st.coef_cramped) || 1) : 1;
    const gM = cB * cH * cC;
    const fB = (hasFab && st.fab_on) ? (parseStrictPositive(st.fab_norm) || 0) : 0;

    (st.rows || []).forEach(r => {
      const dnVal = r.at(0);
      const rng = matchDnRangeForSection(dnVal, ranges);
      if (!rng) return;
      const od = parseStrictPositive(r.at(1)) || 0;
      const th = parseStrictPositive(r.at(2)) || 0;
      const q = parseStrictPositive(r.at(3)) || 0;
      const rc = parseStrictPositive(r.at(4)) || 1;
      const lay = isMinv ? calcMinvataLayers(th, st.layers_on !== false, parseStrictPositive(st.layer_step_mm) || 100) : 1;
      const uLen = cfg.mode === 'fittings' ? getElbowLengthM(dnVal) : (cfg.mode === 'valves' ? getValveAvgLenM(dnVal) : 1);
      const a1 = od > 0 ? Math.PI * (od / 1000 + 2 * th / 1000) * uLen : 0;
      const v1 = (od > 0 && th > 0) ? Math.PI * (od / 1000 + th / 1000) * (th / 1000) * uLen : 0;
      const manF = String(r.at(5) || '').trim() !== '' ? parseStrictPositive(r.at(5)) : null;
      const fEff = (hasFab && manF !== null) ? manF : (fB * cB * rc);
      const lU = (rng.norm_team * lay * gM * rc) + (hasFab ? fEff * a1 : 0);
      const lM2 = a1 > 0 ? lU / a1 : 0;
      const lM3 = v1 > 0 ? lU / v1 : 0;
      const comm = r.at(6) || '';

      if (isMinv) aoa.push([dnVal, od, th, lay, q, rc, lU, lM2, lM3, a1 * q, v1 * q, lU * q, comm]);
      else if (hasFab) aoa.push([dnVal, od, th, q, rc, fEff, lU, lM2, lM3, a1 * q, v1 * q, lU * q, comm]);
      else aoa.push([dnVal, od, th, q, rc, lU, lM2, lM3, a1 * q, v1 * q, lU * q, comm]);
    });
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), cfg.excel_sheet);
  });

  const metaRow = new Array(JSON.stringify(APP_STATE));
  const wsMeta = XLSX.utils.aoa_to_sheet(new Array(metaRow));
  XLSX.utils.book_append_sheet(wb, wsMeta, '_ТИ_данные');
  wb.Workbook = wb.Workbook || {};
  wb.Workbook.Sheets = wb.Workbook.Sheets || [];
  wb.Workbook.Sheets[wb.SheetNames.length - 1] = { Hidden: 1 };
  XLSX.writeFile(wb, 'Расчет_трудозатрат_Теплоизоляция.xlsx');
  showToast('Файл Excel сохранён!');
}

document.addEventListener('DOMContentLoaded', () => {
  document.getElementById('btnMenu').onclick = openDrawer;
  document.getElementById('btnCloseDrawer').onclick = closeDrawer;
  document.getElementById('drawerBackdrop').onclick = closeDrawer;
  document.getElementById('btnExportXl').onclick = exportFullProjectToExcel;

  const fInput = document.getElementById('fileImportInput');
  document.getElementById('btnImportXl').onclick = () => fInput.click();
  fInput.onchange = (e) => {
    const file = e.target.files[0];
    if (!file || typeof XLSX === 'undefined') return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const wb = XLSX.read(new Uint8Array(ev.target.result), { type: 'array' });
        const ws = wb.Sheets['_ТИ_данные'];
        if (ws && ws.A1 && ws.A1.v) {
          Object.assign(APP_STATE, JSON.parse(ws.A1.v));
          saveAppState();
          selectSection(activeSectionTitle);
          showToast('Проект загружен из Excel!');
        } else {
          showToast('В файле нет данных (_ТИ_данные)');
        }
      } catch (err) {
        showToast('Ошибка чтения файла');
      }
      fInput.value = '';
    };
    reader.readAsArrayBuffer(file);
  };

  document.getElementById('btnResetAll').onclick = () => {
    if (confirm('Очистить все введённые данные в проекте?')) {
      APP_STATE = createFreshAppState();
      saveAppState();
      closeDrawer();
      selectSection(activeSectionTitle);
      showToast('Все данные очищены');
    }
  };

  if ('serviceWorker' in navigator && location.protocol.startsWith('http')) {
    navigator.serviceWorker.register('sw.js').catch(() => {});
  }
  selectSection('О программе / Назначение');
});
// --- Конец Блока 5Б (из 5) ---
