
/* =========================================================
   1. КОНСТАНТЫ И ЦВЕТА
   ========================================================= */
const MONTH_SHORT = ['янв','фев','мар','апр','май','июн','июл','авг','сен','окт','ноя','дек'];
const CHANNEL_COLORS = { 'ОСОН':'#8892A6', 'egov':'#1B4B8F', 'egov mobile':'#178A82' };
const BRANCH_PALETTE = ['#123C69','#1B6FC9','#178A82','#2FA36B','#B08A2E','#B24C63','#6B7280','#7C5CBF','#C0392B','#0E7490','#4B5563','#966A2C'];

function monthLabel(ym){
  const [y,m] = ym.split('-').map(Number);
  return MONTH_SHORT[m-1] + " '" + String(y).slice(2);
}
function fmtInt(n){ return Math.round(n).toLocaleString('ru-RU'); }

/* =========================================================
   2. ДЕМО-ДАННЫЕ (детерминированный генератор)
   ========================================================= */
function mulberry32(seed){
  return function(){
    seed |= 0; seed = seed + 0x6D2B79F5 | 0;
    let t = Math.imul(seed ^ seed >>> 15, 1 | seed);
    t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t;
    return ((t ^ t >>> 14) >>> 0) / 4294967296;
  };
}

function buildMonthRange(fromY, fromM, toY, toM){
  const out = [];
  let y = fromY, m = fromM;
  while (y < toY || (y === toY && m <= toM)){
    out.push(y + '-' + String(m).padStart(2,'0'));
    m++; if (m > 12){ m = 1; y++; }
  }
  return out;
}

function generateDemoData(){
  const rng = mulberry32(20260724);
  const months = buildMonthRange(2025,1, 2026,7); // 19 месяцев
  const branches = [
    { name:'Алматинский ПФ', base:1400 },
    { name:'Шымкентский ПФ', base:1200 },
    { name:'Атырауский ПФ', base:700 },
    { name:'Карагандинский ПФ', base:950 },
    { name:'Жетысуский ПФ', base:600 },
    { name:'Восточно-Казахстанский ПФ', base:800 },
    { name:'Костанайский ПФ', base:500 },
    { name:'Западно-Казахстанский ПФ', base:450 },
  ];
  const seasonal = { 1:0.85, 2:0.88, 3:0.95, 4:1.05, 5:1.12, 6:1.15, 7:1.18, 8:1.15, 9:1.08, 10:1.0, 11:0.92, 12:0.88 };
  const records = [];

  months.forEach((ym, i) => {
    const mo = Number(ym.split('-')[1]);
    const growth = 1 + 0.014 * i;
    const seas = seasonal[mo];
    const egovMobileShare = 0.15 + (0.42 - 0.15) * (i/18);
    const osonShare = 0.55 + (0.22 - 0.55) * (i/18);
    const egovShare = Math.max(0.05, 1 - egovMobileShare - osonShare);

    branches.forEach(b => {
      const branchNoise = 0.92 + rng()*0.16;
      const total = b.base * growth * seas * branchNoise;

      const chanTotals = {
        'ОСОН': total * (osonShare * (0.9+rng()*0.2)),
        'egov': total * (egovShare * (0.9+rng()*0.2)),
        'egov mobile': total * (egovMobileShare * (0.9+rng()*0.2)),
      };

      Object.keys(chanTotals).forEach(channel => {
        const chTotal = chanTotals[channel];
        const fizShare = 0.68 + rng()*0.10;
        const fiz = Math.round(chTotal * fizShare);
        const yur = Math.max(0, Math.round(chTotal * (1-fizShare)));
        if (fiz > 0) records.push({ month:ym, branch:b.name, client:'физ. лицо', channel, count:fiz });
        if (yur > 0) records.push({ month:ym, branch:b.name, client:'юр. лицо', channel, count:yur });
      });
    });
  });
  return records;
}

/* =========================================================
   3. ЗАГРУЗКА И РАЗБОР EXCEL
   ========================================================= */
function normalizeHeader(h){
  return String(h||'').toLowerCase().replace(/[.\s_-]+/g,'').trim();
}
function detectColumns(headerRow){
  const norm = headerRow.map(normalizeHeader);
  const find = (keywords) => {
    for (let i=0;i<norm.length;i++){
      for (const kw of keywords){ if (norm[i].includes(kw)) return i; }
    }
    return -1;
  };
  return {
    month:  find(['период','месяц','дата']),
    branch: find(['филиал','фил']),
    client: find(['типклиент','категор','заявител','физ','юр']),
    channel:find(['канал','источник']),
    count:  find(['колво','количество','заявлен','сумма','значен','value','count']),
  };
}

const RU_MONTHS = {'январь':1,'февраль':2,'март':3,'апрель':4,'май':5,'июнь':6,'июль':7,'август':8,'сентябрь':9,'октябрь':10,'ноябрь':11,'декабрь':12,
  'янв':1,'фев':2,'мар':3,'апр':4,'июн':6,'июл':7,'авг':8,'сен':9,'окт':10,'ноя':11,'дек':12};

function parseMonthCell(val){
  if (val == null || val === '') return null;
  if (typeof val === 'number'){
    // Excel serial date
    const d = XLSX.SSF.parse_date_code(val);
    if (d) return d.y + '-' + String(d.m).padStart(2,'0');
  }
  const s = String(val).trim();
  let m = s.match(/^(\d{4})[-\/.](\d{1,2})/);
  if (m) return m[1] + '-' + String(m[2]).padStart(2,'0');
  m = s.match(/(\d{1,2})[.\/-](\d{4})/);
  if (m) return m[2] + '-' + String(m[1]).padStart(2,'0');
  m = s.toLowerCase().match(/([а-я]+)\.?\s*'?(\d{2,4})/);
  if (m){
    const monKey = Object.keys(RU_MONTHS).find(k => m[1].startsWith(k));
    if (monKey){
      let y = m[2].length === 2 ? '20'+m[2] : m[2];
      return y + '-' + String(RU_MONTHS[monKey]).padStart(2,'0');
    }
  }
  const parsed = new Date(s);
  if (!isNaN(parsed)) return parsed.getFullYear() + '-' + String(parsed.getMonth()+1).padStart(2,'0');
  return null;
}

function normalizeChannel(val){
  const s = String(val||'').toLowerCase();
  if (s.includes('mobile') || s.includes('мобайл') || s.includes('мобильн')) return 'egov mobile';
  if (s.includes('egov') || s.includes('e-gov') || s.includes('егов') || s.includes('e gov')) return 'egov';
  if (s.includes('осон') || s.includes('oson')) return 'ОСОН';
  return String(val||'').trim() || 'не указан';
}
function normalizeClient(val){
  const s = String(val||'').toLowerCase();
  if (s.includes('физ')) return 'физ. лицо';
  if (s.includes('юр')) return 'юр. лицо';
  return String(val||'').trim() || 'не указан';
}

function parseWorkbook(wb){
  const sheetName = wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(ws, { header:1, raw:true, defval:'' });
  if (!rows.length) throw new Error('Файл пуст.');

  let headerIdx = 0;
  const cols = detectColumns(rows[0]);
  if (Object.values(cols).some(v => v === -1)){
    throw new Error('Не удалось распознать колонки. Ожидаются: Период (месяц), Филиал, Тип клиента, Канал, Кол-во заявлений.');
  }

  const records = [];
  for (let r = headerIdx+1; r < rows.length; r++){
    const row = rows[r];
    if (!row || row.every(c => c === '' || c == null)) continue;
    const month = parseMonthCell(row[cols.month]);
    const branch = String(row[cols.branch]||'').trim();
    const client = normalizeClient(row[cols.client]);
    const channel = normalizeChannel(row[cols.channel]);
    const count = Number(row[cols.count]) || 0;
    if (!month || !branch || count === 0) continue;
    records.push({ month, branch, client, channel, count });
  }
  if (!records.length) throw new Error('В файле не найдено ни одной валидной строки данных.');
  return records;
}

function downloadTemplate(){
  const headers = ['Период (месяц)','Филиал','Тип клиента','Канал','Кол-во заявлений'];
  const sample = [
    ['2026-01','Алматинский ПФ','физ. лицо','ОСОН',120],
    ['2026-01','Алматинский ПФ','юр. лицо','egov',45],
    ['2026-01','Шымкентский ПФ','физ. лицо','egov mobile',80],
    ['2026-02','Атырауский ПФ','юр. лицо','ОСОН',30],
  ];
  const ws = XLSX.utils.aoa_to_sheet([headers, ...sample]);
  ws['!cols'] = [{wch:16},{wch:26},{wch:14},{wch:14},{wch:18}];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Шаблон');
  XLSX.writeFile(wb, 'Шаблон_дашборд_QazaqGaz.xlsx');
}

/* =========================================================
   4. СОСТОЯНИЕ ПРИЛОЖЕНИЯ
   ========================================================= */
const state = {
  records: [],
  months: [],
  branches: [],
  channels: [],
  clients: [],
  filters: { monthFrom:null, monthTo:null, branches:new Set(), channels:new Set(), clients:new Set() },
};

let chartTotal, chartBranches;

function rebuildDimensions(){
  state.months = [...new Set(state.records.map(r=>r.month))].sort();
  state.branches = [...new Set(state.records.map(r=>r.branch))].sort();
  state.channels = [...new Set(state.records.map(r=>r.channel))];
  state.clients = [...new Set(state.records.map(r=>r.client))];
  state.filters.monthFrom = state.months[0];
  state.filters.monthTo = state.months[state.months.length-1];
  state.filters.branches = new Set(state.branches);
  state.filters.channels = new Set(state.channels);
  state.filters.clients = new Set(state.clients);
}

function loadRecords(records, sourceLabel){
  state.records = records;
  rebuildDimensions();
  populateMonthSelects();
  populateMultiselect('branch', state.branches);
  populateMultiselect('channel', state.channels);
  populateMultiselect('client', state.clients);
  updateMsButtonLabels();
  renderAll();
}

/* =========================================================
   5. UI: СЕЛЕКТЫ ПЕРИОДА
   ========================================================= */
function populateMonthSelects(){
  const fromSel = document.getElementById('monthFrom');
  const toSel = document.getElementById('monthTo');
  fromSel.innerHTML = ''; toSel.innerHTML = '';
  state.months.forEach(m => {
    const o1 = document.createElement('option'); o1.value = m; o1.textContent = monthLabel(m);
    const o2 = o1.cloneNode(true);
    fromSel.appendChild(o1); toSel.appendChild(o2);
  });
  fromSel.value = state.filters.monthFrom;
  toSel.value = state.filters.monthTo;
  fromSel.onchange = () => { state.filters.monthFrom = fromSel.value; renderAll(); };
  toSel.onchange = () => { state.filters.monthTo = toSel.value; renderAll(); };
}

/* =========================================================
   6. UI: МУЛЬТИ-СЕЛЕКТЫ (ФИЛИАЛ / КАНАЛ / ТИП)
   ========================================================= */
const MS_CONFIG = {
  branch:  { key:'branches', btn:'branchMsBtn', panel:'branchMsPanel', allLabel:'Все филиалы' },
  channel: { key:'channels', btn:'channelMsBtn', panel:'channelMsPanel', allLabel:'Все каналы' },
  client:  { key:'clients',  btn:'clientMsBtn', panel:'clientMsPanel', allLabel:'Все типы' },
};

function populateMultiselect(kind, items){
  const cfg = MS_CONFIG[kind];
  const panel = document.getElementById(cfg.panel);
  panel.innerHTML = '';

  const actions = document.createElement('div');
  actions.className = 'ms-actions';
  const allLink = document.createElement('a'); allLink.textContent = 'Выбрать все';
  const noneLink = document.createElement('a'); noneLink.textContent = 'Снять все';
  allLink.onclick = () => { state.filters[cfg.key] = new Set(items); syncCheckboxes(kind); updateMsButtonLabels(); renderAll(); };
  noneLink.onclick = () => { state.filters[cfg.key] = new Set(); syncCheckboxes(kind); updateMsButtonLabels(); renderAll(); };
  actions.appendChild(allLink); actions.appendChild(noneLink);
  panel.appendChild(actions);

  items.forEach(item => {
    const label = document.createElement('label');
    label.className = 'ms-item';
    const cb = document.createElement('input');
    cb.type = 'checkbox';
    cb.checked = state.filters[cfg.key].has(item);
    cb.dataset.value = item;
    cb.onchange = () => {
      if (cb.checked) state.filters[cfg.key].add(item); else state.filters[cfg.key].delete(item);
      updateMsButtonLabels();
      renderAll();
    };
    const span = document.createElement('span');
    if (kind === 'channel' && CHANNEL_COLORS[item]){
      const dot = document.createElement('span');
      dot.style.cssText = `display:inline-block;width:8px;height:8px;border-radius:50%;background:${CHANNEL_COLORS[item]};margin-right:6px;`;
      span.appendChild(dot);
    }
    span.appendChild(document.createTextNode(item));
    label.appendChild(cb); label.appendChild(span);
    panel.appendChild(label);
  });
}

function syncCheckboxes(kind){
  const cfg = MS_CONFIG[kind];
  const panel = document.getElementById(cfg.panel);
  panel.querySelectorAll('input[type=checkbox]').forEach(cb => {
    cb.checked = state.filters[cfg.key].has(cb.dataset.value);
  });
}

function updateMsButtonLabels(){
  Object.keys(MS_CONFIG).forEach(kind => {
    const cfg = MS_CONFIG[kind];
    const btn = document.getElementById(cfg.btn);
    const total = state[cfg.key].length;
    const sel = state.filters[cfg.key].size;
    btn.textContent = (sel === total) ? cfg.allLabel : `Выбрано: ${sel} из ${total}`;
  });
}

// Открытие/закрытие панелей мультиселекта
document.addEventListener('click', (e) => {
  Object.values(MS_CONFIG).forEach(cfg => {
    const btn = document.getElementById(cfg.btn);
    const panel = document.getElementById(cfg.panel);
    if (e.target === btn){
      const willOpen = !panel.classList.contains('open');
      document.querySelectorAll('.ms-panel').forEach(p => p.classList.remove('open'));
      if (willOpen) panel.classList.add('open');
    } else if (!panel.contains(e.target)){
      panel.classList.remove('open');
    }
  });
});

/* =========================================================
   7. ФИЛЬТРАЦИЯ И АГРЕГАЦИЯ
   ========================================================= */
function getFilteredRecords(){
  const f = state.filters;
  return state.records.filter(r =>
    r.month >= f.monthFrom && r.month <= f.monthTo &&
    f.branches.has(r.branch) &&
    f.channels.has(r.channel) &&
    f.clients.has(r.client)
  );
}

function monthsInRange(){
  return state.months.filter(m => m >= state.filters.monthFrom && m <= state.filters.monthTo);
}

/* =========================================================
   8. KPI
   ========================================================= */
function renderKPIs(filtered, months){
  const container = document.getElementById('kpiRow');
  container.innerHTML = '';

  const total = filtered.reduce((s,r)=>s+r.count,0);
  const byChannel = {};
  filtered.forEach(r => { byChannel[r.channel] = (byChannel[r.channel]||0) + r.count; });

  // MoM: последний месяц периода vs предпоследний
  let deltaPct = null;
  if (months.length >= 2){
    const lastM = months[months.length-1], prevM = months[months.length-2];
    const lastSum = filtered.filter(r=>r.month===lastM).reduce((s,r)=>s+r.count,0);
    const prevSum = filtered.filter(r=>r.month===prevM).reduce((s,r)=>s+r.count,0);
    if (prevSum > 0) deltaPct = ((lastSum - prevSum) / prevSum) * 100;
  }

  const cards = [];
  cards.push({ label:'Всего заявлений', value: fmtInt(total), delta: deltaPct, deltaLabel: 'к пред. месяцу' });
  Object.keys(CHANNEL_COLORS).forEach(ch => {
    cards.push({ label: ch, value: fmtInt(byChannel[ch]||0), color: CHANNEL_COLORS[ch] });
  });
  // доп. каналы, если есть нестандартные
  Object.keys(byChannel).forEach(ch => {
    if (!CHANNEL_COLORS[ch]) cards.push({ label: ch, value: fmtInt(byChannel[ch]) });
  });

  cards.forEach(c => {
    const el = document.createElement('div');
    el.className = 'kpi';
    let deltaHtml = '';
    if (c.delta !== undefined && c.delta !== null){
      const cls = c.delta >= 0 ? 'up' : 'down';
      const arrow = c.delta >= 0 ? '▲' : '▼';
      deltaHtml = `<div class="delta ${cls}">${arrow} ${Math.abs(c.delta).toFixed(1)}% ${c.deltaLabel}</div>`;
    }
    const dot = c.color ? `<span class="dot" style="background:${c.color}"></span>` : '';
    el.innerHTML = `<div class="label">${dot}${c.label}</div><div class="value">${c.value}</div>${deltaHtml}`;
    container.appendChild(el);
  });
}

/* =========================================================
   9. ГРАФИКИ
   ========================================================= */
function renderChartTotal(filtered, months){
  const ctx = document.getElementById('chartTotal');
  const channels = Object.keys(CHANNEL_COLORS).filter(ch => state.filters.channels.has(ch));
  // добавим нестандартные каналы, если присутствуют и выбраны
  state.channels.forEach(ch => { if (!CHANNEL_COLORS[ch] && state.filters.channels.has(ch) && !channels.includes(ch)) channels.push(ch); });

  const datasets = channels.map((ch, idx) => {
    const color = CHANNEL_COLORS[ch] || BRANCH_PALETTE[idx % BRANCH_PALETTE.length];
    return {
      label: ch,
      backgroundColor: color,
      borderColor: color,
      data: months.map(m => filtered.filter(r => r.month===m && r.channel===ch).reduce((s,r)=>s+r.count,0)),
      borderRadius: 4,
      maxBarThickness: 28,
    };
  });

  const data = { labels: months.map(monthLabel), datasets };
  const options = {
    responsive:true, maintainAspectRatio:false,
    interaction:{ mode:'index', intersect:false },
    plugins:{
      legend:{ position:'bottom', labels:{ boxWidth:10, boxHeight:10, usePointStyle:true, font:{size:11} } },
      tooltip:{ callbacks:{ label:(ctx)=> `${ctx.dataset.label}: ${fmtInt(ctx.parsed.y)}` } },
    },
    scales:{
      x:{ stacked:true, grid:{display:false}, ticks:{font:{size:11}} },
      y:{ stacked:true, grid:{color:'#EEF1F5'}, ticks:{font:{size:11}, callback:(v)=>fmtInt(v)} },
    },
  };

  if (chartTotal) chartTotal.destroy();
  chartTotal = new Chart(ctx, { type:'bar', data, options });
}

function renderChartBranches(filtered, months){
  const ctx = document.getElementById('chartBranches');
  const branches = state.branches.filter(b => state.filters.branches.has(b));

  const datasets = branches.map((b, idx) => {
    const color = BRANCH_PALETTE[idx % BRANCH_PALETTE.length];
    return {
      label: b,
      borderColor: color,
      backgroundColor: color,
      data: months.map(m => filtered.filter(r => r.month===m && r.branch===b).reduce((s,r)=>s+r.count,0)),
      tension:0.3,
      pointRadius:2,
      pointHoverRadius:4,
      borderWidth:2,
      fill:false,
    };
  });

  const data = { labels: months.map(monthLabel), datasets };
  const options = {
    responsive:true, maintainAspectRatio:false,
    interaction:{ mode:'index', intersect:false },
    plugins:{
      legend:{ position:'bottom', labels:{ boxWidth:10, boxHeight:10, usePointStyle:true, font:{size:10} } },
      tooltip:{ callbacks:{ label:(ctx)=> `${ctx.dataset.label}: ${fmtInt(ctx.parsed.y)}` } },
    },
    scales:{
      x:{ grid:{display:false}, ticks:{font:{size:11}} },
      y:{ grid:{color:'#EEF1F5'}, ticks:{font:{size:11}, callback:(v)=>fmtInt(v)} },
    },
  };

  if (chartBranches) chartBranches.destroy();
  chartBranches = new Chart(ctx, { type:'line', data, options });
}

/* =========================================================
   10. ГЛАВНЫЙ РЕНДЕР
   ========================================================= */
function renderAll(){
  const filtered = getFilteredRecords();
  const months = monthsInRange();
  renderKPIs(filtered, months);
  renderChartTotal(filtered, months);
  renderChartBranches(filtered, months);
}

/* =========================================================
   11. СОБЫТИЯ: ЗАГРУЗКА ФАЙЛА, ШАБЛОН, ДЕМО, СБРОС
   ========================================================= */
const statusEl = document.getElementById('uploadStatus');
function setStatus(msg, ok){
  statusEl.textContent = msg;
  statusEl.className = ok ? 'ok' : 'err';
}

document.getElementById('fileInput').addEventListener('change', function(e){
  const file = e.target.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = function(evt){
    try{
      const data = new Uint8Array(evt.target.result);
      const wb = XLSX.read(data, { type:'array', cellDates:false });
      const records = parseWorkbook(wb);
      loadRecords(records, file.name);
      setStatus(`Загружено ${records.length} строк из файла «${file.name}».`, true);
    } catch(err){
      setStatus('Ошибка загрузки: ' + err.message, false);
    }
  };
  reader.onerror = () => setStatus('Не удалось прочитать файл.', false);
  reader.readAsArrayBuffer(file);
  e.target.value = '';
});

document.getElementById('templateBtn').addEventListener('click', downloadTemplate);
document.getElementById('demoBtn').addEventListener('click', () => {
  loadRecords(generateDemoData(), 'demo');
  setStatus('Загружены демонстрационные данные.', true);
});
document.getElementById('resetFiltersBtn').addEventListener('click', () => {
  rebuildDimensionsKeepingRecords();
  populateMonthSelects();
  populateMultiselect('branch', state.branches);
  populateMultiselect('channel', state.channels);
  populateMultiselect('client', state.clients);
  updateMsButtonLabels();
  renderAll();
});
function rebuildDimensionsKeepingRecords(){
  state.filters.monthFrom = state.months[0];
  state.filters.monthTo = state.months[state.months.length-1];
  state.filters.branches = new Set(state.branches);
  state.filters.channels = new Set(state.channels);
  state.filters.clients = new Set(state.clients);
}

document.getElementById('filtersToggle').addEventListener('click', () => {
  const body = document.getElementById('filtersBody');
  const icon = document.getElementById('filtersToggleIcon');
  body.classList.toggle('open');
  icon.textContent = body.classList.contains('open') ? '▾' : '▸';
});

/* =========================================================
   12. ЛОГОТИП (замените изображение при наличии официального файла)
   ========================================================= */
// Если логотип не найден/не задан — остаётся текстовый бейдж "QG".
// Для вставки официального логотипа: document.getElementById('logoBadge').innerHTML = '<img src="ДАННЫЕ_ЛОГОТИПА">';

/* =========================================================
   13. СТАРТ
   ========================================================= */
loadRecords(generateDemoData(), 'demo');
