// ===== الحالة العامة =====
let rows = [];          // صفوف موحّدة بعد التنظيف
const charts = {};
const PAGE = 50;
let visible = PAGE;
let alertRows = [];
const branchSelect = document.getElementById('branchSelect');

const $ = (id) => document.getElementById(id);
const branch = () => branchSelect.value;
const fileInput = $('excelFileInput'), dropZone = $('dropZone');
const searchInput = $('searchInput'), statusFilter = $('statusFilter');

// ===== أدوات =====
// توحيد النص العربي للمقارنة (ة=ه، أإآ=ا، ى=ي، حذف المسافات والتشكيل)
const norm = (s) => String(s ?? '').toLowerCase()
  .replace(/[\u064B-\u0652\u0640]/g, '')
  .replace(/[أإآ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي')
  .replace(/\s+/g, '');
const clean = (v) => String(v ?? '').replace(/\s+/g, ' ').trim();
const isEmpty = (v) => { const s = clean(v); return !s || /^[-–—.]+$/.test(s); };

const isDone = (s) => { const n = norm(s); return !/لم|not/.test(n) && /done|نفذ|تنفيذ/.test(n); };
const isFollowup = (s) => /متابعه|promise|وعد|واتساب|whatsapp/.test(norm(s));
const isAlertType = (s) => /متابعه|promise|وعد/.test(norm(s));
const isNoAnswer = (s) => /لايرد|مغلق|مشغول|رفض/.test(norm(s));
const classify = (s) => isDone(s) ? 'done' : isFollowup(s) ? 'follow' : isNoAnswer(s) ? 'noans' : 'other';

const COLS = {
  name: ['الاسم'], phone: ['الرقم', 'الهاتف'], date: ['التاريخ'],
  product: ['المنتج'], place: ['المكان'],
  spec1: ['الاخصائيه 1', 'الاخصائيه1'], fb1: ['Feedback 1', 'Feedback1'],
  spec2: ['الاخصائيه 2', 'الاخصائيه 22'], fb2: ['Feedback 2', 'Feedback2']
};

function toDate(v) {
  if (v instanceof Date && !isNaN(v)) return v;
  if (typeof v === 'number') return new Date(Math.round((v - 25569) * 86400000)); // Excel serial
  if (typeof v === 'string' && v.trim()) { const d = new Date(v); if (!isNaN(d)) return d; }
  return null;
}
const fmtDate = (d, raw) => d ? d.toLocaleDateString('ar-EG') : (clean(raw) || '-');

function buildRows(json) {
  const keys = new Set(); json.forEach(r => Object.keys(r).forEach(k => keys.add(k)));
  const map = {};
  for (const f in COLS) {
    const aliases = COLS[f].map(norm);
    map[f] = [...keys].find(k => aliases.includes(norm(k))) || null;
  }
  const get = (r, f) => map[f] ? r[map[f]] : '';
  return json.map(r => {
    const o = {
      name: clean(get(r, 'name')), phone: clean(get(r, 'phone')),
      product: clean(get(r, 'product')), place: clean(get(r, 'place')),
      spec1: clean(get(r, 'spec1')), fb1: clean(get(r, 'fb1')),
      spec2: clean(get(r, 'spec2')), fb2: clean(get(r, 'fb2')),
      dateRaw: get(r, 'date')
    };
    o.date = toDate(o.dateRaw);
    // الحالة الفعلية: آخر متابعة (Feedback 2) إن وُجدت وإلا Feedback 1
    o.status = !isEmpty(o.fb2) ? o.fb2 : (isEmpty(o.fb1) ? 'غير محدد' : o.fb1);
    o.kind = classify(o.status);
    return o;
  });
}

function count(arr, keyFn) {
  const m = {};
  arr.forEach(x => { const k = keyFn(x) || 'غير محدد'; m[k] = (m[k] || 0) + 1; });
  return m;
}
const sorted = (m) => Object.entries(m).sort((a, b) => b[1] - a[1]);
function topWithOthers(m, n) {
  const s = sorted(m), top = s.slice(0, n), rest = s.slice(n).reduce((a, [, v]) => a + v, 0);
  if (rest) top.push(['أخرى', rest]);
  return top;
}
function h(tag, cls, text) {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  if (text !== undefined) e.textContent = text;
  return e;
}

// ===== الفرع =====
function setBranch(b) {
  if ([...branchSelect.options].some(o => o.value === b)) branchSelect.value = b;
  $('branchName').textContent = branch();
  document.title = `عيادة الأطراف الصناعية - فرع ${branch()}`;
  try { localStorage.setItem('branch', branch()); } catch (e) {}
}
branchSelect.addEventListener('change', () => setBranch(branch()));
try { setBranch(localStorage.getItem('branch') || branch()); } catch (e) { setBranch(branch()); }
function guessBranch(fileName) {
  const n = norm(fileName);
  if (n.includes('نزهه')) return 'النزهة';
  if (n.includes('شبرا')) return 'شبرا';
  if (n.includes('دقي')) return 'الدقي';
  return null;
}

// ===== رفع الملف =====
$('uploadBtn').addEventListener('click', () => fileInput.click());
dropZone.addEventListener('click', (e) => { if (e.target === dropZone || dropZone.contains(e.target)) fileInput.click(); });
dropZone.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); fileInput.click(); } });
fileInput.addEventListener('change', (e) => { if (e.target.files[0]) processFile(e.target.files[0]); e.target.value = ''; });
dropZone.addEventListener('dragover', (e) => { e.preventDefault(); dropZone.classList.add('dragover'); });
dropZone.addEventListener('dragleave', () => dropZone.classList.remove('dragover'));
dropZone.addEventListener('drop', (e) => {
  e.preventDefault(); dropZone.classList.remove('dragover');
  if (e.dataTransfer.files[0]) processFile(e.dataTransfer.files[0]);
});
searchInput.addEventListener('input', () => { visible = PAGE; renderTable(); });
statusFilter.addEventListener('change', () => { visible = PAGE; renderTable(); });
$('exportAlerts').addEventListener('click', () => {
  if (!alertRows.length) return;
  const data = alertRows.map(r => ({ 'المريض': r.name, 'الهاتف': r.phone, 'المنتج': r.product, 'الأخصائية': r.spec1,
    'الحالة': r.fb1, 'التاريخ': r.date ? r.date.toLocaleDateString('ar-EG') : '' }));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(data), 'متابعات منسية');
  XLSX.writeFile(wb, `متابعات-منسية-${branch()}.xlsx`);
});
$('moreBtn').addEventListener('click', () => { visible += PAGE; renderTable(); });

function showError(msg) { const el = $('errorMsg'); el.textContent = msg || ''; el.hidden = !msg; }

function processFile(file) {
  showError('');
  if (!/\.xlsx?$/i.test(file.name)) return showError('يجب أن يكون الملف بصيغة .xlsx أو .xls');
  const reader = new FileReader();
  reader.onerror = () => showError('تعذّرت قراءة الملف.');
  reader.onload = (e) => {
    try {
      const wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array', cellDates: true });
      const sheet = wb.SheetNames.includes('Data') ? 'Data' : wb.SheetNames[0];
      const json = XLSX.utils.sheet_to_json(wb.Sheets[sheet], { defval: '' });
      if (!json.length) return showError('الشيت فارغ ولا توجد به بيانات.');
      rows = buildRows(json);
      const g = guessBranch(file.name); if (g) setBranch(g);
      $('fileInfo').textContent = `${file.name} — شيت «${sheet}» — ${rows.length} سجل`;
      visible = PAGE;
      analyzeAndRender();
    } catch (err) {
      console.error(err);
      showError('تعذّر تحليل الملف. تأكد من أنه ملف إكسيل سليم.');
    }
  };
  reader.readAsArrayBuffer(file);
}

// ===== التحليل =====
function analyzeAndRender() {
  const kinds = count(rows, r => r.kind);
  $('kpiTotal').textContent = rows.length;
  $('kpiDone').textContent = kinds.done || 0;
  $('kpiFollowup').textContent = kinds.follow || 0;
  $('kpiNoAnswer').textContent = kinds.noans || 0;
  $('kpiOther').textContent = kinds.other || 0;
  $('kpiRate').textContent = (rows.length ? Math.round((kinds.done || 0) / rows.length * 100) : 0) + '%';

  const statusCounts = count(rows, r => r.status);
  statusFilter.replaceChildren(new Option('جميع الحالات', 'ALL'));
  sorted(statusCounts).forEach(([s]) => statusFilter.appendChild(new Option(s, s)));

  renderTopProduct();
  const specs = computeSpecialists();
  renderAlerts();
  renderSpecialists(specs);
  renderCharts(statusCounts, specs);
  renderTable();
}

// كل عملية = Feedback مسجّل مع أخصائية (1 أو 2)
function computeSpecialists() {
  const m = {};
  const add = (name, fb, hasAlert) => {
    const label = isEmpty(name) ? 'غير مسجل' : name, k = norm(label);
    const s = m[k] || (m[k] = { name: label, total: 0, done: 0, pending: 0, unnamed: isEmpty(name) });
    s.total++; if (isDone(fb)) s.done++; if (hasAlert) s.pending++;
  };
  rows.forEach(r => {
    const alert = isAlertType(r.fb1) && isEmpty(r.fb2);
    if (!isEmpty(r.fb1) || !isEmpty(r.spec1)) add(r.spec1, r.fb1, alert);
    if (!isEmpty(r.fb2) || !isEmpty(r.spec2)) add(r.spec2, r.fb2, false);
  });
  const rate = (s) => s.total ? s.done / s.total : 0;
  return Object.values(m).sort((a, b) => (a.unnamed - b.unnamed) || b.done - a.done || rate(b) - rate(a) || b.total - a.total);
}

const icon = (c) => { const i = document.createElement('i'); i.className = 'fa-solid ' + c; return i; };

function renderSpecialists(specs) {
  const podium = $('podium'), box = $('specialistCards');
  podium.replaceChildren(); box.replaceChildren();
  if (!specs.length) return box.appendChild(h('p', 'empty-state', 'لا توجد بيانات أخصائيات.'));
  const named = specs.filter(s => !s.unnamed);
  const busiest = specs.reduce((a, b) => b.total > a.total ? b : a);

  // منصة التتويج: الثانية - الأولى - الثالثة
  [1, 0, 2].forEach(i => {
    const s = named[i]; if (!s) return;
    const pod = h('div', 'pod pod-' + (i + 1));
    const ic = h('div', 'pod-icon'); ic.appendChild(icon(i === 0 ? 'fa-trophy' : 'fa-medal'));
    pod.append(ic, h('div', 'pod-name', s.name), h('div', 'pod-sub', `${s.done} عملية ناجحة من ${s.total}`),
      h('div', 'pod-block', String(i + 1)));
    podium.appendChild(pod);
  });

  specs.forEach(s => {
    const pos = named.indexOf(s) + 1;
    const rate = s.total ? Math.round(s.done / s.total * 100) : 0;
    const card = h('div', 'spec-card' + (pos === 1 ? ' first' : ''));
    const name = h('div', 'spec-name');
    if (pos) name.appendChild(h('span', 'rank', String(pos)));
    if (pos === 1) name.appendChild(icon('fa-trophy'));
    name.appendChild(h('span', '', s.name));
    if (s === busiest && specs.length > 1) name.appendChild(h('span', 'tag', 'الأكثر نشاطاً'));
    const stats = h('div', 'spec-stats');
    [['إجمالي العمليات', s.total, ''], ['عمليات ناجحة (Done)', s.done, 'ok']].forEach(([l, v, c]) => {
      const st = h('div', 'spec-stat ' + c); st.append(h('small', '', l), h('b', '', v)); stats.appendChild(st);
    });
    const bar = h('div', 'bar'); const fill = h('i'); fill.style.width = rate + '%'; bar.appendChild(fill);
    card.append(name, stats, bar, h('div', 'bar-label', `نسبة النجاح ${rate}%`));
    if (s.pending) {
      const w = h('div', 'spec-stat warn'); w.append(h('small', '', 'مرضى بانتظار المتابعة'), h('b', '', s.pending));
      card.appendChild(w);
    }
    box.appendChild(card);
  });
}

const times = (n) => n === 1 ? 'مرة واحدة' : n === 2 ? 'مرتين' : n <= 10 ? `${n} مرات` : `${n} مرة`;

function renderTopProduct() {
  // اسم الشهر = الشهر الأكثر تكراراً في عمود التاريخ
  const months = {};
  rows.forEach(r => { if (r.date) { const k = r.date.getFullYear() + '-' + r.date.getMonth(); months[k] = (months[k] || 0) + 1; } });
  const top = sorted(months)[0];
  const period = top ? new Date(+top[0].split('-')[0], +top[0].split('-')[1], 1)
    .toLocaleDateString('ar-EG', { month: 'long', year: 'numeric' }) : null;

  const m = {};
  rows.forEach(r => {
    if (isEmpty(r.product)) return;
    const k = norm(r.product); (m[k] || (m[k] = { name: r.product, n: 0 })).n++;
  });
  const list = Object.values(m).sort((a, b) => b.n - a.n);
  const label = period ? `أكثر منتج طُلب في ${period}` : 'أكثر منتج طُلب في هذا الشيت';
  const others = $('tpOthers'); others.replaceChildren();
  $('tpLabel').textContent = label;
  if (!list.length) { $('tpName').textContent = '-'; $('tpCount').textContent = 'لا توجد بيانات في عمود المنتج.'; return; }

  const max = list[0].n, tied = list.filter(p => p.n === max);
  const pct = Math.round(max / rows.length * 100);
  $('tpName').textContent = tied.map(p => p.name).join(' و ');
  $('tpCount').textContent = (tied.length > 1 ? `تعادلت في عدد الطلبات: ` : 'طُلب ') + `${times(max)}` +
    (tied.length > 1 ? ' لكل منها' : '') + ` (${pct}% من إجمالي المكالمات).`;
  list.slice(tied.length, tied.length + 3).forEach((p, i) => {
    const li = document.createElement('li');
    li.append(`${p.name}: `, h('b', '', times(p.n))); others.appendChild(li);
  });
}

function renderAlerts() {
  const now = Date.now();
  const list = rows.filter(r => isAlertType(r.fb1) && isEmpty(r.fb2))
    .sort((a, b) => (a.date ? a.date.getTime() : 9e15) - (b.date ? b.date.getTime() : 9e15));
  alertRows = list;
  $('alertsCount').textContent = list.length;
  const box = $('alertsList'); box.replaceChildren();
  if (!list.length) return box.appendChild(h('p', 'empty-state', 'ممتاز! لا توجد متابعات منسية.'));
  list.forEach(r => {
    const days = r.date ? Math.floor((now - r.date) / 86400000) : null;
    const item = h('div', 'alert-item' + (days !== null && days >= 3 ? ' urgent' : ''));
    const top = h('div', 'alert-top');
    top.append(h('strong', '', r.name || '-'),
      h('span', 'age', days === null ? 'بدون تاريخ' : days <= 0 ? 'اليوم' : `منذ ${days} يوم`));
    const meta = h('div', 'alert-meta');
    if (r.phone) { const a = h('a', '', r.phone); a.href = 'tel:' + r.phone.replace(/[^\d+]/g, ''); meta.appendChild(a); }
    meta.append(h('span', '', r.product || '-'), h('span', '', 'الأخصائية: ' + (r.spec1 || '-')));
    item.append(top, h('span', 'badge badge-warning', r.fb1), meta);
    box.appendChild(item);
  });
}

// ===== الرسوم =====
function draw(id, config) {
  if (charts[id]) charts[id].destroy();
  charts[id] = new Chart($(id), config);
}
function renderCharts(statusCounts, specs) {
  Chart.defaults.color = '#5b7580';
  Chart.defaults.font.family = 'Tajawal';
  const opts = { responsive: true, maintainAspectRatio: false };
  const palette = ['#15803d', '#0e7c86', '#d97706', '#b91c1c', '#6d5bd0', '#c2410c', '#3b82a0', '#7c9a3a'];

  const st = topWithOthers(statusCounts, 7);
  draw('statusChart', { type: 'doughnut', options: opts, data: { labels: st.map(x => x[0]),
    datasets: [{ data: st.map(x => x[1]), backgroundColor: palette }] } });

  draw('specialistChart', { type: 'bar', options: opts, data: { labels: specs.map(s => s.name),
    datasets: [
      { label: 'إجمالي العمليات', data: specs.map(s => s.total), backgroundColor: '#0e7c86' },
      { label: 'ناجحة (Done)', data: specs.map(s => s.done), backgroundColor: '#15803d' }] } });

  const prods = sorted(count(rows.filter(r => r.product), r => r.product)).slice(0, 6);
  draw('productsChart', { type: 'bar', options: { ...opts, indexAxis: 'y' }, data: { labels: prods.map(x => x[0]),
    datasets: [{ label: 'الطلبات', data: prods.map(x => x[1]), backgroundColor: '#d97706' }] } });

  const locs = topWithOthers(count(rows.filter(r => r.place), r => r.place), 5);
  draw('locationChart', { type: 'pie', options: opts, data: { labels: locs.map(x => x[0]),
    datasets: [{ data: locs.map(x => x[1]),
      backgroundColor: ['#0e7c86', '#3b82a0', '#d97706', '#7c9a3a', '#6d5bd0', '#8a9aa5'] }] } });
}

// ===== الجدول =====
function renderTable() {
  const tbody = $('tableBody'); tbody.replaceChildren();
  const q = norm(searchInput.value), sel = statusFilter.value;
  const data = rows.filter(r =>
    (sel === 'ALL' || r.status === sel) &&
    (!q || [r.name, r.phone, r.spec1, r.spec2].some(v => norm(v).includes(q))));

  data.slice(0, visible).forEach(r => {
    const tr = document.createElement('tr');
    const badge = (txt) => {
      const k = classify(txt);
      const s = h('span', 'badge ' + (k === 'done' ? 'badge-success' : k === 'noans' ? 'badge-danger' : 'badge-warning'), txt || '-');
      return s;
    };
    const cell = (node) => { const td = document.createElement('td'); td.append(node); tr.appendChild(td); };
    cell(fmtDate(r.date, r.dateRaw));
    cell(h('strong', '', r.name || '-'));
    cell(r.phone || '-'); cell(r.product || '-'); cell(r.place || '-');
    cell(r.spec1 || '-'); cell(badge(r.fb1));
    cell(r.spec2 || '-'); cell(isEmpty(r.fb2) ? '-' : badge(r.fb2));
    tbody.appendChild(tr);
  });
  const shown = Math.min(visible, data.length);
  $('tableCount').textContent = `عرض ${shown} من ${data.length} سجل`;
  $('moreBtn').hidden = data.length <= visible;
}
