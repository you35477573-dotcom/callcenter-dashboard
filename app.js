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
const searchInput = $('searchInput'), statusFilter = $('statusFilter'), doctorFilter = $('doctorFilter');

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
const isRefused = (s) => /رفض/.test(norm(s));
const isNoAnswer = (s) => /لايرد|مغلق|مشغول|خطا/.test(norm(s));
const classify = (s) => isDone(s) ? 'done' : isRefused(s) ? 'refused' : isFollowup(s) ? 'follow' : isNoAnswer(s) ? 'noans' : 'other';
const KINDS = { done: 'تم التنفيذ (Done)', follow: 'متابعة ووعود', refused: 'رفض', noans: 'لا يرد / مغلق', other: 'أخرى' };
const ORDER = Object.keys(KINDS);
const BRANCHES = ['الدقي', 'النزهة', 'شبرا'];
// "تنفيذ النزهه/شبرا/الدقي" تُحسب للفرع المكتوب، و"نفذ" وحدها لفرع الملف
const doneBranch = (s) => BRANCHES.find(b => norm(s).includes(norm(b).replace(/^ال/, ''))) || branch();

const COLS = {
  doctor: ['الدكتور'], name: ['الاسم'], phone: ['الرقم', 'الهاتف'], date: ['التاريخ'],
  product: ['المنتج'], place: ['المكان'],
  spec1: ['الاخصائيه 1', 'الاخصائيه1'], fb1: ['Feedback 1', 'Feedback1'],
  spec2: ['الاخصائيه 2', 'الاخصائيه 22'], fb2: ['Feedback 2', 'Feedback2'],
  spec3: ['الاخصائيه 3'], fb3: ['Feedback 3', 'Feedback3']
};

function toDate(v) {
  if (v instanceof Date && !isNaN(v)) return v;
  if (typeof v === 'number') return new Date(Math.round((v - 25569) * 86400000)); // Excel serial
  if (typeof v === 'string') { // يوم/شهر/سنة، والسنة غير المنطقية تُترك كما هي
    const m = v.trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (m && +m[3] >= 2000 && +m[2] <= 12 && +m[1] <= 31) return new Date(+m[3], m[2] - 1, +m[1]);
  }
  return null;
}
const fmtDate = (d, raw) => d ? d.toLocaleDateString('ar-EG') : (clean(raw) || '-');

// توحيد الكتابات المختلفة لنفس القيمة حتى لا تتكرر في الفلتر والرسوم (الملف نفسه لا يتغير)
const FIX = { 'لايرد': 'لا يرد', 'متابعه': 'متابعة', 'هناا': 'هنا', 'hingedkneesupp': 'Hinged Knee Support', 'flatfootsilc': 'flat foot silicone' };
const fixed = (v) => FIX[norm(v)] || v;
function unify(list, fields) {
  const seen = {};
  list.forEach(r => fields.forEach(f => {
    if (!r[f]) return;
    const v = fixed(r[f]), k = norm(v);
    r[f] = seen[k] || (seen[k] = v);
  }));
}

function buildRows(json) {
  const keys = new Set(); json.forEach(r => Object.keys(r).forEach(k => keys.add(k)));
  const map = {};
  for (const f in COLS) {
    const aliases = COLS[f].map(norm);
    map[f] = [...keys].find(k => aliases.includes(norm(k))) || null;
  }
  const get = (r, f) => map[f] ? r[map[f]] : '';
  const list = json.map(r => {
    const o = {
      doctor: clean(get(r, 'doctor')), name: clean(get(r, 'name')), phone: clean(get(r, 'phone')),
      product: clean(get(r, 'product')), place: clean(get(r, 'place')),
      spec1: clean(get(r, 'spec1')), fb1: clean(get(r, 'fb1')),
      spec2: clean(get(r, 'spec2')), fb2: clean(get(r, 'fb2')),
      spec3: clean(get(r, 'spec3')), fb3: clean(get(r, 'fb3')),
      dateRaw: get(r, 'date')
    };
    o.date = toDate(o.dateRaw);
    return o;
  });
  unify(list, ['fb1', 'fb2', 'fb3']);
  unify(list, ['spec1', 'spec2', 'spec3']);
  unify(list, ['product']);
  unify(list, ['doctor']);
  list.forEach(o => {
    // الحالة الفعلية: آخر متابعة مسجلة (3 ثم 2 ثم 1)
    const last = [3, 2, 1].find(i => !isEmpty(o['fb' + i]));
    o.status = last ? o['fb' + last] : 'غير محدد';
    o.lastSpec = last ? o['spec' + last] : o.spec1;
    o.kind = classify(o.status);
  });
  return list;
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
  document.title = `سايت هنا لتحليل المكالمات - فرع ${branch()}`;
  try { localStorage.setItem('branch', branch()); } catch (e) {}
}
branchSelect.addEventListener('change', () => { setBranch(branch()); if (rows.length) renderBranches(); });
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
doctorFilter.addEventListener('change', () => { visible = PAGE; renderTable(); });
$('exportAlerts').addEventListener('click', () => {
  if (!alertRows.length) return;
  const data = alertRows.map(r => ({ 'المريض': r.name, 'الهاتف': r.phone, 'المنتج': r.product, 'الأخصائية': r.lastSpec,
    'الحالة': r.status, 'التاريخ': r.date ? r.date.toLocaleDateString('ar-EG') : '' }));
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
  $('kpiRefused').textContent = kinds.refused || 0;
  $('kpiOther').textContent = kinds.other || 0;
  $('kpiRate').textContent = (rows.length ? Math.round((kinds.done || 0) / rows.length * 100) : 0) + '%';

  const statusCounts = count(rows, r => r.status);
  statusFilter.replaceChildren(new Option('جميع الحالات', 'ALL'));
  // كل حالة تظهر مرة واحدة، و"كل ..." فقط للمجموعة التي تضم أكثر من حالة
  ORDER.forEach(k => {
    const list = sorted(statusCounts).map(x => x[0]).filter(x => classify(x) === k);
    if (!list.length) return;
    if (list.length === 1) return statusFilter.appendChild(new Option(list[0], list[0]));
    const g = document.createElement('optgroup'); g.label = KINDS[k];
    g.appendChild(new Option('كل ' + KINDS[k], 'kind:' + k));
    list.forEach(x => g.appendChild(new Option(x, x)));
    statusFilter.appendChild(g);
  });
  doctorFilter.replaceChildren(new Option('جميع الدكاترة', 'ALL'));
  [...new Set(rows.map(r => r.doctor).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'ar'))
    .forEach(d => doctorFilter.appendChild(new Option(d, d)));
  renderDoctors();

  renderTrends();
  renderBranches();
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
  const add = (name, fb) => {
    const label = isEmpty(name) ? 'غير مسجل' : name, k = norm(label);
    const s = m[k] || (m[k] = { name: label, total: 0, done: 0, refused: 0, pending: 0, unnamed: isEmpty(name) });
    s.total++; if (isDone(fb)) s.done++; if (isRefused(fb)) s.refused++;
    return s;
  };
  rows.forEach(r => {
    let last = null;
    [1, 2, 3].forEach(i => {
      const name = r['spec' + i], fb = r['fb' + i];
      if (!isEmpty(fb) || !isEmpty(name)) last = add(name, fb);
    });
    if (last && isAlertType(r.status)) last.pending++;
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
    [['إجمالي العمليات', s.total, ''], ['عمليات ناجحة (Done)', s.done, 'ok'], ['رفض', s.refused, 'no']].forEach(([l, v, c]) => {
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
  const list = rows.filter(r => isAlertType(r.status))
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
    meta.append(h('span', '', r.product || '-'), h('span', '', 'الأخصائية: ' + (r.lastSpec || '-')));
    item.append(top, h('span', 'badge badge-warning', r.status), meta);
    box.appendChild(item);
  });
}

// ===== التنفيذ حسب الفرع =====
function renderBranches() {
  const done = rows.filter(r => r.kind === 'done');
  const refused = rows.filter(r => r.kind === 'refused').length;
  const pct = (n) => (rows.length ? (n / rows.length * 100).toFixed(1) : '0') + '%';
  const box = $('branchStats'); box.replaceChildren();
  const line = (title, n, cls) => {
    const c = h('div', 'spec-stat ' + cls);
    c.append(h('small', '', title), h('b', '', n), h('small', '', pct(n) + ' من الإجمالي'));
    box.appendChild(c);
  };
  BRANCHES.forEach(b => line('تنفيذ ' + b, done.filter(r => doneBranch(r.status) === b).length, 'ok'));
  line('رفض (ملف ' + branch() + ')', refused, 'no');
  $('kpiRate').title = 'نسبة الرفض ' + pct(refused);
}

// ===== الدكاترة المحولين =====
function renderDoctors() {
  const m = {};
  rows.forEach(r => {
    if (isEmpty(r.doctor)) return;
    const d = m[r.doctor] || (m[r.doctor] = { name: r.doctor, total: 0, done: 0, follow: 0, refused: 0 });
    d.total++; if (d[r.kind] !== undefined) d[r.kind]++;
  });
  const body = $('doctorBody'); body.replaceChildren();
  Object.values(m).filter(d => d.total > 1).sort((a, b) => b.total - a.total || b.done - a.done).forEach(d => {
    const tr = document.createElement('tr');
    const btn = h('button', 'btn btn-ghost', d.name); btn.type = 'button';
    btn.addEventListener('click', () => {
      doctorFilter.value = d.name; statusFilter.value = 'ALL'; searchInput.value = ''; visible = PAGE; renderTable();
      $('tableBody').closest('section').scrollIntoView({ behavior: 'smooth' });
    });
    [btn, d.total, d.done, d.follow, d.refused, Math.round(d.done / d.total * 100) + '%'].forEach(v => {
      const td = document.createElement('td'); td.append(v); tr.appendChild(td);
    });
    body.appendChild(tr);
  });
}

// ===== خطوط الكروت والقمع والاتجاه اليومي =====
function renderTrends() {
  const days = {};
  rows.filter(r => r.date).forEach(r => {
    const k = r.date.getFullYear() * 10000 + (r.date.getMonth() + 1) * 100 + r.date.getDate();
    (days[k] || (days[k] = [])).push(r);
  });
  const keys = Object.keys(days).sort((a, b) => a - b);
  const of = (kind) => keys.map(k => days[k].filter(r => !kind || r.kind === kind).length);
  const spark = (id, values, color) => {
    const card = $(id).closest('.kpi-card');
    card.querySelector('svg')?.remove();
    if (values.length < 2) return;
    const max = Math.max(...values, 1);
    const pts = values.map((v, i) => `${(i / (values.length - 1) * 100).toFixed(1)},${(28 - v / max * 26).toFixed(1)}`).join(' ');
    card.insertAdjacentHTML('beforeend', `<svg class="spark" viewBox="0 0 100 30" preserveAspectRatio="none" aria-hidden="true"><polygon points="0,30 ${pts} 100,30" fill="${color}" opacity=".12"/><polyline points="${pts}" fill="none" stroke="${color}" stroke-width="2" vector-effect="non-scaling-stroke"/></svg>`);
  };
  spark('kpiTotal', of(), '#0a6fd1'); spark('kpiDone', of('done'), '#12924f');
  spark('kpiFollowup', of('follow'), '#d98a1f'); spark('kpiRefused', of('refused'), '#cf3f86');
  spark('kpiNoAnswer', of('noans'), '#8457c9'); spark('kpiOther', of('other'), '#7b8794');
  spark('kpiRate', keys.map(k => days[k].filter(r => r.kind === 'done').length / days[k].length), '#0f9d9a');

  const n = (f) => rows.filter(f).length, box = $('funnel'); box.replaceChildren();
  [['كل المكالمات', rows.length, '#0a6fd1'],
   ['ردّوا علينا', n(r => r.kind !== 'noans'), '#0f9d9a'],
   ['لسه مهتمين أو نفذوا', n(r => r.kind === 'done' || r.kind === 'follow'), '#8457c9'],
   ['نفذوا', n(r => r.kind === 'done'), '#cf3f86']].forEach(([label, v, color]) => {
    const p = rows.length ? v / rows.length * 100 : 0;
    const row = h('div', 'step'), bar = h('i');
    bar.style.height = p + '%'; bar.style.background = color;
    const track = h('div'); track.appendChild(bar);
    row.append(h('span', '', label), track, h('b', '', `${v} (${Math.round(p)}%)`));
    box.appendChild(row);
  });

  const line = (label, data, color) => ({ label, data, borderColor: color, backgroundColor: color + '22', fill: true, tension: .4, pointRadius: 0 });
  draw('trendChart', { type: 'line', options: { responsive: true, maintainAspectRatio: false, interaction: { mode: 'index', intersect: false } },
    data: { labels: keys.map(k => `${k % 100}/${Math.floor(k / 100) % 100}`),
      datasets: [line('المكالمات', of(), '#0a6fd1'), line('التنفيذ', of('done'), '#12924f')] } });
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
  const palette = ['#0a6fd1', '#cf3f86', '#0f9d9a', '#d98a1f', '#8457c9', '#c2410c', '#3b82a0', '#7c9a3a'];

  const st = topWithOthers(statusCounts, 7);
  draw('statusChart', { type: 'doughnut', options: opts, data: { labels: st.map(x => x[0]),
    datasets: [{ data: st.map(x => x[1]), backgroundColor: palette }] } });

  draw('specialistChart', { type: 'bar', options: opts, data: { labels: specs.map(s => s.name),
    datasets: [
      { label: 'إجمالي العمليات', data: specs.map(s => s.total), backgroundColor: '#0a6fd1' },
      { label: 'ناجحة (Done)', data: specs.map(s => s.done), backgroundColor: '#15803d' }] } });

  const prods = sorted(count(rows.filter(r => r.product), r => r.product)).slice(0, 6);
  draw('productsChart', { type: 'bar', options: { ...opts, indexAxis: 'y' }, data: { labels: prods.map(x => x[0]),
    datasets: [{ label: 'الطلبات', data: prods.map(x => x[1]), backgroundColor: '#d97706' }] } });

  const locs = topWithOthers(count(rows.filter(r => r.place), r => r.place), 5);
  draw('locationChart', { type: 'pie', options: opts, data: { labels: locs.map(x => x[0]),
    datasets: [{ data: locs.map(x => x[1]),
      backgroundColor: ['#0a6fd1', '#3b82a0', '#d97706', '#7c9a3a', '#6d5bd0', '#8a9aa5'] }] } });
}

// ===== الجدول =====
function renderTable() {
  const tbody = $('tableBody'); tbody.replaceChildren();
  const q = norm(searchInput.value), sel = statusFilter.value, doc = doctorFilter.value;
  const time = (r) => r.date ? r.date.getTime() : 9e15;
  const data = rows.filter(r =>
    (doc === 'ALL' || r.doctor === doc) &&
    (sel === 'ALL' || r.status === sel || sel === 'kind:' + r.kind) &&
    (!q || [r.name, r.phone, r.doctor, r.spec1, r.spec2, r.spec3].some(v => norm(v).includes(q))))
    .sort((a, b) => ORDER.indexOf(a.kind) - ORDER.indexOf(b.kind) || time(a) - time(b));
  const totals = count(data, r => r.kind);
  let group = null;

  data.slice(0, visible).forEach(r => {
    if (r.kind !== group) {
      group = r.kind;
      const head = h('tr', 'group-row'), td = h('td', '', `${KINDS[group]} — ${totals[group]}`);
      td.colSpan = 12; head.appendChild(td); tbody.appendChild(head);
    }
    const tr = document.createElement('tr');
    const badge = (txt) => {
      const k = classify(txt);
      const s = h('span', 'badge ' + (k === 'done' ? 'badge-success' : k === 'noans' || k === 'refused' ? 'badge-danger' : 'badge-warning'), txt || '-');
      return s;
    };
    const cell = (node) => { const td = document.createElement('td'); td.append(node); tr.appendChild(td); };
    cell(fmtDate(r.date, r.dateRaw));
    cell(h('strong', '', r.name || '-'));
    cell(r.phone || '-'); cell(r.doctor || '-'); cell(r.product || '-'); cell(r.place || '-');
    cell(r.spec1 || '-'); cell(badge(r.fb1));
    cell(r.spec2 || '-'); cell(isEmpty(r.fb2) ? '-' : badge(r.fb2));
    cell(r.spec3 || '-'); cell(isEmpty(r.fb3) ? '-' : badge(r.fb3));
    tbody.appendChild(tr);
  });
  const shown = Math.min(visible, data.length);
  $('tableCount').textContent = `عرض ${shown} من ${data.length} سجل`;
  $('moreBtn').hidden = data.length <= visible;
}

// ===== تمييز القسم الحالي في القائمة الجانبية =====
const links = [...document.querySelectorAll('.side a')];
const pill = document.querySelector('.side .pill');
function slide(link) {
  if (!link) return;
  links.forEach(a => a.classList.toggle('active', a === link));
  Object.assign(pill.style, { top: link.offsetTop + 'px', left: link.offsetLeft + 'px', width: link.offsetWidth + 'px', height: link.offsetHeight + 'px' });
}
links.forEach(a => a.addEventListener('click', () => slide(a)));
slide(links[0]);
window.addEventListener('resize', () => slide(document.querySelector('.side a.active')));
const spy = new IntersectionObserver((entries) => entries.forEach(e => {
  if (e.isIntersecting) slide(links.find(a => a.hash === '#' + e.target.id));
}), { rootMargin: '-20% 0px -70% 0px' });
links.forEach(a => { const s = document.querySelector(a.hash); if (s) spy.observe(s); });

// ===== قلوب عند الضغط على "هنا" =====
document.querySelector('.hana').addEventListener('click', (e) => {
  const box = e.currentTarget.getBoundingClientRect();
  for (let i = 0; i < 24; i++) {
    const heart = h('span', 'heart', ['❤️', '💖', '💕', '💗'][i % 4]);
    heart.style.left = box.left + box.width / 2 + 'px';
    heart.style.top = box.top + 'px';
    heart.style.fontSize = 16 + Math.random() * 22 + 'px';
    document.body.appendChild(heart);
    const x = (Math.random() - .5) * 320, y = 80 + Math.random() * 220;
    heart.animate([
      { transform: 'translate(-50%, 0) scale(.4)', opacity: 1 },
      { transform: `translate(${x}px, ${i % 2 ? y : -y / 2}px) scale(1.2)`, opacity: 0 }
    ], { duration: 1200 + Math.random() * 800, easing: 'cubic-bezier(.2,.7,.3,1)' }).onfinish = () => heart.remove();
  }
});
