const $ = id => document.getElementById(id);
const MONTHS = 'Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split(' ');
const pick = a => a[Math.floor(Math.random() * a.length)];
const segment = a => a <= 26 ? 'Gen Z' : a <= 42 ? 'Millennials' : a <= 58 ? 'Gen X' : 'Boomers';
const charts = {};
let users = Array.from({length: 200}, (_, i) => ({User_ID: 'U' + i, Age: 18 + Math.floor(Math.random() * 55)}));
let data = Array.from({length: 3000}, (_, i) => ({
  Transaction_ID: 'T' + i, User_ID: pick(users).User_ID, Amount: Math.round(Math.random() * 5000),
  Service: pick(['Money Transfer', 'Recharge Bills', 'Loans', 'Insurance', 'Travel', 'Shopping']),
  'Service Type': pick(['Type A', 'Type B', 'Type C', 'Type D']),
  Payment_Status: pick(['Successful', 'Successful', 'Successful', 'Failed', 'Pending']),
  Date: new Date(2025, Math.floor(Math.random() * 12), 1 + Math.floor(Math.random() * 28))
}));

const sum = rows => rows.reduce((s, r) => s + (+r.Amount || 0), 0);
function group(rows, key, value = sum) {
  const g = {};
  rows.forEach(r => (g[key(r)] ||= []).push(r));
  return Object.fromEntries(Object.entries(g).map(([k, v]) => [k, value(v)]));
}
function draw(id, type, obj) {
  charts[id]?.destroy();
  charts[id] = new Chart($(id), {type,
    data: {labels: Object.keys(obj), datasets: [{label: id, data: Object.values(obj), fill: true, tension: .4,
      borderColor: '#8e44d6', backgroundColor: type === 'doughnut' ? ['#5f259f', '#a56be0', '#f5a623', '#2ec4b6'] : '#8e44d6aa'}]},
    options: {animation: {duration: 1200, easing: 'easeOutQuart'}, plugins: {legend: {display: type === 'doughnut'}}}});
}
function countUp(el, end, format) {
  const start = performance.now();
  requestAnimationFrame(function step(now) {
    const p = Math.max(0, Math.min((now - start) / 1000, 1));
    el.textContent = format(end * p);
    if (p < 1) requestAnimationFrame(step);
  });
}
function filtered() {
  return data.filter(r => ($('month').value === 'All' || MONTHS[r.Date.getMonth()] === $('month').value)
    && ($('status').value === 'All' || r.Payment_Status === $('status').value));
}
function render() {
  const rows = filtered(), ids = new Set(rows.map(r => r.User_ID));
  const num = n => Math.round(n).toLocaleString('en-IN');
  const kpis = [['Total value', sum(rows), n => '₹' + num(n)], ['Transactions', rows.length, num],
    ['Success rate', rows.length ? rows.filter(r => r.Payment_Status === 'Successful').length / rows.length * 100 : 0, n => n.toFixed(1) + '%'],
    ['Active users', ids.size, num]];
  $('kpis').innerHTML = kpis.map(k => `<div>${k[0]}<b></b></div>`).join('');
  document.querySelectorAll('#kpis b').forEach((el, i) => countUp(el, kpis[i][1], kpis[i][2]));
  const byMonth = group(rows, r => r.Date.getMonth());
  draw('trend', 'line', Object.fromEntries(Object.entries(byMonth).map(([m, v]) => [MONTHS[m], v])));
  draw('service', 'bar', Object.fromEntries(Object.entries(group(rows, r => r.Service)).sort((a, b) => b[1] - a[1]).slice(0, 5)));
  draw('type', 'bar', group(rows, r => r['Service Type']));
  draw('age', 'doughnut', group(users.filter(u => ids.has(u.User_ID)), u => segment(u.Age), v => v.length));
  draw('week', 'doughnut', group(rows, r => r.Date.getDay() % 6 ? 'Weekday' : 'Weekend', v => v.length));
}
function filters() {
  const fill = (id, label, list) => $(id).replaceChildren(new Option('All ' + label, 'All'), ...list.map(v => new Option(v)));
  fill('month', 'months', MONTHS);
  fill('status', 'statuses', [...new Set(data.map(r => r.Payment_Status))]);
}
$('month').onchange = $('status').onchange = render;
$('theme').onclick = () => document.body.classList.toggle('dark');
$('file').onchange = async e => {
  const file = e.target.files[0];
  if (!file) return;
  const book = XLSX.read(await file.arrayBuffer(), {cellDates: true});
  const sheet = n => book.Sheets[n] && XLSX.utils.sheet_to_json(book.Sheets[n]);
  const t = sheet('All_Transactions'), u = sheet('All_Users');
  if (!t || !u) return alert('The file needs All_Transactions and All_Users sheets.');
  const unique = (rows, key) => [...new Map(rows.map(r => [r[key], r])).values()];
  // Same cleaning idea as the Power Query steps
  data = unique(t, 'Transaction_ID').map(r => ({...r, Date: new Date(r.Date),
    Service: String(r.Service).replace('_', ' '),
    Payment_Status: String(r.Payment_Status).replace(/Wrong PIN|Insufficient amount|Server error/, 'Pending')}));
  users = unique(u, 'User_ID');
  $('note').textContent = 'Showing data from ' + file.name;
  filters(); render();
};
$('export').onclick = () => {
  const ws = XLSX.utils.json_to_sheet(filtered(), {dateNF: 'yyyy-mm-dd'});
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([XLSX.utils.sheet_to_csv(ws)], {type: 'text/csv'}));
  a.download = 'transactions.csv'; a.click();
};
filters(); render();
