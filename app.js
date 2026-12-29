'use strict';
/* เบิกค่าโรงแรม · ค่าน้ำมัน — ข้อมูลเก็บใน localStorage, Export/Import Excel ตามฟอร์ม "เบิกค่าโรงแรม_Y2026" */
const KEY = 'hotelclaim-v1';
const $ = s => document.querySelector(s), $$ = s => [...document.querySelectorAll(s)];
const MS = ['ม.ค.','ก.พ.','มี.ค.','เม.ย.','พ.ค.','มิ.ย.','ก.ค.','ส.ค.','ก.ย.','ต.ค.','พ.ย.','ธ.ค.'];
const MF = ['มกราคม','กุมภาพันธ์','มีนาคม','เมษายน','พฤษภาคม','มิถุนายน','กรกฎาคม','สิงหาคม','กันยายน','ตุลาคม','พฤศจิกายน','ธันวาคม'];
const TYPES = {
  hotel: { label: 'ค่าห้องพัก', name: 'ชื่อโรงแรม', qty: 'จำนวน (คืน)', price: 'ราคา/คืน' },
  car:   { label: 'ค่าเดินทาง', name: 'รายการ',     qty: 'จำนวน',      price: 'จำนวนเงิน' },
  fuel:  { label: 'น้ำมัน',     name: 'รายการ',     qty: 'จำนวน (ครั้ง)', price: 'บาท/ครั้ง' },
  other: { label: 'อื่นๆ',      name: 'รายการ',     qty: 'จำนวน',      price: 'จำนวนเงิน' },
};

const OTHER_ITEMS = ['ตรวจสุขภาพประจำปี', 'ซ่อมบำรุงรถ (S)', 'ซ่อมบำรุงรถ (M)'];
// preset items plus names already typed under "อื่นๆ"
const otherNames = () => [...new Set([...OTHER_ITEMS, ...db.entries.filter(e => e.type === 'other' && e.name).map(e => e.name)])];

/* ---------- data ---------- */
let db = load();
function load(){
  let d; try { d = JSON.parse(localStorage.getItem(KEY)); } catch {}
  const first = !d;
  d = d || {};
  d.settings = Object.assign({ name: '', car: 'Mazda', fuelPlace: 'กทม', fuelAmt: 1400, autoLedger: true, hiddenHotels: [] }, d.settings);
  d.entries = d.entries || []; d.ledger = d.ledger || [];
  // load the old months once per browser: on first open, or when saved data exists but has no entries yet
  // a browser that loaded an older seed gets the new one too (seed rows are replaced, rows added in the app stay)
  const SD = window.SEED_DATA, sv = SD && (SD.version || 1), had = d.settings.seedLoaded;
  if (SD && had !== sv && (first || !d.entries.length || had)) {
    mergeSeed(d); d.settings.seedLoaded = sv; localStorage.setItem(KEY, JSON.stringify(d));
  }
  return d;
}
/* old months from the original Excel (seed-data.js): add them, replacing earlier copies of the same rows
   (seed rows, or rows with the same month + date + name + amount) and keeping anything added in the app */
function mergeSeed(d){
  const S = window.SEED_DATA, sig = e => [e.month, e.date, e.name, (Number(e.qty) || 0) * (Number(e.price) || 0)].join('|');
  const seedSig = new Set(S.entries.map(sig));
  const gone = new Set(d.entries.filter(e => e.seed || seedSig.has(sig(e))).map(e => e.id));
  d.entries = d.entries.filter(e => !gone.has(e.id)).concat(S.entries.map(e => ({ ...e })));
  const lsig = l => [l.date, l.amt, l.note || ''].join('|'), seedL = new Set(S.ledger.map(lsig));
  d.ledger = d.ledger.filter(l => !gone.has(l.src) && !l.xlsx && !seedL.has(lsig(l))).concat(S.ledger.map(l => ({ ...l })));
  return { n: S.entries.length, l: S.ledger.length };
}
function save(){ localStorage.setItem(KEY, JSON.stringify(db)); }
const S = () => db.settings;
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);

/* ---------- dates & numbers ---------- */
const pad = n => String(n).padStart(2, '0');
const dkey = d => `${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}`;
const fromKey = k => { const [y, m, d] = k.split('-').map(Number); return new Date(y, m-1, d); };
const today = () => dkey(new Date());
const mkey = (y, m) => `${y}-${pad(m)}`;
const be2 = y => String((y + 543) % 100).padStart(2, '0');
const nightsBetween = (a, b) => Math.round((fromKey(b) - fromKey(a)) / 864e5);
function thShort(k){ if (!k) return ''; const d = fromKey(k); return `${d.getDate()} ${MS[d.getMonth()]} ${be2(d.getFullYear())}`; }
function slash(k){ const d = fromKey(k); return `${d.getDate()}/${d.getMonth()+1}/${be2(d.getFullYear())}`; }
const fmt = n => (Number(n) || 0).toLocaleString('th-TH', { maximumFractionDigits: 2 });
const total = e => (Number(e.qty) || 0) * (Number(e.price) || 0);
const status = e => e.paid ? 'paid' : e.sent ? 'sent' : 'todo';
const STATUS_TXT = { todo: 'ยังไม่ส่งเบิก', sent: 'รอรับเงิน', paid: 'ได้รับเงินแล้ว' };

/* auto detail text, same wording as the original sheet */
function hotelDetail(from, to){
  if (!from) return '';
  const a = fromKey(from);
  if (!to || to === from) return `ค่าห้องพัก วันที่ ${a.getDate()} ${MS[a.getMonth()]} ${be2(a.getFullYear())}`;
  const b = fromKey(to);
  if (a.getMonth() === b.getMonth() && a.getFullYear() === b.getFullYear())
    return `ค่าห้องพัก วันที่ ${a.getDate()}-${b.getDate()} ${MS[b.getMonth()]} ${be2(b.getFullYear())}`;
  return `ค่าห้องพัก วันที่ ${a.getDate()} ${MS[a.getMonth()]}-${b.getDate()} ${MS[b.getMonth()]} ${be2(b.getFullYear())}`;
}
function carDetail(from, to){
  if (!from) return '';
  return to && to !== from ? `ค่าเดินทาง ${slash(from)}-${slash(to)}` : `ค่าเดินทาง ${slash(from)}`;
}

/* ---------- view state ---------- */
let cur = (() => { const t = new Date(); return { y: t.getFullYear(), m: t.getMonth()+1 }; })();
let tab = 'log', filter = 'all';
const sel = new Set();
const curKey = () => mkey(cur.y, cur.m);
const monthEntries = k => db.entries.filter(e => e.month === k)
  .sort((a, b) => (a.date || '9999').localeCompare(b.date || '9999') || a.seq - b.seq);

function shift(dir){ cur.m += dir; if (cur.m < 1) { cur.m = 12; cur.y--; } if (cur.m > 12) { cur.m = 1; cur.y++; } sel.clear(); render(); }
$('#prev').onclick = () => shift(-1);
$('#next').onclick = () => shift(1);
$$('.tabs button').forEach(b => b.onclick = () => { tab = b.dataset.tab; $$('.tabs button').forEach(x => x.classList.toggle('on', x === b));
  $$('main > section').forEach(s => s.hidden = s.id !== 'tab-' + tab); render(); });

function render(){
  $('#who').textContent = S().name || '';
  $('#pname').textContent = `${MF[cur.m-1]} ${cur.y + 543}`;
  $('#prange').textContent = `แท็บ “${MS[cur.m-1]}” · ไฟล์ Y${cur.y}`;
  if (tab === 'log') renderLog();
  if (tab === 'fuel') renderFuel();
  if (tab === 'chart') { renderChart(); calcEst(); }
  if (tab === 'sum') renderSum();
  if (tab === 'set') renderSet();
}

/* ---------- log tab ---------- */
function sums(list){
  const r = { all: 0, todo: 0, sent: 0, paid: 0, n: list.length };
  for (const e of list) { const t = total(e); r.all += t; r[status(e)] += t; }
  return r;
}
const stat = (cls, label, v) => `<div class="stat ${cls}"><span>${label}</span><b>${fmt(v)}</b></div>`;
function renderLog(){
  const list = monthEntries(curKey()), s = sums(list);
  $('#strip').innerHTML = stat('', `รวมเดือนนี้ (${s.n} รายการ)`, s.all) + stat('todo', 'ยังไม่ส่งเบิก', s.todo) + stat('sent', 'รอรับเงิน', s.sent) + stat('paid', 'ได้รับแล้ว', s.paid);
  $$('#filter button').forEach(b => b.classList.toggle('on', b.dataset.f === filter));
  const shown = list.filter(e => filter === 'all' || status(e) === filter);
  $('#list').innerHTML = shown.length ? shown.map((e, i) => {
    const st = status(e), idx = list.indexOf(e) + 1;
    const when = st === 'paid' ? `รับ ${thShort(e.paid)}` : st === 'sent' ? `ส่ง ${thShort(e.sent)}` : STATUS_TXT.todo;
    return `<div class="item ${e.type}${sel.has(e.id) ? ' sel' : ''}" data-id="${e.id}">
      <button class="ck" data-ck aria-label="เลือก"></button>
      <button class="body" data-open>
        <div class="l1">${idx}. ${esc(e.name || TYPES[e.type].label)}<small>${esc(e.place || '')}</small></div>
        <div class="l2">${thShort(e.date) || '—'} · ${esc(e.detail || TYPES[e.type].label)}${e.qty != 1 ? ` · ${fmt(e.qty)} × ${fmt(e.price)}` : ''}</div>
      </button>
      <div class="r"><b>${fmt(total(e))}</b><span class="pill ${st}">${when}</span></div>
    </div>`; }).join('')
    : `<div class="empty">${list.length ? 'ไม่มีรายการในตัวกรองนี้' : `ยังไม่มีรายการเดือน${MF[cur.m-1]} — กดปุ่ม “+ ค่าห้องพัก” ด้านบน`}</div>`;
  renderBulk();
}
$('#filter').onclick = ev => { const b = ev.target.closest('button'); if (!b) return; filter = b.dataset.f; renderLog(); };
$('#list').onclick = ev => {
  const it = ev.target.closest('.item'); if (!it) return;
  if (ev.target.closest('[data-ck]')) { sel.has(it.dataset.id) ? sel.delete(it.dataset.id) : sel.add(it.dataset.id); renderLog(); return; }
  if (ev.target.closest('[data-open]')) openEditor(db.entries.find(e => e.id === it.dataset.id));
};
function renderBulk(){
  for (const id of [...sel]) if (!db.entries.some(e => e.id === id && e.month === curKey())) sel.delete(id);
  $('#bulk').hidden = !sel.size;
  const t = db.entries.filter(e => sel.has(e.id)).reduce((a, e) => a + total(e), 0);
  $('#bulkN').textContent = `เลือก ${sel.size} · ${fmt(t)} บาท`;
}
function bulkSet(field){
  const t = today();
  for (const e of db.entries) if (sel.has(e.id)) { e[field] = t; if (field === 'paid' && !e.sent) e.sent = t; syncLedger(e); }
  save(); toast(`${field === 'paid' ? 'ได้รับเงิน' : 'ส่งเบิก'} ${sel.size} รายการ · ${thShort(t)}`); sel.clear(); renderLog();
}
$('#bulkSent').onclick = () => bulkSet('sent');
$('#bulkPaid').onclick = () => bulkSet('paid');
$('#bulkClear').onclick = () => { sel.clear(); renderLog(); };
$$('[data-add]').forEach(b => b.onclick = () => openEditor(null, b.dataset.add));

/* ---------- hotel memory ---------- */
function hotelBook(){
  const m = new Map();
  const list = [...db.entries].filter(e => e.type === 'hotel' && e.name).sort((a, b) => (a.date || '').localeCompare(b.date || '') || a.seq - b.seq);
  for (const e of list) { const o = m.get(e.name) || { n: 0 }; o.n++; o.place = e.place || o.place; o.price = e.price || o.price; o.last = e.date || o.last; m.set(e.name, o); }
  for (const h of S().hiddenHotels) m.delete(h);
  return m;
}
function places(){ return [...new Set(db.entries.map(e => e.place).filter(Boolean))]; }

/* ---------- editor ---------- */
const ed = $('#ed'), F = $('#edForm').elements;
let edEntry = null, edType = 'hotel', autoDetail = '';
function monthOptions(sel){
  const opts = [];
  for (let i = -1; i <= 12; i++) { const d = new Date(cur.y, i, 1); const k = mkey(d.getFullYear(), d.getMonth()+1);
    opts.push(`<option value="${k}"${k === sel ? ' selected' : ''}>${MS[d.getMonth()]} ${d.getFullYear() + 543}</option>`); }
  if (!opts.some(o => o.includes(`"${sel}"`))) { const [y, m] = sel.split('-').map(Number); opts.unshift(`<option value="${sel}" selected>${MS[m-1]} ${y + 543}</option>`); }
  return opts.join('');
}
function setType(t){
  edType = t;
  $$('#edType button').forEach(b => b.classList.toggle('on', b.dataset.t === t));
  $$('#edForm fieldset[data-sec]').forEach(f => f.hidden = f.dataset.sec !== t);
  for (const k of ['name', 'qty', 'price']) $(`[data-lbl="${k}"]`).textContent = TYPES[t][k];
  const book = hotelBook();
  $('#hotelNames').innerHTML = (t === 'hotel' ? [...book.keys()] : t === 'other' ? otherNames() : ['Car', `น้ำมัน ${S().car}`]).map(n => `<option value="${esc(n)}">`).join('');
  $('#otherChips').hidden = t !== 'other';
  $('#otherChips').innerHTML = otherNames().map(n => `<button type="button" data-n="${esc(n)}">${esc(n)}</button>`).join('');
  $('#placeNames').innerHTML = places().map(n => `<option value="${esc(n)}">`).join('');
}
$('#otherChips').onclick = ev => { const b = ev.target.closest('button'); if (!b) return; F.name.value = b.dataset.n;
  const last = db.entries.filter(e => e.type === 'other' && e.name === b.dataset.n).sort((a, c) => (a.date || '').localeCompare(c.date || '')).pop();
  if (last) { F.price.value = last.price; F.place.value = last.place || ''; calcTotal(); } };
$('#edType').onclick = ev => { const b = ev.target.closest('button'); if (!b) return;
  const prev = edType; setType(b.dataset.t);
  if (!edEntry && prev !== edType) applyDefaults(); regen(); };

function applyDefaults(){
  const t = today();
  if (edType === 'hotel') {
    const last = [...hotelBook().entries()].sort((a, b) => (b[1].last || '').localeCompare(a[1].last || ''))[0];
    F.name.value = last ? last[0] : ''; F.place.value = last ? last[1].place || '' : ''; F.price.value = last ? last[1].price || '' : '';
    const y = fromKey(t); y.setDate(y.getDate() - 1); F.from.value = dkey(y); F.to.value = t; F.qty.value = 1;
  } else if (edType === 'car') {
    F.name.value = 'Car'; F.place.value = ''; F.qty.value = 1; F.price.value = '';
    const lastCar = db.entries.filter(e => e.type === 'car' && e.cto).map(e => e.cto).sort().pop();
    let a = lastCar ? fromKey(lastCar) : fromKey(t); if (lastCar) a.setDate(a.getDate() + 1);
    F.cfrom.value = dkey(a) <= t ? dkey(a) : t; F.cto.value = t;
  } else if (edType === 'fuel') {
    F.name.value = `น้ำมัน ${S().car}`; F.place.value = S().fuelPlace; F.qty.value = 1; F.price.value = S().fuelAmt || '';
  } else { F.name.value = ''; F.place.value = ''; F.qty.value = 1; F.price.value = ''; }
  F.detail.value = ''; autoDetail = '';
}
function openEditor(e, type = 'hotel'){
  edEntry = e;
  $('#edTitle').textContent = e ? 'แก้ไขรายการ' : 'เพิ่มรายการใหม่';
  $('#edDel').hidden = $('#edDup').hidden = !e;
  const t = today(), view = curKey();
  F.month.innerHTML = monthOptions(e ? e.month : view);
  setType(e ? e.type : type);
  if (e) {
    for (const k of ['date','name','place','detail','qty','price','sent','paid','from','to','cfrom','cto']) F[k].value = e[k] ?? '';
    autoDetail = genDetail() === e.detail ? e.detail : '\u0000';
  } else {
    F.date.value = t.startsWith(view) || t > view ? t : `${view}-01`;
    F.sent.value = F.paid.value = ''; F.from.value = F.to.value = F.cfrom.value = F.cto.value = '';
    applyDefaults(); regen();
  }
  calcTotal(); ed.showModal();
}
function genDetail(){
  if (edType === 'hotel') return hotelDetail(F.from.value, F.to.value);
  if (edType === 'car') return carDetail(F.cfrom.value, F.cto.value);
  return '';
}
function regen(){
  if (F.detail.value && F.detail.value !== autoDetail) return; // user typed their own
  autoDetail = genDetail(); F.detail.value = autoDetail;
}
function calcTotal(){ $('#edTotal').textContent = fmt((Number(F.qty.value) || 0) * (Number(F.price.value) || 0)); }
F.qty.oninput = F.price.oninput = calcTotal;
F.from.onchange = F.to.onchange = () => {
  if (F.from.value && F.to.value && F.to.value > F.from.value) F.qty.value = nightsBetween(F.from.value, F.to.value);
  if (F.from.value && (!F.to.value || F.to.value < F.from.value)) { const d = fromKey(F.from.value); d.setDate(d.getDate() + 1); F.to.value = dkey(d); F.qty.value = 1; }
  regen(); calcTotal();
};
F.cfrom.onchange = F.cto.onchange = regen;
F.name.onchange = () => { if (edType !== 'hotel') return; const h = hotelBook().get(F.name.value); if (!h) return;
  if (h.place) F.place.value = h.place; if (h.price) F.price.value = h.price; calcTotal(); };
F.date.onchange = () => { if (!edEntry && F.date.value) { const k = F.date.value.slice(0, 7); if ([...F.month.options].some(o => o.value === k)) F.month.value = k; } };
$$('[data-today]').forEach(b => b.onclick = () => { F[b.dataset.today].value = today(); if (b.dataset.today === 'paid' && !F.sent.value) F.sent.value = today(); });

$('#edForm').onsubmit = ev => {
  if (ev.submitter?.value !== 'ok') return;
  const e = edEntry || { id: uid(), seq: Date.now() };
  Object.assign(e, { type: edType, month: F.month.value });
  for (const k of ['date','name','place','detail','sent','paid']) e[k] = F[k].value.trim();
  e.qty = Number(F.qty.value) || 0; e.price = Number(F.price.value) || 0;
  for (const k of ['from','to']) e[k] = edType === 'hotel' ? F[k].value : '';
  for (const k of ['cfrom','cto']) e[k] = edType === 'car' ? F[k].value : '';
  if (!edEntry) db.entries.push(e);
  syncLedger(e); save();
  if (e.month !== curKey()) { const [y, m] = e.month.split('-').map(Number); cur = { y, m }; toast(`บันทึกลงแท็บ ${MS[m-1]}`); }
  render();
};
$('#edDel').onclick = async () => {
  if (!await ask(`ลบรายการ “${esc(edEntry.name)} ${fmt(total(edEntry))} บาท” ?`, 'ลบ')) return;
  db.entries = db.entries.filter(x => x !== edEntry); db.ledger = db.ledger.filter(l => l.src !== edEntry.id);
  save(); ed.close(); render();
};
$('#edDup').onclick = () => {
  const src = edEntry; ed.close();
  const t = today();
  openEditor(null, src.type);
  for (const k of ['name','place','qty','price']) F[k].value = src[k];
  F.date.value = t; calcTotal(); regen();
};

/* ---------- fuel ledger ---------- */
function syncLedger(e){
  const i = db.ledger.findIndex(l => l.src === e.id);
  const want = S().autoLedger && !e.noLedger && (e.type === 'car' || e.type === 'fuel') && e.paid && total(e) > 0;
  if (!want) { if (i >= 0 && !db.ledger[i].manual) db.ledger.splice(i, 1); return; }
  const row = { id: i >= 0 ? db.ledger[i].id : uid(), seq: i >= 0 ? db.ledger[i].seq : Date.now(), src: e.id,
    date: e.paid, amt: total(e), note: `ได้รับ: ${e.detail || e.name}` };
  if (i >= 0) db.ledger[i] = row; else db.ledger.push(row);
}
function ledgerSorted(){
  const l = [...db.ledger].sort((a, b) => (a.date || '').localeCompare(b.date || '') || a.seq - b.seq);
  let bal = 0; for (const r of l) { bal += Number(r.amt) || 0; r._bal = bal; }
  return l;
}
let fdir = -1;
$('#fdir').onclick = ev => { const b = ev.target.closest('button'); if (!b) return; fdir = Number(b.dataset.d);
  $$('#fdir button').forEach(x => x.classList.toggle('on', x === b)); };
$('#fAdd').onclick = () => {
  const amt = Number($('#fAmt').value); if (!amt) { toast('ใส่จำนวนเงินก่อน'); return; }
  db.ledger.push({ id: uid(), seq: Date.now(), date: $('#fDate').value || today(), amt: fdir * Math.abs(amt), note: $('#fNote').value.trim(), manual: true });
  save(); $('#fAmt').value = ''; $('#fNote').value = ''; renderFuel(); toast('บันทึกแล้ว');
};
function renderFuel(){
  if (!$('#fDate').value) $('#fDate').value = today();
  const l = ledgerSorted();
  const plus = l.filter(r => r.amt > 0).reduce((a, r) => a + r.amt, 0), minus = l.filter(r => r.amt < 0).reduce((a, r) => a - r.amt, 0);
  const bal = plus - minus;
  $('#fstrip').innerHTML = stat('paid', 'ได้รับเงินเบิก', plus) + stat('neg', 'จ่ายค่าน้ำมัน', minus) + stat(bal < 0 ? 'neg' : 'paid', 'คงเหลือ (กำไรสะสม)', bal);
  if (!l.length) { $('#flist').innerHTML = '<div class="empty">ยังไม่มีรายการ — บันทึกการเติมน้ำมันด้านบน</div>'; return; }
  let html = '', lastM = '';
  for (const r of [...l].reverse()) {
    const m = (r.date || '').slice(0, 7);
    if (m !== lastM) { lastM = m; html += `<div class="fmonth">${m ? `${MF[+m.slice(5) - 1]} ${+m.slice(0, 4) + 543}` : 'ไม่ระบุวันที่'}</div>`; }
    html += `<div class="frow"><span class="d">${r.date ? thShort(r.date) : '—'}</span>
      <span class="n">${esc(r.note || (r.amt < 0 ? 'เติมน้ำมัน' : 'ได้รับเงิน'))}${r.src ? '<small>จากรายการเบิก</small>' : ''}</span>
      <span class="a ${r.amt < 0 ? 'neg' : 'pos'}">${r.amt > 0 ? '+' : ''}${fmt(r.amt)}<small>คงเหลือ ${fmt(r._bal)}</small></span>
      <button class="del" data-del="${r.id}" aria-label="ลบ">×</button></div>`;
  }
  $('#flist').innerHTML = html;
}
$('#flist').onclick = async ev => { const b = ev.target.closest('[data-del]'); if (!b) return;
  const r = db.ledger.find(x => x.id === b.dataset.del);
  if (!await ask(`ลบรายการ ${fmt(r.amt)} บาท${r.src ? ' (มาจากรายการเบิก — ถ้าแก้รายการนั้นอีกจะถูกสร้างใหม่)' : ''} ?`, 'ลบ')) return;
  db.ledger = db.ledger.filter(x => x !== r); save(); renderFuel(); };

/* ---------- summary ---------- */
function renderSum(){
  const y = cur.y; let rows = '', T = { all: 0, sent: 0, paid: 0, n: 0 };
  const byType = {};
  for (let m = 1; m <= 12; m++) {
    const list = monthEntries(mkey(y, m)), s = sums(list);
    const sent = s.sent + s.paid; T.all += s.all; T.sent += sent; T.paid += s.paid; T.n += s.n;
    for (const e of list) byType[e.type] = (byType[e.type] || 0) + total(e);
    const z = v => v ? fmt(v) : '<span class="z">–</span>';
    rows += `<tr class="${m === cur.m ? 'cur' : ''}" data-m="${m}"><td>${MS[m-1]}</td><td>${z(s.all)}</td><td class="sent">${z(sent)}</td><td class="paid">${z(s.paid)}</td><td>${z(s.all - s.paid)}</td></tr>`;
  }
  const typeBars = Object.entries(byType).sort((a, b) => b[1] - a[1]).map(([t, v]) =>
    `<div class="bar"><span>${TYPES[t].label}</span><span class="t"><i style="width:${T.all ? v / T.all * 100 : 0}%;background:var(--${t})"></i></span><b>${fmt(v)}</b></div>`).join('');
  const open = db.entries.filter(e => e.month.startsWith(y + '-') && !e.paid).sort((a, b) => a.month.localeCompare(b.month) || (a.date || '').localeCompare(b.date || ''));
  $('#summary').innerHTML = `
    <div class="strip">${stat('', `รวมทั้งปี ${y + 543}`, T.all)}${stat('sent', 'ส่งเบิกแล้ว', T.sent)}${stat('paid', 'ได้รับแล้ว', T.paid)}${stat('todo', 'ค้างรับ', T.all - T.paid)}</div>
    <div class="card"><h3>รายเดือน · ปี ${y + 543}</h3>
      <table class="sum"><tr><th>เดือน</th><th>รวม</th><th>ส่งเบิก</th><th>ได้รับ</th><th>ค้างรับ</th></tr>${rows}
      <tr class="tot"><td>รวม</td><td>${fmt(T.all)}</td><td>${fmt(T.sent)}</td><td>${fmt(T.paid)}</td><td>${fmt(T.all - T.paid)}</td></tr></table></div>
    ${typeBars ? `<div class="card"><h3>แยกประเภท</h3><div class="bars">${typeBars}</div></div>` : ''}
    ${open.length ? `<div class="card"><h3>ค้างรับเงิน ${open.length} รายการ · ${fmt(open.reduce((a, e) => a + total(e), 0))} บาท</h3>
      <table class="sum">${open.map(e => `<tr><td>${MS[+e.month.slice(5) - 1]} · ${esc(e.name)}<br><small style="font-weight:400;color:var(--mute)">${esc(e.detail || '')}</small></td>
      <td class="${status(e)}">${STATUS_TXT[status(e)]}</td><td>${fmt(total(e))}</td></tr>`).join('')}</table></div>` : ''}`;
  $('#exportYearLbl').textContent = `Y${y} (${T.n} รายการ)`;
}
$('#summary').onclick = ev => { const tr = ev.target.closest('tr[data-m]'); if (!tr) return; cur.m = Number(tr.dataset.m); render(); };


/* ---------- chart tab: monthly expenses (stacked bars) ---------- */
let cmode = 'type', ckind = 'bar';
const SERIES = {
  type: [['hotel', 'ค่าห้องพัก', 'var(--hotel)'], ['car', 'ค่าเดินทาง', 'var(--car)'], ['fuel', 'น้ำมัน', 'var(--fuel)'], ['other', 'อื่นๆ', 'var(--other)']],
  status: [['paid', 'ได้รับเงินแล้ว', 'var(--paid)'], ['sent', 'รอรับเงิน', 'var(--sent)'], ['todo', 'ยังไม่ส่งเบิก', 'var(--todo)']],
};
function chartData(){
  const key = cmode === 'type' ? e => e.type : status;
  return Array.from({ length: 12 }, (_, i) => {
    const row = { m: i + 1, total: 0, n: 0 };
    for (const e of monthEntries(mkey(cur.y, i + 1))) { const t = total(e), k = key(e); row[k] = (row[k] || 0) + t; row.total += t; row.n++; }
    return row;
  });
}
function niceStep(v){ if (v <= 0) return 250; const p = 10 ** Math.floor(Math.log10(v)), f = v / p; return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 5 ? 5 : 10) * p; }
const kfmt = v => v >= 1000 ? (v / 1000).toLocaleString('th-TH', { maximumFractionDigits: 1 }) + 'k' : String(v);
function renderChart(){
  const data = chartData(), ser = SERIES[cmode].filter(([k]) => cmode === 'status' || data.some(r => r[k]));
  const used = data.filter(r => r.total), yearTot = data.reduce((a, r) => a + r.total, 0);
  const avg = used.length ? yearTot / used.length : 0, peak = data.reduce((a, r) => r.total > a.total ? r : a, data[0]);
  const thisM = data[cur.m - 1].total, prevM = cur.m > 1 ? data[cur.m - 2].total : 0;
  const diff = thisM - prevM;
  $('#cstrip').innerHTML = stat('', `รวมทั้งปี ${cur.y + 543}`, yearTot) + stat('', `เฉลี่ย/เดือน (${used.length} เดือน)`, Math.round(avg))
    + stat('', `สูงสุด · ${MS[peak.m - 1]}`, peak.total)
    + `<div class="stat"><span>${MS[cur.m - 1]} เทียบเดือนก่อน</span><b>${fmt(thisM)}</b><span>${cur.m > 1 && prevM ? `${diff >= 0 ? '▲' : '▼'} ${fmt(Math.abs(diff))} (${diff >= 0 ? '+' : '−'}${Math.round(Math.abs(diff) / prevM * 100)}%)` : '—'}</span></div>`;
  $('#ctitle').textContent = `ค่าใช้จ่ายรายเดือน · ปี ${cur.y + 543}`;
  $$('#cmode button').forEach(b => b.classList.toggle('on', b.dataset.c === cmode));
  $$('#ckind button').forEach(b => b.classList.toggle('on', b.dataset.k === ckind));
  $('#clegend').innerHTML = ser.map(([, l, c]) => `<span><i style="background:${c}"></i>${l}</span>`).join('')
    + (ckind === 'line' ? '<span><i style="background:var(--ink)"></i>รวม</span>' : '')
    + (avg ? `<span><i style="background:none;border-top:1px dashed var(--mute);border-radius:0;height:0;width:14px"></i>เฉลี่ย <b>${fmt(Math.round(avg))}</b> บาท/เดือน</span>` : '');

  // geometry
  $('#ctip').hidden = true;
  const W = Math.max(300, Math.round($('#chart').clientWidth || 720)), narrow = W < 520, H = narrow ? 250 : 300;
  const L = narrow ? 34 : 44, R = 8, T = 22, B = 26, pw = W - L - R, ph = H - T - B;
  const top = Math.max(...data.map(r => r.total)) * 1.08, tick = niceStep(top / 4), nt = Math.max(1, Math.ceil(top / tick)), max = tick * nt, y = v => T + ph - v / max * ph;
  const step = pw / 12, bw = Math.min(34, step * 0.56), GAP = 2;
  let g = '';
  for (let i = 0; i <= nt; i++) { const v = tick * i, yy = y(v);
    g += `<line class="grid" x1="${L}" x2="${W - R}" y1="${yy}" y2="${yy}"/><text class="axis" x="${L - 6}" y="${yy + 4}" text-anchor="end">${kfmt(v)}</text>`; }
  const cxOf = m => L + step * (m - 1) + step / 2;
  const colGroup = (r, inner) => `<g class="col${r.m === cur.m ? ' cur' : ''}" data-m="${r.m}"><rect class="hit" x="${cxOf(r.m) - step / 2}" y="${T}" width="${step}" height="${ph + B}" rx="6"/>${inner}
      <text class="axis mlabel" x="${cxOf(r.m)}" y="${H - 8}" text-anchor="middle">${MS[r.m - 1]}</text></g>`;
  if (ckind === 'line') {
    // one line per series (not stacked) + total; drawn up to the last month that has data
    const lastM = Math.max(...data.filter(r => r.total).map(r => r.m), cur.y === new Date().getFullYear() ? new Date().getMonth() + 1 : 0, 1);
    const pts = data.filter(r => r.m <= lastM);
    for (const r of data) g += colGroup(r, `<line class="cross" x1="${cxOf(r.m)}" x2="${cxOf(r.m)}" y1="${T}" y2="${T + ph}"/>`);
    const lines = [...ser.map(([k, , c]) => [k, c, false]), ['total', 'var(--ink)', true]];
    for (const [k, c, isTot] of lines) {
      if (!pts.some(r => r[k])) continue;
      const d = pts.map((r, i) => `${i ? 'L' : 'M'}${cxOf(r.m).toFixed(1)},${y(r[k] || 0).toFixed(1)}`).join('');
      g += `<path d="${d}" fill="none" stroke="${c}" stroke-width="2" stroke-linejoin="round" stroke-linecap="round" pointer-events="none"/>`;
      g += pts.filter(r => r[k]).map(r => `<circle class="dot" cx="${cxOf(r.m)}" cy="${y(r[k] || 0)}" r="${isTot ? 4.5 : 4}" fill="${c}" stroke="#fff" stroke-width="2"/>`).join('');
    }
    // selective direct labels: total at the peak month and the selected month only
    for (const m of new Set([peak.m, cur.m])) { const r = data[m - 1]; if (!r.total || m > lastM) continue;
      g += `<text class="tot halo" x="${cxOf(m)}" y="${y(r.total) - 12}" text-anchor="middle">${kfmt(Math.round(r.total))}</text>`; }
  } else for (const r of data) {
    const cx = cxOf(r.m), x0 = cx - bw / 2;
    let acc = 0, segs = [];
    for (const [k, , c] of ser) { const v = r[k] || 0; if (!v) continue; segs.push({ v, c, y0: acc }); acc += v; }
    let bars = '';
    segs.forEach((sg, i) => {
      const top = y(sg.y0 + sg.v), bot = y(sg.y0) - (i ? GAP : 0), h = Math.max(0, bot - top);
      if (!h) return;
      if (i === segs.length - 1) { const rr = Math.min(4, h, bw / 2); // rounded data-end on the top segment only
        bars += `<path d="M${x0},${bot}V${top + rr}Q${x0},${top} ${x0 + rr},${top}H${x0 + bw - rr}Q${x0 + bw},${top} ${x0 + bw},${top + rr}V${bot}Z" fill="${sg.c}"/>`;
      } else bars += `<rect x="${x0}" y="${top}" width="${bw}" height="${h}" fill="${sg.c}"/>`;
    });
    const showTot = r.total && (!narrow || r.m === peak.m || r.m === cur.m);
    g += colGroup(r, bars + (showTot ? `<text class="tot halo" x="${cx}" y="${y(r.total) - 6}" text-anchor="middle">${kfmt(Math.round(r.total))}</text>` : ''));
  }
  if (avg) g += `<line class="avg" x1="${L}" x2="${W - R}" y1="${y(avg)}" y2="${y(avg)}"/>`;
  g += `<line x1="${L}" x2="${W - R}" y1="${T + ph}" y2="${T + ph}" stroke="#c9d0d6"/>`;
  $('#chart').innerHTML = `<svg class="${narrow ? 'narrow' : ''}" viewBox="0 0 ${W} ${H}" role="img" aria-label="${ckind === 'line' ? 'กราฟเส้น' : 'กราฟแท่งซ้อน'}ค่าใช้จ่ายรายเดือน ปี ${cur.y + 543} รวม ${fmt(yearTot)} บาท">${g}</svg>`;
  window._chartData = { data, ser };

  // table view
  $('#ctable').innerHTML = `<table class="sum"><tr><th>เดือน</th>${ser.map(([, l]) => `<th>${l}</th>`).join('')}<th>รวม</th></tr>`
    + data.map(r => `<tr class="${r.m === cur.m ? 'cur' : ''}"><td>${MS[r.m - 1]}</td>${ser.map(([k]) => `<td>${r[k] ? fmt(r[k]) : '<span class="z">–</span>'}</td>`).join('')}<td><b>${r.total ? fmt(r.total) : '<span class="z">–</span>'}</b></td></tr>`).join('')
    + `<tr class="tot"><td>รวม</td>${ser.map(([k]) => `<td>${fmt(data.reduce((a, r) => a + (r[k] || 0), 0))}</td>`).join('')}<td>${fmt(yearTot)}</td></tr></table>`;
}
function showTip(col, ev){
  const { data, ser } = window._chartData, r = data[col.dataset.m - 1], tip = $('#ctip'), card = $('.chartcard').getBoundingClientRect();
  $$('#chart .col').forEach(c => c.classList.toggle('on', c === col));
  tip.innerHTML = `<b>${MF[r.m - 1]} ${cur.y + 543} · ${r.n} รายการ</b>` + ser.filter(([k]) => r[k]).map(([k, l, c]) => `<div><span><i style="background:${c}"></i>${l}</span>${fmt(r[k])}</div>`).join('')
    + `<div class="t"><span>รวม</span>${fmt(r.total)}</div>`;
  tip.hidden = false;
  const b = col.getBoundingClientRect(), tw = tip.offsetWidth;
  let x = b.right - card.left + 6; if (x + tw > card.width - 6) x = b.left - card.left - tw - 6;
  tip.style.left = Math.max(6, x) + 'px'; tip.style.top = (b.top - card.top + 10) + 'px';
}
$('#chart').addEventListener('pointerover', ev => { const c = ev.target.closest('.col'); if (c) showTip(c, ev); });
$('#chart').addEventListener('pointerleave', () => { $('#ctip').hidden = true; $$('#chart .col').forEach(c => c.classList.remove('on')); });
$('#chart').addEventListener('click', ev => { const c = ev.target.closest('.col'); if (!c) return;
  if (c.classList.contains('on') && Number(c.dataset.m) === cur.m) { tab = 'log'; $$('.tabs button').forEach(x => x.classList.toggle('on', x.dataset.tab === 'log'));
    $$('main > section').forEach(s => s.hidden = s.id !== 'tab-log'); }
  cur.m = Number(c.dataset.m); render(); if (tab === 'chart') showTip($(`#chart .col[data-m="${cur.m}"]`)); });
$('#ckind').onclick = ev => { const b = ev.target.closest('button'); if (!b) return; ckind = b.dataset.k; renderChart(); };
let rz; addEventListener('resize', () => { clearTimeout(rz); rz = setTimeout(() => { if (tab === 'chart') renderChart(); }, 150); });
$('#cmode').onclick = ev => { const b = ev.target.closest('button'); if (!b) return; cmode = b.dataset.c; renderChart(); };

/* ---------- Site expenses estimate ---------- */
// fields left untouched follow the number of days / the recorded data; typed values are kept
const estTyped = new Set();
// perWeek > 0: work that many days, then drive back home (one round trip and one refill per week)
function estTrips(days){ const perWeek = Number($('#estTrip').value); return days <= 0 ? 0 : perWeek ? Math.ceil(days / perWeek) : 1; }
function estDefaults(days){
  const rates = db.entries.filter(e => e.type === 'hotel' && e.price && !/fuel|น้ำมัน/i.test(e.name)).sort((a, b) => (b.date || '').localeCompare(a.date || '')).slice(0, 20).map(e => Number(e.price)).sort((a, b) => a - b); // median: lump-sum rows must not skew it
  return {
    estNights: Math.max(0, days - estTrips(days)),
    estRate: Math.min(650, rates.length ? rates[Math.floor(rates.length / 2)] : 500), // budget ceiling per night
    estFills: days <= 0 ? 0 : Number($('#estTrip').value) ? estTrips(days) : Math.max(1, Math.round(days / 7)),
    estFuel: S().fuelAmt || 1400,
  };
}
const range = (a, b, step = 1) => Array.from({ length: Math.floor((b - a) / step) + 1 }, (_, i) => a + i * step);
const EST_LISTS = {
  estDays: range(1, 90), estNights: range(0, 90), estRate: range(300, 650, 50), estFills: range(0, 20),
  estFuel: range(500, 3000, 100), estToll: [...range(0, 1000, 50), ...range(1200, 5000, 200)], estPct: range(0, 30, 5),
  estEngN: range(0, 10), estEngRate: [...range(0, 5000, 100), ...range(5500, 10000, 500)], estGen: range(13, 50),
};
const EST_START = { estDays: 10, estToll: 0, estPct: 10, estEngN: 1 };
// company rates: not guessed (start at 0), remembered in this browser once chosen
const EST_SAVED = { estEngRate: 'engRate' };
// General expenses as % of Site expenses: quotations run 13-50% by job type, default is structural work
const GEN_MIN = 13, GEN_MAX = 50, GEN_DEFAULT = 31;
const syncJob = () => { const v = $('#estGen').value; $('#estJob').value = [...$('#estJob').options].some(o => o.value === v) ? v : ''; };
// select an option, adding it first when the value (e.g. a recorded room rate) is not in the list
function pick(id, v){
  const el = $('#' + id);
  if (!el.options.length) el.innerHTML = EST_LISTS[id].map(n => `<option value="${n}">${fmt(n)}</option>`).join('');
  if (![...el.options].some(o => Number(o.value) === v)) {
    const next = [...el.options].find(o => Number(o.value) > v);
    el.add(new Option(fmt(v), v), next || null);
  }
  el.value = String(v);
}
function calcEst(){
  for (const [id, v] of Object.entries(EST_START)) if (!$('#' + id).options.length) pick(id, v);
  for (const [id, key] of Object.entries(EST_SAVED)) if (!$('#' + id).options.length) pick(id, Number(S()[key]) || 0);
  if (!$('#estGen').options.length) { const g = Number(S().genPct); pick('estGen', g >= GEN_MIN && g <= GEN_MAX ? g : GEN_DEFAULT); syncJob(); }
  const num = id => Math.max(0, Number($('#' + id).value) || 0);
  const days = num('estDays');
  for (const [id, v] of Object.entries(estDefaults(days))) if (!estTyped.has(id)) pick(id, v);
  const hotel = num('estNights') * num('estRate'), fuel = num('estFills') * num('estFuel'), toll = num('estToll');
  const eng = num('estEngN') * num('estEngRate') * days;
  const sub = hotel + fuel + toll + eng, extra = Math.round(sub * num('estPct') / 100);
  // reference only: monthly average of the shown year without "อื่นๆ", spread over 30 days
  const list = db.entries.filter(e => e.month.startsWith(cur.y + '-') && e.type !== 'other' && total(e));
  const months = new Set(list.map(e => e.month)).size;
  const byAvg = months ? Math.round(list.reduce((a, e) => a + total(e), 0) / months / 30 * days) : 0;
  const line = (label, v) => `<div><span>${label}</span><b>${fmt(v)}</b></div>`;
  const trips = estTrips(days);
  const gen = Math.round((sub + extra) * num('estGen') / 100);
  $('#estOut').innerHTML = (Number($('#estTrip').value) ? `<div><span>เดินทางไป–กลับบ้าน</span><b>${fmt(trips)} รอบ</b></div>` : '') + line(`ค่าห้อง ${fmt(num('estNights'))} คืน × ${fmt(num('estRate'))}`, hotel)
    + line(`น้ำมัน ${fmt(num('estFills'))} ครั้ง × ${fmt(num('estFuel'))}`, fuel)
    + (toll ? line('ค่าทางด่วน', toll) : '')
    + line(`วิศวกรคุมงาน ${fmt(num('estEngN'))} คน × ${fmt(days)} วัน × ${fmt(num('estEngRate'))}`, eng) + (extra ? line(`เผื่อ ${fmt(num('estPct'))}%`, extra) : '')
    + `<div class="sub"><span>Site expenses</span><b>${fmt(sub + extra)}</b></div>`
    + line(`General expenses ${fmt(num('estGen'))}%`, gen)
    + `<div class="sum"><span>งบประมาณรวม ${fmt(days)} วัน</span><b>${fmt(sub + extra + gen)} บาท</b></div>`
    + (eng || !num('estEngN') ? '' : '<p class="hint">ยังไม่ได้เลือกค่าวิศวกร/คน/วัน — ยอดนี้ยังไม่รวมค่าวิศวกร</p>')
    + (byAvg ? `<p class="hint">เทียบค่าเฉลี่ยปี ${cur.y + 543} (ไม่รวม “อื่นๆ”, คิดเดือนละ 30 วัน): ${fmt(byAvg)} บาท</p>` : '');
}
$('#estCard').addEventListener('change', ev => {
  if (ev.target.id === 'estTrip') { estTyped.delete('estNights'); estTyped.delete('estFills'); }
  if (['estNights', 'estRate', 'estFills', 'estFuel'].includes(ev.target.id)) estTyped.add(ev.target.id);
  if (EST_SAVED[ev.target.id]) { S()[EST_SAVED[ev.target.id]] = Number(ev.target.value); save(); }
  if (ev.target.id === 'estJob' && ev.target.value) pick('estGen', Number(ev.target.value));
  if (ev.target.id === 'estGen') syncJob();
  if (ev.target.id === 'estGen' || (ev.target.id === 'estJob' && ev.target.value)) { S().genPct = Number($('#estGen').value); save(); }
  calcEst();
});
// random 1-30 days; nights and refills follow, chosen rates are kept
$('#estRandom').onclick = () => { const old = Number($('#estDays').value); let d; do { d = 1 + Math.floor(Math.random() * 30); } while (d === old);
  estTyped.delete('estNights'); estTyped.delete('estFills'); pick('estDays', d); calcEst(); };
$('#estReset').onclick = () => { estTyped.clear(); $('#estTrip').value = '6'; for (const [id, v] of Object.entries(EST_START)) pick(id, v); calcEst(); };

/* ---------- settings ---------- */
const setF = $('#setForm').elements;
function renderSet(){
  for (const k of ['name','car','fuelPlace','fuelAmt']) setF[k].value = S()[k] ?? '';
  setF.autoLedger.checked = !!S().autoLedger;
  const book = [...hotelBook().entries()].sort((a, b) => b[1].n - a[1].n);
  $('#hotelList').innerHTML = book.length ? book.map(([n, h]) => `<div><span>${esc(n)} <small>${esc(h.place || '')} · ${h.n} ครั้ง</small></span><b>${fmt(h.price)}</b><button class="x" data-hide="${esc(n)}" aria-label="ซ่อน">×</button></div>`).join('')
    : '<p class="hint">ยังไม่มี</p>';
}
$('#setForm').oninput = () => {
  for (const k of ['name','car','fuelPlace']) S()[k] = setF[k].value.trim();
  S().fuelAmt = Number(setF.fuelAmt.value) || 0; S().autoLedger = setF.autoLedger.checked;
  save(); $('#who').textContent = S().name;
};
$('#setForm').onchange = ev => { if (ev.target.name === 'autoLedger') { for (const e of db.entries) syncLedger(e); save(); } };
$('#hotelList').onclick = ev => { const b = ev.target.closest('[data-hide]'); if (!b) return; S().hiddenHotels.push(b.dataset.hide); save(); renderSet(); };

$('#backup').onclick = () => download(new Blob([JSON.stringify(db, null, 1)], { type: 'application/json' }), `hotelclaim-backup-${today()}.json`);
$('#restore').onchange = async ev => {
  const f = ev.target.files[0]; ev.target.value = ''; if (!f) return;
  try { const d = JSON.parse(await f.text()); if (!Array.isArray(d.entries)) throw 0;
    if (!await ask(`กู้คืนจากไฟล์ ${esc(f.name)}? (${d.entries.length} รายการ — ข้อมูลในแอปตอนนี้จะถูกแทนที่)`, 'กู้คืน')) return;
    localStorage.setItem(KEY, JSON.stringify(d)); db = load(); render(); toast('กู้คืนแล้ว');
  } catch { toast('ไฟล์ไม่ถูกต้อง'); }
};

/* ---------- Excel export (layout of เบิกค่าโรงแรม_Y2026) ---------- */
const FONT = { name: 'Angsana New', size: 16 };
const THIN = { style: 'thin' }, BOX = { top: THIN, left: THIN, bottom: THIN, right: THIN };
const NUM = '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)', DATE = '[$-409]d\\-mmm\\-yy;@';
const YELLOW = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
const xd = k => { const [y, m, d] = k.split('-').map(Number); return new Date(Date.UTC(y, m-1, d)); };

function needExcel(){ if (!window.ExcelJS) { toast('โหลดตัวสร้าง Excel ไม่ได้ — ต้องต่อเน็ตครั้งแรก'); return false; } return true; }
function monthSheet(wb, y, m){
  const ws = wb.addWorksheet(MS[m-1], { views: [{ state: 'frozen', ySplit: 1 }] });
  [6.3, 13.3, 24.9, 12, 30.9, 9, 11, 14.6, 11, 11, 4.3, 9.1].forEach((w, i) => ws.getColumn(i + 1).width = w);
  const head = ['ลำดับ','วันที่ในใบเสร็จรับเงิน / บิลเงินสด','ชื่อโรงแรม','สถานที่','รายละเอียด','จำนวน (คืน)','ราคา/คืน','รวมทั้งหมด (บาท)','ส่งเบิก','ได้รับเงิน'];
  const r1 = ws.getRow(1); r1.height = 69.75;
  head.forEach((h, i) => { const c = r1.getCell(i + 1); c.value = h; c.font = { ...FONT, bold: true }; c.border = BOX;
    c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }; });
  const list = monthEntries(mkey(y, m)), last = Math.max(14, list.length + 1);
  for (let r = 2; r <= last; r++) {
    const e = list[r - 2], row = ws.getRow(r);
    for (let c = 1; c <= 10; c++) { const cell = row.getCell(c); cell.font = FONT; cell.border = BOX; if (e && e.paid) cell.fill = YELLOW; } // yellow = paid rows only
    row.getCell(8).value = { formula: `F${r}*G${r}`, result: e ? total(e) : 0 };
    [2, 9, 10].forEach(c => { row.getCell(c).numFmt = DATE; row.getCell(c).alignment = { horizontal: 'center' }; });
    [7, 8].forEach(c => row.getCell(c).numFmt = NUM);
    row.getCell(1).alignment = row.getCell(6).alignment = { horizontal: 'center' };
    row.getCell(7).alignment = { horizontal: 'right' };
    if (!e) continue;
    row.getCell(1).value = r - 1;
    if (e.date) row.getCell(2).value = xd(e.date);
    row.getCell(3).value = e.name || null; row.getCell(4).value = e.place || null; row.getCell(5).value = e.detail || null;
    row.getCell(6).value = e.qty; row.getCell(7).value = e.price;
    if (e.sent) row.getCell(9).value = xd(e.sent);
    if (e.paid) row.getCell(10).value = xd(e.paid);
  }
  ws.getCell('L2').value = 'Remark ;  ทำเครื่องหมาย / เมื่อทำรายการเสร็จเรียบร้อยแล้ว';
  ws.getCell('L2').font = { name: 'Tahoma', size: 11 };
  const s = sums(list), t = last + 2, rng = c => `${c}2:${c}${last}`;
  const lines = [
    ['รวม', `SUM(${rng('H')})`, s.all, true],
    ['ส่งเบิกแล้ว', `SUMIFS(${rng('H')},${rng('I')},"<>")`, s.sent + s.paid],
    ['ได้รับเงินแล้ว', `SUMIFS(${rng('H')},${rng('J')},"<>")`, s.paid],
    ['ค้างรับ', `H${t}-H${t + 2}`, s.all - s.paid, true],
  ];
  lines.forEach(([lbl, f, v, bold], i) => {
    const row = ws.getRow(t + i);
    row.getCell(7).value = lbl; row.getCell(7).font = { ...FONT, bold: !!bold }; row.getCell(7).alignment = { horizontal: 'right' };
    row.getCell(8).value = { formula: f, result: v }; row.getCell(8).numFmt = NUM; row.getCell(8).font = { ...FONT, bold: !!bold };
    if (i === 0) row.getCell(8).border = { top: THIN, bottom: { style: 'double' } };
  });
  ws.pageSetup = { orientation: 'landscape', paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0, printArea: `A1:J${t + 3}` };
  return ws;
}
function dataSheet(wb){
  const ws = wb.addWorksheet('Data');
  [10, 12.9, 14, 34, 9, 2.7, 12].forEach((w, i) => ws.getColumn(i + 1).width = w);
  const K = { name: 'Kanit', size: 14 };
  const h = ws.getRow(2); h.height = 31.95;
  [['A','รายการ'],['B','Date'],['C','เบิกน้ำมัน/เติมน้ำมัน'],['D','หมายเหตุ'],['G','กำไรสะสม']].forEach(([c, v]) => {
    const cell = ws.getCell(`${c}2`); cell.value = v; cell.font = { ...K, size: 16 }; cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }; });
  ledgerSorted().forEach((l, i) => {
    const r = i + 3, row = ws.getRow(r);
    row.getCell(1).value = i + 1;
    row.getCell(2).value = l.date ? xd(l.date) : (l.note || null); row.getCell(2).numFmt = 'd/m/yy';
    row.getCell(3).value = l.amt; row.getCell(3).numFmt = '#,##0;[Red]-#,##0';
    row.getCell(4).value = l.note || null;
    row.getCell(7).value = { formula: r === 3 ? 'C3' : `G${r - 1}+C${r}`, result: l._bal }; row.getCell(7).numFmt = '#,##0;[Red]-#,##0';
    for (const c of [1, 2, 3, 4, 7]) row.getCell(c).font = K;
    row.getCell(1).alignment = row.getCell(2).alignment = { horizontal: 'center' };
  });
  return ws;
}
async function exportXlsx(months, name){
  if (!needExcel()) return;
  const wb = new ExcelJS.Workbook(); wb.creator = S().name || 'เบิกค่าโรงแรม';
  for (const m of months) monthSheet(wb, cur.y, m);
  dataSheet(wb);
  const idx = months.indexOf(cur.m); wb.views = [{ activeTab: idx >= 0 ? idx : 0 }];
  download(new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), name);
  toast('Export แล้ว · ' + name);
}
const fileBase = () => `เบิกค่าโรงแรม_Y${cur.y}${S().name ? '_' + S().name : ''}`;
$('#exportYear').onclick = () => exportXlsx([1,2,3,4,5,6,7,8,9,10,11,12], `${fileBase()}.xlsx`);
$('#exportMonth').onclick = () => exportXlsx([cur.m], `${fileBase()}_${MS[cur.m-1].replace(/\./g, '')}.xlsx`);

/* ---------- Excel import ---------- */
const MNORM = MS.map(s => s.replace(/\./g, ''));
function cellVal(c){ let v = c.value;
  if (v && typeof v === 'object' && !(v instanceof Date)) v = v.result ?? (v.richText ? v.richText.map(t => t.text).join('') : v.text ?? null);
  return v; }
const asKey = v => v instanceof Date ? `${v.getUTCFullYear()}-${pad(v.getUTCMonth()+1)}-${pad(v.getUTCDate())}` : '';
const asStr = v => v == null ? '' : v instanceof Date ? asKey(v) : String(v).trim();
function guessType(name){ if (OTHER_ITEMS.includes(name) || /^(ตรวจสุขภาพ|ซ่อมบำรุง)/.test(name)) return 'other'; if (/^car$/i.test(name)) return 'car'; if (/^น้ำมัน/.test(name)) return 'fuel'; return 'hotel'; }
async function importBuf(buf, fname = ''){
  if (!needExcel()) return;
  const wb = new ExcelJS.Workbook(); await wb.xlsx.load(buf);
  const found = [], ledger = [];
  let year = Number((fname.match(/Y(\d{4})/) || [])[1]) || 0;
  const years = {};
  wb.eachSheet(ws => {
    const m = MNORM.indexOf(ws.name.replace(/[.\s]/g, ''));
    if (m >= 0 && /ลำดับ/.test(asStr(cellVal(ws.getCell('A1'))))) {
      const rows = [];
      for (let r = 2; r <= ws.rowCount; r++) {
        const g = c => cellVal(ws.getRow(r).getCell(c));
        const name = asStr(g(3)); if (!name) continue;
        const date = asKey(g(2)); if (date) years[date.slice(0, 4)] = (years[date.slice(0, 4)] || 0) + 1;
        const qty = Number(g(6)), price = Number(g(7)), tot = Number(g(8));
        rows.push({ type: guessType(name), date, name: name === 'car' ? 'Car' : name, place: asStr(g(4)), detail: asStr(g(5)),
          qty: qty || (price ? 1 : 1), price: price || (qty ? tot / qty : tot) || 0, sent: asKey(g(9)), paid: asKey(g(10)) });
      }
      found.push({ m: m + 1, rows });
    }
    if (/^data$/i.test(ws.name)) {
      let lastDate = '';
      for (let r = 3; r <= ws.rowCount; r++) {
        const b = cellVal(ws.getRow(r).getCell(2)), amt = Number(cellVal(ws.getRow(r).getCell(3)));
        if (!amt) continue;
        lastDate = asKey(b) || lastDate; // แถวที่ไม่มีวันที่ (เช่น "กิน") ใช้วันที่ของแถวก่อนหน้า
        ledger.push({ date: lastDate, note: b instanceof Date ? asStr(cellVal(ws.getRow(r).getCell(4))) : asStr(b), amt });
      }
    }
  });
  if (!found.length) { toast('ไม่พบแท็บเดือน (ม.ค.–ธ.ค.) ในไฟล์นี้'); return; }
  if (!year) year = Number(Object.entries(years).sort((a, b) => b[1] - a[1])[0]?.[0]) || cur.y;
  const n = found.reduce((a, f) => a + f.rows.length, 0);
  if (!await ask(`นำเข้า ${n} รายการ จาก ${found.length} แท็บเดือน ปี ${year + 543}${ledger.length ? ` + บัญชีน้ำมัน ${ledger.length} รายการ` : ''}<br><small>เดือนที่มีในไฟล์จะแทนที่ข้อมูลเดือนเดียวกันในแอป</small>`, 'นำเข้า')) return;
  let seq = Date.now();
  for (const f of found) {
    const k = mkey(year, f.m);
    const gone = new Set(db.entries.filter(e => e.month === k).map(e => e.id));
    db.entries = db.entries.filter(e => e.month !== k);
    db.ledger = db.ledger.filter(l => !gone.has(l.src));
    for (const r of f.rows) db.entries.push({ id: uid(), seq: seq++, month: k, from: '', to: '', cfrom: '', cto: '', ...r });
  }
  if (ledger.length) {
    db.ledger = db.ledger.filter(l => !l.xlsx);
    for (const l of ledger) db.ledger.push({ id: uid(), seq: seq++, xlsx: true, manual: true, ...l });
  }
  // ค่าเดินทาง/น้ำมันในไฟล์เดิมลงบัญชีน้ำมันด้วยมือแล้ว — ไม่สร้างซ้ำอัตโนมัติ
  for (const e of db.entries) if (e.paid && (e.type === 'car' || e.type === 'fuel') && ledger.length && e.month.startsWith(year + '-')) e.noLedger = true;
  db.ledger = db.ledger.filter(l => !l.src || !db.entries.find(e => e.id === l.src)?.noLedger);
  save(); cur.y = year; render(); toast(`นำเข้าแล้ว ${n} รายการ`);
}
if (window.SEED_DATA) $('#seedInfo').textContent = `ไฟล์ ${SEED_DATA.source}: ${SEED_DATA.entries.length} รายการ + บัญชีน้ำมัน ${SEED_DATA.ledger.length} รายการ — โหลดให้อัตโนมัติครั้งแรกที่เปิดแอป · รายการที่เพิ่มในแอปเองจะไม่ถูกลบ`;
else $('#loadSeed').hidden = true;
$('#loadSeed').onclick = async () => {
  if (!await ask(`ดึงข้อมูลจาก ${esc(SEED_DATA.source)} อีกครั้ง?<br><small>รายการเดิมจากไฟล์นี้จะถูกแทนที่ด้วยค่าจากไฟล์ (ถ้าเคยแก้ในแอปจะกลับเป็นค่าในไฟล์) — รายการที่เพิ่มในแอปเองยังอยู่</small>`, 'ดึงข้อมูล')) return;
  const r = mergeSeed(db); S().seedLoaded = SEED_DATA.version || 1; save(); cur.y = SEED_DATA.year; render(); toast(`ดึงแล้ว ${r.n} รายการ + บัญชีน้ำมัน ${r.l} รายการ`);
};
$('#importXlsx').onchange = async ev => { const f = ev.target.files[0]; ev.target.value = ''; if (!f) return;
  try { await importBuf(await f.arrayBuffer(), f.name); } catch (err) { console.error(err); toast('อ่านไฟล์ไม่ได้: ' + err.message); } };

/* ---------- helpers ---------- */
function esc(s){ return String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }
function download(blob, name){ const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
  document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000); }
function ask(html, okText = 'ยืนยัน'){
  return new Promise(res => { const d = $('#ask'); $('#askMsg').innerHTML = html; $('#askOk').textContent = okText;
    d.onclose = () => res(d.returnValue === 'ok'); d.returnValue = ''; d.showModal(); });
}
let tt; function toast(msg){ const t = $('#toast'); t.textContent = msg; t.classList.add('show'); clearTimeout(tt); tt = setTimeout(() => t.classList.remove('show'), 2600); }

render();
if ('serviceWorker' in navigator && location.protocol !== 'file:') navigator.serviceWorker.register('sw.js').catch(() => {});
