(function () {
'use strict';
const $ = s => document.querySelector(s);
const esc = v => String(v == null ? '' : v).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const api = (fn, ...a) => new Promise((ok, no) => google.script.run.withSuccessHandler(ok).withFailureHandler(no)[fn](null, ...a));
const pct = n => (Number(n) || 0).toFixed(1).replace('.', ',') + '%';
const bar = n => `<progress max="100" value="${Number(n) || 0}" style="width:120px"></progress> <b>${pct(n)}</b>`;
const localDate = () => new Date(Date.now() - new Date().getTimezoneOffset() * 6e4).toISOString().slice(0, 10);
const monday = s => { const d = new Date(s + 'T00:00:00Z'); d.setUTCDate(d.getUTCDate() - (d.getUTCDay() + 6) % 7); return d.toISOString().slice(0, 10); };
let data, user, parsed, fProyek = '', fTipe = '';
const root = () => $('#tab-unit');
const fail = e => showStatus(e.message || String(e), true);

async function open(u) {
  user = u; root().innerHTML = '<div class="card">Memuat…</div>';
  try { data = await api('apiProgresData'); list(); }
  catch (e) { root().innerHTML = ''; fail(e); }
}

const latest = id => data.laporan.filter(l => l.UnitID === id).sort((a, b) => b.Minggu.localeCompare(a.Minggu))[0];
const tpl = id => data.template.find(t => t.ID === id);
const cocok = (t, proyek) => t.Proyek.split('|').includes(proyek);
const opsi = (list, semua, pilih) => `<option value="">${semua}</option>` + [...new Set(list)].sort().map(v => `<option${v === pilih ? ' selected' : ''}>${esc(v)}</option>`).join('');

function list() {
  const manager = user.role === 'manager';
  const rows = data.unit.map(x => {
    const l = latest(x.ID), t = tpl(x.TemplateID);
    return `<tr data-p="${esc(x.Proyek)}" data-t="${esc(t && t.Tipe)}"><td>${esc(x.Proyek)}</td><td><b>${esc(x.Nama)}</b></td><td>${esc(t && t.Tipe)}</td><td>${bar(l && l.Total)}</td>
      <td>${l ? esc(l.Minggu) : 'Belum ada'}</td><td>${manager ? '' : `<button class="small" data-id="${esc(x.ID)}">Update</button> `}<button class="small secondary" data-hist="${esc(x.ID)}">Riwayat</button>
      ${manager ? `<button class="small danger" data-del="${esc(x.ID)}">Hapus</button>` : ''}</td></tr>`;
  }).join('');
  root().innerHTML = (manager ? `
    <div class="card"><h3>Tambah unit rumah</h3>
      <label>Proyek</label><select id="uProyek">${data.proyek.map(p => `<option>${esc(p)}</option>`).join('')}</select>
      <label>Tipe rumah</label><select id="uTipe"></select>
      <label>Nama unit (pisahkan dengan koma untuk beberapa unit)</label><input id="uNama" placeholder="A-01, A-02">
      <button id="uAdd">Tambah unit</button></div>
    <div class="card"><h3>RAB upah (acuan penilaian progres)</h3>
      <p>Unduh contoh, isi sesuai proyek, lalu upload. Staff menilai progres tiap pekerjaan berdasarkan bobot dari RAB ini.</p>
      <p><a class="dl" href="contoh-RAB-upah.xlsx" download>Unduh contoh Excel RAB</a></p>
      <ul>${data.template.filter(t => t.Aktif === 'Y' && t.Proyek).map(t => `<li><b>${esc(t.Tipe)}</b> – ${esc(t.Proyek.split('|').join(', '))} <span class="badge">${esc(t.Penanda || 'Awal')}</span> (${t.items.length} pekerjaan${t.Oleh ? ', oleh ' + esc(t.Oleh) : ''})
        ${t.milik ? `<button class="small secondary" data-edit="${esc(t.ID)}">Edit</button> <button class="small danger" data-rab="${esc(t.ID)}">Hapus</button>` : ''}</li>`).join('')}</ul>
      <p>${data.proyek.filter(p => !data.template.some(t => t.Aktif === 'Y' && cocok(t, p))).map(p => `<b>${esc(p)}</b> belum punya RAB.`).join(' ')}</p>
      <h3 id="tJudul">Upload RAB / revisi baru</h3>
      <label>Lokasi proyek (dari Kartu Anggaran)</label><select id="tProyek">${opsi(data.kartu.map(k => k.proyek), 'Pilih lokasi proyek')}</select>
      <label>Tipe bangunan (dari Kartu Anggaran)</label><select id="tTipe"></select>
      <label>Penanda revisi</label><input id="tPenanda" maxlength="60" placeholder="Contoh: kenaikan upah 2027">
      <label>Upload file RAB upah (.xlsx)</label><input id="tFile" type="file" accept=".xlsx,.xls">
      <div id="tInfo"></div><button id="tSave" disabled>Simpan RAB</button> <button id="tBatal" class="secondary" hidden>Batal edit</button></div>` : '') + `
    <div class="card"><h3>Progres unit rumah</h3>
      <label>Lokasi proyek</label><select id="fProyek">${opsi(data.unit.map(x => x.Proyek), 'Semua lokasi', fProyek)}</select>
      <label>Tipe bangunan</label><select id="fTipe">${opsi(data.unit.map(x => (tpl(x.TemplateID) || {}).Tipe).filter(Boolean), 'Semua tipe', fTipe)}</select>
      <p id="fInfo"></p><div style="overflow:auto"><table><thead><tr><th>Proyek</th><th>Unit</th><th>Tipe</th><th>Progres</th><th>Minggu terakhir</th><th></th></tr></thead>
      <tbody>${rows || '<tr><td colspan="6">Belum ada unit. Manager menambahkannya dari menu ini.</td></tr>'}</tbody></table></div></div>
    <div id="uDetail"></div>`;

  root().querySelectorAll('[data-id]').forEach(b => b.onclick = () => form(b.dataset.id, localDate()));
  root().querySelectorAll('[data-hist]').forEach(b => b.onclick = () => history(b.dataset.hist));
  const saring = () => {
    fProyek = $('#fProyek').value; fTipe = $('#fTipe').value;
    let n = 0;
    root().querySelectorAll('tr[data-p]').forEach(r => {
      r.hidden = !!((fProyek && r.dataset.p !== fProyek) || (fTipe && r.dataset.t !== fTipe));
      if (!r.hidden) n++;
    });
    $('#fInfo').textContent = `${n} dari ${data.unit.length} unit ditampilkan.`;
    $('#uDetail').innerHTML = '';
  };
  $('#fProyek').onchange = $('#fTipe').onchange = saring; saring();
  if (!manager) return;
  const fill = () => $('#uTipe').innerHTML = data.template.filter(t => t.Aktif === 'Y' && cocok(t, $('#uProyek').value))
    .reverse().map(t => `<option value="${esc(t.ID)}">${esc(t.Tipe)} – ${esc(t.Penanda || 'Awal')}</option>`).join('') || '<option value="">Tidak ada tipe untuk proyek ini</option>';
  $('#uProyek').onchange = fill; fill();
  $('#uAdd').onclick = e => save(e.target, 'apiAddUnit', { proyek: $('#uProyek').value, template: $('#uTipe').value, nama: $('#uNama').value });
  root().querySelectorAll('[data-del]').forEach(b => b.onclick = () => confirm('Hapus unit ini dari daftar?') && save(b, 'apiHapusUnit', b.dataset.del));
  $('#tFile').onchange = readExcel;
  let edit = null;
  const isiTipe = pilih => $('#tTipe').innerHTML = opsi(data.kartu.filter(k => k.proyek === $('#tProyek').value).map(k => k.tipe), 'Pilih tipe', pilih);
  $('#tProyek').onchange = () => isiTipe(); isiTipe();
  root().querySelectorAll('[data-rab]').forEach(b => b.onclick = () => confirm('Hapus RAB ini? Unit yang sudah memakainya tetap bisa diisi progresnya.') && save(b, 'apiHapusRab', b.dataset.rab));
  root().querySelectorAll('[data-edit]').forEach(b => b.onclick = () => {
    const t = tpl(b.dataset.edit);
    edit = t.ID; parsed = null; $('#tFile').value = ''; $('#tInfo').textContent = 'File Excel boleh dikosongkan jika isi RAB tidak diubah.';
    for (const [id, v] of [['#tProyek', t.Proyek], ['#tTipe', t.Tipe]]) {
      if (id === '#tTipe') isiTipe(v);
      if (![...$(id).options].some(o => o.value === v)) $(id).add(new Option(v, v));
      $(id).value = v;
    }
    $('#tPenanda').value = t.Penanda; $('#tPenanda').maxLength = 100;
    $('#tJudul').textContent = 'Edit RAB ' + t.Tipe; $('#tSave').disabled = false; $('#tBatal').hidden = false;
    $('#tJudul').scrollIntoView();
  });
  $('#tBatal').onclick = () => open(user);
  $('#tSave').onclick = e => {
    const d = { id: edit, proyek: $('#tProyek').value, tipe: $('#tTipe').value, penanda: $('#tPenanda').value, items: parsed };
    if (!d.proyek || !d.tipe) return fail(new Error('Pilih lokasi proyek dan tipe bangunan.'));
    save(e.target, edit ? 'apiEditRab' : 'apiSaveTemplate', d);
  };
}

async function save(btn, fn, ...args) {
  btn.disabled = true;
  try { await api(fn, ...args); showStatus('Tersimpan.'); await open(user); }
  catch (e) { btn.disabled = false; fail(e); }
}

function loadXlsx() {
  return window.XLSX ? Promise.resolve() : new Promise((ok, no) => {
    const s = document.createElement('script');
    s.src = 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
    s.onload = ok; s.onerror = () => no(new Error('Pembaca Excel gagal dimuat. Periksa koneksi.'));
    document.head.appendChild(s);
  });
}

// Membaca tabel: NO. | URAIAN PEKERJAAN | VOLUME | SATUAN | HARGA SATUAN | HARGA TOTAL | PERSENTASE PEKERJAAN
// Format lama (VOL. | HARGA UPAH | TOTAL HARGA) tetap bisa dibaca.
function parseRab(rows) {
  const up = v => String(v == null ? '' : v).trim().toUpperCase();
  const h = rows.findIndex(r => r.some(c => up(c) === 'URAIAN PEKERJAAN'));
  if (h < 0) throw new Error('Kolom "URAIAN PEKERJAAN" tidak ditemukan.');
  const head = Array.from(rows[h], up);
  const col = re => head.findIndex(c => re.test(c));
  const cNo = col(/^NO/), cName = col(/^URAIAN/), cVol = col(/^VOL/), cPrice = col(/^HARGA (SATUAN|UPAH)/),
    cTot = col(/TOTAL/), cPct = col(/^(PERSEN|BOBOT)/);
  if (cNo < 0 || cVol < 0 || cTot < 0) throw new Error('Kolom NO., VOLUME, atau HARGA TOTAL tidak ditemukan.');
  const items = [], persen = []; let group = '', parent = '';
  for (let i = h + 1; i < rows.length; i++) {
    const r = rows[i] || [], no = up(r[cNo]), name = String(r[cName] || '').trim();
    if (no.startsWith('JUMLAH')) break;
    if (!name) continue;
    const child = name.startsWith('-'), empty = !r[cVol] && !r[cTot] && !r[cPct];
    if (empty && /^[IVXL]+$/.test(no)) { group = name; parent = ''; continue; }
    if (empty && !child && String((rows[i + 1] || [])[cName] || '').trim().startsWith('-')) { parent = name; continue; }
    if (!child) parent = '';
    items.push({ kelompok: group, nama: child ? parent + ' - ' + name.replace(/^-\s*/, '') : name, bobot: Number(r[cTot]) || (Number(r[cVol]) || 0) * (Number(r[cPrice]) || 0) });
    persen.push(Number(r[cPct]) || 0);
  }
  // Tanpa harga sama sekali: pakai kolom persentase sebagai bobot.
  if (!items.some(x => x.bobot > 0)) items.forEach((x, i) => x.bobot = persen[i]);
  if (!items.some(x => x.bobot > 0)) throw new Error('Harga total dan persentase kosong, bobot tidak bisa dihitung.');
  return items;
}

async function readExcel(e) {
  parsed = null; $('#tSave').disabled = true;
  try {
    await loadXlsx();
    const wb = XLSX.read(await e.target.files[0].arrayBuffer());
    let err;
    for (const n of wb.SheetNames) {
      try { parsed = parseRab(XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1 })); break; } catch (x) { err = x; }
    }
    if (!parsed) throw err;
    const total = parsed.reduce((s, x) => s + x.bobot, 0);
    $('#tInfo').textContent = `${parsed.length} pekerjaan terbaca, total upah Rp ${Math.round(total).toLocaleString('id-ID')}.`;
    $('#tSave').disabled = false;
  } catch (x) { $('#tInfo').textContent = ''; fail(x); }
}

// Staff: isi persentase kumulatif tiap pekerjaan untuk satu minggu.
function form(id, date) {
  const x = data.unit.find(u => u.ID === id), t = tpl(x.TemplateID), week = monday(date);
  const prev = data.laporan.filter(l => l.UnitID === id && l.Minggu <= week).sort((a, b) => b.Minggu.localeCompare(a.Minggu))[0];
  const val = prev ? prev.nilai : [];
  let group = null;
  $('#uDetail').innerHTML = `<div class="card"><h3>Progres mingguan ${esc(x.Nama)} (${esc(t.Tipe)})</h3>
    <label>Tanggal pengecekan (minggu mulai ${esc(week)})</label><input type="date" id="pDate" value="${date}" max="${localDate()}">
    <p>Isi persentase selesai sampai minggu ini (0–100). Angka minggu sebelumnya sudah terisi.</p>
    <table><tbody>${t.items.map((it, i) => (it.kelompok !== group ? `<tr><th colspan="3">${esc(group = it.kelompok)}</th></tr>` : '') +
      `<tr><td>${esc(it.nama)}</td><td>${it.bobot ? 'bobot ' + pct(it.bobot * 100) : 'tanpa bobot'}</td>
       <td><input class="pVal" type="number" min="0" max="100" step="any" value="${val[i] || 0}" style="width:90px" aria-label="${esc(it.nama)}"></td></tr>`).join('')}</tbody></table>
    <p>Total: <span id="pTotal"></span></p><label>Catatan</label><textarea id="pNote">${prev && prev.Minggu === week ? esc(prev.Catatan) : ''}</textarea>
    <button id="pSave">Simpan progres minggu ini</button></div>`;
  const values = () => [...root().querySelectorAll('.pVal')].map(i => Number(i.value) || 0);
  const total = () => $('#pTotal').innerHTML = bar(values().reduce((s, v, i) => s + v * t.items[i].bobot, 0));
  root().querySelectorAll('.pVal').forEach(i => i.oninput = total); total();
  $('#pDate').onchange = e => e.target.value && form(id, e.target.value);
  $('#pSave').onclick = e => save(e.target, 'apiSaveProgresUnit', { unit: id, tanggal: date, nilai: values(), catatan: $('#pNote').value });
  $('#uDetail').scrollIntoView();
}

function history(id) {
  const rows = data.laporan.filter(l => l.UnitID === id).sort((a, b) => a.Minggu.localeCompare(b.Minggu));
  const x = data.unit.find(u => u.ID === id), t = tpl(x.TemplateID);
  const rinci = rows.slice().reverse().map(l => `<details><summary>Rincian minggu ${esc(l.Minggu)} (${pct(l.Total)})</summary><table><tbody>${
    t.items.map((it, i) => `<tr><td>${esc(it.kelompok)}</td><td>${esc(it.nama)}</td><td>${pct(l.nilai[i])}</td></tr>`).join('')}</tbody></table></details>`).join('');
  $('#uDetail').innerHTML = `<div class="card"><h3>Riwayat ${esc(x.Nama)} (${esc(t.Tipe)})</h3><div style="overflow:auto"><table>
    <thead><tr><th>Minggu</th><th>Prestasi minggu ini</th><th>Akumulasi</th><th>Oleh</th><th>Catatan</th></tr></thead><tbody>${
    rows.map((l, i) => `<tr><td>${esc(l.Minggu)}</td><td>${pct(l.Total - (i ? rows[i - 1].Total : 0))}</td><td>${bar(l.Total)}</td><td>${esc(l.Oleh)}</td><td>${esc(l.Catatan)}</td></tr>`).join('') ||
    '<tr><td colspan="5">Belum ada laporan.</td></tr>'}</tbody></table></div>${rinci}</div>`;
  $('#uDetail').scrollIntoView();
}

window.ProgresUnit = { open, parseRab, reset() { data = null; root().innerHTML = ''; } };
})();
