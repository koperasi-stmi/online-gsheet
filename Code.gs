/* Database Koperasi di Google Sheet. Tempel di Extensions > Apps Script, jalankan siapkan(), lalu Deploy sebagai Web app. */
const TAHUN_AWAL = 2026;
const KOLOM = {
  Anggota: ['no_anggota','nama','aktif','pin','pin_hash'],
  Pengurus: ['email','nama','peran','password','pass_hash'],
  SaldoAwal: ['tahun','no_anggota','pokok','wajib','sukarela','khusus','sisa_pinjaman','saham'],
  Transaksi: ['id','tanggal','periode','jenis','jumlah','no_bukti','catatan','membatalkan_id','anggota_id','sumber','izin_minus_alasan','dicatat_oleh','waktu'],
  Periode: ['periode','status'],
  Isian: ['tahun','kunci','nilai','teks']
};
const EFEK = {pokok:['pokok',1], wajib:['wajib',1], khusus:['khusus',1], sukarela_setor:['sukarela',1], sukarela_ambil:['sukarela',-1], pinjaman_baru:['sisa_pinjaman',1], angsuran:['sisa_pinjaman',-1], jasa_pinjaman:null};

const ss = () => SpreadsheetApp.getActiveSpreadsheet();
function onOpen() { SpreadsheetApp.getUi().createMenu('Koperasi').addItem('Amankan PIN & password', 'amankan').addToUi(); }
function lembar(nama) {
  let s = ss().getSheetByName(nama);
  if (!s) {
    const h = KOLOM[nama.split('_')[0]];
    s = ss().insertSheet(nama); s.getRange('A:Z').setNumberFormat('@'); s.appendRow(h); s.setFrozenRows(1);
  }
  return s;
}
function siapkan() {
  ['Anggota','Pengurus','SaldoAwal','Periode','Isian','Transaksi_' + TAHUN_AWAL].forEach(lembar);
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('rahasia')) p.setProperty('rahasia', Utilities.getUuid() + Utilities.getUuid());
  amankan();
}
function baca(nama) {
  const s = ss().getSheetByName(nama); if (!s) return [];
  const v = s.getDataRange().getValues(), h = v.shift();
  return v.filter(r => r[0] !== '').map((r, i) => {
    const o = {_baris: i + 2};
    h.forEach((k, j) => o[k] = r[j] instanceof Date ? Utilities.formatDate(r[j], Session.getScriptTimeZone(), 'yyyy-MM-dd') : r[j]);
    return o;
  });
}
function tambah(nama, rows) {
  if (!rows.length) return;
  const s = lembar(nama), h = KOLOM[nama.split('_')[0]];
  const v = rows.map(o => h.map(k => o[k] == null ? '' : String(o[k])));
  const r = s.getRange(s.getLastRow() + 1, 1, v.length, h.length); r.setNumberFormat('@'); r.setValues(v);
}
const hex = b => b.map(x => ((x + 256) % 256).toString(16).padStart(2, '0')).join('');
const rahasia = () => PropertiesService.getScriptProperties().getProperty('rahasia');
const tanda = t => hex(Utilities.computeHmacSha256Signature(t, rahasia()));
function amankan() {
  [['Anggota','pin','pin_hash', r => 'a' + String(r.no_anggota).padStart(3, '0'), v => 'kop-' + v.toUpperCase()],
   ['Pengurus','password','pass_hash', r => String(r.email).toLowerCase(), v => v]].forEach(([n, asal, ke, id, f]) => {
    const s = lembar(n), h = KOLOM[n];
    baca(n).forEach(r => {
      const v = String(r[asal]).trim(); if (!v) return;
      s.getRange(r._baris, h.indexOf(ke) + 1).setValue(tanda(id(r) + ':' + f(v)));
      s.getRange(r._baris, h.indexOf(asal) + 1).setValue('');
    });
  });
}

/* ---- akun & sesi ---- */
function akun(email) {
  email = String(email).toLowerCase();
  const m = email.match(/^a(\d+)@anggota\./);
  if (m) {
    const a = baca('Anggota').find(x => +x.no_anggota === +m[1] && String(x.aktif) !== 'tidak');
    return a && {email, kunci: 'a' + String(a.no_anggota).padStart(3, '0'), hash: a.pin_hash, anggota: +a.no_anggota};
  }
  const p = baca('Pengurus').find(x => String(x.email).toLowerCase() === email);
  return p && {email, kunci: email, hash: p.pass_hash, nama: p.nama, peran: String(p.peran).toLowerCase()};
}
function masuk(email, password) {
  const c = CacheService.getScriptCache(), k = 'gagal:' + String(email).toLowerCase(), n = +c.get(k) || 0;
  if (n >= 5) throw new Error('Terlalu banyak percobaan. Tunggu 15 menit.');
  const a = akun(email);
  if (!a || !a.hash || tanda(a.kunci + ':' + password) !== a.hash) { c.put(k, String(n + 1), 900); throw new Error('Login salah.'); }
  c.remove(k);
  const isi = Utilities.base64EncodeWebSafe(JSON.stringify({e: a.email, h: a.hash.slice(0, 12), x: Date.now() + 12 * 36e5}));
  return {token: isi + '.' + tanda(isi), user: {id: a.email, email: a.email}};
}
function sesi(token) {
  const [isi, t] = String(token || '').split('.');
  if (!isi || tanda(isi) !== t) throw new Error('SESI');
  const d = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(isi)).getDataAsString()), a = akun(d.e);
  if (d.x < Date.now() || !a || a.hash.slice(0, 12) !== d.h) throw new Error('SESI');
  return a;
}

/* ---- perhitungan ---- */
const tahunKini = () => Math.max(TAHUN_AWAL, new Date().getFullYear());
const semuaTahun = () => { const t = []; for (let y = TAHUN_AWAL; y <= tahunKini(); y++) t.push(y); return t; };
function trx() {
  const nama = {}; baca('Anggota').forEach(a => nama[+a.no_anggota] = {no_anggota: +a.no_anggota, nama: a.nama});
  return semuaTahun().reduce((all, y) => all.concat(baca('Transaksi_' + y)), []).map(t => Object.assign(t, {
    id: +t.id, jumlah: +t.jumlah, anggota_id: +t.anggota_id, membatalkan_id: t.membatalkan_id === '' ? null : +t.membatalkan_id,
    anggota: nama[+t.anggota_id] || null}));
}
/* saldo awal tahun = isian di SaldoAwal; kalau tidak ada, saldo akhir tahun sebelumnya */
function saldo(T) {
  const A = baca('Anggota').filter(a => String(a.aktif) !== 'tidak'), S = baca('SaldoAwal'), hasil = [], akhir = {};
  semuaTahun().forEach(y => {
    const delta = {};
    T.filter(t => +String(t.periode).slice(0, 4) === y).forEach(t => {
      const e = EFEK[t.jenis]; if (!e) return;
      const d = delta[t.anggota_id] = delta[t.anggota_id] || {};
      d[e[0]] = (d[e[0]] || 0) + e[1] * (t.membatalkan_id ? -1 : 1) * t.jumlah;
    });
    A.forEach(a => {
      const no = +a.no_anggota, s = S.find(x => +x.tahun === y && +x.no_anggota === no), awal = s || akhir[no], d = delta[no] || {};
      const r = {anggota_id: no, no_anggota: no, nama: a.nama, tahun: y};
      ['pokok','wajib','sukarela','khusus','sisa_pinjaman'].forEach(k => r[k] = awal || delta[no] ? (+(awal && awal[k]) || 0) + (d[k] || 0) : null);
      r.saham = s && s.saham !== '' ? +s.saham : null;
      if (r.pokok !== null) akhir[no] = r;
      hasil.push(r);
    });
  });
  return hasil;
}
function periode() {
  const tutup = {}; baca('Periode').forEach(p => tutup[String(p.periode).slice(0, 7)] = p.status);
  return semuaTahun().reduce((o, y) => o.concat(Array.from({length: 12}, (_, i) => { const m = y + '-' + String(i + 1).padStart(2, '0'); return {periode: m + '-01', status: tutup[m] || 'terbuka'}; })), []);
}

/* ---- baca & tulis ---- */
function ambil(a, tabel) {
  if (tabel === 'pengurus') return a.anggota ? [] : [{nama: a.nama, peran: a.peran}];
  if (a.anggota) throw new Error('Tidak diizinkan.');
  if (tabel === 'anggota') return baca('Anggota').map(x => ({id: +x.no_anggota, no_anggota: +x.no_anggota, nama: x.nama, aktif: String(x.aktif) !== 'tidak'}));
  if (tabel === 'transaksi') return trx();
  if (tabel === 'v_saldo_anggota') return saldo(trx());
  if (tabel === 'periode') return periode();
  if (tabel === 'laporan_isian') return baca('Isian').map(r => ({tahun: +r.tahun, kunci: r.kunci, nilai: r.nilai === '' ? null : +r.nilai, teks: r.teks || null}));
  throw new Error('Tabel tidak dikenal.');
}
const bendahara = a => { if (a.anggota || a.peran !== 'bendahara') throw new Error('Hanya bendahara yang boleh mengubah data.'); };
const nomorBaru = () => { const p = PropertiesService.getScriptProperties(); let n = +p.getProperty('nomor') || 0; if (!n) n = trx().reduce((m, t) => Math.max(m, t.id), 0); p.setProperty('nomor', String(n + 1)); return n + 1; };
function simpanTrx(a, rows) {
  bendahara(a);
  const T = trx(), S = saldo(T), P = periode(), baru = [];
  rows.forEach(r => {
    const y = +String(r.periode).slice(0, 4), jumlah = Math.round(+r.jumlah), no = +r.anggota_id;
    if (!(jumlah > 0) || !(r.jenis in EFEK) || !/^\d{4}-\d\d-\d\d$/.test(r.tanggal)) throw new Error('Isian transaksi tidak sah.');
    const p = P.find(x => x.periode === r.periode);
    if (!p) throw new Error('Periode di luar tahun buku.');
    if (p.status !== 'terbuka') throw new Error('Bulan ' + r.periode.slice(0, 7) + ' sudah ditutup.');
    const s = S.find(x => x.tahun === y && x.no_anggota === no);
    if (!s) throw new Error('Anggota tidak ditemukan.');
    const e = EFEK[r.jenis];
    if (e) {
      const nilai = (s[e[0]] || 0) + e[1] * jumlah;
      if (e[0] === 'sisa_pinjaman' && nilai < 0) throw new Error(s.nama + ': angsuran melebihi sisa pinjaman.');
      if (r.jenis === 'sukarela_ambil' && nilai < 0 && !r.izin_minus_alasan) throw new Error(s.nama + ': sukarela menjadi minus. Isi alasan izin.');
      s[e[0]] = nilai;
    }
    baru.push(Object.assign({}, r, {jumlah, anggota_id: no, membatalkan_id: null, dicatat_oleh: a.email, waktu: new Date().toISOString()}));
  });
  baru.forEach(r => r.id = nomorBaru());
  semuaTahun().forEach(y => tambah('Transaksi_' + y, baru.filter(r => +r.periode.slice(0, 4) === y)));
  return baru;
}
function simpanIsian(a, rows) {
  bendahara(a);
  const s = lembar('Isian'), ada = baca('Isian');
  rows.forEach(r => {
    const x = ada.find(o => +o.tahun === +r.tahun && o.kunci === r.kunci);
    if (x) s.getRange(x._baris, 3, 1, 2).setValues([[r.nilai == null ? '' : String(r.nilai), r.teks || '']]);
    else tambah('Isian', [r]);
  });
  return rows;
}
function rpc(a, nama, q) {
  if (nama === 'saldo_saya') return a.anggota ? saldo(trx()).filter(s => s.no_anggota === a.anggota && s.tahun === tahunKini()) : [];
  if (nama === 'transaksi_saya') return trx().filter(t => t.anggota_id === a.anggota && +String(t.periode).slice(0, 4) === tahunKini())
    .sort((x, y) => String(y.tanggal).localeCompare(x.tanggal) || y.id - x.id)
    .map(t => ({tanggal: t.tanggal, jenis: t.jenis, jumlah: t.jumlah, no_bukti: t.no_bukti, pembalik: !!t.membatalkan_id}));
  bendahara(a);
  if (nama === 'batalkan_transaksi') {
    const T = trx(), t = T.find(x => x.id === +q.p_id);
    if (!t || t.membatalkan_id || T.some(x => x.membatalkan_id === t.id)) throw new Error('Transaksi ini tidak bisa dibatalkan.');
    if (periode().find(p => p.periode === t.periode).status !== 'terbuka') throw new Error('Bulannya sudah ditutup.');
    const r = Object.assign({}, t, {id: nomorBaru(), membatalkan_id: t.id, catatan: q.p_alasan, dicatat_oleh: a.email, waktu: new Date().toISOString()});
    tambah('Transaksi_' + String(t.periode).slice(0, 4), [r]);
    return null;
  }
  if (nama === 'tutup_periode') { tambah('Periode', [{periode: q.p, status: 'ditutup'}]); return null; }
  throw new Error('Perintah tidak dikenal.');
}
function doPost(e) {
  const kunci = LockService.getScriptLock();
  let hasil;
  try {
    const q = JSON.parse(e.postData.contents);
    kunci.waitLock(25000);
    let data;
    if (q.aksi === 'daftar') data = baca('Anggota').filter(a => String(a.aktif) !== 'tidak').map(a => ({no_anggota: +a.no_anggota, nama: a.nama}));
    else if (q.aksi === 'masuk') data = masuk(q.email, q.password);
    else {
      const a = sesi(q.token);
      if (q.aksi === 'ambil') data = ambil(a, q.tabel).map(r => { delete r._baris; return r; });
      else if (q.aksi === 'rpc') data = rpc(a, q.nama, q.args || {});
      else if (q.aksi === 'tulis') data = q.tabel === 'transaksi' ? simpanTrx(a, q.rows) : q.tabel === 'laporan_isian' ? simpanIsian(a, q.rows) : null;
      else throw new Error('Perintah tidak dikenal.');
    }
    hasil = {data};
  } catch (err) { hasil = {error: {message: err.message}}; }
  finally { try { kunci.releaseLock(); } catch (x) {} }
  return ContentService.createTextOutput(JSON.stringify(hasil)).setMimeType(ContentService.MimeType.JSON);
}
