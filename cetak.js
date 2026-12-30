/* Cetak PDF kertas folio (21,5 x 33 cm), susunan mengikuti sheet di 2026.xlsm.
   Angka realisasi diambil dari database (transaksi + Isian laporan), sama dengan tab Laporan. */
(function () {
  const W = 215, H = 330;
  const NAMA = "KOPERASI GURU & KARYAWAN STM ISLAM BLITAR";
  const TTD = [["Pengawas 1", "Arwani Ma'ruf, S.Kom."], ["Pengawas 2", "Desinta Wulandari, S.Pd."], ["Ketua", "Erlianto Basuki, S.Pd.", "ttd.ketua"], ["Bendahara", "Fera Yesima", "ttd.bend"], ["Sekretaris", "Restu Kurniasari, S.Pd."]];

  /* ---- Angka rencana: bawaan dari sheet INPUT 2026, bisa diubah di tab Isian laporan ---- */
  const HR = [["pembina", "Pembina", 150000], ["ketua", "Ketua", 250000], ["sek", "Sekretaris", 200000], ["bend", "Bendahara", 200000], ["pbend", "Pembantu Bendahara", 100000], ["pumum", "Pembantu Umum", 300000], ["kar1", "Karyawan (I)", 500000], ["kar2", "Karyawan (II)", 500000], ["peng1", "Pengawas 1", 150000], ["peng2", "Pengawas 2", 150000]];
  const RENC = [
    ["rp.peserta", "Jumlah peserta (orang)", 170],
    ["rp.rk_trans", "RAPB: transport per peserta", 60000], ["rp.rk_kons", "RAPB: konsumsi per peserta", 40000], ["rp.rk_adm", "RAPB: administrasi/foto copy", 2000000],
    ["rp.rat_trans", "RAT: transport per peserta", 60000], ["rp.rat_kons", "RAT: konsumsi per peserta", 40000], ["rp.rat_adm", "RAT: administrasi/foto copy", 2000000], ["rp.rat_und", "RAT: transport undangan", 500000],
    ["rp.rapat", "Biaya rapat pengurus per bulan", 100000], ["rp.lembur", "Konsumsi lembur per bulan", 70000],
    ...HR.map(h => ["rp.hr_" + h[0], "HR " + h[1] + " per bulan", h[2]]),
    ["rp.thr", "THR per orang", 300000], ["rp.tat", "Tunjangan akhir tahun (total)", 25000000], ["rp.atk", "Beban ATK", 1000000],
    ["rp.dinas", "Pembinaan Dinas Koperasi dan Dekopin", 900000], ["rp.door_n", "Jumlah doorprize (buah)", 50], ["rp.door_h", "Harga satu doorprize", 60000],
    ["rl.pajak_renc", "Rencana Rugi-Laba: pajak tahun depan", 3500000],
    ["rl.jasa", "Rencana tahun berjalan: jasa simpan pinjam", 196141500], ["rl.peng", "Rencana tahun berjalan: pengeluaran", 151440000], ["rl.pajak", "Rencana tahun berjalan: pajak", 3500000]];
  LGRUP.push(["Rencana pengeluaran dan rugi-laba (untuk cetak; kosong = angka Excel 2026)", RENC.map(([k, l, d]) => [k, `${l} <small>(${d.toLocaleString("id-ID")})</small>`])]);

  /* ---- Angka riil pengeluaran: bawaan dari sheet INPUT 2026 bagian Riil ---- */
  const HRR = [["pembina", "HR Pembina", 150000], ["ketua", "HR Ketua", 250000], ["sek", "HR Sekretaris", 200000], ["bend", "HR Bendahara", 200000], ["pbend", "HR Pembantu Bendahara", 100000], ["pumum", "HR Pembantu Umum", 400000], ["peng1", "HR Pengawas 1", 500000], ["peng2", "HR Pengawas 2", 500000], ["kar1", "Karyawan 1", 100000], ["kar2", "Karyawan 2", 100000]];
  const RIIL = [
    ["rr.peserta", "Jumlah peserta (orang)", 165],
    ["rr.rk_trans", "RAB: transport per peserta", 50000], ["rr.rk_kons", "RAB: konsumsi per peserta", 40000], ["rr.rk_adm", "RAB: administrasi/foto copy", 2000000],
    ["rr.rat_trans", "RAT: transport per peserta", 50000], ["rr.rat_kons", "RAT: konsumsi per peserta", 40000], ["rr.rat_adm", "RAT: administrasi/foto copy", 2000000], ["rr.rat_und", "RAT: transport undangan", 500000],
    ["rr.rapat", "Biaya rapat pengurus per bulan", 100000], ["rr.lembur", "Konsumsi lembur per bulan", 70000],
    ...HRR.map(h => ["rr.hr_" + h[0], h[1] + " per bulan", h[2]]),
    ["rr.thr", "THR per orang", 250000], ["rr.tat", "Tunjangan akhir tahun (total)", 25000000], ["rr.atk", "Beban ATK", 1000000],
    ["rr.dinas", "Pembinaan Dinas Koperasi", 420000], ["rr.door_n", "Jumlah doorprize (buah)", 50], ["rr.door_h", "Harga satu doorprize", 60000],
    ["rr.tat_peng", "Daftar saham: TAT jasa pengurus (bagian dari total TAT)", 1250000]];
  LGRUP.push(["Riil pengeluaran (untuk cetak; kosong = angka Excel 2026)", RIIL.map(([k, l, d]) => [k, `${l} <small>(${d.toLocaleString("id-ID")})</small>`])]);

  /* ---- Alat bantu ---- */
  const num = v => { v = Math.round(Number(v) || 0); return !v ? "-" : v < 0 ? "(" + (-v).toLocaleString("en-US") + ")" : v.toLocaleString("en-US"); };
  const muat = src => new Promise((ok, no) => { const s = document.createElement("script"); s.src = src; s.onload = ok; s.onerror = () => { s.remove(); no(new Error("Gagal mengunduh pustaka PDF. Periksa sambungan internet.")); }; document.head.appendChild(s); });
  async function pustaka() {
    if (!window.jspdf) await muat("https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js");
    if (!window.jspdf.jsPDF.API.autoTable) await muat("https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.8.2/jspdf.plugin.autotable.min.js");
    if (!window.logoKop) window.logoKop = await fetch("logo-koperasi.png").then(r => r.ok ? r.blob() : Promise.reject()).then(b => new Promise((ok, no) => { const f = new FileReader(); f.onload = () => ok(f.result); f.onerror = no; f.readAsDataURL(b); })).catch(() => null);
  }
  /* ---- Gaya laporan akuntansi: satu jenis huruf, aksen biru tua, garis tipis, total bergaris ganda ---- */
  const NAVY = [20, 45, 85], ABU = [175, 182, 194], MUDA = [228, 233, 242], SEKSI = [244, 246, 250];
  function judul(d, baris, y = 16) {
    const w = d.internal.pageSize.getWidth(), x = w / 2;
    const org = baris.find(t => t.startsWith("KOPERASI")), lain = baris.filter(t => t !== org);
    const per = lain.filter(t => t.startsWith("PER-")), nama = lain.filter(t => !t.startsWith("PER-"));
    const tulis = (t, gaya, fs, warna, maju) => { d.setFont("helvetica", gaya); d.setFontSize(fs); d.setTextColor(...warna); d.text(t, x, y, {align: "center"}); y += maju; };
    if (window.logoKop) d.addImage(window.logoKop, "PNG", 12, y - 5, 13.5, 17, "logo", "FAST");
    if (org) tulis(org, "bold", 11, NAVY, 6.2);
    nama.forEach((t, i) => tulis(t, "bold", nama.length > 1 ? 11.5 : 14, [0, 0, 0], i < nama.length - 1 ? 5 : 5.2));
    per.forEach(t => tulis(t.replace(/PER-/g, "Per "), "normal", 9.5, [0, 0, 0], 4.2));
    d.setDrawColor(...NAVY); d.setLineWidth(.8); d.line(12, y, w - 12, y); d.setLineWidth(.2); d.line(12, y + 1.1, w - 12, y + 1.1);
    d.setTextColor(0); d.setDrawColor(0);
    return y + 3.5;
  }
  /* rows: array sel; baris boleh diberi gaya lewat row.g = tebal, row.garis = total akhir.
     opt.grid = garis penuh (tabel banyak kolom); opt.sekat = nomor kolom yang diberi garis pemisah kiri */
  function tabel(d, y, head, rows, kol, opt = {}) {
    const lebar = Object.values(kol).reduce((a, k) => a + k.cellWidth, 0), kiri = (d.internal.pageSize.getWidth() - lebar) / 2;
    const akhirKol = Object.keys(kol).length - 1;
    const teks = c => String(c && typeof c === "object" ? c.content ?? "" : c ?? "").trim();
    const adaAngka = r => r.slice(1).some(c => /^\(?[\d][\d,.]*\)?$|^-$/.test(teks(c)));
    d.autoTable({
      startY: y, head, body: rows, theme: "plain", margin: {left: kiri, right: kiri, top: 14, bottom: 14}, tableWidth: lebar,
      styles: {font: "helvetica", fontSize: opt.fs || 10, textColor: 0, valign: "middle", cellPadding: opt.pad ?? {top: 1, bottom: 1, left: 1.5, right: 1.5}, lineColor: ABU, lineWidth: opt.grid ? .15 : {bottom: .1}, overflow: "linebreak"},
      headStyles: {fontStyle: "bold", halign: "center", valign: "middle", fillColor: MUDA, textColor: NAVY, lineColor: opt.grid ? ABU : NAVY, lineWidth: opt.grid ? .2 : {top: .25, bottom: .25}},
      columnStyles: kol, rowPageBreak: "avoid",
      didParseCell: h => {
        if (opt.sekat === h.column.index && !opt.grid && h.section === "body") h.cell.styles.lineWidth = {bottom: .1, left: .3};
        if (h.section !== "body") return;
        const r = h.row.raw, st = h.cell.styles;
        if (r.g) { st.fontStyle = "bold"; if (!r.garis) st.fillColor = SEKSI; }
        if (opt.merah && /^\([\d,.]+\)$/.test(h.cell.text.join(""))) st.textColor = [185, 0, 0];
        if (r.garis) st.fillColor = MUDA;
      },
      didDrawCell: h => {
        const {x, y: cy, width: w, height: t} = h.cell, garis = (yy, tebal, warna) => { d.setDrawColor(...warna); d.setLineWidth(tebal); d.line(x, yy, x + w, yy); };
        if (h.section === "head") { if (h.row.index === 0) garis(cy, .6, NAVY); if (h.row.index + h.cell.rowSpan === h.table.head.length) garis(cy + t, .45, NAVY); return; }
        const r = h.row.raw;
        if (r.garis) { garis(cy, .35, NAVY); garis(cy + t - .7, .2, NAVY); garis(cy + t, .35, NAVY); }
        else if (r.g && adaAngka(r)) garis(cy, .25, NAVY);
        else if (!opt.grid && h.column.index === akhirKol && teks(r[akhirKol]) && r.slice(0, akhirKol).every(c => !teks(c))) garis(cy, .3, [0, 0, 0]);   // jumlah per kelompok
        if (h.row.index === rows.length - 1 && !r.garis) garis(cy + t, .45, NAVY);
      }
    });
    d.setDrawColor(0); d.setTextColor(0);
    return d.lastAutoTable.finalY;
  }
  const B = (cells, o) => Object.assign(cells, o);
  const R = {halign: "right"}, C = {halign: "center"};
  const k = (cellWidth, o = {}) => ({cellWidth, ...o});
  function kaki(d, hal, th) {
    const w = d.internal.pageSize.getWidth(), h = d.internal.pageSize.getHeight();
    d.setFont("helvetica", "normal"); d.setFontSize(8); d.setTextColor(90); d.setDrawColor(...NAVY); d.setLineWidth(.3); d.line(12, h - 11, w - 12, h - 11);
    d.text(hal[0] + " Koperasi Guru dan Karyawan SMK Islam 1 Blitar Tahun " + th, 12, h - 7);
    d.text("Halaman " + hal[1], w - 12, h - 7, {align: "right"});
    d.setTextColor(0); d.setDrawColor(0);
  }
  function tandaTangan(d, y, D) {
    const w = d.internal.pageSize.getWidth(), h = d.internal.pageSize.getHeight();
    if (y + 46 > h - 12) { d.addPage(); y = 20; }
    d.setFont("helvetica", "normal"); d.setFontSize(9.5); d.setTextColor(0);
    d.text("Blitar, " + D.tglTtd, w * .72, y + 8, {align: "center"});
    d.text("Pengurus Koperasi Guru dan Karyawan SMK Islam 1 Blitar", w * .72, y + 13, {align: "center"});
    const lb = (w - 20) / 5;
    TTD.forEach(([jab, nama, key], i) => {
      const x = 10 + lb * i + lb / 2, n = String((key && D.I[key]) || nama);
      d.setFont("helvetica", "normal"); d.text(jab, x, y + 20, {align: "center"});
      d.setFont("helvetica", "bold");
      d.text(n, x, y + 41.5, {align: "center", maxWidth: lb - 1});
      const pj = Math.min(d.getTextWidth(n), lb - 3); d.setDrawColor(0); d.setLineWidth(.2); d.line(x - pj / 2, y + 42.5, x + pj / 2, y + 42.5);
    });
    d.setFont("helvetica", "normal");
  }

  /* ---- Hitungan bersama ---- */
  async function data() {
    const y = +$("#ly").value || new Date().getFullYear(), bl = $("#lm").value, u = bl === "" ? 11 : +bl;   // bawaan: 31 Desember, seperti 2026.xlsm
    const [I, S] = await Promise.all([isianBaca(y), trxBaca(y)]);
    if (!Object.keys(I).some(x => /^[nxrl]\./.test(x))) throw new Error("Isian laporan tahun " + y + " belum ada.");
    return susun(y, u, I, S);
  }
  function susun(y, u, I, S) {
    const c = lapHitung(I, S, u), g = x => Number(I[x]) || 0, {Z, x, r} = c, bn = BLN[u];
    const akhir = new Date(y, u + 1, 0).getDate();
    const v = {}; [...RENC, ...RIIL].forEach(([key, , def]) => v[key] = I[key] != null ? Number(I[key]) : y === 2026 ? def : 0);
    const n = nlajur(c, g, S, u, bn, y);
    const P = {pok: g("n.pokok"), w: g("n.wajib"), k: g("n.khusus"), h: g("n.hibah"), cad: g("n.cad"), shu: g("n.shu"), kas: g("n.kas"), psp: g("n.psp"), itoko: g("n.itoko"), ptoko: g("n.ptoko"), brankas: g("n.brankas"), akum: g("n.akum"), dpend: g("n.dpend"), dsos: g("n.dsos"), suk: g("n.sukarela"), byd: g("n.byd")};
    const N = {pok: Z.pok, w: Z.w, k: Z.k, h: x.dhib, cad: x.cad, shu: c.shu, kas: c.kas, psp: Z.p, itoko: x.itoko, ptoko: x.ptoko, brankas: x.brankas, akum: x.akum, dpend: x.dpend, dsos: x.dsos, suk: Z.s, byd: x.byd};
    return {y, u, I, S, c, g, r, v, n, P, N, per: `PER-${akhir} ${bn.toUpperCase()} ${y}`, tglTtd: `${akhir} ${bn} ${y}`, des: `${akhir} ${bn.slice(0, 3).toUpperCase()} ${y}`, des0: `31 DES ${y - 1}`};
  }

  /* ---- 1. Rencana pengeluaran ---- */
  function rencanaPeng(D, a = "rp") {
    const riil = a === "rr", v = {}; Object.keys(D.v).forEach(x => { if (x.startsWith(a + ".")) v["rp." + x.slice(3)] = D.v[x]; });
    const rows = [], p = v["rp.peserta"]; let total = 0, sub = 0;
    const grup = (no, t) => { rows.push(B([no, {content: t, colSpan: 3}, "", ""], {g: 1})); sub = 0; };
    const item = (t, sat, hrg, jml) => { jml = jml ?? sat * hrg; sub += jml; rows.push(["", t, sat == null ? "" : num(sat), hrg == null ? "" : num(hrg), num(jml), ""]); };
    const tutup = () => { total += sub; rows.push(["", "", "", "", "", num(sub)]); };
    const tunggal = (no, t, jml) => { total += jml; rows.push(B([no, t, "", "", "", num(jml)], {g: 1})); };
    grup(1, riil ? "Beban Rapat Rencana Anggaran Belanja (RAB)" : "Beban RK & Rapat Rencana Anggaran Belanja (RAPB)");
    item("• Transportasi Peserta", p, v["rp.rk_trans"]); item("• Konsumsi", p, v["rp.rk_kons"]); item("• Administrasi/Foto Copy", null, null, v["rp.rk_adm"]); tutup();
    grup(2, "Beban Rapat Anggota (RAT)");
    item("• Transportasi Peserta", p, v["rp.rat_trans"]); item("• Konsumsi", p, v["rp.rat_kons"]); item("• Administrasi/Foto Copy", null, null, v["rp.rat_adm"]); item("• Transportasi Undangan " + (riil ? "(Dikop+Dekop)" : "(Dinkop+Dekopinda)"), null, null, v["rp.rat_und"]); tutup();
    grup(3, "Beban Rapat Pengurus");
    item("• Biaya Rapat 1 Tahun", 12, v["rp.rapat"]); item("• Konsumsi Lembur Bulanan", 12, v["rp.lembur"]); tutup();
    grup(4, "Beban HR"); (riil ? HRR : HR).forEach(h => item("• " + (riil ? "" : "HR ") + h[1], 12, v["rp.hr_" + h[0]])); tutup();
    const thr = p * v["rp.thr"]; total += thr;
    rows.push(B([5, "Beban Tunj. Hari Raya (THR)", num(p), num(v["rp.thr"]), num(thr), num(thr)], {g: 1}));
    tunggal(6, "Beban Tunj. Akhir Tahun (TAT)", v["rp.tat"]); tunggal(7, "Beban ATK", v["rp.atk"]);
    grup(8, "Beban Lain-lain");
    item("• Pembinaan dari Dinas Koperasi" + (riil ? "" : " dan Dekopin"), null, null, v["rp.dinas"]); item("• Doorprize", v["rp.door_n"], v["rp.door_h"]); tutup();
    rows.push(B(["", {content: "JUMLAH", colSpan: 4, styles: C}, num(total)], {g: 1, garis: 1}));
    return {rows, total};
  }

  function cetakPeng(d, D, a, judulnya, th, o) {
    let y = judul(d, [judulnya, NAMA, `PER-31 DESEMBER ${th}`]);
    y = tabel(d, y, [[{content: "No.", rowSpan: 3}, {content: "URAIAN", colSpan: 4}, "Pengeluaran"], [{content: "", rowSpan: 2}, "Satuan", "Harga", "Jumlah", "Tahun " + th], ["", "Rp", "Rp", "Rp"]],
      rencanaPeng(D, a).rows, {0: k(10, C), 1: k(84), 2: k(15, C), 3: k(24, R), 4: k(29, R), 5: k(31, R)}, {fs: 9.5});
    tandaTangan(d, y, {...D, tglTtd: "31 Desember " + D.y});
    kaki(d, ["RK dan RAPB", 3], D.y);
  }

  /* ---- Daftar saham: dihitung per anggota per bulan seperti sheet ENTRY/SAHAM ---- */
  const JENIS_S = {pokok: ["pokok", 1], wajib: ["wajib", 1], khusus: ["khusus", 1], sukarela_setor: ["sukarela", 1], sukarela_ambil: ["sukarela", -1], pinjaman_baru: ["sisa_pinjaman", 1], angsuran: ["sisa_pinjaman", -1]};
  const SIMP = ["pokok", "wajib", "sukarela", "khusus"];
  async function semuaBaris(q) {   // Supabase membatasi baris per permintaan
    const hasil = [];
    for (;;) { const {data, error} = await q().range(hasil.length, hasil.length + 999); if (error) throw new Error(error.message); if (!data.length) return hasil; hasil.push(...data); }
  }
  async function bacaAnggota(y) {
    const [saldo, trx] = await Promise.all([
      semuaBaris(() => db.from("v_saldo_anggota").select("*").eq("tahun", y).order("no_anggota")),
      semuaBaris(() => db.from("transaksi").select("anggota_id,periode,jenis,jumlah").gte("periode", y + "-01-01").lte("periode", y + "-12-31").order("id"))]);
    return {saldo, trx};
  }
  function hitungSaham(D, saldo, trx) {
    const u = D.u, F = [...SIMP, "sisa_pinjaman"];
    const M = new Map(saldo.map(s => [String(s.anggota_id), {no: s.no_anggota, nama: s.nama, akhir: s, m: {}, jasa: Array(12).fill(0)}]));
    trx.forEach(t => {
      const a = M.get(String(t.anggota_id)); if (!a) return;
      const bl = +t.periode.slice(5, 7) - 1, n = Number(t.jumlah) || 0;
      if (t.jenis === "jasa_pinjaman") a.jasa[bl] += n;
      else if (JENIS_S[t.jenis]) { const [f, tanda] = JENIS_S[t.jenis]; (a.m[f] ??= Array(12).fill(0))[bl] += tanda * n; }
    });
    const A = [...M.values()];
    A.forEach(a => {
      a.awal = {}; a.kini = {}; a.bulan = Array(12).fill(0); a.i = 0; a.k = 0;
      F.forEach(f => {   // saldo awal = saldo akhir di database dikurangi semua transaksi tahun itu
        const gerak = a.m[f] || Array(12).fill(0); let s = (Number(a.akhir[f]) || 0) - gerak.reduce((p, q) => p + q, 0);
        a.awal[f] = s;
        for (let b = 0; b <= u; b++) { s += gerak[b]; if (f !== "sisa_pinjaman" && !(f === "pokok" && !a.awal.pokok)) a.bulan[b] += s; }
        a.kini[f] = s;
      });
    });
    for (let b = 0; b <= u; b++) {
      const ts = A.reduce((t, a) => t + a.bulan[b], 0), tj = A.reduce((t, a) => t + a.jasa[b], 0);
      A.forEach(a => { if (ts) a.i += a.bulan[b] / ts * 100; if (tj) a.k += a.jasa[b] / tj * 100; });
    }
    const si = A.reduce((t, a) => t + a.i, 0), sk = A.reduce((t, a) => t + a.k, 0), bagian = .25 * D.N.shu;
    const tatPeng = D.v["rr.tat_peng"], tat = D.v["rr.tat"] - tatPeng;
    A.forEach(a => {
      const pi = si ? a.i / si : 0, pk = sk ? a.k / sk : 0;
      a.simp = SIMP.reduce((t, f) => t + a.kini[f], 0);
      a.j = pi * bagian; a.l = pk * bagian; a.shu = a.j + a.l; a.tat = (.45 * pi + .55 * pk) * tat; a.terima = a.shu + a.tat;
      a.ket = a.kini.pokok <= 0 ? "Left" : a.awal.pokok === 0 ? "New" : "";
    });
    return {A: A.filter(a => a.simp || a.kini.sisa_pinjaman || a.i || a.k), tatPeng, si, sk};
  }
  function cetakSaham(d, D) {
    if (!D.anggota) throw new Error("Data anggota belum dimuat.");
    const H_ = hitungSaham(D, D.anggota.saldo, D.anggota.trx), A = H_.A;
    const des = (v, n) => !v ? "-" : v.toLocaleString("en-US", {minimumFractionDigits: n, maximumFractionDigits: n});
    const jml = f => A.reduce((t, a) => t + f(a), 0);
    const baris = (no, nama, a, ket) => [no, nama, ...SIMP.slice(0, 2).map(f => num(a.kini[f])), num(a.kini.sukarela), num(a.kini.khusus), num(a.kini.sisa_pinjaman), num(a.simp), des(a.i, 6), num(a.j), des(a.k, 4), num(a.l), num(a.shu), num(a.tat), num(a.terima), ket];
    const rows = A.map((a, i) => baris(i + 1, a.nama, a, a.ket));
    rows.push(B(["", "Anggota Masuk", {content: "", colSpan: 13}, A.filter(a => a.ket === "New").length || "-"], {g: 1, garis: 1}));
    rows.push(["", "Anggota Keluar", {content: "", colSpan: 13}, A.filter(a => a.ket === "Left").length || "-"]);
    rows.push(["", "Jasa Pengurus", {content: "", colSpan: 11}, num(H_.tatPeng), num(H_.tatPeng), ""]);
    const tot = {kini: {}, simp: jml(a => a.simp), i: H_.si, k: H_.sk, j: jml(a => a.j), l: jml(a => a.l), shu: jml(a => a.shu), tat: jml(a => a.tat) + H_.tatPeng, terima: jml(a => a.terima) + H_.tatPeng};
    [...SIMP, "sisa_pinjaman"].forEach(f => tot.kini[f] = jml(a => a.kini[f]));
    rows.push(B(baris("", "JUMLAH", tot, ""), {g: 1, garis: 1}));
    const y = judul(d, ["DAFTAR SIMPANAN, SISA PINJAMAN, JASA SIMPANAN, JASA PARTISIPASI,", "SISA HASIL USAHA (SHU) DAN TUNJANGAN AKHIR TAHUN (TAT)", NAMA, D.per], 13);
    const lebar = [9, 47, 17, 19, 21, 19, 21, 22, 19, 17, 15, 17, 22, 19, 20, 12], kol = {};
    lebar.forEach((w, i) => kol[i] = k(w, i === 0 || i === 15 ? C : i === 1 ? {} : R));
    const akhir = tabel(d, y, [
      [{content: "NO\n[1]", rowSpan: 3}, "NAMA", {content: "S I M P A N A N", colSpan: 4}, "Sisa", "Jumlah", "Jumlah", "Jasa", "Jumlah", "Jasa", "Juml. Jasa", "Tunjangan", "Jumlah", "Ket."],
      ["ANGGOTA", "Pokok(Rp)", "Wajib(Rp)", "Sukarela(Rp)", "Khusus(Rp)", "Pinjam.(Rp)", "Simpan.(Rp)", "Sah. Simp.", "Simpanan", "Sah. Part.", "Partisipasi", "(SHU)(Rp)", "Akh. Th.(Rp)", "Penerimaan", "Masuk/"],
      ["[2]", "[3]", "[4]", "[5]", "[6]", "[7]", "[8]=[3]+..+[6]", "[9]", "[10]", "[11]", "[12]", "[13]=[10]+[12]", "[14]", "[15]=[13]+[14]", "Keluar"]],
      rows, kol, {grid: true, fs: 7.5, merah: true, pad: {top: .6, bottom: .6, left: .8, right: .8}});
    tandaTangan(d, akhir - 3, D);
  }
  /* Nomor halaman daftar saham (bisa beberapa lembar) */
  function cetakSahamBernomor(d, D) {
    const awal = d.internal.getNumberOfPages();
    cetakSaham(d, D);
    for (let p = awal, n = 12; p <= d.internal.getNumberOfPages(); p++, n++) { d.setPage(p); kaki(d, ["Laporan", n], D.y); }
  }

  const LAP = {
    peng: {nama: "Ren. Peng", judul: "Rencana Pengeluaran", o: "p", buat: (d, D) => cetakPeng(d, D, "rp", "RENCANA PENGELUARAN", D.y + 1)},
    riil: {nama: "Riil Peng", judul: "Riil Pengeluaran", o: "p", buat: (d, D) => cetakPeng(d, D, "rr", "RIIL PENGELUARAN", D.y)},
    rrl: {nama: "Rencana R-L", judul: "Rencana Rugi-Laba", o: "l", buat(d, D) {
      const y = D.y, v = D.v, real = [D.c.jasa, D.r.lain, D.r.atk, D.r.tak, D.r.beban, D.r.pajak];
      const a = real, b = [a[0], 0, 0, 0, rencanaPeng(D).total, v["rl.pajak_renc"]], c = [v["rl.jasa"], 0, 0, 0, v["rl.peng"], v["rl.pajak"]];
      const s = [a, b, c], baris = (no, t, f, o) => rows.push(B([no, t, ...s.map(f).map(num)], o));
      const rows = [B(["I.", "PENGHASILAN", "", "", ""], {g: 1})];
      baris("", "Jasa Simpan Pinjam", q => q[0]); baris("", "Pendapatan Lain-lain", q => q[1]); baris("", "Laba Kotor Usaha", q => q[0] + q[1], {g: 1});
      rows.push(B(["II.", "BEBAN OPERASIONAL", "", "", ""], {g: 1}));
      baris("", "ATK", q => q[2]); baris("", "Biaya Lain-lain", q => q[3]); baris("", "Pengeluaran th. berjalan", q => q[4]); baris("", "Total Beban Operasional", q => q[2] + q[3] + q[4], {g: 1});
      baris("III.", "SISA HASIL USAHA SEBELUM PAJAK", q => q[0] + q[1] - q[2] - q[3] - q[4], {g: 1}); baris("", "Pajak Penghasilan", q => q[5]);
      baris("", "SISA HASIL USAHA (SHU) BERSIH", q => q[0] + q[1] - q[2] - q[3] - q[4] - q[5], {g: 1, garis: 1});
      const yy = judul(d, ["RENCANA PERHITUNGAN RUGI / LABA", NAMA, `PER-31 DESEMBER ${y + 1}`], 24);
      tabel(d, yy + 2, [[{content: "U R A I A N", colSpan: 2, rowSpan: 2}, "REALISASI TH. " + y, "RENCANA TH. " + (y + 1), "RENCANA TH. " + y], ["Rp.", "Rp.", "Rp."]],
        rows, {0: k(12), 1: k(105), 2: k(55, R), 3: k(55, R), 4: k(55, R)}, {fs: 12, pad: 2});
      kaki(d, ["RK dan RAPB", 4], y);
    }},
    nl: {nama: "N Lajur", judul: "Neraca Lajur", o: "l", buat(d, D) {
      const cols = "CDEFGHIJKLMNOP".split("");
      const rows = D.n.R.map(w => [w.k, w.nm, ...cols.map(c => num(w[c]))]);
      rows.push(B(["", "J U M L A H", ...cols.map(c => num(D.n.tot[c]))], {g: 1, garis: 1}));
      const y = judul(d, ["NERACA LAJUR", NAMA, D.per], 13);
      const kol = {0: k(10, C), 1: k(44)}; cols.forEach((c, i) => kol[i + 2] = k(19.3, R));
      const hd = ["Neraca Awal", "Neraca Perubahan", "Neraca Percobaan", "Neraca Sisa", "Neraca Adjustment", "Neraca Rugi/Laba", "Neraca Akhir"];
      const akhir = tabel(d, y, [["No", "Nama", ...hd.map(h => ({content: h, colSpan: 2}))], ["Perk.", "Perkiraan", ...cols.map((c, i) => i % 2 ? "K" : "D")]],
        rows, kol, {grid: true, fs: 7, pad: {top: .7, bottom: .7, left: .8, right: .8}});
      tandaTangan(d, akhir - 3, D);
    }},
    kp: {nama: "Komparatif", judul: "Neraca Komparatif", o: "l", buat(d, D) {
      const {N, P} = D, at = q => q.brankas - q.akum, al = q => q.kas + q.psp + q.itoko + q.ptoko, kw = q => q.dpend + q.dsos + q.suk + q.byd, eq = q => q.pok + q.w + q.k + q.h + q.cad + q.shu;
      const n2 = f => [num(f(N)), num(f(P))];
      const h = t => ({content: t, styles: {fontStyle: "bold"}}), j = f => n2(f).map(h);
      const kiri = [[h("ASET LANCAR"), "", ""], ["Kas", ...n2(q => q.kas)], ["Piutang Simpan Pinjam", ...n2(q => q.psp)], ["Investasi Toko", ...n2(q => q.itoko)], ["Piutang Toko", ...n2(q => q.ptoko)], ["", "", ""], [h("Jumlah"), ...j(al)], ["", "", ""],
        [h("ASET TIDAK LANCAR"), "", ""], ["Brankas", ...n2(q => q.brankas)], ["Akumulasi Penyusutan Brankas", ...n2(q => q.akum)], [h("Jumlah"), ...j(at)]];
      const kanan = [[h("KEWAJIBAN JK PENDEK"), "", ""], ["Dana Pendidikan", ...n2(q => q.dpend)], ["Dana Sosial", ...n2(q => q.dsos)], ["Simp. Sukarela", ...n2(q => q.suk)], ["Beban Ymh Dibayar", ...n2(q => q.byd)], ["", "", ""], [h("Jumlah"), ...j(kw)], ["", "", ""],
        [h("KEWAJIBAN JK PANJANG"), "", ""], ["Hutang", "-", "-"], ["Hutang", "-", "-"], [h("Jumlah"), h("-"), h("-")], ["", "", ""], [h("EKUITAS"), "", ""],
        ["Simp. Pokok", ...n2(q => q.pok)], ["Simp. Wajib", ...n2(q => q.w)], ["Simp. Khusus", ...n2(q => q.k)], ["Dana Hibah", ...n2(q => q.h)], ["Cadangan", ...n2(q => q.cad)], ["SHU", ...n2(q => q.shu)], [h("Jumlah"), ...j(eq)]];
      const rows = kanan.map((r, i) => [...(kiri[i] || ["", "", ""]), ...r]);
      rows.push(B(["TOTAL ASET", ...n2(q => al(q) + at(q)), "TOTAL KEWAJIBAN DAN EKUITAS", ...n2(q => kw(q) + eq(q))], {g: 1, garis: 1}));
      const y = judul(d, ["NERACA KOMPARATIF", NAMA, `PER-${D.des} DAN PER-${D.des0}`], 17);
      tabel(d, y + 1, [["ASET", D.des, D.des0, "KEWAJIBAN DAN EKUITAS", D.des, D.des0], ["", "Rp.", "Rp.", "", "Rp.", "Rp."]],
        rows, {0: k(62), 1: k(39, R), 2: k(39, R), 3: k(80), 4: k(39, R), 5: k(39, R)}, {sekat: 3, fs: 10.5});
      kaki(d, ["Laporan", 8], D.y);
    }},
    rl: {nama: "Rugi-Laba", judul: "Rugi-Laba", o: "l", buat(d, D) {
      const g = D.g, a = {jasa: D.c.jasa, lain: D.r.lain, atk: D.r.atk, tak: D.r.tak, beban: D.r.beban, pajak: D.r.pajak};
      const b = {}; Object.keys(a).forEach(x => b[x] = g("l." + x));
      const rows = [], L = (no, t, f, o) => rows.push(B([no, t, num(f(a)), num(f(b))], o));
      const jp = q => q.jasa + q.lain, bo = q => q.atk + q.tak + q.beban;
      rows.push(B(["I.", "PENGHASILAN", "", ""], {g: 1})); L("", "Jasa Simpan Pinjam", q => q.jasa); L("", "Pendapatan Lain-lain", q => q.lain); rows.push(["", " ", "", ""]); L("", "Jumlah Penghasilan", jp, {g: 1});
      rows.push(B(["II.", "BEBAN OPERASIONAL", "", ""], {g: 1})); L("", "ATK", q => q.atk); L("", "Beban Piutang Tak Tertagih", q => q.tak); L("", "Pengeluaran th. berjalan", q => q.beban); L("", "Total Beban Operasional", bo, {g: 1});
      L("", "Pajak", q => q.pajak, {g: 1}); L("", "Total Pengeluaran", q => bo(q) + q.pajak, {g: 1}); L("", "SISA HASIL USAHA (SHU)", q => jp(q) - bo(q) - q.pajak, {g: 1, garis: 1});
      const y = judul(d, ["PERHITUNGAN HASIL USAHA (RUGI / LABA)", NAMA, `PER-${D.des} DAN PER-${D.des0}`], 24);
      tabel(d, y + 2, [[{content: "URAIAN", colSpan: 2, rowSpan: 2}, D.des, D.des0], ["Rp.", "Rp."]], rows, {0: k(12), 1: k(130), 2: k(70, R), 3: k(70, R)}, {fs: 12, pad: 2});
      kaki(d, ["Laporan", 9], D.y);
    }},
    ak: {nama: "Arus Kas", judul: "Arus Kas", o: "p", buat(d, D) {
      const {N, P} = D, naik = x => N[x] - P[x], rows = [];
      const bab = (no, t) => rows.push(B([no, t, "", ""], {g: 1}));
      const sub = t => rows.push(B(["", t, "", ""], {g: 1}));
      const item = a => a.forEach(([t, v]) => rows.push(["", t, num(v), ""]));
      const jml = (t, v, o) => rows.push(B(["", t, "", num(v)], o));
      const sum = a => a.reduce((s, q) => s + q[1], 0);
      const masuk = [["Perolehan SHU", N.shu], ["Piutang Simp. Pinj.", P.psp - N.psp], ["Dana Pendidikan", naik("dpend")], ["Dana Sosial", naik("dsos")], ["Simp. Sukarela", naik("suk")], ["Beban Ymh Dibayar", naik("byd")]];
      const keluar = [["Pembagian SHU", P.shu], ["Investasi Toko", naik("itoko")], ["Brankas (nilai buku setelah penyusutan)", (N.brankas - N.akum) - (P.brankas - P.akum)]];
      if (naik("ptoko")) keluar.push(["Piutang Toko", naik("ptoko")]);
      const modal = [["Simp. Pokok", naik("pok")], ["Simp. Wajib", naik("w")], ["Simp. Khusus", naik("k")], ["Dana Hibah", naik("h")], ["Cadangan", naik("cad")]];
      const op = sum(masuk) - sum(keluar), dana = sum(modal);
      bab("I.", "ARUS KAS DARI AKTIVITAS OPERASI"); sub("Penerimaan"); item(masuk); jml("", sum(masuk)); sub("Pengeluaran"); item(keluar); jml("", sum(keluar)); jml("Jumlah Arus Kas dari Aktivitas Operasi", op, {g: 1});
      rows.push(["", " ", "", ""]); bab("II.", "ARUS KAS DARI AKTIVITAS INVESTASI"); sub("Penerimaan"); rows.push(["", " ", "", ""]); sub("Pengeluaran"); rows.push(["", " ", "", ""]); jml("Jumlah Arus Kas dari Aktivitas Investasi", 0, {g: 1});
      rows.push(["", " ", "", ""]); bab("III.", "ARUS KAS DARI AKTIVITAS PENDANAAN"); sub("Penerimaan"); item(modal); jml("", dana); sub("Pengeluaran"); rows.push(["", " ", "", ""]); jml("Jumlah Arus Kas dari Aktivitas Pendanaan", dana, {g: 1});
      rows.push(B([{content: "TOTAL ARUS KAS (I + II + III)", colSpan: 3}, num(op + dana)], {g: 1, garis: 1}));
      rows.push(B([{content: "SALDO AWAL KAS DAN SETARA KAS", colSpan: 3}, num(P.kas)], {g: 1}));
      rows.push(B([{content: "SALDO AKHIR KAS DAN SETARA KAS", colSpan: 3}, num(P.kas + op + dana)], {g: 1, garis: 1}));
      const y = judul(d, ["ARUS KAS", NAMA, D.per], 18);
      tabel(d, y + 2, [[{content: "URAIAN", colSpan: 2, rowSpan: 2}, {content: "TAHUN " + D.y, colSpan: 2}], ["Rp.", "Rp."]], rows, {0: k(11), 1: k(108), 2: k(35, R), 3: k(37, R)}, {fs: 10.5, pad: 1});
      kaki(d, ["Laporan", 10], D.y);
    }},
    ek: {nama: "Ekuitas", judul: "Perubahan Ekuitas", o: "p", buat(d, D) {
      const {N, P} = D, a = [["Simp. Pokok", "pok"], ["Simp. Wajib", "w"], ["Simp. Khusus", "k"], ["Dana Hibah", "h"], ["Cadangan", "cad"]]
        .map(([t, x]) => [t, P[x], Math.max(N[x] - P[x], 0), Math.max(P[x] - N[x], 0), N[x]]);
      a.push(["SHU", P.shu, N.shu, P.shu, N.shu]);
      const rows = a.map(q => [q[0], ...q.slice(1).map(num)]);
      rows.push(B(["JUMLAH", ...[1, 2, 3, 4].map(i => num(a.reduce((s, q) => s + q[i], 0)))], {g: 1, garis: 1}));
      const y = judul(d, ["PERUBAHAN EKUITAS", NAMA, D.per], 22);
      tabel(d, y + 3, [["URAIAN", "SALDO AWAL", "( + )", "( - )", "SALDO AKHIR"], ["", "Rp.", "Rp.", "Rp.", "Rp."]], rows, {0: k(43), 1: k(37, R), 2: k(35, R), 3: k(35, R), 4: k(37, R)}, {fs: 11.5, pad: 1.8});
      kaki(d, ["Laporan", 11], D.y);
    }},
    shu: {nama: "Pemb. SHU", judul: "Pembagian SHU", o: "p", buat(d, D) {
      const a = [["Cadangan", 25], ["Jasa Anggota (Simpanan)", 25], ["Jasa Anggota (Partisipasi)", 25], ["Pengurus", 10], ["Karyawan", 5], ["Pendidikan", 5], ["Sosial", 5]];
      const rows = a.map(([t, p], i) => [i + 1, t, p, num(p / 100 * D.N.shu), num(p / 100 * D.P.shu)]);
      rows.push(B(["", "JUMLAH", 100, num(D.N.shu), num(D.P.shu)], {g: 1, garis: 1}));
      const y = judul(d, ["PROSENTASE SISA HASIL USAHA (SHU)", NAMA, D.per], 40);
      tabel(d, y + 4, [["No.", "DANA", "%", "TH. " + D.y, "TH. " + (D.y - 1)], ["", "", "", "Rp.", "Rp."]], rows, {0: k(13, C), 1: k(72), 2: k(19, C), 3: k(40, R), 4: k(40, R)}, {fs: 11.5, pad: 1.8});
    }}
  };

  LAP.saham = {nama: "Saham", judul: "Daftar Saham", o: "l", buat: cetakSahamBernomor};

  function buatPdf(kunci, D) {
    const {jsPDF} = window.jspdf, daftar = kunci === "semua" ? Object.keys(LAP) : [kunci];
    const d = new jsPDF({unit: "mm", format: [W, H], orientation: LAP[daftar[0]].o});
    daftar.forEach((x, i) => { if (i) d.addPage([W, H], LAP[x].o); LAP[x].buat(d, D); });
    return d;
  }

  /* ---- Tombol di tab Laporan ---- */
  const gaya = document.createElement("style");
  gaya.textContent = ".cf{margin:10px 0 4px}.cf b{display:block;font-size:13px;margin-bottom:6px}.cf div{display:grid;grid-template-columns:repeat(auto-fill,minmax(140px,1fr));gap:6px}.cf button{margin:0!important;width:100%}";
  document.head.appendChild(gaya);
  const kotak = document.createElement("div");
  kotak.className = "cf noprint";
  kotak.innerHTML = "<b>Cetak PDF (kertas folio)</b><div>" + Object.entries(LAP).map(([x, q]) => `<button type="button" class="s" data-cf="${x}">${q.judul}</button>`).join("") + '</div>';
  $("#lbox").before(kotak);
  async function cetak(b, x) {
    if (b.disabled) return;
    const teks = b.textContent; b.disabled = true; b.textContent = "Membuat PDF…";
    try {
      await pustaka();
      const D = await data();
      if (x === "saham" || x === "semua") D.anggota = await bacaAnggota(D.y);
      const d = buatPdf(x, D);
      d.save(`${x === "semua" ? "Laporan Lengkap" : LAP[x].nama} ${D.y}.pdf`);
      const catatan = [];
      if (x === "riil" || x === "semua") { const t = rencanaPeng(D, "rr").total; if (Math.abs(t - D.r.beban) > 1) catatan.push(`Jumlah Riil Pengeluaran (${num(t)}) berbeda dari "Pengeluaran tahun berjalan" di Isian laporan (${num(D.r.beban)}).`); }
      if (D.anggota) { const A = hitungSaham(D, D.anggota.saldo, D.anggota.trx).A;
        const beda = [["pokok", D.N.pok], ["wajib", D.N.w], ["khusus", D.N.k], ["sukarela", D.N.suk], ["sisa_pinjaman", D.N.psp]].filter(([f, n]) => Math.abs(A.reduce((t, a) => t + a.kini[f], 0) - n) > 1).map(q => q[0].replace("_", " "));
        if (beda.length) catatan.push("Total Daftar Saham berbeda dari Neraca pada: " + beda.join(", ") + "."); }
      if (catatan.length) msg("PDF dibuat. Periksa: " + catatan.join(" "), 1);
    } catch (err) { msg("Gagal membuat PDF: " + (err.message || err), 1); }
    b.disabled = false; b.textContent = teks;
  }
  kotak.onclick = e => { const b = e.target.closest("[data-cf]"); if (b) cetak(b, b.dataset.cf); };
  $("#lpr").onclick = e => cetak(e.currentTarget, "semua");   // Cetak paket laporan = 10 laporan, 1 file
  window.cetakFolio = {susun, buatPdf};
})();
