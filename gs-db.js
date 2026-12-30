/* Pengganti supabase-js: bentuk perintahnya sama, datanya dari Google Sheet lewat Apps Script. */
const GS_URL = "https://script.google.com/macros/s/AKfycbxAH6eyrZGvoSTX3wh338cf0P4mFV02anV-Z5WxVgBZx_oQDlhFEbeeUOSPAJfeNW9W/exec";

const db = (() => {
  const KUNCI = "gs-sesi", simpanan = new Map();
  const sesi = () => { try { return JSON.parse(localStorage.getItem(KUNCI)); } catch (e) { return null; } };
  const hapus = () => { simpanan.clear(); try { localStorage.removeItem(KUNCI); } catch (e) {} };
  async function kirim(isi) {
    try {
      const s = sesi();
      const r = await fetch(GS_URL, {method: "POST", body: JSON.stringify({...isi, token: s && s.token})});
      const h = await r.json();
      if (h.error && h.error.message === "SESI") { hapus(); location.reload(); }
      return {data: h.data ?? null, error: h.error || null};
    } catch (e) { return {data: null, error: {message: "Tidak bisa menghubungi Google Sheet. Cek internet dan GS_URL."}}; }
  }
  /* jawaban yang sama dipakai ulang 5 detik (pembacaan per 1000 baris tidak mengulang permintaan) */
  function ambil(tabel) {
    if (!simpanan.has(tabel)) {
      simpanan.set(tabel, kirim({aksi: "ambil", tabel}));
      setTimeout(() => simpanan.delete(tabel), 5000);
    }
    return simpanan.get(tabel);
  }
  async function tulis(isi) { const h = await kirim(isi); simpanan.clear(); return h; }

  function from(tabel) {
    const saring = [], urut = []; let potong = null, satu = false, rows = null;
    const q = {
      select: () => q,
      eq: (k, v) => (saring.push(r => String(r[k]) === String(v)), q),
      gte: (k, v) => (saring.push(r => r[k] >= v), q),
      lte: (k, v) => (saring.push(r => r[k] <= v), q),
      in: (k, v) => (saring.push(r => v.includes(r[k])), q),
      order: (k, o) => (urut.push([k, o && o.ascending === false ? -1 : 1]), q),
      limit: n => (potong = [0, n], q),
      range: (a, b) => (potong = [a, b + 1], q),
      maybeSingle: () => (satu = true, q),
      insert: r => (rows = [].concat(r), q),
      upsert: r => (rows = [].concat(r), q),
      then(ok, gagal) {
        const jalan = async () => {
          if (rows) return tulis({aksi: "tulis", tabel, rows});
          const h = await ambil(tabel); if (h.error) return h;
          let d = h.data.filter(r => saring.every(f => f(r)));
          d.sort((a, b) => { for (const [k, arah] of urut) if (a[k] !== b[k]) return (a[k] > b[k] ? 1 : -1) * arah; return 0; });
          if (potong) d = d.slice(...potong);
          return {data: satu ? d[0] || null : d, error: null};
        };
        return jalan().then(ok, gagal);
      }
    };
    return q;
  }
  return {
    from,
    rpc: (nama, args) => nama === "daftar_anggota_login" ? kirim({aksi: "daftar"})
      : /_saya$/.test(nama) ? kirim({aksi: "rpc", nama, args}) : tulis({aksi: "rpc", nama, args}),
    auth: {
      getSession: async () => ({data: {session: sesi()}}),
      signInWithPassword: async ({email, password}) => {
        hapus();
        const h = await kirim({aksi: "masuk", email, password});
        if (!h.error) localStorage.setItem(KUNCI, JSON.stringify(h.data));
        return h;
      },
      signOut: async () => (hapus(), {error: null})
    }
  };
})();
