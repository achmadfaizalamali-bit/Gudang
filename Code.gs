// Code.gs - backend aplikasi gudang (Google Apps Script, terikat ke Google Sheet)
// Password awal admin: admin123 (segera ganti lewat menu Profil)

const GARAM = 'gudang-2026';
const TABEL = {
  Barang: ['id', 'nama', 'kategori', 'satuan', 'stok', 'minimum'],
  Kategori: ['nama'],
  Satuan: ['nama'],
  Transaksi: ['id', 'tanggal', 'barangId', 'namaBarang', 'jenis', 'jumlah', 'satuan', 'catatan'],
  Pengaturan: ['kunci', 'nilai']
};
const KUNCI = { Barang: 'id', Kategori: 'nama', Satuan: 'nama', Transaksi: 'id', Pengaturan: 'kunci' };

function doGet() {
  return ContentService.createTextOutput('API gudang jalan');
}

function doPost(e) {
  let hasil;
  try {
    hasil = proses(JSON.parse(e.postData.contents));
  } catch (err) {
    hasil = { error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(hasil)).setMimeType(ContentService.MimeType.JSON);
}

// ---------- helper sheet ----------
function sheet(nama) {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nama);
}

function siapkan() {
  const cache = CacheService.getScriptCache();
  if (cache.get('siap')) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  for (const nama in TABEL) {
    if (sheet(nama)) continue;
    const sh = ss.insertSheet(nama);
    sh.appendRow(TABEL[nama]);
    sh.setFrozenRows(1);
    // kolom ini harus teks supaya tanggal & hash tidak diubah Sheets
    if (nama === 'Transaksi' || nama === 'Pengaturan') sh.getRange('B:B').setNumberFormat('@');
  }
  if (!baca('Satuan').length) ['pcs', 'box', 'pak', 'roll', 'cm', 'kg'].forEach(s => tambah('Satuan', { nama: s }));
  if (!baca('Kategori').length) tambah('Kategori', { nama: 'Umum' });
  if (!ambil('hash')) simpan('hash', hash('admin123'));
  if (!ambil('nama')) simpan('nama', 'Gudang Saya');
  cache.put('siap', '1', 3600);
}

function baca(nama) {
  const v = sheet(nama).getDataRange().getValues();
  const h = v.shift();
  return v.map(r => {
    const o = {};
    h.forEach((k, i) => {
      // kalau Sheets terlanjur mengubah teks jadi tanggal, kembalikan ke yyyy-MM-dd
      o[k] = r[i] instanceof Date ? Utilities.formatDate(r[i], Session.getScriptTimeZone(), 'yyyy-MM-dd') : r[i];
    });
    return o;
  });
}

function tambah(nama, o) {
  sheet(nama).appendRow(TABEL[nama].map(k => (o[k] === undefined ? '' : o[k])));
}

function ubah(nama, nilai, isi) {
  const sh = sheet(nama);
  const v = sh.getDataRange().getValues();
  const h = v[0];
  const kol = h.indexOf(KUNCI[nama]);
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][kol]) === String(nilai)) {
      h.forEach((k, j) => { if (k in isi) v[i][j] = isi[k]; });
      sh.getRange(i + 1, 1, 1, h.length).setValues([v[i]]);
      return true;
    }
  }
  return false;
}

function hapus(nama, nilai) {
  const sh = sheet(nama);
  const v = sh.getDataRange().getValues();
  const kol = v[0].indexOf(KUNCI[nama]);
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][kol]) === String(nilai)) { sh.deleteRow(i + 1); return; }
  }
}

function ambil(kunci) {
  const baris = baca('Pengaturan').find(x => x.kunci === kunci);
  return baris ? String(baris.nilai) : '';
}

function simpan(kunci, nilai) {
  if (!ubah('Pengaturan', kunci, { nilai: nilai })) tambah('Pengaturan', { kunci: kunci, nilai: nilai });
}

function hash(teks) {
  const byte = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, GARAM + teks);
  return byte.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}

const norm = s => String(s || '').trim().toLowerCase();
const profil = () => ({ nama: ambil('nama'), alamat: ambil('alamat'), logo: ambil('logo'), pertanyaan: ambil('pertanyaan') });

// ---------- router ----------
function proses(d) {
  siapkan();

  // aksi yang boleh tanpa login
  const publik = {
    profilPublik: () => ({ profil: profil() }),
    pertanyaan: () => ({ pertanyaan: ambil('pertanyaan') }),
    login: () => {
      if (hash(d.password || '') !== ambil('hash')) throw new Error('Password salah');
      const token = Utilities.getUuid();
      CacheService.getScriptCache().put(token, '1', 21600); // 6 jam
      return { token: token };
    },
    reset: () => {
      if (!ambil('jawaban') || hash(norm(d.jawaban)) !== ambil('jawaban')) throw new Error('Jawaban salah');
      if (String(d.baru || '').length < 6) throw new Error('Password baru minimal 6 karakter');
      simpan('hash', hash(d.baru));
      return { ok: true };
    }
  };
  if (publik[d.action]) return publik[d.action]();

  if (!CacheService.getScriptCache().get(d.token)) throw new Error('sesi');

  const aksi = {
    semua: () => ({
      barang: baca('Barang').map(b => ({ ...b, stok: Number(b.stok), minimum: Number(b.minimum) })),
      kategori: baca('Kategori').map(x => x.nama),
      satuan: baca('Satuan').map(x => x.nama),
      transaksi: baca('Transaksi').map(t => ({ ...t, jumlah: Number(t.jumlah) })),
      profil: profil()
    }),

    simpanBarang: () => {
      const b = d.barang;
      if (!String(b.nama || '').trim()) throw new Error('Nama barang wajib diisi');
      if (b.id) {
        ubah('Barang', b.id, { nama: b.nama.trim(), kategori: b.kategori, satuan: b.satuan, minimum: Number(b.minimum) || 0 });
      } else {
        tambah('Barang', { id: 'B' + Date.now(), nama: b.nama.trim(), kategori: b.kategori, satuan: b.satuan, stok: Number(b.stok) || 0, minimum: Number(b.minimum) || 0 });
      }
      return { ok: true };
    },

    hapusBarang: () => { hapus('Barang', d.id); return { ok: true }; },

    tambahMaster: () => {
      const nama = String(d.nama || '').trim();
      if (!nama) throw new Error('Nama tidak boleh kosong');
      if (baca(d.tabel).some(x => norm(x.nama) === norm(nama))) throw new Error('Sudah ada');
      tambah(d.tabel, { nama: nama });
      return { ok: true };
    },

    hapusMaster: () => { hapus(d.tabel, d.nama); return { ok: true }; },

    transaksi: () => {
      const kunci = LockService.getScriptLock();
      kunci.waitLock(10000);
      try {
        const b = baca('Barang').find(x => x.id === d.barangId);
        if (!b) throw new Error('Barang tidak ditemukan');
        const jml = Number(d.jumlah);
        if (!(jml > 0)) throw new Error('Jumlah harus lebih dari 0');
        const stokBaru = d.jenis === 'masuk' ? Number(b.stok) + jml : Number(b.stok) - jml;
        if (stokBaru < 0) throw new Error('Stok tidak cukup, sisa ' + b.stok);
        tambah('Transaksi', { id: 'T' + Date.now(), tanggal: d.tanggal, barangId: b.id, namaBarang: b.nama, jenis: d.jenis, jumlah: jml, satuan: b.satuan, catatan: d.catatan || '' });
        ubah('Barang', b.id, { stok: stokBaru });
        return { ok: true };
      } finally {
        kunci.releaseLock();
      }
    },

    // beberapa barang dalam satu transaksi: cek semuanya dulu, baru ditulis
    transaksiBanyak: () => {
      const kunci = LockService.getScriptLock();
      kunci.waitLock(10000);
      try {
        const item = d.item || [];
        if (!item.length) throw new Error('Pilih minimal satu barang');

        // kalau barang yang sama dipilih dua kali, jumlahnya digabung
        const total = {};
        item.forEach(i => {
          const jml = Number(i.jumlah);
          if (!(jml > 0)) throw new Error('Jumlah harus lebih dari 0');
          total[i.barangId] = (total[i.barangId] || 0) + jml;
        });

        const semua = baca('Barang');
        const stokBaru = {};
        for (const id in total) {
          const b = semua.find(x => x.id === id);
          if (!b) throw new Error('Ada barang yang tidak ditemukan');
          const sisa = d.jenis === 'masuk' ? Number(b.stok) + total[id] : Number(b.stok) - total[id];
          if (sisa < 0) throw new Error('Stok ' + b.nama + ' tidak cukup, sisa ' + b.stok);
          stokBaru[id] = sisa;
        }

        let n = 0;
        for (const id in total) {
          const b = semua.find(x => x.id === id);
          tambah('Transaksi', { id: 'T' + Date.now() + '-' + n, tanggal: d.tanggal, barangId: id, namaBarang: b.nama, jenis: d.jenis, jumlah: total[id], satuan: b.satuan, catatan: d.catatan || '' });
          ubah('Barang', id, { stok: stokBaru[id] });
          n++;
        }
        return { ok: true, jumlah: n };
      } finally {
        kunci.releaseLock();
      }
    },

    simpanProfil: () => {
      simpan('nama', d.nama || '');
      simpan('alamat', d.alamat || '');
      if (d.logo) {
        if (d.logo.length > 45000) throw new Error('Logo terlalu besar');
        simpan('logo', d.logo);
      }
      return { ok: true };
    },

    ubahPassword: () => {
      if (hash(d.lama || '') !== ambil('hash')) throw new Error('Password lama salah');
      if (String(d.baru || '').length < 6) throw new Error('Password baru minimal 6 karakter');
      simpan('hash', hash(d.baru));
      return { ok: true };
    },

    simpanPertanyaan: () => {
      if (hash(d.password || '') !== ambil('hash')) throw new Error('Password salah');
      if (!norm(d.pertanyaan) || !norm(d.jawaban)) throw new Error('Pertanyaan dan jawaban wajib diisi');
      simpan('pertanyaan', d.pertanyaan.trim());
      simpan('jawaban', hash(norm(d.jawaban)));
      return { ok: true };
    }
  };

  if (!aksi[d.action]) throw new Error('Aksi tidak dikenal');
  return aksi[d.action]();
}
