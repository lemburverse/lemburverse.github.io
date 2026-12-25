/**
 * Lemburverse: Jawara SPLDV — server Google Apps Script
 * Menyimpan kelas (kode + PIN guru), nilai & progres siswa, dan bank soal buatan guru
 * di Google Sheet ini. Guru TIDAK perlu mengubah kode apa pun:
 * Terapkan > Deployment baru > Aplikasi web (Jalankan sebagai: Saya, Akses: Siapa saja)
 * lalu tempel URL aplikasi web ke game (Guru > Sambungkan Google Sheet sekolah).
 */
// Kosong = memakai Google Sheet tempat kode ini berada (template untuk sekolah).
// Diisi ID Sheet hanya untuk server demo milik pembuat game.
const SHEET_ID = '';
const VERSI = '2.2';
// Server pusat lisensi milik pembuat game (jangan diubah)
const LISENSI_URL = 'https://script.google.com/macros/s/AKfycbzKF-c4YbzFrlGYKZr7l6cJew5kDwQ-ou9X3Rcmb9a1NmnvCqsVU3Qgxtb9PxWlTszKFw/exec';
const PUSAT = !!SHEET_ID;
const H_LIS = ['kode', 'nama', 'kontak', 'paket', 'mulai', 'berlaku_sampai', 'catatan'];
const PAKET = { '3bulan': 3, 'semester': 6, 'sekolah': 12 };
// Batas kelas per kode lisensi di server pusat (0 = tanpa batas)
const BATAS_KELAS = { '3bulan': 10, 'semester': 10, 'sekolah': 0 };
const ADMIN_HASH_AWAL = '/0N5d3mVEQ3KiQX9lVth2sntFD6qzqoLUk7bxN9EEQY=';
const SS = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
const H_KELAS = ['kode', 'nama_guru', 'nama_kelas', 'pin_hash', 'dibuat', 'lisensi'];
const H_NILAI = ['kunci', 'kode', 'nama', 'kelas', 'absen', 'xp', 'pangkat', 'misi_selesai',
  'nilai_pasar', 'nilai_loket', 'nilai_leuit', 'nilai_jembatan', 'rata_misi', 'nilai_arena',
  'salah_pahami', 'salah_rencana', 'salah_laksana', 'salah_periksa', 'lencana', 'waktu', 'progres'];
const H_SOAL = ['kode', 'soal_json', 'diubah'];

function sheet_(nama, header) {
  let s = SS.getSheetByName(nama);
  if (!s) { s = SS.insertSheet(nama); s.appendRow(header); s.setFrozenRows(1); }
  else if (s.getLastColumn() < header.length) s.getRange(1, 1, 1, header.length).setValues([header]);
  return s;
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function hash_(s) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'lemburverse|' + s, Utilities.Charset.UTF_8));
}
const up_ = v => String(v || '').trim().toUpperCase();
const norm_ = v => String(v || '').trim().toLowerCase().replace(/\s+/g, ' ');
const kunci_ = (kode, kelas, nama) => [kode, kelas, nama].map(norm_).join('|');

function cariKelas_(kode) {
  const v = sheet_('Kelas', H_KELAS).getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (up_(v[i][0]) === kode) return { row: i + 1, kode: v[i][0], guru: v[i][1], kelas: v[i][2], pin: v[i][3], lis: up_(v[i][5]) };
  }
  return null;
}
function cekPin_(kode, pin) {
  const k = cariKelas_(kode);
  return k && k.pin === hash_(String(pin || '')) ? k : null;
}
function baris_(namaSheet, header, kolom, nilai) {
  const s = sheet_(namaSheet, header), v = s.getDataRange().getValues(), c = header.indexOf(kolom);
  for (let i = 1; i < v.length; i++) if (String(v[i][c]) === nilai) return { s, row: i + 1, data: v[i] };
  return { s, row: 0, data: null };
}
function dataNilai_(kode) {
  const v = sheet_('Nilai', H_NILAI).getDataRange().getValues();
  return v.slice(1).filter(r => up_(r[1]) === kode).map(r => {
    const o = {};
    H_NILAI.forEach((k, i) => { if (k !== 'progres' && k !== 'kunci') o[k] = r[i]; });
    return o;
  });
}
// ---------- lisensi ----------
const PROP = () => PropertiesService.getScriptProperties();
function adminOk_(pin) { return hash_(String(pin || '')) === (PROP().getProperty('ADMIN_HASH') || ADMIN_HASH_AWAL); }
function tambahBulan_(d, n) { const x = new Date(d.getTime()); x.setMonth(x.getMonth() + n); return x; }
function infoLisensi_(kode) {
  const b = baris_('Lisensi', H_LIS, 'kode', up_(kode));
  if (!b.data) return { ok: true, ada: false, aktif: false, pesan: 'Kode lisensi tidak ditemukan.' };
  const sampai = new Date(b.data[5]);
  return { ok: true, ada: true, aktif: sampai.getTime() > Date.now(), sampai: sampai.toISOString(), paket: b.data[3] };
}
// Server pusat: kode lisensi ditempel langsung ke kelas guru (tanpa Google Sheet sendiri)
function lisensiKelas_(k) {
  if (!PUSAT) return statusLisensi_(false);
  if (!k || !k.lis) return { aktif: false, kode: '' };
  const o = infoLisensi_(k.lis);
  return { aktif: !!o.aktif, ada: !!o.ada, kode: k.lis, sampai: o.sampai || '', paket: o.paket || '' };
}
function jumlahKelasLisensi_(kl, kecuali) {
  const v = sheet_('Kelas', H_KELAS).getDataRange().getValues();
  return v.slice(1).filter(r => up_(r[5]) === kl && up_(r[0]) !== kecuali).length;
}
// Dipakai server sekolah: menanyakan status kode lisensi ke server pusat (disimpan sementara 6 jam)
function statusLisensi_(paksa) {
  if (PUSAT) return { aktif: false, demo: true, kode: '' };
  const kode = PROP().getProperty('LISENSI') || '';
  if (!kode) return { aktif: false, kode: '' };
  const cache = CacheService.getScriptCache(), kunci = 'lis_' + kode;
  if (!paksa) { const v = cache.get(kunci); if (v) return JSON.parse(v); }
  let o = null;
  try { o = JSON.parse(UrlFetchApp.fetch(LISENSI_URL + '?aksi=cekLisensi&kode=' + encodeURIComponent(kode), { muteHttpExceptions: true }).getContentText()); } catch (e) { o = null; }
  if (!o || !o.ok) {
    const lama = JSON.parse(PROP().getProperty('LISENSI_TERAKHIR') || 'null');
    if (lama && lama.kode === kode) return Object.assign(lama, { aktif: new Date(lama.sampai).getTime() > Date.now() });
    return { aktif: false, kode, pesan: 'Server lisensi belum bisa dihubungi. Coba lagi nanti.' };
  }
  const r = { aktif: !!o.aktif, ada: !!o.ada, kode, sampai: o.sampai || '', paket: o.paket || '' };
  cache.put(kunci, JSON.stringify(r), 21600);
  if (o.ada) PROP().setProperty('LISENSI_TERAKHIR', JSON.stringify(r));
  return r;
}
function buatKodeLisensi_() {
  const h = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789', acak = n => { let s = ''; for (let i = 0; i < n; i++) s += h[Math.floor(Math.random() * h.length)]; return s; };
  let k = '';
  do { k = 'LIS-' + acak(4) + '-' + acak(4); } while (baris_('Lisensi', H_LIS, 'kode', k).data);
  return k;
}
function daftarLisensi_() {
  const v = sheet_('Lisensi', H_LIS).getDataRange().getValues().slice(1);
  return v.filter(r => r[0]).map(r => ({ kode: r[0], nama: r[1], kontak: String(r[2]), paket: r[3], mulai: new Date(r[4]).toISOString(), sampai: new Date(r[5]).toISOString(), catatan: r[6], aktif: new Date(r[5]).getTime() > Date.now() })).reverse();
}

function ambilSoal_(kode) {
  const b = baris_('Soal', H_SOAL, 'kode', kode);
  if (!b.data) return [];
  try { return JSON.parse(b.data[1]) || []; } catch (e) { return []; }
}
// Soal untuk siswa: tanpa kunci jawaban dan pembahasan (kunci tetap di server)
function soalSiswa_(q) {
  const o = { id: q.id, tipe: q.tipe, teks: q.teks, pre: q.pre || '', suf: q.suf || '' };
  if (q.tipe === 'cerita') { o.lx = q.lx; o.ly = q.ly; }
  if (q.tipe === 'pg') o.opsi = q.opsi;
  return o;
}
const angka_ = v => typeof v === 'number' ? v : Number(String(v).replace(/\./g, '').replace(',', '.'));
function cocok_(q, j) {
  j = j || {};
  if (q.tipe === 'cerita') return angka_(j.x) === Number(q.x) && angka_(j.y) === Number(q.y);
  if (q.tipe === 'pg') return Number(j.k) === Number(q.kunci);
  return angka_(j.v) === Number(q.jawab);
}

function doGet(e) {
  const p = e.parameter || {}, a = p.aksi, kode = up_(p.kode);
  try {
    if (a === 'cekKelas') {
      const k = cariKelas_(kode);
      return out_(k ? { ok: true, guru: k.guru, kelas: k.kelas } : { ok: false, pesan: 'Kode kelas tidak ditemukan. Tanyakan lagi kode kelasnya ke gurumu.' });
    }
    if (a === 'soal') return out_({ ok: true, soal: ambilSoal_(kode).map(soalSiswa_) });
    if (a === 'soalGuru') {
      if (!cekPin_(kode, p.pin)) return out_({ ok: false, pesan: 'Kode kelas atau PIN guru salah.' });
      return out_({ ok: true, soal: ambilSoal_(kode) });
    }
    if (a === 'info') {
      if (!cekPin_(kode, p.pin)) return out_({ ok: false, pesan: 'Kode kelas atau PIN guru salah.' });
      return out_({ ok: true, url: SHEET_ID ? '' : SS.getUrl() });
    }
    if (a === 'cekLisensi') {
      if (!PUSAT) return out_({ ok: false, pesan: 'Bukan server lisensi.' });
      return out_(infoLisensi_(p.kode));
    }
    if (a === 'statusLisensi') {
      const kk = cekPin_(kode, p.pin);
      if (!kk) return out_({ ok: false, pesan: 'Kode kelas atau PIN guru salah.' });
      return out_(Object.assign({ ok: true }, PUSAT ? lisensiKelas_(kk) : statusLisensi_(p.segarkan === '1')));
    }
    if (a === 'progres') {
      const b = baris_('Nilai', H_NILAI, 'kunci', kunci_(kode, p.kelas, p.nama));
      return out_({ ok: true, progres: b.data ? b.data[H_NILAI.indexOf('progres')] : null });
    }
    if (a === 'juara') {
      const d = dataNilai_(kode).map(r => ({ nama: r.nama, kelas: r.kelas, xp: r.xp, nilai_arena: r.nilai_arena }))
        .sort((x, y) => (y.xp - x.xp) || (y.nilai_arena - x.nilai_arena)).slice(0, 10);
      return out_({ ok: true, data: d });
    }
    if (a === 'daftar') {
      if (!cekPin_(kode, p.pin)) return out_({ ok: false, pesan: 'Kode kelas atau PIN guru salah.' });
      return out_({ ok: true, data: dataNilai_(kode) });
    }
    return out_({ ok: true, pesan: 'Lemburverse API aktif', versi: VERSI, demo: !!SHEET_ID });
  } catch (err) {
    return out_({ ok: false, pesan: 'Terjadi kesalahan di server: ' + err });
  }
}

function doPost(e) {
  let d = {};
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, pesan: 'Data tidak terbaca.' }); }
  const a = d.aksi, kode = up_(d.kode), lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (a === 'buatKelas') {
      const guru = String(d.nama_guru || '').trim().slice(0, 60), kelas = String(d.nama_kelas || '').trim().slice(0, 60), pin = String(d.pin || '');
      if (guru.length < 3 || !kelas || !/^\d{4,8}$/.test(pin)) return out_({ ok: false, pesan: 'Lengkapi nama guru, nama kelas, dan PIN 4–8 angka.' });
      const huruf = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
      let k = '';
      do { k = 'LMB-'; for (let i = 0; i < 4; i++) k += huruf[Math.floor(Math.random() * huruf.length)]; } while (cariKelas_(k));
      sheet_('Kelas', H_KELAS).appendRow([k, guru, kelas, hash_(pin), new Date()]);
      return out_({ ok: true, kode: k, guru, kelas });
    }
    if (a === 'masukGuru') {
      const k = cekPin_(kode, d.pin);
      return out_(k ? { ok: true, guru: k.guru, kelas: k.kelas } : { ok: false, pesan: 'Kode kelas atau PIN guru salah.' });
    }
    if (a === 'gantiPin') {
      const k = cekPin_(kode, d.pin);
      if (!k) return out_({ ok: false, pesan: 'PIN lama salah.' });
      if (!/^\d{4,8}$/.test(String(d.pin_baru || ''))) return out_({ ok: false, pesan: 'PIN baru harus 4–8 angka.' });
      sheet_('Kelas', H_KELAS).getRange(k.row, 4).setValue(hash_(String(d.pin_baru)));
      return out_({ ok: true });
    }
    if (a === 'cekJawab') {
      const q = ambilSoal_(kode).find(s => String(s.id) === String(d.id));
      if (!q) return out_({ ok: false, pesan: 'Soal tidak ditemukan. Mungkin baru saja diubah guru.' });
      return out_({ ok: true, benar: cocok_(q, d.jawab) });
    }
    if (a === 'bahas') {
      const ids = (d.ids || []).map(String), semua = ambilSoal_(kode);
      return out_({ ok: true, soal: semua.filter(s => ids.indexOf(String(s.id)) >= 0) });
    }
    if (a === 'simpanLisensi') {
      const kk = cekPin_(kode, d.pin);
      if (!kk) return out_({ ok: false, pesan: 'Kode kelas atau PIN guru salah.' });
      const kl = up_(d.lisensi);
      if (!/^LIS-[A-Z0-9]{4}-[A-Z0-9]{4}$/.test(kl)) return out_({ ok: false, pesan: 'Format kode lisensi belum sesuai, contoh: LIS-7K2Q-M9XD.' });
      if (PUSAT) {
        const o = infoLisensi_(kl);
        if (!o.ada) return out_({ ok: false, pesan: 'Kode lisensi tidak ditemukan. Periksa lagi kodenya.' });
        const batas = BATAS_KELAS[o.paket] || 0;
        if (batas && jumlahKelasLisensi_(kl, kode) >= batas) return out_({ ok: false, pesan: 'Kode lisensi ini sudah dipakai di ' + batas + ' kelas (batas Lisensi Guru). Hubungi admin untuk Lisensi Sekolah.' });
        sheet_('Kelas', H_KELAS).getRange(kk.row, 6).setValue(kl);
        return out_(Object.assign({ ok: true }, lisensiKelas_(Object.assign(kk, { lis: kl }))));
      }
      const lama = PROP().getProperty('LISENSI');
      PROP().setProperty('LISENSI', kl);
      const st = statusLisensi_(true);
      if (!st.ada) { if (lama) PROP().setProperty('LISENSI', lama); else PROP().deleteProperty('LISENSI'); return out_({ ok: false, pesan: st.pesan || 'Kode lisensi tidak ditemukan. Periksa lagi kodenya.' }); }
      return out_(Object.assign({ ok: true }, st));
    }
    if (a === 'adminMasuk') return out_(PUSAT && adminOk_(d.admin_pin) ? { ok: true } : { ok: false, pesan: 'PIN admin salah.' });
    if (a === 'daftarLisensi') {
      if (!PUSAT || !adminOk_(d.admin_pin)) return out_({ ok: false, pesan: 'PIN admin salah.' });
      return out_({ ok: true, data: daftarLisensi_() });
    }
    if (a === 'buatLisensi') {
      if (!PUSAT || !adminOk_(d.admin_pin)) return out_({ ok: false, pesan: 'PIN admin salah.' });
      const n = PAKET[d.paket]; if (!n) return out_({ ok: false, pesan: 'Paket tidak dikenal.' });
      const nama = String(d.nama || '').trim().slice(0, 80); if (nama.length < 3) return out_({ ok: false, pesan: 'Isi nama pembeli.' });
      const k = buatKodeLisensi_(), mulai = new Date(), sampai = tambahBulan_(mulai, n);
      sheet_('Lisensi', H_LIS).appendRow([k, nama, "'" + String(d.kontak || '').trim().slice(0, 30), d.paket, mulai, sampai, String(d.catatan || '').slice(0, 200)]);
      return out_({ ok: true, kode: k, nama, paket: d.paket, sampai: sampai.toISOString() });
    }
    if (a === 'perpanjangLisensi') {
      if (!PUSAT || !adminOk_(d.admin_pin)) return out_({ ok: false, pesan: 'PIN admin salah.' });
      const n = PAKET[d.paket]; if (!n) return out_({ ok: false, pesan: 'Paket tidak dikenal.' });
      const b = baris_('Lisensi', H_LIS, 'kode', up_(d.kode)); if (!b.data) return out_({ ok: false, pesan: 'Kode lisensi tidak ditemukan.' });
      const lama = new Date(b.data[5]), dasar = lama.getTime() > Date.now() ? lama : new Date(), sampai = tambahBulan_(dasar, n);
      b.s.getRange(b.row, 4).setValue(d.paket); b.s.getRange(b.row, 6).setValue(sampai);
      return out_({ ok: true, kode: b.data[0], sampai: sampai.toISOString() });
    }
    if (a === 'gantiAdminPin') {
      if (!PUSAT || !adminOk_(d.admin_pin)) return out_({ ok: false, pesan: 'PIN admin lama salah.' });
      if (!/^\d{6,10}$/.test(String(d.baru || ''))) return out_({ ok: false, pesan: 'PIN admin baru harus 6–10 angka.' });
      PROP().setProperty('ADMIN_HASH', hash_(String(d.baru))); return out_({ ok: true });
    }
    if (a === 'simpanSoal') {
      const kk = cekPin_(kode, d.pin);
      if (!kk) return out_({ ok: false, pesan: 'Kode kelas atau PIN guru salah.' });
      if (!lisensiKelas_(kk).aktif) return out_({ ok: false, lisensi: false, pesan: 'Lisensi belum aktif atau sudah habis. Masukkan atau perpanjang kode lisensi di tab Info Kelas.' });
      const soal = (Array.isArray(d.soal) ? d.soal.slice(0, 60) : []).map((q, i) => Object.assign({}, q, { id: q.id || ('s' + Date.now() + i) }));
      const json = JSON.stringify(soal);
      const b = baris_('Soal', H_SOAL, 'kode', kode);
      if (b.row) b.s.getRange(b.row, 2, 1, 2).setValues([[json, new Date()]]);
      else b.s.appendRow([kode, json, new Date()]);
      return out_({ ok: true });
    }
    if (a === 'simpan') {
      if (!cariKelas_(kode)) return out_({ ok: false, pesan: 'Kode kelas tidak ditemukan.' });
      const key = kunci_(kode, d.kelas, d.nama), b = baris_('Nilai', H_NILAI, 'kunci', key);
      const row = H_NILAI.map(h => h === 'kunci' ? key : h === 'kode' ? kode : h === 'waktu' ? new Date() : (d[h] === undefined ? '' : d[h]));
      if (b.row) b.s.getRange(b.row, 1, 1, row.length).setValues([row]);
      else b.s.appendRow(row);
      return out_({ ok: true });
    }
    return out_({ ok: false, pesan: 'Aksi tidak dikenal.' });
  } catch (err) {
    return out_({ ok: false, pesan: 'Terjadi kesalahan di server: ' + err });
  } finally {
    lock.releaseLock();
  }
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('🎮 Lemburverse').addItem('Cara mengaktifkan server', 'panduan_').addToUi();
  try { petunjuk_(); } catch (e) {}
}
// Membuat tab "Petunjuk" otomatis saat Sheet dibuka pertama kali
function petunjuk_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss || ss.getSheetByName('Petunjuk')) return;
  const awal = ss.getSheets()[0];
  const s = awal.getLastRow() === 0 && ['Kelas', 'Nilai', 'Soal'].indexOf(awal.getName()) < 0 ? awal.setName('Petunjuk') : ss.insertSheet('Petunjuk', 0);
  const baris = [
    ['LEMBURVERSE: JAWARA SPLDV – Data Sekolah'], [''],
    ['Cara mengaktifkan (sekali saja, TANPA coding):'],
    ['1. Klik menu Ekstensi > Apps Script. Jangan ubah tulisan apa pun di sana.'],
    ['2. Klik tombol biru Terapkan > Deployment baru > ikon roda gigi > Aplikasi web.'],
    ['3. Pada "Yang memiliki akses" pilih Siapa saja, lalu klik Terapkan.'],
    ['4. Klik Izinkan akses > pilih akun > Lanjutan > Buka Lemburverse Server (tidak aman) > Izinkan.'],
    ['5. Klik Salin pada URL aplikasi web.'],
    ['6. Buka game Lemburverse > tab Guru > Sambungkan Sheet sekolah > tempel URL > Sambungkan.'], [''],
    ['Tab Kelas, Nilai, dan Soal dibuat otomatis oleh game. Jangan ubah nama tab dan baris judulnya.'],
    ['Panduan bergambar: https://meyfanurisnaeni5-commits.github.io/lemburverse/panduan.html']
  ];
  s.getRange(1, 1, baris.length, 1).setValues(baris);
  s.getRange('A1').setFontSize(16).setFontWeight('bold').setFontColor('#2e7d32');
  s.getRange('A3').setFontWeight('bold');
  s.setColumnWidth(1, 760);
}
function panduan_() {
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial;font-size:14px;line-height:1.5">' +
    '<p><b>Tidak perlu mengubah kode apa pun.</b></p><ol>' +
    '<li>Klik menu <b>Ekstensi &gt; Apps Script</b>.</li>' +
    '<li>Klik tombol biru <b>Terapkan &gt; Deployment baru</b>.</li>' +
    '<li>Klik ikon roda gigi, pilih <b>Aplikasi web</b>.</li>' +
    '<li>Pada <b>Yang memiliki akses</b>, pilih <b>Siapa saja</b>. Klik <b>Terapkan</b>.</li>' +
    '<li>Klik <b>Izinkan akses</b>, pilih akun Anda, klik <b>Lanjutan</b>, lalu <b>Buka ... (tidak aman)</b>, lalu <b>Izinkan</b>.</li>' +
    '<li>Klik <b>Salin</b> pada URL aplikasi web.</li>' +
    '<li>Buka game Lemburverse &gt; <b>Guru</b> &gt; <b>Sambungkan Google Sheet sekolah</b>, tempel URL, klik <b>Sambungkan</b>.</li></ol></div>'
  ).setWidth(460).setHeight(400);
  SpreadsheetApp.getUi().showModalDialog(html, 'Mengaktifkan server Lemburverse');
}
/** Opsional: menyiapkan tab Kelas, Nilai, Soal. */
function siapkan() {
  sheet_('Kelas', H_KELAS); sheet_('Nilai', H_NILAI); sheet_('Soal', H_SOAL);
  const awal = SS.getSheetByName('Sheet1') || SS.getSheetByName('Sheet 1');
  if (awal && SS.getSheets().length > 1) SS.deleteSheet(awal);
  Logger.log('Siap: ' + SS.getUrl());
}
