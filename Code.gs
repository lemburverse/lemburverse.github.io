/**
 * Lemburverse: Jawara SPLDV — server Google Apps Script
 * Menyimpan kelas (kode + PIN guru), nilai & progres siswa, dan bank soal buatan guru
 * di Google Sheet ini. Pasang lewat: Ekstensi > Apps Script > tempel kode ini >
 * Terapkan > Deployment baru > Aplikasi web (Jalankan sebagai: Saya, Akses: Siapa saja).
 */
const SS = SpreadsheetApp.getActiveSpreadsheet();
const H_KELAS = ['kode', 'nama_guru', 'nama_kelas', 'pin_hash', 'dibuat'];
const H_NILAI = ['kunci', 'kode', 'nama', 'kelas', 'absen', 'xp', 'pangkat', 'misi_selesai',
  'nilai_pasar', 'nilai_loket', 'nilai_leuit', 'nilai_jembatan', 'rata_misi', 'nilai_arena',
  'salah_pahami', 'salah_rencana', 'salah_laksana', 'salah_periksa', 'lencana', 'waktu', 'progres'];
const H_SOAL = ['kode', 'soal_json', 'diubah'];

function sheet_(nama, header) {
  let s = SS.getSheetByName(nama);
  if (!s) { s = SS.insertSheet(nama); s.appendRow(header); s.setFrozenRows(1); }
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
    if (up_(v[i][0]) === kode) return { row: i + 1, kode: v[i][0], guru: v[i][1], kelas: v[i][2], pin: v[i][3] };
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
function ambilSoal_(kode) {
  const b = baris_('Soal', H_SOAL, 'kode', kode);
  if (!b.data) return [];
  try { return JSON.parse(b.data[1]) || []; } catch (e) { return []; }
}

function doGet(e) {
  const p = e.parameter || {}, a = p.aksi, kode = up_(p.kode);
  try {
    if (a === 'cekKelas') {
      const k = cariKelas_(kode);
      return out_(k ? { ok: true, guru: k.guru, kelas: k.kelas } : { ok: false, pesan: 'Kode kelas tidak ditemukan. Tanyakan lagi kode kelasnya ke gurumu.' });
    }
    if (a === 'soal') return out_({ ok: true, soal: ambilSoal_(kode) });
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
    return out_({ ok: true, pesan: 'Lemburverse API aktif' });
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
    if (a === 'simpanSoal') {
      if (!cekPin_(kode, d.pin)) return out_({ ok: false, pesan: 'Kode kelas atau PIN guru salah.' });
      const json = JSON.stringify(Array.isArray(d.soal) ? d.soal.slice(0, 60) : []);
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
