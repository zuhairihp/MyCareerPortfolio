/**
 * My Career Portfolio: penghubung antara website dan Google Drive.
 * Menyimpan satu fail Excel dan lampiran dalam folder "My Career Portfolio".
 * Skop drive.file: skrip ini hanya boleh melihat fail yang dicipta olehnya sendiri.
 */
const FOLDER = 'My Career Portfolio';
const LAMPIRAN = 'Lampiran';
const FAIL = 'Portfolio_Kerjaya.xlsx';
const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const JENIS = /^(image\/(jpeg|png|webp|gif|heic|heif)|application\/pdf)$/;
const HAD_CUBAAN = 5;
const TEMPOH_ADMIN = 21600; // 6 jam

function doGet() {
  return ContentService.createTextOutput('My Career Portfolio: sambungan aktif.');
}

function doPost(e) {
  let hasil;
  try {
    const p = JSON.parse(e.postData.contents);
    const terbuka = { status: status_, cipta: cipta_, masuk: masuk_ };
    const baca = { buka: buka_, gambar: gambar_, tetap: tetap_ };
    const tulis = { simpan: simpan_, lampir: lampir_ };
    const ada = function (o) { return Object.prototype.hasOwnProperty.call(o, p.aksi); };
    if (ada(terbuka)) hasil = terbuka[p.aksi](p);
    else if (ada(baca)) { semakPeranti_(p); hasil = baca[p.aksi](p); }
    else if (ada(tulis)) { semakAdmin_(p); hasil = tulis[p.aksi](p); }
    else throw Error('Permintaan tidak dikenali.');
  } catch (x) {
    hasil = { ralat: x.message || String(x) };
  }
  return ContentService.createTextOutput(JSON.stringify(hasil)).setMimeType(ContentService.MimeType.JSON);
}

/** Lupa kata laluan admin? Jalankan fungsi ini dalam editor, kemudian tetapkan yang baharu pada peranti yang masih bersambung. */
function padamKataLaluan() {
  PropertiesService.getScriptProperties().deleteProperty('ADMIN');
  CacheService.getScriptCache().remove('GAGAL');
}

/** Putuskan semua peranti. Selepas ini, log masuk semula dengan kata laluan admin pada setiap peranti. */
function putuskanSemuaPeranti() {
  const s = PropertiesService.getScriptProperties();
  s.deleteProperty('PERANTI');
  if (s.getProperty('ADMIN')) s.setProperty('KATA', 'ditutup');
}

/* ---------- Akses: kunci peranti untuk membaca, sesi admin untuk menulis ---------- */
function sifat_(k, v) {
  const s = PropertiesService.getScriptProperties();
  if (v !== undefined) s.setProperty(k, v);
  return s.getProperty(k);
}
function cincang_(garam, token) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, garam + token));
}
function kunci_(f) {
  const l = LockService.getScriptLock();
  l.waitLock(25000);
  try { return f(); } finally { l.releaseLock(); }
}
function status_() {
  return { sedia: !!(sifat_('KATA') || sifat_('ADMIN')), admin: !!sifat_('ADMIN') };
}
function garam_(token) {
  const g = Utilities.getUuid();
  return g + '|' + cincang_(g, token);
}
function padan_(rekod, token) {
  const s = String(rekod || '').split('|');
  return s.length === 2 && typeof token === 'string' && cincang_(s[0], token) === s[1];
}
function rawak_() {
  return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
}
function cipta_(p) {
  if (!/^[0-9a-f]{64}$/.test(p.token || '')) throw Error('Kunci peranti tidak sah.');
  return kunci_(function () {
    if (status_().sedia) throw Error('Portfolio ini sudah ada pemilik.');
    sifat_('KATA', garam_(p.token));
    return { ok: true };
  });
}
function semakPeranti_(p) {
  if (padan_(sifat_('KATA'), p.token)) return;
  if (typeof p.token === 'string' && JSON.parse(sifat_('PERANTI') || '[]').indexOf(cincang_('', p.token)) >= 0) return;
  throw Error('Peranti belum disambungkan.');
}
function semakAdmin_(p) {
  const c = CacheService.getScriptCache(), k = 'S' + cincang_('', String(p.admin || ''));
  if (!p.admin || c.get(k) !== '1') throw Error('Sesi admin tamat.');
  c.put(k, '1', TEMPOH_ADMIN);
}
function sesi_() {
  const a = rawak_();
  CacheService.getScriptCache().put('S' + cincang_('', a), '1', TEMPOH_ADMIN);
  return a;
}
/** Kata laluan yang betul memberi sesi admin dan kunci peranti baharu jika perlu. */
function masuk_(p) {
  return kunci_(function () {
    const c = CacheService.getScriptCache(), gagal = Number(c.get('GAGAL') || 0);
    if (!sifat_('ADMIN')) throw Error('Kata laluan admin belum ditetapkan.');
    if (gagal >= HAD_CUBAAN) throw Error('Terlalu banyak cubaan. Cuba semula selepas 15 minit.');
    if (!padan_(sifat_('ADMIN'), p.sandi)) {
      c.put('GAGAL', String(gagal + 1), 900);
      throw Error('Kata laluan salah.');
    }
    c.remove('GAGAL');
    const h = { admin: sesi_() };
    try { semakPeranti_(p); } catch (x) {
      const senarai = JSON.parse(sifat_('PERANTI') || '[]');
      h.peranti = rawak_();
      senarai.push(cincang_('', h.peranti));
      sifat_('PERANTI', JSON.stringify(senarai.slice(-20)));
    }
    return h;
  });
}
/** Tetapkan kata laluan kali pertama (peranti bersambung) atau tukar (sesi admin). */
function tetap_(p) {
  if (!/^[0-9a-f]{64}$/.test(p.sandi || '')) throw Error('Kata laluan tidak sah.');
  return kunci_(function () {
    if (sifat_('ADMIN')) semakAdmin_(p);
    sifat_('ADMIN', garam_(p.sandi));
    return { admin: sesi_() };
  });
}

/* ---------- Fail ---------- */
function maklumat_(id) {
  try {
    const f = Drive.Files.get(id, { fields: 'id,name,md5Checksum,trashed,mimeType,thumbnailLink,size' });
    return f.trashed ? null : f;
  } catch (x) {
    if (/not found|404/i.test(x.message)) return null;
    throw x;
  }
}
function folder_(kunci, nama, induk) {
  const id = sifat_(kunci);
  if (id && maklumat_(id)) return id;
  const r = { name: nama, mimeType: 'application/vnd.google-apps.folder' };
  if (induk) r.parents = [induk];
  return sifat_(kunci, Drive.Files.create(r, null, { fields: 'id' }).id);
}
function ambil_(url) {
  const r = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  return r.getResponseCode() === 200 ? r.getBlob() : null;
}
function kandungan_(id) {
  return ambil_('https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(id) + '?alt=media');
}
function buka_() {
  const id = sifat_('FAIL');
  if (!id) return { ada: false };
  const f = maklumat_(id);
  if (!f) return { ada: false, hilang: true };
  const b = kandungan_(id);
  if (!b) throw Error('Fail Excel tidak dapat dibaca dari Google Drive.');
  return { ada: true, nama: f.name, versi: f.md5Checksum, data: Utilities.base64Encode(b.getBytes()) };
}
function simpan_(p) {
  const bait = Utilities.base64Decode(p.data || '');
  if (bait.length < 1000 || bait[0] !== 0x50 || bait[1] !== 0x4b) throw Error('Kandungan Excel tidak sah, jadi fail tidak diubah.');
  return kunci_(function () {
    const blob = Utilities.newBlob(bait, XLSX, FAIL), id = sifat_('FAIL'), f = id ? maklumat_(id) : null;
    let r;
    if (f) {
      if (!p.paksa && p.versi !== f.md5Checksum) return { konflik: true };
      r = Drive.Files.update({}, id, blob, { fields: 'id,name,md5Checksum' });
    } else {
      r = Drive.Files.create({ name: FAIL, mimeType: XLSX, parents: [folder_('FOLDER', FOLDER)] }, blob, { fields: 'id,name,md5Checksum' });
      sifat_('FAIL', r.id);
    }
    return { versi: r.md5Checksum, nama: r.name };
  });
}
function lampir_(p) {
  if (!JENIS.test(p.jenis || '')) throw Error('Hanya gambar dan PDF boleh dimuat naik.');
  const nama = String(p.nama || 'Lampiran').replace(/[\\/:*?"<>|\u0000-\u001f]/g, ' ').slice(0, 120);
  const blob = Utilities.newBlob(Utilities.base64Decode(p.data || ''), p.jenis, nama);
  const induk = kunci_(function () { return folder_('LAMPIRAN', LAMPIRAN, folder_('FOLDER', FOLDER)); });
  const f = Drive.Files.create({ name: nama, parents: [induk] }, blob, { fields: 'id' });
  return { id: f.id, pautan: 'https://drive.google.com/file/d/' + f.id + '/view' };
}
function gambar_(p) {
  if (!/^[\w-]{10,100}$/.test(p.id || '')) throw Error('Fail tidak sah.');
  const f = maklumat_(p.id);
  if (!f || !JENIS.test(f.mimeType)) throw Error('Fail tidak dijumpai.');
  let b = f.thumbnailLink ? ambil_(f.thumbnailLink.replace(/=s\d+[^=]*$/, '=s1400')) : null;
  if (!b && /^image\/(jpeg|png|webp|gif)$/.test(f.mimeType)) b = kandungan_(p.id);
  if (!b) throw Error('Pratonton belum tersedia.');
  return { jenis: b.getContentType(), data: Utilities.base64Encode(b.getBytes()) };
}
