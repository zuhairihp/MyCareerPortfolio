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
const HAD_CUBAAN = 8;

function doGet() {
  return ContentService.createTextOutput('My Career Portfolio: sambungan aktif.');
}

function doPost(e) {
  let hasil;
  try {
    const p = JSON.parse(e.postData.contents);
    if (p.aksi === 'status') hasil = { sedia: !!sifat_('KATA') };
    else if (p.aksi === 'cipta') hasil = cipta_(p);
    else {
      semak_(p.token);
      const aksi = { buka: buka_, simpan: simpan_, lampir: lampir_, gambar: gambar_ }[p.aksi];
      if (!aksi) throw Error('Permintaan tidak dikenali.');
      hasil = aksi(p);
    }
  } catch (x) {
    hasil = { ralat: x.message || String(x) };
  }
  return ContentService.createTextOutput(JSON.stringify(hasil)).setMimeType(ContentService.MimeType.JSON);
}

/** Lupa kata laluan? Jalankan fungsi ini dalam editor, kemudian tetapkan yang baharu di website. */
function padamKataLaluan() {
  PropertiesService.getScriptProperties().deleteProperty('KATA');
  CacheService.getScriptCache().remove('GAGAL');
}

/* ---------- Kata laluan ---------- */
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
function cipta_(p) {
  if (!/^[0-9a-f]{64}$/.test(p.token || '')) throw Error('Kata laluan tidak sah.');
  return kunci_(function () {
    if (sifat_('KATA')) throw Error('Kata laluan sudah ditetapkan.');
    const garam = Utilities.getUuid();
    sifat_('KATA', garam + '|' + cincang_(garam, p.token));
    return { ok: true };
  });
}
function semak_(token) {
  const c = CacheService.getScriptCache(), gagal = Number(c.get('GAGAL') || 0);
  if (gagal >= HAD_CUBAAN) throw Error('Terlalu banyak cubaan. Cuba semula selepas 15 minit.');
  const s = (sifat_('KATA') || '').split('|');
  if (s.length !== 2 || typeof token !== 'string' || cincang_(s[0], token) !== s[1]) {
    c.put('GAGAL', String(gagal + 1), 900);
    throw Error('Kata laluan salah.');
  }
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
