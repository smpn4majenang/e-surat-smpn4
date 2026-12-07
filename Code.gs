/**
 * E-SURAT — SMP NEGERI 4 MAJENANG
 * Backend Google Apps Script + Google Sheet.
 *
 * CARA PASANG (ringkas; lengkap di PANDUAN.txt):
 * 1. Buat Google Sheet baru. Buka Extensions > Apps Script.
 * 2. Hapus isi Code.gs bawaan, tempel file ini, simpan.
 * 3. Jalankan fungsi SetupTemplate() sekali (beri izin saat diminta).
 *    (setup() juga bisa dipakai — sama saja, memanggil SetupTemplate.)
 * 4. Deploy > New deployment > Web app. Execute as: Me.
 *    Who has access: Anyone. Salin URL /exec.
 * 5. Tempel URL /exec itu ke konstanta WEBAPP_URL di index.html.
 *
 * API JSON:
 *   GET  ?action=ping | list&sheet=NamaTab | getProfil | getMaster
 *        | getPengguna | backup
 *   POST {action:"saveProfil"|"add"|"update"|"delete"|"saveMaster"
 *        |"login"|"addPengguna"|"updatePengguna"|"deletePengguna"|"hapusDemo", ...}
 * Semua respons: {ok:true, data:...} atau {ok:false, error:"..."}
 * Kata sandi disimpan sebagai hash SHA-256 (hex), tidak pernah
 * dikembalikan dalam respons list/getPengguna.
 */

/* ================= KONFIGURASI TAB & HEADER ================= */
var SHEETS = {
  Profil:     ["Kunci", "Nilai"],
  SuratMasuk: ["ID","NoAgenda","TglTerima","NoSurat","TglSurat","Pengirim","Perihal","Lampiran","Sifat","Status","FileLink","Keterangan","Dibuat"],
  SuratKeluar:["ID","NoAgenda","TglKirim","NoSurat","TglSurat","Tujuan","Perihal","Lampiran","Sifat","Status","FileLink","Keterangan","Dibuat"],
  Disposisi:  ["ID","SuratID","NoAgenda","Dari","Kepada","Isi","BatasWaktu","Status","TglSelesai","Catatan","Dibuat"],
  SPPD:       ["ID","Nama","NIP","Tujuan","Keperluan","TglBerangkat","TglKembali","Status","Keterangan"],
  Pegawai:    ["ID","NIP","Nama","Jabatan","Golongan","Unit","NoHP","Email","Status"],
  Pengguna:   ["ID","Username","Nama","Peran","KataSandi","Status"],
  MasterData: ["ID","Jenis","Nilai","Keterangan"]
};
var DATA_TABS = ["SuratMasuk","SuratKeluar","Disposisi","SPPD","Pegawai","MasterData"];
var DEFAULT_ADMIN_USER = "admin";
var DEFAULT_ADMIN_PASS = "admin123";

/* ================= BANTUAN UMUM ================= */
function getSS() {
  var ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) { ss = null; }
  if (!ss) {
    var id = PropertiesService.getScriptProperties().getProperty("SPREADSHEET_ID");
    if (id) ss = SpreadsheetApp.openById(id);
  }
  return ss;
}
function getSheet_(name) {
  var ss = getSS();
  if (!ss) throw new Error("Spreadsheet tidak ditemukan. Jalankan setup() dari Sheet yang benar.");
  var sh = ss.getSheetByName(name);
  if (!sh) throw new Error("Tab '" + name + "' tidak ditemukan. Jalankan setup().");
  return sh;
}
function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
function sha256hex_(text) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(text), Utilities.Charset.UTF_8);
  return bytes.map(function (b) { var v = (b + 256) % 256; return ("0" + v.toString(16)).slice(-2); }).join("");
}
function isHash_(v) { return typeof v === "string" && /^[0-9a-f]{64}$/.test(v); }
function normalisasiKataSandi_(v) { return isHash_(v) ? v : sha256hex_(v); }
function fmtCell_(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return (v === null || v === undefined) ? "" : v;
}
function sheetToObjects_(name) {
  var sh = getSheet_(name);
  var headers = SHEETS[name];
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, headers.length).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var row = vals[i];
    var obj = {};
    var kosong = true;
    for (var j = 0; j < headers.length; j++) {
      var v = fmtCell_(row[j]);
      obj[headers[j]] = v;
      if (String(v) !== "") kosong = false;
    }
    if (!kosong) out.push(obj);
  }
  return out;
}
function rowToArray_(name, obj) {
  var headers = SHEETS[name];
  return headers.map(function (h) { return (obj[h] === undefined || obj[h] === null) ? "" : obj[h]; });
}
function cariBaris_(name, id) {
  var sh = getSheet_(name);
  var last = sh.getLastRow();
  if (last < 2) return -1;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return i + 2; // nomor baris sheet
  }
  return -1;
}
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.tryLock(10000);
  try { return fn(); } finally { try { lock.releaseLock(); } catch (e) {} }
}

/* ================= SETUP & SEED ================= */
function onOpen() {
  try {
    SpreadsheetApp.getUi().createMenu("E-Surat")
      .addItem("Setup Template", "SetupTemplate")
      .addItem("Setup Database", "setup")
      .addToUi();
  } catch (e) {}
}
function SetupTemplate() {
  var ss = getSS();
  if (!ss) throw new Error("Buka script ini dari Google Sheet (Extensions > Apps Script), lalu jalankan SetupTemplate().");
  try { PropertiesService.getScriptProperties().setProperty("SPREADSHEET_ID", ss.getId()); } catch (e) {}
  Object.keys(SHEETS).forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    var headers = SHEETS[name];
    var cur = sh.getRange(1, 1, 1, headers.length).getValues()[0];
    if (cur.join("") === "") {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
    // Header tebal + bekukan baris pertama; data lama tidak dihapus.
    // Aman dijalankan berulang kali.
    sh.getRange(1, 1, 1, headers.length).setFontWeight("bold");
    try { sh.setFrozenRows(1); } catch (e) {}
  });
  seed_();
  return "SetupTemplate selesai. Tab + header + data awal sudah dibuat.";
}
function setup() {
  return SetupTemplate();
}
function seed_() {
  var tgl = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  // Profil
  var profil = sheetToObjects_("Profil");
  if (!profil.length) {
    var sh = getSheet_("Profil");
    [
      ["NamaSekolah", "SMP Negeri 4 Majenang"],
      ["Alamat", "Jl. Majenang-Sepatnunggal KM 7, Desa Sepatnunggal, Kec. Majenang, Kab. Cilacap"],
      ["Telepon", "(0280) 000000"],
      ["Email", "smpn4majenang"],
      ["KepalaSekolah", "Raden Sri Pramana Budiarsa, S.Pd., M.Pd."],
      ["NipKepalaSekolah", "19670830 199203 1 005"],
      ["KopSurat", "PEMERINTAH KABUPATEN CILACAP\nDINAS PENDIDIKAN DAN KEBUDAYAAN\nSMP NEGERI 4 MAJENANG\nJl. Majenang-Sepatnunggal KM 7, Desa Sepatnunggal, Kec. Majenang, Kab. Cilacap"]
    ].forEach(function (r) { sh.appendRow(r); });
  }
  // MasterData
  if (!sheetToObjects_("MasterData").length) {
    var m = getSheet_("MasterData");
    [
      ["demo-md1","Jenis Surat","Undangan",""],
      ["demo-md2","Jenis Surat","Pemberitahuan",""],
      ["demo-md3","Jenis Surat","Permohonan",""],
      ["demo-md4","Jenis Surat","Edaran",""],
      ["demo-md5","Jenis Surat","Keputusan",""],
      ["demo-md6","Sifat Surat","Biasa",""],
      ["demo-md7","Sifat Surat","Segera",""],
      ["demo-md8","Sifat Surat","Sangat Segera",""]
    ].forEach(function (r) { m.appendRow(r); });
  }
  // Pengguna admin
  var users = sheetToObjects_("Pengguna");
  var adaAdmin = users.some(function (u) { return u.Username === DEFAULT_ADMIN_USER; });
  if (!adaAdmin) {
    getSheet_("Pengguna").appendRow(["demo-u1", DEFAULT_ADMIN_USER, "Administrator", "Administrator", sha256hex_(DEFAULT_ADMIN_PASS), "Aktif"]);
  }
  // Pegawai contoh
  if (!sheetToObjects_("Pegawai").length) {
    var p = getSheet_("Pegawai");
    p.appendRow(["demo-p1","19670830 199203 1 005","Raden Sri Pramana Budiarsa, S.Pd., M.Pd.","Kepala Sekolah","IV/a","SMP Negeri 4 Majenang","","","Aktif"]);
    p.appendRow(["demo-p2","197407042008011008","Wartam, S.Pd.","Guru Matematika / Waka Akademik","III/d","SMP Negeri 4 Majenang","08156095823","wartam47@guru.smp.belajar.id","Aktif"]);
    p.appendRow(["demo-p3","","Eti Hidayati Nur Asriani, S.Pd., M.Pd.","Guru","","SMP Negeri 4 Majenang","","","Aktif"]);
  }
  // Surat masuk contoh
  if (!sheetToObjects_("SuratMasuk").length) {
    var sm = getSheet_("SuratMasuk");
    sm.appendRow(["demo-sm1",1,"2026-12-07","800/123/Disdikbud/XII/2026","2026-12-04","Dinas Pendidikan dan Kebudayaan Kab. Cilacap","Undangan Rapat Koordinasi Kepala Sekolah","1 lembar","Segera","Baru","","Data demo","2026-12-07"]);
    sm.appendRow(["demo-sm2",2,"2026-12-07","420/45/SMPN1/XII/2026","2026-12-05","SMP Negeri 1 Wanareja","Permohonan Data Sarana dan Prasarana","-","Biasa","Baru","","Data demo","2026-12-07"]);
    sm.appendRow(["demo-sm3",3,"2026-12-06","027/MGMP-MTK/XII/2026","2026-12-03","MGMP Matematika SMP Kab. Cilacap","Pemberitahuan Pelaksanaan Bedah TKA","2 lembar","Biasa","Diteruskan","","Data demo","2026-12-06"]);
  }
  // Surat keluar contoh
  if (!sheetToObjects_("SuratKeluar").length) {
    var sk = getSheet_("SuratKeluar");
    sk.appendRow(["demo-sk1",1,"2026-12-07","800/56/SMPN4/XII/2026","2026-12-07","Dinas Pendidikan dan Kebudayaan Kab. Cilacap","Pengiriman Laporan Bulanan","1 berkas","Biasa","Terkirim","","Data demo","2026-12-07"]);
    sk.appendRow(["demo-sk2",2,"2026-12-06","800/55/SMPN4/XII/2026","2026-12-06","SMP Negeri 2 Majenang","Undangan Studi Banding","1 lembar","Biasa","Terkirim","","Data demo","2026-12-06"]);
  }
  // Disposisi contoh
  if (!sheetToObjects_("Disposisi").length) {
    var d = getSheet_("Disposisi");
    d.appendRow(["demo-d1","demo-sm1",1,"Raden Sri Pramana Budiarsa, S.Pd., M.Pd.","Wartam, S.Pd.","Pelajari dan siapkan bahan rapat koordinasi","2026-12-10","Belum Selesai","","","2026-12-07"]);
    d.appendRow(["demo-d2","demo-sm3",3,"Raden Sri Pramana Budiarsa, S.Pd., M.Pd.","Eti Hidayati Nur Asriani, S.Pd., M.Pd.","Koordinasikan pelaksanaan Bedah TKA dengan MGMP","2026-12-09","Belum Selesai","","","2026-12-06"]);
  }
  // SPPD contoh
  if (!sheetToObjects_("SPPD").length) {
    getSheet_("SPPD").appendRow(["demo-sp1","Wartam, S.Pd.","197407042008011008","Cilacap","Rapat Koordinasi MGMP Matematika","2026-12-08","2026-12-08","Rencana","Data demo"]);
  }
}

/* ================= API: GET ================= */
function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    var action = p.action || "ping";
    if (action === "ping") {
      return jsonOut({ ok: true, data: { app: "E-Surat SMPN 4 Majenang", versi: "1.0", waktu: new Date().toISOString() } });
    }
    if (action === "list") {
      if (!SHEETS[p.sheet]) throw new Error("Nama tab tidak dikenal: " + p.sheet);
      return jsonOut({ ok: true, data: sheetToObjects_(p.sheet) });
    }
    if (action === "getProfil") {
      var obj = {};
      sheetToObjects_("Profil").forEach(function (r) { obj[r.Kunci] = r.Nilai; });
      return jsonOut({ ok: true, data: obj });
    }
    if (action === "getMaster") {
      return jsonOut({ ok: true, data: sheetToObjects_("MasterData") });
    }
    if (action === "getPengguna") {
      var users = sheetToObjects_("Pengguna").map(function (u) {
        var c = {}; Object.keys(u).forEach(function (k) { if (k !== "KataSandi") c[k] = u[k]; });
        return c;
      });
      return jsonOut({ ok: true, data: users });
    }
    if (action === "backup") {
      var all = {};
      Object.keys(SHEETS).forEach(function (name) { all[name] = sheetToObjects_(name); });
      return jsonOut({ ok: true, data: all });
    }
    throw new Error("Aksi GET tidak dikenal: " + action);
  } catch (err) {
    return jsonOut({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

/* ================= API: POST ================= */
function doPost(e) {
  try {
    var body = {};
    if (e && e.postData && e.postData.contents) body = JSON.parse(e.postData.contents);
    var action = body.action || "";
    var out = withLock_(function () { return tanganiPost_(action, body); });
    return jsonOut(out);
  } catch (err) {
    return jsonOut({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}
function tanganiPost_(action, body) {
  if (action === "saveProfil") {
    var sh = getSheet_("Profil");
    var rows = sheetToObjects_("Profil");
    Object.keys(body.profil || {}).forEach(function (k) {
      var v = body.profil[k];
      var idx = -1;
      for (var i = 0; i < rows.length; i++) if (rows[i].Kunci === k) { idx = i; break; }
      if (idx >= 0) sh.getRange(idx + 2, 2, 1, 1).setValue(v);
      else sh.appendRow([k, v]);
    });
    var obj = {};
    sheetToObjects_("Profil").forEach(function (r) { obj[r.Kunci] = r.Nilai; });
    return { ok: true, data: obj };
  }
  if (action === "add" || action === "update" || action === "delete") {
    var sheet = body.sheet;
    if (!SHEETS[sheet]) throw new Error("Nama tab tidak dikenal: " + sheet);
    if (sheet === "Pengguna") throw new Error("Gunakan aksi addPengguna/updatePengguna/deletePengguna untuk tab Pengguna.");
    if (action === "add") {
      var row = body.row || {};
      if (!row.ID) row.ID = Utilities.getUuid();
      getSheet_(sheet).appendRow(rowToArray_(sheet, row));
      return { ok: true, data: row };
    }
    if (action === "update") {
      var baris = cariBaris_(sheet, body.id);
      if (baris < 0) throw new Error("Data tidak ditemukan (ID: " + body.id + ").");
      var lama = sheetToObjects_(sheet).filter(function (r) { return String(r.ID) === String(body.id); })[0] || {};
      var gabung = {}; Object.keys(lama).forEach(function (k) { gabung[k] = lama[k]; });
      Object.keys(body.row || {}).forEach(function (k) { gabung[k] = body.row[k]; });
      gabung.ID = body.id;
      getSheet_(sheet).getRange(baris, 1, 1, SHEETS[sheet].length).setValues([rowToArray_(sheet, gabung)]);
      return { ok: true, data: gabung };
    }
    var b = cariBaris_(sheet, body.id);
    if (b < 0) throw new Error("Data tidak ditemukan (ID: " + body.id + ").");
    getSheet_(sheet).deleteRow(b);
    return { ok: true };
  }
  if (action === "saveMaster") {
    var msh = getSheet_("MasterData");
    var last = msh.getLastRow();
    if (last > 1) msh.getRange(2, 1, last - 1, SHEETS.MasterData.length).clearContent();
    (body.rows || []).forEach(function (r) {
      if (!r.ID) r.ID = Utilities.getUuid();
      msh.appendRow(rowToArray_("MasterData", r));
    });
    return { ok: true, data: sheetToObjects_("MasterData") };
  }
  if (action === "login") {
    var users = sheetToObjects_("Pengguna");
    var u = null;
    for (var i = 0; i < users.length; i++) {
      if (users[i].Username === body.username && users[i].Status === "Aktif") { u = users[i]; break; }
    }
    if (!u) return { ok: true, data: null };
    if (u.KataSandi !== body.passHash) return { ok: true, data: null };
    var c = {}; Object.keys(u).forEach(function (k) { if (k !== "KataSandi") c[k] = u[k]; });
    return { ok: true, data: c };
  }
  if (action === "addPengguna") {
    var nu = body.user || {};
    if (!nu.Username) throw new Error("Nama pengguna wajib diisi.");
    var semua = sheetToObjects_("Pengguna");
    if (semua.some(function (x) { return x.Username === nu.Username; })) throw new Error("Nama pengguna sudah dipakai.");
    if (!nu.ID) nu.ID = Utilities.getUuid();
    nu.KataSandi = normalisasiKataSandi_(nu.KataSandi || DEFAULT_ADMIN_PASS);
    getSheet_("Pengguna").appendRow(rowToArray_("Pengguna", nu));
    var nc = {}; Object.keys(nu).forEach(function (k) { if (k !== "KataSandi") nc[k] = nu[k]; });
    return { ok: true, data: nc };
  }
  if (action === "updatePengguna") {
    var br = cariBaris_("Pengguna", body.id);
    if (br < 0) throw new Error("Pengguna tidak ditemukan.");
    var l = sheetToObjects_("Pengguna").filter(function (r) { return String(r.ID) === String(body.id); })[0] || {};
    var g = {}; Object.keys(l).forEach(function (k) { g[k] = l[k]; });
    Object.keys(body.patch || {}).forEach(function (k) { g[k] = body.patch[k]; });
    if (body.patch && body.patch.KataSandi) g.KataSandi = normalisasiKataSandi_(body.patch.KataSandi);
    g.ID = body.id;
    getSheet_("Pengguna").getRange(br, 1, 1, SHEETS.Pengguna.length).setValues([rowToArray_("Pengguna", g)]);
    var gc = {}; Object.keys(g).forEach(function (k) { if (k !== "KataSandi") gc[k] = g[k]; });
    return { ok: true, data: gc };
  }
  if (action === "deletePengguna") {
    var bd = cariBaris_("Pengguna", body.id);
    if (bd < 0) throw new Error("Pengguna tidak ditemukan.");
    var target = sheetToObjects_("Pengguna").filter(function (r) { return String(r.ID) === String(body.id); })[0];
    if (target && target.Peran === "Administrator") {
      var adminAktif = sheetToObjects_("Pengguna").filter(function (x) { return x.Peran === "Administrator" && x.Status === "Aktif"; });
      if (adminAktif.length <= 1) throw new Error("Tidak dapat menghapus administrator terakhir.");
    }
    getSheet_("Pengguna").deleteRow(bd);
    return { ok: true };
  }
  if (action === "hapusDemo") {
    DATA_TABS.forEach(function (name) {
      var sh = getSheet_(name);
      var last = sh.getLastRow();
      if (last < 2) return;
      var ids = sh.getRange(2, 1, last - 1, 1).getValues();
      for (var i = ids.length - 1; i >= 0; i--) {
        if (String(ids[i][0]).indexOf("demo-") === 0) sh.deleteRow(i + 2);
      }
    });
    return { ok: true };
  }
  throw new Error("Aksi POST tidak dikenal: " + action);
}
