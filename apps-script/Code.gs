// ==========================================================
//  ISI DI SINI: ID spreadsheet database, di antara tanda kutip.
//  ID = bagian URL spreadsheet di antara /d/ dan /edit.
//  Biarkan "" hanya jika script ini dibuka dari menu Ekstensi
//  di spreadsheet database. Jangan unggah ID asli ke GitHub.
// ==========================================================
var SPREADSHEET_ID = "";

// ==========================================
// 0. PINTU MASUK API (dipanggil dari Netlify)
// ==========================================
var MASA_SESI_MS = 12 * 60 * 60 * 1000;

// Jalankan SEKALI dari editor untuk membuat sheet dan memberi izin Spreadsheet + Drive.
function setupAwal() {
  pastikanSemuaSheetAda();
  tesIzinDrivePenuh();
  rahasia_();
}

// Buka Web app URL di browser untuk mengecek versi kode dan database yang terbaca.
function doGet() {
  var info = { ok: true, data: "API LMS CBT aktif", versi: "v3" };
  try {
    var ss = ss_();
    var jumlah = function (nama) {
      var s = ss.getSheetByName(nama);
      return s ? Math.max(0, s.getLastRow() - 1) : 0;
    };
    info.database = ss.getName();
    info.pengguna = jumlah("Users");
    info.soal = jumlah("Soal");
    info.ujian = jumlah("Ujian");
  } catch (e) {
    info.masalah = "Database tidak bisa dibuka: " + e.message;
  }
  return json_(info);
}

function doPost(e) {
  try {
    var req = JSON.parse(e.postData.contents);
    return json_({ ok: true, data: jalankan_(req.fn, req.args || [], req.token) });
  } catch (err) {
    return json_({ ok: false, error: err.message || String(err), kode: err.kode || "" });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Hanya fungsi yang terdaftar di sini yang bisa dipanggil.
// Email dari browser diabaikan; identitas selalu diambil dari sesi login.
function jalankan_(fn, a, token) {
  if (fn === "loginUser") return loginUser(a[0], a[1]);
  if (fn === "getSecurityQuestion") return getSecurityQuestion(a[0]);
  if (fn === "registerUser") return denganKunci_(registerUser, a);
  if (fn === "resetPassword") return denganKunci_(resetPassword, a);

  var user = cekSesi_(token);
  var me = user.email;

  switch (fn) {
    case "getDaftarFolder": return getDaftarFolder(me);
    case "getIsiMateri": return getIsiMateri(a[0], me);
    case "getAllUjian": return getAllUjian(me);
    case "getRiwayatPeserta": return getRiwayatPeserta(me);
    case "getSesiBerjalan": return getSesiBerjalan(me);
    case "mulaiAtauLanjutUjian": return mulaiDenganBatas_(me, a[1], a[2]);
    case "simpanProgresUjian": return simpanProgresUjian(me, a[1], a[2], a[3], a[4], a[5]);
    case "kumpulkanUjian": return kumpulkanUjian(me, a[1], a[2], a[3]);
    case "catatPelanggaranTab": return catatPelanggaranTab(aman_(a[0]), aman_(user.nama), me, Number(a[3]) || 1);
  }

  var khususAdmin = {
    getDashboardStats: getDashboardStats, getLogKecurangan: getLogKecurangan,
    hapusSemuaLogKecurangan: hapusSemuaLogKecurangan, getAllUsers: getAllUsers, addUserManual: addUserManual,
    simpanAksesUser: simpanAksesUser, tambahFolderBaru: tambahFolderBaru, tambahMateriBaru: tambahMateriBaru,
    updateMateri: updateMateri, hapusDataMateri: hapusDataMateri, getDaftarBankSoal: getDaftarBankSoal,
    getDataBankSoal: getDataBankSoal, tambahBankSoal: tambahBankSoal, updateBankSoal: updateBankSoal,
    hapusBankSoal: hapusBankSoal, tambahUjianBaru: tambahUjianBaru, updateUjian: updateUjian,
    hapusUjian: hapusUjian, getRekapNilai: getRekapNilai, berikanIzinUlang: berikanIzinUlang,
    cabutIzinUlang: cabutIzinUlang, uploadSertifikatPeserta: uploadSertifikatPeserta,
    simpanKelulusanDanSertifikat: simpanKelulusanDanSertifikat, uploadGambarSoal: uploadGambarSoal,
    tambahBanyakSoal: tambahBanyakSoal, updateSoal: updateSoal, hapusSoal: hapusSoal
  };
  if (!khususAdmin.hasOwnProperty(fn)) throw new Error("Fungsi tidak dikenal: " + fn);
  if (user.role !== "admin") throw new Error("Akses ditolak. Hanya untuk Admin.");
  if (fn === "simpanAksesUser" || fn === "berikanIzinUlang" || fn === "cabutIzinUlang") a[0] = me;
  if (fn === "addUserManual") return denganKunci_(addUserManual, a);
  return khususAdmin[fn].apply(null, a);
}

function mulaiDenganBatas_(email, namaUjian, tokenUjian) {
  var kunci = "ujian:" + email + ":" + namaUjian;
  if (terkunci_(kunci)) return { status: "gagal", pesan: "Terlalu banyak percobaan. Coba lagi 10 menit." };
  var res = mulaiAtauLanjutUjian(email, namaUjian, tokenUjian);
  if (res.pesan === "Token ujian salah!") catatGagal_(kunci);
  return res;
}

// Mencegah dua permintaan menulis ke sheet secara bersamaan.
function denganKunci_(f, args) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var hasil = f.apply(null, args);
    SpreadsheetApp.flush();
    return hasil;
  } finally {
    lock.releaseLock();
  }
}

// ---------- Tiket bertanda tangan (sesi login & sesi ujian) ----------
function rahasia_() {
  var props = PropertiesService.getScriptProperties();
  var r = props.getProperty("RAHASIA_SESI");
  if (!r) {
    r = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty("RAHASIA_SESI", r);
  }
  return r;
}

function tandaTangan_(teks) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(teks, rahasia_()));
}

function buatTiket_(isi) {
  var badan = Utilities.base64EncodeWebSafe(JSON.stringify(isi), Utilities.Charset.UTF_8);
  return badan + "." + tandaTangan_(badan);
}

function bacaTiket_(tiket, jenis) {
  var p = String(tiket || "").split(".");
  if (p.length !== 2 || tandaTangan_(p[0]) !== p[1]) return null;
  var isi = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(p[0])).getDataAsString("UTF-8"));
  if (isi.jenis !== jenis || isi.exp < Date.now()) return null;
  return isi;
}

function cekSesi_(token) {
  var isi = bacaTiket_(token, "login");
  var user = isi ? getUserByEmail_(isi.email) : null;
  if (!user) {
    var err = new Error("Sesi berakhir. Silakan login ulang.");
    err.kode = "SESI";
    throw err;
  }
  user.email = user.email.trim().toLowerCase();
  return user;
}

// Batasi tebakan password / jawaban keamanan: 5x salah = tunggu 10 menit.
function terkunci_(kunci) {
  return Number(CacheService.getScriptCache().get(kunci) || 0) >= 5;
}
function catatGagal_(kunci) {
  var c = CacheService.getScriptCache();
  c.put(kunci, String(Number(c.get(kunci) || 0) + 1), 600);
}

// Cegah teks dari pengguna dibaca Spreadsheet sebagai rumus.
function aman_(v) {
  var s = String(v === null || v === undefined ? "" : v).trim();
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

// ==========================================================
//  LMS CBT UNY - Code.gs  (Versi dengan: Hak Akses Pengguna,
//  Ujian Sekali Kerja + Izin Ulang, Lanjut Ujian Saat Terputus,
//  Bank Soal Terpisah dari Soal, KKM)
// ==========================================================

// ==========================================
// 0. HELPER UMUM
// ==========================================
function ss_() {
  if (SPREADSHEET_ID) return SpreadsheetApp.openById(SPREADSHEET_ID);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("SPREADSHEET_ID di baris atas Code.gs belum diisi.");
  return ss;
}

function sh_(nama) {
  var s = ss_().getSheetByName(nama);
  if (!s) {
    pastikanSemuaSheetAda();
    s = ss_().getSheetByName(nama);
  }
  return s;
}

function norm_(v) {
  return (v === null || v === undefined) ? "" : v.toString().trim().toLowerCase();
}

function teks_(v) {
  return (v === null || v === undefined) ? "" : v.toString();
}

function parseAkses_(v) {
  if (!v) return [];
  try {
    var arr = JSON.parse(v.toString());
    if (Object.prototype.toString.call(arr) === "[object Array]") return arr.map(function (x) { return x.toString(); });
  } catch (e) {}
  return [];
}

function parseJsonObj_(v) {
  if (!v) return {};
  try {
    var o = JSON.parse(v.toString());
    if (o && typeof o === "object") return o;
  } catch (e) {}
  return {};
}

function bolehAkses_(arr, nama) {
  if (!arr || arr.length === 0) return false;
  if (arr.indexOf("*") !== -1) return true;
  var n = norm_(nama);
  for (var i = 0; i < arr.length; i++) {
    if (norm_(arr[i]) === n) return true;
  }
  return false;
}

function getUserByEmail_(email) {
  if (!email) return null;
  var sheet = sh_("Users");
  var data = sheet.getDataRange().getValues();
  var target = norm_(email);
  for (var i = 1; i < data.length; i++) {
    if (data[i][2] && norm_(data[i][2]) === target) {
      return {
        row: i + 1,
        nama: data[i][1] ? data[i][1].toString() : "Pengguna",
        email: data[i][2].toString(),
        role: data[i][4] ? data[i][4].toString().toLowerCase().trim() : "peserta",
        aksesMateri: parseAkses_(data[i][7]),
        aksesUjian: parseAkses_(data[i][8])
      };
    }
  }
  return null;
}

function isAdmin_(email) {
  var u = getUserByEmail_(email);
  return !!u && u.role === "admin";
}

function gantiNilaiKolom_(sheet, col, lama, baru) {
  var last = sheet.getLastRow();
  if (last < 2) return;
  var rng = sheet.getRange(2, col, last - 1, 1);
  var vals = rng.getValues();
  var berubah = false;
  for (var i = 0; i < vals.length; i++) {
    if (norm_(vals[i][0]) === norm_(lama)) {
      vals[i][0] = baru;
      berubah = true;
    }
  }
  if (berubah) rng.setValues(vals);
}

// ==========================================
// 1. SETUP SHEET
// ==========================================
function pastikanSemuaSheetAda() {
  var ss = ss_();
  var sheets = ["Users", "FolderMateri", "IsiMateri", "Ujian", "Soal", "HasilUjian", "LogKecurangan", "BankSoal", "SesiUjian", "IzinUlang"];
  var headers = [
    ["ID_User", "Nama", "Email", "Password", "Role", "Pertanyaan", "Jawaban", "Akses Materi", "Akses Ujian"],
    ["ID Folder", "Nama Folder", "Tanggal Buat"],
    ["ID Materi", "Nama Folder", "Tipe", "Judul", "Link/Konten", "Tanggal Buat"],
    ["Nama Ujian", "Waktu Mulai", "Waktu Selesai", "Durasi", "Token", "Status", "Bank Soal"],
    ["Kategori", "Pertanyaan", "A", "B", "C", "D", "E", "Kunci", "Gambar", "Dimensi", "Bobot"],
    ["ID_Hasil", "Nama Ujian", "Nama Peserta", "Email Peserta", "Benar", "Salah", "Total Soal", "Nilai", "Waktu Selesai", "Pindah Tab", "Nilai Dimensi", "Status Kelulusan", "Link Sertifikat"],
    ["ID_Log", "Waktu", "Nama Ujian", "Nama Peserta", "Email Peserta", "Keterangan", "Status"],
    ["Nama Bank Soal", "KKM"],
    ["ID_Sesi", "Email", "Nama Ujian", "Nama Peserta", "Status", "Waktu Mulai (ms)", "Durasi (menit)", "Jawaban", "Ragu", "Index Soal", "Pindah Tab", "Terakhir Update (ms)", "ID Hasil", "Bank Soal"],
    ["ID_Izin", "Email Peserta", "Nama Peserta", "Nama Ujian", "Tanggal Diberikan", "Status"]
  ];

  for (var i = 0; i < sheets.length; i++) {
    var sheet = ss.getSheetByName(sheets[i]);
    if (!sheet) {
      sheet = ss.insertSheet(sheets[i]);
      sheet.appendRow(headers[i]);
      if (sheets[i] === "Users") {
        sheet.appendRow(["1", "Admin Lab", "admin@uny.ac.id", "admin123", "admin", "Apa nama hewan peliharaan pertama Anda?", "kucing", "[]", "[]"]);
      }
    } else {
      // Tambahkan kolom baru otomatis jika sheet lama sudah ada
      if (sheets[i] === "Users") {
        if (sheet.getLastColumn() < 8) sheet.getRange(1, 8).setValue("Akses Materi");
        if (sheet.getLastColumn() < 9) sheet.getRange(1, 9).setValue("Akses Ujian");
      }
      if (sheets[i] === "Soal") {
        if (sheet.getLastColumn() < 9) sheet.getRange(1, 9).setValue("Gambar");
        if (sheet.getLastColumn() < 10) sheet.getRange(1, 10).setValue("Dimensi");
        if (sheet.getLastColumn() < 11) sheet.getRange(1, 11).setValue("Bobot");
      }
      if (sheets[i] === "HasilUjian") {
        if (sheet.getLastColumn() < 10) sheet.getRange(1, 10).setValue("Pindah Tab");
        if (sheet.getLastColumn() < 11) sheet.getRange(1, 11).setValue("Nilai Dimensi");
        if (sheet.getLastColumn() < 12) sheet.getRange(1, 12).setValue("Status Kelulusan");
        if (sheet.getLastColumn() < 13) sheet.getRange(1, 13).setValue("Link Sertifikat");
      }
    }
  }
}

// ==========================================
// 2. FUNGSI LOGIN, REGISTER & LUPA PASSWORD
// ==========================================
function registerUser(nama, email, pass, pert, jaw) {
  var sheet = sh_("Users");
  var data = sheet.getDataRange().getValues();
  var inputEmail = email.toString().trim().toLowerCase();
  if (!/^[^\s@=+\-][^\s@]*@[^\s@]+\.[^\s@]+$/.test(inputEmail)) return { status: "gagal", pesan: "Format email tidak valid!" };
  if (String(pass).trim().length < 6) return { status: "gagal", pesan: "Password minimal 6 karakter!" };

  for (var i = 1; i < data.length; i++) {
    if (data[i][2] && data[i][2].toString().trim().toLowerCase() === inputEmail) {
      return { status: "gagal", pesan: "Email sudah terdaftar!" };
    }
  }

  var newId = "USR" + new Date().getTime();
  sheet.appendRow([
    newId,
    aman_(nama),
    inputEmail,
    aman_(pass),
    "peserta",
    pert ? aman_(pert) : "-",
    jaw ? aman_(String(jaw).toLowerCase()) : "-",
    "[]",
    "[]"
  ]);

  return { status: "sukses" };
}

function loginUser(email, pass) {
  var sheet = sh_("Users");
  var data = sheet.getDataRange().getValues();
  var inputEmail = email.toString().trim().toLowerCase();
  var inputPass = pass.toString().trim();
  if (terkunci_("login:" + inputEmail)) return { status: "gagal", pesan: "Terlalu banyak percobaan. Coba lagi 10 menit." };

  for (var i = 1; i < data.length; i++) {
    if (data[i][2] !== undefined && data[i][3] !== undefined) {
      var sheetEmail = data[i][2].toString().trim().toLowerCase();
      var sheetPass = data[i][3].toString().trim();

      if (sheetEmail === inputEmail && sheetPass === inputPass) {
        var userNama = data[i][1] ? data[i][1].toString() : "Pengguna";
        var userRole = data[i][4] ? data[i][4].toString().toLowerCase().trim() : "peserta";

        return {
          status: "sukses",
          token: buatTiket_({ jenis: "login", email: inputEmail, exp: Date.now() + MASA_SESI_MS }),
          user: {
            nama: userNama,
            role: userRole
          }
        };
      }
    }
  }
  catatGagal_("login:" + inputEmail);
  return { status: "gagal", pesan: "Email atau password salah!" };
}

function getSecurityQuestion(email) {
  var sheet = ss_().getSheetByName("Users");
  if (!sheet) return { status: "gagal", pesan: "Sheet tidak ditemukan!" };

  var data = sheet.getDataRange().getValues();
  var inputEmail = email.toString().trim().toLowerCase();

  for (var i = 1; i < data.length; i++) {
    if (data[i][2] && data[i][2].toString().trim().toLowerCase() === inputEmail) {
      return { status: "sukses", pertanyaan: data[i][5] || "Pertanyaan Keamanan" };
    }
  }
  return { status: "gagal", pesan: "Email tidak ditemukan!" };
}

function resetPassword(email, jawaban, passBaru) {
  var sheet = ss_().getSheetByName("Users");
  if (!sheet) return { status: "gagal", pesan: "Terjadi kesalahan sistem." };

  var data = sheet.getDataRange().getValues();
  var inputEmail = email.toString().trim().toLowerCase();
  var inputJawaban = jawaban.toString().trim().toLowerCase();
  if (terkunci_("reset:" + inputEmail)) return { status: "gagal", pesan: "Terlalu banyak percobaan. Coba lagi 10 menit." };
  if (String(passBaru).trim().length < 6) return { status: "gagal", pesan: "Password minimal 6 karakter!" };

  for (var i = 1; i < data.length; i++) {
    if (data[i][2] && data[i][2].toString().trim().toLowerCase() === inputEmail) {
      if (data[i][5] === "Dibuat oleh Admin" || norm_(data[i][4]) === "admin") {
        return { status: "gagal", pesan: "Password akun ini hanya bisa diubah oleh Admin." };
      }
      if (data[i][6] && data[i][6].toString().trim().toLowerCase() === inputJawaban) {
        sheet.getRange(i + 1, 4).setValue(aman_(passBaru));
        return { status: "sukses", pesan: "Password berhasil diubah!" };
      } else {
        catatGagal_("reset:" + inputEmail);
        return { status: "gagal", pesan: "Jawaban keamanan salah!" };
      }
    }
  }
  return { status: "gagal", pesan: "Terjadi kesalahan sistem." };
}

// ==========================================
// 3. FUNGSI DASHBOARD, KELOLA PENGGUNA & HAK AKSES
// ==========================================
function getDashboardStats() {
  var ss = ss_();
  var peserta = 0, admin = 0;
  var sheetUsers = ss.getSheetByName("Users");
  if (sheetUsers) {
    var dataUsers = sheetUsers.getDataRange().getValues();
    for (var i = 1; i < dataUsers.length; i++) {
      if (dataUsers[i][2] && dataUsers[i][2].toString().trim() !== "") {
        var role = dataUsers[i][4] ? dataUsers[i][4].toString().toLowerCase().trim() : "peserta";
        if (role === "admin") admin++; else peserta++;
      }
    }
  }
  var ujian = Math.max(0, (ss.getSheetByName("Ujian") ? ss.getSheetByName("Ujian").getLastRow() - 1 : 0));
  var soal = Math.max(0, (ss.getSheetByName("Soal") ? ss.getSheetByName("Soal").getLastRow() - 1 : 0));
  return { peserta: peserta, admin: admin, materi: ujian, soal: soal };
}

function getAllUsers() {
  var sheet = sh_("Users");
  var data = sheet.getDataRange().getValues();
  var result = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i][2] && data[i][2].toString().trim() !== "") {
      result.push({
        nama: data[i][1] || "-",
        email: data[i][2].toString(),
        password: data[i][3] || "-",
        role: data[i][4] ? data[i][4].toString().toLowerCase().trim() : "peserta",
        aksesMateri: parseAkses_(data[i][7]),
        aksesUjian: parseAkses_(data[i][8])
      });
    }
  }
  return result;
}

function addUserManual(nama, email, pass, role) {
  var sheet = sh_("Users");
  var data = sheet.getDataRange().getValues();
  var inputEmail = email.toString().trim().toLowerCase();

  for (var i = 1; i < data.length; i++) {
    if (data[i][2] && data[i][2].toString().trim().toLowerCase() === inputEmail) {
      return { status: "gagal", pesan: "Email sudah digunakan!" };
    }
  }
  var newId = "USR" + new Date().getTime();
  sheet.appendRow([newId, nama, inputEmail, pass, role, "Dibuat oleh Admin", "admin", "[]", "[]"]);
  return { status: "sukses" };
}

// Admin menentukan materi (folder) & ujian apa saja yang boleh diakses seorang peserta.
// Nilai "*" berarti semua (termasuk yang dibuat di kemudian hari).
function simpanAksesUser(emailAdmin, emailTarget, daftarMateri, daftarUjian) {
  if (!isAdmin_(emailAdmin)) return { status: "gagal", pesan: "Hanya admin yang dapat mengatur hak akses." };
  var target = getUserByEmail_(emailTarget);
  if (!target) return { status: "gagal", pesan: "Pengguna tidak ditemukan." };

  function bersihkan(arr) {
    arr = arr || [];
    var out = [];
    for (var i = 0; i < arr.length; i++) {
      var v = arr[i] ? arr[i].toString().trim() : "";
      if (v === "") continue;
      if (v === "*") return ["*"];
      if (out.indexOf(v) === -1) out.push(v);
    }
    return out;
  }

  var sheet = sh_("Users");
  sheet.getRange(target.row, 8, 1, 2).setValues([[
    JSON.stringify(bersihkan(daftarMateri)),
    JSON.stringify(bersihkan(daftarUjian))
  ]]);
  return { status: "sukses" };
}

// Opsional: jalankan SEKALI dari editor Apps Script jika ingin semua peserta lama
// langsung mendapat akses ke semua materi & ujian (setelah itu admin bisa mempersempit).
function berikanAksesSemuaKePesertaLama() {
  var sheet = sh_("Users");
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    var role = data[i][4] ? data[i][4].toString().toLowerCase().trim() : "peserta";
    if (role !== "admin" && data[i][2]) {
      sheet.getRange(i + 1, 8, 1, 2).setValues([['["*"]', '["*"]']]);
    }
  }
}

function cascadeGantiNamaUjianDiAkses_(lama, baru) {
  var sheet = sh_("Users");
  var last = sheet.getLastRow();
  if (last < 2) return;
  var rng = sheet.getRange(2, 9, last - 1, 1);
  var vals = rng.getValues();
  var berubah = false;
  for (var i = 0; i < vals.length; i++) {
    var arr = parseAkses_(vals[i][0]);
    var ganti = false;
    for (var j = 0; j < arr.length; j++) {
      if (norm_(arr[j]) === norm_(lama)) { arr[j] = baru; ganti = true; }
    }
    if (ganti) { vals[i][0] = JSON.stringify(arr); berubah = true; }
  }
  if (berubah) rng.setValues(vals);
}

// ==========================================
// 4. FUNGSI KELOLA MATERI (FOLDER & ISI)
// ==========================================
function getDaftarFolder(emailPemanggil) {
  var user = getUserByEmail_(emailPemanggil);
  var admin = !!user && user.role === "admin";
  var sheetFolder = ss_().getSheetByName("FolderMateri");
  var sheetIsi = ss_().getSheetByName("IsiMateri");
  var dataFolder = sheetFolder ? sheetFolder.getDataRange().getValues() : [];
  var dataIsi = sheetIsi ? sheetIsi.getDataRange().getValues() : [];
  var result = [];

  for (var i = 1; i < dataFolder.length; i++) {
    var namaFolder = dataFolder[i][1];
    if (!namaFolder) continue;
    if (!admin && !(user && bolehAkses_(user.aksesMateri, namaFolder))) continue;
    var jumlahItem = 0;
    for (var j = 1; j < dataIsi.length; j++) {
      if (dataIsi[j][1] === namaFolder) jumlahItem++;
    }
    result.push({ nama: namaFolder, jumlah: jumlahItem });
  }
  return result;
}

function tambahFolderBaru(namaFolder) {
  var sheet = sh_("FolderMateri");
  var id = "FLD-" + new Date().getTime();
  var tanggal = Utilities.formatDate(new Date(), "GMT+7", "dd MMM yyyy");
  sheet.appendRow([id, namaFolder, tanggal]);
  return { status: "sukses" };
}

function getIsiMateri(namaFolder, emailPemanggil) {
  var user = getUserByEmail_(emailPemanggil);
  var admin = !!user && user.role === "admin";
  if (!admin && !(user && bolehAkses_(user.aksesMateri, namaFolder))) return [];

  var sheet = ss_().getSheetByName("IsiMateri");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  var result = [];

  for (var i = 1; i < data.length; i++) {
    if (data[i][1] && data[i][1].toString().trim() === namaFolder.toString().trim()) {
      var tgl = data[i][5];
      if (tgl instanceof Date) {
        tgl = Utilities.formatDate(tgl, "GMT+7", "dd MMM yyyy");
      } else {
        tgl = tgl ? tgl.toString() : "-";
      }

      result.push({
        id: data[i][0] ? data[i][0].toString() : "",
        tipe: data[i][2] ? data[i][2].toString() : "TEKS",
        judul: data[i][3] ? data[i][3].toString() : "-",
        konten: data[i][4] ? data[i][4].toString() : "",
        tanggal: tgl
      });
    }
  }
  return result;
}

function tambahMateriBaru(namaFolder, tipe, judul, konten) {
  var sheet = sh_("IsiMateri");
  var id = "MTR-" + new Date().getTime();
  var tanggal = Utilities.formatDate(new Date(), "GMT+7", "dd MMM yyyy");
  sheet.appendRow([id, namaFolder, tipe, judul, konten, tanggal]);
  return { status: "sukses" };
}

function hapusDataMateri(idMateri) {
  var sheet = sh_("IsiMateri");
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] && data[i][0].toString() === idMateri.toString()) {
      sheet.deleteRow(i + 1);
      return { status: "sukses" };
    }
  }
  return { status: "gagal", pesan: "Materi tidak ditemukan" };
}

function updateMateri(idMateri, tipe, judulBaru, kontenBaru) {
  var sheet = sh_("IsiMateri");
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] && data[i][0].toString() === idMateri.toString()) {
      sheet.getRange(i + 1, 3).setValue(tipe);
      sheet.getRange(i + 1, 4).setValue(judulBaru);
      sheet.getRange(i + 1, 5).setValue(kontenBaru);
      return { status: "sukses" };
    }
  }
  return { status: "gagal", pesan: "Materi tidak ditemukan" };
}

// ==========================================
// 5. FUNGSI UJIAN (CRUD), SESI, IZIN ULANG, REKAP, KELULUSAN & SERTIFIKAT
// ==========================================
function formatDateForInput(val) {
  if (!val) return "";
  if (val instanceof Date) {
    return Utilities.formatDate(val, "GMT+7", "yyyy-MM-dd'T'HH:mm");
  }
  return val.toString();
}

function formatWaktuTampil(val) {
  if (!val) return "-";
  if (val instanceof Date) {
    return Utilities.formatDate(val, "GMT+7", "dd MMM yyyy HH:mm");
  }
  return val.toString();
}

function kunciUjian_(email, ujian) {
  return norm_(email) + "|" + norm_(ujian);
}

// Admin: semua ujian + token. Peserta: hanya ujian yang diizinkan admin, tanpa token, lengkap dengan status pengerjaan.
function getAllUjian(emailPemanggil) {
  var user = getUserByEmail_(emailPemanggil);
  var admin = !!user && user.role === "admin";
  var sheet = ss_().getSheetByName("Ujian");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();

  var jumlahHasil = {}, sesiBerjalan = {}, izinAktif = {};
  if (!admin && user) {
    var emailKey = norm_(user.email);
    var dh = sh_("HasilUjian").getDataRange().getValues();
    for (var h = 1; h < dh.length; h++) {
      if (norm_(dh[h][3]) === emailKey) {
        var kh = kunciUjian_(emailKey, dh[h][1]);
        jumlahHasil[kh] = (jumlahHasil[kh] || 0) + 1;
      }
    }
    var ds = sh_("SesiUjian").getDataRange().getValues();
    for (var s = 1; s < ds.length; s++) {
      if (norm_(ds[s][1]) === emailKey && ds[s][4] === "Berjalan") {
        sesiBerjalan[kunciUjian_(emailKey, ds[s][2])] = true;
      }
    }
    var di = sh_("IzinUlang").getDataRange().getValues();
    for (var z = 1; z < di.length; z++) {
      if (norm_(di[z][1]) === emailKey && di[z][5] === "Aktif") {
        izinAktif[kunciUjian_(emailKey, di[z][3])] = true;
      }
    }
  }

  var result = [];
  for (var i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    var nama = data[i][0].toString();
    if (!admin && !(user && bolehAkses_(user.aksesUjian, nama))) continue;

    var item = {
      row: i + 1,
      nama: nama,
      mulai: formatDateForInput(data[i][1]),
      selesai: formatDateForInput(data[i][2]),
      durasi: data[i][3],
      token: admin ? (data[i][4] ? data[i][4].toString() : "") : "",
      status: data[i][5] ? data[i][5].toString() : "Aktif",
      bankSoal: data[i][6] ? data[i][6].toString() : "-"
    };

    if (!admin) {
      var k = kunciUjian_(user.email, nama);
      if (sesiBerjalan[k]) item.sesi = "berjalan";
      else if (jumlahHasil[k] > 0) item.sesi = izinAktif[k] ? "izin" : "selesai";
      else item.sesi = "baru";
    }
    result.push(item);
  }
  return result;
}

function cariUjian_(namaUjian) {
  var sheet = sh_("Ujian");
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] && norm_(data[i][0]) === norm_(namaUjian)) {
      return {
        row: i + 1,
        nama: data[i][0].toString(),
        durasi: parseFloat(data[i][3]) || 60,
        token: data[i][4] ? data[i][4].toString() : "",
        status: data[i][5] ? data[i][5].toString() : "Aktif",
        bankSoal: data[i][6] ? data[i][6].toString() : ""
      };
    }
  }
  return null;
}

function tambahUjianBaru(nama, mulai, selesai, durasi, token, bankSoal) {
  var sheet = sh_("Ujian");
  sheet.appendRow([nama, mulai, selesai, durasi, token, "Aktif", bankSoal]);
  return { status: "sukses" };
}

function updateUjian(row, nama, mulai, selesai, durasi, token, status, bankSoal) {
  var sheet = sh_("Ujian");
  if (!sheet || row < 2) return { status: "gagal", pesan: "Data ujian tidak valid." };
  var namaLama = sheet.getRange(row, 1).getValue().toString();
  sheet.getRange(row, 1, 1, 7).setValues([[nama, mulai, selesai, durasi, token, status, bankSoal]]);

  // Jika nama ujian diganti, perbarui semua data yang merujuknya agar tidak "putus"
  if (namaLama && namaLama !== nama) {
    cascadeGantiNamaUjianDiAkses_(namaLama, nama);
    gantiNilaiKolom_(sh_("HasilUjian"), 2, namaLama, nama);
    gantiNilaiKolom_(sh_("SesiUjian"), 3, namaLama, nama);
    gantiNilaiKolom_(sh_("IzinUlang"), 4, namaLama, nama);
  }
  return { status: "sukses" };
}

function hapusUjian(row) {
  var sheet = sh_("Ujian");
  if (!sheet || row < 2) return { status: "gagal" };
  sheet.deleteRow(row);
  return { status: "sukses" };
}

// ---------- SESI UJIAN (auto-simpan & lanjut jika terputus) ----------
function buatObjSesi_(r, rowNum) {
  return {
    row: rowNum,
    id: r[0],
    email: r[1] ? r[1].toString() : "",
    ujian: r[2] ? r[2].toString() : "",
    namaPeserta: r[3] ? r[3].toString() : "",
    status: r[4] ? r[4].toString() : "",
    mulai: Number(r[5]) || 0,
    durasi: parseFloat(r[6]) || 60,
    jawaban: parseJsonObj_(r[7]),
    ragu: parseJsonObj_(r[8]),
    index: parseInt(r[9], 10) || 0,
    pindahTab: parseInt(r[10], 10) || 0,
    update: Number(r[11]) || 0,
    idHasil: r[12] ? r[12].toString() : "",
    bank: r[13] ? r[13].toString() : ""
  };
}

function cariSesi_(email, namaUjian, status) {
  var sheet = sh_("SesiUjian");
  var last = sheet.getLastRow();
  if (last < 2) return null;
  var vals = sheet.getRange(2, 1, last - 1, 14).getValues();
  var e = norm_(email), u = norm_(namaUjian);
  for (var i = vals.length - 1; i >= 0; i--) {
    var r = vals[i];
    if (norm_(r[1]) === e && norm_(r[2]) === u && r[4] === status) return buatObjSesi_(r, i + 2);
  }
  return null;
}

function hitungSisaDetik_(sesi) {
  return Math.floor(sesi.durasi * 60 - (Date.now() - sesi.mulai) / 1000);
}

function hitungJumlahHasilPeserta_(email, namaUjian) {
  var data = sh_("HasilUjian").getDataRange().getValues();
  var n = 0;
  for (var i = 1; i < data.length; i++) {
    if (norm_(data[i][3]) === norm_(email) && norm_(data[i][1]) === norm_(namaUjian)) n++;
  }
  return n;
}

function cariIzinAktifRow_(email, namaUjian) {
  var data = sh_("IzinUlang").getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (norm_(data[i][1]) === norm_(email) && norm_(data[i][3]) === norm_(namaUjian) && data[i][5] === "Aktif") return i + 1;
  }
  return 0;
}

function soalUntukPeserta_(namaBank) {
  var semua = ambilSoalBank_(namaBank);
  return semua.map(function (s) {
    return { pertanyaan: s.pertanyaan, a: s.a, b: s.b, c: s.c, d: s.d, e: s.e, gambar: s.gambar, dimensi: s.dimensi, bobot: s.bobot };
  });
}

function paketSesi_(sesi, soal, resume) {
  return {
    status: "sukses",
    resume: resume,
    soal: soal,
    jawaban: sesi.jawaban,
    ragu: sesi.ragu,
    index: sesi.index,
    pindahTab: sesi.pindahTab,
    updateMs: sesi.update,
    sisaDetik: Math.max(0, hitungSisaDetik_(sesi)),
    ujian: { nama: sesi.ujian, durasi: sesi.durasi }
  };
}

// Dipanggil saat peserta menekan "Kerjakan" / "Lanjutkan"
function mulaiAtauLanjutUjian(emailPeserta, namaUjian, token) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (e) { return { status: "gagal", pesan: "Server sedang sibuk, silakan coba lagi." }; }
  try {
    var user = getUserByEmail_(emailPeserta);
    if (!user) return { status: "gagal", pesan: "Akun tidak ditemukan." };
    if (user.role !== "admin" && !bolehAkses_(user.aksesUjian, namaUjian)) {
      return { status: "gagal", pesan: "Anda tidak memiliki akses ke ujian ini." };
    }

    // 1. Ada sesi yang masih berjalan? -> lanjutkan (tanpa token lagi)
    var sesiLama = cariSesi_(user.email, namaUjian, "Berjalan");
    if (sesiLama) {
      var sisa = hitungSisaDetik_(sesiLama);
      if (sisa <= 0) {
        var hasilOto = finalisasiSesi_(sesiLama, null, 0);
        return { status: "otomatis_selesai", hasil: hasilOto };
      }
      return paketSesi_(sesiLama, soalUntukPeserta_(sesiLama.bank), true);
    }

    // 2. Sesi baru
    var ujian = cariUjian_(namaUjian);
    if (!ujian) return { status: "gagal", pesan: "Ujian tidak ditemukan." };
    if (norm_(ujian.status) !== "aktif") return { status: "gagal", pesan: "Ujian ini sedang ditutup." };
    if ((token || "").toString().trim() !== ujian.token.trim()) return { status: "gagal", pesan: "Token ujian salah!" };

    var soal = soalUntukPeserta_(ujian.bankSoal);
    if (soal.length === 0) return { status: "gagal", pesan: "Bank soal untuk ujian ini masih kosong!" };

    // Hanya boleh sekali, kecuali admin memberi izin ulang
    var sudahAda = hitungJumlahHasilPeserta_(user.email, ujian.nama);
    if (sudahAda > 0) {
      var izinRow = cariIzinAktifRow_(user.email, ujian.nama);
      if (!izinRow) {
        return { status: "gagal", pesan: "Anda sudah mengerjakan ujian ini. Hubungi admin jika memerlukan izin mengerjakan ulang." };
      }
      sh_("IzinUlang").getRange(izinRow, 6).setValue("Terpakai");
    }

    var sheetSesi = sh_("SesiUjian");
    var now = Date.now();
    var idSesi = "SES-" + now;
    sheetSesi.appendRow([idSesi, user.email, ujian.nama, user.nama, "Berjalan", now, ujian.durasi, "{}", "{}", 0, 0, now, "", ujian.bankSoal]);
    var sesiBaru = cariSesi_(user.email, ujian.nama, "Berjalan");
    return paketSesi_(sesiBaru, soal, false);
  } finally {
    lock.releaseLock();
  }
}

// Auto-simpan progres (dipanggil berkala dari browser peserta)
function simpanProgresUjian(emailPeserta, namaUjian, jawabanJson, raguJson, indexAktif, pindahTab) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(8000); } catch (e) { return { status: "gagal", pesan: "sibuk" }; }
  try {
    var sesi = cariSesi_(emailPeserta, namaUjian, "Berjalan");
    if (!sesi) return { status: "selesai" };
    var pindah = Math.max(sesi.pindahTab, parseInt(pindahTab, 10) || 0);
    sh_("SesiUjian").getRange(sesi.row, 8, 1, 5).setValues([[
      jawabanJson || "{}",
      raguJson || "{}",
      parseInt(indexAktif, 10) || 0,
      pindah,
      Date.now()
    ]]);
    return { status: "sukses", sisaDetik: Math.max(0, hitungSisaDetik_(sesi)) };
  } finally {
    lock.releaseLock();
  }
}

function getSesiBerjalan(emailPeserta) {
  var sheet = sh_("SesiUjian");
  var last = sheet.getLastRow();
  if (last < 2) return [];
  var vals = sheet.getRange(2, 1, last - 1, 14).getValues();
  var hasil = [];
  for (var i = 0; i < vals.length; i++) {
    if (norm_(vals[i][1]) === norm_(emailPeserta) && vals[i][4] === "Berjalan") hasil.push(vals[i][2].toString());
  }
  return hasil;
}

// ---------- PENILAIAN DI SERVER ----------
function hitungHasil_(namaBank, jawabanObj) {
  var soal = ambilSoalBank_(namaBank);
  var benar = 0, totalBobot = 0, bobotBenar = 0;
  var dimStats = {};
  var urutDim = [];

  for (var i = 0; i < soal.length; i++) {
    var s = soal[i];
    var dim = s.dimensi || "Umum";
    if (!dimStats[dim]) { dimStats[dim] = { totalBobot: 0, bobotBenar: 0, benar: 0, total: 0 }; urutDim.push(dim); }
    totalBobot += s.bobot;
    dimStats[dim].totalBobot += s.bobot;
    dimStats[dim].total += 1;

    var jwb = jawabanObj ? jawabanObj[i] : null;
    if (jwb && jwb.toString().toUpperCase() === s.kunci.toString().toUpperCase()) {
      benar++;
      bobotBenar += s.bobot;
      dimStats[dim].bobotBenar += s.bobot;
      dimStats[dim].benar += 1;
    }
  }

  function r2(x) { return Math.round(x * 100) / 100; }

  var total = soal.length;
  var nilai = totalBobot > 0 ? Math.round((bobotBenar / totalBobot) * 100) : 0;
  var nilaiDimensiMap = {};
  var dimensi = [];
  for (var d = 0; d < urutDim.length; d++) {
    var st = dimStats[urutDim[d]];
    var skor = st.totalBobot > 0 ? Math.round((st.bobotBenar / st.totalBobot) * 100) : 0;
    nilaiDimensiMap[urutDim[d]] = skor;
    dimensi.push({ nama: urutDim[d], skor: skor, benar: st.benar, total: st.total, bobotBenar: r2(st.bobotBenar), totalBobot: r2(st.totalBobot) });
  }

  return {
    benar: benar,
    salah: total - benar,
    total: total,
    nilai: nilai,
    bobotBenar: r2(bobotBenar),
    totalBobot: r2(totalBobot),
    dimensi: dimensi,
    nilaiDimensiMap: nilaiDimensiMap,
    kkm: getKkmBank_(namaBank)
  };
}

function finalisasiSesi_(sesi, jawabanOverride, pindahTabOverride) {
  var jawaban = jawabanOverride || sesi.jawaban;
  var pindah = Math.max(sesi.pindahTab, parseInt(pindahTabOverride, 10) || 0);
  var hasil = hitungHasil_(sesi.bank, jawaban);

  var id = "HSL-" + new Date().getTime();
  var waktu = Utilities.formatDate(new Date(), "GMT+7", "dd MMM yyyy HH:mm");
  sh_("HasilUjian").appendRow([
    id, sesi.ujian, sesi.namaPeserta, sesi.email,
    hasil.benar, hasil.salah, hasil.total, hasil.nilai,
    waktu, pindah, JSON.stringify(hasil.nilaiDimensiMap), "Menunggu", ""
  ]);

  var sheetSesi = sh_("SesiUjian");
  sheetSesi.getRange(sesi.row, 5).setValue("Selesai");
  sheetSesi.getRange(sesi.row, 8, 1, 5).setValues([[JSON.stringify(jawaban), JSON.stringify(sesi.ragu || {}), sesi.index, pindah, Date.now()]]);
  sheetSesi.getRange(sesi.row, 13).setValue(id);

  hasil.idHasil = id;
  return hasil;
}

// Peserta menekan "Selesai & Kumpulkan" (atau waktu habis)
function kumpulkanUjian(emailPeserta, namaUjian, jawabanJson, pindahTab) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (e) { return { status: "gagal", pesan: "Server sedang sibuk, mencoba lagi..." }; }
  try {
    var sesi = cariSesi_(emailPeserta, namaUjian, "Berjalan");
    if (!sesi) {
      // Mungkin sudah terkumpul sebelumnya (koneksi putus sesaat setelah kirim) -> kembalikan hasil yang sama
      var selesai = cariSesi_(emailPeserta, namaUjian, "Selesai");
      if (selesai) {
        var ulang = hitungHasil_(selesai.bank, selesai.jawaban);
        ulang.idHasil = selesai.idHasil;
        return { status: "sukses", hasil: ulang, sudahSebelumnya: true };
      }
      return { status: "gagal", pesan: "Sesi ujian tidak ditemukan.", fatal: true };
    }

    var jawaban = parseJsonObj_(jawabanJson);
    // Toleransi 5 menit untuk koneksi lambat; lewat itu, hanya jawaban yang sempat tersimpan di server yang dipakai.
    if (hitungSisaDetik_(sesi) < -300) jawaban = sesi.jawaban;

    var hasil = finalisasiSesi_(sesi, jawaban, pindahTab);
    return { status: "sukses", hasil: hasil };
  } finally {
    lock.releaseLock();
  }
}

// ---------- IZIN MENGERJAKAN ULANG (ADMIN) ----------
function berikanIzinUlang(emailAdmin, emailPeserta, namaPeserta, namaUjian) {
  if (!isAdmin_(emailAdmin)) return { status: "gagal", pesan: "Hanya admin yang dapat memberi izin." };
  var lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) { return { status: "gagal", pesan: "Server sibuk." }; }
  try {
    if (cariIzinAktifRow_(emailPeserta, namaUjian)) return { status: "sukses" };
    var tanggal = Utilities.formatDate(new Date(), "GMT+7", "dd MMM yyyy HH:mm");
    sh_("IzinUlang").appendRow(["IZN-" + new Date().getTime(), emailPeserta, namaPeserta, namaUjian, tanggal, "Aktif"]);
    return { status: "sukses" };
  } finally {
    lock.releaseLock();
  }
}

function cabutIzinUlang(emailAdmin, emailPeserta, namaUjian) {
  if (!isAdmin_(emailAdmin)) return { status: "gagal", pesan: "Hanya admin yang dapat mencabut izin." };
  var row = cariIzinAktifRow_(emailPeserta, namaUjian);
  if (row) sh_("IzinUlang").getRange(row, 6).setValue("Dicabut");
  return { status: "sukses" };
}

// ---------- REKAP & RIWAYAT ----------
function getRekapNilai(namaUjian) {
  var sheet = sh_("HasilUjian");
  var data = sheet.getDataRange().getValues();
  var ujian = cariUjian_(namaUjian);
  var kkm = ujian ? getKkmBank_(ujian.bankSoal) : 0;

  var izinSet = {};
  var di = sh_("IzinUlang").getDataRange().getValues();
  for (var z = 1; z < di.length; z++) {
    if (norm_(di[z][3]) === norm_(namaUjian) && di[z][5] === "Aktif") izinSet[norm_(di[z][1])] = true;
  }

  var list = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i][1] && data[i][1].toString().trim() === namaUjian.toString().trim()) {
      list.push({
        idHasil: data[i][0] ? data[i][0].toString() : "",
        row: i + 1,
        namaUjian: data[i][1] ? data[i][1].toString() : "-",
        namaPeserta: data[i][2] ? data[i][2].toString() : "-",
        emailPeserta: data[i][3] ? data[i][3].toString() : "-",
        benar: data[i][4],
        salah: data[i][5],
        totalSoal: data[i][6],
        nilai: data[i][7],
        waktu: formatWaktuTampil(data[i][8]),
        pindahTab: data[i][9] ? Number(data[i][9]) : 0,
        nilaiDimensi: data[i][10] ? data[i][10].toString() : "{}",
        statusKelulusan: data[i][11] ? data[i][11].toString() : "Menunggu",
        linkSertifikat: data[i][12] ? data[i][12].toString() : "",
        izinAktif: !!izinSet[norm_(data[i][3])]
      });
    }
  }

  // Peserta yang sedang mengerjakan
  var sedang = [];
  var ds = sh_("SesiUjian").getDataRange().getValues();
  for (var s = 1; s < ds.length; s++) {
    if (norm_(ds[s][2]) === norm_(namaUjian) && ds[s][4] === "Berjalan") {
      sedang.push({ nama: ds[s][3] ? ds[s][3].toString() : "-", email: ds[s][1] ? ds[s][1].toString() : "" });
    }
  }

  return { kkm: kkm, data: list, sedangMengerjakan: sedang };
}

function getRiwayatPeserta(emailPeserta) {
  var sheet = sh_("HasilUjian");
  var data = sheet.getDataRange().getValues();
  var targetEmail = emailPeserta.toString().trim().toLowerCase();
  var result = [];

  // peta ujian -> KKM
  var kkmBank = {};
  var banks = ambilBank_();
  for (var b = 0; b < banks.length; b++) kkmBank[norm_(banks[b].nama)] = banks[b].kkm;
  var kkmUjian = {};
  var du = sh_("Ujian").getDataRange().getValues();
  for (var u = 1; u < du.length; u++) {
    if (du[u][0]) kkmUjian[norm_(du[u][0])] = kkmBank[norm_(du[u][6])] || 0;
  }

  for (var i = data.length - 1; i >= 1; i--) {
    if (data[i][3] && data[i][3].toString().trim().toLowerCase() === targetEmail) {
      result.push({
        idHasil: data[i][0] ? data[i][0].toString() : "",
        namaUjian: data[i][1] ? data[i][1].toString() : "-",
        namaPeserta: data[i][2] ? data[i][2].toString() : "-",
        emailPeserta: data[i][3] ? data[i][3].toString() : "-",
        benar: data[i][4],
        salah: data[i][5],
        totalSoal: data[i][6],
        nilai: data[i][7],
        waktu: formatWaktuTampil(data[i][8]),
        pindahTab: data[i][9] ? Number(data[i][9]) : 0,
        nilaiDimensi: data[i][10] ? data[i][10].toString() : "{}",
        statusKelulusan: data[i][11] ? data[i][11].toString() : "Menunggu",
        linkSertifikat: data[i][12] ? data[i][12].toString() : "",
        kkm: kkmUjian[norm_(data[i][1])] || 0
      });
    }
  }
  return result;
}

function uploadSertifikatPeserta(base64Data, fileName, namaPeserta, namaUjian) {
  try {
    var folderName = "Sertifikat_Peserta_CBT";
    var folders = DriveApp.getFoldersByName(folderName);
    var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);

    var splitBase = base64Data.split(',');
    var contentType = splitBase[0].split(':')[1].split(';')[0];
    var decoded = Utilities.base64Decode(splitBase[1]);
    var cleanNama = (namaPeserta || "Peserta").replace(/[^a-zA-Z0-9_-]/g, "_");
    var cleanUjian = (namaUjian || "Ujian").replace(/[^a-zA-Z0-9_-]/g, "_");
    var blob = Utilities.newBlob(decoded, contentType, "SERTIFIKAT_" + cleanNama + "_" + cleanUjian + "_" + new Date().getTime() + "_" + fileName);

    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    return { status: "sukses", url: file.getUrl() };
  } catch (e) {
    return { status: "gagal", pesan: e.toString() };
  }
}

function simpanKelulusanDanSertifikat(idHasil, row, statusKelulusan, linkSertifikat) {
  var sheet = sh_("HasilUjian");
  if (!sheet) return { status: "gagal", pesan: "Sheet HasilUjian tidak ditemukan." };

  var data = sheet.getDataRange().getValues();
  var targetRow = -1;

  if (idHasil) {
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().trim() === idHasil.toString().trim()) {
        targetRow = i + 1;
        break;
      }
    }
  }
  if (targetRow === -1 && row && row >= 2 && row <= data.length) {
    targetRow = row;
  }

  if (targetRow === -1) {
    return { status: "gagal", pesan: "Data hasil ujian peserta tidak ditemukan." };
  }

  sheet.getRange(targetRow, 12).setValue(statusKelulusan);
  sheet.getRange(targetRow, 13).setValue(statusKelulusan === "Lulus" ? (linkSertifikat || "") : "");
  return { status: "sukses" };
}

// CATAT & AMBIL LOG PERPINDAHAN TAB (INDIKASI KECURANGAN)
function catatPelanggaranTab(namaUjian, namaPeserta, emailPeserta, jumlahKe) {
  var sheet = sh_("LogKecurangan");
  var id = "LOG-" + new Date().getTime();
  var waktu = Utilities.formatDate(new Date(), "GMT+7", "dd MMM yyyy HH:mm:ss");
  var ket = "Terdeteksi berpindah tab / meninggalkan jendela ujian (ke-" + jumlahKe + ")";
  sheet.appendRow([id, waktu, namaUjian, namaPeserta, emailPeserta, ket, "Baru"]);
  return { status: "sukses" };
}

function getLogKecurangan() {
  var sheet = ss_().getSheetByName("LogKecurangan");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  var result = [];
  for (var i = data.length - 1; i >= 1; i--) {
    if (!data[i][0]) continue;
    result.push({
      id: data[i][0].toString(),
      waktu: data[i][1] ? data[i][1].toString() : "-",
      namaUjian: data[i][2] ? data[i][2].toString() : "-",
      namaPeserta: data[i][3] ? data[i][3].toString() : "-",
      emailPeserta: data[i][4] ? data[i][4].toString() : "-",
      keterangan: data[i][5] ? data[i][5].toString() : "-",
      status: data[i][6] ? data[i][6].toString() : "Baru"
    });
  }
  return result;
}

function hapusSemuaLogKecurangan() {
  var sheet = ss_().getSheetByName("LogKecurangan");
  if (!sheet) return { status: "sukses" };
  if (sheet.getLastRow() > 1) {
    sheet.deleteRows(2, sheet.getLastRow() - 1);
  }
  return { status: "sukses" };
}

// ==========================================
// 6. BANK SOAL (NAMA + KKM)  &  SOAL (DIMENSI, BOBOT, GAMBAR)
// ==========================================

// --- 6a. Daftar Bank Soal (nama + KKM) ---
function ambilBank_() {
  var sheet = sh_("BankSoal");
  var last = sheet.getLastRow();
  var out = [];
  if (last < 2) return out;
  var vals = sheet.getRange(2, 1, last - 1, 2).getValues();
  for (var i = 0; i < vals.length; i++) {
    var nama = vals[i][0] ? vals[i][0].toString().trim() : "";
    if (!nama) continue;
    var kkm = parseFloat(vals[i][1]);
    out.push({ row: i + 2, nama: nama, kkm: isNaN(kkm) ? 0 : kkm });
  }
  return out;
}

function getKkmBank_(namaBank) {
  var banks = ambilBank_();
  for (var i = 0; i < banks.length; i++) {
    if (norm_(banks[i].nama) === norm_(namaBank)) return banks[i].kkm;
  }
  return 0;
}

// Bank soal lama (yang hanya ada sebagai kategori di sheet Soal) otomatis didaftarkan ke sheet BankSoal.
// Catatan: panggil hanya saat sudah memegang lock.
function sinkronBankSoal_() {
  var shBank = sh_("BankSoal");
  var shSoal = sh_("Soal");
  var ada = {};
  var banks = ambilBank_();
  for (var i = 0; i < banks.length; i++) ada[norm_(banks[i].nama)] = true;

  var last = shSoal.getLastRow();
  if (last < 2) return;
  var kat = shSoal.getRange(2, 1, last - 1, 1).getValues();
  var baru = [];
  for (var j = 0; j < kat.length; j++) {
    var k = kat[j][0] ? kat[j][0].toString().trim() : "";
    if (k && !ada[norm_(k)]) { ada[norm_(k)] = true; baru.push([k, 0]); }
  }
  if (baru.length > 0) shBank.getRange(shBank.getLastRow() + 1, 1, baru.length, 2).setValues(baru);
}

function getDaftarBankSoal() {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(10000); sinkronBankSoal_(); } catch (e) {} finally { try { lock.releaseLock(); } catch (x) {} }
  return ambilBank_().map(function (b) { return { nama: b.nama, kkm: b.kkm }; });
}

function getDataBankSoal() {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(10000); sinkronBankSoal_(); } catch (e) {} finally { try { lock.releaseLock(); } catch (x) {} }
  return { banks: ambilBank_(), soal: getAllSoal() };
}

function validasiKkm_(kkm) {
  var v = parseFloat(kkm);
  if (isNaN(v) || v < 0 || v > 100) return null;
  return v;
}

function tambahBankSoal(nama, kkm) {
  nama = (nama || "").toString().trim();
  if (!nama) return { status: "gagal", pesan: "Nama bank soal wajib diisi!" };
  var kk = validasiKkm_(kkm);
  if (kk === null) return { status: "gagal", pesan: "KKM harus berupa angka 0 - 100." };

  var lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) { return { status: "gagal", pesan: "Server sibuk, coba lagi." }; }
  try {
    sinkronBankSoal_();
    var banks = ambilBank_();
    for (var i = 0; i < banks.length; i++) {
      if (norm_(banks[i].nama) === norm_(nama)) return { status: "gagal", pesan: "Nama bank soal sudah ada!" };
    }
    sh_("BankSoal").appendRow([nama, kk]);
    return { status: "sukses" };
  } finally {
    lock.releaseLock();
  }
}

function updateBankSoal(namaLama, namaBaru, kkm) {
  namaBaru = (namaBaru || "").toString().trim();
  if (!namaBaru) return { status: "gagal", pesan: "Nama bank soal wajib diisi!" };
  var kk = validasiKkm_(kkm);
  if (kk === null) return { status: "gagal", pesan: "KKM harus berupa angka 0 - 100." };

  var lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) { return { status: "gagal", pesan: "Server sibuk, coba lagi." }; }
  try {
    sinkronBankSoal_();
    var banks = ambilBank_();
    var target = null;
    for (var i = 0; i < banks.length; i++) {
      if (norm_(banks[i].nama) === norm_(namaLama)) target = banks[i];
    }
    if (!target) return { status: "gagal", pesan: "Bank soal tidak ditemukan." };
    for (var j = 0; j < banks.length; j++) {
      if (banks[j].row !== target.row && norm_(banks[j].nama) === norm_(namaBaru)) {
        return { status: "gagal", pesan: "Nama bank soal sudah dipakai bank lain!" };
      }
    }

    sh_("BankSoal").getRange(target.row, 1, 1, 2).setValues([[namaBaru, kk]]);
    if (target.nama !== namaBaru) {
      gantiNilaiKolom_(sh_("Soal"), 1, target.nama, namaBaru);
      gantiNilaiKolom_(sh_("Ujian"), 7, target.nama, namaBaru);
      gantiNilaiKolom_(sh_("SesiUjian"), 14, target.nama, namaBaru);
    }
    return { status: "sukses" };
  } finally {
    lock.releaseLock();
  }
}

function hapusBankSoal(nama) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) { return { status: "gagal", pesan: "Server sibuk, coba lagi." }; }
  try {
    // Tolak jika masih dipakai ujian
    var du = sh_("Ujian").getDataRange().getValues();
    var dipakai = [];
    for (var u = 1; u < du.length; u++) {
      if (du[u][0] && norm_(du[u][6]) === norm_(nama)) dipakai.push(du[u][0].toString());
    }
    if (dipakai.length > 0) {
      return { status: "gagal", pesan: "Bank soal masih dipakai oleh ujian: " + dipakai.join(", ") + ". Ubah atau hapus ujian tersebut terlebih dahulu." };
    }

    // Hapus semua soal di bank (dari bawah ke atas)
    var shSoal = sh_("Soal");
    var ds = shSoal.getDataRange().getValues();
    for (var i = ds.length - 1; i >= 1; i--) {
      if (norm_(ds[i][0]) === norm_(nama)) shSoal.deleteRow(i + 1);
    }

    var banks = ambilBank_();
    for (var b = banks.length - 1; b >= 0; b--) {
      if (norm_(banks[b].nama) === norm_(nama)) sh_("BankSoal").deleteRow(banks[b].row);
    }
    return { status: "sukses" };
  } finally {
    lock.releaseLock();
  }
}

// --- 6b. Soal ---
function uploadGambarSoal(base64Data, fileName) {
  try {
    var folderName = "Gambar_Bank_Soal_CBT";
    var folders = DriveApp.getFoldersByName(folderName);
    var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);

    var splitBase = base64Data.split(',');
    var contentType = splitBase[0].split(':')[1].split(';')[0];
    var decoded = Utilities.base64Decode(splitBase[1]);
    var blob = Utilities.newBlob(decoded, contentType, "SOAL_" + new Date().getTime() + "_" + fileName);

    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    var urlGambar = "https://drive.google.com/thumbnail?id=" + file.getId() + "&sz=w1000";
    return { status: "sukses", url: urlGambar };
  } catch (e) {
    return { status: "gagal", pesan: e.toString() };
  }
}

function getAllSoal() {
  var sheet = sh_("Soal");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  var result = [];
  for (var i = 1; i < data.length; i++) {
    if (!data[i][0] && !data[i][1]) continue;
    var bobotVal = parseFloat(data[i][10]);
    if (isNaN(bobotVal) || bobotVal <= 0) bobotVal = 1;
    result.push({
      row: i + 1,
      kategori: data[i][0] ? data[i][0].toString().trim() : "",
      pertanyaan: data[i][1] ? data[i][1].toString() : "",
      a: teks_(data[i][2]),
      b: teks_(data[i][3]),
      c: teks_(data[i][4]),
      d: teks_(data[i][5]),
      e: teks_(data[i][6]),
      kunci: data[i][7] ? data[i][7].toString() : "A",
      gambar: data[i][8] ? data[i][8].toString() : "",
      dimensi: data[i][9] && data[i][9].toString().trim() !== "" ? data[i][9].toString().trim() : "Umum",
      bobot: bobotVal
    });
  }
  return result;
}

// Internal (dengan kunci) - tidak dipanggil dari browser peserta
function ambilSoalBank_(kategori) {
  var sheet = sh_("Soal");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  var result = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] && norm_(data[i][0]) === norm_(kategori)) {
      var bobotVal = parseFloat(data[i][10]);
      if (isNaN(bobotVal) || bobotVal <= 0) bobotVal = 1;
      result.push({
        pertanyaan: data[i][1] ? data[i][1].toString() : "",
        a: teks_(data[i][2]),
        b: teks_(data[i][3]),
        c: teks_(data[i][4]),
        d: teks_(data[i][5]),
        e: teks_(data[i][6]),
        kunci: data[i][7] ? data[i][7].toString().trim().toUpperCase() : "A",
        gambar: data[i][8] ? data[i][8].toString() : "",
        dimensi: data[i][9] && data[i][9].toString().trim() !== "" ? data[i][9].toString().trim() : "Umum",
        bobot: bobotVal
      });
    }
  }
  return result;
}

function tambahBanyakSoal(kategori, daftarSoal) {
  var sheet = sh_("Soal");
  var rows = [];
  for (var i = 0; i < daftarSoal.length; i++) {
    var s = daftarSoal[i];
    var dim = (s.dimensi && s.dimensi.toString().trim() !== "") ? s.dimensi.toString().trim() : "Umum";
    var bobot = parseFloat(s.bobot);
    if (isNaN(bobot) || bobot <= 0) bobot = 1;
    rows.push([kategori.trim(), s.tanya, s.a, s.b, s.c, s.d, s.e, s.kunci, s.gambar || "", dim, bobot]);
  }
  if (rows.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 11).setValues(rows);
  }
  return { status: "sukses" };
}

function updateSoal(row, kategori, tanya, a, b, c, d, e, kunci, gambar, dimensi, bobot) {
  var sheet = sh_("Soal");
  if (!sheet || row < 2) return { status: "gagal" };
  var dim = (dimensi && dimensi.toString().trim() !== "") ? dimensi.toString().trim() : "Umum";
  var bobotVal = parseFloat(bobot);
  if (isNaN(bobotVal) || bobotVal <= 0) bobotVal = 1;
  sheet.getRange(row, 1, 1, 11).setValues([[kategori.trim(), tanya, a, b, c, d, e, kunci, gambar || "", dim, bobotVal]]);
  return { status: "sukses" };
}

function hapusSoal(row) {
  var sheet = sh_("Soal");
  if (!sheet || row < 2) return { status: "gagal" };
  sheet.deleteRow(row);
  return { status: "sukses" };
}

function tesIzinDrive() {
  var folder = DriveApp.getRootFolder();
  Logger.log(folder.getName());
}

function tesIzinDrivePenuh() {
  var temp = DriveApp.createFolder("TES_IZIN_HAPUS");
  temp.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  temp.setTrashed(true);
}
