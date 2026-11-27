// ==========================================
// 0. KONFIGURASI & PINTU MASUK API (dipanggil dari Netlify)
// ==========================================
// Kosongkan jika script dibuat dari menu Ekstensi > Apps Script pada spreadsheet.
// Isi dengan ID spreadsheet jika script berdiri sendiri (script.google.com).
var SPREADSHEET_ID = "";
var MASA_SESI_MS = 12 * 60 * 60 * 1000;

function getSS() {
  return SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

// Jalankan SEKALI dari editor untuk membuat sheet dan memberi izin Spreadsheet + Drive.
function setupAwal() {
  pastikanSemuaSheetAda();
  DriveApp.getRootFolder().getName();
  var temp = DriveApp.createFolder("TES_IZIN_HAPUS");
  temp.setTrashed(true);
  rahasia_();
}

function doGet() {
  return json_({ ok: true, data: "API LMS CBT aktif" });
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

// Daftar fungsi yang boleh dipanggil. Fungsi di luar daftar ini ditolak.
function jalankan_(fn, a, token) {
  var publik = {
    loginUser: loginUser, registerUser: registerUser,
    getSecurityQuestion: getSecurityQuestion, resetPassword: resetPassword
  };
  if (publik.hasOwnProperty(fn)) {
    return (fn === "registerUser" || fn === "resetPassword") ? denganKunci_(publik[fn], a) : publik[fn].apply(null, a);
  }

  var user = cekSesi_(token);

  // Semua pengguna yang sudah login. Identitas diambil dari sesi, bukan dari browser.
  if (fn === "getDaftarFolder") return getDaftarFolder();
  if (fn === "getIsiMateri") return getIsiMateri(a[0]);
  if (fn === "getAllUjian") return daftarUjianUntuk_(user);
  if (fn === "getRiwayatPeserta") return getRiwayatPeserta(user.email);
  if (fn === "mulaiUjian") return mulaiUjian(user, a[0], a[1]);
  if (fn === "kumpulkanUjian") return denganKunci_(kumpulkanUjian, [user, a[0], a[1], a[2]]);
  if (fn === "catatPelanggaranTab") return catatPelanggaranTab(a[0], user.nama, user.email, Number(a[1]) || 1);

  var khususBaca = {
    getDashboardStats: getDashboardStats, getAllUsers: getAllUsers, getRekapNilai: getRekapNilai,
    getLogKecurangan: getLogKecurangan, getAllSoal: getAllSoal, getDaftarKategoriSoal: getDaftarKategoriSoal,
    uploadSertifikatPeserta: uploadSertifikatPeserta, uploadGambarSoal: uploadGambarSoal
  };
  var khususUbah = {
    addUserManual: addUserManual, tambahFolderBaru: tambahFolderBaru, tambahMateriBaru: tambahMateriBaru,
    hapusDataMateri: hapusDataMateri, updateMateri: updateMateri, tambahUjianBaru: tambahUjianBaru,
    updateUjian: updateUjian, hapusUjian: hapusUjian, simpanKelulusanDanSertifikat: simpanKelulusanDanSertifikat,
    hapusSemuaLogKecurangan: hapusSemuaLogKecurangan, tambahBanyakSoal: tambahBanyakSoal,
    updateSoal: updateSoal, hapusSoal: hapusSoal
  };
  var baca = khususBaca.hasOwnProperty(fn), ubah = khususUbah.hasOwnProperty(fn);
  if (!baca && !ubah) throw new Error("Fungsi tidak dikenal: " + fn);
  if (user.role !== "admin") throw new Error("Akses ditolak. Hanya untuk Admin.");
  return baca ? khususBaca[fn].apply(null, a) : denganKunci_(khususUbah[fn], a);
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
  var user = isi ? cariUser_(isi.email) : null;
  if (!user) {
    var err = new Error("Sesi berakhir. Silakan login ulang.");
    err.kode = "SESI";
    throw err;
  }
  return user;
}

function cariUser_(email) {
  var data = getSS().getSheetByName("Users").getDataRange().getValues();
  var target = String(email).trim().toLowerCase();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][2]).trim().toLowerCase() === target) {
      return {
        email: target,
        nama: data[i][1] ? data[i][1].toString() : "Pengguna",
        role: data[i][4] ? data[i][4].toString().toLowerCase().trim() : "peserta"
      };
    }
  }
  return null;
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

function teks_(v) {
  return (v === null || v === undefined) ? "" : v.toString();
}

// ==========================================
// 1. SETUP SHEET
// ==========================================
function pastikanSemuaSheetAda() {
  var ss = getSS();
  var sheets = ["Users", "FolderMateri", "IsiMateri", "Ujian", "Soal", "HasilUjian", "LogKecurangan"];
  var headers = [
    ["ID_User", "Nama", "Email", "Password", "Role", "Pertanyaan", "Jawaban"],
    ["ID Folder", "Nama Folder", "Tanggal Buat"],
    ["ID Materi", "Nama Folder", "Tipe", "Judul", "Link/Konten", "Tanggal Buat"],
    ["Nama Ujian", "Waktu Mulai", "Waktu Selesai", "Durasi", "Token", "Status", "Bank Soal"],
    ["Kategori", "Pertanyaan", "A", "B", "C", "D", "E", "Kunci", "Gambar", "Dimensi", "Bobot"],
    ["ID_Hasil", "Nama Ujian", "Nama Peserta", "Email Peserta", "Benar", "Salah", "Total Soal", "Nilai", "Waktu Selesai", "Pindah Tab", "Nilai Dimensi", "Status Kelulusan", "Link Sertifikat"],
    ["ID_Log", "Waktu", "Nama Ujian", "Nama Peserta", "Email Peserta", "Keterangan", "Status"]
  ];

  for (var i = 0; i < sheets.length; i++) {
    var sheet = ss.getSheetByName(sheets[i]);
    if (!sheet) {
      sheet = ss.insertSheet(sheets[i]);
      sheet.appendRow(headers[i]);
      if (sheets[i] === "Users") {
        sheet.appendRow(["1", "Admin Lab", "admin@uny.ac.id", "admin123", "admin", "Apa nama hewan peliharaan pertama Anda?", "kucing"]);
      }
    } else {
      // Pastikan kolom baru ditambahkan otomatis jika sheet lama sudah ada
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
  var sheet = getSS().getSheetByName("Users");
  if (!sheet) {
    pastikanSemuaSheetAda();
    sheet = getSS().getSheetByName("Users");
  }
  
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
    jaw ? aman_(String(jaw).toLowerCase()) : "-"
  ]);
  
  return { status: "sukses" };
}

function loginUser(email, pass) {
  var sheet = getSS().getSheetByName("Users");
  if (!sheet) {
    pastikanSemuaSheetAda();
    sheet = getSS().getSheetByName("Users");
  }
  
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
  var sheet = getSS().getSheetByName("Users");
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
  var sheet = getSS().getSheetByName("Users");
  if (!sheet) return { status: "gagal", pesan: "Terjadi kesalahan sistem." };
  
  var data = sheet.getDataRange().getValues();
  var inputEmail = email.toString().trim().toLowerCase();
  var inputJawaban = jawaban.toString().trim().toLowerCase();
  if (terkunci_("reset:" + inputEmail)) return { status: "gagal", pesan: "Terlalu banyak percobaan. Coba lagi 10 menit." };
  if (String(passBaru).trim().length < 6) return { status: "gagal", pesan: "Password minimal 6 karakter!" };
  
  for (var i = 1; i < data.length; i++) {
    if (data[i][2] && data[i][2].toString().trim().toLowerCase() === inputEmail) { 
      // Akun buatan Admin & akun admin tidak punya jawaban rahasia yang aman.
      if (data[i][5] === "Dibuat oleh Admin" || String(data[i][4]).toLowerCase().trim() === "admin") {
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
// 3. FUNGSI DASHBOARD & KELOLA PENGGUNA
// ==========================================
function getDashboardStats() {
  var ss = getSS();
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
  var sheet = getSS().getSheetByName("Users");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  var result = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i][2] && data[i][2].toString().trim() !== "") { 
      result.push({ 
        nama: data[i][1] || "-",                             
        email: data[i][2].toString(),                        
        password: data[i][3] || "-",                         
        role: data[i][4] ? data[i][4].toString().toLowerCase().trim() : "peserta" 
      });
    }
  }
  return result;
}

function addUserManual(nama, email, pass, role) {
  var sheet = getSS().getSheetByName("Users");
  var data = sheet.getDataRange().getValues();
  var inputEmail = email.toString().trim().toLowerCase();
  
  for (var i = 1; i < data.length; i++) {
    if (data[i][2] && data[i][2].toString().trim().toLowerCase() === inputEmail) { 
      return { status: "gagal", pesan: "Email sudah digunakan!" };
    }
  }
  var newId = "USR" + new Date().getTime();
  sheet.appendRow([newId, nama, inputEmail, pass, role, "Dibuat oleh Admin", "admin"]);
  return { status: "sukses" };
}

// ==========================================
// 4. FUNGSI KELOLA MATERI (FOLDER & ISI)
// ==========================================
function getDaftarFolder() {
  var sheetFolder = getSS().getSheetByName("FolderMateri");
  var sheetIsi = getSS().getSheetByName("IsiMateri");
  var dataFolder = sheetFolder ? sheetFolder.getDataRange().getValues() : [];
  var dataIsi = sheetIsi ? sheetIsi.getDataRange().getValues() : [];
  var result = [];
  
  for (var i = 1; i < dataFolder.length; i++) {
    var namaFolder = dataFolder[i][1];
    var jumlahItem = 0;
    for (var j = 1; j < dataIsi.length; j++) {
      if (dataIsi[j][1] === namaFolder) jumlahItem++;
    }
    result.push({ nama: namaFolder, jumlah: jumlahItem });
  }
  return result;
}

function tambahFolderBaru(namaFolder) {
  var sheet = getSS().getSheetByName("FolderMateri");
  var id = "FLD-" + new Date().getTime();
  var tanggal = Utilities.formatDate(new Date(), "GMT+7", "dd MMM yyyy");
  sheet.appendRow([id, namaFolder, tanggal]);
  return { status: "sukses" };
}

function getIsiMateri(namaFolder) {
  var sheet = getSS().getSheetByName("IsiMateri");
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
  var sheet = getSS().getSheetByName("IsiMateri");
  var id = "MTR-" + new Date().getTime();
  var tanggal = Utilities.formatDate(new Date(), "GMT+7", "dd MMM yyyy");
  sheet.appendRow([id, namaFolder, tipe, judul, konten, tanggal]);
  return { status: "sukses" };
}

function hapusDataMateri(idMateri) {
  var sheet = getSS().getSheetByName("IsiMateri");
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
  var sheet = getSS().getSheetByName("IsiMateri");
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
// 5. FUNGSI UJIAN (CRUD), REKAP NILAI, KELULUSAN & SERTIFIKAT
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

function getAllUjian() {
  var sheet = getSS().getSheetByName("Ujian");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  var result = [];
  for (var i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    result.push({ 
      row: i + 1,
      nama: data[i][0].toString(), 
      mulai: formatDateForInput(data[i][1]),
      selesai: formatDateForInput(data[i][2]),
      durasi: data[i][3], 
      token: data[i][4] ? data[i][4].toString() : "", 
      status: data[i][5] ? data[i][5].toString() : "Aktif",
      bankSoal: data[i][6] ? data[i][6].toString() : "-"
    });
  }
  return result;
}

function tambahUjianBaru(nama, mulai, selesai, durasi, token, bankSoal) {
  var sheet = getSS().getSheetByName("Ujian");
  sheet.appendRow([nama, mulai, selesai, durasi, token, "Aktif", bankSoal]);
  return { status: "sukses" };
}

function updateUjian(row, nama, mulai, selesai, durasi, token, status, bankSoal) {
  var sheet = getSS().getSheetByName("Ujian");
  if (!sheet || row < 2) return { status: "gagal", pesan: "Data ujian tidak valid." };
  sheet.getRange(row, 1, 1, 7).setValues([[nama, mulai, selesai, durasi, token, status, bankSoal]]);
  return { status: "sukses" };
}

function hapusUjian(row) {
  var sheet = getSS().getSheetByName("Ujian");
  if (!sheet || row < 2) return { status: "gagal" };
  sheet.deleteRow(row);
  return { status: "sukses" };
}

function daftarUjianUntuk_(user) {
  var list = getAllUjian();
  if (user.role !== "admin") list.forEach(function (u) { delete u.token; delete u.row; });
  return list;
}

function cariUjian_(namaUjian) {
  var list = getAllUjian();
  for (var i = 0; i < list.length; i++) {
    if (list[i].nama === String(namaUjian)) return list[i];
  }
  return null;
}

// ID soal dibuat dari isinya, sehingga tetap cocok walau baris sheet bergeser.
function idSoal_(s) {
  var isi = JSON.stringify([s.pertanyaan, s.a, s.b, s.c, s.d, s.e, s.gambar]);
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, isi, Utilities.Charset.UTF_8));
}

function mulaiUjian(user, namaUjian, tokenUjian) {
  var u = cariUjian_(namaUjian);
  if (!u || u.status !== "Aktif") return { status: "gagal", pesan: "Ujian tidak tersedia atau sudah ditutup." };
  var kunciCoba = "ujian:" + user.email + ":" + u.nama;
  if (terkunci_(kunciCoba)) return { status: "gagal", pesan: "Terlalu banyak percobaan. Coba lagi 10 menit." };
  if (String(tokenUjian).trim() !== u.token.trim()) {
    catatGagal_(kunciCoba);
    return { status: "gagal", pesan: "Token ujian salah!" };
  }
  var soal = getSoalByKategori(u.bankSoal).map(function (s) {
    var id = idSoal_(s);
    delete s.kunci; // kunci jawaban tidak pernah dikirim ke peserta
    s.id = id;
    return s;
  });
  if (soal.length === 0) return { status: "gagal", pesan: "Bank soal untuk ujian ini masih kosong!" };
  var tiket = buatTiket_({
    jenis: "ujian", email: user.email, ujian: u.nama,
    idHasil: "HSL-" + Date.now() + "-" + Utilities.getUuid().slice(0, 4),
    exp: Date.now() + MASA_SESI_MS
  });
  return { status: "sukses", soal: soal, durasi: u.durasi, tiket: tiket };
}

// jawaban = { idSoal: "A", ... }
function kumpulkanUjian(user, tiket, jawaban, pindahTab) {
  var t = bacaTiket_(tiket, "ujian");
  if (!t || t.email !== user.email) return { status: "gagal", pesan: "Sesi ujian tidak valid." };
  var u = cariUjian_(t.ujian);
  if (!u) return { status: "gagal", pesan: "Data ujian tidak ditemukan." };
  jawaban = jawaban || {};

  var benar = 0, totalBobot = 0, bobotBenar = 0, dimensi = {};
  var soal = getSoalByKategori(u.bankSoal);
  soal.forEach(function (s) {
    var id = idSoal_(s);
    var ok = String(jawaban[id] || "").toUpperCase() === s.kunci;
    var d = dimensi[s.dimensi] || (dimensi[s.dimensi] = { totalBobot: 0, bobotBenar: 0, benar: 0, total: 0 });
    totalBobot += s.bobot; d.totalBobot += s.bobot; d.total++;
    if (ok) { benar++; bobotBenar += s.bobot; d.bobotBenar += s.bobot; d.benar++; }
  });

  var nilai = totalBobot > 0 ? Math.round((bobotBenar / totalBobot) * 100) : 0;
  var peta = {};
  Object.keys(dimensi).forEach(function (k) {
    peta[k] = Math.round((dimensi[k].bobotBenar / dimensi[k].totalBobot) * 100);
  });

  var hasil = {
    status: "sukses", nilai: nilai, benar: benar, salah: soal.length - benar, total: soal.length,
    bobotBenar: bobotBenar, totalBobot: totalBobot, dimensi: dimensi, nilaiDimensi: peta
  };

  // Kirim ulang (misalnya koneksi putus) tidak membuat baris ganda.
  var sheet = getSS().getSheetByName("HasilUjian");
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === t.idHasil) {
      return { status: "gagal", pesan: "Jawaban sudah tersimpan. Lihat nilai di menu Riwayat." };
    }
  }
  sheet.appendRow([
    t.idHasil, u.nama, aman_(user.nama), user.email, benar, soal.length - benar, soal.length, nilai,
    Utilities.formatDate(new Date(), "GMT+7", "dd MMM yyyy HH:mm"),
    Number(pindahTab) || 0, JSON.stringify(peta), "Menunggu", ""
  ]);
  return hasil;
}

function getRekapNilai(namaUjian) {
  pastikanSemuaSheetAda();
  var sheet = getSS().getSheetByName("HasilUjian");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  var result = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i][1] && data[i][1].toString().trim() === namaUjian.toString().trim()) {
      result.push({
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
        linkSertifikat: data[i][12] ? data[i][12].toString() : ""
      });
    }
  }
  return result;
}

function getRiwayatPeserta(emailPeserta) {
  pastikanSemuaSheetAda();
  var sheet = getSS().getSheetByName("HasilUjian");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  var targetEmail = emailPeserta.toString().trim().toLowerCase();
  var result = [];
  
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
        linkSertifikat: data[i][12] ? data[i][12].toString() : ""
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
  pastikanSemuaSheetAda();
  var sheet = getSS().getSheetByName("HasilUjian");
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
  var sheet = getSS().getSheetByName("LogKecurangan");
  if (!sheet) {
    pastikanSemuaSheetAda();
    sheet = getSS().getSheetByName("LogKecurangan");
  }
  var id = "LOG-" + new Date().getTime();
  var waktu = Utilities.formatDate(new Date(), "GMT+7", "dd MMM yyyy HH:mm:ss");
  var ket = "Terdeteksi berpindah tab / meninggalkan jendela ujian (ke-" + jumlahKe + ")";
  sheet.appendRow([id, waktu, aman_(namaUjian), aman_(namaPeserta), emailPeserta, ket, "Baru"]);
  return { status: "sukses" };
}

function getLogKecurangan() {
  var sheet = getSS().getSheetByName("LogKecurangan");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  var result = [];
  for (var i = data.length - 1; i >= 1; i--) {
    if (!data[i][0]) continue;
    result.push({
      id: data[i][0].toString(),
      waktu: formatWaktuTampil(data[i][1]),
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
  var sheet = getSS().getSheetByName("LogKecurangan");
  if (!sheet) return { status: "sukses" };
  if (sheet.getLastRow() > 1) {
    sheet.deleteRows(2, sheet.getLastRow() - 1);
  }
  return { status: "sukses" };
}

// ==========================================
// 6. FUNGSI BANK SOAL (DIMENSI, BOBOT, GAMBAR, MULTI-SOAL & CRUD)
// ==========================================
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
  pastikanSemuaSheetAda();
  var sheet = getSS().getSheetByName("Soal");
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

function getSoalByKategori(kategori) {
  pastikanSemuaSheetAda();
  var sheet = getSS().getSheetByName("Soal");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  var result = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] && data[i][0].toString().trim() === kategori.toString().trim()) {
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

function getDaftarKategoriSoal() {
  var sheet = getSS().getSheetByName("Soal");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  var kategoriUnik = [];
  for (var i = 1; i < data.length; i++) {
    var kat = data[i][0] ? data[i][0].toString().trim() : "";
    if (kat !== "" && kategoriUnik.indexOf(kat) === -1) {
      kategoriUnik.push(kat);
    }
  }
  return kategoriUnik;
}

function tambahBanyakSoal(kategori, daftarSoal) {
  pastikanSemuaSheetAda();
  var sheet = getSS().getSheetByName("Soal");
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
  pastikanSemuaSheetAda();
  var sheet = getSS().getSheetByName("Soal");
  if (!sheet || row < 2) return { status: "gagal" };
  var dim = (dimensi && dimensi.toString().trim() !== "") ? dimensi.toString().trim() : "Umum";
  var bobotVal = parseFloat(bobot);
  if (isNaN(bobotVal) || bobotVal <= 0) bobotVal = 1;
  sheet.getRange(row, 1, 1, 11).setValues([[kategori.trim(), tanya, a, b, c, d, e, kunci, gambar || "", dim, bobotVal]]);
  return { status: "sukses" };
}

function hapusSoal(row) {
  var sheet = getSS().getSheetByName("Soal");
  if (!sheet || row < 2) return { status: "gagal" };
  sheet.deleteRow(row);
  return { status: "sukses" };
}
