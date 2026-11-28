// Pengganti google.script.run: kode tampilan tetap sama, tetapi dikirim lewat fetch.
(function () {
  async function panggil(fn, args) {
    if (!/^https:\/\//.test(window.API_URL || "")) throw new Error("URL API belum diisi di config.js");
    // text/plain agar tidak memicu preflight CORS (tidak didukung Apps Script).
    let res;
    try {
    res = await fetch(window.API_URL, {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify({ fn: fn, args: args, token: window.sesiToken || "" })
    });
    } catch (e) {
      throw new Error("Tidak bisa menghubungi Apps Script. Cek deployment (Who has access: Anyone, versi terbaru) dan URL di config.js.");
    }
    let json;
    try { json = await res.json(); }
    catch (e) { throw new Error("Server tidak merespons dengan benar. Periksa deployment Apps Script."); }
    if (!json.ok) {
      const err = new Error(json.error);
      err.kode = json.kode;
      throw err;
    }
    return json.data;
  }

  function runner(sukses, gagal) {
    return new Proxy({}, {
      get(_, nama) {
        if (nama === "withSuccessHandler") return (f) => runner(f, gagal);
        if (nama === "withFailureHandler") return (f) => runner(sukses, f);
        return (...args) => {
          panggil(nama, args).then(
            (data) => { if (sukses) sukses(data); },
            (err) => {
              // Saat ujian berlangsung jangan muat ulang halaman, agar jawaban tidak hilang.
              if (gagal) return gagal(err);
              alert(err.message);
              if (err.kode === "SESI") location.reload();
            }
          );
        };
      }
    });
  }

  window.google = { script: { get run() { return runner(); } } };
})();
