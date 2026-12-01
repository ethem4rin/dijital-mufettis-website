/* ============================================================
   Dijital Müfettiş — Arka Plan Motoru (Web Worker)
   Pyodide (tarayıcı Python'u) ve analiz motoru bu Worker'da çalışır.
   Böylece ağır hesaplama ANA İŞ PARÇACIĞINI kilitlemez; sayfa donmaz.
   Ana sayfa (app.js) buraya mesaj gönderir, sonuçları mesajla alır.
   ============================================================ */
"use strict";

importScripts("https://cdn.jsdelivr.net/pyodide/v0.26.4/full/pyodide.js");

let pyodide = null;
let glue = null;
let paths = []; // yüklenen dosyaların Pyodide FS yolları

function post(msg, transfer) { self.postMessage(msg, transfer || []); }

async function init() {
  try {
    post({ type: "boot", text: "Python çalışma zamanı indiriliyor…" });
    pyodide = await loadPyodide();

    post({ type: "boot", text: "Analiz kütüphaneleri yükleniyor (pandas)…" });
    await pyodide.loadPackage("pandas");

    post({ type: "boot", text: "Analiz kütüphaneleri yükleniyor (openpyxl)…" });
    try {
      await pyodide.loadPackage("openpyxl");
    } catch (e) {
      await pyodide.loadPackage("micropip");
      const mp = pyodide.pyimport("micropip");
      await mp.install("openpyxl");
    }

    post({ type: "boot", text: "Denetim motoru hazırlanıyor…" });
    for (const f of ["config.py", "analiz_motoru.py", "web_glue.py"]) {
      const r = await fetch(f + "?v=2");
      if (!r.ok) throw new Error(f + " yüklenemedi (" + r.status + ")");
      pyodide.FS.writeFile("/home/pyodide/" + f, await r.text());
    }
    await pyodide.runPythonAsync(
      "import sys\n" +
      "sys.path.insert(0, '/home/pyodide')\n" +
      "import config, analiz_motoru, web_glue\n"
    );
    glue = pyodide.pyimport("web_glue");
    post({ type: "ready" });
  } catch (err) {
    post({ type: "bootError", error: String((err && err.message) || err) });
  }
}

self.onmessage = async (ev) => {
  const { id, cmd, data } = ev.data || {};
  try {
    if (cmd === "oku") {
      paths = [];
      for (let i = 0; i < data.files.length; i++) {
        const p = "/tmp/pdks_" + i + ".xlsx";
        pyodide.FS.writeFile(p, new Uint8Array(data.files[i].buffer));
        paths.push(p);
      }
      const result = glue.oku(paths[0]);
      post({ id, ok: true, result });
    } else if (cmd === "sutunlar") {
      const result = glue.sutunlar(data.sheet, data.baslik_index);
      post({ id, ok: true, result });
    } else if (cmd === "denetle") {
      const payload = JSON.parse(data.payload);
      payload.dosyalar = paths; // Worker kendi FS yollarını enjekte eder
      const result = glue.denetle(JSON.stringify(payload));
      const obj = JSON.parse(result);
      let report = null;
      if (obj.rapor_hazir && obj.rapor_yolu) {
        try {
          const bytes = pyodide.FS.readFile(obj.rapor_yolu); // Uint8Array
          report = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
        } catch (e) { /* rapor okunamadıysa indirme gizlenir */ }
      }
      post({ id, ok: true, result, report }, report ? [report] : []);
    } else {
      post({ id, ok: false, error: "Bilinmeyen komut: " + cmd });
    }
  } catch (err) {
    post({ id, ok: false, error: String((err && err.message) || err) });
  }
};

init();
