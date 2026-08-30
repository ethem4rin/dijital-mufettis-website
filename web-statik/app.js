/* ============================================================
   Dijital Müfettiş — Tarayıcı (Pyodide) Sürümü
   Sunucu YOK. Analiz motoru tarayıcının içinde (WebAssembly) çalışır.
   Arayüz mantığı sunucu sürümüyle aynı; sadece veri katmanı fetch yerine
   doğrudan Python (web_glue) çağırır.
   ============================================================ */
"use strict";

const $ = (id) => document.getElementById(id);

const PY_BASE = "https://cdn.jsdelivr.net/pyodide/v0.26.4/full/";
let pyodide = null;
let glue = null;
let pyReady = false;

const state = {
  layout: "tabular",
  sheets: [],
  sheet: null,
  headerIndex: 0,
  columns: [],
  guess: {},
  flags: { soyad: "", cikis: "" },
  vardiyalar: {},
  ozel: {},
  sektor: "Genel Sektör",
  sonuc: null,
  raporYolu: null,
  dosyalar: [],       // Pyodide FS yolları (çoklu ay için birden çok)
  dosyaAdlari: [],    // gerçek dosya adları (banner için)
};

const MAP_KEYS = ["ad", "soyad", "tarih", "giris", "cikis"];

const SEKTOR_HINT = {
  "Genel Sektör": "Genel Sektör: haftalık 45 saat, günlük 11 saat sınırı.",
  "Sağlık": "Sağlık: gece 7,5 saati aşımında yazılı onay denetimi uygulanır (ceza değil, uyarı).",
  "Turizm": "Turizm: gece 7,5 saati aşımında yazılı onay denetimi uygulanır (ceza değil, uyarı).",
  "Güvenlik": "Güvenlik: gece 7,5 saati aşımında yazılı onay denetimi uygulanır (ceza değil, uyarı).",
  "Madencilik": "Madencilik: haftalık 37,5 saat / günlük 7,5 saat; fazla çalışma kural olarak yasaktır.",
};

const KAT_ETIKET = {
  gunluk_sinir: "Günlük Sınır", gece: "Gece Çalışması", gece_onay: "Gece Onay Denetimi",
  dinlenme_11: "Vardiya Dinlenmesi (11s)", dinlenme_12: "Mesai Arası Dinlenme (12s)",
  ubgt: "Resmi Tatil", hafta_tatili: "Hafta Tatili", vardiya_rotasyon: "Vardiya Rotasyonu",
  maden_fm: "Maden Fazla Çalışma", gebe: "Gebe Çalışan", emziren: "Emziren Çalışan",
};

/* ---------- Yardımcılar ---------- */
function showOverlay(txt) { $("overlayText").textContent = txt || "İşleniyor…"; $("overlay").hidden = false; }
function hideOverlay() { $("overlay").hidden = true; }
function setBoot(txt) { $("bootText").textContent = txt; }
function hideBoot() { $("bootOverlay").hidden = true; }

function gotoStep(n) {
  document.querySelectorAll(".panel").forEach((p) => p.classList.remove("active"));
  const map = { 1: "panel-upload", 2: "panel-config", 3: "panel-results" };
  $(map[n]).classList.add("active");
  document.querySelectorAll(".stepper .step").forEach((s) => {
    const sn = +s.dataset.step;
    s.classList.toggle("is-active", sn === n);
    s.classList.toggle("is-done", sn < n);
  });
  window.scrollTo({ top: 0, behavior: "smooth" });
}

function trNum(n) {
  return Number(n).toLocaleString("tr-TR", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}
function escapeHtml(s) {
  return String(s ?? "").replace(/[&<>"']/g, (c) =>
    ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}

/* ============================================================
   PYODIDE BAŞLATMA (tarayıcı içi Python motoru)
   ============================================================ */
async function initPy() {
  try {
    setBoot("Python çalışma zamanı indiriliyor…");
    pyodide = await loadPyodide({ indexURL: PY_BASE });

    setBoot("Analiz kütüphaneleri yükleniyor (pandas)…");
    await pyodide.loadPackage("pandas");

    setBoot("Analiz kütüphaneleri yükleniyor (openpyxl)…");
    try {
      await pyodide.loadPackage("openpyxl");
    } catch (e) {
      await pyodide.loadPackage("micropip");
      const mp = pyodide.pyimport("micropip");
      await mp.install("openpyxl");
    }

    setBoot("Denetim motoru hazırlanıyor…");
    for (const f of ["config.py", "analiz_motoru.py", "web_glue.py"]) {
      const resp = await fetch(f + "?v=1");
      if (!resp.ok) throw new Error(`${f} yüklenemedi (${resp.status})`);
      const txt = await resp.text();
      pyodide.FS.writeFile("/home/pyodide/" + f, txt);
    }
    await pyodide.runPythonAsync(
      "import sys\n" +
      "sys.path.insert(0, '/home/pyodide')\n" +
      "import config, analiz_motoru, web_glue\n"
    );
    glue = pyodide.pyimport("web_glue");
    pyReady = true;
    hideBoot();
  } catch (err) {
    setBoot("Motor yüklenemedi ⚠");
    $("bootOverlay").querySelector(".boot-sub").textContent =
      "Hata: " + err.message + " — İnternet bağlantınızı kontrol edip sayfayı yenileyin.";
  }
}

/* ============================================================
   ADIM 1 — YÜKLEME (tarayıcı içi)
   ============================================================ */
const dz = $("dropzone");
$("browseBtn").addEventListener("click", (e) => { e.stopPropagation(); $("fileInput").click(); });
dz.addEventListener("click", () => $("fileInput").click());
$("fileInput").addEventListener("change", (e) => { if (e.target.files.length) uploadFiles(e.target.files); });

["dragenter", "dragover"].forEach((ev) =>
  dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.add("drag"); }));
["dragleave", "drop"].forEach((ev) =>
  dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.remove("drag"); }));
dz.addEventListener("drop", (e) => { if (e.dataTransfer.files.length) uploadFiles(e.dataTransfer.files); });

async function uploadFiles(fileList) {
  const st = $("uploadStatus");
  const files = Array.from(fileList);
  const hatali = files.filter((f) => "." + f.name.split(".").pop().toLowerCase() !== ".xlsx");
  if (hatali.length) {
    st.hidden = false; st.className = "upload-status err";
    st.textContent = "Bu web sürümü yalnızca .xlsx destekler (" + hatali[0].name + "). Excel'de 'Farklı Kaydet → .xlsx' ile kaydedip tekrar deneyin.";
    return;
  }
  if (!pyReady) {
    st.hidden = false; st.className = "upload-status load";
    st.textContent = "Denetim motoru hâlâ yükleniyor, birkaç saniye sonra tekrar deneyin…";
    return;
  }
  st.hidden = false; st.className = "upload-status load";
  st.textContent = files.length > 1 ? `${files.length} dosya çözümleniyor…` : "Dosya çözümleniyor…";
  showOverlay(files.length > 1 ? `${files.length} dosya çözümleniyor…` : "Dosya çözümleniyor…");
  try {
    // Tüm dosyaları Pyodide diskine yaz; adlarına göre sırala (2026-01, 2026-02 …)
    const sirali = files.slice().sort((a, b) => a.name.localeCompare(b.name, "tr"));
    state.dosyalar = [];
    state.dosyaAdlari = [];
    for (let i = 0; i < sirali.length; i++) {
      const buf = new Uint8Array(await sirali[i].arrayBuffer());
      const yol = `/tmp/pdks_${i}.xlsx`;
      pyodide.FS.writeFile(yol, buf);
      state.dosyalar.push(yol);
      state.dosyaAdlari.push(sirali[i].name);
    }
    // Tespit (sayfa/başlık/sütun) İLK dosyaya göre yapılır.
    const data = JSON.parse(glue.oku(state.dosyalar[0]));
    if (data.error) throw new Error(data.error);
    applyUpload(data, state.dosyaAdlari);
    st.hidden = true;
    gotoStep(2);
  } catch (err) {
    st.className = "upload-status err"; st.textContent = err.message;
  } finally { hideOverlay(); }
}

function applyUpload(data, fileNames) {
  state.layout = data.layout;
  state.sheets = data.sayfalar || [];
  state.sheet = data.secili_sayfa;
  state.headerIndex = data.baslik_index ?? 0;
  state.columns = data.sutunlar || [];
  state.guess = data.tahmin || {};
  state.flags = { soyad: data.soyad_birlesik_flag, cikis: data.cikis_birlesik_flag };

  const adlar = Array.isArray(fileNames) ? fileNames : [fileNames];
  const cok = adlar.length > 1;
  $("fbName").textContent = cok ? `${adlar.length} dosya (çoklu ay denetimi)` : adlar[0];
  const sayfaNot = state.sheets.length > 1 && state.sheet ? ` · Sayfa: ${state.sheet}` : "";
  const dosyaNot = cok ? ` · ${adlar.join(", ")}` : "";
  $("fbMeta").textContent = (state.layout === "blocked"
    ? "Bloklu PDKS format tespit edildi" + sayfaNot
    : `${state.columns.length} sütun tespit edildi` + sayfaNot) + dosyaNot;

  const ss = $("sheetSelect"); ss.innerHTML = "";
  state.sheets.forEach((s) => {
    const o = document.createElement("option");
    o.value = s; o.textContent = s; if (s === state.sheet) o.selected = true;
    ss.appendChild(o);
  });
  $("sheetField").style.display = state.sheets.length > 1 ? "" : "none";

  const blocked = state.layout === "blocked";
  $("mappingCard").hidden = blocked;
  $("blockedCard").hidden = !blocked;
  $("sheetCard").hidden = false;
  $("headerField").style.display = blocked ? "none" : "";
  $("headerInput").value = state.headerIndex ?? 0;

  renderPreview(data.onizleme || []);
  if (!blocked) renderMapping();
}

/* ============================================================
   ADIM 2 — YAPILANDIRMA
   ============================================================ */
function renderPreview(rows) {
  const t = $("previewTable"); t.innerHTML = "";
  rows.forEach((r, ri) => {
    const tr = document.createElement("tr");
    if (state.layout !== "blocked" && ri === state.headerIndex) tr.className = "header-row";
    r.forEach((c) => { const td = document.createElement("td"); td.textContent = c; tr.appendChild(td); });
    t.appendChild(tr);
  });
}

function fillSelect(sel, options, selected) {
  sel.innerHTML = "";
  options.forEach((opt) => {
    const o = document.createElement("option");
    o.value = opt; o.textContent = opt;
    if (opt === selected) o.selected = true;
    sel.appendChild(o);
  });
}

function renderMapping() {
  const cols = state.columns, g = state.guess;
  fillSelect($("map-ad"), cols, g.ad);
  fillSelect($("map-soyad"), [state.flags.soyad, ...cols], g.soyad || state.flags.soyad);
  fillSelect($("map-tarih"), cols, g.tarih);
  fillSelect($("map-giris"), cols, g.giris);
  fillSelect($("map-cikis"), [state.flags.cikis, ...cols], g.cikis || state.flags.cikis);
}

async function refreshColumns() {
  if (!pyReady) return;
  showOverlay("Sütunlar yenileniyor…");
  try {
    const bi = state.layout === "blocked" ? 0 : state.headerIndex;
    const data = JSON.parse(glue.sutunlar(state.sheet, bi === null ? null : bi));
    if (data.error) throw new Error(data.error);
    state.headerIndex = data.baslik_index ?? state.headerIndex;
    state.columns = data.sutunlar || [];
    if (data.tahmin && Object.keys(data.tahmin).length) state.guess = data.tahmin;
    $("headerInput").value = state.headerIndex;
    renderPreview(data.onizleme || []);
    if (state.layout !== "blocked") renderMapping();
  } catch (err) {
    alert("Sütunlar yenilenemedi: " + err.message);
  } finally { hideOverlay(); }
}

$("sheetSelect").addEventListener("change", (e) => {
  state.sheet = e.target.value;
  state.headerIndex = null;
  refreshColumns().then(() => { if (state.headerIndex == null) state.headerIndex = 0; });
});
$("headerInput").addEventListener("change", (e) => {
  const v = parseInt(e.target.value, 10);
  state.headerIndex = isNaN(v) || v < 0 ? 0 : v;
  refreshColumns();
});

$("sektorSeg").addEventListener("click", (e) => {
  const btn = e.target.closest("button"); if (!btn) return;
  document.querySelectorAll("#sektorSeg button").forEach((b) => b.classList.remove("is-on"));
  btn.classList.add("is-on");
  state.sektor = btn.dataset.val;
  $("sektorHint").textContent = SEKTOR_HINT[state.sektor];
});

[["esik1", "esik1b"], ["esik2", "esik2b"], ["esik3", "esik3b"]].forEach(([a, b]) => {
  $(a).addEventListener("input", () => { $(b).value = $(a).value; });
});

$("postaToggle").addEventListener("change", (e) => {
  $("vardiyaBox").hidden = !e.target.checked;
  if (e.target.checked && Object.keys(state.vardiyalar).length === 0) {
    state.vardiyalar = {
      "Sabah Vardiyası": { basla: "07:00", bitir: "15:00" },
      "Akşam Vardiyası": { basla: "15:00", bitir: "23:00" },
      "Gece Vardiyası": { basla: "23:00", bitir: "07:00" },
    };
    renderVardiya();
  }
});

function renderVardiya() {
  const box = $("vardiyaList"); box.innerHTML = "";
  Object.entries(state.vardiyalar).forEach(([ad, v]) => {
    const chip = document.createElement("span");
    chip.className = "chip";
    chip.innerHTML = `${escapeHtml(ad)} <span class="chip-tag">${escapeHtml(v.basla)}–${escapeHtml(v.bitir)}</span> <button class="chip-x">✕</button>`;
    chip.querySelector(".chip-x").addEventListener("click", () => { delete state.vardiyalar[ad]; renderVardiya(); });
    box.appendChild(chip);
  });
}
$("vAddBtn").addEventListener("click", () => {
  const ad = $("vAd").value.trim(), b = $("vBasla").value.trim(), bit = $("vBitir").value.trim();
  if (!ad || !b || !bit) { alert("Vardiya adı, başlangıç ve bitiş saatini girin."); return; }
  state.vardiyalar[ad] = { basla: b, bitir: bit };
  $("vAd").value = ""; $("vBasla").value = ""; $("vBitir").value = "";
  renderVardiya();
});

function renderOzel() {
  const box = $("ozelList"); box.innerHTML = "";
  Object.entries(state.ozel).forEach(([ad, durum]) => {
    const chip = document.createElement("span");
    chip.className = "chip";
    chip.innerHTML = `${escapeHtml(ad)} <span class="chip-tag">${escapeHtml(durum)}</span> <button class="chip-x">✕</button>`;
    chip.querySelector(".chip-x").addEventListener("click", () => { delete state.ozel[ad]; renderOzel(); });
    box.appendChild(chip);
  });
}
$("odAddBtn").addEventListener("click", () => {
  const ad = $("odAd").value.trim(), durum = $("odDurum").value;
  if (!ad) { alert("Çalışan adı girin."); return; }
  state.ozel[ad] = durum;
  $("odAd").value = "";
  renderOzel();
});

$("changeFileBtn").addEventListener("click", () => gotoStep(1));
$("backToUpload").addEventListener("click", () => gotoStep(1));

/* ============================================================
   ADIM 2 → 3 : DENETİM (tarayıcı içi)
   ============================================================ */
$("analyzeBtn").addEventListener("click", runAnalysis);

async function runAnalysis() {
  if (!pyReady) { alert("Denetim motoru hâlâ yükleniyor, birkaç saniye sonra tekrar deneyin."); return; }
  const harita = {};
  if (state.layout !== "blocked") {
    MAP_KEYS.forEach((k) => { harita[k] = $("map-" + k).value; });
  }
  const payload = {
    dosyalar: state.dosyalar,
    sheet: state.sheet,
    baslik_index: state.layout === "blocked" ? 0 : state.headerIndex,
    layout: state.layout,
    harita,
    sektor: state.sektor,
    mola_kademeleri: {
      tier1: $("tier1").value, tier2: $("tier2").value, tier3: $("tier3").value, tier4: $("tier4").value,
      esik1: $("esik1").value, esik2: $("esik2").value, esik3: $("esik3").value,
    },
    posta_var: $("postaToggle").checked,
    vardiyalar: state.vardiyalar,
    ozel_durumlar: state.ozel,
    donem_bas: $("donemBas").value.trim(),
    donem_bit: $("donemBit").value.trim(),
  };

  showOverlay("Denetleniyor…");
  try {
    // Ağır işi bir sonraki frame'e bırak ki örtü çizilsin.
    await new Promise((r) => setTimeout(r, 30));
    const data = JSON.parse(glue.denetle(JSON.stringify(payload)));
    if (data.error) throw new Error(data.error);
    state.sonuc = data;
    state.raporYolu = data.rapor_hazir ? data.rapor_yolu : null;
    renderResults(data);
    gotoStep(3);
  } catch (err) {
    alert("Denetim başarısız: " + err.message);
  } finally { hideOverlay(); }
}

/* ============================================================
   ADIM 3 — SONUÇLAR
   ============================================================ */
function renderResults(data) {
  $("kpiPersonel").textContent = data.kpi.personel;
  $("kpiIhlal").textContent = data.kpi.ihlal;
  $("kpiFm").textContent = data.kpi.fazla_mesai;

  // Uyarılar rapor metninin en başında (⚠ ile) toplanır; "Müfettiş Notu"na
  // kadar olan kısım tüm uyarı bloğunu (çok-satırlı dahil) içerir.
  const wb = $("warnBox");
  const bas = (data.rapor_metni || "").split("Müfettiş Notu")[0].trim();
  if (bas.includes("⚠")) { wb.hidden = false; wb.textContent = bas; } else { wb.hidden = true; }

  renderIhlaller(data.ihlaller || []);
  renderUcret(data.ucret_hesaplari || []);
  renderCeza(data.ceza || { satirlar: [], toplam: 0, yil: 2026 });

  // İndirme: rapor baytlarını Pyodide diskinden oku → Blob
  const btn = $("downloadBtn");
  if (data.rapor_hazir && state.raporYolu) {
    btn.style.display = "";
    btn.onclick = (e) => {
      e.preventDefault();
      try {
        const bytes = pyodide.FS.readFile(state.raporYolu);
        const blob = new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url; a.download = "denetim_sonuc_raporu.xlsx";
        document.body.appendChild(a); a.click(); a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 4000);
      } catch (err) { alert("Rapor indirilemedi: " + err.message); }
    };
  } else {
    btn.style.display = "none";
  }
}

let _ihlaller = [];
function renderIhlaller(list) {
  _ihlaller = list;
  const kats = [...new Set(list.map((i) => i.kategori).filter(Boolean))];
  const sel = $("ihlalKat");
  sel.innerHTML = '<option value="">Tüm kategoriler</option>';
  kats.forEach((k) => {
    const o = document.createElement("option");
    o.value = k; o.textContent = KAT_ETIKET[k] || k; sel.appendChild(o);
  });
  drawIhlaller();
}

function drawIhlaller() {
  const q = $("ihlalSearch").value.trim().toLowerCase();
  const kat = $("ihlalKat").value;
  const box = $("ihlalList");
  const rows = _ihlaller.filter((i) =>
    (!kat || i.kategori === kat) &&
    (!q || (i.personel || "").toLowerCase().includes(q) || (i.tip || "").toLowerCase().includes(q)));
  box.innerHTML = "";
  if (rows.length === 0) {
    box.innerHTML = '<div class="empty">Bu filtreye uygun ihlal bulunamadı. 🎉</div>';
    return;
  }
  rows.forEach((i) => {
    const uyari = i.seviye === "uyari";
    const item = document.createElement("div");
    item.className = "ihlal-item" + (uyari ? " lvl-uyari" : "");
    item.innerHTML = `
      <span class="ihlal-dot"></span>
      <div class="ihlal-main">
        <div class="ihlal-tip">${escapeHtml(i.tip)}</div>
        <div class="ihlal-sub">${escapeHtml(i.personel)} · ${escapeHtml(i.tarih)}</div>
      </div>
      <span class="ihlal-chevron">›</span>`;
    item.addEventListener("click", () => openModal(i));
    box.appendChild(item);
  });
}
$("ihlalSearch").addEventListener("input", drawIhlaller);
$("ihlalKat").addEventListener("change", drawIhlaller);

function renderUcret(rows) {
  const headers = ["İşçi İsmi Soyismi", "Yıl / Ay", "1.H", "2.H", "3.H", "4.H", "5.H",
    "Toplam Fazla Mesai", "UBGT Ek Yev.", "HT Ek Yev."];
  const t = $("ucretTable");
  let html = "<thead><tr>" + headers.map((h) => `<th>${h}</th>`).join("") + "</tr></thead><tbody>";
  rows.forEach((it) => {
    const h = it.haftalar || [];
    const hafta = [0, 1, 2, 3, 4].map((k) => (h[k] > 0 ? `${h[k]}s` : "-"));
    const ubgt = (it.ubgt_gun > 0 ? `+${it.ubgt_gun} Gün` : "Yok") + (it.ubgt_saat > 0 ? ` (+${it.ubgt_saat}s)` : "");
    const ht = it.ht_yevmiye > 0 ? `+${it.ht_yevmiye} Gün` : "Yok";
    html += `<tr>
      <td class="strong">${escapeHtml(it.personel)}</td>
      <td class="muted">${escapeHtml(it.yil_ay)}</td>
      ${hafta.map((x) => `<td>${x}</td>`).join("")}
      <td class="accent">${it.aylik_fm} Saat</td>
      <td class="${it.ubgt_gun > 0 ? "purple" : "muted"}">${ubgt}</td>
      <td class="${it.ht_yevmiye > 0 ? "danger" : "muted"}">${ht}</td>
    </tr>`;
  });
  html += "</tbody>";
  t.innerHTML = html;
}

function renderCeza(ceza) {
  const t = $("cezaTable");
  let html = `<thead><tr>
    <th>İhlal Konusu</th><th>İlgili Madde</th><th>İdari Para Cezası (${ceza.yil})</th>
    <th>Adet / Usul</th><th>Tahmini Tutar</th></tr></thead><tbody>`;
  ceza.satirlar.forEach((r) => {
    let adet;
    if (r.adet <= 0) adet = "-";
    else if (r.usul === "isyeri") adet = "1 (İşyeri Başına)";
    else adet = `${r.adet} (İşçi Başına)`;
    const tutar = r.tutar > 0 ? `${trNum(r.tutar)} TL` : "-";
    html += `<tr>
      <td class="strong">${escapeHtml(r.konu)}</td>
      <td class="muted">${escapeHtml(r.madde)}</td>
      <td>${trNum(r.birim_ceza)} TL</td>
      <td class="${r.adet > 0 ? "danger" : "muted"}">${adet}</td>
      <td class="${r.tutar > 0 ? "danger" : "muted"}">${tutar}</td>
    </tr>`;
  });
  html += "</tbody>";
  t.innerHTML = html;
  $("cezaToplam").textContent = trNum(ceza.toplam) + " TL";
}

document.querySelectorAll(".tab").forEach((tab) => {
  tab.addEventListener("click", () => {
    document.querySelectorAll(".tab").forEach((t) => t.classList.remove("is-on"));
    document.querySelectorAll(".tabpane").forEach((p) => p.classList.remove("active"));
    tab.classList.add("is-on");
    $("tab-" + tab.dataset.tab).classList.add("active");
  });
});

function openModal(i) {
  const uyari = i.seviye === "uyari";
  $("mTag").textContent = uyari ? "ONAY DENETİMİ" : "İHLAL";
  $("mTag").className = "modal-tag" + (uyari ? " uyari" : "");
  $("mTitle").textContent = i.tip || "";
  $("mPersonel").textContent = i.personel || "";
  $("mTarih").textContent = i.tarih || "";
  $("mDetay").textContent = i.detay || "—";
  $("mGerekce").textContent = i.gerekce || "—";
  $("detailModal").hidden = false;
}
$("modalClose").addEventListener("click", () => { $("detailModal").hidden = true; });
$("detailModal").addEventListener("click", (e) => { if (e.target === $("detailModal")) $("detailModal").hidden = true; });

$("newAudit").addEventListener("click", () => {
  state.vardiyalar = {}; state.ozel = {}; state.sonuc = null; state.raporYolu = null;
  state.dosyalar = []; state.dosyaAdlari = [];
  $("fileInput").value = ""; $("donemBas").value = ""; $("donemBit").value = "";
  $("postaToggle").checked = false; $("vardiyaBox").hidden = true;
  renderVardiya(); renderOzel();
  gotoStep(1);
});

/* ---------- Başlat ---------- */
initPy();
