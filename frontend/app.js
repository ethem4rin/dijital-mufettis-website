/* ============================================================
   Dijital Müfettiş — Web İstemci Mantığı
   Backend uçları:  /api/upload · /api/columns · /api/analyze · /api/report/{token}
   ============================================================ */
"use strict";

const $ = (id) => document.getElementById(id);
const el = (sel) => document.querySelector(sel);

const state = {
  token: null,
  layout: "tablo",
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

async function api(path, opts) {
  const res = await fetch(path, opts);
  if (!res.ok) {
    let msg = `Hata ${res.status}`;
    try { const j = await res.json(); msg = j.detail || msg; } catch (_) {}
    throw new Error(msg);
  }
  return res.json();
}

function trNum(n) {
  return Number(n).toLocaleString("tr-TR", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

/* ============================================================
   ADIM 1 — YÜKLEME
   ============================================================ */
const dz = $("dropzone");
$("browseBtn").addEventListener("click", (e) => { e.stopPropagation(); $("fileInput").click(); });
dz.addEventListener("click", () => $("fileInput").click());
$("fileInput").addEventListener("change", (e) => { if (e.target.files[0]) uploadFile(e.target.files[0]); });

["dragenter", "dragover"].forEach((ev) =>
  dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.add("drag"); }));
["dragleave", "drop"].forEach((ev) =>
  dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.remove("drag"); }));
dz.addEventListener("drop", (e) => { if (e.dataTransfer.files[0]) uploadFile(e.dataTransfer.files[0]); });

async function uploadFile(file) {
  const st = $("uploadStatus");
  const ext = "." + file.name.split(".").pop().toLowerCase();
  if (![".xlsx", ".xls", ".xlsm", ".ods"].includes(ext)) {
    st.hidden = false; st.className = "upload-status err";
    st.textContent = "Desteklenmeyen dosya türü. Lütfen .xlsx / .xls / .xlsm / .ods yükleyin.";
    return;
  }
  st.hidden = false; st.className = "upload-status load"; st.textContent = "Dosya yükleniyor ve çözümleniyor…";
  showOverlay("Dosya çözümleniyor…");
  try {
    const fd = new FormData();
    fd.append("file", file);
    const data = await api("/api/upload", { method: "POST", body: fd });
    applyUpload(data, file.name);
    st.hidden = true;
    gotoStep(2);
  } catch (err) {
    st.className = "upload-status err"; st.textContent = err.message;
  } finally { hideOverlay(); }
}

function applyUpload(data, fileName) {
  state.token = data.token;
  state.layout = data.layout;
  state.sheets = data.sayfalar || [];
  state.sheet = data.secili_sayfa;
  state.headerIndex = data.baslik_index ?? 0;
  state.columns = data.sutunlar || [];
  state.guess = data.tahmin || {};
  state.flags = { soyad: data.soyad_birlesik_flag, cikis: data.cikis_birlesik_flag };

  // Dosya banner'ı
  $("fbName").textContent = data.dosya_adi || fileName;
  const sayfaNot = state.sheets.length > 1 && state.sheet ? ` · Sayfa: ${state.sheet}` : "";
  if (state.layout === "blocked") {
    $("fbMeta").textContent = "Bloklu PDKS format tespit edildi" + sayfaNot;
  } else {
    $("fbMeta").textContent = `${state.columns.length} sütun tespit edildi` + sayfaNot;
  }

  // Sayfa seçici
  const ss = $("sheetSelect");
  ss.innerHTML = "";
  state.sheets.forEach((s) => {
    const o = document.createElement("option");
    o.value = s; o.textContent = s; if (s === state.sheet) o.selected = true;
    ss.appendChild(o);
  });
  $("sheetField").style.display = state.sheets.length > 1 ? "" : "none";

  // Layout'a göre kartlar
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
  const t = $("previewTable");
  t.innerHTML = "";
  rows.forEach((r, ri) => {
    const tr = document.createElement("tr");
    if (state.layout !== "blocked" && ri === state.headerIndex) tr.className = "header-row";
    r.forEach((c) => {
      const td = document.createElement("td");
      td.textContent = c; tr.appendChild(td);
    });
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
  const cols = state.columns;
  const g = state.guess;
  fillSelect($("map-ad"), cols, g.ad);
  fillSelect($("map-soyad"), [state.flags.soyad, ...cols], g.soyad || state.flags.soyad);
  fillSelect($("map-tarih"), cols, g.tarih);
  fillSelect($("map-giris"), cols, g.giris);
  fillSelect($("map-cikis"), [state.flags.cikis, ...cols], g.cikis || state.flags.cikis);
}

// Sayfa / başlık değişince sütunları yenile
async function refreshColumns() {
  showOverlay("Sütunlar yenileniyor…");
  try {
    const body = JSON.stringify({
      token: state.token, sheet: state.sheet,
      baslik_index: state.layout === "blocked" ? 0 : state.headerIndex,
    });
    const data = await api("/api/columns", { method: "POST", headers: { "Content-Type": "application/json" }, body });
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
  state.headerIndex = null; // sayfa değişince başlığı otomatik yeniden çöz
  refreshColumns().then(() => { if (state.headerIndex == null) state.headerIndex = 0; });
});
$("headerInput").addEventListener("change", (e) => {
  const v = parseInt(e.target.value, 10);
  state.headerIndex = isNaN(v) || v < 0 ? 0 : v;
  refreshColumns();
});

// Sektör segmented
$("sektorSeg").addEventListener("click", (e) => {
  const btn = e.target.closest("button"); if (!btn) return;
  document.querySelectorAll("#sektorSeg button").forEach((b) => b.classList.remove("is-on"));
  btn.classList.add("is-on");
  state.sektor = btn.dataset.val;
  $("sektorHint").textContent = SEKTOR_HINT[state.sektor];
});

// Mola bitişik eşik senkronu (esik1 → esik1b, vs.)
[["esik1", "esik1b"], ["esik2", "esik2b"], ["esik3", "esik3b"]].forEach(([a, b]) => {
  $(a).addEventListener("input", () => { $(b).value = $(a).value; });
});

// Posta toggle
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
    chip.innerHTML = `${ad} <span class="chip-tag">${v.basla}–${v.bitir}</span> <button class="chip-x">✕</button>`;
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
    chip.innerHTML = `${ad} <span class="chip-tag">${durum}</span> <button class="chip-x">✕</button>`;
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

// Navigasyon
$("changeFileBtn").addEventListener("click", () => gotoStep(1));
$("backToUpload").addEventListener("click", () => gotoStep(1));

/* ============================================================
   ADIM 2 → 3 : DENETİMİ ÇALIŞTIR
   ============================================================ */
$("analyzeBtn").addEventListener("click", runAnalysis);

async function runAnalysis() {
  const harita = {};
  if (state.layout !== "blocked") {
    MAP_KEYS.forEach((k) => { harita[k] = $("map-" + k).value; });
    harita.soyad = harita.soyad === state.flags.soyad ? state.flags.soyad : harita.soyad;
    harita.cikis = harita.cikis === state.flags.cikis ? state.flags.cikis : harita.cikis;
  }

  const payload = {
    token: state.token,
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
    const data = await api("/api/analyze", {
      method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(payload),
    });
    state.sonuc = data;
    renderResults(data);
    gotoStep(3);
  } catch (err) {
    alert("Denetim başarısız: " + err.message);
  } finally { hideOverlay(); }
}

/* ============================================================
   ADIM 3 — SONUÇLARI GÖSTER
   ============================================================ */
function renderResults(data) {
  $("kpiPersonel").textContent = data.kpi.personel;
  $("kpiIhlal").textContent = data.kpi.ihlal;
  $("kpiFm").textContent = data.kpi.fazla_mesai;

  // Uyarılar (rapor metninin başındaki ⚠ satırları)
  const wb = $("warnBox");
  const uyari = (data.rapor_metni || "").split("\n").filter((l) => l.trim().startsWith("⚠")).join("\n");
  if (uyari) { wb.hidden = false; wb.textContent = uyari; } else { wb.hidden = true; }

  renderIhlaller(data.ihlaller || []);
  renderUcret(data.ucret_hesaplari || []);
  renderCeza(data.ceza || { satirlar: [], toplam: 0, yil: 2026 });

  $("downloadBtn").href = data.rapor_hazir ? `/api/report/${state.token}` : "#";
  $("downloadBtn").style.display = data.rapor_hazir ? "" : "none";
}

let _ihlaller = [];
function renderIhlaller(list) {
  _ihlaller = list;
  // Kategori filtresini doldur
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

/* Tab geçişi */
document.querySelectorAll(".tab").forEach((tab) => {
  tab.addEventListener("click", () => {
    document.querySelectorAll(".tab").forEach((t) => t.classList.remove("is-on"));
    document.querySelectorAll(".tabpane").forEach((p) => p.classList.remove("active"));
    tab.classList.add("is-on");
    $("tab-" + tab.dataset.tab).classList.add("active");
  });
});

/* Modal */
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
  // Durumu sıfırla
  state.token = null; state.vardiyalar = {}; state.ozel = {}; state.sonuc = null;
  $("fileInput").value = ""; $("donemBas").value = ""; $("donemBit").value = "";
  $("postaToggle").checked = false; $("vardiyaBox").hidden = true;
  renderVardiya(); renderOzel();
  gotoStep(1);
});

function escapeHtml(s) {
  return String(s ?? "").replace(/[&<>"']/g, (c) =>
    ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}
