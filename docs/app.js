// ============================================================================
// CicloRank Web - Main Race Timing Controller
// Full Desktop parity: inline editing, chronological laps, category-grouped
// PDF/Excel reports, and 100% bidirectional .json session compatibility.
// ============================================================================

const STORAGE_KEY = "ciclorank_session_v2";
const LEGACY_STORAGE_KEY = "ciclorank_session_v1";
const THEME_KEY = "ciclorank_theme";

function formatTodayDDMMYYYY() {
  const d = new Date();
  const dd = String(d.getDate()).padStart(2, "0");
  const mm = String(d.getMonth() + 1).padStart(2, "0");
  return `${dd}/${mm}/${d.getFullYear()}`;
}

let datiGara = {
  comitatoProvinciale: "",
  organizzazione: "",
  denominazione: "",
  localita: "",
  dataGara: formatTodayDDMMYYYY(),
  sport: ""
};
let listaCiclisti = [];
let listaPassaggi = []; // { pettorale: number, tempoMs: number }
let tempoTrascorsoMs = 0;
let orarioInizioMs = 0;
let timerId = null;

const $ = id => document.getElementById(id);

const SVG_SUN = `<svg viewBox="0 0 24 24" width="17" height="17" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><circle cx="12" cy="12" r="4" fill="currentColor" stroke="none"/><path d="M12 2v3M12 19v3M4.93 4.93l2.12 2.12M16.95 16.95l2.12 2.12M2 12h3M19 12h3M4.93 19.07l2.12-2.12M16.95 7.05l2.12-2.12"/></svg>`;
const SVG_MOON = `<svg viewBox="0 0 24 24" width="17" height="17" fill="currentColor"><path d="M20.2 14.8A8.2 8.2 0 0 1 9.2 3.8a8.5 8.5 0 1 0 11 11z"/></svg>`;

function formatTime(ms) {
  const s = Math.max(0, Math.floor(ms / 1000));
  const hh = String(Math.floor(s / 3600)).padStart(2, "0");
  const mm = String(Math.floor((s % 3600) / 60)).padStart(2, "0");
  const ss = String(s % 60).padStart(2, "0");
  return `${hh}:${mm}:${ss}`;
}

function escapeHtml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function scaricaBlob(blob, nomeFile) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = nomeFile;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

// ---- Interoperabilità Sessione .json con App Desktop (.NET TimeSpan / PascalCase) ----
function msToDotNetTimeSpan(ms) {
  const safeMs = Math.max(0, Math.round(ms));
  const days = Math.floor(safeMs / 86400000);
  const remDay = safeMs % 86400000;
  const hh = String(Math.floor(remDay / 3600000)).padStart(2, "0");
  const mm = String(Math.floor((remDay % 3600000) / 60000)).padStart(2, "0");
  const ss = String(Math.floor((remDay % 60000) / 1000)).padStart(2, "0");
  const frac = String(remDay % 1000).padStart(3, "0") + "0000";
  return days > 0 ? `${days}.${hh}:${mm}:${ss}.${frac}` : `${hh}:${mm}:${ss}.${frac}`;
}

function parseTimeSpanToMs(val) {
  if (typeof val === "number" && Number.isFinite(val)) return Math.max(0, Math.round(val));
  if (typeof val !== "string") return 0;
  const m = val.trim().match(/^(-)?(?:(\d+)\.)?(\d{1,2}):(\d{2}):(\d{2})(?:\.(\d+))?$/);
  if (!m) return 0;
  const days = parseInt(m[2] || "0", 10);
  const h = parseInt(m[3], 10);
  const min = parseInt(m[4], 10);
  const s = parseInt(m[5], 10);
  const fracMs = m[6] ? Math.round(parseFloat("0." + m[6]) * 1000) : 0;
  const total = (((days * 24 + h) * 60 + min) * 60 + s) * 1000 + fracMs;
  return m[1] ? 0 : total;
}

function serializzaSessioneDesktopCompatibile() {
  return {
    DatiGara: {
      ComitatoProvinciale: datiGara.comitatoProvinciale || "",
      Organizzazione: datiGara.organizzazione || "",
      Denominazione: datiGara.denominazione || "",
      Localita: datiGara.localita || "",
      DataGara: datiGara.dataGara || "",
      Sport: datiGara.sport || ""
    },
    ListaCiclisti: listaCiclisti.map(c => ({
      Pettorale: c.pettorale,
      Nome: c.nome || "",
      Categoria: c.categoria || "N.D.",
      NomeSocieta: c.nomeSocieta || "",
      Ente: c.ente || "",
      NonInElenco: Boolean(c.nonInElenco),
      Passaggi: (c.passaggi || []).map(msToDotNetTimeSpan)
    })),
    ListaPassaggi: listaPassaggi.map(p => ({
      Pettorale: p.pettorale,
      Tempo: msToDotNetTimeSpan(p.tempoMs)
    })),
    TempoTrascorsoSecondi: tempoTrascorsoMs / 1000
  };
}

function caricaSessioneDaOggetto(raw) {
  if (!raw || typeof raw !== "object") throw new Error("JSON non valido");

  const dg = raw.DatiGara || raw.datiGara || {};
  datiGara = {
    comitatoProvinciale: dg.ComitatoProvinciale ?? dg.comitatoProvinciale ?? "",
    organizzazione: dg.Organizzazione ?? dg.organizzazione ?? "",
    denominazione: dg.Denominazione ?? dg.denominazione ?? "",
    localita: dg.Localita ?? dg.localita ?? "",
    dataGara: dg.DataGara ?? dg.dataGara ?? formatTodayDDMMYYYY(),
    sport: dg.Sport ?? dg.sport ?? ""
  };

  const rawCiclisti = raw.ListaCiclisti || raw.listaCiclisti || [];
  listaCiclisti = rawCiclisti.map(c => ({
    pettorale: parseInt(c.Pettorale ?? c.pettorale, 10) || 0,
    nome: String(c.Nome ?? c.nome ?? ""),
    categoria: String(c.Categoria ?? c.categoria ?? "N.D.") || "N.D.",
    nomeSocieta: String(c.NomeSocieta ?? c.nomeSocieta ?? ""),
    ente: String(c.Ente ?? c.ente ?? ""),
    nonInElenco: Boolean(c.NonInElenco ?? c.nonInElenco),
    passaggi: (c.Passaggi || c.passaggi || []).map(parseTimeSpanToMs)
  })).filter(c => c.pettorale > 0);

  const rawPassaggi = raw.ListaPassaggi || raw.listaPassaggi || [];
  listaPassaggi = rawPassaggi.map(p => ({
    pettorale: parseInt(p.Pettorale ?? p.pettorale, 10) || 0,
    tempoMs: p.Tempo !== undefined ? parseTimeSpanToMs(p.Tempo) : (Number(p.tempoMs) || 0)
  })).filter(p => p.pettorale > 0);

  if (typeof raw.TempoTrascorsoSecondi === "number") {
    tempoTrascorsoMs = Math.max(0, Math.round(raw.TempoTrascorsoSecondi * 1000));
  } else if (typeof raw.tempoTrascorsoMs === "number") {
    tempoTrascorsoMs = Math.max(0, Math.round(raw.tempoTrascorsoMs));
  } else {
    tempoTrascorsoMs = 0;
  }

  clearInterval(timerId);
  timerId = null;
  $("lblCronometro").textContent = formatTime(tempoTrascorsoMs);
  $("btnAzzeraTimer").classList.toggle("hidden", tempoTrascorsoMs <= 0);
}

function salvaTemp() {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(serializzaSessioneDesktopCompatibile()));
  } catch { }
}

function eliminaTemp() {
  try {
    localStorage.removeItem(STORAGE_KEY);
    localStorage.removeItem(LEGACY_STORAGE_KEY);
  } catch { }
}

function mappaCiclisti() {
  const m = new Map();
  for (const c of listaCiclisti) m.set(c.pettorale, c);
  return m;
}

// ---- Core Aggiornamento UI ----
function ricalcolaEAggiorna() {
  const map = mappaCiclisti();
  for (const c of listaCiclisti) c.passaggi = [];

  for (const p of listaPassaggi) {
    let c = map.get(p.pettorale);
    if (!c) {
      c = {
        pettorale: p.pettorale,
        nome: t("SconosciutoNome"),
        categoria: "N.D.",
        nomeSocieta: "",
        ente: "",
        nonInElenco: true,
        passaggi: []
      };
      listaCiclisti.push(c);
      map.set(p.pettorale, c);
    }
    c.passaggi.push(p.tempoMs);
  }

  aggiornaCardRapida(1, $("txtUltimo"), $("lblAnteprimaUltimo"), map);
  aggiornaCardRapida(2, $("txtPenultimo"), $("lblAnteprimaPenultimo"), map);
  aggiornaCardRapida(3, $("txtTerzultimo"), $("lblAnteprimaTerzultimo"), map);
  aggiornaGrigliaCronometraggio(map);
  aggiornaClassifiche();
}

function isValoreSignificativo(val) {
  if (!val || !String(val).trim()) return false;
  const s = String(val).trim();
  return !["-", "—", "–", "n/d", "n.d.", "n/a", "nessuna", "nessuno"].includes(s.toLowerCase());
}

function aggiornaCardRapida(posDaFondo, inp, lbl, map) {
  const p = listaPassaggi.length >= posDaFondo ? listaPassaggi[listaPassaggi.length - posDaFondo] : null;
  if (!p) {
    inp.value = "";
    inp.classList.remove("unknown");
    lbl.textContent = "";
    return;
  }
  inp.value = String(p.pettorale);
  const c = map.get(p.pettorale);
  if (c && !c.nonInElenco) {
    inp.classList.remove("unknown");
    lbl.className = "preview-label ok";
    const hasCat = isValoreSignificativo(c.categoria);
    lbl.textContent = hasCat
      ? `${c.nome.toUpperCase()} (${c.categoria.toUpperCase()})`
      : c.nome.toUpperCase();
  } else {
    inp.classList.add("unknown");
    lbl.className = "preview-label warn";
    lbl.textContent = t("SconosciutoNome");
  }
}

function ripristinaCardRapida(posDaFondo) {
  const map = mappaCiclisti();
  if (posDaFondo === 1) aggiornaCardRapida(1, $("txtUltimo"), $("lblAnteprimaUltimo"), map);
  else if (posDaFondo === 2) aggiornaCardRapida(2, $("txtPenultimo"), $("lblAnteprimaPenultimo"), map);
  else if (posDaFondo === 3) aggiornaCardRapida(3, $("txtTerzultimo"), $("lblAnteprimaTerzultimo"), map);
}

function aggiornaGrigliaCronometraggio(map) {
  const wrap = $("wrapCronometraggio");
  const savedScrollLeft = wrap.scrollLeft;
  const savedScrollTop = wrap.scrollTop;

  const conteggi = new Map();
  const perGiro = [];
  for (const p of listaPassaggi) {
    const c = map.get(p.pettorale);
    if (!c) continue;
    const g = conteggi.get(p.pettorale) || 0;
    while (perGiro.length <= g) perGiro.push([]);
    perGiro[g].push({ p, c });
    conteggi.set(p.pettorale, g + 1);
  }

  const numCols = Math.max(8, perGiro.length);
  while (perGiro.length < numCols) perGiro.push([]);

  // Ordinamento cronologico in ogni colonna giro (come App Desktop)
  for (let g = 0; g < numCols; g++) {
    perGiro[g].sort((a, b) => a.p.tempoMs - b.p.tempoMs);
  }

  $("theadCronometraggio").innerHTML =
    "<tr>" + Array.from({ length: numCols }, (_, i) => `<th>${escapeHtml(formatGiroHeader(i + 1))}</th>`).join("") + "</tr>";

  const maxRows = Math.max(0, ...perGiro.map(l => l.length));
  const tbody = $("tbodyCronometraggio");
  tbody.innerHTML = "";

  for (let r = 0; r < maxRows; r++) {
    const tr = document.createElement("tr");
    for (let g = 0; g < numCols; g++) {
      const td = document.createElement("td");
      const item = perGiro[g][r];
      if (item) {
        const displayText = `n.${item.p.pettorale} (${formatTime(item.p.tempoMs)})`;
        td.textContent = displayText;
        td.classList.add("editable");
        if (item.c.nonInElenco) td.classList.add("unknown");
        td.onclick = () => avviaModificaInlineCella(td, item.p, displayText);
      }
      tr.appendChild(td);
    }
    tbody.appendChild(tr);
  }

  wrap.scrollLeft = savedScrollLeft;
  wrap.scrollTop = savedScrollTop;
}

function avviaModificaInlineCella(td, passaggio, displayText) {
  if (td.classList.contains("editing")) return;
  td.classList.add("editing");
  td.textContent = "";

  const input = document.createElement("input");
  input.type = "text";
  input.inputMode = "numeric";
  input.className = "inline-edit-input";
  input.value = String(passaggio.pettorale);
  td.appendChild(input);
  input.focus();
  input.select();

  let done = false;
  const finish = commit => {
    if (done) return;
    done = true;
    td.classList.remove("editing");
    if (commit) {
      const trimmed = input.value.trim();
      const n = /^\d+$/.test(trimmed) ? parseInt(trimmed, 10) : 0;
      if (n > 0 && n !== passaggio.pettorale) {
        passaggio.pettorale = n;
        ricalcolaEAggiorna();
        salvaTemp();
        return;
      }
    }
    td.textContent = displayText;
  };

  input.onkeydown = e => {
    if (e.key === "Enter") { e.preventDefault(); finish(true); }
    else if (e.key === "Escape") { e.preventDefault(); finish(false); }
  };
  input.onblur = () => finish(true);
}

function popolaCategorie() {
  const sel = $("cmbFiltroCategoria");
  const prec = sel.value;
  const seen = new Map();
  for (const c of listaCiclisti) {
    const cat = (c.categoria || "").trim();
    if (cat && !seen.has(cat.toLowerCase())) seen.set(cat.toLowerCase(), cat);
  }
  const cats = [...seen.values()].sort((a, b) => a.localeCompare(b, undefined, { sensitivity: "base" }));

  sel.innerHTML =
    `<option value="">${escapeHtml(t("FiltroTutte"))}</option>` +
    cats.map(c => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");

  const match = cats.find(c => c.toLowerCase() === prec.toLowerCase());
  sel.value = match || "";
}

function aggiornaClassifiche() {
  const filtro = $("cmbFiltroCategoria").value;
  let attivi = listaCiclisti.filter(c => c.passaggi.length > 0);
  if (filtro) {
    const fLow = filtro.toLowerCase();
    attivi = attivi.filter(c => (c.categoria || "").toLowerCase() === fLow);
  }
  attivi.sort((a, b) => b.passaggi.length - a.passaggi.length || a.passaggi[a.passaggi.length - 1] - b.passaggi[b.passaggi.length - 1]);

  $("tbodyClassifiche").innerHTML = attivi.map((c, i) => `
    <tr class="${c.nonInElenco ? "unknown-row" : ""}">
      <td>${i + 1}°</td>
      <td>${c.pettorale}</td>
      <td>${escapeHtml(c.nonInElenco ? t("SconosciutoNome") : c.nome)}</td>
      <td>${escapeHtml(c.categoria)}</td>
      <td>${c.passaggi.length}</td>
      <td>${formatTime(c.passaggi[c.passaggi.length - 1])}</td>
    </tr>`).join("");
}

function aggiornaAnteprimaInput() {
  const inp = $("txtInserisciNumero");
  const lbl = $("lblNomeAnteprima");
  const raw = inp.value.trim();
  const n = /^\d+$/.test(raw) ? parseInt(raw, 10) : 0;

  if (n > 0) {
    const c = mappaCiclisti().get(n);
    if (c && !c.nonInElenco) {
      inp.classList.remove("unknown-text");
      lbl.className = "preview-label ok";
      lbl.textContent = `${c.nome} (${c.categoria})`;
    } else {
      inp.classList.add("unknown-text");
      lbl.className = "preview-label warn";
      lbl.textContent = t("LblSconosciutoAnteprima");
    }
  } else {
    inp.classList.remove("unknown-text");
    lbl.textContent = "";
  }
}

// ---- Export PDF / Stampa Ufficiale A4 (parità totale con ExportHelper.cs) ----
function generaHtmlReportUfficiale() {
  const classificaAssoluta = listaCiclisti
    .filter(c => c.passaggi.length > 0)
    .sort((a, b) => b.passaggi.length - a.passaggi.length || a.passaggi[a.passaggi.length - 1] - b.passaggi[b.passaggi.length - 1]);

  const posizioniAssolute = new Map();
  classificaAssoluta.forEach((c, i) => posizioniAssolute.set(c, i + 1));

  const hasCat = classificaAssoluta.some(c => isValoreSignificativo(c.categoria));
  const hasSoc = classificaAssoluta.some(c => isValoreSignificativo(c.nomeSocieta));
  const hasEnte = classificaAssoluta.some(c => !c.nonInElenco && isValoreSignificativo(c.ente));

  const titoloDinamico = escapeHtml(costruisciTitoloClassificaSport(datiGara.sport));
  const unknownRider = escapeHtml(t("SconosciutoNome"));
  const colLap = escapeHtml(t("RptColLap"));

  const buildTableHead = showCat => `
    <table class="results"><thead><tr>
      ${showCat
        ? `<th style="width:6%;" class="num">${escapeHtml(t("RptColAss"))}</th><th style="width:6%;" class="num">${escapeHtml(t("RptColPos"))}</th>`
        : `<th style="width:7%;" class="num">${escapeHtml(t("RptColPos"))}</th>`}
      <th style="width:7%;" class="num">${escapeHtml(t("RptColDor"))}</th>
      <th>${escapeHtml(t("RptColName"))}</th>
      ${showCat ? `<th style="width:10%;">${escapeHtml(t("RptColCat"))}</th>` : ""}
      ${hasSoc ? `<th style="width:26%;">${escapeHtml(t("RptColTeam"))}</th>` : ""}
      ${hasEnte ? `<th style="width:9%;">${escapeHtml(t("RptColEnte"))}</th>` : ""}
      <th style="width:16%;">${escapeHtml(t("RptColTime"))}</th>
    </tr></thead><tbody>`;

  const buildRow = (c, posAss, posCat, showCat) => `
    <tr>
      ${showCat
        ? `<td class="num">${posAss}</td><td class="num"><strong>${posCat}</strong></td>`
        : `<td class="num"><strong>${posAss}</strong></td>`}
      <td class="num">${c.pettorale}</td>
      <td>${c.nonInElenco ? unknownRider : escapeHtml(c.nome)}</td>
      ${showCat ? `<td>${escapeHtml(c.categoria)}</td>` : ""}
      ${hasSoc ? `<td>${escapeHtml(c.nomeSocieta || "")}</td>` : ""}
      ${hasEnte ? `<td>${c.nonInElenco ? "" : escapeHtml(c.ente || "")}</td>` : ""}
      <td>${formatTime(c.passaggi[c.passaggi.length - 1])} &nbsp;(${c.passaggi.length}° ${colLap})</td>
    </tr>`;

  const metaRighe = [];
  if (datiGara.organizzazione.trim()) {
    metaRighe.push(`${escapeHtml(t("RptOrg"))} <strong>${escapeHtml(datiGara.organizzazione.trim())}</strong>`);
  }
  if (datiGara.denominazione.trim()) {
    metaRighe.push(`${escapeHtml(t("RptDenom"))} <strong>${escapeHtml(datiGara.denominazione.trim())}</strong>`);
  }
  const locData = [];
  if (datiGara.localita.trim()) locData.push(`${escapeHtml(t("RptLoc"))} <strong>${escapeHtml(datiGara.localita.trim())}</strong>`);
  if (datiGara.dataGara.trim()) locData.push(`${escapeHtml(t("RptDate"))} <strong>${escapeHtml(datiGara.dataGara.trim())}</strong>`);
  if (locData.length) metaRighe.push(locData.join(" &nbsp;&nbsp;&nbsp; "));

  let bodyTables = "";
  if (hasCat) {
    bodyTables += `<div class="main-title">${escapeHtml(t("RptMainTitle"))}</div>`;
    const gruppi = new Map();
    for (const c of classificaAssoluta) {
      const k = c.categoria || "N.D.";
      if (!gruppi.has(k)) gruppi.set(k, []);
      gruppi.get(k).push(c);
    }
    const cats = [...gruppi.keys()].sort((a, b) => a.localeCompare(b));
    for (const cat of cats) {
      bodyTables += `<div class="cat-header">${escapeHtml(t("RptCategory"))} &nbsp; ${escapeHtml(cat)}</div>`;
      bodyTables += buildTableHead(true);
      gruppi.get(cat).forEach((c, idx) => {
        bodyTables += buildRow(c, posizioniAssolute.get(c), idx + 1, true);
      });
      bodyTables += `</tbody></table>`;
    }
  } else {
    bodyTables += buildTableHead(false);
    classificaAssoluta.forEach((c, idx) => {
      bodyTables += buildRow(c, idx + 1, idx + 1, false);
    });
    bodyTables += `</tbody></table>`;
  }

  return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${titoloDinamico}</title>
  <style>
    @page { size: A4 portrait; margin: 12mm 14mm 12mm 14mm; }
    body { font-family: 'Segoe UI', 'Microsoft YaHei', 'Yu Gothic', 'Meiryo', Arial, sans-serif; font-size: 11px; color: #111; margin: 0; padding: 0; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    .header-box { border-bottom: 1.5px solid #222; padding-bottom: 8px; margin-bottom: 10px; }
    .header-title { font-size: 16px; font-weight: bold; letter-spacing: 0.2px; }
    .header-sub { font-size: 12px; font-weight: bold; margin-top: 2px; color: #333; }
    .header-meta { margin-top: 6px; font-size: 11px; line-height: 1.45; }
    .main-title { text-align: center; font-size: 15px; font-weight: bold; margin: 12px 0 8px 0; border-bottom: 1px solid #333; padding-bottom: 4px; }
    .cat-header { font-size: 12px; font-weight: bold; margin-top: 12px; margin-bottom: 4px; border-bottom: 1px solid #888; padding-bottom: 2px; page-break-after: avoid; break-after: avoid; }
    table.results { width: 100%; border-collapse: collapse; margin-bottom: 10px; font-size: 10px; }
    table.results th { text-align: left; font-weight: bold; border-bottom: 1.5px solid #333; padding: 4px 3px; white-space: nowrap; }
    table.results td { padding: 3px 3px; border-bottom: 0.5px solid #e5e5e5; vertical-align: middle; }
    table.results tr { page-break-inside: avoid; break-inside: avoid; }
    .num { text-align: center; }
  </style></head><body>
    <div class="header-box">
      <div class="header-title">${titoloDinamico}</div>
      ${datiGara.comitatoProvinciale.trim() ? `<div class="header-sub">${escapeHtml(t("RptCommittee"))} ${escapeHtml(datiGara.comitatoProvinciale.trim())}</div>` : ""}
      ${metaRighe.length ? `<div class="header-meta">${metaRighe.join("<br/>")}</div>` : ""}
    </div>
    ${bodyTables}
  </body></html>`;
}

function esportaPdfStampa() {
  if (!listaCiclisti.some(c => c.passaggi.length > 0)) {
    return alert(t("MsgNessunDatoExport"));
  }

  const html = generaHtmlReportUfficiale();
  const win = window.open("", "_blank");
  if (win) {
    win.document.open();
    win.document.write(html);
    win.document.close();
    win.focus();
    setTimeout(() => win.print(), 200);
  } else {
    // Fallback popup-safe con iframe nascosto
    const iframe = document.createElement("iframe");
    iframe.style.position = "fixed";
    iframe.style.right = "0";
    iframe.style.bottom = "0";
    iframe.style.width = "0";
    iframe.style.height = "0";
    iframe.style.border = "0";
    document.body.appendChild(iframe);
    const doc = iframe.contentWindow.document;
    doc.open();
    doc.write(html);
    doc.close();
    setTimeout(() => {
      iframe.contentWindow.focus();
      iframe.contentWindow.print();
      setTimeout(() => iframe.remove(), 2000);
    }, 200);
  }
}

// ---- Lingua & Tema ----
function applicaLingua() {
  document.title = t("FormTitle");
  document.documentElement.lang = linguaCorrente;
  document.querySelectorAll("[data-i18n]").forEach(el => {
    el.textContent = t(el.dataset.i18n);
  });
  document.querySelectorAll("[data-i18n-html]").forEach(el => {
    el.innerHTML = t(el.dataset.i18nHtml);
  });

  $("txtUltimo").title = t("GrpUltimo");
  $("txtPenultimo").title = t("GrpPenultimo");
  $("txtTerzultimo").title = t("GrpTerzultimo");
  $("btnEsportaSessione").title = t("TipEsportaSessione");
  $("btnImportaSessione").title = t("TipImportaSessione");
  $("btnKoFi").title = t("TipSupporta");
  aggiornaTooltipTema();

  popolaCategorie();
  aggiornaAnteprimaInput();
  ricalcolaEAggiorna();
}

function aggiornaTooltipTema() {
  const isDark = document.documentElement.dataset.theme === "dark";
  $("btnToggleTema").innerHTML = isDark ? SVG_SUN : SVG_MOON;
  $("btnToggleTema").title = isDark ? t("TipTemaChiaro") : t("TipTemaScuro");
}

function applicaTema(dark) {
  document.documentElement.dataset.theme = dark ? "dark" : "light";
  localStorage.setItem(THEME_KEY, dark ? "dark" : "light");
  aggiornaTooltipTema();
}

// ---- Event Listeners ----
$("btnStart").onclick = () => {
  if (timerId) return;
  orarioInizioMs = Date.now() - tempoTrascorsoMs;
  timerId = setInterval(() => {
    tempoTrascorsoMs = Date.now() - orarioInizioMs;
    const txt = formatTime(tempoTrascorsoMs);
    if ($("lblCronometro").textContent !== txt) $("lblCronometro").textContent = txt;
  }, 200);
  $("btnAzzeraTimer").classList.add("hidden");
};

$("btnPausa").onclick = () => {
  if (!timerId) return;
  clearInterval(timerId);
  timerId = null;
  $("btnAzzeraTimer").classList.remove("hidden");
  salvaTemp();
};

$("btnAzzeraTimer").onclick = () => {
  if (!confirm(t("MsgConfermaAzzeraTimer"))) return;
  clearInterval(timerId);
  timerId = null;
  tempoTrascorsoMs = 0;
  $("lblCronometro").textContent = "00:00:00";
  $("btnAzzeraTimer").classList.add("hidden");
  salvaTemp();
};

$("txtInserisciNumero").oninput = aggiornaAnteprimaInput;
$("txtInserisciNumero").onkeydown = e => {
  if (e.key !== "Enter") return;
  e.preventDefault();
  const raw = e.target.value.trim();
  const n = /^\d+$/.test(raw) ? parseInt(raw, 10) : 0;
  if (n > 0) {
    listaPassaggi.push({ pettorale: n, tempoMs: tempoTrascorsoMs });
    e.target.value = "";
    aggiornaAnteprimaInput();
    ricalcolaEAggiorna();
    salvaTemp();
  }
};

[["txtUltimo", 1], ["txtPenultimo", 2], ["txtTerzultimo", 3]].forEach(([id, pos]) => {
  const inp = $(id);
  inp.onkeydown = e => {
    if (e.key === "Enter") {
      e.preventDefault();
      const raw = inp.value.trim();
      const n = /^\d+$/.test(raw) ? parseInt(raw, 10) : 0;
      if (listaPassaggi.length >= pos && n > 0) {
        listaPassaggi[listaPassaggi.length - pos].pettorale = n;
        ricalcolaEAggiorna();
        salvaTemp();
      } else {
        ripristinaCardRapida(pos);
      }
      inp.blur();
    } else if (e.key === "Escape") {
      e.preventDefault();
      ripristinaCardRapida(pos);
      inp.blur();
    }
  };
  inp.onblur = () => ripristinaCardRapida(pos);
});

$("btnCaricaDati").onclick = () => $("fileAnagrafica").click();
$("fileAnagrafica").onchange = async e => {
  const file = e.target.files[0];
  if (!file) return;
  try {
    const { ciclisti: atletiCaricati, duplicati } = await CicloExcel.importaFileAtleti(file);
    if (!atletiCaricati.length) {
      alert(t("MsgNessunAtleta"));
      return;
    }

    const map = mappaCiclisti();
    for (const nuovo of atletiCaricati) {
      if (map.has(nuovo.pettorale)) {
        const es = map.get(nuovo.pettorale);
        es.nome = nuovo.nome;
        es.categoria = nuovo.categoria;
        es.nomeSocieta = nuovo.nomeSocieta;
        es.ente = nuovo.ente;
        es.nonInElenco = false;
      } else {
        listaCiclisti.push(nuovo);
        map.set(nuovo.pettorale, nuovo);
      }
    }

    popolaCategorie();
    ricalcolaEAggiorna();
    salvaTemp();

    const numCategorie = Math.max(0, $("cmbFiltroCategoria").options.length - 1);
    let msg = tFormat("MsgImportAnagraficaOk", atletiCaricati.length, numCategorie);
    if (duplicati.length > 0) {
      msg += tFormat("MsgDuplicatiIgnorati", duplicati.join(", "));
    }
    alert(msg);
  } catch (err) {
    alert(tFormat("MsgErroreAnagrafica", err.message));
  } finally {
    e.target.value = "";
  }
};

$("btnAzzeraDati").onclick = () => {
  if (!confirm(t("MsgConfermaAzzeraDati"))) return;
  clearInterval(timerId);
  timerId = null;
  tempoTrascorsoMs = 0;
  $("lblCronometro").textContent = "00:00:00";
  $("btnAzzeraTimer").classList.add("hidden");

  listaPassaggi = [];
  listaCiclisti = listaCiclisti.filter(c => !c.nonInElenco);
  for (const c of listaCiclisti) c.passaggi = [];

  $("txtInserisciNumero").value = "";
  $("lblNomeAnteprima").textContent = "";

  popolaCategorie();
  ricalcolaEAggiorna();
  eliminaTemp();
};

$("btnDatiGara").onclick = () => {
  $("inpComitato").value = datiGara.comitatoProvinciale;
  $("inpOrg").value = datiGara.organizzazione;
  $("inpDenom").value = datiGara.denominazione;
  $("inpLoc").value = datiGara.localita;
  $("inpData").value = datiGara.dataGara;
  $("inpSport").value = datiGara.sport;
  $("dlgDatiGara").showModal();
};

$("dlgDatiGara").onclose = () => {
  if ($("dlgDatiGara").returnValue !== "ok") return;
  datiGara = {
    comitatoProvinciale: $("inpComitato").value.trim(),
    organizzazione: $("inpOrg").value.trim(),
    denominazione: $("inpDenom").value.trim(),
    localita: $("inpLoc").value.trim(),
    dataGara: $("inpData").value.trim(),
    sport: $("inpSport").value.trim()
  };
  salvaTemp();
  alert(t("MsgDatiSalvati"));
};

$("btnEsportaSessione").onclick = () => {
  try {
    const now = new Date();
    const stamp = `${now.getFullYear()}${String(now.getMonth() + 1).padStart(2, "0")}${String(now.getDate()).padStart(2, "0")}_${String(now.getHours()).padStart(2, "0")}${String(now.getMinutes()).padStart(2, "0")}`;
    const filename = `${t("SessionBaseFileName")}_${stamp}.json`;
    const json = JSON.stringify(serializzaSessioneDesktopCompatibile(), null, 2);
    scaricaBlob(new Blob([json], { type: "application/json;charset=utf-8" }), filename);
  } catch (err) {
    alert(t("MsgErroreEsportaSessione") + err.message);
  }
};

$("btnImportaSessione").onclick = () => $("fileSessione").click();
$("fileSessione").onchange = async e => {
  const file = e.target.files[0];
  if (!file) return;
  try {
    const parsed = JSON.parse(await file.text());
    caricaSessioneDaOggetto(parsed);
    popolaCategorie();
    ricalcolaEAggiorna();
    salvaTemp();
    alert(t("MsgSessioneCaricata"));
  } catch (err) {
    alert(t("MsgErroreImportaSessione") + err.message);
  } finally {
    e.target.value = "";
  }
};

$("btnEsportaExcel").onclick = () => {
  if (!listaCiclisti.some(c => c.passaggi.length > 0)) {
    return alert(t("MsgNessunDatoExport"));
  }
  try {
    const blob = CicloExcel.generaXlsxBlob(listaCiclisti, datiGara, formatTime);
    scaricaBlob(blob, `${t("ExportBaseFileName")}.xlsx`);
  } catch (err) {
    alert(t("MsgErroreExcel") + err.message);
  }
};

$("btnEsportaPdf").onclick = esportaPdfStampa;
$("cmbFiltroCategoria").onchange = aggiornaClassifiche;

$("cmbLingua").innerHTML = LingueDisponibili.map(l => `<option value="${l.code}">${l.name}</option>`).join("");
$("cmbLingua").value = linguaCorrente;
$("cmbLingua").onchange = e => {
  linguaCorrente = e.target.value;
  localStorage.setItem("ciclorank_lang", linguaCorrente);
  applicaLingua();
};

applicaTema(localStorage.getItem(THEME_KEY) === "dark");
$("btnToggleTema").onclick = () => applicaTema(document.documentElement.dataset.theme !== "dark");

// Ripristino sessione automatica (supporta anche la vecchia chiave v1)
const salvata = localStorage.getItem(STORAGE_KEY) || localStorage.getItem(LEGACY_STORAGE_KEY);
if (salvata) {
  if (confirm(t("MsgRipristino"))) {
    try {
      caricaSessioneDaOggetto(JSON.parse(salvata));
      salvaTemp();
    } catch {
      eliminaTemp();
    }
  } else {
    eliminaTemp();
  }
}

applicaLingua();

// Service Worker PWA Offline
if ("serviceWorker" in navigator) {
  navigator.serviceWorker.register("./sw.js").catch(() => { });
}
