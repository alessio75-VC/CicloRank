const STORAGE_KEY = "ciclorank_session_v1";
const THEME_KEY = "ciclorank_theme";

let datiGara = { comitatoProvinciale: "", organizzazione: "", denominazione: "", localita: "", dataGara: new Date().toLocaleDateString("it-IT"), sport: "" };
let listaCiclisti = [];
let listaPassaggi = []; // { pettorale, tempoMs }
let tempoTrascorsoMs = 0;
let orarioInizioMs = 0;
let timerId = null;

const $ = id => document.getElementById(id);

function formatTime(ms) {
  const s = Math.max(0, Math.floor(ms / 1000));
  const hh = String(Math.floor(s / 3600)).padStart(2, "0");
  const mm = String(Math.floor((s % 3600) / 60)).padStart(2, "0");
  const ss = String(s % 60).padStart(2, "0");
  return `${hh}:${mm}:${ss}`;
}

function scaricaFile(contenuto, nomeFile, mime) {
  const blob = new Blob([contenuto], { type: mime });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = nomeFile;
  a.click();
  URL.revokeObjectURL(a.href);
}

function salvaTemp() {
  localStorage.setItem(STORAGE_KEY, JSON.stringify({ datiGara, listaCiclisti, listaPassaggi, tempoTrascorsoMs }));
}

function mappaCiclisti() {
  const m = new Map();
  listaCiclisti.forEach(c => m.set(c.pettorale, c));
  return m;
}

function ricalcolaEAggiorna() {
  const map = mappaCiclisti();
  listaCiclisti.forEach(c => (c.passaggi = []));

  for (const p of listaPassaggi) {
    let c = map.get(p.pettorale);
    if (!c) {
      c = { pettorale: p.pettorale, nome: t("SconosciutoNome"), categoria: "N.D.", nomeSocieta: "", ente: "", nonInElenco: true, passaggi: [] };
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

function aggiornaCardRapida(posDaFondo, inp, lbl, map) {
  const p = listaPassaggi.length >= posDaFondo ? listaPassaggi[listaPassaggi.length - posDaFondo] : null;
  if (!p) {
    inp.value = "";
    inp.classList.remove("unknown");
    lbl.textContent = "";
    return;
  }
  inp.value = p.pettorale;
  const c = map.get(p.pettorale);
  if (c && !c.nonInElenco) {
    inp.classList.remove("unknown");
    lbl.className = "preview-label ok";
    lbl.textContent = `${c.nome.toUpperCase()} (${c.categoria})`;
  } else {
    inp.classList.add("unknown");
    lbl.className = "preview-label warn";
    lbl.textContent = t("SconosciutoNome");
  }
}

function aggiornaGrigliaCronometraggio(map) {
  const conteggi = new Map();
  const perGiro = [];
  for (const p of listaPassaggi) {
    const g = conteggi.get(p.pettorale) || 0;
    while (perGiro.length <= g) perGiro.push([]);
    perGiro[g].push({ p, c: map.get(p.pettorale) });
    conteggi.set(p.pettorale, g + 1);
  }
  const numCols = Math.max(8, perGiro.length);
  $("theadCronometraggio").innerHTML = "<tr>" + Array.from({ length: numCols }, (_, i) => `<th>${formatGiroHeader(i + 1)}</th>`).join("") + "</tr>";

  const maxRows = Math.max(0, ...perGiro.map(l => l.length));
  const tbody = $("tbodyCronometraggio");
  tbody.innerHTML = "";
  for (let r = 0; r < maxRows; r++) {
    const tr = document.createElement("tr");
    for (let g = 0; g < numCols; g++) {
      const td = document.createElement("td");
      const item = perGiro[g] && perGiro[g][r];
      if (item) {
        td.textContent = `n.${item.p.pettorale} (${formatTime(item.p.tempoMs)})`;
        td.classList.add("editable");
        if (item.c?.nonInElenco) td.classList.add("unknown");
        td.onclick = () => {
          const val = prompt("Modifica pettorale:", item.p.pettorale);
          const n = parseInt(val, 10);
          if (n > 0) { item.p.pettorale = n; ricalcolaEAggiorna(); salvaTemp(); }
        };
      }
      tr.appendChild(td);
    }
    tbody.appendChild(tr);
  }
}

function popolaCategorie() {
  const sel = $("cmbFiltroCategoria");
  const prec = sel.value;
  const cats = [...new Set(listaCiclisti.map(c => c.categoria).filter(Boolean))].sort();
  sel.innerHTML = `<option value="">${t("FiltroTutte")}</option>` + cats.map(c => `<option value="${c}">${c}</option>`).join("");
  if (cats.includes(prec)) sel.value = prec;
}

function aggiornaClassifiche() {
  const filtro = $("cmbFiltroCategoria").value;
  let attivi = listaCiclisti.filter(c => c.passaggi.length > 0);
  if (filtro) attivi = attivi.filter(c => c.categoria === filtro);
  attivi.sort((a, b) => b.passaggi.length - a.passaggi.length || a.passaggi.at(-1) - b.passaggi.at(-1));

  $("tbodyClassifiche").innerHTML = attivi.map((c, i) => `
    <tr>
      <td>${i + 1}°</td>
      <td>${c.pettorale}</td>
      <td class="${c.nonInElenco ? "unknown" : ""}">${c.nonInElenco ? t("SconosciutoNome") : c.nome}</td>
      <td>${c.categoria}</td>
      <td>${c.passaggi.length}</td>
      <td>${formatTime(c.passaggi.at(-1))}</td>
    </tr>`).join("");
}

function applicaLingua() {
  document.querySelectorAll("[data-i18n]").forEach(el => (el.innerHTML = t(el.dataset.i18n)));
  popolaCategorie();
  ricalcolaEAggiorna();
}

function esportaPdfStampa() {
  const attivi = listaCiclisti.filter(c => c.passaggi.length > 0)
    .sort((a, b) => b.passaggi.length - a.passaggi.length || a.passaggi.at(-1) - b.passaggi.at(-1));
  if (!attivi.length) return alert(t("MsgNessunDatoExport"));

  const rows = attivi.map((c, i) => `
    <tr>
      <td>${i + 1}</td><td>${c.pettorale}</td>
      <td>${c.nonInElenco ? t("SconosciutoNome") : c.nome}</td>
      <td>${c.categoria}</td><td>${c.nomeSocieta}</td><td>${c.ente}</td>
      <td>${formatTime(c.passaggi.at(-1))} (${c.passaggi.length}° ${t("RptColLap")})</td>
    </tr>`).join("");

  const win = window.open("", "_blank");
  win.document.write(`<!DOCTYPE html><html><head><meta charset="utf-8"><title>${t("RptClassificationPrefix")} ${datiGara.sport}</title>
    <style>
      @page { size: A4 portrait; margin: 12mm; }
      body { font-family: "Segoe UI", Arial, sans-serif; font-size: 11px; color: #111; }
      h1 { font-size: 16px; margin: 0 0 6px; }
      table { width: 100%; border-collapse: collapse; margin-top: 12px; }
      th, td { border-bottom: 1px solid #ddd; padding: 5px; text-align: left; }
      th { border-bottom: 2px solid #222; }
    </style></head><body>
    <h1>${t("RptClassificationPrefix")} ${datiGara.sport}</h1>
    <div><strong>${datiGara.denominazione}</strong> - ${datiGara.localita} (${datiGara.dataGara})</div>
    <div>${datiGara.comitatoProvinciale} | ${datiGara.organizzazione}</div>
    <table><thead><tr><th>Pos</th><th>Dor</th><th>Nome</th><th>Cat</th><th>Società</th><th>Ente</th><th>Tempo</th></tr></thead><tbody>${rows}</tbody></table>
    <script>window.onload = () => { window.print(); }</script></body></html>`);
  win.document.close();
}

// Eventi
$("btnStart").onclick = () => {
  if (timerId) return;
  orarioInizioMs = Date.now() - tempoTrascorsoMs;
  timerId = setInterval(() => {
    tempoTrascorsoMs = Date.now() - orarioInizioMs;
    $("lblCronometro").textContent = formatTime(tempoTrascorsoMs);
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
  clearInterval(timerId); timerId = null; tempoTrascorsoMs = 0;
  $("lblCronometro").textContent = "00:00:00";
  $("btnAzzeraTimer").classList.add("hidden");
  salvaTemp();
};

$("txtInserisciNumero").oninput = e => {
  const n = parseInt(e.target.value, 10);
  const lbl = $("lblNomeAnteprima");
  if (!n || n <= 0) { lbl.textContent = ""; return; }
  const c = mappaCiclisti().get(n);
  if (c && !c.nonInElenco) {
    lbl.className = "preview-label ok";
    lbl.textContent = `${c.nome} (${c.categoria})`;
  } else {
    lbl.className = "preview-label warn";
    lbl.textContent = t("LblSconosciutoAnteprima");
  }
};

$("txtInserisciNumero").onkeydown = e => {
  if (e.key !== "Enter") return;
  const n = parseInt(e.target.value, 10);
  if (n > 0) {
    listaPassaggi.push({ pettorale: n, tempoMs: tempoTrascorsoMs });
    e.target.value = "";
    $("lblNomeAnteprima").textContent = "";
    ricalcolaEAggiorna();
    salvaTemp();
  }
};

[["txtUltimo", 1], ["txtPenultimo", 2], ["txtTerzultimo", 3]].forEach(([id, pos]) => {
  $(id).onkeydown = e => {
    if (e.key !== "Enter") return;
    const n = parseInt(e.target.value, 10);
    if (listaPassaggi.length >= pos && n > 0) {
      listaPassaggi[listaPassaggi.length - pos].pettorale = n;
      ricalcolaEAggiorna();
      salvaTemp();
    }
  };
});

$("btnCaricaDati").onclick = () => $("fileAnagrafica").click();
$("fileAnagrafica").onchange = async e => {
  const file = e.target.files[0];
  if (!file) return;
  try {
    const nuovi = await importaFileAtleti(file);
    const map = mappaCiclisti();
    nuovi.forEach(a => {
      if (map.has(a.pettorale)) Object.assign(map.get(a.pettorale), a, { passaggi: map.get(a.pettorale).passaggi });
      else listaCiclisti.push(a);
    });
    popolaCategorie(); ricalcolaEAggiorna(); salvaTemp();
    alert(`Importati ${nuovi.length} atleti.`);
  } catch (err) { alert("Errore importazione: " + err.message); }
  e.target.value = "";
};

$("btnAzzeraDati").onclick = () => {
  if (!confirm(t("MsgConfermaAzzeraDati"))) return;
  clearInterval(timerId); timerId = null; tempoTrascorsoMs = 0;
  $("lblCronometro").textContent = "00:00:00";
  $("btnAzzeraTimer").classList.add("hidden");
  listaPassaggi = [];
  listaCiclisti = listaCiclisti.filter(c => !c.nonInElenco);
  localStorage.removeItem(STORAGE_KEY);
  ricalcolaEAggiorna();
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
};

$("btnEsportaSessione").onclick = () => scaricaFile(JSON.stringify({ datiGara, listaCiclisti, listaPassaggi, tempoTrascorsoMs }, null, 2), "Sessione_CicloRank.json", "application/json");
$("btnImportaSessione").onclick = () => $("fileSessione").click();
$("fileSessione").onchange = async e => {
  const file = e.target.files[0];
  if (!file) return;
  const s = JSON.parse(await file.text());
  datiGara = s.datiGara || datiGara;
  listaCiclisti = s.listaCiclisti || [];
  listaPassaggi = s.listaPassaggi || [];
  tempoTrascorsoMs = s.tempoTrascorsoMs || 0;
  $("lblCronometro").textContent = formatTime(tempoTrascorsoMs);
  popolaCategorie(); ricalcolaEAggiorna(); salvaTemp();
  e.target.value = "";
};

$("btnEsportaExcel").onclick = () => esportaClassificaExcel(listaCiclisti, datiGara, formatTime);
$("btnEsportaPdf").onclick = esportaPdfStampa;
$("cmbFiltroCategoria").onchange = aggiornaClassifiche;

$("cmbLingua").innerHTML = LingueDisponibili.map(l => `<option value="${l.code}">${l.name}</option>`).join("");
$("cmbLingua").value = linguaCorrente;
$("cmbLingua").onchange = e => {
  linguaCorrente = e.target.value;
  localStorage.setItem("ciclorank_lang", linguaCorrente);
  applicaLingua();
};

function applicaTema(dark) {
  document.documentElement.dataset.theme = dark ? "dark" : "light";
  $("btnToggleTema").textContent = dark ? "☀️" : "🌙";
  localStorage.setItem(THEME_KEY, dark ? "dark" : "light");
}
applicaTema(localStorage.getItem(THEME_KEY) === "dark");
$("btnToggleTema").onclick = () => applicaTema(document.documentElement.dataset.theme !== "dark");

// Ripristino sessione automatica
const salvata = localStorage.getItem(STORAGE_KEY);
if (salvata && confirm(t("MsgRipristino"))) {
  const s = JSON.parse(salvata);
  datiGara = s.datiGara || datiGara;
  listaCiclisti = s.listaCiclisti || [];
  listaPassaggi = s.listaPassaggi || [];
  tempoTrascorsoMs = s.tempoTrascorsoMs || 0;
  $("lblCronometro").textContent = formatTime(tempoTrascorsoMs);
  if (tempoTrascorsoMs > 0) $("btnAzzeraTimer").classList.remove("hidden");
}

applicaLingua();

// Registrazione Service Worker (PWA Offline)
if ("serviceWorker" in navigator) {
  navigator.serviceWorker.register("./sw.js").catch(() => {});
}
