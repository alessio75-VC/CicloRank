const AliasColonne = {
  pettorale: ["pettorale", "numero", "dorsale", "bib", "plate", "number", "dorsal", "dossard", "startnummer", "nr"],
  nome: ["nome", "nominativo", "atleta", "ciclista", "name", "rider", "athlete", "nombre", "prenom", "vorname"],
  cognome: ["cognome", "last name", "surname", "apellido", "nachname"],
  categoria: ["categoria", "cat", "category", "age group", "classe", "kategorie"],
  societa: ["societa", "società", "squadra", "club", "team", "equipo", "verein"],
  ente: ["ente", "federazione", "federation", "eps", "verband"]
};

function normalizzaHeader(s) {
  return String(s || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[^a-z0-9 ]/g, " ").trim();
}

function mappaHeader(h) {
  const n = normalizzaHeader(h);
  for (const [campo, lista] of Object.entries(AliasColonne)) {
    if (lista.some(a => n === normalizzaHeader(a) || n.includes(normalizzaHeader(a)))) return campo;
  }
  return null;
}

async function importaFileAtleti(file) {
  const ext = file.name.split(".").pop().toLowerCase();
  let rows = [];

  if (ext === "csv" || ext === "txt") {
    const text = await file.text();
    const lines = text.split(/\r?\n/).filter(l => l.trim());
    const sep = (lines[0].split(",").length > lines[0].split(";").length) ? "," : ";";
    rows = lines.map(l => l.split(sep).map(c => c.replace(/^"|"$/g, "").trim()));
  } else if (ext === "xlsx" && window.XLSX) {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: "array" });
    const ws = wb.Sheets[wb.SheetNames[0]];
    rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
  } else {
    throw new Error("Formato non supportato o libreria Excel non caricata.");
  }

  if (rows.length < 2) return [];
  const headerIdx = rows.findIndex(r => r.some(c => mappaHeader(c)));
  if (headerIdx < 0) return [];

  const map = {};
  rows[headerIdx].forEach((h, i) => {
    const campo = mappaHeader(h);
    if (campo && map[campo] === undefined) map[campo] = i;
  });

  const result = [];
  const usati = new Set();
  let prog = 1;

  for (let i = headerIdx + 1; i < rows.length; i++) {
    const r = rows[i];
    const nome = [map.cognome !== undefined ? r[map.cognome] : "", map.nome !== undefined ? r[map.nome] : ""].join(" ").trim();
    if (!nome) continue;

    let pett = parseInt(r[map.pettorale], 10);
    if (!pett || pett <= 0) {
      while (usati.has(prog)) prog++;
      pett = prog++;
    }
    if (usati.has(pett)) continue;
    usati.add(pett);

    result.push({
      pettorale: pett,
      nome,
      categoria: String(r[map.categoria] || "N.D.").trim() || "N.D.",
      nomeSocieta: String(r[map.societa] || "").trim(),
      ente: String(r[map.ente] || "").trim(),
      nonInElenco: false,
      passaggi: []
    });
  }
  return result;
}

function esportaClassificaExcel(listaCiclisti, datiGara, formatTime) {
  const attivi = listaCiclisti.filter(c => c.passaggi.length > 0)
    .sort((a, b) => b.passaggi.length - a.passaggi.length || a.passaggi.at(-1) - b.passaggi.at(-1));
  if (!attivi.length) return alert(t("MsgNessunDatoExport"));

  const maxGiri = Math.max(...attivi.map(c => c.passaggi.length));
  const data = [
    ["Comitato", datiGara.comitatoProvinciale],
    ["Organizzazione", datiGara.organizzazione],
    ["Denominazione", datiGara.denominazione],
    ["Località", datiGara.localita],
    ["Data", datiGara.dataGara],
    ["Sport", datiGara.sport],
    [],
    ["Pos", "Pett.", "Nome", "Cat.", "Società", "Ente", ...Array.from({ length: maxGiri }, (_, i) => `${t("RptColLap")} ${i + 1}`), "Tempo Totale"]
  ];

  attivi.forEach((c, idx) => {
    const giri = Array.from({ length: maxGiri }, (_, i) => c.passaggi[i] !== undefined ? formatTime(c.passaggi[i]) : "");
    data.push([idx + 1, c.pettorale, c.nonInElenco ? t("SconosciutoNome") : c.nome, c.categoria, c.nomeSocieta, c.ente, ...giri, formatTime(c.passaggi.at(-1))]);
  });

  if (window.XLSX) {
    const ws = XLSX.utils.aoa_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "CicloRank");
    XLSX.writeFile(wb, "Classifica_CicloRank.xlsx");
  } else {
    const csv = data.map(r => r.map(v => `"${String(v ?? "").replace(/"/g, '""')}"`).join(";")).join("\n");
    scaricaFile(csv, "Classifica_CicloRank.csv", "text/csv;charset=utf-8;");
  }
}
