const LingueDisponibili = [
  { code: "it", name: "Italiano" },
  { code: "en", name: "English" }
];

const Dizionari = {
  it: {
    GrpInserisciNumero: "INSERIRE NUMERO",
    BtnDatiGara: "DATI<br>GARA",
    BtnCaricaDati: "CARICA<br>CICLISTI",
    BtnAzzeraDati: "AZZERA<br>DATI",
    LblFiltroCategoria: "Categoria:",
    FiltroTutte: "TUTTE",
    LblLingua: "Lingua:",
    ColPos: "Pos", ColPett: "Pett.", ColNome: "Nome", ColCat: "Cat.", ColGiri: "Giri", ColTempo: "Tempo",
    BtnStart: "Start", BtnPausa: "Pausa", BtnAzzeraTimer: "Azzera",
    BtnEsportaExcel: "ESPORTA EXCEL", BtnEsportaPdf: "ESPORTA PDF",
    SconosciutoNome: "Sconosciuto",
    LblSconosciutoAnteprima: "Sconosciuto (Non in elenco)",
    DlgDatiTitle: "Dati Intestazione Gara",
    MsgRipristino: "È stata rilevata una sessione temporanea salvata.\n\nVuoi ripristinare i dati?",
    MsgConfermaAzzeraDati: "Sei sicuro di voler azzerare tutti i dati di gara e il cronometro?",
    MsgConfermaAzzeraTimer: "Sei sicuro di voler azzerare il cronometro?",
    MsgNessunDatoExport: "Nessun dato da esportare.",
    RptColLap: "Giro",
    RptMainTitle: "Classifica atleti di tutte le categorie",
    RptClassificationPrefix: "Classifica"
  },
  en: {
    GrpInserisciNumero: "ENTER BIB NUMBER",
    BtnDatiGara: "RACE<br>INFO",
    BtnCaricaDati: "LOAD<br>RIDERS",
    BtnAzzeraDati: "RESET<br>DATA",
    LblFiltroCategoria: "Category:",
    FiltroTutte: "ALL",
    LblLingua: "Language:",
    ColPos: "Pos", ColPett: "Bib", ColNome: "Name", ColCat: "Cat.", ColGiri: "Laps", ColTempo: "Time",
    BtnStart: "Start", BtnPausa: "Pause", BtnAzzeraTimer: "Reset",
    BtnEsportaExcel: "EXPORT EXCEL", BtnEsportaPdf: "EXPORT PDF",
    SconosciutoNome: "Unknown",
    LblSconosciutoAnteprima: "Unknown (Not in start list)",
    DlgDatiTitle: "Race Header Information",
    MsgRipristino: "An unsaved temporary session was detected.\n\nDo you want to restore the data?",
    MsgConfermaAzzeraDati: "Are you sure you want to clear all race data and reset the stopwatch?",
    MsgConfermaAzzeraTimer: "Are you sure you want to reset the stopwatch?",
    MsgNessunDatoExport: "No race data available to export.",
    RptColLap: "Lap",
    RptMainTitle: "Official Standings - All Categories",
    RptClassificationPrefix: "Classification"
  }
};

let linguaCorrente = localStorage.getItem("ciclorank_lang") || (navigator.language.startsWith("it") ? "it" : "en");
if (!Dizionari[linguaCorrente]) linguaCorrente = "en";

function t(chiave) {
  return (Dizionari[linguaCorrente] && Dizionari[linguaCorrente][chiave]) || Dizionari.en[chiave] || chiave;
}

function formatGiroHeader(n) {
  return linguaCorrente === "it" ? `giro ${n}` : `${t("RptColLap")} ${n}`;
}
