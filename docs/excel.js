// ============================================================================
// CicloRank Web - Zero-Dependency Multilingual Start-List Importer & Styled
// OpenXML (.xlsx) Generator (100% Offline, full 11-language parity with Desktop)
// ============================================================================

const CicloExcel = (() => {
  const textEncoder = new TextEncoder();

  // ---- Normalization & 11-language column aliases ----
  function normalizzaHeader(testo, rimuoviAccenti = true) {
    if (!testo || !String(testo).trim()) return "";
    let s = String(testo).trim().toLowerCase().replace(/\u00BA|\u00B0/g, " ");
    if (rimuoviAccenti) {
      s = s.normalize("NFD").replace(/[\u0300-\u036f]/g, "").normalize("NFC");
    }
    s = s.replace(/\u0142/g, "l");
    let out = "";
    let prevSpace = false;
    for (const ch of s) {
      if (/[\p{L}\p{N}]/u.test(ch)) {
        out += ch;
        prevSpace = false;
      } else if (!prevSpace && out.length > 0) {
        out += " ";
        prevSpace = true;
      }
    }
    return out.trim();
  }

  function buildSet(items) {
    const set = new Set();
    for (const item of items) {
      const n1 = normalizzaHeader(item, false);
      const n2 = normalizzaHeader(item, true);
      if (n1) set.add(n1);
      if (n2) set.add(n2);
    }
    return set;
  }

  const AliasPettorale = buildSet([
    "Pettorale", "Numero di gara", "Numero pettorale", "Dorsale", "Numero", "Pett.", "Pett", "N. gara", "N° gara", "Num. gara", "Num", "N.", "N°",
    "Bib", "Bib number", "Race number", "Start number", "Plate", "Plate number", "Number", "Bib no", "Bib #", "Race no", "Start no",
    "Dorsal", "Número de dorsal", "Número de corredor", "Número de participación", "N.º carrera", "N° carrera", "No. carrera", "N. carrera", "Dor", "Dors.", "Número",
    "Dossard", "Numéro de dossard", "Numéro de course", "Doss.", "Doss", "Numéro", "N° dossard",
    "Startnummer", "Wettkampfnummer", "Nummer", "Rückennummer", "Start-Nr", "Startnr", "Nr.", "Nr",
    "Número de peito", "Número de inscrição", "Peitoral", "N.º peito", "N.º inscrição",
    "Borstnummer", "Wedstrijdnummer", "Rugnummer", "Stuurbordnummer", "Rugnr.", "Rugnr",
    "Numer startowy", "Numer zawodnika", "Numer", "Nr startowy",
    "号码布", "参赛号码", "比赛号码", "选手编号", "编号", "号码", "车号",
    "Стартовый №", "Стартовый номер", "Нагрудный номер", "Номер участника", "Биб", "Номер", "Ном.", "Ном", "№",
    "ゼッケン", "ゼッケン番号", "ナンバー", "ナンバーカード", "ビブス", "競技者番号", "出走番号", "番号"
  ]);

  const AliasNome = buildSet([
    "Nome", "Nome proprio", "Nome atleta", "Nome completo", "Nome e Cognome", "Cognome e Nome", "Cognome Nome", "Nome Cognome",
    "Nominativo", "Atleta", "Partecipante", "Concorrente", "Ciclista", "Corridore", "Iscritto", "Anagrafica",
    "First name", "Given name", "Forename", "Name", "Full name", "First and last name", "Last and first name",
    "Athlete", "Athlete name", "Rider", "Rider name", "Cyclist", "Racer", "Runner", "Competitor", "Participant", "Entrant", "Starter",
    "Nombre", "Nombre de pila", "Nombre del atleta", "Nombre del corredor", "Nombre completo", "Nombre y apellidos", "Apellidos y nombre",
    "Corredor", "Deportista", "Participante", "Inscrito",
    "Prénom", "Nom", "Nom complet", "Nom et prénom", "Prénom et nom", "Nom prénom",
    "Athlète", "Coureur", "Cycliste", "Engagé", "Partant",
    "Vorname", "Rufname", "Vollständiger Name", "Vor- und Nachname", "Vorname Nachname", "Nachname Vorname",
    "Athlet", "Teilnehmer", "Fahrer", "Radfahrer", "Rennfahrer", "Läufer",
    "Primeiro nome", "Nome próprio", "Nome do atleta", "Nome e apelido", "Nome e sobrenome",
    "Voornaam", "Roepnaam", "Naam", "Volledige naam", "Voor- en achternaam", "Voornaam achternaam",
    "Atleet", "Deelnemer", "Renner", "Wielrenner",
    "Imię", "Pierwsze imię", "Imię i nazwisko", "Nazwisko i imię", "Zawodnik", "Kolarz", "Uczestnik",
    "名字", "名", "姓名", "选手姓名", "运动员姓名", "参赛者姓名", "运动员", "参赛者", "选手", "骑手", "车手", "自行车手",
    "Фамилия Имя", "Имя Фамилия", "Фамилия и имя", "Имя и фамилия", "Имя", "Личное имя", "ФИО", "Ф.И.О.",
    "Участник", "Спортсмен", "Гонщик", "Велосипедист",
    "下の名前", "ファーストネーム", "名前", "氏名", "選手名", "競技者名", "ライダー", "選手", "参加者"
  ]);

  const AliasCognome = buildSet([
    "Cognome", "Last name", "Surname", "Family name", "Apellido", "Apellidos",
    "Nom de famille", "Nachname", "Familienname", "Sobrenome", "Apelido",
    "Achternaam", "Familienaam", "Nazwisko", "Фамилия", "姓", "苗字"
  ]);

  const AliasCategoria = buildSet([
    "Categoria", "Fascia d'età", "Fascia d età", "Fascia eta", "Fascia", "Gruppo d'età", "Gruppo d età", "Gruppo eta", "Classe", "Divisione", "Cat.", "Cat", "Categ",
    "Category", "Age group", "AG", "Division", "Class", "Bracket",
    "Categoría", "Grupo de edad", "División", "Rama",
    "Catégorie", "Catégorie d'âge", "Groupe d'âge",
    "Altersklasse", "AK", "Klasse", "Wertungsklasse", "Kategorie",
    "Escalão", "Faixa etária", "Divisão",
    "Categorie", "Leeftijdscategorie", "Leeftijdsgroep", "Divisie",
    "Kategoria", "Kategoria wiekowa", "Grupa wiekowa", "Klasa", "Dywizja", "Kat.", "Kat",
    "组别", "年龄组", "级别", "分类", "类别",
    "Категория", "Возрастная группа", "Возрастная категория", "Класс", "Дивизион", "Кат", "Кат.",
    "カテゴリー", "カテゴリ", "部門", "年代別", "クラス", "種別"
  ]);

  const AliasSocieta = buildSet([
    "Società", "Societa", "Nome società", "Nome societa", "Denominazione società", "Squadra", "Club", "Associazione sportiva", "ASD", "A.S.D.", "SSD", "S.S.D.", "Team", "Gruppo sportivo", "GS", "G.S.",
    "Athletic club", "Running club", "Cycling club", "Club name", "Team name", "Squad", "Sports club",
    "Equipo", "Sociedad deportiva", "Agrupación", "Peña", "Nombre del club", "Club deportivo",
    "Équipe", "Nom du club", "Association sportive", "Société sportive", "Club sportif",
    "Verein", "Vereinsname", "Sportverein", "Mannschaft", "Startgemeinschaft", "SG", "Klub",
    "Clube", "Nome do clube", "Equipa", "Equipe", "Associação desportiva", "Associação esportiva", "Agremiação", "Time",
    "Vereniging", "Sportvereniging", "Ploeg",
    "Nazwa klubu", "Klub sportowy", "Drużyna", "Zespół", "Stowarzyszenie",
    "俱乐部", "团队", "跑团", "协会", "队伍", "车队", "单位",
    "Название клуба", "Клуб", "Спортивный клуб", "Команда", "Спортивное общество", "Команда / Клуб", "Общество",
    "所属", "クラブ", "チーム", "チーム名", "団体", "同好会", "所属チーム"
  ]);

  const AliasEnte = buildSet([
    "Ente", "Federazione", "Ente di promozione sportiva", "EPS", "E.P.S.", "Organismo", "Affiliazione", "Federazione sportiva",
    "Federation", "Governing body", "Sanctioning body", "Organization", "Organisation", "Affiliation", "Association", "Body",
    "Federación", "Entidad", "Asociación", "Ente deportivo", "Afiliación",
    "Fédération", "Instance", "Ligue", "Organisme",
    "Verband", "Sportverband", "Dachverband", "Fachverband",
    "Federação", "Órgão", "Confederação", "Associação", "Entidade", "Filiação",
    "Bond", "Sportbond", "Federatie", "Organisatie", "Overkoepelend orgaan",
    "Związek", "Federacja", "Związek sportowy", "Organizacja", "Podmiot",
    "联合会", "管理机构", "组织机构", "协会机构", "总会",
    "Федерация", "Спортивная федерация", "Организация", "Ведомство", "Фед.", "Фед",
    "連盟", "協会", "競技団体", "統括団体", "加盟団体"
  ]);

  const TokenNomeAtleta = [
    "nome", "cognome", "nominativ", "atlet", "ciclist", "corridor", "partecip", "concorrent", "iscrit",
    "name", "surname", "rider", "cyclist", "racer", "competitor", "participant", "entrant", "starter",
    "nombre", "apellido", "corredor", "deportist", "prenom", "nom", "coureur", "engage", "partant",
    "vorname", "nachname", "fahrer", "teilnehmer", "apelido", "sobrenome", "naam", "achternaam", "renner", "deelnemer",
    "imie", "nazwisko", "zawodnik", "kolarz", "uczestnik",
    "имя", "фамил", "фио", "участник", "спортсмен", "гонщик", "велосипедист",
    "姓名", "名字", "选手", "运动员", "参赛", "骑手",
    "氏名", "名前", "選手", "競技者", "ライダー", "参加者"
  ];

  function mappaIntestazioneColonna(header) {
    if (!header || !String(header).trim()) return null;
    const n1 = normalizzaHeader(header, false);
    const n2 = normalizzaHeader(header, true);
    if (!n1) return null;

    if (AliasSocieta.has(n1) || AliasSocieta.has(n2)) return "Societa";
    if (AliasPettorale.has(n1) || AliasPettorale.has(n2)) return "Pettorale";
    if (AliasCognome.has(n1) || AliasCognome.has(n2)) return "Cognome";
    if (AliasNome.has(n1) || AliasNome.has(n2)) return "Nome";
    if (AliasCategoria.has(n1) || AliasCategoria.has(n2)) return "Categoria";
    if (AliasEnte.has(n1) || AliasEnte.has(n2)) return "Ente";

    const parti = String(header).split(/[\/|\\()\[\]\-:&,]+/).map(p => p.trim()).filter(Boolean);
    if (parti.length > 1) {
      for (const p of parti) {
        const mapped = mappaIntestazioneColonna(p);
        if (mapped) return mapped;
      }
    }

    const isNonAthleteField =
      ["soc", "club", "team", "squadr", "verein", "клуб", "команд", "俱乐部", "车队", "クラブ", "チーム", "gara", "race", "comitat", "комитет", "codic", "fisc", "налог"]
        .some(tok => n2.includes(tok));

    if (!isNonAthleteField) {
      for (const tok of TokenNomeAtleta) {
        if (n1.includes(tok) || n2.includes(tok)) return "Nome";
      }
    }
    return null;
  }

  function isFoglioNonAtleti(foglioNorm) {
    if (!foglioNorm) return false;
    const clubExact = new Set([
      "societa", "societas", "club", "clubs", "clubes", "squadre", "teams", "equipes", "vereine", "kluby",
      "клубы", "команды", "俱乐部", "车队", "クラブ", "チーム", "class", "cl soc"
    ]);
    if (clubExact.has(foglioNorm) || foglioNorm.startsWith("klas ")) return true;

    const prefissiEsclusi = [
      "config", "konfig", "impresi", "stampa", "print", "imprim", "druck", "druk", "печат", "打印", "印刷",
      "resumen", "summary", "riepilogo", "сводк", "汇总", "概要",
      "clasif", "classific", "classement", "wertung", "rangliste", "klassement", "klasyfikac",
      "классиф", "зачет", "зачёт", "протокол", "排名", "成绩", "順位", "結果",
      "categor", "kategor", "категор", "组别", "カテゴリ",
      "arriv", "llegad", "arrivee", "ankunft", "chegad", "aankomst", "przyjazd", "финиш", "终点", "フィニッシュ"
    ];
    return prefissiEsclusi.some(p => foglioNorm.includes(p));
  }

  function isFoglioAtletiPrioritario(foglioNorm) {
    const kw = [
      "atlet", "athlet", "partecip", "particip", "iscrit", "inscrit", "ciclist", "cyclist",
      "elenco", "anagraf", "start", "rider", "runner", "racer", "corredor", "coureur",
      "engage", "partant", "fahrer", "teilnehmer", "renner", "deelnemer", "zawodnik", "zawodnic", "kolarz", "atletas",
      "спортсмен", "гонщик", "участник", "стартов", "选手", "运动员", "参赛", "名单", "選手", "競技者", "ライダー", "エントリー", "参加者"
    ];
    return kw.some(k => foglioNorm.includes(k));
  }

  function costruisciLookupClubDaFogli(fogli) {
    const map = new Map();
    const clubKeywords = ["club", "societ", "team", "squadr", "verein", "klub", "клуб", "команд", "俱乐部", "クラブ"];
    const idHeaders = new Set([
      "numero", "number", "numer", "id", "codice", "codigo", "nr klubu",
      "n club", "n clube", "n soc", "verenigingsnr", "番号", "编号", "номер", "код клуба"
    ]);

    for (const [sheetName, rows] of Object.entries(fogli)) {
      const sheetNorm = normalizzaHeader(sheetName, true);
      if (!clubKeywords.some(k => sheetNorm.includes(k))) continue;
      if (rows.length < 2) continue;

      let colId = -1;
      let colName = -1;
      const hdr = rows[0];
      for (let c = 0; c < hdr.length; c++) {
        const h = normalizzaHeader(hdr[c], true);
        if (colId < 0 && idHeaders.has(h)) colId = c;
        if (mappaIntestazioneColonna(hdr[c]) === "Societa") colName = c;
      }

      if (colId >= 0 && colName >= 0) {
        for (let r = 1; r < rows.length; r++) {
          const idVal = String(rows[r][colId] ?? "").trim();
          const nameVal = String(rows[r][colName] ?? "").trim().replace(/^"+|"+$/g, "").trim();
          if (idVal && nameVal && !map.has(idVal.toLowerCase())) {
            map.set(idVal.toLowerCase(), nameVal);
          }
        }
      }
    }
    return map;
  }

  function getCell(row, col) {
    if (col < 0 || !row || col >= row.length) return "";
    return String(row[col] ?? "").trim();
  }

  function estraiPartecipantiDaTabella(rows, lookupClub) {
    const list = [];
    if (!rows || rows.length < 2) return list;

    let bestHeaderRow = -1;
    let bestScore = -1;
    let bestMap = null;
    let colClubId = -1;
    let colAnno = -1;
    let colTessera = -1;

    const clubIdSet = new Set([
      "n soc", "no soc", "num soc", "n club", "no club", "num club",
      "n clube", "no clube", "num clube", "nr klubu", "numer klubu", "verenigingsnr",
      "id club", "codice societa", "チーム番号", "俱乐部编号", "код клуба", "номер клуба"
    ]);
    const annoSet = new Set(["anno", "ano", "year", "annee", "jahr", "jaar", "rok ur", "rok urodzenia", "生年", "出生年份"]);

    const maxScan = Math.min(15, rows.length);
    for (let r = 0; r < maxScan; r++) {
      const currentMap = {};
      let tempClubId = -1, tempAnno = -1, tempTess = -1;
      const row = rows[r] || [];

      for (let c = 0; c < row.length; c++) {
        const cellText = String(row[c] ?? "").trim();
        if (!cellText) continue;

        const hNorm = normalizzaHeader(cellText, true);
        if (clubIdSet.has(hNorm)) tempClubId = c;
        if (annoSet.has(hNorm) || hNorm.startsWith("год")) tempAnno = c;
        if (["licenc", "tesser", "licens", "licent", "ライセンス", "执照", "лиценз"].some(t => hNorm.includes(t))) tempTess = c;

        const field = mappaIntestazioneColonna(cellText);
        if (field && currentMap[field] === undefined) currentMap[field] = c;
      }

      const keysCount = Object.keys(currentMap).length;
      const hasAnyName = currentMap.Nome !== undefined || currentMap.Cognome !== undefined;
      const hasBibAndOther = currentMap.Pettorale !== undefined && keysCount >= 2;

      if (hasAnyName || hasBibAndOther) {
        const rowScore = keysCount * 10 + (hasAnyName ? 20 : 0) + (currentMap.Pettorale !== undefined ? 10 : 0);
        if (rowScore > bestScore) {
          bestScore = rowScore;
          bestHeaderRow = r;
          bestMap = currentMap;
          colClubId = tempClubId;
          colAnno = tempAnno;
          colTessera = tempTess;
        }
      }
    }

    if (bestHeaderRow < 0 || !bestMap) return list;

    let idxPett = bestMap.Pettorale ?? -1;
    let idxNome = bestMap.Nome ?? -1;
    let idxCogn = bestMap.Cognome ?? -1;
    const idxCat = bestMap.Categoria ?? -1;
    const idxSoc = bestMap.Societa ?? -1;
    const idxEnte = bestMap.Ente ?? -1;

    // Euristica colonna nome se esiste pettorale ma nessuna intestazione nome
    if (idxNome < 0 && idxCogn < 0 && idxPett >= 0) {
      const usedCols = new Set(Object.values(bestMap));
      if (colClubId >= 0) usedCols.add(colClubId);
      if (colAnno >= 0) usedCols.add(colAnno);
      if (colTessera >= 0) usedCols.add(colTessera);

      const sampleRows = rows.slice(bestHeaderRow + 1, bestHeaderRow + 11);
      const maxCols = sampleRows.reduce((m, r) => Math.max(m, r.length), 0);
      for (let c = 0; c < maxCols; c++) {
        if (usedCols.has(c)) continue;
        let textCount = 0;
        for (const sRow of sampleRows) {
          const v = getCell(sRow, c);
          if (v.length >= 3 && /\p{L}/u.test(v) && !/^\d+$/.test(v)) textCount++;
        }
        if (textCount >= 2) {
          idxNome = c;
          break;
        }
      }
    }

    if (idxNome < 0 && idxCogn < 0) return list;

    for (let r = bestHeaderRow + 1; r < rows.length; r++) {
      const row = rows[r];
      let pett = getCell(row, idxPett);
      const nome = getCell(row, idxNome);
      const cogn = getCell(row, idxCogn);
      const cat = getCell(row, idxCat);
      let soc = getCell(row, idxSoc);
      const ente = getCell(row, idxEnte);

      const full = cogn ? (nome ? `${cogn} ${nome}`.trim() : cogn) : nome;
      if (!full) continue;

      if ((!soc || soc === "0") && colClubId >= 0 && lookupClub && lookupClub.size > 0) {
        const cid = getCell(row, colClubId).toLowerCase();
        if (cid && lookupClub.has(cid)) soc = lookupClub.get(cid);
      }

      if (pett.endsWith(".0")) pett = pett.slice(0, -2);

      list.push({ pettorale: pett, nome, cognome: cogn, nomeCompleto: full, categoria: cat, societa: soc, ente });
    }
    return list;
  }

  // ---- Pure JS ZIP Reader (STORE + DEFLATE via DecompressionStream) ----
  async function leggiZipEntries(arrayBuffer) {
    const bytes = new Uint8Array(arrayBuffer);
    const view = new DataView(arrayBuffer);

    // Trova End of Central Directory (0x06054b50)
    let eocdOffset = -1;
    const minSearch = Math.max(0, bytes.length - 65557);
    for (let i = bytes.length - 22; i >= minSearch; i--) {
      if (view.getUint32(i, true) === 0x06054b50) {
        eocdOffset = i;
        break;
      }
    }
    if (eocdOffset < 0) throw new Error("Archivio .xlsx non valido.");

    const totalEntries = view.getUint16(eocdOffset + 10, true);
    const cdOffset = view.getUint32(eocdOffset + 16, true);
    const utf8 = new TextDecoder("utf-8");

    const entries = new Map();
    let ptr = cdOffset;
    for (let i = 0; i < totalEntries; i++) {
      if (view.getUint32(ptr, true) !== 0x02014b50) break;
      const method = view.getUint16(ptr + 10, true);
      const compSize = view.getUint32(ptr + 20, true);
      const nameLen = view.getUint16(ptr + 28, true);
      const extraLen = view.getUint16(ptr + 30, true);
      const commentLen = view.getUint16(ptr + 32, true);
      const localOffset = view.getUint32(ptr + 42, true);

      const fileName = utf8.decode(bytes.subarray(ptr + 46, ptr + 46 + nameLen));
      ptr += 46 + nameLen + extraLen + commentLen;

      if (view.getUint32(localOffset, true) !== 0x04034b50) continue;
      const lNameLen = view.getUint16(localOffset + 26, true);
      const lExtraLen = view.getUint16(localOffset + 28, true);
      const dataStart = localOffset + 30 + lNameLen + lExtraLen;
      const compData = bytes.subarray(dataStart, dataStart + compSize);

      entries.set(fileName.toLowerCase(), { name: fileName, method, compData });
    }

    async function readText(path) {
      const entry = entries.get(path.toLowerCase());
      if (!entry) return null;
      if (entry.method === 0) {
        return utf8.decode(entry.compData);
      }
      if (entry.method === 8) {
        if (typeof DecompressionStream === "undefined") {
          throw new Error("Il browser non supporta DecompressionStream per leggere file .xlsx.");
        }
        const stream = new Blob([entry.compData]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
        const decompBuf = await new Response(stream).arrayBuffer();
        return utf8.decode(decompBuf);
      }
      throw new Error(`Metodo di compressione ZIP non supportato: ${entry.method}`);
    }

    return { readText };
  }

  function columnLettersToIndex(cellRef) {
    let col = 0;
    for (let i = 0; i < cellRef.length; i++) {
      const code = cellRef.charCodeAt(i);
      if (code >= 65 && code <= 90) col = col * 26 + (code - 64);
      else if (code >= 97 && code <= 122) col = col * 26 + (code - 96);
      else break;
    }
    return Math.max(0, col - 1);
  }

  async function leggiTuttiFogliXlsx(arrayBuffer) {
    const zip = await leggiZipEntries(arrayBuffer);
    const parser = new DOMParser();
    const sheets = {};

    // 1. Shared strings
    const sharedStrings = [];
    const ssXml = await zip.readText("xl/sharedStrings.xml");
    if (ssXml) {
      const doc = parser.parseFromString(ssXml, "application/xml");
      const siNodes = doc.getElementsByTagNameNS("*", "si");
      for (let i = 0; i < siNodes.length; i++) {
        const tNodes = siNodes[i].getElementsByTagNameNS("*", "t");
        let str = "";
        for (let j = 0; j < tNodes.length; j++) str += tNodes[j].textContent || "";
        sharedStrings.push(str);
      }
    }

    // 2. Relazioni workbook
    const relMap = new Map();
    const relsXml = await zip.readText("xl/_rels/workbook.xml.rels");
    if (relsXml) {
      const doc = parser.parseFromString(relsXml, "application/xml");
      const rels = doc.getElementsByTagNameNS("*", "Relationship");
      for (let i = 0; i < rels.length; i++) {
        const id = rels[i].getAttribute("Id");
        let target = rels[i].getAttribute("Target");
        if (id && target) {
          target = target.replace(/^\/+/, "").replace(/^\.\//, "");
          if (!target.toLowerCase().startsWith("xl/")) target = "xl/" + target;
          relMap.set(id, target);
        }
      }
    }

    // 3. Elenco fogli in ordine
    const wbXml = await zip.readText("xl/workbook.xml");
    if (!wbXml) return sheets;
    const wbDoc = parser.parseFromString(wbXml, "application/xml");
    const sheetNodes = wbDoc.getElementsByTagNameNS("*", "sheet");
    const orderedSheets = [];
    for (let i = 0; i < sheetNodes.length; i++) {
      const name = sheetNodes[i].getAttribute("name");
      const rid =
        sheetNodes[i].getAttribute("r:id") ||
        sheetNodes[i].getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
      if (name && rid && relMap.has(rid)) orderedSheets.push({ name, path: relMap.get(rid) });
    }

    // 4. Lettura celle per foglio
    for (const sh of orderedSheets) {
      const wsXml = await zip.readText(sh.path);
      if (!wsXml) continue;
      const wsDoc = parser.parseFromString(wsXml, "application/xml");
      const rowNodes = wsDoc.getElementsByTagNameNS("*", "row");
      const table = [];

      for (let r = 0; r < rowNodes.length; r++) {
        const rowList = [];
        const cNodes = rowNodes[r].getElementsByTagNameNS("*", "c");
        for (let ci = 0; ci < cNodes.length; ci++) {
          const cEl = cNodes[ci];
          const refAttr = cEl.getAttribute("r");
          const colIdx = refAttr ? columnLettersToIndex(refAttr) : rowList.length;
          while (rowList.length <= colIdx) rowList.push("");

          const cellType = cEl.getAttribute("t") || "";
          let val = "";
          if (cellType === "s") {
            const vEl = cEl.getElementsByTagNameNS("*", "v")[0];
            const idx = vEl ? parseInt(vEl.textContent, 10) : -1;
            if (idx >= 0 && idx < sharedStrings.length) val = sharedStrings[idx];
          } else if (cellType === "inlineStr") {
            const tNodes = cEl.getElementsByTagNameNS("*", "t");
            for (let k = 0; k < tNodes.length; k++) val += tNodes[k].textContent || "";
          } else {
            const vEl = cEl.getElementsByTagNameNS("*", "v")[0];
            if (vEl) val = vEl.textContent || "";
          }
          rowList[colIdx] = val;
        }
        table.push(rowList);
      }
      sheets[sh.name] = table;
    }

    return sheets;
  }

  // ---- CSV / TXT reader con auto-rilevamento encoding e delimitatore ----
  function decodificaTestoCsv(arrayBuffer) {
    const bytes = new Uint8Array(arrayBuffer);
    if (bytes.length === 0) return "";
    if (bytes.length >= 3 && bytes[0] === 0xEF && bytes[1] === 0xBB && bytes[2] === 0xBF) {
      return new TextDecoder("utf-8").decode(bytes.subarray(3));
    }
    if (bytes.length >= 2 && bytes[0] === 0xFF && bytes[1] === 0xFE) {
      return new TextDecoder("utf-16le").decode(bytes.subarray(2));
    }
    if (bytes.length >= 2 && bytes[0] === 0xFE && bytes[1] === 0xFF) {
      return new TextDecoder("utf-16be").decode(bytes.subarray(2));
    }
    try {
      return new TextDecoder("utf-8", { fatal: true }).decode(bytes);
    } catch {
      return new TextDecoder("windows-1252").decode(bytes);
    }
  }

  function leggiRigheCsv(arrayBuffer) {
    const content = decodificaTestoCsv(arrayBuffer);
    if (!content.trim()) return [];
    const lines = content.split(/\r\n|\n|\r/).filter(l => l.trim());
    if (!lines.length) return [];

    const countChar = (str, ch) => str.split(ch).length - 1;
    let sep = ";";
    const cComma = countChar(lines[0], ",");
    const cSemi = countChar(lines[0], ";");
    const cTab = countChar(lines[0], "\t");
    if (cComma > cSemi && cComma >= cTab) sep = ",";
    else if (cTab > cSemi) sep = "\t";

    return lines.map(line => line.split(sep).map(x => x.trim().replace(/^"+|"+$/g, "").trim()));
  }

  // ---- High-level Import ----
  async function importaFileAtleti(file) {
    const ext = file.name.split(".").pop().toLowerCase();
    const buf = await file.arrayBuffer();
    let righe = [];

    if (ext === "csv" || ext === "txt") {
      righe = estraiPartecipantiDaTabella(leggiRigheCsv(buf), null);
    } else if (ext === "xlsx") {
      const fogli = await leggiTuttiFogliXlsx(buf);
      const lookupClub = costruisciLookupClubDaFogli(fogli);
      let migliore = [];
      let migliorPunteggio = -1;

      for (const [sheetName, rows] of Object.entries(fogli)) {
        const foglioNorm = normalizzaHeader(sheetName, true);
        if (isFoglioNonAtleti(foglioNorm)) continue;

        const candidati = estraiPartecipantiDaTabella(rows, lookupClub);
        if (!candidati.length) continue;

        let score = candidati.length * 10;
        for (const p of candidati) {
          if (p.societa) score += 4;
          if (p.categoria) score += 3;
          if (p.ente) score += 2;
        }
        if (isFoglioAtletiPrioritario(foglioNorm)) score += 100000;

        if (score > migliorPunteggio) {
          migliorPunteggio = score;
          migliore = candidati;
        }
      }
      righe = migliore;
    } else {
      throw new Error(`Formato non supportato: .${ext}`);
    }

    const duplicati = [];
    const ciclisti = [];
    const pettoraliUsati = new Set();
    const pettoraliEspliciti = new Set();
    const categorieCanonical = new Map();
    let progressivo = 1;

    for (const r of righe) {
      const n = /^\d+$/.test(String(r.pettorale || "").trim()) ? parseInt(r.pettorale.trim(), 10) : 0;
      if (n > 0) pettoraliEspliciti.add(n);
    }

    for (const r of righe) {
      const nome = (r.nomeCompleto || `${r.cognome || ""} ${r.nome || ""}`).trim();
      if (!nome) continue;

      let pettorale = /^\d+$/.test(String(r.pettorale || "").trim()) ? parseInt(r.pettorale.trim(), 10) : 0;
      if (pettorale > 0) {
        if (pettoraliUsati.has(pettorale)) {
          if (!duplicati.includes(pettorale)) duplicati.push(pettorale);
          continue;
        }
      } else {
        while (pettoraliUsati.has(progressivo) || pettoraliEspliciti.has(progressivo)) progressivo++;
        pettorale = progressivo;
      }

      pettoraliUsati.add(pettorale);
      if (pettorale >= progressivo) progressivo = pettorale + 1;

      const catRaw = (r.categoria || "").trim() || "N.D.";
      const catKey = catRaw.toLowerCase();
      if (!categorieCanonical.has(catKey)) categorieCanonical.set(catKey, catRaw);
      const catNorm = categorieCanonical.get(catKey);

      ciclisti.push({
        pettorale,
        nome,
        categoria: catNorm,
        nomeSocieta: (r.societa || "").trim(),
        ente: (r.ente || "").trim(),
        nonInElenco: false,
        passaggi: []
      });
    }

    return { ciclisti, duplicati };
  }

  // ---- Pure JS ZIP Writer (STORE method 0 + CRC32) per .xlsx 100% offline ----
  const crcTable = (() => {
    const tbl = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      tbl[n] = c >>> 0;
    }
    return tbl;
  })();

  function crc32(bytes) {
    let crc = 0xFFFFFFFF;
    for (let i = 0; i < bytes.length; i++) {
      crc = crcTable[(crc ^ bytes[i]) & 0xFF] ^ (crc >>> 8);
    }
    return (crc ^ 0xFFFFFFFF) >>> 0;
  }

  function creaZipBlob(files) {
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    for (const f of files) {
      const nameBytes = textEncoder.encode(f.name);
      const dataBytes = textEncoder.encode(f.content);
      const crc = crc32(dataBytes);

      const localHeader = new ArrayBuffer(30 + nameBytes.length);
      const lv = new DataView(localHeader);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true);
      lv.setUint16(6, 0x0800, true); // UTF-8
      lv.setUint16(8, 0, true);      // STORE
      lv.setUint16(10, 0, true);
      lv.setUint16(12, 0, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, dataBytes.length, true);
      lv.setUint32(22, dataBytes.length, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      new Uint8Array(localHeader, 30).set(nameBytes);

      localParts.push(new Uint8Array(localHeader), dataBytes);

      const cdHeader = new ArrayBuffer(46 + nameBytes.length);
      const cv = new DataView(cdHeader);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, 0, true);
      cv.setUint16(14, 0, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, dataBytes.length, true);
      cv.setUint32(24, dataBytes.length, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset, true);
      new Uint8Array(cdHeader, 46).set(nameBytes);

      centralParts.push(new Uint8Array(cdHeader));
      offset += 30 + nameBytes.length + dataBytes.length;
    }

    const cdSize = centralParts.reduce((s, p) => s + p.length, 0);
    const eocd = new ArrayBuffer(22);
    const ev = new DataView(eocd);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, files.length, true);
    ev.setUint16(10, files.length, true);
    ev.setUint32(12, cdSize, true);
    ev.setUint32(16, offset, true);
    ev.setUint16(20, 0, true);

    return new Blob([...localParts, ...centralParts, new Uint8Array(eocd)], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    });
  }

  function escapeXml(val) {
    return String(val ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  function getColumnName(columnNumber) {
    let dividend = columnNumber;
    let name = "";
    while (dividend > 0) {
      const modulo = (dividend - 1) % 26;
      name = String.fromCharCode(65 + modulo) + name;
      dividend = Math.floor((dividend - modulo) / 26);
    }
    return name;
  }

  // ---- Styled OpenXML .xlsx Export (identico a ExcelHelper.cs) ----
  function generaXlsxBlob(tuttiAtleti, infoGara, formatTime) {
    const classificaAssoluta = tuttiAtleti
      .filter(c => c.passaggi.length > 0)
      .sort((a, b) => b.passaggi.length - a.passaggi.length || a.passaggi[a.passaggi.length - 1] - b.passaggi[b.passaggi.length - 1]);

    const posizioniAssolute = new Map();
    let maxGiri = 0;
    classificaAssoluta.forEach((c, i) => {
      posizioniAssolute.set(c, i + 1);
      if (c.passaggi.length > maxGiri) maxGiri = c.passaggi.length;
    });

    const lapLabel = t("RptColLap");
    const headers = [
      t("RptColAss"),
      t("RptColPos"),
      t("RptColDor"),
      t("RptColName"),
      t("RptColCat"),
      t("RptColTeam"),
      t("RptColEnte")
    ];
    for (let g = 1; g <= maxGiri; g++) headers.push(`${lapLabel} ${g}`);
    headers.push(t("RptColTotalTime"));

    const colWidths = headers.map((h, c) => {
      const minW = (c === 3 || c === 5) ? 28 : 14;
      return Math.max(minW, h.length + 4);
    });

    // Raggruppa alfabeticamente per categoria mantenendo l'ordine di classifica interno
    const gruppiMap = new Map();
    for (const c of classificaAssoluta) {
      const key = c.categoria || "N.D.";
      if (!gruppiMap.has(key)) gruppiMap.set(key, []);
      gruppiMap.get(key).push(c);
    }
    const categorieOrdinate = [...gruppiMap.keys()].sort((a, b) => a.localeCompare(b));

    const dataRows = [];
    for (const cat of categorieOrdinate) {
      const gruppo = gruppiMap.get(cat);
      let posCat = 1;
      for (const c of gruppo) {
        const row = [
          String(posizioniAssolute.get(c)),
          String(posCat),
          String(c.pettorale),
          c.nonInElenco ? t("SconosciutoNome") : c.nome,
          c.categoria,
          c.nomeSocieta || "",
          c.nonInElenco ? "" : (c.ente || "")
        ];
        for (let g = 0; g < maxGiri; g++) {
          row.push(g < c.passaggi.length ? formatTime(c.passaggi[g]) : "");
        }
        row.push(formatTime(c.passaggi[c.passaggi.length - 1]));

        row.forEach((val, col) => {
          const needed = val.length + 3;
          if (needed > colWidths[col]) colWidths[col] = Math.min(needed, 45);
        });
        dataRows.push(row);
        posCat++;
      }
    }

    const contentTypes =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">\n` +
      `  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>\n` +
      `  <Default Extension="xml" ContentType="application/xml"/>\n` +
      `  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>\n` +
      `  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>\n` +
      `  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>\n` +
      `</Types>`;

    const rootRels =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n` +
      `  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>\n` +
      `</Relationships>`;

    const wbRels =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n` +
      `  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>\n` +
      `  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>\n` +
      `</Relationships>`;

    const workbookXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
      `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">\n` +
      `  <sheets>\n` +
      `    <sheet name="CicloRank" sheetId="1" r:id="rId1"/>\n` +
      `  </sheets>\n` +
      `</workbook>`;

    const stylesXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
      `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">\n` +
      `  <fonts count="3">\n` +
      `    <font><sz val="11"/><name val="Segoe UI"/></font>\n` +
      `    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Segoe UI"/></font>\n` +
      `    <font><b/><sz val="11"/><color rgb="FF000000"/><name val="Segoe UI"/></font>\n` +
      `  </fonts>\n` +
      `  <fills count="4">\n` +
      `    <fill><patternFill patternType="none"/></fill>\n` +
      `    <fill><patternFill patternType="gray125"/></fill>\n` +
      `    <fill><patternFill patternType="solid"><fgColor rgb="FF2E7D4F"/><bgColor indexed="64"/></patternFill></fill>\n` +
      `    <fill><patternFill patternType="solid"><fgColor rgb="FFF2F4F7"/><bgColor indexed="64"/></patternFill></fill>\n` +
      `  </fills>\n` +
      `  <borders count="2">\n` +
      `    <border><left/><right/><top/><bottom/></border>\n` +
      `    <border>\n` +
      `      <left style="thin"><color rgb="FFD9D9D9"/></left>\n` +
      `      <right style="thin"><color rgb="FFD9D9D9"/></right>\n` +
      `      <top style="thin"><color rgb="FFD9D9D9"/></top>\n` +
      `      <bottom style="thin"><color rgb="FFD9D9D9"/></bottom>\n` +
      `    </border>\n` +
      `  </borders>\n` +
      `  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>\n` +
      `  <cellXfs count="8">\n` +
      `    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>\n` +
      `    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>\n` +
      `    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>\n` +
      `    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>\n` +
      `    <xf numFmtId="0" fontId="2" fillId="0" borderId="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>\n` +
      `    <xf numFmtId="0" fontId="2" fillId="0" borderId="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>\n` +
      `    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>\n` +
      `    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>\n` +
      `  </cellXfs>\n` +
      `</styleSheet>`;

    const parts = [
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n`,
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">\n<cols>\n`
    ];
    colWidths.forEach((w, i) => {
      parts.push(`  <col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>\n`);
    });
    parts.push(`</cols>\n<sheetData>\n`);

    let rIdx = 1;
    const addInfoRow = (label, val) => {
      parts.push(
        `  <row r="${rIdx}">\n` +
        `    <c r="A${rIdx}" t="inlineStr" s="4"><is><t xml:space="preserve">${escapeXml(label)}</t></is></c>\n` +
        `    <c r="B${rIdx}" t="inlineStr" s="2"><is><t xml:space="preserve">${escapeXml(val)}</t></is></c>\n` +
        `  </row>\n`
      );
      rIdx++;
    };

    addInfoRow(t("RptCommittee"), infoGara.comitatoProvinciale || "");
    addInfoRow(t("RptOrg"), infoGara.organizzazione || "");
    addInfoRow(t("RptDenom"), infoGara.denominazione || "");
    addInfoRow(t("RptLoc"), infoGara.localita || "");
    addInfoRow(t("RptDate"), infoGara.dataGara || "");
    if (infoGara.sport && infoGara.sport.trim()) {
      addInfoRow(t("RptSport"), formattaNomeSport(infoGara.sport));
    }
    rIdx++;

    const colNames = headers.map((_, c) => getColumnName(c + 1));
    parts.push(`  <row r="${rIdx}">\n`);
    headers.forEach((h, c) => {
      parts.push(`    <c r="${colNames[c]}${rIdx}" t="inlineStr" s="1"><is><t xml:space="preserve">${escapeXml(h)}</t></is></c>\n`);
    });
    parts.push(`  </row>\n`);
    rIdx++;

    dataRows.forEach((row, i) => {
      const isZebra = i % 2 === 1;
      parts.push(`  <row r="${rIdx}">\n`);
      row.forEach((val, c) => {
        const isLeft = c === 3 || c === 4 || c === 5;
        const styleId = isZebra ? (isLeft ? 6 : 7) : (isLeft ? 2 : 3);
        parts.push(`    <c r="${colNames[c]}${rIdx}" t="inlineStr" s="${styleId}"><is><t xml:space="preserve">${escapeXml(val)}</t></is></c>\n`);
      });
      parts.push(`  </row>\n`);
      rIdx++;
    });

    parts.push(`</sheetData>\n</worksheet>`);

    return creaZipBlob([
      { name: "[Content_Types].xml", content: contentTypes },
      { name: "_rels/.rels", content: rootRels },
      { name: "xl/_rels/workbook.xml.rels", content: wbRels },
      { name: "xl/workbook.xml", content: workbookXml },
      { name: "xl/styles.xml", content: stylesXml },
      { name: "xl/worksheets/sheet1.xml", content: parts.join("") }
    ]);
  }

  return { importaFileAtleti, generaXlsxBlob };
})();
