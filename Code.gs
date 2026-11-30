const COURSE_ROUTES = {
  BSS: { category: 'I livello', zonal: true },
  MDG: { category: 'I livello', zonal: true },
  MDS: { category: 'I livello', zonal: true },
  'II LIVELLO': { category: 'II livello', national: true },
  'III LIVELLO': { category: 'III livello', national: true },
  'TUTOR II LIVELLO': { category: 'II livello', national: true, tutor: true },
  'TUTOR III LIVELLO': { category: 'III livello', national: true, tutor: true },
  ADC: { category: 'AdC', zonal: true },
  'FIRST AID': { category: 'First Aid', zonal: true },
  STEAM: { category: 'STEAM', zonal: true },
  'FOIL BASE': { category: 'Foil', zonal: true, specialization: 'Base' },
  'FOIL AVANZATO': { category: 'Foil', zonal: true, specialization: 'Avanzato' },
};

const NATIONAL_PHASES = {
  'PRIMO MODULO': ['Primo modulo', 'Modulo 1'],
  TIROCINIO: ['Tirocinio', 'Tirocini'],
  'SECONDO MODULO': ['Secondo modulo', 'Modulo 2'],
};

const ZONES = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII', 'XIII', 'XIV', 'XV'];
const ROUTING_HEADERS = ['Corso', 'Dal', 'Zona', 'Edizione', 'Fase', 'Cartella Drive'];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Formazione')
    .addItem('Crea cartella', 'creaCartella')
    .addItem('Crea cartella in un altro percorso', 'creaCartellaInAltroPercorso')
    .addItem('Aggiorna riepiloghi eventi', 'aggiornaRiepiloghiEventi')
    .addToUi();
}

function verificaAggiornamentoCalendario() {
  SpreadsheetApp.getActiveSpreadsheet()
    .toast('La versione di prova del codice è attiva.', 'Formazione');
}

function creaCartella() {
  connectEventFolder(false);
}

function creaCartellaInAltroPercorso() {
  connectEventFolder(true);
}

function connectEventFolder(useCustomParent) {
  const ui = SpreadsheetApp.getUi();
  const workbook = SpreadsheetApp.getActiveSpreadsheet();
  try {
    const selection = workbook.getActiveRange();
    if (!selection || workbook.getActiveRangeList().getRanges().length !== 1 ||
        selection.getRow() < 2 || selection.getNumRows() !== 1) {
      throw new Error('Seleziona una sola riga del calendario, sotto le intestazioni.');
    }

    const sheet = selection.getSheet();
    const rowNumber = selection.getRow();
    const columns = courseColumns(sheet);
    if (columns) {
      connectCourseFolder(workbook, sheet, rowNumber, columns, ui, useCustomParent);
      return;
    }
    const initial = readEvent(sheet, rowNumber);
    if (initial.link) {
      workbook.toast('La riga è già collegata alla sua cartella Drive.', 'Formazione');
      return;
    }
    const route = eventRoute(initial, workbook.getSpreadsheetTimeZone(), useCustomParent);
    const isTestSheet = normalize(sheet.getName()) === 'TEST CALENDARIO';
    let customParentId;
    if (!route.year) {
      const instruction = 'Incolla il link o l’ID della cartella Drive in cui archiviare «' + route.segments[0][0] + '».';
      const answer = ui.prompt('Cartella di destinazione', instruction, ui.ButtonSet.OK_CANCEL);
      if (answer.getSelectedButton() !== ui.Button.OK) return;
      customParentId = folderId(answer.getResponseText());
    }

    // I prompt sospendono lo script. Prendi il lock solo dopo la risposta.
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const current = readEvent(sheet, rowNumber);
      if (current.link) {
        workbook.toast('La riga è già collegata alla sua cartella Drive.', 'Formazione');
        return;
      }
      if (current.key !== initial.key) {
        throw new Error('La riga è cambiata. Seleziona di nuovo l’evento e riprova.');
      }

      const parent = customParentId
        ? DriveApp.getFolderById(customParentId)
        : findCalendarRoot(workbook.getId(), route.year, isTestSheet);
      if (parent.isTrashed()) throw new Error('La cartella di destinazione è nel cestino.');

      const folder = route.segments.reduce((parentFolder, names) => findOrCreateFolder(parentFolder, names), parent);
      const url = folder.getUrl();
      current.linkCell.setRichTextValue(SpreadsheetApp.newRichTextValue().setText(url).setLinkUrl(url).build());
      SpreadsheetApp.flush();
      workbook.toast('Cartella collegata al calendario.', 'Formazione');
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    ui.alert('Crea cartella', error.message, ui.ButtonSet.OK);
  }
}

// I codici identificano il corso, indipendentemente dalle date dei singoli moduli.
const COURSE_CODE_TYPES = {
  'I livello': 'I', 'II livello': 'II', 'III livello': 'III', AdC: 'ADC',
  'First Aid': 'FA', STEAM: 'STEAM', Mancino: 'MANCINO', Naufraghi: 'NAUFRAGHI',
};
const COURSE_CODE_PATTERN = /^(20\d{2})-([A-Z]+)-([A-Z]+(?:-[A-Z]+)*)-(\d{3,})$/;
const COURSE_HEADERS = {
  course: 'Corso', start: 'Data inizio', zone: 'Zona', code: 'Codice corso', link: 'Cartella Drive',
};

function courseColumns(sheet) {
  const width = sheet.getLastColumn();
  if (!width) return null;
  const headings = sheet.getRange(1, 1, 1, width).getDisplayValues()[0].map(normalize);
  const hasAutomaticCode = headings.includes('CODICE CORSO');
  const hasManualCode = !hasAutomaticCode && ['MODULO', 'CORSO', 'DATA INIZIO', 'CARTELLA DRIVE']
    .every(header => headings.includes(header));
  if (!hasAutomaticCode && !hasManualCode) return null;
  const columns = { width, manualCode: hasManualCode };
  const fields = hasManualCode ? { ...COURSE_HEADERS, course: 'Modulo', code: 'Corso' } : COURSE_HEADERS;
  Object.entries(fields).forEach(([name, title]) => {
    const key = normalize(title);
    const column = headings.indexOf(key);
    if (column < 0 || column !== headings.lastIndexOf(key)) {
      throw new Error('Nel foglio «' + sheet.getName() + '» serve una sola colonna «' + title + '».');
    }
    columns[name] = column + 1;
  });
  const eventHeader = name => headings.indexOf(normalize(name)) + 1;
  columns.activity = eventHeader('Attività');
  columns.expenses = eventHeader('Totale spese');
  columns.end = eventHeader('Data fine');
  columns.location = eventHeader('Sede o modalità');
  return columns;
}

function readCourseRow(sheet, row, columns) {
  const cells = sheet.getRange(row, 1, 1, columns.width).getValues()[0];
  const course = String(cells[columns.course - 1]).trim();
  const start = cells[columns.start - 1];
  const zone = cells[columns.zone - 1];
  const codeText = String(cells[columns.code - 1]).trim();
  const code = normalize(codeText);
  const link = String(cells[columns.link - 1]).trim();
  const end = columns.end ? cells[columns.end - 1] : '';
  const location = columns.location ? cells[columns.location - 1] : '';
  return { course, start, end, zone, location, code, codeText, link,
    key: JSON.stringify([course, start, end, zone, location, codeText, link]) };
}

function courseIdentity(event, manual) {
  const label = normalize(event.course).split(/\s+[-–—]\s+/)[0].replace(/^BS\s*&\s*S$/, 'BSS');
  if (!label) throw new Error('Compila il tipo di corso o modulo.');
  const datedCourse = /^(II LIVELLO|III LIVELLO)\s+(\d{2,4}\s*[-–—/]\s*\d{2,4})$/.exec(label);
  const level = /^LIV ([123])\s/.exec(label);
  const levelRoutes = { '1': 'BSS', '2': 'II LIVELLO', '3': 'III LIVELLO' };
  const routeKey = datedCourse ? datedCourse[1] :
    level ? levelRoutes[level[1]] : label === 'ESAME I LIVELLO' ? 'BSS' : label;
  const route = COURSE_ROUTES[routeKey];
  if (label === 'TUTOR' && !manual) {
    throw new Error('Scegli Tutor II livello oppure Tutor III livello.');
  }
  let zone = 'NAZ';
  let names = [];
  if (route && route.zonal) {
    if (manual && !String(event.zone).trim()) {
      zone = 'ND';
    } else {
      names = zoneNames(event.zone);
      zone = names[1];
    }
  }
  const type = route && route.specialization
    ? (route.specialization === 'Base' ? 'FOILB' : 'FOILA')
    : COURSE_CODE_TYPES[route ? route.category : event.course] ||
      (label === 'MANCINO' || label === 'NAUFRAGHI' ? label : 'ALTRO');
  const period = datedCourse ? nationalEdition(datedCourse[2].replace(/^\d{2}(?=\s*[-–—/])/, (shortYear => '20' + shortYear))) : null;
  return { route, type, zone, names, period };
}

function registeredCourseLinks(workbook, ownSheet) {
  const links = new Map();
  const testing = normalize(ownSheet.getName()) === 'TEST CALENDARIO';
  workbook.getSheets().forEach(sheet => {
    if ((normalize(sheet.getName()) === 'TEST CALENDARIO') !== testing) return;
    const count = sheet.getLastRow() - 1;
    if (count < 1) return;
    const columns = courseColumns(sheet);
    if (!columns) return;
    const codes = sheet.getRange(2, columns.code, count, 1).getValues();
    const urls = sheet.getRange(2, columns.link, count, 1).getValues();
    codes.forEach(([value], i) => {
      const code = normalize(value);
      const url = String(urls[i][0]).trim();
      if (!code || !url) return;
      if (!links.has(code)) links.set(code, new Set());
      links.get(code).add(url);
    });
  });
  return links;
}

function courseMatchesCode(code, identity) {
  const parts = COURSE_CODE_PATTERN.exec(code);
  return Boolean(parts && parts[2] === identity.type &&
    (parts[3] === identity.zone || (identity.route?.zonal && parts[3] === 'ND')) &&
    (!identity.period || parts[1] === String(identity.period.start)));
}

function connectCourseFolder(workbook, sheet, row, columns, ui, manual) {
  const initial = readCourseRow(sheet, row, columns);
  if (columns.manualCode && (!initial.course || !initial.code)) {
    throw new Error('Scegli il Modulo e inserisci il codice del corso nella colonna Corso.');
  }
  if (columns.manualCode) folderName(initial.codeText);
  const links = registeredCourseLinks(workbook, sheet);
  let code = initial.code;
  const reuseManualCode = columns.manualCode && links.has(code);
  const identity = reuseManualCode ? {} : courseIdentity(initial, manual);
  if (!code && !initial.link && !manual) {
    const options = [...links.keys()].filter(value => courseMatchesCode(value, identity)).sort().reverse();
    if (options.length) {
      const answer = ui.prompt('Codice corso',
        'Per collegare il modulo, incolla un codice esistente. Scrivi NUOVO se inizi un altro corso.\n\n' +
        options.slice(0, 12).join('\n'), ui.ButtonSet.OK_CANCEL);
      if (answer.getSelectedButton() !== ui.Button.OK) return;
      const choice = normalize(answer.getResponseText());
      if (choice !== 'NUOVO') {
        if (!options.includes(choice)) throw new Error('Scegli un codice esistente oppure scrivi NUOVO.');
        code = choice;
      }
    }
  }
  if (code && !columns.manualCode && !courseMatchesCode(code, identity)) {
    throw new Error('Il Codice corso non corrisponde al tipo di corso, alla Zona o all’edizione.');
  }

  const alreadyLinked = initial.link || (code && links.has(code));
  let period = identity.period;
  let customParent;
  if (!alreadyLinked) {
    if (identity.route?.national && !period) {
      const answer = ui.prompt('Edizione del corso',
        'Indica gli anni dell’intero corso, per esempio 2026-2027.', ui.ButtonSet.OK_CANCEL);
      if (answer.getSelectedButton() !== ui.Button.OK) return;
      period = nationalEdition(answer.getResponseText().trim());
    }
    if (manual || !identity.route) {
      const answer = ui.prompt('Cartella di destinazione',
        'Incolla il link della cartella in cui creare la cartella del corso.', ui.ButtonSet.OK_CANCEL);
      if (answer.getSelectedButton() !== ui.Button.OK) return;
      customParent = folderId(answer.getResponseText());
    }
  }
  const codeYear = COURSE_CODE_PATTERN.exec(code)?.[1];
  const eventYear = isDate(initial.start)
    ? Utilities.formatDate(initial.start, workbook.getSpreadsheetTimeZone(), 'yyyy') : '';
  const year = period ? String(period.start) : (columns.manualCode ? eventYear : codeYear || eventYear);
  if (!alreadyLinked && !year) throw new Error('Compila Data inizio per individuare la cartella del corso.');
  if (!columns.manualCode && codeYear && year !== codeYear) throw new Error('Gli anni non corrispondono al Codice corso.');

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    // Rileggi riga e intestazioni dopo i prompt, che sospendono lo script.
    const currentColumns = courseColumns(sheet);
    const current = currentColumns && readCourseRow(sheet, row, currentColumns);
    if (!current || currentColumns.manualCode !== columns.manualCode || current.key !== initial.key) {
      throw new Error('La riga è cambiata. Seleziona di nuovo l’evento e riprova.');
    }
    const currentLinks = registeredCourseLinks(workbook, sheet);
    const candidates = code ? new Set(currentLinks.get(code)) : new Set();
    if (current.link) candidates.add(current.link);
    if (candidates.size > 1) throw new Error('Alcune righe con questo codice hanno link Drive diversi.');
    let url = candidates.values().next().value;
    if (!code && identity.route?.national) {
      const sameEdition = [...currentLinks.keys()].filter(value =>
        value.startsWith(year + '-' + identity.type + '-NAZ-'));
      if (sameEdition.length) {
        throw new Error('Esiste già un codice per questo livello e anno. Usa ' + sameEdition.join(' oppure ') + '.');
      }
    }

    const testing = normalize(sheet.getName()) === 'TEST CALENDARIO';
    if (!code) {
      const prefix = [year, identity.type, identity.zone].join('-') + '-';
      const props = PropertiesService.getDocumentProperties();
      const key = 'formazione.codice.' + (testing ? 'test.' : '') + prefix;
      let sequence = Number(props.getProperty(key)) || 0;
      currentLinks.forEach((_, existing) => {
        if (COURSE_CODE_PATTERN.test(existing) && existing.startsWith(prefix)) {
          sequence = Math.max(sequence, Number(existing.slice(prefix.length)));
        }
      });
      sequence++;
      code = prefix + String(sequence).padStart(3, '0');
      props.setProperty(key, String(sequence));
    }

    const savedCode = columns.manualCode ? initial.codeText : code;
    if (!url) {
      if (reuseManualCode || (identity.route?.national && !period && !customParent)) {
        throw new Error('Il collegamento del corso è cambiato. Riprova dalla riga selezionata.');
      }
      const root = customParent ? DriveApp.getFolderById(customParent) :
        findCalendarRoot(workbook.getId(), year, testing);
      if (root.isTrashed()) throw new Error('La cartella di destinazione è nel cestino.');
      const route = identity.route;
      const segments = customParent ? [[savedCode]] :
        (route.national ? [[route.category], [
          ...(currentColumns.activity && currentColumns.expenses ? [savedCode] : []),
          period.label, 'Corso ' + period.label, period.shortLabel,
        ]] :
          [[route.category], identity.names, ...(route.specialization ? [[route.specialization]] : []), [savedCode]]);
      // Conserva il codice sulla riga anche se Drive richiede un nuovo tentativo.
      if (!columns.manualCode) sheet.getRange(row, currentColumns.code).setValue(savedCode);
      SpreadsheetApp.flush();
      url = segments.reduce((parent, names) => findOrCreateFolder(parent, names), root).getUrl();
    } else if (!columns.manualCode) {
      sheet.getRange(row, currentColumns.code).setValue(savedCode);
    }
    sheet.getRange(row, currentColumns.link)
      .setRichTextValue(SpreadsheetApp.newRichTextValue().setText(url).setLinkUrl(url).build());
    SpreadsheetApp.flush();
    if (currentColumns.activity && currentColumns.expenses) {
      const courseFolder = DriveApp.getFolderById(folderId(url));
      setupEvent(workbook, sheet, row, currentColumns, current, savedCode, courseFolder);
      workbook.toast('Cartella del modulo e scheda evento collegate al corso ' + savedCode + '.', 'Formazione');
    } else {
      workbook.toast('Cartella collegata al corso ' + savedCode + '.', 'Formazione');
    }
  } finally {
    lock.releaseLock();
  }
}

function readEvent(sheet, rowNumber) {
  const width = sheet.getLastColumn();
  const headings = sheet.getRange(1, 1, 1, width).getDisplayValues()[0].map(normalize);
  const indexes = ROUTING_HEADERS.map(header => {
    const key = normalize(header);
    const index = headings.indexOf(key);
    if (index === -1 || index !== headings.lastIndexOf(key)) {
      throw new Error('Nel foglio selezionato serve una sola colonna «' + header + '».');
    }
    return index;
  });
  const cells = sheet.getRange(rowNumber, 1, 1, width).getValues()[0];
  const [course, start, zone, edition, phase, link] = indexes.map(index => cells[index]);
  return {
    course: String(course).trim(),
    start,
    zone,
    edition: String(edition).trim(),
    phase,
    link,
    linkCell: sheet.getRange(rowNumber, indexes[5] + 1),
    key: JSON.stringify([course, start, zone, edition, phase]),
  };
}

function eventRoute(event, timeZone, useCustomParent) {
  const course = normalize(event.course).replace(/^BS\s*&\s*S$/, 'BSS');
  if (!course) throw new Error('Compila la colonna Corso.');
  if (course === 'TUTOR' && !useCustomParent) {
    throw new Error('In Corso indica Tutor II livello oppure Tutor III livello.');
  }
  const route = COURSE_ROUTES[course];
  if (useCustomParent || !route) {
    const date = isDate(event.start) ? Utilities.formatDate(event.start, timeZone, 'yyyy-MM-dd') : '';
    const name = event.edition || (date ? event.course + ' - ' + date : '');
    return { segments: [[folderName(name)]] };
  }
  if (route.national) {
    const edition = nationalEdition(event.edition);
    const phase = route.tutor ? NATIONAL_PHASES.TIROCINIO : NATIONAL_PHASES[normalize(event.phase)];
    if (!phase) throw new Error('Scegli Primo modulo, Tirocinio o Secondo modulo nella colonna Fase.');
    return {
      year: edition.start,
      segments: [[route.category], [edition.label, 'Corso ' + edition.label, edition.shortLabel], phase],
    };
  }
  if (!isDate(event.start)) throw new Error('Inserisci una data valida nella colonna Dal.');
  const segments = [[route.category], zoneNames(event.zone)];
  if (route.specialization) segments.push([route.specialization]);
  segments.push([folderName(event.edition)]);
  return { year: Utilities.formatDate(event.start, timeZone, 'yyyy'), segments };
}

function nationalEdition(value) {
  const match = /^(20\d{2})\s*[-–—/]\s*(20\d{2}|\d{2})$/.exec(value);
  if (!match) throw new Error('Per II e III livello indica l’Edizione, per esempio 2026-2027.');
  const start = Number(match[1]);
  const end = Number(match[2].length === 2 ? '20' + match[2] : match[2]);
  if (end !== start && end !== start + 1) {
    throw new Error('L’Edizione deve indicare lo stesso anno o due anni consecutivi.');
  }
  return { start, label: start + '-' + end, shortLabel: String(start).slice(-2) + '-' + String(end).slice(-2) };
}

function zoneNames(value) {
  const parts = normalize(value).replace(/\bZON[AE]\b/g, '').trim().split(/\s*[-–—/+,]\s*/);
  const numbers = parts.map(part => /^\d+$/.test(part) ? Number(part) : ZONES.indexOf(part) + 1);
  if (numbers.some(number => number < 1 || number > ZONES.length)) {
    throw new Error('Compila Zona, per esempio IV oppure VI-VII.');
  }
  const sorted = [...new Set(numbers)].sort((left, right) => left - right);
  const roman = sorted.map(number => ZONES[number - 1]).join('-');
  return ['Zona ' + roman, roman, sorted.join('-'), roman + ' Zona'];
}

function findOrCreateFolder(parent, names) {
  return findFolder(parent, names) || parent.createFolder(names[0]);
}

function findFolder(parent, names) {
  return findUniqueFolder(parent.getFolders(), names, 'dentro «' + parent.getName() + '»');
}

function findUniqueFolder(folders, names, location) {
  const acceptedNames = new Set(names.map(normalize));
  let match = null;
  while (folders.hasNext()) {
    const folder = folders.next();
    if (folder.isTrashed() || !acceptedNames.has(normalize(folder.getName()))) continue;
    if (match) throw new Error('Più cartelle corrispondono a «' + names[0] + '» ' + location + '.');
    match = folder;
  }
  return match;
}

function findCalendarRoot(spreadsheetId, year, isTestSheet) {
  const file = DriveApp.getFileById(spreadsheetId);
  const formation = findUniqueFolder(file.getParents(), ['Formazione'], 'tra le cartelle del calendario');
  const calendarYear = formation && findParent(formation, name => /^20\d{2}$/.test(name));

  if (calendarYear) {
    if (!isTestSheet && normalize(calendarYear.getName()) === String(year)) return formation;

    const archive = findParent(calendarYear, () => true);
    const targetYear = isTestSheet ? '2027' : String(year);
    const yearFolder = normalize(calendarYear.getName()) === targetYear
      ? calendarYear
      : archive && findFolder(archive, [targetYear]);
    const destination = isTestSheet ? 'TEST Calendario FIV' : 'Formazione';
    const root = yearFolder && findFolder(yearFolder, [destination]);
    if (root) return root;
  }

  if (isTestSheet) throw new Error('Non trovo la cartella di prova 2027 / TEST Calendario FIV.');

  // Riusa le impostazioni dei calendari già configurati che sono stati spostati.
  const savedRoot = PropertiesService.getDocumentProperties().getProperty('formazione.drive.' + year);
  if (savedRoot) {
    const previous = DriveApp.getFolderById(savedRoot);
    if (normalize(previous.getName()) === 'FORMAZIONE' && findParent(previous, name => name === String(year))) {
      return previous;
    }
  }
  throw new Error('Non trovo ' + year + ' / Formazione. Per scegliere la destinazione usa «Crea cartella in un altro percorso».');
}

function findParent(folder, matchesName) {
  const parents = folder.getParents();
  let match = null;
  while (parents.hasNext()) {
    const parent = parents.next();
    if (parent.isTrashed() || !matchesName(normalize(parent.getName()))) continue;
    if (match) throw new Error('La cartella «' + folder.getName() + '» ha più cartelle superiori compatibili.');
    match = parent;
  }
  return match;
}

function folderName(value) {
  const name = String(value).trim().replace(/\s+/g, ' ');
  if (!name || /[\\/]/.test(name) || name === '.' || name === '..') {
    throw new Error('Indica in Edizione il nome della cartella, senza barre.');
  }
  return name;
}

function folderId(value) {
  const input = value.trim();
  const url = /^https:\/\/drive\.google\.com\/(?:drive\/(?:u\/\d+\/)?)?folders\/([\w-]+)(?:[/?#].*)?$/.exec(input);
  if (url) return url[1];
  if (/^[\w-]{10,}$/.test(input)) return input;
  throw new Error('Incolla un link a una cartella Google Drive o il suo ID.');
}

function isDate(value) {
  return value instanceof Date && !Number.isNaN(value.getTime());
}

function normalize(value) {
  return String(value).normalize('NFKC').trim().replace(/\s+/g, ' ').toUpperCase();
}

const EVENT_SYNC_HANDLER = 'aggiornaRiepiloghiEventiAutomatico';
const EVENT_SYNC_CALENDAR = 'formazione.eventi.calendario';
const EVENT_SYNC_TRIGGER = 'formazione.eventi.trigger';
const EVENT_SHEETS = { activities: 'Attività', expenses: 'Spese docenti', summary: 'Riepilogo' };
const ACTIVITY_MODELS_SHEET = 'Modelli attività';
const DEFAULT_ACTIVITY_MODEL = [
  ['Tutti', 'Hotel', 'Richiesta disponibilità'],
  ['Tutti', 'Hotel', 'Conferma'],
  ['Tutti', 'Hotel', 'Pagamento anticipo'],
  ['Tutti', 'Hotel', 'Richiesta RIF'],
  ['Tutti', 'Hotel', 'Ricevuta fattura'],
  ['Tutti', 'Convocazione', 'Invio convocazione'],
  ['Tutti', 'Contratti', 'Compilazione scheda adempimento'],
  ['Tutti', 'Contratti', 'Invio a Motta'],
];
const EURO_FORMAT = '"€" #,##0.00';

function setupEvent(workbook, calendar, row, columns, event, code, courseFolder) {
  const activity = calendar.getRange(row, columns.activity);
  const link = activity.getRichTextValue()?.getLinkUrl();
  let eventBook;
  if (link) {
    const id = eventSpreadsheetId(link);
    if (!id) throw new Error('La cella Attività contiene un link che non è una scheda Google Fogli.');
    eventBook = SpreadsheetApp.openById(id);
  } else {
    if (activity.getValue() !== '' || (activity.getNote() && !activity.getNote().startsWith('evento:'))) {
      throw new Error('La cella Attività contiene già informazioni. Libera la cella per creare la scheda.');
    }
    if (courseFolder.isTrashed()) throw new Error('La cartella del corso è nel cestino.');
    const tz = workbook.getSpreadsheetTimeZone();
    let state = readEventSetup(activity);
    if (!state) {
      const date = isDate(event.start) ? ' – ' + Utilities.formatDate(event.start, tz, 'yyyy-MM-dd') : '';
      const baseName = event.course + date;
      const used = findFolder(courseFolder, [baseName]);
      const folder = used ? baseName + ' – ' + Utilities.getUuid().slice(0, 8) : baseName;
      state = { folder, course: courseFolder.getId() };
      saveEventSetup(activity, state);
    } else if (state.course !== courseFolder.getId()) {
      throw new Error('La cartella del corso è cambiata mentre preparavi la scheda evento.');
    }
    const moduleFolder = findOrCreateFolder(courseFolder, [state.folder]);
    if (state.spreadsheet) {
      eventBook = SpreadsheetApp.openById(state.spreadsheet);
    } else {
      eventBook = SpreadsheetApp.create('Scheda evento – ' + code + ' – ' + state.folder);
      state.spreadsheet = eventBook.getId();
      saveEventSetup(activity, state);
    }
    initializeEventSpreadsheet(eventBook, workbook, event, code);
    const file = DriveApp.getFileById(eventBook.getId());
    const parents = file.getParents();
    let stored = false;
    while (parents.hasNext()) stored = parents.next().getId() === moduleFolder.getId() || stored;
    if (!stored) file.moveTo(moduleFolder);
  }

  syncEventDates(calendar, row, columns, eventBook);
  writeEventSummary(calendar, row, columns, eventBook);
  SpreadsheetApp.flush();
  if (activity.getNote().startsWith('evento:')) activity.clearNote();
  ensureEventSync(workbook, [eventBook.getId()]);
}

function readEventSetup(cell) {
  const note = cell.getNote();
  return note.startsWith('evento:') ? JSON.parse(note.slice('evento:'.length)) : null;
}

function saveEventSetup(cell, state) {
  cell.setNote('evento:' + JSON.stringify(state));
  SpreadsheetApp.flush();
}

function initializeEventSpreadsheet(book, workbook, event, code) {
  book.setSpreadsheetLocale(workbook.getSpreadsheetLocale());
  book.setSpreadsheetTimeZone(workbook.getSpreadsheetTimeZone());
  const activity = book.getSheetByName(EVENT_SHEETS.activities) ||
    (book.getSheets().length === 1 && book.getSheets()[0].getLastRow() === 0
      ? book.getSheets()[0].setName(EVENT_SHEETS.activities) : book.insertSheet(EVENT_SHEETS.activities));
  const summary = book.getSheetByName(EVENT_SHEETS.summary) || book.insertSheet(EVENT_SHEETS.summary);

  if (!activity.getLastRow()) {
    const tasks = activityDefaults(workbook, event.course);
    const rows = [['Categoria', 'Attività', 'Completata', 'Note'],
      ...tasks.map(([category, task]) => [safeCellText(category), safeCellText(task), false, ''])];
    if (rows.length > activity.getMaxRows()) {
      activity.insertRowsAfter(activity.getMaxRows(), rows.length - activity.getMaxRows());
    }
    activity.getRange(1, 1, rows.length, 4).setValues(rows);
  }
  const layout = eventActivityColumns(activity);
  ensureEventActivityColors(activity, book.getSpreadsheetLocale());
  const header = activity.getRange(1, 1, 1, layout.width);
  header.setFontWeight('bold').setBackground('#e8eef5');
  activity.setFrozenRows(1);
  if (layout.category) activity.setColumnWidth(layout.category, 150);
  activity.setColumnWidth(layout.task, 360);
  activity.setColumnWidth(layout.status, 112);
  activity.getRange(2, layout.status, activity.getMaxRows() - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireCheckbox().setAllowInvalid(false).build());
  if (!summary.getLastRow()) {
    eventTableHeader(summary, ['Riepilogo evento', 'Valore'], [180, 350]);
  }
  if (summary.getLastRow() < 2) {
    summary.getRange(2, 1, 9, 2).setValues([
      ['Totale spese', ''], ['Attività totali', ''], ['Attività completate', ''],
      ['Modulo', safeCellText(event.course)], ['Corso', safeCellText(code)],
      ['Data inizio', isDate(event.start) ? event.start : ''], ['Data fine', isDate(event.end) ? event.end : ''],
      ['Zona', safeCellText(event.zone)], ['Sede o modalità', safeCellText(event.location)],
    ]);
  }
  const taskColumn = activity.getRange(1, layout.task).getA1Notation().slice(0, -1);
  const statusColumn = activity.getRange(1, layout.status).getA1Notation().slice(0, -1);
  const tasks = "'Attività'!" + taskColumn + '2:' + taskColumn;
  const statuses = "'Attività'!" + statusColumn + '2:' + statusColumn;
  const formulas = [
    `=SUMPRODUCT(--(LEN(TRIM(${tasks}))>0))`,
    `=SUMPRODUCT((LEN(TRIM(${tasks}))>0)*(${statuses}=TRUE))`,
  ];
  formulas.forEach((formula, index) => {
    const cell = summary.getRange(index + 3, 2);
    if (cell.isBlank()) cell.setFormula(formula);
  });
  ensureFacultyCosts(book, event.course);
  summary.getRange(7, 2, 2, 1).setNumberFormat('dd/mm/yyyy')
    .setNote('Modifica questa data nel calendario centrale per aggiornare durata e compensi.');
  SpreadsheetApp.flush();
}

function activityDefaults(workbook, module) {
  const model = workbook.getSheetByName(ACTIVITY_MODELS_SHEET) || workbook.insertSheet(ACTIVITY_MODELS_SHEET);
  if (!model.getLastRow()) {
    const rows = [['Modulo', 'Categoria', 'Attività'], ...DEFAULT_ACTIVITY_MODEL];
    model.getRange(1, 1, rows.length, 3).setValues(rows);
    eventTableHeader(model, rows[0], [230, 170, 320]);
    model.getRange(1, 1).setNote(
      'Tutti indica il modello comune. Il nome esatto di un modulo definisce un modello specifico. ' +
      'LIV 1 BSS e LIV 1 MDG partono vuoti, salvo un modello specifico.');
  }
  const size = model.getLastRow() - 1;
  if (size < 1) return [];
  const key = normalize(module);
  const rows = model.getRange(2, 1, size, 3).getDisplayValues()
    .filter(([, category, task]) => category.trim() && task.trim());
  const specific = rows.filter(([name]) => normalize(name) === key);
  const excluded = /^(?:LIV 1 )?(?:BSS|BS\s*&\s*S|MDG)$/.test(key);
  const selected = specific.length || excluded ? specific : rows.filter(([name]) => normalize(name) === 'TUTTI');
  return selected.map(([, category, task]) => [category.trim(), task.trim()]);
}

function eventActivityColumns(sheet) {
  const width = sheet.getLastColumn();
  const headers = width ? sheet.getRange(1, 1, 1, width).getDisplayValues()[0].map(normalize) : [];
  const task = headers.indexOf('ATTIVITÀ') + 1;
  const status = headers.indexOf('COMPLETATA') + 1;
  if (!task || !status) throw new Error('Nel foglio Attività servono le colonne Attività e Completata.');
  return { width, task, status, category: headers.indexOf('CATEGORIA') + 1 };
}

const ACTIVITY_COLOR_MARKER = 'Calendario Formazione: categoria';
const ACTIVITY_BASE_COLORS = [["HOTEL","#d5eafa"],["CONVOCAZIONE","#d8efde"],["CONTRATTI","#e9ddf7"],["ALTRO","#fdebc2"]];
const ACTIVITY_EXTRA_COLORS = ["#f9dce4","#fbe0c9","#dbefed","#e1e9f9","#eaf0ca","#eadff2","#f2eadf","#d9e8e5"];

function eventCategoryColorRules(column, sep) {
  const current = 'UPPER(TRIM($' + column + '2))';
  const source = 'ARRAYFORMULA(UPPER(TRIM($' + column + '$2:$' + column + ')))';
  const known = '"^(' + ACTIVITY_BASE_COLORS.map(([name]) => name).join('|') + ')$"';
  const others = 'UNIQUE(FILTER(' + source + sep + source + '<>""' + sep +
    'NOT(REGEXMATCH(' + source + sep + known + '))))';
  const match = 'MOD(MATCH(' + current + sep + others + sep + '0)-1' + sep +
    ACTIVITY_EXTRA_COLORS.length + ')';
  const mark = '* (N("' + ACTIVITY_COLOR_MARKER + '")=0)';
  const fixed = ACTIVITY_BASE_COLORS.map(([name, color]) => ({
    formula: '=(' + current + '="' + name + '")' + mark + '>0', color,
  }));
  const custom = ACTIVITY_EXTRA_COLORS.map((color, i) => ({
    formula: '=IF(' + current + '=""' + sep + 'FALSE' + sep + 'IFERROR((' + match + '=' + i + ')' +
      mark + '>0' + sep + 'FALSE))',
    color,
  }));
  return fixed.concat(custom);
}

function ensureEventActivityColors(activity, locale) {
  const layout = eventActivityColumns(activity);
  if (!layout.category) return;
  const existing = activity.getConditionalFormatRules();
  if (existing.some(rule => rule.getBooleanCondition()?.getCriteriaValues().some(
    value => String(value).includes(ACTIVITY_COLOR_MARKER)))) return;
  const headers = activity.getRange(1, 1, 1, layout.width).getDisplayValues()[0].map(normalize);
  const tableWidth = Math.max(layout.category, layout.task, layout.status, headers.indexOf('NOTE') + 1);
  if (activity.getMaxRows() <= 1) return;
  const data = activity.getRange(2, 1, activity.getMaxRows() - 1, tableWidth);
  const column = activity.getRange(1, layout.category).getA1Notation().slice(0, -1);
  const sep = locale.toLowerCase().startsWith('it') ? ';' : ',';
  const colors = eventCategoryColorRules(column, sep).map(({ formula, color }) =>
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(formula).setBackground(color)
      .setRanges([data]).build());
  activity.setConditionalFormatRules([...existing, ...colors]);
}

function activitySummaryLines(sheet) {
  const columns = eventActivityColumns(sheet);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const grouped = new Map();
  sheet.getRange(2, 1, lastRow - 1, columns.width).getValues().forEach(row => {
    if (!String(row[columns.task - 1]).trim()) return;
    const category = String(columns.category ? row[columns.category - 1] : '').trim()
      .replace(/\s+/g, ' ') || 'Altro';
    const key = normalize(category);
    if (!grouped.has(key)) grouped.set(key, { category, icons: [] });
    grouped.get(key).icons.push(row[columns.status - 1] === true ? '☑' : '☐');
  });
  return [...grouped.values()].map(({ category, icons }) => category + ' · ' + icons.join(' '));
}

function safeCellText(value) {
  const text = String(value == null ? '' : value);
  return text.startsWith('=') ? "'" + text : text;
}

function eventTableHeader(sheet, labels, widths) {
  sheet.getRange(1, 1, 1, labels.length).setValues([labels])
    .setFontWeight('bold').setBackground('#e8eef5');
  sheet.setFrozenRows(1);
  widths.forEach((width, index) => sheet.setColumnWidth(index + 1, width));
}

function eventSpreadsheetId(url) {
  const match = /^https:\/\/docs\.google\.com\/spreadsheets\/d\/([\w-]+)(?:[/?#]|$)/.exec(url || '');
  return match ? match[1] : null;
}

function syncEventDates(calendar, row, columns, book) {
  if (!columns.start || !columns.end) return;
  const firstColumn = Math.min(columns.start, columns.end);
  const width = Math.abs(columns.start - columns.end) + 1;
  const [values] = calendar.getRange(row, firstColumn, 1, width).getValues();
  const start = values[columns.start - firstColumn];
  const end = values[columns.end - firstColumn];
  if (!isDate(start) || !isDate(end) || end < start) return;
  const summary = book.getSheetByName(EVENT_SHEETS.summary);
  if (!summary) return;
  const dates = summary.getRange('B7:B8');
  const [[previousStart], [previousEnd]] = dates.getValues();
  if (!isDate(previousStart) || !isDate(previousEnd) ||
      previousStart.getTime() !== start.getTime() || previousEnd.getTime() !== end.getTime()) {
    dates.setValues([[start], [end]]).setNumberFormat('dd/mm/yyyy');
    SpreadsheetApp.flush();
  }
}

function writeEventSummary(sheet, row, columns, book, requireExistingLink) {
  const summary = book.getSheetByName(EVENT_SHEETS.summary);
  if (!summary) throw new Error('Nella scheda evento manca il foglio Riepilogo.');
  const total = summary.getRange('B2').getValue();
  if (!Number.isFinite(total)) {
    throw new Error('Controlla il totale spese nel foglio Riepilogo della scheda evento.');
  }
  const activity = book.getSheetByName(EVENT_SHEETS.activities);
  if (!activity) throw new Error('Nella scheda evento manca il foglio Attività.');
  const cell = sheet.getRange(row, columns.activity);
  const lines = activitySummaryLines(activity);
  const label = lines.length ? lines.join('\n') : 'Scheda evento';
  const url = book.getUrl().split('#')[0] + '#gid=' + activity.getSheetId();
  const current = cell.getRichTextValue();
  if (requireExistingLink && eventSpreadsheetId(current?.getLinkUrl()) !== book.getId()) return false;
  if (current?.getText() !== label || current?.getLinkUrl() !== url) {
    cell.setRichTextValue(SpreadsheetApp.newRichTextValue().setText(label).setLinkUrl(url).build()).setWrap(true);
  }
  const expense = sheet.getRange(row, columns.expenses);
  let display = total;
  if (book.getSheetByName(EVENT_SHEETS.expenses)) {
    const [[contracts], [expenses]] = summary.getRange('B11:B12').getValues();
    if (![contracts, expenses].every(Number.isFinite)) {
      throw new Error('Controlla i totali di contratti e spese nella scheda evento.');
    }
    display = 'Contratti: ' + facultyEuro(contracts) + '\nSpese: ' + facultyEuro(expenses) +
      '\nTOT: ' + facultyEuro(contracts + expenses);
  }
  if (expense.getValue() !== display) expense.setValue(display);
  if (typeof display === 'string') expense.setWrap(true);
  return true;
}

const EVENT_REQUEST_HANDLER = 'aggiornaRichiesteEventiAutomatico';
const EVENT_EDIT_HANDLER = 'aggiornaSuModificaSchedaEvento';
const EVENT_TRIGGER_LIMIT = 20;
const EVENT_LAST_FULL_REFRESH = 'formazione.eventi.ultimoRiepilogo';
const EVENT_REFRESH_MARKER = 'Aggiorna le spunte e il totale delle spese nel calendario centrale.';

function ensureEventSync(workbook, eventIds, reconcile) {
  const settings = PropertiesService.getScriptProperties();
  const user = PropertiesService.getUserProperties();
  settings.setProperty(EVENT_SYNC_CALENDAR, workbook.getId());
  const owner = settings.getProperty(EVENT_SYNC_TRIGGER);
  if (owner && owner !== user.getProperty(EVENT_SYNC_TRIGGER)) return;
  const triggers = ScriptApp.getProjectTriggers();
  const existing = triggers.find(trigger => trigger.getHandlerFunction() === EVENT_REQUEST_HANDLER);
  const trigger = existing || ScriptApp.newTrigger(EVENT_REQUEST_HANDLER).timeBased().everyMinutes(1).create();
  const triggerId = trigger.getUniqueId();
  user.setProperty(EVENT_SYNC_TRIGGER, triggerId);
  settings.setProperty(EVENT_SYNC_TRIGGER, triggerId);
  const installed = new Set();
  let removed = 0;
  triggers.forEach(item => {
    const handler = item.getHandlerFunction();
    if (handler === EVENT_SYNC_HANDLER) {
      ScriptApp.deleteTrigger(item);
      removed++;
    } else if (handler === EVENT_EDIT_HANDLER) {
      const sourceId = item.getTriggerSourceId();
      if ((reconcile && !eventIds.has(sourceId)) || installed.has(sourceId)) {
        ScriptApp.deleteTrigger(item);
        removed++;
      } else {
        installed.add(sourceId);
      }
    }
  });
  let slots = EVENT_TRIGGER_LIMIT - triggers.length + removed - (existing ? 0 : 1);
  for (const id of eventIds) {
    if (installed.has(id)) continue;
    if (slots < 1) break;
    try {
      ScriptApp.newTrigger(EVENT_EDIT_HANDLER).forSpreadsheet(id).onEdit().create();
      installed.add(id);
      slots--;
    } catch (error) {
      console.warn('Aggiornamento su modifica non attivato per una scheda: ' + error.message);
      // Il timer già attivo continuerà a leggere la scheda.
    }
  }
}

function aggiornaSuModificaSchedaEvento(event) {
  if (!event?.range || !event.source) return;
  const range = event.range;
  const tab = range.getSheet().getName();
  const editableTab = [EVENT_SHEETS.activities, EVENT_SHEETS.expenses, 'Spese', 'Spese precedenti'].includes(tab);
  const eventDates = tab === EVENT_SHEETS.summary &&
    range.getColumn() <= 2 && range.getLastColumn() >= 2 &&
    range.getRow() <= 8 && range.getLastRow() >= 7;
  if (!editableTab && !eventDates) return;
  const calendarId = PropertiesService.getScriptProperties().getProperty(EVENT_SYNC_CALENDAR);
  if (!calendarId) return;
  SpreadsheetApp.flush();
  refreshEventSummaries(SpreadsheetApp.openById(calendarId), event.source.getId());
}

function aggiornaRiepiloghiEventi() {
  const workbook = SpreadsheetApp.getActiveSpreadsheet();
  const count = refreshEventSummaries(workbook, '', true);
  workbook.toast(count + ' schede aggiornate.', 'Formazione');
}

function aggiornaRiepiloghiEventiAutomatico() {
  const id = PropertiesService.getScriptProperties().getProperty(EVENT_SYNC_CALENDAR) ||
    PropertiesService.getDocumentProperties()?.getProperty(EVENT_SYNC_CALENDAR);
  if (id) refreshEventSummaries(SpreadsheetApp.openById(id));
}

function aggiornaRichiesteEventiAutomatico() {
  const settings = PropertiesService.getScriptProperties();
  const id = settings.getProperty(EVENT_SYNC_CALENDAR);
  if (!id) return;
  const now = Date.now();
  if (now - Number(settings.getProperty(EVENT_LAST_FULL_REFRESH) || 0) < 15 * 60 * 1000) return;
  refreshEventSummaries(SpreadsheetApp.openById(id));
  settings.setProperty(EVENT_LAST_FULL_REFRESH, String(now));
}

function removeEventRefreshCheckbox(book) {
  const activity = book.getSheetByName(EVENT_SHEETS.activities);
  if (!activity) return;
  ['F1', 'G1'].forEach(address => {
    const cell = activity.getRange(address);
    if (cell.getNote() === EVENT_REFRESH_MARKER) {
      cell.clearContent().clearNote().clearDataValidations().clearFormat();
    }
  });
}

function doGet(request) {
  const id = request?.parameter?.evento || '';
  if (!/^[\w-]{10,}$/.test(id)) {
    return HtmlService.createHtmlOutput('<p>Apri il comando Salva e aggiorna dalla scheda evento.</p>');
  }
  const updateOnOpen = request?.parameter?.azione === 'salva';
  return HtmlService.createHtmlOutput('<!doctype html><html lang="it"><meta charset="utf-8">' +
    '<style>body{font:16px system-ui,sans-serif;max-width:34rem;margin:3rem auto;padding:0 1rem}' +
    'button{font:inherit;padding:.7rem 1rem;cursor:pointer}</style>' +
    '<h1>Salva e aggiorna</h1><p>Riporta le spunte e il totale delle spese della scheda evento nel calendario centrale.</p>' +
    '<button id="update" type="button">Aggiorna ora</button><p id="status" role="status"></p>' +
    '<script>const button=document.getElementById("update"), status=document.getElementById("status");' +
    'function aggiorna(){button.hidden=true;status.textContent="Aggiornamento in corso…";' +
    'google.script.run.withSuccessHandler(()=>{status.textContent="Calendario aggiornato. Puoi tornare alla scheda evento."})' +
    '.withFailureHandler(error=>{button.hidden=false;button.textContent="Riprova";status.textContent=error.message})' +
    '.aggiornaEventoDalWeb(' + JSON.stringify(id) + ');}' +
    'button.addEventListener("click",aggiorna);' +
    (updateOnOpen ? 'aggiorna();' : '') + '</script></html>').setTitle('Salva e aggiorna');
}

function aggiornaEventoDalWeb(id) {
  if (typeof id !== 'string' || !/^[\w-]{10,}$/.test(id)) throw new Error('Scheda evento non valida.');
  const calendarId = PropertiesService.getScriptProperties().getProperty(EVENT_SYNC_CALENDAR);
  if (!calendarId) throw new Error('Dal calendario esegui prima Formazione → Aggiorna riepiloghi eventi.');
  const count = refreshEventSummaries(SpreadsheetApp.openById(calendarId), id);
  if (!count) throw new Error('La scheda evento non è collegata a una riga del calendario.');
}

function refreshEventSummaries(workbook, eventId, prepareSheets) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) throw new Error('Aggiornamento già in corso. Riprova tra poco.');
  try {
    const eventIds = new Set();
    let count = 0;
    const failures = [];
    workbook.getSheets().forEach(sheet => {
      const columns = courseColumns(sheet);
      const lastRow = sheet.getLastRow();
      if (!columns?.activity || !columns.expenses || lastRow < 2) return;
      const entries = sheet.getRange(2, columns.activity, lastRow - 1, 1).getRichTextValues();
      entries.forEach(([entry], index) => {
        const id = eventSpreadsheetId(entry?.getLinkUrl());
        if (!id || (eventId && eventId !== id)) return;
        if (prepareSheets) eventIds.add(id);
        try {
          const book = SpreadsheetApp.openById(id);
          if (prepareSheets) {
            removeEventRefreshCheckbox(book);
            const activities = book.getSheetByName(EVENT_SHEETS.activities);
            if (activities) ensureEventActivityColors(activities, book.getSpreadsheetLocale());
            const details = book.getSheetByName(EVENT_SHEETS.summary);
            if (details) ensureFacultyCosts(book, details.getRange('B5').getDisplayValue());
          }
          syncEventDates(sheet, index + 2, columns, book);
          if (writeEventSummary(sheet, index + 2, columns, book, true)) count++;
        } catch (error) {
          failures.push(sheet.getName() + ' riga ' + (index + 2) + ': ' + error.message);
        }
      });
    });
    SpreadsheetApp.flush();
    if (prepareSheets) ensureEventSync(workbook, eventIds, true);
    if (failures.length) throw new Error(failures.slice(0, 5).join('\n'));
    return count;
  } finally {
    lock.releaseLock();
  }
}

function facultyExpenseFormulas(row, sep) {
  const present = 'AND(A' + row + '<>""' + sep + 'B' + row + '<>"")';
  const choose = (condition, value) => '=IF(' + condition + sep + value + sep + '"")';
  const guests = 'COUNTIFS($A$2:A' + row + sep + '"<>"' + sep + '$B$2:B' + row + sep +
    '"<>"' + sep + '$H$2:H' + row + sep + 'TRUE)';
  const hotelCents = 'ROUND($M$2*100' + sep + '0)';
  const quota = '(QUOTIENT(' + hotelCents + sep + '$M$4)+N(' + guests +
    '<=MOD(' + hotelCents + sep + '$M$4)))/100';
  return {
    role: choose(present, '"Docente"'),
    contract: choose(present + '*($M$3>0)', '$M$3*100'),
    hotel: choose(present + '*(H' + row + '=TRUE)*($M$4>0)*ISNUMBER($M$2)', quota),
  };
}

function facultyPanelFormulas(sep) {
  return [
    "=IF(COUNT('Riepilogo'!B7:B8)=2" + sep + "MAX(0" + sep +
      "INT('Riepilogo'!B8)-INT('Riepilogo'!B7)+1)" + sep + '"")',
    '=COUNTIFS(A2:A' + sep + '"<>"' + sep + 'B2:B' + sep + '"<>"' + sep + 'H2:H' + sep + 'TRUE)',
    '=SUM(E2:E)',
    '=SUM(F2:F)',
    '=SUM(M2+M6+SUM(M11:M))',
  ];
}


const FACULTY_EXPENSE_HEADERS = ["Nome","Cognome","Zona","Ruolo","Compenso contratto","Importo rimborso","Inviato in amministrazione il","Hotel prenotato"];
const FACULTY_EXPENSE_WIDTHS = [145,151,82,149,154,150,219,123];
const FACULTY_EXPENSE_ROLES = ["Presidente","Coordinatore","Terzo Membro"];
const FACULTY_EXPENSE_PANEL = ["Riepilogo spese","Totale hotel","Giorni del corso","Docenti con hotel","Totale contratti","Totale rimborsi","Totale spese (esclusi contratti)"];
const FACULTY_EXTRA_HEADERS = ["Descrizione altra spesa","Importo"];

const FACULTY_HOTEL_DATE_HEADERS = ['Check-in hotel', 'Check-out hotel'];
const FACULTY_HOTEL_DATE_NOTES = [
  'Data di arrivo in hotel del docente indicato sulla stessa riga.',
  'Data di partenza dall’hotel del docente indicato sulla stessa riga.',
];

function formatFacultyHotelDates(faculty, firstColumn) {
  faculty.getRange(2, firstColumn, faculty.getMaxRows() - 1, 2).setNumberFormat('dd/mm/yyyy')
    .setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).build());
  faculty.setColumnWidths(firstColumn, 2, 140);
  faculty.getRange(1, firstColumn, 1, 2).setValues([FACULTY_HOTEL_DATE_HEADERS])
    .setNotes([FACULTY_HOTEL_DATE_NOTES]).setFontWeight('bold').setBackground('#d5eafa');
}

function migrateFacultyLayout(faculty) {
  const [[first, second]] = faculty.getRange('I1:J1').getDisplayValues();
  if (first === 'Quota hotel' && second === 'Quota altre spese') {
    if (faculty.getRange('N10').getValue() !== 'Ripartire tra i docenti') {
      throw new Error('Controlla le intestazioni del foglio Spese docenti.');
    }
    const oldDates = faculty.getRange('O:P');
    const [labels] = faculty.getRange('O1:P1').getDisplayValues();
    if (!labels.every((value, i) => value === FACULTY_HOTEL_DATE_HEADERS[i])) {
      if (!oldDates.isBlank()) throw new Error('Le colonne O:P contengono già dati.');
      formatFacultyHotelDates(faculty, 15);
    }

    const rows = faculty.getMaxRows() - 1;
    const other = faculty.getRange(2, 10, rows, 1);
    const formulas = other.getFormulas();
    const obsolete = [];
    let firstRow = 0;
    for (let i = 0; i <= formulas.length; i++) {
      const formula = formulas[i]?.[0] || '';
      if (formula.includes('$M$8') && formula.includes('$M$9')) {
        if (!firstRow) firstRow = i + 2;
      } else if (firstRow) {
        obsolete.push('J' + firstRow + ':J' + (i + 1));
        firstRow = 0;
      }
    }
    if (obsolete.length) faculty.getRangeList(obsolete).clearContent();
    faculty.moveColumns(oldDates, 9);
  } else if (first !== FACULTY_HOTEL_DATE_HEADERS[0] || second !== FACULTY_HOTEL_DATE_HEADERS[1]) {
    throw new Error('Controlla le intestazioni del foglio Spese docenti.');
  }

  if (faculty.getRange('P10').getValue() === 'Ripartire tra i docenti' &&
      faculty.getRange('K1').getValue() === 'Quota hotel') {
    faculty.moveColumns(faculty.getRange('K:L'), 17);
  }
  if (faculty.getRange('N10').getValue() === 'Ripartire tra i docenti' &&
      faculty.getRange('O1').getValue() === 'Quota hotel') {
    faculty.getRange('L8:M8').clearContent();
    faculty.getRange('L11').setNote('Scrivi una descrizione per ogni altra spesa. L’importo sarà incluso nel totale spese del modulo.');
    faculty.hideColumns(15, 2);
    faculty.deleteColumn(14);
  }
}

function ensureFacultyCosts(book, moduleName) {
  const summary = book.getSheetByName(EVENT_SHEETS.summary);
  let faculty = book.getSheetByName(EVENT_SHEETS.expenses);
  const old = book.getSheetByName('Spese');
  if (!faculty && old && old.getLastRow() <= 1) faculty = old.setName(EVENT_SHEETS.expenses);
  faculty = faculty || book.insertSheet(EVENT_SHEETS.expenses);
  if (old && old.getSheetId() !== faculty.getSheetId()) {
    if (!book.getSheetByName('Spese precedenti')) old.setName('Spese precedenti');
    if (!old.isSheetHidden()) old.hideSheet();
  }

  const marker = faculty.getRange('L1');
  if (marker.getNote() !== 'Spese docenti v2') {
    const sep = book.getSpreadsheetLocale().toLowerCase().startsWith('it') ? ';' : ',';
    const rows = faculty.getMaxRows() - 1;
    const mds = normalize(moduleName) === 'LIV 1 MDS' || normalize(moduleName) === 'MDS';
    eventTableHeader(faculty, FACULTY_EXPENSE_HEADERS, FACULTY_EXPENSE_WIDTHS);
    faculty.getRange('L1:L7').setValues(FACULTY_EXPENSE_PANEL.map(label => [label]));
    faculty.getRange('L10:M10').setValues([FACULTY_EXTRA_HEADERS]).setFontWeight('bold').setBackground('#e8eef5');
    faculty.getRange('L1:M1').setFontWeight('bold').setBackground('#e8eef5');
    faculty.setColumnWidth(11, 24);
    faculty.setColumnWidth(12, 240);
    faculty.setColumnWidth(13, 130);
    faculty.setColumnWidth(14, 125);
    faculty.setColumnWidth(15, 150);
    faculty.getRange('M2').setNumberFormat(EURO_FORMAT).setBackground('#fff2cc')
      .setNote("Inserisci qui la spesa complessiva dell’hotel. Viene ripartita tra i docenti con la spunta Hotel prenotato.");
    faculty.getRange('E1').setNote("Compenso standard di € 100 al giorno. Puoi sostituire la formula con un importo concordato.");
    faculty.getRange('H1').setNote("Spunta solo per i docenti che alloggiano nell’hotel che hai prenotato.");
    faculty.getRange('L11').setNote('Scrivi una descrizione per ogni altra spesa. L’importo sarà incluso nel totale spese del modulo.');
    faculty.getRange('M3:M7').setFormulas(facultyPanelFormulas(sep).map(formula => [formula]));
    faculty.getRange('L9').setValue('Docenti in elenco');
    faculty.getRange('M9').setFormula('=COUNTIFS(A2:A' + sep + '"<>"' + sep + 'B2:B' + sep + '"<>")');
    faculty.getRange('M5:M7').setNumberFormat(EURO_FORMAT);
    faculty.getRange(11, 13, rows - 9, 1).setNumberFormat(EURO_FORMAT);
    faculty.getRange(2, 1, rows, 3).setNumberFormat('@');
    faculty.getRange(2, 5, rows, 2).setNumberFormat(EURO_FORMAT);
    faculty.getRange(2, 7, rows, 1).setNumberFormat('dd/mm/yyyy')
      .setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).build());
    formatFacultyHotelDates(faculty, 9);
    faculty.getRange('N1:O1').setValues([['Quota hotel', 'Quota altre spese']])
      .setFontWeight('bold').setBackground('#e8eef5');
    faculty.getRange(2, 14, rows, 2).setNumberFormat(EURO_FORMAT);
    faculty.hideColumns(14, 2);
    const checkbox = SpreadsheetApp.newDataValidation().requireCheckbox().setAllowInvalid(false).build();
    faculty.getRange(2, 8, rows, 1).setDataValidation(checkbox);
    if (mds) faculty.getRange(2, 4, rows, 1).setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList(FACULTY_EXPENSE_ROLES, true).setAllowInvalid(false).build());
    const formulas = Array.from({length: rows}, (_, i) => facultyExpenseFormulas(i + 2, sep));
    const defaults = [[5, 'contract'], [14, 'hotel']];
    if (!mds) defaults.push([4, 'role']);
    defaults.forEach(([column, key]) => {
      const range = faculty.getRange(2, column, rows, 1);
      const existing = range.getValues();
      const currentFormulas = range.getFormulas();
      range.setValues(formulas.map((entry, i) => [
        currentFormulas[i][0] || (existing[i][0] === '' ? entry[key] : existing[i][0]),
      ]));
    });
    marker.setNote('Spese docenti v2');
  } else {
    migrateFacultyLayout(faculty);
  }

  const archives = ['Spese precedenti', 'Spese'].filter(name => book.getSheetByName(name));
  const extras = archives.map(name => "+SUM('" + name + "'!A2:A)").join('');
  const summaryLabels = [['Totale contratti'], ['Totale spese (esclusi contratti)']];
  if (summary.getRange('A11').getValue() !== summaryLabels[0][0] ||
      summary.getRange('A12').getValue() !== summaryLabels[1][0]) {
    summary.getRange('A11:A12').setValues(summaryLabels);
  }
  const summaries = [["=SUM(B11:B12)"],["='Spese docenti'!M5"],["='Spese docenti'!M7" + extras]];
  [2, 11, 12].forEach((row, i) => {
    const cell = summary.getRange(row, 2);
    if (cell.getFormula() !== summaries[i][0]) cell.setFormula(summaries[i][0]).setNumberFormat(EURO_FORMAT);
  });
}

function facultyEuro(value) {
  const [whole, cents] = value.toFixed(2).split('.');
  return '€ ' + whole.replace(/\B(?=(\d{3})+(?!\d))/g, '.') + ',' + cents;
}

