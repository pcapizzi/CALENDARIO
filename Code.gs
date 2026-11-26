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
    .addSeparator()
    .addItem('Verifica aggiornamento', 'verificaAggiornamentoCalendario')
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
    const lock = LockService.getDocumentLock();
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
