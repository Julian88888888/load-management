/**
 * Забирає з назви дужки і все, що всередині, разом із вкладеними.
 * «Болт (Токарна з ЧПК (П2), Свердлувальна)» стає «Болт».
 */
function cleanDetailName(name) {
  if (!name) return "";
  return stripBracketGroups_(String(name))
    .replace(/[\u200B-\u200D\uFEFF\u00A0]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function stripBracketGroups_(text) {
  var out = "";
  var depth = 0;
  for (var i = 0; i < text.length; i++) {
    var ch = text.charAt(i);
    if (ch === "(" || ch === "[" || ch === "{") {
      depth++;
    } else if (ch === ")" || ch === "]" || ch === "}") {
      if (depth > 0) depth--;
    } else if (depth === 0) {
      out += ch;
    }
  }
  return out;
}

var WORKER_SHEETS_IGNORE = ["таблиця", "приход", "чистік", "задачі", "калькулятор розрахунку", "рівень", "довідник деталей", "завдання"];
var SEARCH_SHEETS_IGNORE = ["таблиця", "приход", "чистік"];
var CUTTING_SPECS = ["відрізна", "пило-отрезная", "пило-відрізна", "заготівельна(різання)", "отрезная"];
var WELDING_SPECS = ["дуговая сварка в смеси инертных и активных газов плавящимся электродом", "дугове зварювання в інертних газах електродом, що не плавиться, з присадним металом", "зварювання"];
var CLEANING_SPECS = ["зачищення", "зачистка"];
var ASSIGNED_ROW_COLORS = ["#e0e0e0", "#d9d9d9", "#cccccc"];
var COLOR_ROW_ASSIGNED = "#e0e0e0";
var COLOR_ROW_FAILED = "#FADBD8";
var COLOR_ROW_NEW = "#fff2cc";
var COLOR_FACT_OVER = "#EA9999";
var COLOR_FACT_UNDER = "#B6D7A8";

function isNamedSheetSkipped_(sheetName, ignoreList) {
  var name = String(sheetName || "");
  if (name.indexOf("Результати") === 0) return true;
  return ignoreList.indexOf(name.toLowerCase().trim()) !== -1;
}

function isAlreadyAssignedColor_(hex) {
  return ASSIGNED_ROW_COLORS.indexOf(String(hex || "").toLowerCase()) !== -1;
}

function classifySpec(spec) {
  var s = String(spec || "").trim().toLowerCase();
  var isCutting = CUTTING_SPECS.indexOf(s) !== -1 || s.indexOf("відріз") !== -1 || s.indexOf("отрез") !== -1;
  var isCleaning = CLEANING_SPECS.indexOf(s) !== -1 || s.indexOf("зачист") !== -1 || s.indexOf("зачищ") !== -1;
  return {
    spec: s,
    isCutting: isCutting,
    isCleaning: isCleaning,
    isWelding: WELDING_SPECS.indexOf(s) !== -1 || s.indexOf("зварювання") !== -1 || s.indexOf("сварка") !== -1,
    isCnc: s.indexOf("чпк") !== -1 || s.indexOf("чпу") !== -1 || s.indexOf("cnc") !== -1,
    isMarking: s.indexOf("розмітка") !== -1 || s.indexOf("разметка") !== -1,
    isAdjacentTarget: s.indexOf("комплектування") !== -1 || s.indexOf("слюсарна") !== -1 || s.indexOf("слюсарно-складальна") !== -1 || s.indexOf("зачищення") !== -1 || s.indexOf("зачистка") !== -1,
    // Різання і зачистка лишаються нормою. Решта множиться на кількість.
    flatMinutes: isCutting || isCleaning
  };
}

function roundMinutes_(value) {
  return Math.round(value * 100) / 100;
}

/**
 * Створення меню при відкритті Google Таблиці
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('🚀 Автоматизація')
    .addItem('Розподілити завдання', 'distributeTasks')
    .addItem('Пошук по всіх аркушах', 'searchAcrossSheets')
    .addItem('Застосувати форматування', 'applyConditionalFormattingToAllSheets')
    .addItem('Вирівняти аркуші виконавців', 'alignWorkerSheets')
    .addItem('Поставити вибір «Обрати / Зробив»', 'applyStatusDropdowns')
    .addSeparator()
    .addItem('Оновити аркуш «Меню»', 'buildNavigationSheet')
    .addToUi();
}

function buildNavigationSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var logicOrder = ["завдання", "довідник деталей", "рівень"];
  var skipAsWorker = ["меню", "таблиця", "приход", "чистік", "задачі", "калькулятор розрахунку", "рівень", "довідник деталей", "завдання"];
  var logic = [];
  var workers = [];
  var other = [];

  ss.getSheets().forEach(function(sheet) {
    var name = sheet.getName();
    var key = name.toLowerCase().trim();
    if (key === "меню") return;
    var item = { name: name, gid: sheet.getSheetId() };
    var header = String(sheet.getRange("A1").getValue() || "").trim().toLowerCase();
    if (logicOrder.indexOf(key) !== -1) logic.push(item);
    else if (key.indexOf("результати") !== 0 && skipAsWorker.indexOf(key) === -1 && header === "назва") workers.push(item);
    else other.push(item);
  });
  logic.sort(function(a, b) {
    return logicOrder.indexOf(a.name.toLowerCase()) - logicOrder.indexOf(b.name.toLowerCase());
  });

  var sheet = ss.getSheetByName("Меню");
  if (!sheet) sheet = ss.insertSheet("Меню");
  ss.setActiveSheet(sheet);
  ss.moveActiveSheet(1);
  sheet.clear();
  sheet.getRange("A:A").setNumberFormat("General");
  sheet.setColumnWidth(1, 320);

  var base = ss.getUrl().split("#")[0];
  var linkStyle = SpreadsheetApp.newTextStyle().setFontSize(14).setForegroundColor("#1a4f8b").build();
  var row = 1;
  function writeTitle(text, size, background) {
    var cell = sheet.getRange(row, 1);
    cell.setValue(text);
    cell.setFontSize(size).setFontWeight("bold").setFontColor("#1c2430");
    if (background) cell.setBackground(background);
    row++;
  }
  function writeLinks(items) {
    items.forEach(function(item) {
      var rich = SpreadsheetApp.newRichTextValue()
        .setText(item.name)
        .setLinkUrl(base + "#gid=" + item.gid)
        .setTextStyle(0, item.name.length, linkStyle)
        .build();
      sheet.getRange(row, 1).setRichTextValue(rich);
      row++;
    });
  }

  writeTitle("Меню", 22, null);
  sheet.getRange(1, 1).setFontColor("#1a4f8b");
  row++;
  writeTitle("Логіка", 16, "#e7edf4");
  writeLinks(logic);
  row++;
  writeTitle("Виконавці", 16, "#fff2cc");
  writeLinks(workers);
  row++;
  writeTitle("Інші", 16, "#e7edf4");
  writeLinks(other);
  ss.toast("Аркуш «Меню» зібрано. Посилання відкривають аркуші.", "Меню", 6);
}

/**
 * Автоматична дата при введенні в стовпчик A (Аркуш "Порезка")
 */
function onEdit(e) {
  if (!e) return;
  var range = e.range;
  var sheet = range.getSheet();
  var sheetName = sheet.getName().toLowerCase().trim();

  if (sheetName === "порезка" && range.getColumn() === 1 && range.getRow() > 1) {
    if (e.value !== undefined && e.value !== "") {
      var row = range.getRow();
      var cellI = sheet.getRange(row, 9); // Стовпчик I
      
      if (!cellI.getValue()) {
        var timeZone = Session.getScriptTimeZone();
        var dateOnly = Utilities.formatDate(new Date(), timeZone, "dd.MM.yyyy");
        cellI.setValue(dateOnly);
      }
    }
  }

  applyStatusChoice_(e);
}

/**
 * Пошук аркуша без урахування регістру
 */
function getSheetCaseInsensitive(ss, sheetName) {
  const sheets = ss.getSheets();
  const cleanTarget = sheetName.toLowerCase().trim();
  for (let s = 0; s < sheets.length; s++) {
    if (sheets[s].getName().toLowerCase().trim() === cleanTarget) {
      return sheets[s];
    }
  }
  return null;
}

/**
 * Перевірка, чи є робітник/верстат обладнанням ЧПК
 */
function isWorkerCncMachine(wName, wSpecs) {
  const n = wName.toLowerCase();
  return n.includes("чпк") || n.includes("чпу") || n.includes("cnc") ||
         n.includes("пума") || n.includes("лінкс") || n.includes("dmu") || n.includes("vc") ||
         (wSpecs && wSpecs.some(s => s.includes("чпк") || s.includes("чпу") || s.includes("cnc")));
}

/**
* ГОЛОВНА ФУНКЦІЯ РОЗПОДІЛУ ЗАВДАНЬ
*/
function distributeTasks() {
const ss = SpreadsheetApp.getActiveSpreadsheet();
const levelSheet = ss.getSheetByName("Рівень");
if (!levelSheet) {
  SpreadsheetApp.getUi().alert("Аркуш 'Рівень' не знайдено!");
  return;
}
const catalogSheet = ss.getSheetByName("Довідник деталей");
if (!catalogSheet) {
  SpreadsheetApp.getUi().alert("Аркуш 'Довідник деталей' не знайдено!");
  return;
}
const taskSheet = ss.getSheetByName("Завдання");
if (!taskSheet) {
  SpreadsheetApp.getUi().alert("Аркуш 'Завдання' не знайдено!");
  return;
}

const loaded = loadWorkers_(levelSheet);
const partsCatalog = loadPartsCatalog_(catalogSheet);
const workerState = loadWorkerState_(ss, loaded.workers);
const lastTaskRow = taskSheet.getLastRow();
if (lastTaskRow < 4) return;

const height = lastTaskRow - 3;
const taskDataRaw = taskSheet.getRange(4, 1, height, 2).getValues();
const taskBgColors = taskSheet.getRange(4, 1, height, 1).getBackgrounds();
const now = new Date();
const timeZone = ss.getSpreadsheetTimeZone();
const timestamp = Utilities.formatDate(now, timeZone, "dd.MM.yyyy HH:mm");
const docTime = Utilities.formatDate(now, timeZone, "dd.MM.yyyy HH:mm:ss");

const plans = [];
const missingParts = [];

taskDataRaw.forEach(function(row, index) {
  const rawName = row[0] ? String(row[0]) : "";
  const quantity = Number(row[1]) || 0;
  const rowColor = String(taskBgColors[index][0] || "").toLowerCase();
  const rowNum = index + 4;

  if (isAlreadyAssignedColor_(rowColor)) return;
  if (!rawName || !quantity) return;

  const detailName = cleanDetailName(rawName);
  const operations = partsCatalog[detailName.toLowerCase()];

  if (!operations || !operations.length) {
    missingParts.push(detailName + " (немає в довіднику)");
    plans.push({
      row: rowNum,
      ok: false,
      dValue: "[Немає в довіднику]",
      workerNames: [],
      rowsByWorker: {}
    });
    return;
  }

  const plan = assignDetail_(detailName, quantity, operations, workerState, loaded.locksmithSpecs, timestamp);
  plan.row = rowNum;
  plan.time = docTime;
  missingParts.push.apply(missingParts, plan.missingParts);
  plans.push(plan);
});

const blockedSheets = demotePlansWithoutSheets_(plans, workerState);
let assignedCount = 0;
let writeError = "";
try {
  assignedCount = writeWorkerRows_(plans, workerState);
} catch (err) {
  writeError = err && err.message ? err.message : String(err);
  assignedCount = 0;
  plans.forEach(function(plan) {
    if (!plan.ok) return;
    plan.ok = false;
    plan.dValue = (plan.dValue ? plan.dValue + " " : "") + "[Запис перервано]";
  });
}

applyTaskRowResults_(taskSheet, plans.map(function(plan) {
  return {
    row: plan.row,
    dValue: plan.dValue,
    color: plan.ok ? COLOR_ROW_ASSIGNED : COLOR_ROW_FAILED
  };
}));

const missingSheets = [];
Object.keys(workerState).forEach(function(name) {
  if (!workerState[name].hasSheet) missingSheets.push(name);
});
blockedSheets.forEach(function(name) {
  if (missingSheets.indexOf(name) === -1) missingSheets.push(name);
});

var docUrl = "";
var docError = "";
if (!writeError) {
  try {
    docUrl = appendAssignedPartsToDoc_(plans) || "";
  } catch (err) {
    docError = err && err.message ? err.message : String(err);
  }
}

let message = "Обробка завершена!\n• Розподілено позицій: " + assignedCount;
if (missingSheets.length) message += "\n\n⚠️ Не знайдено аркуші для робітників:\n• " + missingSheets.join("\n• ");
if (missingParts.length) message += "\n\nНе вдалося розподілити повністю:\n• " + uniqueTexts_(missingParts).join("\n• ");
if (writeError) message += "\n\nЗапис на аркуші перервано. Ці рядки лишились рожевими.\nПеред повтором перевірте, чи не з'явились жовті рядки.\n" + writeError;
if (docError) message += "\n\nWord-файл не записано: " + docError;
showDistributeResult_(message, docUrl);
}

function showDistributeResult_(message, docUrl) {
  var html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#000;line-height:1.45;">';
  html += '<div style="white-space:pre-wrap;">' + escapeHtml_(message) + '</div>';
  if (docUrl) {
    html += '<p style="margin:16px 0 0;">Word:<br><a href="' + escapeHtml_(docUrl) + '" target="_blank" rel="noopener" style="color:#1155cc;">' + escapeHtml_(docUrl) + '</a></p>';
  }
  html += '<p style="margin:16px 0 0;"><button onclick="google.script.host.close()" style="padding:6px 16px;">OK</button></p>';
  html += '</div>';
  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutput(html).setWidth(480).setHeight(320),
    "Розподіл завдань"
  );
}

function escapeHtml_(value) {
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

var CARD_LABELS_ = [
  "Номенклатура",
  "Назва",
  "Сортамент",
  "Довжина різу",
  "Кількість, шт",
  "Довжина прутка, кількість",
  "Проєкт",
  "Дата"
];

function appendAssignedPartsToDoc_(plans) {
  var ready = plans.filter(function(plan) {
    return plan.ok && plan.detailName && plan.steps && plan.steps.length;
  });
  if (!ready.length) return "";

  var cards = loadTaskCards_();
  ready.forEach(function(plan) {
    cards.push({
      name: String(plan.detailName),
      qty: plan.quantity === 0 || plan.quantity ? String(plan.quantity) : "",
      date: plan.time ? String(plan.time) : "",
      steps: (plan.steps || []).map(function(step) {
        return { spec: step.spec ? String(step.spec) : "", worker: step.worker ? String(step.worker) : "" };
      })
    });
  });
  saveTaskCards_(cards);
  return saveTasksDocx_(buildTasksDocx_(cards));
}

function loadTaskCards_() {
  var props = PropertiesService.getScriptProperties();
  var count = Number(props.getProperty("TASKS_CARDS_PARTS") || "0");
  if (!count) return [];
  var json = "";
  for (var i = 0; i < count; i++) json += props.getProperty("TASKS_CARDS_PART_" + i) || "";
  var cards = JSON.parse(json);
  return cards && cards.length ? cards : [];
}

function saveTaskCards_(cards) {
  var props = PropertiesService.getScriptProperties();
  var json = JSON.stringify(cards);
  var size = 8000;
  var parts = [];
  for (var i = 0; i < json.length; i += size) parts.push(json.substring(i, i + size));
  var oldCount = Number(props.getProperty("TASKS_CARDS_PARTS") || "0");
  parts.forEach(function(part, index) {
    props.setProperty("TASKS_CARDS_PART_" + index, part);
  });
  props.setProperty("TASKS_CARDS_PARTS", String(parts.length));
  for (var j = parts.length; j < oldCount; j++) props.deleteProperty("TASKS_CARDS_PART_" + j);
}

function saveTasksDocx_(blob) {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty("TASKS_DOCX_ID");
  var folder = tasksDocxFolder_();
  if (id) {
    try {
      var old = DriveApp.getFileById(id);
      if (!old.isTrashed()) old.setTrashed(true);
    } catch (err) {
      props.deleteProperty("TASKS_DOCX_ID");
    }
  }
  var file = folder.createFile(blob);
  props.setProperty("TASKS_DOCX_ID", file.getId());
  return file.getUrl();
}

function tasksDocxFolder_() {
  var parents = DriveApp.getFileById(SpreadsheetApp.getActive().getId()).getParents();
  return parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
}

function buildTasksDocx_(cards) {
  var pages = [];
  for (var i = 0; i < cards.length; i += 4) {
    var group = cards.slice(i, i + 4);
    while (group.length < 4) group.push(null);
    pages.push(group);
  }
  var body = pages.map(function(group, index) {
    return docxPage_(group, index > 0);
  }).join("");
  var documentXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:body>' + body + docxSectPr_() + '</w:body></w:document>';
  var blobs = [
    Utilities.newBlob(docxContentTypes_(), 'application/xml', '[Content_Types].xml'),
    Utilities.newBlob(docxRootRels_(), 'application/xml', '_rels/.rels'),
    Utilities.newBlob(documentXml, 'application/xml', 'word/document.xml'),
    Utilities.newBlob(docxDocumentRels_(), 'application/xml', 'word/_rels/document.xml.rels'),
    Utilities.newBlob(docxStyles_(), 'application/xml', 'word/styles.xml')
  ];
  return Utilities.zip(blobs, 'Завдання — деталі.docx').setContentType(
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
  );
}

function docxPage_(group, pageBreakBefore) {
  var fields = docxQuad_(
    ['8275', '8100'],
    ['5200', '5200'],
    [docxFieldCell_(group[0], '8275', '2396', '5580'), docxFieldCell_(group[1], '8100', '2323', '5415')],
    [docxFieldCell_(group[2], '8275', '2396', '5580'), docxFieldCell_(group[3], '8100', '2323', '5415')]
  );
  var ops = docxQuad_(
    ['8130', '8130'],
    ['5200', '5200'],
    [docxOpsCell_(group[0], '8130'), docxOpsCell_(group[1], '8130')],
    [docxOpsCell_(group[2], '8130'), docxOpsCell_(group[3], '8130')]
  );
  var breakP = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
  return (pageBreakBefore ? breakP : '') + fields + breakP + ops;
}

function docxQuad_(cols, heights, top, bottom) {
  var width = String(Number(cols[0]) + Number(cols[1]));
  return '<w:tbl>' + docxTableProps_(width, '8') +
    '<w:tblGrid><w:gridCol w:w="' + cols[0] + '"/><w:gridCol w:w="' + cols[1] + '"/></w:tblGrid>' +
    '<w:tr>' + docxRowProps_(heights[0]) + top[0] + top[1] + '</w:tr>' +
    '<w:tr>' + docxRowProps_(heights[1]) + bottom[0] + bottom[1] + '</w:tr></w:tbl>';
}

function docxFieldCell_(card, cellW, labelW, valueW) {
  var values = cardValues_(card);
  var rows = CARD_LABELS_.map(function(label, index) {
    var labelCell = label === 'Довжина прутка, кількість'
      ? docxLinesCell_(['Довжина прутка,', 'кількість'], labelW, true, false)
      : docxTextCell_(label, labelW, true, false);
    return '<w:tr>' + docxRowProps_('580') + labelCell + docxTextCell_(values[index], valueW, false, false) + '</w:tr>';
  }).join('');
  var innerW = String(Number(labelW) + Number(valueW));
  return docxHostCell_(cellW, '<w:tbl>' + docxTableProps_(innerW, '8') +
    '<w:tblGrid><w:gridCol w:w="' + labelW + '"/><w:gridCol w:w="' + valueW + '"/></w:tblGrid>' +
    rows + '</w:tbl>');
}

function docxOpsCell_(card, cellW) {
  var steps = card && card.steps ? card.steps : [];
  var qty = card && card.qty ? card.qty : '';
  var widths = ['1994', '2156', '1034', '2720'];
  var header = ['Операція', 'Виконавець', 'Кільк.', 'ОТК'].map(function(label, index) {
    return docxTextCell_(label, widths[index], true, true);
  }).join('');
  var body = '';
  var count = Math.max(10, steps.length);
  for (var i = 0; i < count; i++) {
    var step = steps[i];
    body += '<w:tr>' + docxRowProps_('420') +
      docxTextCell_(step ? step.spec : '', widths[0], false, false) +
      docxTextCell_(step ? step.worker : '', widths[1], false, false) +
      docxTextCell_(step ? qty : '', widths[2], false, true) +
      docxTextCell_('', widths[3], false, false) + '</w:tr>';
  }
  return docxHostCell_(cellW, '<w:tbl>' + docxTableProps_('7904', '8') +
    '<w:tblGrid><w:gridCol w:w="1994"/><w:gridCol w:w="2156"/><w:gridCol w:w="1034"/><w:gridCol w:w="2720"/></w:tblGrid>' +
    '<w:tr>' + docxRowProps_('340') + header + '</w:tr>' + body + '</w:tbl>');
}

function docxHostCell_(width, inner) {
  return '<w:tc><w:tcPr><w:tcW w:w="' + width + '" w:type="dxa"/><w:vAlign w:val="top"/></w:tcPr>' +
    inner + '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr></w:p></w:tc>';
}

function cardValues_(card) {
  if (!card) return ['', '', '', '', '', '', '', ''];
  return ['', card.name || '', '', '', card.qty || '', '', '', card.date || ''];
}

function docxTextCell_(text, width, bold, center) {
  return docxLinesCell_([text], width, bold, center);
}

function docxLinesCell_(lines, width, bold, center) {
  var paras = lines.map(function(line) {
    return '<w:p><w:pPr>' + (center ? '<w:jc w:val="center"/>' : '') +
      '<w:spacing w:before="0" w:after="0"/></w:pPr>' +
      '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>' +
      '<w:sz w:val="28"/><w:szCs w:val="28"/><w:color w:val="000000"/>' +
      (bold ? '<w:b/><w:bCs/>' : '') +
      '</w:rPr><w:t xml:space="preserve">' + xmlEscape_(line) + '</w:t></w:r></w:p>';
  }).join('');
  return '<w:tc><w:tcPr><w:tcW w:w="' + width + '" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>' + paras + '</w:tc>';
}

function docxRowProps_(height) {
  return '<w:trPr><w:trHeight w:val="' + height + '" w:hRule="exact"/><w:cantSplit/></w:trPr>';
}

function docxTableProps_(width, border) {
  var edge = '<w:top w:val="single" w:sz="' + border + '" w:space="0" w:color="000000"/>' +
    '<w:left w:val="single" w:sz="' + border + '" w:space="0" w:color="000000"/>' +
    '<w:bottom w:val="single" w:sz="' + border + '" w:space="0" w:color="000000"/>' +
    '<w:right w:val="single" w:sz="' + border + '" w:space="0" w:color="000000"/>' +
    '<w:insideH w:val="single" w:sz="' + border + '" w:space="0" w:color="000000"/>' +
    '<w:insideV w:val="single" w:sz="' + border + '" w:space="0" w:color="000000"/>';
  return '<w:tblPr><w:tblW w:w="' + width + '" w:type="dxa"/><w:tblLayout w:type="fixed"/>' +
    '<w:tblBorders>' + edge + '</w:tblBorders>' +
    '<w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="60" w:type="dxa"/>' +
    '<w:bottom w:w="40" w:type="dxa"/><w:right w:w="60" w:type="dxa"/></w:tblCellMar></w:tblPr>';
}

function docxSectPr_() {
  return '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>' +
    '<w:pgMar w:top="284" w:right="284" w:bottom="284" w:left="284" w:header="709" w:footer="709" w:gutter="0"/>' +
    '</w:sectPr>';
}

function docxContentTypes_() {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
    '</Types>';
}

function docxRootRels_() {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '</Relationships>';
}

function docxDocumentRels_() {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '</Relationships>';
}

function docxStyles_() {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:docDefaults><w:rPrDefault><w:rPr>' +
    '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>' +
    '<w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/>' +
    '</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>' +
    '<w:spacing w:before="0" w:after="0"/></w:pPr></w:pPrDefault></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
    '</w:styles>';
}

function xmlEscape_(value) {
  return String(value == null ? '' : value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function loadWorkers_(levelSheet) {
const levelData = levelSheet.getRange("A2:B" + Math.max(levelSheet.getLastRow(), 2)).getValues();
const workers = [];
let locksmithSpecs = [];
levelData.forEach(function(row) {
  const name = row[0] ? String(row[0]).trim() : "";
  const specs = row[1]
    ? String(row[1]).split(",").map(function(s) { return s.trim().toLowerCase(); }).filter(Boolean)
    : [];
  if (!name) return;
  workers.push({ name: name, specs: specs });
  if (name.toLowerCase() === "слюсар") locksmithSpecs = specs;
});
return { workers: workers, locksmithSpecs: locksmithSpecs };
}

function loadPartsCatalog_(catalogSheet) {
const catalogData = catalogSheet.getRange("A2:C" + Math.max(catalogSheet.getLastRow(), 2)).getValues();
const partsCatalog = {};
catalogData.forEach(function(row) {
  const rawDetailName = row[0] ? String(row[0]) : "";
  const rawSpec = row[1] ? String(row[1]).trim() : "";
  const normTimeMinutes = Number(row[2]) || 0;
  if (!rawDetailName || !rawSpec) return;

  const cleanedDetailName = cleanDetailName(rawDetailName);
  const key = cleanedDetailName.toLowerCase();
  if (!partsCatalog[key]) partsCatalog[key] = [];

  const specsList = rawSpec.indexOf(",") !== -1
    ? rawSpec.split(",").map(function(s) { return s.trim(); }).filter(Boolean)
    : [rawSpec];

  specsList.forEach(function(spec) {
    partsCatalog[key].push({
      originalName: cleanedDetailName,
      spec: spec,
      normTimeMinutes: normTimeMinutes
    });
  });
});
return partsCatalog;
}

function loadWorkerState_(ss, workers) {
const sheetsByName = {};
ss.getSheets().forEach(function(sheet) {
  const key = sheet.getName().toLowerCase().trim();
  if (!sheetsByName[key]) sheetsByName[key] = sheet;
});

const workerState = {};
workers.forEach(function(worker) {
  const sheet = sheetsByName[worker.name.toLowerCase().trim()] || null;
  workerState[worker.name] = {
    specs: worker.specs,
    totalMinutes: sheet ? sumOpenMinutes_(sheet) : 0,
    hasSheet: !!sheet,
    sheet: sheet
  };
});
return workerState;
}

function sumOpenMinutes_(sheet) {
const lastRow = sheet.getLastRow();
if (lastRow < 3) return 0;
const data = sheet.getRange(3, 1, lastRow - 2, 3).getValues();
const bgColors = sheet.getRange(3, 1, lastRow - 2, 1).getBackgrounds();
let totalMinutes = 0;
data.forEach(function(row, index) {
  const taskName = row[0] ? String(row[0]).trim() : "";
  const minutes = Number(row[2]) || 0;
  const color = String(bgColors[index][0] || "").toLowerCase();
  if (taskName && checkColorType(color) !== "green") totalMinutes += minutes;
});
return totalMinutes;
}

/**
* Розкладає одну деталь. Хвилини лишаються на робітнику лише якщо роздані всі операції.
* Вибір виконавця той самий: та сама операція, розмітка, попередній, найменше завантаження.
*/
function assignDetail_(detailName, quantity, operations, workerState, locksmithSpecs, timestamp) {
const loadSnapshot = {};
Object.keys(workerState).forEach(function(name) {
  loadSnapshot[name] = workerState[name].totalMinutes;
});

const classes = operations.map(function(op) { return classifySpec(op.spec); });
const hasCuttingOp = classes.some(function(item) { return item.isCutting; });
const hasWeldingOp = classes.some(function(item) { return item.isWelding; });
const hasCncOp = classes.some(function(item) { return item.isCnc; });

let allOpsAssigned = true;
const workerGroupedOps = {};
const assignedExecutors = [];
const unassignedSpecs = [];
const missingParts = [];
const assignedSpecsForDetail = {};
const steps = [];
let previousWorker = null;

operations.forEach(function(op, i) {
  const specClass = classes[i];
  const specClean = specClass.spec;
  const nextSpecClean = i < operations.length - 1 ? classes[i + 1].spec : null;
  let isAdjacentToWelding = false;
  if (hasWeldingOp && specClass.isAdjacentTarget) {
    if (i > 0 && classes[i - 1].isWelding) isAdjacentToWelding = true;
    if (i < operations.length - 1 && classes[i + 1].isWelding) isAdjacentToWelding = true;
  }

  const totalMinutes = specClass.flatMinutes ? op.normTimeMinutes : op.normTimeMinutes * quantity;
  const isLocksmithOp = locksmithSpecs.indexOf(specClean) !== -1;
  const candidates = listCandidates_(workerState, {
    specClean: specClean,
    nextSpecClean: nextSpecClean,
    isMarking: specClass.isMarking,
    isCleaning: specClass.isCleaning,
    isAdjacentToWelding: isAdjacentToWelding,
    isLocksmithOp: isLocksmithOp,
    hasCncOp: hasCncOp,
    hasWeldingOp: hasWeldingOp,
    hasCuttingOp: hasCuttingOp,
    assignedExecutors: assignedExecutors
  });
  const chosenWorker = pickWorker_(candidates, workerState, specClean, nextSpecClean, previousWorker, assignedSpecsForDetail);

  if (!chosenWorker) {
    allOpsAssigned = false;
    unassignedSpecs.push(op.spec);
    missingParts.push(detailName + " (операція '" + op.spec + "')");
    return;
  }

  previousWorker = chosenWorker;
  assignedSpecsForDetail[specClean] = chosenWorker;
  steps.push({ spec: op.spec, worker: chosenWorker });
  if (!workerGroupedOps[chosenWorker]) {
    workerGroupedOps[chosenWorker] = { detailName: detailName, specs: [], totalMinutes: 0 };
  }
  if (op.spec) workerGroupedOps[chosenWorker].specs.push(op.spec);
  workerGroupedOps[chosenWorker].totalMinutes += totalMinutes;
  workerState[chosenWorker].totalMinutes += totalMinutes;
  if (assignedExecutors.indexOf(chosenWorker) === -1) assignedExecutors.push(chosenWorker);
});

if (!allOpsAssigned) {
  Object.keys(loadSnapshot).forEach(function(name) {
    workerState[name].totalMinutes = loadSnapshot[name];
  });
  let dValue = assignedExecutors.join(", ");
  if (unassignedSpecs.length) {
    dValue += (dValue ? " " : "") + "[Нерозподілено: " + unassignedSpecs.join(", ") + "]";
  }
  return {
    ok: false,
    dValue: dValue,
    missingParts: missingParts,
    workerNames: [],
    rowsByWorker: {}
  };
}

const rowsByWorker = {};
Object.keys(workerGroupedOps).forEach(function(workerName) {
  const group = workerGroupedOps[workerName];
  const specsStr = group.specs.length ? " (" + group.specs.join(", ") + ")" : "";
  rowsByWorker[workerName] = [group.detailName + specsStr, quantity, roundMinutes_(group.totalMinutes), timestamp];
});

return {
  ok: true,
  detailName: detailName,
  quantity: quantity,
  steps: steps,
  dValue: assignedExecutors.join(", "),
  missingParts: missingParts,
  workerNames: assignedExecutors.slice(),
  rowsByWorker: rowsByWorker
};
}

function listCandidates_(workerState, ctx) {
return Object.keys(workerState).filter(function(name) {
  const worker = workerState[name];
  if (!worker.hasSheet) return false;

  const nameClean = name.trim().toLowerCase();
  const workerSpecs = worker.specs;
  const isWorkerCnc = isWorkerCncMachine(name, workerSpecs);

  if (!ctx.hasCncOp && isWorkerCnc) return false;

  if (ctx.isAdjacentToWelding) {
    const isWelder = nameClean.indexOf("зварювальник") !== -1 || workerSpecs.some(function(spec) {
      return classifySpec(spec).isWelding;
    });
    return isWelder;
  }

  if (ctx.isLocksmithOp && isWorkerCnc) {
    const didPriorOp = ctx.assignedExecutors.indexOf(name) !== -1;
    const canDoIt = workerSpecs.indexOf(ctx.specClean) !== -1;
    if (!(didPriorOp && canDoIt)) return false;
  }

  let canDoCurrent = workerSpecs.indexOf(ctx.specClean) !== -1;
  const canDoNext = ctx.nextSpecClean ? workerSpecs.indexOf(ctx.nextSpecClean) !== -1 : false;
  if (ctx.isMarking && canDoNext) canDoCurrent = true;
  if (!canDoCurrent) return false;
  if (nameClean.indexOf("зварювальник") !== -1 && !ctx.hasWeldingOp) return false;
  if (nameClean.indexOf("різальник") !== -1 && ctx.isCleaning && !ctx.hasCuttingOp) return false;
  return true;
}).map(function(name) {
  return { name: name, totalMinutes: workerState[name].totalMinutes };
});
}

function pickWorker_(candidates, workerState, specClean, nextSpecClean, previousWorker, assignedSpecsForDetail) {
if (!candidates.length) return null;

const previousForSpec = assignedSpecsForDetail[specClean];
if (previousForSpec && candidates.some(function(c) { return c.name === previousForSpec; })) {
  return previousForSpec;
}

const isMarking = specClean.indexOf("розмітка") !== -1 || specClean.indexOf("разметка") !== -1;
if (isMarking && nextSpecClean && candidates.some(function(c) { return workerState[c.name].specs.indexOf(nextSpecClean) !== -1; })) {
  const nextCandidates = candidates.filter(function(c) { return workerState[c.name].specs.indexOf(nextSpecClean) !== -1; });
  nextCandidates.sort(function(a, b) { return a.totalMinutes - b.totalMinutes; });
  return nextCandidates[0].name;
}

if (previousWorker && candidates.some(function(c) { return c.name === previousWorker; })) {
  return previousWorker;
}

candidates.sort(function(a, b) { return a.totalMinutes - b.totalMinutes; });
return candidates[0].name;
}

function demotePlansWithoutSheets_(plans, workerState) {
const blocked = [];
plans.forEach(function(plan) {
  if (!plan.ok) return;
  const missing = plan.workerNames.filter(function(name) {
    return !workerState[name] || !workerState[name].hasSheet;
  });
  if (!missing.length) return;
  missing.forEach(function(name) {
    if (blocked.indexOf(name) === -1) blocked.push(name);
  });
  plan.workerNames.forEach(function(name) {
    const row = plan.rowsByWorker[name];
    if (row && workerState[name]) workerState[name].totalMinutes -= Number(row[2]) || 0;
  });
  plan.ok = false;
  plan.dValue = (plan.dValue ? plan.dValue + " " : "") + "[Немає аркуша: " + missing.join(", ") + "]";
  plan.workerNames = [];
  plan.rowsByWorker = {};
});
return blocked;
}

function writeWorkerRows_(plans, workerState) {
const buckets = {};
plans.forEach(function(plan) {
  if (!plan.ok) return;
  plan.workerNames.forEach(function(workerName) {
    if (!buckets[workerName]) buckets[workerName] = [];
    buckets[workerName].push(plan.rowsByWorker[workerName]);
  });
});

let count = 0;
Object.keys(buckets).forEach(function(workerName) {
  const worker = workerState[workerName];
  const rows = buckets[workerName];
  const nextRow = Math.max(worker.sheet.getLastRow() + 1, 3);
  const range = worker.sheet.getRange(nextRow, 1, rows.length, 4);
  range.setValues(rows);
  range.setBackground(COLOR_ROW_NEW);
  count += rows.length;
});
return count;
}

function applyTaskRowResults_(taskSheet, updates) {
if (!updates.length) return;
const lastRow = taskSheet.getLastRow();
if (lastRow < 4) return;
const height = lastRow - 3;
const dValues = taskSheet.getRange(4, 4, height, 1).getValues();
const backgrounds = taskSheet.getRange(4, 1, height, 5).getBackgrounds();

updates.forEach(function(update) {
  const index = update.row - 4;
  if (index < 0 || index >= height) return;
  dValues[index][0] = update.dValue;
  for (let col = 0; col < 5; col++) backgrounds[index][col] = update.color;
});

taskSheet.getRange(4, 4, height, 1).setValues(dValues);
taskSheet.getRange(4, 1, height, 5).setBackgrounds(backgrounds);
}

function uniqueTexts_(items) {
const seen = {};
const result = [];
items.forEach(function(item) {
  if (seen[item]) return;
  seen[item] = true;
  result.push(item);
});
return result;
}

/**
* Умовне форматування колонки H. Повторний запуск замінює попередні правила цієї колонки.
*/
function applyConditionalFormattingToAllSheets() {
const ss = SpreadsheetApp.getActiveSpreadsheet();
ss.getSheets().forEach(function(sheet) {
  if (isNamedSheetSkipped_(sheet.getName(), WORKER_SHEETS_IGNORE)) return;

  const lastRow = Math.max(sheet.getLastRow(), 100);
  const range = sheet.getRange("H3:H" + lastRow);
  const redRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND($H3<>""; $H3>$C3)')
    .setBackground(COLOR_FACT_OVER)
    .setRanges([range])
    .build();
  const greenRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND($H3<>""; $H3<$C3)')
    .setBackground(COLOR_FACT_UNDER)
    .setRanges([range])
    .build();

  const rules = sheet.getConditionalFormatRules().filter(function(rule) {
    return !isColumnHRule_(rule);
  });
  rules.push(redRule);
  rules.push(greenRule);
  sheet.setConditionalFormatRules(rules);
});

SpreadsheetApp.getUi().alert("Успіх!", "Умовне форматування для стовпчика H успішно застосовано до всіх аркушів робітників.", SpreadsheetApp.getUi().ButtonSet.OK);
}

function isColumnHRule_(rule) {
const ranges = rule.getRanges();
if (!ranges.length) return false;
return ranges.every(function(range) {
  return range.getColumn() === 8 && range.getLastColumn() === 8;
});
}

var WORKER_HEADERS_ = ["назва", "кількість", "завантаженість", "дата додавання", "дія", "початок", "кінець", "факт"];

function alignWorkerSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var aligned = [];
  var skipped = [];

  ss.getSheets().forEach(function(sheet) {
    if (!isWorkerTaskSheet_(sheet)) return;
    var headers = sheet.getRange(1, 1, 1, 8).getValues()[0].map(function(value) {
      return String(value || "").trim().toLowerCase();
    });
    var matches = WORKER_HEADERS_.every(function(name, index) {
      var header = headers[index];
      if (index === 3) return header === "дата додавання" || header === "дата добавлення";
      return header === name;
    });
    if (!matches) {
      skipped.push(sheet.getName());
      Logger.log("skip " + sheet.getName() + " | " + headers.join(" | "));
      return;
    }

    var lastRow = Math.max(sheet.getLastRow(), 100);
    var factRange = sheet.getRange("H3:H" + lastRow);
    var redRule = SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($H3<>""; $H3>$C3)')
      .setBackground(COLOR_FACT_OVER)
      .setRanges([factRange])
      .build();
    var greenRule = SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($H3<>""; $H3<$C3)')
      .setBackground(COLOR_FACT_UNDER)
      .setRanges([factRange])
      .build();
    var rules = sheet.getConditionalFormatRules().filter(function(rule) {
      return !isSingleColumnRule_(rule, 7) && !isColumnHRule_(rule);
    });
    rules.push(redRule);
    rules.push(greenRule);
    sheet.setConditionalFormatRules(rules);
    aligned.push(sheet.getName());
  });

  var text = "Вирівняно аркушів: " + aligned.length + ".";
  if (skipped.length) text += " Пропущено, бо шапка інша: " + skipped.join(", ") + ".";
  ss.toast(text, "Виконавці", 10);
}

function isSingleColumnRule_(rule, column) {
  var ranges = rule.getRanges();
  if (!ranges.length) return false;
  return ranges.every(function(range) {
    return range.getColumn() === column && range.getLastColumn() === column;
  });
}


/**
 * СКАНУВАННЯ ВСІХ АРКУШІВ (Автоматичний таймер фіксації часу)
 */
function checkAllSheetsColors() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ss.getSheets();
  var timeZone = Session.getScriptTimeZone();
  var dateOnly = Utilities.formatDate(new Date(), timeZone, "dd.MM.yyyy");
  var dateTime = Utilities.formatDate(new Date(), timeZone, "dd.MM.yyyy HH:mm:ss");

  for (var s = 0; s < sheets.length; s++) {
    var sheet = sheets[s];
    var sheetName = sheet.getName();
    var lowerSheetName = sheetName.toLowerCase().trim();

    if (isNamedSheetSkipped_(sheetName, WORKER_SHEETS_IGNORE)) continue;

    var lastRow = sheet.getLastRow();
    if (lastRow < 3) continue;

    var rangeA = sheet.getRange(3, 1, lastRow - 2, 1);
    var backgrounds = rangeA.getBackgrounds();

    if (lowerSheetName === "порезка") {
      var rangeI = sheet.getRange(3, 9, lastRow - 2, 1);
      var valuesI = rangeI.getValues();
      var updatedI = false;

      for (var i = 0; i < backgrounds.length; i++) {
        var hexColor = backgrounds[i][0].toLowerCase();
        var colorType = checkColorType(hexColor);
        if ((colorType === 'blue' || colorType === 'green') && !valuesI[i][0]) {
          valuesI[i][0] = dateOnly;
          updatedI = true;
        }
      }
      if (updatedI) rangeI.setValues(valuesI);
    } else {
      var rangeFGH = sheet.getRange(3, 6, lastRow - 2, 3);
      var valuesFGH = rangeFGH.getValues();
      var updatedFGH = false;

      for (var i = 0; i < backgrounds.length; i++) {
        var hexColor = backgrounds[i][0].toLowerCase();
        var colorType = checkColorType(hexColor);

        if (colorType === 'blue' && !valuesFGH[i][0]) {
          valuesFGH[i][0] = dateTime;
          updatedFGH = true;
        }
        if (colorType === 'green' && !valuesFGH[i][1]) {
          valuesFGH[i][1] = dateTime;
          updatedFGH = true;
        }

        if (valuesFGH[i][0] && valuesFGH[i][1] && !valuesFGH[i][2]) {
          var decimalMinutes = calculateDecimalMinutes(valuesFGH[i][0], valuesFGH[i][1]);
          if (decimalMinutes !== null && decimalMinutes !== "") {
            valuesFGH[i][2] = decimalMinutes;
            updatedFGH = true;
          }
        }
      }
      if (updatedFGH) rangeFGH.setValues(valuesFGH);
    }
  }
}

/**
 * Головна функція пошуку по всіх аркушах
 */
function searchAcrossSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var response = ui.prompt("Пошук по всіх аркушах", "Введіть деталь або текст для пошуку (по стовпчику A):", ui.ButtonSet.OK_CANCEL);
  if (response.getSelectedButton() !== ui.Button.OK) return;
  var query = response.getResponseText().trim();
  if (!query) return;
  
  var startTime = new Date().getTime();
  
  var userEmail = Session.getActiveUser().getEmail();
  var userName = userEmail ? userEmail.split("@")[0] : "користувача";
  var searchSheetName = "Результати (" + userName + ")";
  var searchSheet = ss.getSheetByName(searchSheetName);
  if (!searchSheet) {
    searchSheet = ss.insertSheet(searchSheetName);
  } else {
    searchSheet.clear();
  }
  
  searchSheet.appendRow(["Аркуш", "Рядок", "Знайдений текст", "Посилання на позицію"]);
  searchSheet.getRange("A1:D1").setFontWeight("bold").setBackground("#e0e0e0");
  
  var finder = ss.createTextFinder(query).matchCase(false);
  var matches = finder.findAll();
  var results = [];
  
  for (var i = 0; i < matches.length; i++) {
    var cell = matches[i];
    var sheet = cell.getSheet();
    var sheetName = sheet.getName();
    
    if (isNamedSheetSkipped_(sheetName, SEARCH_SHEETS_IGNORE)) {
      continue;
    }
    
    if (cell.getColumn() === 1) {
      var rowNum = cell.getRow();
      var cellAddress = "A" + rowNum;
      var internalLink = '#gid=' + sheet.getSheetId() + '&range=' + cellAddress;
      
      results.push([
        sheetName,
        "Рядок " + rowNum,
        cell.getValue(),
        '=HYPERLINK("' + internalLink + '"; "Перейти до комірки ' + cellAddress + '")'
      ]);
    }
  }
  var executionTime = ((new Date().getTime() - startTime) / 1000).toFixed(2);
  
  if (results.length > 0) {
    var valuesOnly = results.map(function(row) {
      return [row[0], row[1], row[2]];
    });
    var formulasOnly = results.map(function(row) {
      return [row[3]];
    });
    
    searchSheet.getRange(2, 1, results.length, 3).setValues(valuesOnly);
    searchSheet.getRange(2, 4, results.length, 1).setFormulas(formulasOnly);
    ss.setActiveSheet(searchSheet);
    ui.alert("Пошук завершено!", "Знайдено позицій: " + results.length + "\nЧас виконання: " + executionTime + " сек.", ui.ButtonSet.OK);
  } else {
    ui.alert("Нічого не знайдено", "Запиту: \"" + query + "\" немає в стовпчику A.\nЧас виконання: " + executionTime + " сек.", ui.ButtonSet.OK);
  }
}

/**
 * Розрахунок різниці часу у десяткових хвилинах
 */
function calculateDecimalMinutes(startStr, endStr) {
  try {
    var parseDate = function(str) {
      if (str instanceof Date) return str;
      var parts = String(str).split(" ");
      if (parts.length < 2) return null;
      var d = parts[0].split(".");
      var t = parts[1].split(":");
      return new Date(d[2], d[1] - 1, d[0], t[0], t[1], t[2]);
    };

    var startDate = parseDate(startStr);
    var endDate = parseDate(endStr);

    if (!startDate || !endDate) return "";

    var diffMs = endDate.getTime() - startDate.getTime();
    if (diffMs < 0) return "";

    var totalSeconds = diffMs / 1000;
    var minutes = totalSeconds / 60;

    return Math.round(minutes * 100) / 100;
  } catch(e) {
    return "";
  }
}

/**
 * Визначення будь-яких відтінків через колірний тон (Hue)
 */
function checkColorType(hex) {
  if (!hex || hex.indexOf('#') !== 0 || hex.length !== 7) return 'other';
  var r = parseInt(hex.substring(1, 3), 16) / 255;
  var g = parseInt(hex.substring(3, 5), 16) / 255;
  var b = parseInt(hex.substring(5, 7), 16) / 255;

  var max = Math.max(r, g, b);
  var min = Math.min(r, g, b);
  var delta = max - min;

  if (delta === 0) return 'other';

  var hue = 0;
  if (max === r) {
    hue = ((g - b) / delta) % 6;
  } else if (max === g) {
    hue = (b - r) / delta + 2;
  } else {
    hue = (r - g) / delta + 4;
  }

  hue = Math.round(hue * 60);
  if (hue < 0) hue += 360;

  if (hue >= 70 && hue <= 165) return 'green';
  if (hue >= 166 && hue <= 260) return 'blue';

  return 'other';
}
function formatEndOfPositionBorders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet(); 

  const lastRow = sheet.getLastRow();
  const targetCols = 6; // 6 стовпців — це рівно від A до F включно
  if (lastRow < 2) return;

  // Беремо всі значення першого стовпця (стовпець A з назвою деталі/позиції) з 2-го рядка
  const values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();

  // Очищаємо попередні горизонтальні межі (верхню та нижню) для стовпців A:F
  const dataRange = sheet.getRange(2, 1, lastRow - 1, targetCols);
  dataRange.setBorder(false, null, false, null, null, false);

  for (let i = 0; i < values.length; i++) {
    const currentItem = String(values[i][0]).trim();
    const nextItem = (i + 1 < values.length) ? String(values[i + 1][0]).trim() : '';

    // Якщо поточний рядок не порожній, а наступний має іншу назву (або це кінець таблиці)
    if (currentItem !== '' && currentItem !== nextItem) {
      const rowNum = i + 2;
      // Ставимо товсту НИЖНЮ межу тільки на стовпці A:F (6 стовпців)
      sheet.getRange(rowNum, 1, 1, targetCols).setBorder(
        null, null, true, null, null, null,
        '#000000',
        SpreadsheetApp.BorderStyle.SOLID_THICK
      );
    }
  }
}

/**
 * Колонка E на аркуші робітника: «Обрати» фарбує назву бірюзовим,
 * «Зробив» — зеленим. Час початку і кінця дописується одразу.
 */
function applyStatusChoice_(e) {
  var range = e.range;
  if (!range || range.getNumRows() !== 1 || range.getNumColumns() !== 1) return;
  if (range.getColumn() !== 5 || range.getRow() < 3) return;

  var sheet = range.getSheet();
  if (!isWorkerTaskSheet_(sheet)) return;

  var choice = e.value ? String(e.value).trim().toLowerCase() : "";
  if (choice !== "обрати" && choice !== "взяв" && choice !== "зробив") return;

  var row = range.getRow();
  var nameCell = sheet.getRange(row, 1);
  if (!String(nameCell.getValue() || "").trim()) return;

  var timeZone = Session.getScriptTimeZone();
  var dateTime = Utilities.formatDate(new Date(), timeZone, "dd.MM.yyyy HH:mm:ss");
  var startCell = sheet.getRange(row, 6);
  var endCell = sheet.getRange(row, 7);
  var factCell = sheet.getRange(row, 8);

  if (choice === "обрати" || choice === "взяв") {
    nameCell.setBackground("#00ffff");
    if (!startCell.getValue()) startCell.setValue(dateTime);
    range.setBackground("#00ffff");
    range.setFontSize(10);
    range.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Зробив"], true).setAllowInvalid(true).build());
  } else {
    if (!startCell.getValue()) {
      range.clearContent();
      range.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Взяв"], true).setAllowInvalid(false).build());
      SpreadsheetApp.getActiveSpreadsheet().toast("Спочатку Взяв", "Дія", 5);
      return;
      }
      range.setBackground("#00ff00");
      range.setFontSize(10);
      range.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Зробив"], true).setAllowInvalid(false).build());
    nameCell.setBackground("#00ff00");
    if (!endCell.getValue()) endCell.setValue(dateTime);
    if (startCell.getValue() && endCell.getValue() && !factCell.getValue()) {
      var minutes = calculateDecimalMinutes(startCell.getValue(), endCell.getValue());
      if (minutes !== "" && minutes !== null) factCell.setValue(minutes);
    }
    markWorkerFinishedOnTask_(sheet.getName(), nameCell.getValue(), sheet.getRange(row, 2).getValue());
  }
}

function isWorkerTaskSheet_(sheet) {
  var name = sheet.getName().toLowerCase().trim();
  if (name.indexOf("результати") === 0 || WORKER_SHEETS_IGNORE.indexOf(name) !== -1) return false;
  return String(sheet.getRange("A1").getValue() || "").trim().toLowerCase() === "назва";
}

function applyStatusDropdowns() {
restoreTookThenDone();
return;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(["Обрати", "Зробив"], true)
    .setAllowInvalid(false)
    .build();
  var count = 0;

  ss.getSheets().forEach(function(sheet) {
    if (!isWorkerTaskSheet_(sheet)) return;
    if (!String(sheet.getRange("E1").getValue() || "").trim()) {
      sheet.getRange("E1").setValue("Дія");
    }
    sheet.getRange("E3:E1000").setDataValidation(rule);
    count++;
  });

  SpreadsheetApp.getUi().alert("Вибір «Обрати / Зробив» поставлено на аркушах: " + count);
}

/**
 * Після «Зробив» закреслює ім'я робітника в ланцюжку на аркуші «Завдання».
 * Коли закреслені всі імена цього рядка, рядок A:E стає зеленим.
 */
function markWorkerFinishedOnTask_(workerName, detailLabel, qty) {
  var taskSheet = getSheetCaseInsensitive(SpreadsheetApp.getActiveSpreadsheet(), "Завдання");
  if (!taskSheet) return;

  var lastRow = taskSheet.getLastRow();
  if (lastRow < 4) return;

  var cleanDetail = cleanDetailName(detailLabel);
  var worker = String(workerName || "").trim();
  if (!cleanDetail || !worker) return;

  var height = lastRow - 3;
  var names = taskSheet.getRange(4, 1, height, 1).getValues();
  var qtys = taskSheet.getRange(4, 2, height, 1).getValues();
  var chains = taskSheet.getRange(4, 4, height, 1).getRichTextValues();

  var qtyNum = (qty === "" || qty === null || qty === undefined) ? null : Number(qty);
  var exact = [];
  var loose = [];

  for (var i = 0; i < names.length; i++) {
    if (cleanDetailName(names[i][0]) !== cleanDetail) continue;
    var rich = chains[i][0];
    if (!chainHasWorker_(rich.getText(), worker)) continue;
    var token = findUnstruckToken_(rich, worker);
    if (!token) continue;

    var item = { row: i + 4, rich: rich, token: token };
    var rowQty = Number(qtys[i][0]);
    if (qtyNum !== null && !isNaN(qtyNum) && !isNaN(rowQty) && rowQty === qtyNum) exact.push(item);
    else loose.push(item);
  }

  // Якщо однакова деталь і кількість виписані кілька разів,
  // закреслюємо нижній рядок: це щойно видане завдання.
  var hit = exact.length ? exact[exact.length - 1] : (loose.length === 1 ? loose[0] : null);
  if (!hit) return;

  var updated = applyStrikethrough_(hit.rich, hit.token.start, hit.token.end);
  taskSheet.getRange(hit.row, 4).setRichTextValue(updated);

  if (chainAllWorkersStruck_(updated)) {
    taskSheet.getRange(hit.row, 1, 1, 5).setBackground("#b6d7a8");
  }
}

function chainTokens_(text) {
  var parts = String(text || "").split(",");
  var tokens = [];
  var offset = 0;
  for (var i = 0; i < parts.length; i++) {
    var part = parts[i];
    var core = part.trim();
    if (core) {
      var lead = part.indexOf(core);
      tokens.push({ text: core, start: offset + lead, end: offset + lead + core.length });
    }
    offset += part.length + 1;
  }
  return tokens;
}

function chainHasWorker_(text, workerName) {
  var want = String(workerName).trim().toLowerCase();
  var tokens = chainTokens_(text);
  for (var i = 0; i < tokens.length; i++) {
    if (tokens[i].text.toLowerCase() === want) return true;
  }
  return false;
}

function findUnstruckToken_(rich, workerName) {
  var want = String(workerName).trim().toLowerCase();
  var tokens = chainTokens_(rich.getText());
  for (var i = 0; i < tokens.length; i++) {
    if (tokens[i].text.charAt(0) === "[") continue;
    if (tokens[i].text.toLowerCase() !== want) continue;
    if (!isRangeStruck_(rich, tokens[i].start, tokens[i].end)) return tokens[i];
  }
  return null;
}

function chainAllWorkersStruck_(rich) {
  var tokens = chainTokens_(rich.getText());
  var workers = 0;
  for (var i = 0; i < tokens.length; i++) {
    if (tokens[i].text.charAt(0) === "[") return false;
    workers++;
    if (!isRangeStruck_(rich, tokens[i].start, tokens[i].end)) return false;
  }
  return workers > 0;
}

function isRangeStruck_(rich, start, end) {
  var runs = rich.getRuns();
  var pos = start;
  while (pos < end) {
    var run = null;
    for (var i = 0; i < runs.length; i++) {
      if (runs[i].getStartIndex() <= pos && pos < runs[i].getEndIndex()) {
        run = runs[i];
        break;
      }
    }
    if (!run || !run.getTextStyle().isStrikethrough()) return false;
    pos = run.getEndIndex();
  }
  return start < end;
}

function applyStrikethrough_(rich, start, end) {
  var text = rich.getText();
  var builder = SpreadsheetApp.newRichTextValue().setText(text);
  var strike = SpreadsheetApp.newTextStyle().setStrikethrough(true).build();
  var runs = rich.getRuns();
  for (var i = 0; i < runs.length; i++) {
    var runStart = runs[i].getStartIndex();
    var runEnd = runs[i].getEndIndex();
    if (runStart >= runEnd) continue;
    if (runs[i].getTextStyle().isStrikethrough()) {
      builder.setTextStyle(runStart, runEnd, strike);
    }
  }
  if (start < end) builder.setTextStyle(start, end, strike);
  return builder.build();
}
function restoreTookThenDone() {
var ss = SpreadsheetApp.getActiveSpreadsheet();
var tookOnly = SpreadsheetApp.newDataValidation().requireValueInList(["Взяв"], true).setAllowInvalid(false).build();
var afterTook = SpreadsheetApp.newDataValidation().requireValueInList(["Зробив"], true).setAllowInvalid(true).build();
var doneOnly = SpreadsheetApp.newDataValidation().requireValueInList(["Зробив"], true).setAllowInvalid(false).build();
var count = 0;

ss.getSheets().forEach(function(sheet) {
  if (!isWorkerTaskSheet_(sheet)) return;
  var last = sheet.getLastRow();
  var e = String(sheet.getRange(1, 5).getValue() || "").trim().toLowerCase();
  var f = String(sheet.getRange(1, 6).getValue() || "").trim().toLowerCase();
  var g = String(sheet.getRange(1, 7).getValue() || "").trim().toLowerCase();
  var extra = (e === "взяв" && f === "зробив") || ((f === "зробив" || f === "") && g === "початок");
  var doneFlags = [];
  if (extra && last >= 3) doneFlags = sheet.getRange(3, 6, last - 2, 1).getValues();
  if (extra) sheet.deleteColumn(6);

  sheet.getRange("E:E").clearDataValidations();
  sheet.getRange(1, 5).setValue("Дія").setFontSize(10).setFontColor("#000000").setFontWeight("bold");
  if (sheet.getColumnWidth(5) < 130) sheet.setColumnWidth(5, 140);

  var height = Math.max(last, 1000) - 2;
  var cells = sheet.getRange(3, 5, height, 1);
  cells.setFontSize(10);
  cells.setFontColor("#000000");
  cells.setVerticalAlignment("middle");
  if (last < 3) {
    cells.setDataValidation(tookOnly);
    count++;
    return;
  }

  var n = last - 2;
  var names = sheet.getRange(3, 1, n, 1).getValues();
  var colors = sheet.getRange(3, 1, n, 1).getBackgrounds();
  var actions = sheet.getRange(3, 5, n, 1).getValues();
  var starts = sheet.getRange(3, 6, n, 1).getValues();
  var ends = sheet.getRange(3, 7, n, 1).getValues();
  var out = [];
  var bgs = [];
  var rules = [];
  for (var i = 0; i < n; i++) {
    var name = String(names[i][0] || "").trim();
    var color = String(colors[i][0] || "").toLowerCase();
    var text = String(actions[i][0] || "").trim().toLowerCase();
    var flagged = doneFlags[i] && (doneFlags[i][0] === true || String(doneFlags[i][0]).toLowerCase() === "true" || String(doneFlags[i][0]).toLowerCase() === "зробив");
    var started = !!starts[i][0] || color === "#00ffff" || text === "взяв" || text === "обрати" || text === "true";
    var done = !!ends[i][0] || color === "#00ff00" || text === "зробив" || flagged;
    if (!name) {
      out.push([""]);
      bgs.push([null]);
      rules.push([tookOnly]);
    } else if (done) {
      out.push(["Зробив"]);
      bgs.push(["#00ff00"]);
      rules.push([doneOnly]);
    } else if (started) {
      out.push(["Взяв"]);
      bgs.push(["#00ffff"]);
      rules.push([afterTook]);
    } else {
      out.push([""]);
      bgs.push([null]);
      rules.push([tookOnly]);
    }
  }
  var block = sheet.getRange(3, 5, n, 1);
  block.setValues(out);
  block.setBackgrounds(bgs);
  block.setDataValidations(rules);
  if (n < height) sheet.getRange(3 + n, 5, height - n, 1).setDataValidation(tookOnly);
  count++;
});
ss.toast("Вибір «Взяв», потім «Зробив» повернуто на аркушах: " + count, "Дія", 8);
}
