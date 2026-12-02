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

var WORKER_SHEETS_IGNORE = ["таблиця", "приход", "чистік", "задачі", "калькулятор розрахунку", "рівень", "довідник деталей", "завдання", "доступ", "зараз", "діаграма"];
var SEARCH_SHEETS_IGNORE = ["таблиця", "приход", "чистік", "зараз", "діаграма"];
var CUTTING_SPECS = ["відрізна", "пило-отрезная", "пило-відрізна", "заготівельна(різання)", "отрезная"];
var WELDING_SPECS = ["дуговая сварка в смеси инертных и активных газов плавящимся электродом", "дугове зварювання в інертних газах електродом, що не плавиться, з присадним металом", "зварювання"];
var CLEANING_SPECS = ["зачищення", "зачистка"];
var ASSIGNED_ROW_COLORS = ["#e0e0e0", "#d9d9d9", "#cccccc"];
var COLOR_ROW_ASSIGNED = "#e0e0e0";
var COLOR_ROW_FAILED = "#FADBD8";
var COLOR_ROW_NEW = "#fff2cc";
var COLOR_ROW_READY = "#ffff00";
var COLOR_ROW_URGENT = "#6fa8dc";
var COLOR_FACT_OVER = "#EA9999";
var COLOR_FACT_UNDER = "#B6D7A8";
var COLOR_ACCESS_LINKED = "#00ff00";
var COLOR_PRESENCE_WORK = "#00ffff";
var COLOR_PRESENCE_IDLE = "#f4cccc";
var COLOR_PRESENCE_OUT = "#eeeeee";
var PRESENCE_IDLE_MS = 4 * 60 * 60 * 1000;
var ACCESS_SEEN_COL = 6;
var ACCESS_LEFT_COL = 7;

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
    ensureUrgentHeader_();
    const ui = SpreadsheetApp.getUi();
    ui.createMenu('🚀 Автоматизація')
      .addItem('Розподілити завдання', 'distributeTasks')
      .addItem('QR деталі', 'showDetailQr')
      .addItem('Пошук по всіх аркушах', 'searchAcrossSheets')
      .addItem('Застосувати форматування', 'applyConditionalFormattingToAllSheets')
    .addItem('Вирівняти аркуші виконавців', 'alignWorkerSheets')
      .addItem('Поставити вибір «Обрати / Зробив»', 'applyStatusDropdowns')
      .addItem('Оновити аркуш «Зараз»', 'refreshWhoIsWorking')
      .addItem('Аркуш «Відпустки»', 'buildAbsenceSheet')
    .addSeparator()
    .addItem('Оновити аркуш «Меню»', 'buildNavigationSheet')
      .addToUi();
  }

function ensureUrgentHeader_() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Завдання");
  if (!sheet) return;
  if (!String(sheet.getRange(3, 6).getValue() || "").trim()) {
    sheet.getRange(3, 6).setValue("Терміново").setFontWeight("bold").setFontColor("#000000");
  }
  ensureUrgentCheckboxes_(sheet);
  ensureTimeHeader_(sheet);
}

function ensureUrgentCheckboxes_(sheet) {
  var last = sheet.getMaxRows();
  if (last < 4) return;
  var range = sheet.getRange(4, 6, last - 3, 1);
  range.setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().setAllowInvalid(false).build());
  range.setHorizontalAlignment("center");
  var used = sheet.getLastRow();
  if (used < 4) return;
  var height = used - 3;
  var values = sheet.getRange(4, 6, height, 1).getValues();
  var out = [];
  var dirty = false;
  for (var i = 0; i < values.length; i++) {
    var current = values[i][0];
    if (current === true || current === false) {
      out.push([current]);
      continue;
    }
    dirty = true;
    out.push([isUrgentMark_(current)]);
  }
  if (dirty) sheet.getRange(4, 6, height, 1).setValues(out);
}

function ensureTimeHeader_(sheet) {
  if (!sheet) return;
  if (!String(sheet.getRange(3, 7).getValue() || "").trim()) {
    sheet.getRange(3, 7).setValue("Час").setFontWeight("bold").setFontColor("#000000");
  }
}

function buildNavigationSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var logicOrder = ["завдання", "довідник деталей", "рівень"];
  var skipAsWorker = ["меню", "таблиця", "приход", "чистік", "задачі", "калькулятор розрахунку", "рівень", "довідник деталей", "завдання", "доступ", "зараз", "діаграма"];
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
    applyMadeCount_(e);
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
ensureUrgentHeader_();

const loaded = loadWorkers_(levelSheet);
const partsCatalog = loadPartsCatalog_(catalogSheet);
const workerState = loadWorkerState_(ss, loaded.workers);
const lastTaskRow = taskSheet.getLastRow();
if (lastTaskRow < 4) return;

const height = lastTaskRow - 3;
const taskDataRaw = taskSheet.getRange(4, 1, height, 7).getValues();
const taskBgColors = taskSheet.getRange(4, 1, height, 1).getBackgrounds();
const now = new Date();
const timeZone = ss.getSpreadsheetTimeZone();
markAbsences_(ss, workerState, now, timeZone);
const timestamp = Utilities.formatDate(now, timeZone, "dd.MM.yyyy HH:mm");
const takenTimes = {};
for (var timeIndex = 0; timeIndex < taskDataRaw.length; timeIndex++) {
  var usedTime = normalizeDetailTime_(taskDataRaw[timeIndex][6]);
  if (usedTime) takenTimes[usedTime] = true;
}

const plans = [];
const missingParts = [];

taskDataRaw.forEach(function(row, index) {
  const rawName = row[0] ? String(row[0]) : "";
  const quantity = Number(row[1]) || 0;
  const project = row[2] ? String(row[2]).trim() : "";
  const direction = row[3] ? String(row[3]).trim() : "";
  const rowColor = String(taskBgColors[index][0] || "").toLowerCase();
  const rowNum = index + 4;

  if (direction) return;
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
  plan.time = normalizeDetailTime_(row[6]) || nextDetailTime_(takenTimes, timeZone);
  Object.keys(plan.rowsByWorker).forEach(function(workerName) {
    if (plan.rowsByWorker[workerName]) plan.rowsByWorker[workerName][3] = plan.time;
  });
  plan.project = project;
  plan.urgent = isUrgentMark_(row[5]);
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
plans.forEach(function(plan) {
  if (plan.ok && plan.time) taskSheet.getRange(plan.row, 7).setValue(plan.time);
});
if (!writeError) strikeIssuedCutters_(taskSheet, plans);

const missingSheets = [];
Object.keys(workerState).forEach(function(name) {
  if (!workerState[name].hasSheet) missingSheets.push(name);
});
blockedSheets.forEach(function(name) {
  if (missingSheets.indexOf(name) === -1) missingSheets.push(name);
});

var docFile = null;
var docError = "";
if (!writeError) {
  try {
    docFile = appendAssignedPartsToDoc_(plans);
  } catch (err) {
    docError = err && err.message ? err.message : String(err);
  }
}

let message = "Обробка завершена!\n• Розподілено позицій: " + assignedCount;
var awayToday = [];
Object.keys(workerState).forEach(function(name) {
  if (workerState[name].absent) awayToday.push(name + " (" + workerState[name].absent.toLowerCase() + ")");
});
if (awayToday.length) message += "\n\nСьогодні без нової роботи:\n• " + awayToday.join("\n• ");
if (missingSheets.length) message += "\n\n⚠️ Не знайдено аркуші для робітників:\n• " + missingSheets.join("\n• ");
if (missingParts.length) message += "\n\nНе вдалося розподілити повністю:\n• " + uniqueTexts_(missingParts).join("\n• ");
if (writeError) message += "\n\nЗапис на аркуші перервано. Ці рядки лишились рожевими.\nПеред повтором перевірте, чи не з'явились жовті рядки.\n" + writeError;
if (docError) message += "\n\nWord-файл не записано: " + docError;
showDistributeResult_(message, docFile);
}

function showDistributeResult_(message, docFile) {
  var html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#000;line-height:1.45;">';
  html += '<div style="white-space:pre-wrap;">' + escapeHtml_(message) + '</div>';
  if (docFile && docFile.base64) {
    html += '<p style="margin:16px 0 0;"><button onclick="saveDocx()" style="padding:6px 16px;">Завантажити docx</button></p>';
    html += '<script>function saveDocx(){var bin=atob(' + JSON.stringify(docFile.base64) + ');';
    html += 'var bytes=new Uint8Array(bin.length);for(var i=0;i<bin.length;i++)bytes[i]=bin.charCodeAt(i);';
    html += 'var file=new Blob([bytes],{type:"application/vnd.openxmlformats-officedocument.wordprocessingml.document"});';
    html += 'var link=document.createElement("a");link.href=URL.createObjectURL(file);';
    html += 'link.download=' + JSON.stringify(docFile.name) + ';document.body.appendChild(link);link.click();}</script>';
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

  var cards = ready.map(function(plan) {
    return {
      name: String(plan.detailName),
      qty: plan.quantity === 0 || plan.quantity ? String(plan.quantity) : "",
      date: plan.time ? String(plan.time) : "",
      project: plan.project ? String(plan.project) : "",
      steps: (plan.steps || []).map(function(step) {
        return { spec: step.spec ? String(step.spec) : "", worker: step.worker ? String(step.worker) : "" };
      })
    };
  });
  var blob = buildTasksDocx_(cards);
  return { name: blob.getName(), base64: Utilities.base64Encode(blob.getBytes()) };
}

function buildTasksDocx_(cards) {
  var pages = [];
  for (var i = 0; i < cards.length; i += 4) {
    var group = cards.slice(i, i + 4);
    while (group.length < 4) group.push(null);
    pages.push(group);
  }
  var body = pages.map(function(group, index) {
    return docxPage_(group, index > 0, index * 2 + 1);
  }).join("");
  var documentXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    '<w:body>' + body + docxSectPr_() + '</w:body></w:document>';
  var blobs = [
    Utilities.newBlob(docxContentTypes_(), 'application/xml', '[Content_Types].xml'),
    Utilities.newBlob(docxRootRels_(), 'application/xml', '_rels/.rels'),
    Utilities.newBlob(documentXml, 'application/xml', 'word/document.xml'),
    Utilities.newBlob(docxDocumentRels_(), 'application/xml', 'word/_rels/document.xml.rels'),
    Utilities.newBlob(docxStyles_(), 'application/xml', 'word/styles.xml')
  ];
  var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd.MM.yyyy HH-mm-ss");
  return Utilities.zip(blobs, "Завдання — деталі " + stamp + ".docx").setContentType(
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
  );
}

function docxPage_(group, pageBreakBefore, arrowId) {
  var breakP = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
  var fields = [group[0], group[1], group[2], group[3]];
  var ops = [group[1], group[0], group[3], group[2]];
  return (pageBreakBefore ? breakP : '') +
    docxRightArrow_(arrowId) + docxCardTable_(fields, 'fields') +
    breakP +
    docxCardTable_(ops, 'ops');
}

function docxRightArrow_(id) {
  return '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="1" w:lineRule="exact"/></w:pPr><w:r><w:drawing>' +
    '<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
    '<wp:simplePos x="0" y="0"/>' +
    '<wp:positionH relativeFrom="page"><wp:posOffset>10352130</wp:posOffset></wp:positionH>' +
    '<wp:positionV relativeFrom="page"><wp:posOffset>3725155</wp:posOffset></wp:positionV>' +
    '<wp:extent cx="220000" cy="110000"/>' +
    '<wp:effectExtent l="0" t="0" r="0" b="0"/>' +
    '<wp:wrapNone/>' +
    '<wp:docPr id="' + id + '" name="Arrow' + id + '"/>' +
    '<wp:cNvGraphicFramePr/>' +
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    '<wps:wsp><wps:cNvSpPr/><wps:spPr>' +
    '<a:xfrm><a:off x="0" y="0"/><a:ext cx="220000" cy="110000"/></a:xfrm>' +
    '<a:prstGeom prst="rightArrow"><a:avLst/></a:prstGeom>' +
    '<a:solidFill><a:srgbClr val="000000"/></a:solidFill>' +
    '</wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>';
}

function docxCardTable_(group, kind) {
  var col = '8059';
  var grid = '<w:tblGrid><w:gridCol w:w="' + col + '"/><w:gridCol w:w="' + col + '"/></w:tblGrid>';
  var rows = '';
  for (var i = 0; i < 4; i += 2) {
    var cells = docxSlot_(group[i], kind, 0) + docxSlot_(group[i + 1], kind, 1);
    rows += '<w:tr>' + docxRowProps_('5400', true) + cells + '</w:tr>';
  }
  return '<w:tbl>' + docxTableProps_('16118', '8', 0) + grid + rows + '</w:tbl>';
}

function docxSlot_(card, kind) {
  if (kind === 'ops') return docxOpsCell_(card, '8059');
  return docxFieldCell_(card, '8059', '2418', '5641');
}

function docxBlankCell_(width) {
  return '<w:tc><w:tcPr><w:tcW w:w="' + width + '" w:type="dxa"/></w:tcPr><w:p/></w:tc>';
}

function docxFieldCell_(card, cellW, labelW, valueW) {
  var values = cardValues_(card);
  var rows = CARD_LABELS_.map(function(label, index) {
    var labelCell = label === 'Довжина прутка, кількість'
      ? docxLinesCell_(['Довжина прутка,', 'кількість'], labelW, true, false)
      : docxTextCell_(label, labelW, true, false);
    return '<w:tr>' + docxRowProps_('650', true) + labelCell + docxTextCell_(values[index], valueW, false, false) + '</w:tr>';
  }).join('');
  var innerW = String(Number(labelW) + Number(valueW));
  return docxHostCell_(cellW, '<w:tbl>' + docxTableProps_(innerW, '8') +
    '<w:tblGrid><w:gridCol w:w="' + labelW + '"/><w:gridCol w:w="' + valueW + '"/></w:tblGrid>' +
    rows + '</w:tbl>');
}

function docxOpsCell_(card, cellW) {
  var steps = card && card.steps ? card.steps : [];
  var qty = card && card.qty ? card.qty : '';
  var tableW = Number(cellW);
  var colOp = Math.round(tableW * 0.30);
  var colQty = Math.round(tableW * 0.15);
  var widths = [String(colOp), String(colOp), String(colQty), String(tableW - colOp * 2 - colQty)];
  var header = ['Операція', 'Виконавець', 'Кільк.', 'ОТК'].map(function(label, index) {
    return docxTextCell_(label, widths[index], true, true);
  }).join('');
  var project = card && card.project ? String(card.project) : '';
  var body = '';
  var count = Math.max(10, steps.length);
  var bodyH = Math.floor(4520 / count);
  for (var i = 0; i < count; i++) {
    var step = steps[i];
    body += '<w:tr>' + docxRowProps_(String(bodyH), true) +
      docxTextCell_(step ? step.spec : '', widths[0], false, false, 20) +
      docxTextCell_(step ? step.worker : '', widths[1], false, false, 24) +
      docxTextCell_(step ? qty : '', widths[2], false, true) +
      docxTextCell_('', widths[3], false, false) + '</w:tr>';
  }
  return docxHostCell_(cellW, '<w:tbl>' + docxTableProps_(cellW, '8', 20) +
    '<w:tblGrid><w:gridCol w:w="' + widths[0] + '"/><w:gridCol w:w="' + widths[1] + '"/>' +
    '<w:gridCol w:w="' + widths[2] + '"/><w:gridCol w:w="' + widths[3] + '"/></w:tblGrid>' +
    '<w:tr>' + docxRowProps_('320', true) + docxSpanCell_(project, cellW, 4, true, true, 28) + '</w:tr>' +
    '<w:tr>' + docxRowProps_('360', true) + header + '</w:tr>' + body + '</w:tbl>');
}

function docxHostCell_(width, inner) {
  return '<w:tc><w:tcPr><w:tcW w:w="' + width + '" w:type="dxa"/><w:vAlign w:val="top"/></w:tcPr>' +
    inner + '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="1" w:lineRule="exact"/></w:pPr></w:p></w:tc>';
}

function cardValues_(card) {
  if (!card) return ['', '', '', '', '', '', '', ''];
  return ['', card.name || '', '', '', card.qty || '', '', card.project || '', card.date || ''];
}

function docxSpanCell_(text, width, span, bold, center, size) {
  var font = size || 28;
  return '<w:tc><w:tcPr><w:tcW w:w="' + width + '" w:type="dxa"/><w:gridSpan w:val="' + span + '"/>' +
    '<w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr>' + (center ? '<w:jc w:val="center"/>' : '') +
    '<w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:rPr>' +
    '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>' +
    '<w:sz w:val="' + font + '"/><w:szCs w:val="' + font + '"/><w:color w:val="000000"/>' +
    (bold ? '<w:b/><w:bCs/>' : '') +
    '</w:rPr><w:t xml:space="preserve">' + xmlEscape_(text) + '</w:t></w:r></w:p></w:tc>';
}

function docxTextCell_(text, width, bold, center, size) {
  return docxLinesCell_([text], width, bold, center, size);
}

function docxLinesCell_(lines, width, bold, center, size) {
  var font = size || 28;
  var paras = lines.map(function(line) {
    return '<w:p><w:pPr>' + (center ? '<w:jc w:val="center"/>' : '') +
      '<w:spacing w:before="0" w:after="0"/></w:pPr>' +
      '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>' +
      '<w:sz w:val="' + font + '"/><w:szCs w:val="' + font + '"/><w:color w:val="000000"/>' +
      (bold ? '<w:b/><w:bCs/>' : '') +
      '</w:rPr><w:t xml:space="preserve">' + xmlEscape_(line) + '</w:t></w:r></w:p>';
  }).join('');
  return '<w:tc><w:tcPr><w:tcW w:w="' + width + '" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>' + paras + '</w:tc>';
}

function docxRowProps_(height, exact) {
  return '<w:trPr><w:trHeight w:val="' + height + '" w:hRule="' + (exact ? 'exact' : 'atLeast') + '"/><w:cantSplit/></w:trPr>';
}

function docxTableProps_(width, border, pad) {
  var vert = pad == null ? 40 : pad;
  var side = pad == null ? 60 : pad;
  var edge = '<w:top w:val="single" w:sz="' + border + '" w:space="0" w:color="000000"/>' +
    '<w:left w:val="single" w:sz="' + border + '" w:space="0" w:color="000000"/>' +
    '<w:bottom w:val="single" w:sz="' + border + '" w:space="0" w:color="000000"/>' +
    '<w:right w:val="single" w:sz="' + border + '" w:space="0" w:color="000000"/>' +
    '<w:insideH w:val="single" w:sz="' + border + '" w:space="0" w:color="000000"/>' +
    '<w:insideV w:val="single" w:sz="' + border + '" w:space="0" w:color="000000"/>';
  return '<w:tblPr><w:tblW w:w="' + width + '" w:type="dxa"/><w:tblInd w:w="0" w:type="dxa"/><w:tblLayout w:type="fixed"/>' +
    '<w:tblBorders>' + edge + '</w:tblBorders>' +
    '<w:tblCellMar><w:top w:w="' + vert + '" w:type="dxa"/><w:left w:w="' + side + '" w:type="dxa"/>' +
    '<w:bottom w:w="' + vert + '" w:type="dxa"/><w:right w:w="' + side + '" w:type="dxa"/></w:tblCellMar></w:tblPr>';
}

function docxSectPr_() {
  return '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>' +
    '<w:pgMar w:top="360" w:right="360" w:bottom="360" w:left="360" w:header="200" w:footer="200" w:gutter="0"/>' +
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

function absenceSheet_(ss) {
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var key = sheets[i].getName().toLowerCase().replace(/\s+/g, "");
    if (key.indexOf("відпустк") === 0) return sheets[i];
  }
  return null;
}

function buildAbsenceSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var level = ss.getSheetByName("Рівень");
  if (!level) {
    ui.alert("Аркуш «Рівень» не знайдено.");
    return;
  }
  var people = loadWorkers_(level).workers.filter(function(worker) {
    return !isWorkerCncMachine(worker.name, worker.specs);
  });
  var sheet = absenceSheet_(ss);
  if (!sheet) sheet = ss.insertSheet("Відпустки");

  var headG = String(sheet.getRange(1, 7).getValue() || "").toLowerCase();
  var headH = String(sheet.getRange(1, 8).getValue() || "").toLowerCase();
  var headerReady = headG.indexOf("відпуст") !== -1 || headH.indexOf("лікар") !== -1;
  if (!headerReady) {
    var title = String(sheet.getRange(1, 1).getValue() || "").toLowerCase().replace(/['’\s]/g, "");
    var looksLikeHeader = title === "імя" || title === "имя" || title === "працівник" || title === "прізвище" || title === "фио";
    if (String(sheet.getRange(1, 1).getValue() || "").trim() && !looksLikeHeader) sheet.insertRowBefore(1);
  }

  sheet.getRange(1, 1).setValue("Ім'я");
  sheet.getRange(1, 7).setValue("Відпустка");
  sheet.getRange(1, 8).setValue("Лікарняний");
  sheet.getRange(1, 1, 1, 8).setFontWeight("bold").setFontColor("#000000").setBackground("#fff2cc");
  sheet.getRange(1, 7).setNote("Період: 02.12.2026-20.12.2026. Кілька відпусток пишіть у цій самій клітинці через кому.");
  sheet.getRange(1, 8).setNote("Період: 02.12.2026-06.12.2026. Другий і наступний лікарняний дописуйте в цю саму клітинку через кому.");
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 180);
  sheet.setColumnWidth(7, 420);
  sheet.setColumnWidth(8, 420);
  sheet.getRange("G:H").setNumberFormat("@").setWrap(true);

  var existing = {};
  var last = sheet.getLastRow();
  if (last >= 2) {
    var have = sheet.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < have.length; i++) {
      var key = String(have[i][0] || "").replace(/\s+/g, " ").trim().toLowerCase();
      if (key) existing[key] = true;
    }
  }
  var add = [];
  people.forEach(function(worker) {
    var key = worker.name.replace(/\s+/g, " ").trim().toLowerCase();
    if (!key || existing[key]) return;
    add.push([worker.name]);
    existing[key] = true;
  });
  if (add.length) sheet.getRange(Math.max(sheet.getLastRow(), 1) + 1, 1, add.length, 1).setValues(add);
  sheet.activate();
  ui.alert("Аркуш «" + sheet.getName() + "» готовий.\n\nG — відпустка, H — лікарняний.\nПеріод: 02.12.2026-20.12.2026.\nДругий термін дописуйте в ту саму клітинку через кому.");
}

function markAbsences_(ss, workerState, now, timeZone) {
  var sheet = absenceSheet_(ss);
  if (!sheet || sheet.getLastRow() < 1) return;
  var names = Object.keys(workerState);
  var today = Utilities.formatDate(now, timeZone, "yyyy-MM-dd");
  var year = absenceYear_(sheet.getName(), now, timeZone);
  var last = sheet.getLastRow();
  var width = Math.max(sheet.getLastColumn(), 8);
  var values = sheet.getRange(1, 1, last, width).getValues();
  var start = 0;
  var headB = String(values[0][1] || "").toLowerCase();
  var headG = String(values[0][6] || "").toLowerCase();
  var headH = String(values[0][7] || "").toLowerCase();
  if (headB.indexOf("піб") !== -1 || headB.indexOf("праців") !== -1 || headG.indexOf("відпуст") !== -1 || headG.indexOf("термін") !== -1 || headH.indexOf("лікар") !== -1) start = 1;
  for (var i = start; i < values.length; i++) {
    var name = "";
    var limit = Math.min(6, values[i].length);
    for (var c = 0; c < limit && !name; c++) name = matchWorkerName_(values[i][c], names);
    if (!name || !workerState[name]) continue;
    if (isWorkerCncMachine(name, workerState[name].specs)) continue;
    var sick = periodContainsDay_(values[i][7], today, timeZone);
    var vacation = periodContainsDay_(values[i][6], today, timeZone)
      || monthCoversDay_(values[i][2], values[i][3], year, today)
      || monthCoversDay_(values[i][4], values[i][5], year, today);
    if (sick) workerState[name].absent = "Лікарняний";
    else if (vacation) workerState[name].absent = "Відпустка";
  }
}

var ABSENCE_MONTHS_ = {
  "січень": 1, "лютий": 2, "березень": 3, "квітень": 4, "травень": 5, "червень": 6,
  "липень": 7, "серпень": 8, "вересень": 9, "жовтень": 10, "листопад": 11, "грудень": 12
};

function matchWorkerName_(value, workerNames) {
  var text = String(value || "").replace(/\s+/g, " ").trim().toLowerCase();
  if (!text) return "";
  var exact = "";
  var best = "";
  var bestLength = 0;
  for (var i = 0; i < workerNames.length; i++) {
    var name = String(workerNames[i] || "").replace(/\s+/g, " ").trim();
    var key = name.toLowerCase();
    if (!key) continue;
    if (text === key) exact = name;
    if (text === key || text.indexOf(key + " ") === 0) {
      if (key.length > bestLength) {
        best = name;
        bestLength = key.length;
      }
    }
  }
  return exact || best;
}

function absenceYear_(sheetName, now, timeZone) {
  var found = String(sheetName || "").match(/20\d{2}/);
  if (found) return Number(found[0]);
  return Number(Utilities.formatDate(now, timeZone, "yyyy"));
}

function monthPeriod_(monthText, days, year) {
  var month = ABSENCE_MONTHS_[String(monthText || "").trim().toLowerCase()];
  var count = Number(String(days == null ? "" : days).replace(",", "."));
  if (!month || !(count > 0) || !year) return null;
  var last = new Date(Date.UTC(year, month, 0)).getUTCDate();
  var endDay = Math.min(Math.floor(count), last);
  var monthTextKey = month < 10 ? "0" + month : String(month);
  var dayText = endDay < 10 ? "0" + endDay : String(endDay);
  return { from: year + "-" + monthTextKey + "-01", to: year + "-" + monthTextKey + "-" + dayText };
}

function monthCoversDay_(monthText, days, year, todayKey) {
  var period = monthPeriod_(monthText, days, year);
  return !!(period && todayKey >= period.from && todayKey <= period.to);
}

function dayKeyFromParts_(dd, mm, yyyy) {
  var d = String(dd);
  var m = String(mm);
  if (d.length < 2) d = "0" + d;
  if (m.length < 2) m = "0" + m;
  return yyyy + "-" + m + "-" + d;
}

function periodContainsDay_(value, todayKey, timeZone) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, timeZone, "yyyy-MM-dd") === todayKey;
  }
  var text = String(value || "").trim();
  if (!text) return false;
  var parts = text.split(/[,;\n]+/);
  for (var i = 0; i < parts.length; i++) {
    var piece = parts[i].trim();
    if (!piece) continue;
    var range = piece.match(/(\d{1,2})\.(\d{1,2})\.(\d{4})\s*[-–—]\s*(\d{1,2})\.(\d{1,2})\.(\d{4})/);
    if (range) {
      var from = dayKeyFromParts_(range[1], range[2], range[3]);
      var to = dayKeyFromParts_(range[4], range[5], range[6]);
      if (from > to) {
        var swap = from;
        from = to;
        to = swap;
      }
      if (todayKey >= from && todayKey <= to) return true;
      continue;
    }
    var one = piece.match(/(\d{1,2})\.(\d{1,2})\.(\d{4})/);
    if (one && dayKeyFromParts_(one[1], one[2], one[3]) === todayKey) return true;
  }
  return false;
}

function absentForSpec_(workerState, specClean) {
  var notes = [];
  Object.keys(workerState).forEach(function(name) {
    var worker = workerState[name];
    if (!worker.absent || worker.specs.indexOf(specClean) === -1) return;
    var note = worker.absent + ": " + name;
    if (notes.indexOf(note) === -1) notes.push(note);
  });
  return notes;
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
const absenceNotes = [];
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
    var away = absentForSpec_(workerState, specClean);
    if (away.length) {
      away.forEach(function(note) {
        if (absenceNotes.indexOf(note) === -1) absenceNotes.push(note);
      });
      missingParts.push(detailName + " (" + away.join(", ") + ", операція '" + op.spec + "')");
    } else {
      missingParts.push(detailName + " (операція '" + op.spec + "')");
    }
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
  if (absenceNotes.length) {
    dValue += (dValue ? " " : "") + "[" + absenceNotes.join(", ") + "]";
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
  if (!worker.hasSheet || worker.absent) return false;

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

function isUrgentMark_(value) {
  if (value === true) return true;
  var text = String(value || "").trim().toLowerCase();
  return text === "так" || text === "true" || text === "терміново" || text === "срочно" || text === "срочная";
}

function isCutterName_(name) {
  var text = String(name || "").toLowerCase();
  return text.indexOf("різальник") !== -1 || text.indexOf("резальщик") !== -1;
}

function writeWorkerRows_(plans, workerState) {
const buckets = {};
plans.forEach(function(plan) {
  if (!plan.ok) return;
  plan.workerNames.forEach(function(workerName, index) {
    if (!buckets[workerName]) buckets[workerName] = [];
    var cutter = isCutterName_(workerName);
    buckets[workerName].push({
      values: plan.rowsByWorker[workerName],
      color: cutter ? "#00ff00" : (plan.urgent && index === 0 ? COLOR_ROW_URGENT : COLOR_ROW_NEW),
      time: plan.time || "",
      done: cutter
    });
  });
});

let count = 0;
Object.keys(buckets).forEach(function(workerName) {
  const worker = workerState[workerName];
  const rows = buckets[workerName];
  const nextRow = Math.max(worker.sheet.getLastRow() + 1, 3);
  const range = worker.sheet.getRange(nextRow, 1, rows.length, 4);
  range.setValues(rows.map(function(row) { return row.values; }));
  range.setBackgrounds(rows.map(function(row) {
    return [row.color, row.color, row.color, row.color];
  }));
  worker.sheet.getRange(nextRow, 1, rows.length, 1).setNotes(rows.map(function(row) {
    return [row.time || ""];
  }));
  worker.sheet.getRange(nextRow, 5, rows.length, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(["Взяв"], true).setAllowInvalid(true).build()
  );
  var doneRule = SpreadsheetApp.newDataValidation().requireValueInList(["Зробив"], true).setAllowInvalid(false).build();
  var wroteDone = false;
  rows.forEach(function(row, index) {
    if (!row.done) return;
    wroteDone = true;
    var line = nextRow + index;
    var qty = row.values[1];
    var actionCell = worker.sheet.getRange(line, 5);
    actionCell.setValue("Зробив").setBackground("#00ff00").setFontSize(10).setFontColor("#000000").setDataValidation(doneRule);
    worker.sheet.getRange(line, 9).setValue(qty);
    worker.sheet.getRange(line, 10).setValue(0);
  });
  if (wroteDone) {
    if (!String(worker.sheet.getRange(1, 9).getValue() || "").trim()) {
      worker.sheet.getRange(1, 9).setValue("Зроблено").setFontWeight("bold").setFontColor("#000000");
    }
    if (!String(worker.sheet.getRange(1, 10).getValue() || "").trim()) {
      worker.sheet.getRange(1, 10).setValue("Залишилось").setFontWeight("bold").setFontColor("#000000");
    }
  }
  sortWorkerSheetByColor_(worker.sheet);
  count += rows.length;
});
return count;
}

function strikeIssuedCutters_(taskSheet, plans) {
  plans.forEach(function(plan) {
    if (!plan.ok || !plan.row) return;
    var cutter = "";
    for (var i = 0; i < plan.workerNames.length; i++) {
      if (isCutterName_(plan.workerNames[i])) {
        cutter = plan.workerNames[i];
        break;
      }
    }
    if (!cutter) return;
    var cell = taskSheet.getRange(plan.row, 4);
    var rich = cell.getRichTextValue();
    var text = rich && rich.getText ? rich.getText() : "";
    if (!text) text = String(cell.getValue() || "");
    if (!text || !chainHasWorker_(text, cutter)) return;
    if (!rich || !rich.getText()) rich = SpreadsheetApp.newRichTextValue().setText(text).build();
    var token = findUnstruckToken_(rich, cutter);
    if (!token) return;
    var updated = applyStrikethrough_(rich, token.start, token.end);
    cell.setRichTextValue(updated);
    var nextName = nextWorkerAfter_(updated, token);
    if (nextName) highlightNextWorkerDetail_(nextName, plan.detailName, plan.quantity, !!plan.urgent, plan.time);
    if (chainLastWorkerStruck_(updated)) taskSheet.getRange(plan.row, 1, 1, 5).setBackground("#b6d7a8");
  });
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
      markWorkerFinishedOnTask_(sheet.getName(), nameCell.getValue(), sheet.getRange(row, 2).getValue(), nameCell.getNote());
    }
    sortWorkerSheetByColor_(sheet);
  }

  function workerRowColorRank_(color) {
    var value = String(color || "").toLowerCase();
    if (value === "#00ff00") return 0;
    if (value === "#00ffff") return 1;
    if (value === "#6fa8dc" || value === "#ff0000") return 2;
    if (value === "#ffff00") return 3;
    if (value === "#fff2cc") return 4;
    return 5;
  }

  function sortWorkerSheetByColor_(sheet) {
    if (!sheet || !isWorkerTaskSheet_(sheet)) return;
    var last = sheet.getLastRow();
    if (last < 4) return;
    var count = last - 2;
    var colors = sheet.getRange(3, 1, count, 1).getBackgrounds();
    var desired = [];
    var ordered = true;
    var previous = -1;
    for (var i = 0; i < count; i++) {
      desired.push(i);
      var rank = workerRowColorRank_(colors[i][0]);
      if (rank < previous) ordered = false;
      previous = rank;
    }
    if (ordered) return;

    desired.sort(function(a, b) {
      var diff = workerRowColorRank_(colors[a][0]) - workerRowColorRank_(colors[b][0]);
      return diff !== 0 ? diff : a - b;
    });

    var pos = [];
    for (var p = 0; p < count; p++) pos.push(p + 3);
    for (var dest = 0; dest < count; dest++) {
      var orig = desired[dest];
      var fromRow = pos[orig];
      var toRow = dest + 3;
      if (fromRow === toRow) continue;
      if (fromRow > toRow) {
        sheet.moveRows(sheet.getRange(fromRow + ":" + fromRow), toRow);
        for (var k = 0; k < count; k++) {
          if (pos[k] >= toRow && pos[k] < fromRow) pos[k]++;
        }
      } else {
        sheet.moveRows(sheet.getRange(fromRow + ":" + fromRow), toRow + 1);
        for (var n = 0; n < count; n++) {
          if (pos[n] > fromRow && pos[n] <= toRow) pos[n]--;
        }
      }
      pos[orig] = toRow;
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
   * Після «Зробив» закреслює ім'я робітника в ланцюжку на аркуші «Завдання»
   * і фарбує цю деталь яскраво-жовтим на аркуші наступного.
   * Коли закреслене останнє ім'я цього рядка, рядок A:E стає зеленим.
   */
  function markWorkerFinishedOnTask_(workerName, detailLabel, qty, detailTime) {
    var taskSheet = getSheetCaseInsensitive(SpreadsheetApp.getActiveSpreadsheet(), "Завдання");
    if (!taskSheet) return;
  
    var lastRow = taskSheet.getLastRow();
    if (lastRow < 4) return;
  
    var cleanDetail = cleanDetailName(detailLabel);
    var worker = String(workerName || "").trim();
    var wantTime = normalizeDetailTime_(detailTime);
    if (!cleanDetail || !worker) return;
  
    var height = lastRow - 3;
    var names = taskSheet.getRange(4, 1, height, 1).getValues();
    var qtys = taskSheet.getRange(4, 2, height, 1).getValues();
    var chains = taskSheet.getRange(4, 4, height, 1).getRichTextValues();
    var times = taskSheet.getRange(4, 7, height, 1).getValues();
  
    var qtyNum = (qty === "" || qty === null || qty === undefined) ? null : Number(qty);
    var exact = [];
    var loose = [];
    var timed = [];
  
    for (var i = 0; i < names.length; i++) {
      if (cleanDetailName(names[i][0]) !== cleanDetail) continue;
      var rich = chains[i][0];
      if (!chainHasWorker_(rich.getText(), worker)) continue;
      var token = findUnstruckToken_(rich, worker);
      if (!token) continue;
  
      var rowQty = Number(qtys[i][0]);
      var item = { row: i + 4, rich: rich, token: token, qty: rowQty };
      var rowTime = normalizeDetailTime_(times[i][0]);
      if (wantTime && rowTime === wantTime) timed.push(item);
      if (qtyNum !== null && !isNaN(qtyNum) && !isNaN(rowQty) && rowQty === qtyNum) exact.push(item);
      else loose.push(item);
    }
  
    // Однаковий рядок береться за часом із колонки «Час».
    var pool = timed.length ? timed : (exact.length ? exact : (loose.length === 1 ? loose : []));
    if (timed.length && qtyNum !== null && !isNaN(qtyNum)) {
      var sameQty = [];
      for (var q = 0; q < timed.length; q++) {
        if (Math.abs(timed[q].qty - qtyNum) <= 0.0001) sameQty.push(timed[q]);
      }
      if (sameQty.length) pool = sameQty;
    }
    var hit = pool.length ? pool[pool.length - 1] : null;
    if (!hit) return;
  
    var updated = applyStrikethrough_(hit.rich, hit.token.start, hit.token.end);
    taskSheet.getRange(hit.row, 4).setRichTextValue(updated);
    highlightNextWorkerDetail_(nextWorkerAfter_(updated, hit.token), cleanDetail, qtyNum, isUrgentMark_(taskSheet.getRange(hit.row, 6).getValue()), wantTime);

    if (chainLastWorkerStruck_(updated)) {
      taskSheet.getRange(hit.row, 1, 1, 5).setBackground("#b6d7a8");
    }
  }

  function nextWorkerAfter_(rich, token) {
    var tokens = chainTokens_(rich.getText());
    var found = false;
    for (var i = 0; i < tokens.length; i++) {
      if (!found) {
        if (tokens[i].start === token.start) found = true;
        continue;
      }
      if (tokens[i].text.charAt(0) === "[") continue;
      return tokens[i].text;
    }
    return "";
  }

  function highlightNextWorkerDetail_(nextName, cleanDetail, qtyNum, urgent, detailTime) {
    if (!nextName || !cleanDetail) return;
    var sheet = getSheetCaseInsensitive(SpreadsheetApp.getActiveSpreadsheet(), nextName);
    if (!sheet) return;
    var last = sheet.getLastRow();
    if (last < 3) return;

    var count = last - 2;
    var names = sheet.getRange(3, 1, count, 1).getValues();
    var notes = sheet.getRange(3, 1, count, 1).getNotes();
    var qtys = sheet.getRange(3, 2, count, 1).getValues();
    var actions = sheet.getRange(3, 5, count, 1).getValues();
    var wantTime = normalizeDetailTime_(detailTime);
    var hitRow = 0;
    var looseRow = 0;
    for (var i = 0; i < count; i++) {
      if (cleanDetailName(names[i][0]) !== cleanDetail) continue;
      var rowQty = Number(qtys[i][0]);
      if (qtyNum !== null && !isNaN(qtyNum) && !isNaN(rowQty) && rowQty !== qtyNum) continue;
      if (String(actions[i][0] || "").trim().toLowerCase() === "зробив") continue;
      var note = String(notes[i][0] || "").trim();
      if (wantTime && note === wantTime) hitRow = i + 3;
      else if (!note) looseRow = i + 3;
      else if (!wantTime) hitRow = i + 3;
    }
    if (!hitRow && looseRow) {
      hitRow = looseRow;
      if (wantTime) sheet.getRange(hitRow, 1).setNote(wantTime);
    }
    if (!hitRow) return;
    sheet.getRange(hitRow, 1, 1, 4).setBackground(urgent ? COLOR_ROW_URGENT : COLOR_ROW_READY);
    sortWorkerSheetByColor_(sheet);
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
  
  function chainLastWorkerStruck_(rich) {
    var tokens = chainTokens_(rich.getText());
    var last = null;
    for (var i = 0; i < tokens.length; i++) {
      if (tokens[i].text.charAt(0) === "[") continue;
      last = tokens[i];
    }
    if (!last) return false;
    return isRangeStruck_(rich, last.start, last.end);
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

/**
 * Сторінка сканера відкриває це посилання:
 * .../exec?code=НАЗВА&action=start&back=https://.../scan/
 * Ім'я виконавця не передається. Черга береться з «Направлення».
 */
function doGet(e) {
  var params = (e && e.parameter) || {};
  var code = String(params.code || "").trim();
  var action = String(params.action || "start").trim().toLowerCase();
  var back = String(params.back || "");
  if (!code) return workerAppPage_();
  if (action === "log" || action === "скан") {
    return logScanPage_(code, back);
  }
  if (action !== "start" && action !== "початок") {
    return scanPage_("Немає такої дії", "Зараз сканер передає лише початок роботи.", back);
  }

  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    lock.waitLock(20000);
    locked = true;
    var result = startDetailByScan_(code);
    return scanPage_(result.title, result.text, back);
  } catch (err) {
    if (!locked) {
      return scanPage_("Зайнято", "Таблиця зайнята іншим скануванням. Зачекайте кілька секунд і скануйте знову.", back);
    }
    return scanPage_("Помилка", String(err && err.message ? err.message : err), back);
  } finally {
    if (locked) lock.releaseLock();
  }
}

function logScanPage_(code, back) {
  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    lock.waitLock(20000);
    locked = true;
    var result = appendScanLog_(code);
    return scanPage_(result.title, result.text, back);
  } catch (err) {
    if (!locked) {
      return scanPage_("Зайнято", "Таблиця зайнята іншим скануванням. Зачекайте кілька секунд і скануйте знову.", back);
    }
    return scanPage_("Помилка", String(err && err.message ? err.message : err), back);
  } finally {
    if (locked) lock.releaseLock();
  }
}

function appendScanLog_(text) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Скан");
  if (!sheet) {
    sheet = ss.insertSheet("Скан");
    sheet.getRange("A1").setValue("Скан").setFontWeight("bold");
    sheet.getRange("C1").setFormula('=IMAGE("https://quickchart.io/qr?text=Ylian&size=300&margin=1")');
    sheet.setRowHeight(1, 320);
    sheet.setColumnWidth(3, 320);
  }
  var next = Math.max(sheet.getLastRow(), 1) + 1;
  sheet.getRange(next, 1).setValue(text);
  return { title: "Записано", text: "На аркуші «Скан» додано: " + text };
}

function startDetailByScan_(raw) {
  var parsed = parseScanCode_(raw);
  if (!parsed.name) return { title: "Порожній код", text: "У коді немає назви деталі." };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var taskSheet = getSheetCaseInsensitive(ss, "Завдання");
  if (!taskSheet) return { title: "Немає аркуша", text: "Аркуш «Завдання» не знайдено." };

  var lastRow = taskSheet.getLastRow();
  if (lastRow < 4) return { title: "Не знайдено", text: "На аркуші «Завдання» немає цієї деталі." };

  var height = lastRow - 3;
  var names = taskSheet.getRange(4, 1, height, 1).getValues();
  var qtys = taskSheet.getRange(4, 2, height, 1).getValues();
  var chains = taskSheet.getRange(4, 4, height, 1).getRichTextValues();
  var times = taskSheet.getRange(4, 7, height, 1).getValues();
  var hits = [];

  for (var i = 0; i < names.length; i++) {
    if (cleanDetailName(names[i][0]) !== parsed.name) continue;
    var rowQty = Number(qtys[i][0]);
    if (parsed.qty !== null && !isNaN(parsed.qty) && !isNaN(rowQty) && rowQty !== parsed.qty) continue;
    var rowTime = normalizeDetailTime_(times[i][0]);
    if (parsed.time && rowTime !== parsed.time) continue;
    var worker = currentChainWorker_(chains[i][0]);
    if (!worker) continue;
    hits.push({ qty: rowQty, worker: worker, time: rowTime });
  }

  if (!hits.length) {
    return { title: "Не знайдено", text: "Деталь «" + parsed.name + "» немає в черзі або ланцюжок уже закритий." };
  }

  var open = [];
  var begun = [];
  var finished = [];
  for (var h = 0; h < hits.length; h++) {
    var hit = hits[h];
    var sheet = getSheetCaseInsensitive(ss, hit.worker);
    if (!sheet) continue;
    var found = findWorkerDetailRow_(sheet, parsed.name, isNaN(hit.qty) ? null : hit.qty, hit.time);
    if (!found) continue;
    hit.sheet = sheet;
    hit.found = found;
    if (found.waiting) open.push(hit);
    else if (found.started) begun.push(hit);
    else if (found.done) finished.push(hit);
  }

  if (open.length > 1) {
    var lines = [];
    for (var o = 0; o < open.length; o++) lines.push(open[o].worker + ", кількість " + open[o].qty + (open[o].time ? ", " + open[o].time : ""));
    return { title: "Кілька деталей", text: "Однакових деталей кілька. Зробіть QR ще раз: у коді має бути час із колонки «Час».\n" + lines.join("\n") };
  }
  if (open.length === 1) {
    var one = open[0];
    if (one.found.bind && one.time) one.sheet.getRange(one.found.waiting, 1).setNote(one.time);
    var marked = markWorkerTook_(one.sheet, one.found.waiting);
    if (!marked.ok) {
      return { title: "Вже почато", text: one.worker + " уже взяв «" + parsed.name + "». Початок: " + marked.time };
    }
    return { title: "Взято", text: one.worker + " почав «" + parsed.name + "», кількість " + one.qty + (one.time ? ", " + one.time : "") + ". Початок: " + marked.time };
  }
  if (begun.length) {
    var current = begun[begun.length - 1];
    var startVal = current.sheet.getRange(current.found.started, 6).getValue();
    return { title: "Вже почато", text: current.worker + " уже взяв «" + parsed.name + "». Початок: " + startVal };
  }
  if (finished.length) {
    return { title: "Вже зроблено", text: "Поточний крок для «" + parsed.name + "» уже закритий." };
  }
  return { title: "Немає рядка", text: "У виконавця з черги немає цієї деталі на аркуші." };
}

function parseScanCode_(raw) {
  var text = String(raw || "").replace(/\u00a0/g, " ").trim();
  var qty = null;
  var time = "";
  var name = text;
  var split = text.split("|");
  if (split.length >= 2) {
    var last = split[split.length - 1].trim();
    if (isDetailTime_(last)) {
      time = last;
      split = split.slice(0, -1);
      last = split.length ? split[split.length - 1].trim() : "";
    }
    if (split.length >= 2 && /^\d+(\.\d+)?$/.test(last.replace(",", "."))) {
      qty = Number(last.replace(",", "."));
      split = split.slice(0, -1);
    }
    name = split.join("|").trim();
  }
  return { name: cleanDetailName(name), qty: qty, time: time };
}

function isDetailTime_(value) {
  return /^\d{2}\.\d{2}\.\d{4} \d{2}:\d{2}:\d{2}$/.test(String(value || "").trim());
}

function normalizeDetailTime_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), "dd.MM.yyyy HH:mm:ss");
  }
  var text = String(value || "").trim();
  return isDetailTime_(text) ? text : "";
}

function parentDetailTime_(note) {
  var lead = String(note || "").split(" · ")[0].trim();
  return normalizeDetailTime_(lead);
}

function nextDetailTime_(taken, timeZone) {
  var stamp = new Date();
  var text = Utilities.formatDate(stamp, timeZone, "dd.MM.yyyy HH:mm:ss");
  while (taken[text]) {
    stamp = new Date(stamp.getTime() + 1000);
    text = Utilities.formatDate(stamp, timeZone, "dd.MM.yyyy HH:mm:ss");
  }
  taken[text] = true;
  return text;
}

function currentChainWorker_(rich) {
  if (!rich) return "";
  var tokens = chainTokens_(rich.getText());
  for (var i = 0; i < tokens.length; i++) {
    if (tokens[i].text.charAt(0) === "[") continue;
    if (!isRangeStruck_(rich, tokens[i].start, tokens[i].end)) return tokens[i].text;
  }
  return "";
}

function findWorkerDetailRow_(sheet, cleanDetail, qtyNum, time) {
  var last = sheet.getLastRow();
  if (last < 3) return null;
  var count = last - 2;
  var names = sheet.getRange(3, 1, count, 1).getValues();
  var notes = sheet.getRange(3, 1, count, 1).getNotes();
  var qtys = sheet.getRange(3, 2, count, 1).getValues();
  var actions = sheet.getRange(3, 5, count, 1).getValues();
  var starts = sheet.getRange(3, 6, count, 1).getValues();
  var waiting = 0;
  var started = 0;
  var done = 0;
  var loose = 0;
  for (var i = 0; i < count; i++) {
    if (cleanDetailName(names[i][0]) !== cleanDetail) continue;
    var rowQty = Number(qtys[i][0]);
    if (qtyNum !== null && !isNaN(qtyNum) && !isNaN(rowQty) && rowQty !== qtyNum) continue;
    var action = String(actions[i][0] || "").trim().toLowerCase();
    var row = i + 3;
    var note = String(notes[i][0] || "").trim();
    if (time && note !== time) {
      if (!note && action !== "зробив" && action !== "взяв" && action !== "обрати" && !starts[i][0]) loose = row;
      continue;
    }
    if (action === "зробив") done = row;
    else if (action === "взяв" || action === "обрати" || starts[i][0]) started = row;
    else waiting = row;
  }
  if (time && !waiting && !started && !done && loose) return { waiting: loose, started: 0, done: 0, bind: true };
  if (!waiting && !started && !done) return null;
  return { waiting: waiting, started: started, done: done, bind: false };
}

function markWorkerTook_(sheet, row) {
  var nameCell = sheet.getRange(row, 1);
  var actionCell = sheet.getRange(row, 5);
  var startCell = sheet.getRange(row, 6);
  var action = String(actionCell.getValue() || "").trim().toLowerCase();
  if (action === "зробив") return { ok: false, reason: "done", time: startCell.getValue() };
  if (action === "взяв" || action === "обрати" || startCell.getValue()) {
    return { ok: false, reason: "started", time: startCell.getValue() };
  }
  var dateTime = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd.MM.yyyy HH:mm:ss");
  actionCell.clearDataValidations();
  actionCell.setValue("Взяв");
  actionCell.setBackground("#00ffff");
  actionCell.setFontSize(10);
  actionCell.setFontColor("#000000");
  actionCell.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Зробив"], true).setAllowInvalid(true).build());
  nameCell.setBackground("#00ffff");
  startCell.setValue(dateTime);
  sortWorkerSheetByColor_(sheet);
  return { ok: true, time: dateTime };
}

function markWorkerRelease_(sheet, row) {
  var nameCell = sheet.getRange(row, 1);
  var actionCell = sheet.getRange(row, 5);
  var startCell = sheet.getRange(row, 6);
  var action = String(actionCell.getValue() || "").trim().toLowerCase();
  if (action === "зробив") return { ok: false, reason: "done" };
  if (action !== "взяв" && action !== "обрати") return { ok: false, reason: "not-taken" };
  var note = String(nameCell.getNote() || "").trim();
  var parent = parentDetailTime_(note);
  var color = parent && note !== parent ? COLOR_ROW_READY : COLOR_ROW_NEW;
  actionCell.clearContent();
  actionCell.setBackground(color);
  actionCell.setFontSize(10);
  actionCell.setFontColor("#000000");
  actionCell.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Взяв"], true).setAllowInvalid(false).build());
  nameCell.setBackground(color);
  startCell.clearContent();
  sortWorkerSheetByColor_(sheet);
  return { ok: true };
}

function markWorkerDone_(sheet, row) {
  var nameCell = sheet.getRange(row, 1);
  var actionCell = sheet.getRange(row, 5);
  var startCell = sheet.getRange(row, 6);
  var endCell = sheet.getRange(row, 7);
  var factCell = sheet.getRange(row, 8);
  var action = String(actionCell.getValue() || "").trim().toLowerCase();
  if (action === "зробив") return { ok: false, reason: "done", time: endCell.getValue() };
  if (!startCell.getValue()) return { ok: false, reason: "need-start" };
  var dateTime = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd.MM.yyyy HH:mm:ss");
  actionCell.clearDataValidations();
  actionCell.setValue("Зробив");
  actionCell.setBackground("#00ff00");
  actionCell.setFontSize(10);
  actionCell.setFontColor("#000000");
  actionCell.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Зробив"], true).setAllowInvalid(false).build());
  nameCell.setBackground("#00ff00");
  if (!endCell.getValue()) endCell.setValue(dateTime);
  if (!factCell.getValue()) {
    var minutes = calculateDecimalMinutes(startCell.getValue(), endCell.getValue());
    if (minutes !== "" && minutes !== null) factCell.setValue(minutes);
  }
  var note = String(nameCell.getNote() || "").trim();
  var parent = parentDetailTime_(note);
  if (!(parent && note !== parent)) {
    markWorkerFinishedOnTask_(sheet.getName(), nameCell.getValue(), sheet.getRange(row, 2).getValue(), note);
  }
  sortWorkerSheetByColor_(sheet);
  return { ok: true, time: dateTime };
}

function releasePartialToNext_(fromSheet, row, amount) {
  var give = Number(amount);
  if (!(give > 0)) return { ok: false };
  var nameCell = fromSheet.getRange(row, 1);
  var clean = cleanDetailName(nameCell.getValue());
  var parentTime = parentDetailTime_(nameCell.getNote());
  var taskSheet = getSheetCaseInsensitive(SpreadsheetApp.getActiveSpreadsheet(), "Завдання");
  if (!taskSheet || taskSheet.getLastRow() < 4 || !clean) return { ok: false };
  var height = taskSheet.getLastRow() - 3;
  var names = taskSheet.getRange(4, 1, height, 1).getValues();
  var chains = taskSheet.getRange(4, 4, height, 1).getRichTextValues();
  var flags = taskSheet.getRange(4, 6, height, 1).getValues();
  var times = taskSheet.getRange(4, 7, height, 1).getValues();
  var hit = -1;
  for (var i = 0; i < names.length; i++) {
    if (cleanDetailName(names[i][0]) !== clean) continue;
    if (parentTime && normalizeDetailTime_(times[i][0]) === parentTime) {
      hit = i;
      break;
    }
    if (hit < 0) hit = i;
  }
  if (hit < 0) return { ok: false };
  var rich = chains[hit][0];
  var token = findUnstruckToken_(rich, fromSheet.getName());
  if (!token) {
    var tokens = chainTokens_(rich.getText());
    var want = fromSheet.getName().trim().toLowerCase();
    for (var t = 0; t < tokens.length; t++) {
      if (tokens[t].text.toLowerCase() === want) {
        token = tokens[t];
        break;
      }
    }
  }
  if (!token) return { ok: false };
  var nextName = nextWorkerAfter_(rich, token);
  if (!nextName) return { ok: false, last: true };
  var nextSheet = getSheetCaseInsensitive(SpreadsheetApp.getActiveSpreadsheet(), nextName);
  if (!nextSheet) return { ok: false, worker: nextName };

  var srcRow = 0;
  var looseRow = 0;
  var looseQty = -1;
  var label = "";
  var last = nextSheet.getLastRow();
  if (last >= 3) {
    var count = last - 2;
    var nNames = nextSheet.getRange(3, 1, count, 1).getValues();
    var nNotes = nextSheet.getRange(3, 1, count, 1).getNotes();
    var nQtys = nextSheet.getRange(3, 2, count, 1).getValues();
    var nActions = nextSheet.getRange(3, 5, count, 1).getValues();
    var nStarts = nextSheet.getRange(3, 6, count, 1).getValues();
    for (var r = 0; r < count; r++) {
      if (cleanDetailName(nNames[r][0]) !== clean) continue;
      if (!label) label = nNames[r][0];
      var act = String(nActions[r][0] || "").trim().toLowerCase();
      if (act === "взяв" || act === "обрати" || act === "зробив" || nStarts[r][0]) continue;
      var nNote = String(nNotes[r][0] || "").trim();
      if (parentTime && nNote === parentTime) {
        srcRow = r + 3;
        label = nNames[r][0];
        continue;
      }
      if (parentTime && nNote) continue;
      var rowQty = Number(nQtys[r][0]);
      if (rowQty > looseQty) {
        looseQty = rowQty;
        looseRow = r + 3;
        label = nNames[r][0];
      }
    }
  }
  if (!srcRow) srcRow = looseRow;
  if (!label) return { ok: false, worker: nextName };

  var srcQty = srcRow ? Number(nextSheet.getRange(srcRow, 2).getValue()) : 0;
  var srcLoad = srcRow ? Number(nextSheet.getRange(srcRow, 3).getValue()) : 0;
  if (srcRow && srcQty > 0 && give - srcQty > 0.0001) give = srcQty;
  var dateTime = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd.MM.yyyy HH:mm:ss");
  var color = isUrgentMark_(flags[hit][0]) ? COLOR_ROW_URGENT : COLOR_ROW_READY;
  if (srcRow && srcQty > 0 && Math.abs(srcQty - give) <= 0.0001) {
    nextSheet.getRange(srcRow, 1, 1, 4).setBackground(color);
    sortWorkerSheetByColor_(nextSheet);
    return { ok: true, worker: nextName, qty: give };
  }
  var loadPart = srcLoad && srcQty ? roundMinutes_(srcLoad * (give / srcQty)) : "";
  var dest = Math.max(nextSheet.getLastRow() + 1, 3);
  nextSheet.getRange(dest, 1, 1, 4).setValues([[label, give, loadPart, dateTime]]);
  nextSheet.getRange(dest, 1, 1, 4).setBackground(color);
  nextSheet.getRange(dest, 1).setNote(parentTime ? parentTime + " · " + dateTime : dateTime);
  nextSheet.getRange(dest, 5).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Взяв"], true).setAllowInvalid(false).build());

  if (srcRow && srcQty > 0) {
    var leftQty = srcQty - give;
    if (leftQty <= 0.0001) {
      nextSheet.getRange(srcRow, 1, 1, 9).clearContent();
      nextSheet.getRange(srcRow, 1).setNote("");
      nextSheet.getRange(srcRow, 1, 1, 4).setBackground("#ffffff");
    } else {
      nextSheet.getRange(srcRow, 2).setValue(leftQty);
      if (srcLoad) nextSheet.getRange(srcRow, 3).setValue(roundMinutes_(srcLoad * (leftQty / srcQty)));
    }
  }
  sortWorkerSheetByColor_(nextSheet);
  return { ok: true, worker: nextName, qty: give };
}

function scanPage_(title, text, back) {
  var button = "";
  if (/^https:\/\//i.test(back)) {
    button = '<p><a class="btn" href="' + scanEscape_(back) + '">Сканувати ще</a></p>';
  }
  var html = '<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">'
    + '<style>body{font-family:sans-serif;margin:24px;background:#111;color:#fff}h1{font-size:34px;margin:0 0 12px}p{font-size:22px;white-space:pre-wrap;line-height:1.35}a.btn{display:inline-block;margin-top:28px;padding:18px 28px;background:#00ffff;color:#000;font-size:24px;font-weight:700;text-decoration:none;border-radius:10px}</style>'
    + '</head><body><h1>' + scanEscape_(title) + '</h1><p>' + scanEscape_(text) + '</p>' + button + '</body></html>';
  return HtmlService.createHtmlOutput(html).setTitle(title);
}

/**
 * Аркуш «Доступ»: телефон, прізвище, ім’я і аркуш виконавця.
 * Порожній телефон доступу не дає. Усі три поля мають збігтися з рядком.
 */
function findWorkerAccess_(phone, surname, name) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Доступ");
  if (!sheet) return null;
  var last = sheet.getLastRow();
  if (last < 2) return null;
  var rows = sheet.getRange(2, 1, last - 1, 4).getValues();
  var wantPhone = normalizePhone_(phone);
  var wantSurname = normalizePerson_(surname);
  var wantName = normalizePerson_(name);
  if (!wantPhone) return null;
  for (var i = 0; i < rows.length; i++) {
    var rowPhone = normalizePhone_(rows[i][0]);
    if (!rowPhone || rowPhone !== wantPhone) continue;
    if (normalizePerson_(rows[i][1]) !== wantSurname) continue;
    if (normalizePerson_(rows[i][2]) !== wantName) continue;
    var worker = String(rows[i][3] || "").trim();
    if (!worker) continue;
    return {
      worker: worker,
      phone: rowPhone,
      surname: String(rows[i][1] || "").trim(),
      name: String(rows[i][2] || "").trim()
    };
  }
  return null;
}

function findAccessByPhone_(phone) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Доступ");
  if (!sheet) return null;
  var last = sheet.getLastRow();
  if (last < 2) return null;
  var want = normalizePhone_(phone);
  if (want.length < 12) return null;
  var rows = sheet.getRange(2, 1, last - 1, 4).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (normalizePhone_(rows[i][0]) !== want) continue;
    var worker = String(rows[i][3] || "").trim();
    if (!worker) continue;
    return {
      row: i + 2,
      worker: worker,
      phone: want,
      surname: String(rows[i][1] || "").trim(),
      name: String(rows[i][2] || "").trim()
    };
  }
  return null;
}

function isLoadViewer_(access) {
  return String(access && access.worker || "").trim().toLowerCase() === "назаренко";
}

function loadBoardForPhone_() {
  var sheet = getSheetCaseInsensitive(SpreadsheetApp.getActiveSpreadsheet(), "Діаграма");
  if (!sheet || sheet.getLastRow() < 2) return [];
  var height = sheet.getLastRow() - 1;
  var values = sheet.getRange(2, 1, height, 3).getValues();
  var loads = [];
  for (var i = 0; i < values.length; i++) {
    var name = String(values[i][0] || "").trim();
    if (!name) continue;
    var minutes = Number(values[i][1]);
    var ratio = Number(values[i][2]);
    if (values[i][1] === "" || values[i][1] === null || isNaN(minutes)) continue;
    if (isNaN(ratio)) ratio = minutes / 960;
    if (!(ratio > 0)) continue;
    var percent = Math.round(ratio * 1000) / 10;
    var minuteText = String(Math.round(minutes * 10) / 10).replace(".", ",");
    loads.push({
      name: name,
      minutes: minuteText,
      percent: String(percent).replace(".", ",") + "%"
    });
  }
  return loads;
}

function listMyTasks(phone) {
  var access = findAccessByPhone_(phone);
  if (!access) return { ok: false, message: "Цей номер не знайдено в аркуші «Доступ»." };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var accessSheet = ss.getSheetByName("Доступ");
  if (accessSheet && access.row) {
    var linked = accessSheet.getRange(access.row, 1);
    if (String(linked.getBackground() || "").toLowerCase() !== COLOR_ACCESS_LINKED) {
      accessSheet.getRange(access.row, 1, 1, 4).setBackground(COLOR_ACCESS_LINKED);
    }
  }
  var person = [access.name, access.surname].filter(function(part) { return part; }).join(" ");
  if (isLoadViewer_(access)) {
    rememberPresence_(access, false, []);
    return {
      ok: true,
      view: "load",
      person: person || access.worker,
      worker: access.worker,
      loads: loadBoardForPhone_()
    };
  }
  var sheet = getSheetCaseInsensitive(ss, access.worker);
  if (!sheet) return { ok: false, message: "Аркуш «" + access.worker + "» не знайдено." };
  var data = tasksForAccess_(access, sheet);
  rememberPresence_(access, false, doingFromTasks_(data.tasks));
  return data;
}

function tasksForAccess_(access, sheet) {
  var person = [access.name, access.surname].filter(function(part) { return part; }).join(" ");
  var tasks = [];
  var last = sheet.getLastRow();
  var turns = loadTaskTurns_();
  if (last >= 3) {
    var count = last - 2;
    var values = sheet.getRange(3, 1, count, 9).getValues();
    var colors = sheet.getRange(3, 1, count, 1).getBackgrounds();
    var notes = sheet.getRange(3, 1, count, 1).getNotes();
    var zone = Session.getScriptTimeZone();
    for (var i = 0; i < count; i++) {
      var name = String(values[i][0] || "").trim();
      var qtyNum = Number(values[i][1]);
      if (!name || values[i][1] === "" || values[i][1] === null || isNaN(qtyNum)) continue;
      var action = String(values[i][4] || "").trim();
      if (!taskVisibleToWorker_(turns, access.worker, name, values[i][1], action, notes[i][0], colors[i][0])) continue;
      var made = Number(values[i][8]);
      if (isNaN(made) || made < 0) made = 0;
      var left = qtyNum - made;
      if (left < 0) left = 0;
      tasks.push({
        row: i + 3,
        name: name,
        qty: String(qtyNum),
        made: made,
        left: left,
        date: formatTaskStamp_(values[i][3], zone),
        action: action,
        start: formatTaskStamp_(values[i][5], zone),
        urgent: taskIsUrgent_(turns, name, values[i][1], notes[i][0], colors[i][0])
      });
    }
  }
  return { ok: true, person: person || access.worker, worker: access.worker, tasks: tasks };
}

function doingFromTasks_(tasks) {
  var doing = [];
  for (var i = 0; i < tasks.length; i++) {
    var state = String(tasks[i].action || "").trim().toLowerCase();
    if (state !== "взяв" && state !== "обрати") continue;
    doing.push(tasks[i].qty ? tasks[i].name + " · " + tasks[i].qty : tasks[i].name);
  }
  return doing;
}

function finishPhoneAction_(access, sheet, message) {
  var data = tasksForAccess_(access, sheet);
  rememberPresence_(access, false, doingFromTasks_(data.tasks));
  data.message = message;
  return data;
}

function leaveMyWork(phone) {
  var access = findAccessByPhone_(phone);
  if (!access) return { ok: true };
  var sheet = getSheetCaseInsensitive(SpreadsheetApp.getActiveSpreadsheet(), access.worker);
  var doing = takenWorkLabels_(sheet);
  if (!rememberPresence_(access, true, doing)) return { ok: false, message: "Таблиця зайнята. Натисніть «Вийти» ще раз." };
  return { ok: true };
}

function refreshWhoIsWorking() {
  try { ensurePresenceTrigger_(); } catch (err) {}
  var people = collectPresencePeople_();
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    paintPresenceBoard_(presenceSheet_(SpreadsheetApp.getActiveSpreadsheet()), people, true);
  } finally {
    lock.releaseLock();
  }
}

function rememberPresence_(access, left, doing) {
  var lock = LockService.getScriptLock();
  var locked = false;
  var when = new Date();
  try {
    lock.waitLock(5000);
    locked = true;
    writePresenceStamp_(access, left, when);
    updateOwnPresenceRow_(access.worker, doing || [], when, !!left);
    try { ensurePresenceTrigger_(); } catch (err) {}
    return true;
  } catch (err) {
    return false;
  } finally {
    if (locked) lock.releaseLock();
  }
}

function ensurePresenceTrigger_() {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty("presenceTrigger") === "1") return;
  var handlers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < handlers.length; i++) {
    if (handlers[i].getHandlerFunction() !== "refreshWhoIsWorking") continue;
    props.setProperty("presenceTrigger", "1");
    return;
  }
  ScriptApp.newTrigger("refreshWhoIsWorking").timeBased().everyMinutes(30).create();
  props.setProperty("presenceTrigger", "1");
}

function writePresenceStamp_(access, left, when) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Доступ");
  if (!sheet || !access || !access.row) return;
  if (!String(sheet.getRange(1, ACCESS_SEEN_COL).getValue() || "").trim()) {
    sheet.getRange(1, ACCESS_SEEN_COL).setValue("Остання дія").setFontWeight("bold").setFontColor("#000000");
  }
  if (!String(sheet.getRange(1, ACCESS_LEFT_COL).getValue() || "").trim()) {
    sheet.getRange(1, ACCESS_LEFT_COL).setValue("Вийшов").setFontWeight("bold").setFontColor("#000000");
  }
  sheet.getRange(access.row, ACCESS_SEEN_COL).setValue(when || new Date()).setNumberFormat("dd.MM.yyyy HH:mm:ss");
  var flag = sheet.getRange(access.row, ACCESS_LEFT_COL);
  if (left) flag.setValue("так");
  else flag.clearContent();
}

function presenceSheet_(ss) {
  var found = getSheetCaseInsensitive(ss, "Зараз");
  if (found) return found;
  var current = null;
  try { current = ss.getActiveSheet(); } catch (err) {}
  var created = ss.insertSheet("Зараз", ss.getSheets().length);
  created.setColumnWidth(1, 200);
  created.setColumnWidth(2, 200);
  created.setColumnWidth(3, 420);
  created.setColumnWidth(4, 190);
  created.setFrozenRows(1);
  try {
    if (current && current.getName() !== created.getName()) ss.setActiveSheet(current);
  } catch (err) {}
  return created;
}

function takenWorkLabels_(sheet) {
  if (!sheet || sheet.getLastRow() < 3) return [];
  var count = sheet.getLastRow() - 2;
  var values = sheet.getRange(3, 1, count, 5).getValues();
  var items = [];
  for (var i = 0; i < count; i++) {
    var name = String(values[i][0] || "").trim();
    var action = String(values[i][4] || "").trim().toLowerCase();
    if (!name || (action !== "взяв" && action !== "обрати")) continue;
    var qty = values[i][1];
    var qtyText = qty === "" || qty === null ? "" : String(qty);
    items.push(qtyText ? name + " · " + qtyText : name);
  }
  return items;
}

function presencePerson_(worker, doing, seenDate, left, order, now) {
  var idle = !seenDate || now - seenDate.getTime() >= PRESENCE_IDLE_MS;
  var state = "Ще не заходив";
  var rank = 4;
  var color = "#ffffff";
  var workColor = "#ffffff";
  if (seenDate && left) {
    state = "Вийшов";
    rank = 3;
    color = COLOR_PRESENCE_OUT;
  } else if (seenDate && idle) {
    state = "Давно не заходив";
    rank = 2;
    color = COLOR_PRESENCE_IDLE;
  } else if (seenDate && doing.length) {
    state = "В роботі: " + doing.join("; ");
    rank = 0;
    color = COLOR_PRESENCE_WORK;
  } else if (seenDate) {
    state = "Зайшов";
    rank = 1;
  }
  if (doing.length) workColor = COLOR_PRESENCE_WORK;
  return {
    order: order,
    rank: rank,
    worker: worker,
    state: state,
    doing: doing.join("\n"),
    when: seenDate || "",
    color: color,
    workColor: workColor
  };
}

function presenceFromBoardRow_(row, order) {
  var state = String(row[1] || "");
  var doing = String(row[2] || "");
  var when = row[3] instanceof Date && !isNaN(row[3].getTime()) ? row[3] : (row[3] || "");
  var rank = 4;
  var color = "#ffffff";
  if (state.indexOf("В роботі") === 0) {
    rank = 0;
    color = COLOR_PRESENCE_WORK;
  } else if (state === "Зайшов") {
    rank = 1;
  } else if (state === "Давно не заходив") {
    rank = 2;
    color = COLOR_PRESENCE_IDLE;
  } else if (state === "Вийшов") {
    rank = 3;
    color = COLOR_PRESENCE_OUT;
  }
  return {
    order: order,
    rank: rank,
    worker: String(row[0] || "").trim(),
    state: state,
    doing: doing,
    when: when,
    color: color,
    workColor: doing.trim() ? COLOR_PRESENCE_WORK : "#ffffff"
  };
}

function sortPresencePeople_(people) {
  people.sort(function(a, b) {
    if (a.rank !== b.rank) return a.rank - b.rank;
    return a.order - b.order;
  });
}

function collectPresencePeople_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var access = ss.getSheetByName("Доступ");
  var people = [];
  if (!access || access.getLastRow() < 2) return people;
  var height = access.getLastRow() - 1;
  var width = Math.max(access.getLastColumn(), ACCESS_LEFT_COL);
  var rows = access.getRange(2, 1, height, width).getValues();
  var cache = {};
  var now = Date.now();
  for (var i = 0; i < rows.length; i++) {
    var worker = String(rows[i][3] || "").trim();
    if (!worker) continue;
    var key = worker.toLowerCase();
    if (!Object.prototype.hasOwnProperty.call(cache, key)) {
      cache[key] = takenWorkLabels_(getSheetCaseInsensitive(ss, worker));
    }
    var seen = rows[i][ACCESS_SEEN_COL - 1];
    var seenDate = seen instanceof Date && !isNaN(seen.getTime()) ? seen : null;
    var leftText = String(rows[i][ACCESS_LEFT_COL - 1] || "").trim().toLowerCase();
    var left = leftText === "так" || leftText === "вийшов";
    people.push(presencePerson_(worker, cache[key], seenDate, left, i, now));
  }
  sortPresencePeople_(people);
  return people;
}

function updateOwnPresenceRow_(worker, doing, when, left) {
  if (!worker) return;
  var board = presenceSheet_(SpreadsheetApp.getActiveSpreadsheet());
  var last = board.getLastRow();
  var people = [];
  var want = worker.toLowerCase();
  var replaced = false;
  if (last >= 2) {
    var rows = board.getRange(2, 1, last - 1, 4).getValues();
    for (var i = 0; i < rows.length; i++) {
      var name = String(rows[i][0] || "").trim();
      if (!name) continue;
      if (!replaced && name.toLowerCase() === want) {
        people.push(presencePerson_(worker, doing, when, left, i, Date.now()));
        replaced = true;
      } else {
        people.push(presenceFromBoardRow_(rows[i], i));
      }
    }
  }
  if (!replaced) people.push(presencePerson_(worker, doing, when, left, people.length, Date.now()));
  sortPresencePeople_(people);
  paintPresenceBoard_(board, people, false);
}

function paintPresenceBoard_(board, people, resize) {
  board.getRange(1, 1, 1, 4).setValues([["Виконавець", "Стан", "Що робить", "Коли"]]).setFontWeight("bold").setFontColor("#000000").setBackground("#ffffff");
  board.setFrozenRows(1);
  if (resize) {
    board.setColumnWidth(2, 360);
    board.setColumnWidth(3, 420);
  }
  var last = board.getLastRow();
  if (last > 1) board.getRange(2, 1, last - 1, 4).clearContent().setBackground("#ffffff").setFontWeight("normal").setFontColor("#000000").setWrap(false);
  if (!people.length) return;
  var values = [];
  var colors = [];
  var workColors = [];
  for (var p = 0; p < people.length; p++) {
    values.push([people[p].worker, people[p].state, people[p].doing, people[p].when]);
    colors.push([people[p].color]);
    workColors.push([people[p].workColor]);
  }
  board.getRange(2, 1, people.length, 4).setValues(values).setFontColor("#000000").setFontWeight("normal").setVerticalAlignment("top");
  board.getRange(2, 2, people.length, 1).setBackgrounds(colors).setFontWeight("bold").setWrap(true);
  board.getRange(2, 3, people.length, 1).setBackgrounds(workColors).setWrap(true);
  board.getRange(2, 4, people.length, 1).setNumberFormat("dd.MM.yyyy HH:mm:ss");
  if (resize) board.autoResizeRows(2, people.length);
  else board.setRowHeights(2, people.length, 48);
}

function takeMyTask(phone, row) {
  var access = findAccessByPhone_(phone);
  if (!access) return { ok: false, message: "Немає доступу." };
  var sheet = getSheetCaseInsensitive(SpreadsheetApp.getActiveSpreadsheet(), access.worker);
  var line = Number(row);
  if (!sheet || !line || line < 3) return { ok: false, message: "Немає такого рядка." };
  if (!String(sheet.getRange(line, 1).getValue() || "").trim()) return { ok: false, message: "Порожній рядок." };
  var outcome = null;
  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    lock.waitLock(20000);
    locked = true;
    var marked = markWorkerTook_(sheet, line);
    if (!marked.ok) outcome = { ok: false, message: "Вже взято. Початок: " + marked.time };
    else outcome = { ok: true, message: "Взято. Початок: " + marked.time };
  } catch (err) {
    if (!locked) return { ok: false, message: "Таблиця зайнята. Натисніть «Оновити» ще раз." };
    return { ok: false, message: String(err && err.message ? err.message : err) };
  } finally {
    if (locked) lock.releaseLock();
  }
  if (!outcome || !outcome.ok) return outcome;
  return finishPhoneAction_(access, sheet, outcome.message);
}

function releaseMyTask(phone, row) {
  var access = findAccessByPhone_(phone);
  if (!access) return { ok: false, message: "Немає доступу." };
  var sheet = getSheetCaseInsensitive(SpreadsheetApp.getActiveSpreadsheet(), access.worker);
  var line = Number(row);
  if (!sheet || !line || line < 3) return { ok: false, message: "Немає такого рядка." };
  var outcome = null;
  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    lock.waitLock(20000);
    locked = true;
    var marked = markWorkerRelease_(sheet, line);
    if (!marked.ok && marked.reason === "done") outcome = { ok: false, message: "Вже зроблено. Відмінити не можна." };
    else if (!marked.ok) outcome = { ok: false, message: "Цю деталь зараз не взято." };
    else outcome = { ok: true, message: "Взяття скасовано. Деталь знову можна взяти." };
  } catch (err) {
    if (!locked) return { ok: false, message: "Таблиця зайнята. Натисніть «Оновити» ще раз." };
    return { ok: false, message: String(err && err.message ? err.message : err) };
  } finally {
    if (locked) lock.releaseLock();
  }
  if (!outcome || !outcome.ok) return outcome;
  return finishPhoneAction_(access, sheet, outcome.message);
}

function finishMyTask(phone, row) {
  var access = findAccessByPhone_(phone);
  if (!access) return { ok: false, message: "Немає доступу." };
  var sheet = getSheetCaseInsensitive(SpreadsheetApp.getActiveSpreadsheet(), access.worker);
  var line = Number(row);
  if (!sheet || !line || line < 3) return { ok: false, message: "Немає такого рядка." };
  if (!String(sheet.getRange(line, 1).getValue() || "").trim()) return { ok: false, message: "Порожній рядок." };
  var outcome = null;
  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    lock.waitLock(20000);
    locked = true;
    var marked = markWorkerDone_(sheet, line);
    if (!marked.ok && marked.reason === "need-start") outcome = { ok: false, message: "Спочатку Взяв." };
    else if (!marked.ok) outcome = { ok: false, message: "Вже зроблено." };
    else outcome = { ok: true, message: "Зроблено. Кінець: " + marked.time };
  } catch (err) {
    if (!locked) return { ok: false, message: "Таблиця зайнята. Натисніть «Оновити» ще раз." };
    return { ok: false, message: String(err && err.message ? err.message : err) };
  } finally {
    if (locked) lock.releaseLock();
  }
  if (!outcome || !outcome.ok) return outcome;
  return finishPhoneAction_(access, sheet, outcome.message);
}

function reportMade(phone, row, count) {
  var access = findAccessByPhone_(phone);
  if (!access) return { ok: false, message: "Немає доступу." };
  var sheet = getSheetCaseInsensitive(SpreadsheetApp.getActiveSpreadsheet(), access.worker);
  var line = Number(row);
  var add = Number(String(count == null ? "" : count).replace(",", "."));
  if (!sheet || !line || line < 3) return { ok: false, message: "Немає такого рядка." };
  if (!(add > 0)) return { ok: false, message: "Впишіть, скільки зробили." };
  var outcome = null;
  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    lock.waitLock(20000);
    locked = true;
    if (!String(sheet.getRange(1, 9).getValue() || "").trim()) {
      sheet.getRange(1, 9).setValue("Зроблено").setFontWeight("bold").setFontColor("#000000");
    }
    if (!String(sheet.getRange(1, 10).getValue() || "").trim()) {
      sheet.getRange(1, 10).setValue("Залишилось").setFontWeight("bold").setFontColor("#000000");
    }
    var qty = Number(sheet.getRange(line, 2).getValue());
    var madeCell = sheet.getRange(line, 9);
    var already = Number(madeCell.getValue());
    if (isNaN(already) || already < 0) already = 0;
    var left = qty - already;
    if (!(left > 0)) return { ok: false, message: "Цю кількість уже здано." };
    if (add - left > 0.0001) return { ok: false, message: "Залишилось лише " + left + "." };
    var startCell = sheet.getRange(line, 6);
    if (!startCell.getValue()) return { ok: false, message: "Спочатку Взяв." };
    var nowMade = already + add;
    madeCell.setValue(nowMade);
    var endCell = sheet.getRange(line, 7);
    var factCell = sheet.getRange(line, 8);
    var dateTime = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd.MM.yyyy HH:mm:ss");
    if (!endCell.getValue()) endCell.setValue(dateTime);
    var minutes = calculateDecimalMinutes(startCell.getValue(), endCell.getValue());
    var prevFact = Number(factCell.getValue());
    if (isNaN(prevFact) || prevFact < 0) prevFact = 0;
    if (minutes !== "" && minutes !== null && !isNaN(Number(minutes))) factCell.setValue(prevFact + Number(minutes));
    var rowNote = String(sheet.getRange(line, 1).getNote() || "").trim();
    var parentTime = parentDetailTime_(rowNote);
    var isBatch = parentTime && rowNote !== parentTime;
    var passed = { ok: false };
    if (isBatch || nowMade + 0.0001 < qty || already > 0) passed = releasePartialToNext_(sheet, line, add);
    var hand = passed.ok ? (passed.qty + " перейшло до " + passed.worker + ". ") : (passed.last ? "" : "");
    if (nowMade + 0.0001 >= qty) {
      sheet.getRange(line, 10).setValue(0);
      markWorkerDone_(sheet, line);
      outcome = { ok: true, message: hand + "Зроблено все: " + nowMade + "." };
    } else {
    closePartialOnSheet_(sheet, line, add, qty);
    splitTaskRemainder_(sheet, line, nowMade, qty - nowMade);
    resetRemainderRow_(sheet, line);
    sortWorkerSheetByColor_(sheet);
    outcome = { ok: true, message: hand + "Зроблено " + nowMade + ". Залишилось " + (qty - nowMade) + ". Їх можна взяти знову." };
    }
  } catch (err) {
    if (!locked) return { ok: false, message: "Таблиця зайнята. Натисніть «Оновити» ще раз." };
    return { ok: false, message: String(err && err.message ? err.message : err) };
  } finally {
    if (locked) lock.releaseLock();
  }
  if (!outcome || !outcome.ok) return outcome || { ok: false, message: "Не вдалося записати." };
  return finishPhoneAction_(access, sheet, outcome.message);
}

function closePartialOnSheet_(sheet, line, add, qty) {
  var made = Number(sheet.getRange(line, 9).getValue());
  if (isNaN(made) || made < 0) made = Number(add) || 0;
  var leftQty = qty - made;
  if (leftQty < 0) leftQty = 0;
  var load = Number(sheet.getRange(line, 3).getValue());
  if (isNaN(load) || load < 0) load = 0;
  var row = sheet.getRange(line, 1, 1, 8).getValues()[0];
  var note = sheet.getRange(line, 1).getNote();
  var doneLoad = load && qty ? roundMinutes_(load * (add / qty)) : "";
  var leftLoad = load && qty ? roundMinutes_(load * (leftQty / qty)) : "";
  var dest = Math.max(sheet.getLastRow() + 1, 3);
  sheet.getRange(dest, 1, 1, 10).setValues([[
    row[0], add, doneLoad, row[3], "Зробив", row[5], row[6], row[7], add, 0
  ]]);
  sheet.getRange(dest, 1, 1, 5).setBackground("#00ff00");
  sheet.getRange(dest, 5).setFontSize(10).setFontColor("#000000");
  sheet.getRange(dest, 5).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Зробив"], true).setAllowInvalid(false).build());
  if (note) sheet.getRange(dest, 1).setNote(note);
  sheet.getRange(line, 2).setValue(leftQty);
  sheet.getRange(line, 3).setValue(leftLoad);
  sheet.getRange(line, 8).clearContent();
  sheet.getRange(line, 9).clearContent();
  sheet.getRange(line, 10).setValue(leftQty);
}

/**
 * На аркуші виконавця в «Зроблено» вписана частина кількості.
 * Зроблені штуки стають зеленим рядком угорі, решта лишається в робочому рядку.
 */
function applyMadeCount_(e) {
  if (!e || !e.range) return;
  var range = e.range;
  if (range.getNumRows() !== 1 || range.getNumColumns() !== 1) return;
  if (range.getColumn() !== 9 || range.getRow() < 3) return;
  var sheet = range.getSheet();
  if (!isWorkerTaskSheet_(sheet)) return;
  var header = String(sheet.getRange(1, 9).getValue() || "").trim().toLowerCase();
  if (header && header !== "зроблено") return;

  var line = range.getRow();
  var action = String(sheet.getRange(line, 5).getValue() || "").trim().toLowerCase();
  if (action === "зробив") return;
  var typed = Number(String(e.value == null ? "" : e.value).replace(/\s/g, "").replace(",", "."));
  if (!(typed > 0)) return;
  var qty = Number(sheet.getRange(line, 2).getValue());
  if (!(qty > 0)) return;
  if (typed - qty > 0.0001) {
    range.setValue(e.oldValue === undefined ? "" : e.oldValue);
    SpreadsheetApp.getActiveSpreadsheet().toast("У рядку лише " + qty + ".", "Зроблено", 5);
    return;
  }
  var startCell = sheet.getRange(line, 6);
  if (!startCell.getValue()) {
    range.setValue(e.oldValue === undefined ? "" : e.oldValue);
    SpreadsheetApp.getActiveSpreadsheet().toast("Спочатку поставте «Взяв».", "Зроблено", 5);
    return;
  }
  if (!header) sheet.getRange(1, 9).setValue("Зроблено").setFontWeight("bold").setFontColor("#000000");
  if (!String(sheet.getRange(1, 10).getValue() || "").trim()) {
    sheet.getRange(1, 10).setValue("Залишилось").setFontWeight("bold").setFontColor("#000000");
  }

  var endCell = sheet.getRange(line, 7);
  var factCell = sheet.getRange(line, 8);
  var dateTime = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd.MM.yyyy HH:mm:ss");
  if (Math.abs(typed - qty) <= 0.0001) {
    if (!endCell.getValue()) endCell.setValue(dateTime);
    if (!factCell.getValue()) {
      var fullMinutes = calculateDecimalMinutes(startCell.getValue(), endCell.getValue());
      if (fullMinutes !== "" && fullMinutes !== null) factCell.setValue(fullMinutes);
    }
    sheet.getRange(line, 9).setValue(qty);
    sheet.getRange(line, 10).setValue(0);
    markWorkerDone_(sheet, line);
    return;
  }

  if (!endCell.getValue()) endCell.setValue(dateTime);
  if (!factCell.getValue()) {
    var minutes = calculateDecimalMinutes(startCell.getValue(), endCell.getValue());
    if (minutes !== "" && minutes !== null) factCell.setValue(minutes);
  }
  var note = String(sheet.getRange(line, 1).getNote() || "").trim();
  var parentTime = parentDetailTime_(note);
  if ((parentTime && note !== parentTime) || typed + 0.0001 < qty) releasePartialToNext_(sheet, line, typed);
  closePartialOnSheet_(sheet, line, typed, qty);
  splitTaskRemainder_(sheet, line, typed, qty - typed);
  resetRemainderRow_(sheet, line);
  sortWorkerSheetByColor_(sheet);
}

function chainOpenFromWorker_(rich, workerName) {
  if (!rich || !rich.getText()) return rich;
  var text = rich.getText();
  var tokens = chainTokens_(text);
  var want = String(workerName || "").trim().toLowerCase();
  var openFrom = text.length;
  for (var i = 0; i < tokens.length; i++) {
    if (tokens[i].text.charAt(0) === "[") continue;
    if (tokens[i].text.toLowerCase() !== want) continue;
    openFrom = tokens[i].start;
    break;
  }
  var builder = SpreadsheetApp.newRichTextValue().setText(text);
  var strike = SpreadsheetApp.newTextStyle().setStrikethrough(true).build();
  var runs = rich.getRuns();
  for (var r = 0; r < runs.length; r++) {
    var runStart = runs[r].getStartIndex();
    var runEnd = runs[r].getEndIndex();
    if (runStart >= runEnd || runStart >= openFrom) continue;
    if (!runs[r].getTextStyle().isStrikethrough()) continue;
    builder.setTextStyle(runStart, Math.min(runEnd, openFrom), strike);
  }
  return builder.build();
}

function strikeWorkerInChain_(rich, workerName) {
  if (!rich || !rich.getText()) return rich;
  var token = findUnstruckToken_(rich, workerName);
  if (!token) return rich;
  return applyStrikethrough_(rich, token.start, token.end);
}

function resetRemainderRow_(sheet, line) {
  sheet.getRange(line, 1, 1, 5).setBackground(COLOR_ROW_NEW);
  var actionCell = sheet.getRange(line, 5);
  actionCell.clearContent();
  actionCell.setFontSize(10);
  actionCell.setFontColor("#000000");
  actionCell.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Взяв"], true).setAllowInvalid(false).build());
  sheet.getRange(line, 6, 1, 3).clearContent();
}

function findTaskSplitRow_(taskSheet, clean, oldTime, openQty) {
  var last = taskSheet.getLastRow();
  if (last < 4) return 0;
  var height = last - 3;
  var names = taskSheet.getRange(4, 1, height, 1).getValues();
  var qtys = taskSheet.getRange(4, 2, height, 1).getValues();
  var times = taskSheet.getRange(4, 7, height, 1).getValues();
  var exact = 0;
  for (var i = 0; i < height; i++) {
    if (cleanDetailName(names[i][0]) !== clean) continue;
    var rowQty = Number(qtys[i][0]);
    if (isNaN(rowQty) || Math.abs(rowQty - openQty) > 0.0001) continue;
    var row = i + 4;
    if (oldTime && normalizeDetailTime_(times[i][0]) === oldTime) return row;
    exact = row;
  }
  return oldTime ? 0 : exact;
}

/**
 * Часткова здача: на «Завдання» лишається зроблена кількість,
 * а залишок стає окремим рядком із тим самим ланцюжком виконавців.
 */
function splitTaskRemainder_(sheet, line, madeQty, leftQty) {
  madeQty = Number(madeQty);
  leftQty = Number(leftQty);
  if (!(madeQty > 0) || !(leftQty > 0.0001)) return;
  var nameCell = sheet.getRange(line, 1);
  var clean = cleanDetailName(nameCell.getValue());
  var oldTime = parentDetailTime_(nameCell.getNote());
  if (!clean) return;
  var taskSheet = getSheetCaseInsensitive(SpreadsheetApp.getActiveSpreadsheet(), "Завдання");
  if (!taskSheet) return;
  var source = findTaskSplitRow_(taskSheet, clean, oldTime, madeQty + leftQty);
  if (!source) return;

  var width = 7;
  var values = taskSheet.getRange(source, 1, 1, width).getValues();
  var backgrounds = taskSheet.getRange(source, 1, 1, width).getBackgrounds();
  var rich = taskSheet.getRange(source, 4).getRichTextValue();
  var note = taskSheet.getRange(source, 1).getNote();
  var validation = taskSheet.getRange(source, 6).getDataValidation();
  taskSheet.getRange(source, 2).setValue(madeQty);

  var taken = {};
  var last = taskSheet.getLastRow();
  if (last >= 4) {
    var times = taskSheet.getRange(4, 7, last - 3, 1).getValues();
    for (var t = 0; t < times.length; t++) {
      var used = normalizeDetailTime_(times[t][0]);
      if (used) taken[used] = true;
    }
  }
  var newTime = nextDetailTime_(taken, Session.getScriptTimeZone());
  taskSheet.insertRowAfter(source);
  var dest = source + 1;
  values[0][1] = leftQty;
  values[0][6] = newTime;
  taskSheet.getRange(dest, 1, 1, width).setValues(values);
  taskSheet.getRange(dest, 1, 1, width).setBackgrounds(backgrounds);
  var openChain = chainOpenFromWorker_(rich, sheet.getName());
  if (openChain && openChain.getText()) taskSheet.getRange(dest, 4).setRichTextValue(openChain);
  var struck = strikeWorkerInChain_(rich, sheet.getName());
  if (struck && struck.getText()) {
    taskSheet.getRange(source, 4).setRichTextValue(struck);
    if (chainLastWorkerStruck_(struck)) taskSheet.getRange(source, 1, 1, 5).setBackground("#b6d7a8");
  }
  if (note) taskSheet.getRange(dest, 1).setNote(note);
  if (validation) taskSheet.getRange(dest, 6).setDataValidation(validation);

  nameCell.setNote(newTime);
  if (oldTime) moveWaitingRemainder_(sheet, clean, oldTime, madeQty, leftQty, newTime);
}

function moveWaitingRemainder_(activeSheet, clean, oldTime, madeQty, leftQty, newTime) {
  var sheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
  for (var s = 0; s < sheets.length; s++) {
    var worker = sheets[s];
    if (!isWorkerTaskSheet_(worker)) continue;
    var last = worker.getLastRow();
    if (last < 3) continue;
    var count = last - 2;
    var names = worker.getRange(3, 1, count, 1).getValues();
    var notes = worker.getRange(3, 1, count, 1).getNotes();
    var qtys = worker.getRange(3, 2, count, 1).getValues();
    var actions = worker.getRange(3, 5, count, 1).getValues();
    var starts = worker.getRange(3, 6, count, 1).getValues();
    var jobs = [];
    for (var r = 0; r < count; r++) {
      if (cleanDetailName(names[r][0]) !== clean) continue;
      if (String(notes[r][0] || "").trim() !== oldTime) continue;
      var act = String(actions[r][0] || "").trim().toLowerCase();
      if (act === "взяв" || act === "обрати" || act === "зробив" || starts[r][0]) continue;
      var rowQty = Number(qtys[r][0]);
      if (Math.abs(rowQty - (madeQty + leftQty)) <= 0.0001) jobs.push({ row: r + 3, split: true });
      else if (Math.abs(rowQty - leftQty) <= 0.0001) jobs.push({ row: r + 3, split: false });
    }
    if (!jobs.length) continue;
    for (var j = jobs.length - 1; j >= 0; j--) {
      if (jobs[j].split) splitWaitingWorkerRow_(worker, jobs[j].row, madeQty, leftQty, newTime, oldTime);
      else worker.getRange(jobs[j].row, 1).setNote(newTime);
    }
    if (worker.getSheetId() !== activeSheet.getSheetId()) sortWorkerSheetByColor_(worker);
  }
}

function splitWaitingWorkerRow_(sheet, row, madeQty, leftQty, newTime, oldTime) {
  var full = madeQty + leftQty;
  var load = Number(sheet.getRange(row, 3).getValue());
  if (isNaN(load) || load < 0) load = 0;
  var values = sheet.getRange(row, 1, 1, 4).getValues()[0];
  var backgrounds = sheet.getRange(row, 1, 1, 4).getBackgrounds();
  sheet.getRange(row, 2).setValue(leftQty);
  sheet.getRange(row, 3).setValue(load && full ? roundMinutes_(load * (leftQty / full)) : "");
  sheet.getRange(row, 1).setNote(newTime);
  if (String(sheet.getRange(1, 10).getValue() || "").trim()) sheet.getRange(row, 10).setValue(leftQty);

  var dest = Math.max(sheet.getLastRow() + 1, 3);
  sheet.getRange(dest, 1, 1, 4).setValues([[
    values[0],
    madeQty,
    load && full ? roundMinutes_(load * (madeQty / full)) : "",
    values[3]
  ]]);
  sheet.getRange(dest, 1, 1, 4).setBackgrounds(backgrounds);
  sheet.getRange(dest, 1).setNote(oldTime);
  sheet.getRange(dest, 5).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(["Взяв"], true).setAllowInvalid(false).build()
  );
}

function loadTaskTurns_() {
  var taskSheet = getSheetCaseInsensitive(SpreadsheetApp.getActiveSpreadsheet(), "Завдання");
  if (!taskSheet || taskSheet.getLastRow() < 4) return [];
  var height = taskSheet.getLastRow() - 3;
  var names = taskSheet.getRange(4, 1, height, 1).getValues();
  var qtys = taskSheet.getRange(4, 2, height, 1).getValues();
  var chains = taskSheet.getRange(4, 4, height, 1).getRichTextValues();
  var flags = taskSheet.getRange(4, 6, height, 1).getValues();
  var times = taskSheet.getRange(4, 7, height, 1).getValues();
  var turns = [];
  for (var i = 0; i < names.length; i++) {
    turns.push({
      name: cleanDetailName(names[i][0]),
      qty: Number(qtys[i][0]),
      time: normalizeDetailTime_(times[i][0]),
      current: String(currentChainWorker_(chains[i][0]) || "").trim().toLowerCase(),
      urgent: isUrgentMark_(flags[i][0])
    });
  }
  return turns;
}

function taskIsUrgent_(turns, detailLabel, qty, note, color) {
  if (String(color || "").toLowerCase() === COLOR_ROW_URGENT) return true;
  var clean = cleanDetailName(detailLabel);
  var qtyNum = Number(qty);
  var parent = parentDetailTime_(note);
  for (var i = 0; i < turns.length; i++) {
    if (!turns[i].urgent || turns[i].name !== clean) continue;
    if (parent && turns[i].time === parent) return true;
    if (!isNaN(qtyNum) && !isNaN(turns[i].qty) && Math.abs(turns[i].qty - qtyNum) <= 0.0001) return true;
  }
  return false;
}

function taskVisibleToWorker_(turns, workerName, detailLabel, qty, action, note, color) {
  var state = String(action || "").trim().toLowerCase();
  if (state === "взяв" || state === "обрати" || state === "зробив") return true;
  var bg = String(color || "").toLowerCase();
  if (bg === COLOR_ROW_READY || bg === COLOR_ROW_URGENT) return true;
  var clean = cleanDetailName(detailLabel);
  var qtyNum = Number(qty);
  var want = String(workerName || "").trim().toLowerCase();
  var parent = parentDetailTime_(note);
  var batch = parent && String(note || "").trim() !== parent;
  var seen = false;
  for (var i = 0; i < turns.length; i++) {
    if (turns[i].name !== clean) continue;
    seen = true;
    if (batch || turns[i].current !== want) continue;
    if (!isNaN(qtyNum) && !isNaN(turns[i].qty) && turns[i].qty === qtyNum) return true;
    if (parent && turns[i].time === parent) return true;
  }
  return !seen;
}

function formatTaskStamp_(value, zone) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, zone, "dd.MM.yyyy HH:mm:ss");
  }
  return String(value || "").trim();
}

function normalizePhone_(value) {
  return String(value || "").replace(/\D/g, "");
}

function normalizePerson_(value) {
  return String(value || "").replace(/\s+/g, " ").trim().toLowerCase();
}

function scanEscape_(value) {
  return String(value || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

/**
 * Показує QR вибраних рядків аркуша «Завдання» і дає зберегти кожен як PNG.
 * У коді назва деталі, а якщо є кількість — ще й вона через знак |.
 */
function showDetailQr() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getActiveSheet();
  if (!sheet || sheet.getName().toLowerCase().trim() !== "завдання") {
    ss.toast("Станьте на рядок деталі на аркуші «Завдання».", "QR", 6);
    return;
  }
  var range = sheet.getActiveRange();
  if (!range) return;
  var start = range.getRow();
  var end = range.getLastRow();
  if (end < 4) {
    ss.toast("Оберіть рядок з деталлю, не заголовок.", "QR", 6);
    return;
  }
  if (start < 4) start = 4;
  if (end - start > 11) {
    ss.toast("За раз можна зробити до 12 кодів. Оберіть менше рядків.", "QR", 6);
    return;
  }

  ensureTimeHeader_(sheet);
  var takenTimes = {};
  var lastTimeRow = sheet.getLastRow();
  if (lastTimeRow >= 4) {
    var existingTimes = sheet.getRange(4, 7, lastTimeRow - 3, 1).getValues();
    for (var t = 0; t < existingTimes.length; t++) {
      var used = normalizeDetailTime_(existingTimes[t][0]);
      if (used) takenTimes[used] = true;
    }
  }
  var timeZone = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();

  var images = [];
  for (var row = start; row <= end; row++) {
    var name = cleanDetailName(sheet.getRange(row, 1).getValue());
    if (!name) continue;
    var qty = sheet.getRange(row, 2).getValue();
    var timeCell = sheet.getRange(row, 7);
    var time = normalizeDetailTime_(timeCell.getValue());
    if (!time) {
      time = nextDetailTime_(takenTimes, timeZone);
      timeCell.setValue(time);
    }
    var payload = detailQrPayload_(name, qty, time);
    var png = fetchQrPng_(payload);
    if (!png) {
      ss.toast("Не вдалося зробити QR. Перевірте інтернет і спробуйте ще раз.", "QR", 8);
      return;
    }
    images.push({ payload: payload, file: detailQrFileName_(name, qty, time), png: png });
  }
  if (!images.length) {
    ss.toast("У вибраних рядках немає назви деталі.", "QR", 6);
    return;
  }

  var height = Math.min(160 + images.length * 380, 720);
  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutput(detailQrDialogHtml_(images)).setWidth(440).setHeight(height),
    "QR деталі"
  );
}

function detailQrPayload_(name, qty, time) {
  var payload = name;
  var number = Number(qty);
  if (qty !== "" && qty !== null && qty !== undefined && !isNaN(number)) payload += "|" + number;
  if (time) payload += "|" + time;
  return payload;
}

function detailQrFileName_(name, qty, time) {
  var base = String(name).replace(/[\\/:*?"<>|]/g, "-").replace(/\s+/g, " ").trim();
  var number = Number(qty);
  if (qty !== "" && qty !== null && qty !== undefined && !isNaN(number)) base += "-" + number;
  var clock = String(time || "").replace(/[\\/:*?"<>| ]/g, "-");
  if (clock) base += "-" + clock;
  if (!base) base = "qr";
  return base + ".png";
}

function fetchQrPng_(text) {
  var url = "https://quickchart.io/qr?format=png&size=480&margin=1&text=" + encodeURIComponent(text);
  var response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  if (response.getResponseCode() !== 200) return "";
  var bytes = response.getContent();
  if (!bytes || bytes.length < 100) return "";
  return Utilities.base64Encode(bytes);
}

function detailQrDialogHtml_(images) {
  var data = JSON.stringify(images).replace(/</g, "\\u003c");
  return '<!DOCTYPE html><html><head><meta charset="utf-8"><style>'
    + 'body{font-family:sans-serif;margin:16px;color:#111}'
    + 'img{width:300px;height:300px;display:block;background:#fff}'
    + 'p{font-size:16px;word-break:break-all;margin:8px 0}'
    + 'button{font-size:18px;padding:12px 16px;margin:0 0 28px;cursor:pointer;border:0;border-radius:8px;background:#111;color:#fff}'
    + '</style></head><body><div id="list"></div><script>'
    + 'var images=' + data + ';'
    + 'var list=document.getElementById("list");'
    + 'images.forEach(function(item){'
    + 'var img=document.createElement("img");'
    + 'img.src="data:image/png;base64,"+item.png;'
    + 'img.alt=item.payload;'
    + 'var p=document.createElement("p");'
    + 'p.textContent=item.payload;'
    + 'var button=document.createElement("button");'
    + 'button.type="button";'
    + 'button.textContent="Зберегти картинку";'
    + 'button.onclick=function(){savePng(item);};'
    + 'list.appendChild(img);list.appendChild(p);list.appendChild(button);'
    + '});'
    + 'function savePng(item){'
    + 'var binary=atob(item.png);'
    + 'var bytes=new Uint8Array(binary.length);'
    + 'for(var i=0;i<binary.length;i++)bytes[i]=binary.charCodeAt(i);'
    + 'var url=URL.createObjectURL(new Blob([bytes],{type:"image/png"}));'
    + 'var a=document.createElement("a");'
    + 'a.href=url;a.download=item.file;'
    + 'document.body.appendChild(a);a.click();a.remove();'
    + 'setTimeout(function(){URL.revokeObjectURL(url);},1000);'
    + '}'
    + '</script></body></html>';
}

function workerAppPage_() {
  var html = '<!DOCTYPE html><html lang="uk"><head><meta charset="utf-8">'
    + '<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">'
    + '<meta name="theme-color" content="#F90000">'
    + '<meta name="apple-mobile-web-app-capable" content="yes">'
    + '<meta name="format-detection" content="telephone=no">'
    + '<title>Робота</title><style>'
    + 'html{-webkit-text-size-adjust:100%;text-size-adjust:100%}'
    + 'body{margin:0;font-family:-apple-system,BlinkMacSystemFont,Roboto,sans-serif;background:#f3f4f6;color:#1a1a1a}'
    + 'main{max-width:520px;margin:0 auto;padding:calc(8px + env(safe-area-inset-top)) 16px calc(24px + env(safe-area-inset-bottom))}'
    + 'h1{font-size:24px;margin:6px 0 2px;color:#F90000;text-align:center;letter-spacing:.02em}'
    + 'p{font-size:16px;line-height:1.35;color:#333;margin:6px 0}'
    + '#who{text-align:center;color:#001329;font-weight:700;margin:0 0 8px}'
    + 'label{display:block;margin:14px 0 6px;font-size:14px;font-weight:700;color:#001329}'
    + 'input{width:100%;box-sizing:border-box;font-size:17px;min-height:52px;padding:12px 14px;border:1px solid #e4e4e4;border-radius:14px;background:#fff;color:#111;-webkit-appearance:none;appearance:none}'
    + 'button{border:0;border-radius:14px;background:#F90000;color:#fff;font-size:17px;font-weight:700;min-height:52px;padding:12px 14px;-webkit-appearance:none;appearance:none;touch-action:manipulation;-webkit-tap-highlight-color:transparent}'
    + '.wide{display:block;width:100%;margin-top:12px}'
    + '.row{display:flex;gap:10px;margin-top:8px}'
    + '.row button{flex:1}'
    + '.ghost{background:#fff;color:#001329;font-size:16px;border:1px solid #d5d8de}'
    + '.card{background:#fff;border:1px solid #f0d4d4;border-radius:18px;padding:14px 14px 16px;margin-top:10px;box-shadow:0 1px 2px rgba(0,19,41,.06)}'
    + '.urgent{border:3px solid #F90000;background:#ffe14a}'
    + '.tag{display:block;margin:0 0 10px;padding:8px 10px;border-radius:12px;background:#F90000;color:#fff;font-size:18px;font-weight:800;text-align:center;letter-spacing:.08em}'
    + '.card h2{font-size:18px;line-height:1.3;margin:0;color:#001329;word-break:break-word}'
    + '.facts{display:flex;gap:8px;margin:10px 0 4px}'
    + '.facts div{flex:1;min-width:0;background:#f6f7f8;border-radius:12px;padding:8px 8px 9px}'
    + '.facts span{display:block;font-size:12px;font-weight:700;color:#667085}'
    + '.facts b{display:block;margin-top:2px;font-size:20px;line-height:1.1;color:#001329}'
    + '.state{margin:8px 0 0;font-size:15px;font-weight:700}'
    + '.wait{color:#001329}.took{color:#F90000}.done{color:#148c3a}'
    + '.donebtn{background:#16a34a;color:#fff}'
    + '.group{margin:20px 0 0;font-size:13px;font-weight:800;letter-spacing:.06em;text-transform:uppercase;color:#001329}'
    + '#showdone{margin-top:22px;background:#fff}'
    + '.quiet{border-color:#cfe8d6}'
    + '.loads{list-style:none;margin:14px 0 0;padding:0;background:#fff;border:1px solid #e4e4e4;border-radius:16px;overflow:hidden}'
    + '.loads li{display:flex;align-items:center;gap:12px;padding:12px 14px;border-top:1px solid #eee}'
    + '.loads li:first-child{border-top:0}'
    + '.loads span{flex:1;min-width:0;font-size:16px;font-weight:700;color:#001329}'
    + '.loads small{display:block;margin-top:2px;font-size:13px;font-weight:600;color:#667085}'
    + '.loads b{font-size:18px;color:#F90000;white-space:nowrap}'
    + 'button:disabled{opacity:.55}'
    + '#status{position:sticky;bottom:0;margin:14px 0 0;padding:10px 2px calc(6px + env(safe-area-inset-bottom));min-height:1.3em;color:#F90000;font-weight:700;background:#f3f4f6}'
    + '</style></head><body><main>'
    + '<h1>Робота</h1><p id="who"></p><div id="screen"></div><p id="status"></p>'
    + '</main><script>'
    + 'var KEY="workerPhone";'
    + 'var screen=document.getElementById("screen");'
    + 'var status=document.getElementById("status");'
    + 'var who=document.getElementById("who");'
    + 'var busy=false;'
    + 'function beginWork(message, button, label){'
    + 'if(busy)return false;'
    + 'busy=true;'
    + 'say(message);'
    + 'var all=screen.querySelectorAll("button");'
    + 'for(var i=0;i<all.length;i++)all[i].disabled=true;'
    + 'if(button){button.disabled=true;button.textContent=label;}'
    + 'return true;}'
    + 'function endWork(){busy=false;}'
    + 'function unlock(button,label){'
    + 'endWork();'
    + 'var all=screen.querySelectorAll("button");'
    + 'for(var i=0;i<all.length;i++)all[i].disabled=false;'
    + 'if(button&&label)button.textContent=label;}'
    + 'function digits(value){return String(value||"").replace(/\\D/g,"");}'
    + 'function maskPhone(value){'
    + 'var d=digits(value);'
    + 'if(d.indexOf("380")===0)d=d.slice(3);'
    + 'else if(d.charAt(0)==="0")d=d.slice(1);'
    + 'd=d.slice(0,9);'
    + 'var out="+380";'
    + 'if(d.length)out+=" "+d.slice(0,2);'
    + 'if(d.length>2)out+=" "+d.slice(2,5);'
    + 'if(d.length>5)out+=" "+d.slice(5,7);'
    + 'if(d.length>7)out+=" "+d.slice(7,9);'
    + 'return out;}'
    + 'function say(text){status.textContent=text||"";}'
    + 'function stopUrgentBlink(){if(window.urgentTimer){clearInterval(window.urgentTimer);window.urgentTimer=null;}}'
    + 'function startUrgentBlink(){'
    + 'stopUrgentBlink();'
    + 'var nodes=screen.querySelectorAll(".urgent");'
    + 'if(!nodes.length)return;'
    + 'var on=false;'
    + 'function paint(){'
    + 'on=!on;'
    + 'for(var i=0;i<nodes.length;i++){'
    + 'var card=nodes[i];'
    + 'card.style.background=on?"#F90000":"#ffe14a";'
    + 'card.style.borderColor="#F90000";'
    + 'var title=card.querySelector("h2");'
    + 'if(title)title.style.color=on?"#fff":"#7a0000";'
    + 'var bits=card.querySelectorAll("p");'
    + 'for(var p=0;p<bits.length;p++)bits[p].style.color=on?"#fff":"#7a0000";'
    + 'var boxes=card.querySelectorAll(".facts div");'
    + 'for(var b=0;b<boxes.length;b++)boxes[b].style.background=on?"#c40000":"#fff3a8";'
    + 'var nums=card.querySelectorAll(".facts b,.facts span");'
    + 'for(var n=0;n<nums.length;n++)nums[n].style.color=on?"#fff":"#7a0000";'
    + 'var tag=card.querySelector(".tag");'
    + 'if(tag){tag.style.background=on?"#fff":"#F90000";tag.style.color=on?"#F90000":"#fff";}'
    + '}}'
    + 'paint();'
    + 'window.urgentTimer=setInterval(paint,500);}'
    + 'function showLogin(){'
    + 'stopUrgentBlink();'
    + 'who.textContent="Вхід за номером телефона";'
    + 'screen.innerHTML="<label for=phone>Номер</label><input id=phone inputmode=tel autocomplete=tel placeholder=\\"+380 00 000 00 00\\"><button id=enter class=wide type=button>Увійти</button>";'
    + 'var input=document.getElementById("phone");'
    + 'input.value="+380";'
    + 'input.addEventListener("input",function(){var next=maskPhone(input.value);if(input.value!==next)input.value=next;});'
    + 'document.getElementById("enter").onclick=function(){'
    + 'var phone=maskPhone(input.value);'
    + 'if(digits(phone).length!==12){say("Введіть номер повністю: +380 00 000 00 00");return;}'
    + 'if(!beginWork("Входжу...",this,"Входжу..."))return;'
    + 'localStorage.setItem(KEY,phone);loadTasks();};}'
    + 'function taskCard(task){'
    + 'var state=String(task.action||"").toLowerCase();'
    + 'var label=state==="зробив"?"Зробив":(state==="взяв"||state==="обрати"?"Взяв":"Чекає");'
    + 'var cls=label==="Зробив"?"done":(label==="Взяв"?"took":"wait");'
    + 'var urgent=!!task.urgent&&label==="Чекає";'
    + 'var html="<article class=\\"card"+(label==="Зробив"?" quiet":"")+(urgent?" urgent":"")+"\\">";'
    + 'if(urgent)html+="<div class=tag>ТЕРМІНОВО</div>";'
    + 'html+="<h2>"+escapeHtml(task.name)+"</h2>";'
    + 'html+="<div class=facts><div><span>Кількість</span><b>"+escapeHtml(task.qty||"—")+"</b></div>";'
    + 'if(Number(task.made)>0){'
    + 'html+="<div><span>Зроблено</span><b>"+escapeHtml(task.made)+"</b></div>";'
    + 'if(Number(task.left)>0)html+="<div><span>Залишилось</span><b>"+escapeHtml(task.left)+"</b></div>";}'
    + 'html+="</div>";'
    + 'if(task.date)html+="<p>Дата: "+escapeHtml(task.date)+"</p>";'
    + 'html+="<p class=\\"state "+cls+"\\">"+label+(label==="Взяв"&&task.start?" · початок "+escapeHtml(task.start):"")+"</p>";'
    + 'if(label==="Чекає"&&Number(task.left)>0)html+="<button class=wide type=button data-act=take data-row="+task.row+">Взяв</button>";'
    + 'if(label==="Взяв"){'
    + 'html+="<label>Скільки зробив зараз</label><input id=made"+task.row+" inputmode=numeric type=number min=1 max="+task.left+">";'
    + 'html+="<button class=\\"wide donebtn\\" type=button data-act=made data-row="+task.row+">Зробив</button>";'
    + 'html+="<button class=\\"wide donebtn\\" type=button data-act=all data-row="+task.row+" data-left="+task.left+">Всі зроблено</button>";'
    + 'html+="<button class=\\"wide ghost\\" type=button data-act=undo data-row="+task.row+">Відмінити</button>";}'
    + 'html+="</article>";return html;}'
    + 'function showLoad(data){'
    + 'stopUrgentBlink();'
    + 'who.textContent=(data.person||"")+" · завантаженість";'
    + 'var html="<div class=row><button id=refresh type=button>Оновити</button><button id=exit class=ghost type=button>Вийти</button></div>";'
    + 'var loads=data.loads||[];'
    + 'if(!loads.length)html+="<p>Завантаженості немає.</p>";'
    + 'else{html+="<ul class=loads>";loads.forEach(function(row){'
    + 'html+="<li><span>"+escapeHtml(row.name)+"<small>"+escapeHtml(row.minutes)+" хв</small></span><b>"+escapeHtml(row.percent)+"</b></li>";});'
    + 'html+="</ul>";}'
    + 'screen.innerHTML=html;'
    + 'document.getElementById("refresh").onclick=function(){if(!beginWork("Оновлюю...",this,"Оновлюю..."))return;loadTasks();};'
    + 'document.getElementById("exit").onclick=function(){'
    + 'var phone=localStorage.getItem(KEY)||"";'
    + 'var button=this;'
    + 'if(!beginWork("Виходжу...",button,"Виходжу..."))return;'
    + 'google.script.run.withSuccessHandler(function(data){'
    + 'if(!data||data.ok===false){unlock(button,"Вийти");say(data&&data.message?data.message:"Не вдалося позначити вихід.");return;}'
    + 'localStorage.removeItem(KEY);endWork();say("");showLogin();'
    + '}).withFailureHandler(function(err){unlock(button,"Вийти");say(err&&err.message?err.message:"Не вдалося позначити вихід.");}).leaveMyWork(phone);};}'
    + 'function showTasks(data){'
    + 'stopUrgentBlink();'
    + 'who.textContent=data.person+" · "+data.worker;'
    + 'var urgent=[],took=[],wait=[],done=[];'
    + 'data.tasks.forEach(function(task){'
    + 'var state=String(task.action||"").toLowerCase();'
    + 'if(state==="зробив")done.push(task);'
    + 'else if(state==="взяв"||state==="обрати")took.push(task);'
    + 'else if(task.urgent)urgent.push(task);'
    + 'else wait.push(task);});'
    + 'var html="<div class=row><button id=refresh type=button>Оновити</button><button id=exit class=ghost type=button>Вийти</button></div>";'
    + 'if(!data.tasks.length)html+="<p>Завдань поки немає.</p>";'
    + 'if(urgent.length){html+="<h3 class=group>Терміново</h3>";urgent.forEach(function(task){html+=taskCard(task);});}'
    + 'if(took.length){html+="<h3 class=group>Взяв</h3>";took.forEach(function(task){html+=taskCard(task);});}'
    + 'if(wait.length){html+="<h3 class=group>Можна взяти</h3>";wait.forEach(function(task){html+=taskCard(task);});}'
    + 'if(done.length){'
    + 'html+="<button id=showdone class=\\"wide ghost\\" type=button>Зроблено: "+done.length+"</button>";'
    + 'html+="<div id=donelist hidden>";'
    + 'done.forEach(function(task){html+=taskCard(task);});'
    + 'html+="</div>";}'
    + 'screen.innerHTML=html;'
    + 'document.getElementById("refresh").onclick=function(){if(!beginWork("Оновлюю...",this,"Оновлюю..."))return;loadTasks();};'
    + 'document.getElementById("exit").onclick=function(){'
    + 'var phone=localStorage.getItem(KEY)||"";'
    + 'var button=this;'
    + 'if(!beginWork("Виходжу...",button,"Виходжу..."))return;'
    + 'google.script.run.withSuccessHandler(function(data){'
    + 'if(!data||data.ok===false){unlock(button,"Вийти");say(data&&data.message?data.message:"Не вдалося позначити вихід.");return;}'
    + 'localStorage.removeItem(KEY);endWork();say("");showLogin();'
    + '}).withFailureHandler(function(err){unlock(button,"Вийти");say(err&&err.message?err.message:"Не вдалося позначити вихід.");}).leaveMyWork(phone);};'
    + 'var fold=document.getElementById("showdone");'
    + 'if(fold)fold.onclick=function(){var box=document.getElementById("donelist");if(box.hidden){box.hidden=false;fold.textContent="Сховати зроблене";}else{box.hidden=true;fold.textContent="Зроблено: "+done.length;}};'
    + 'var buttons=screen.querySelectorAll("button[data-row]");'
    + 'for(var i=0;i<buttons.length;i++)buttons[i].onclick=function(){if(busy)return;var row=this.getAttribute("data-row");var act=this.getAttribute("data-act");if(act==="all")report(row,this.getAttribute("data-left"),this);else if(act==="made")report(row,null,this);else if(act==="undo")undoTake(row,this);else if(act==="done")finish(row,this);else take(row,this);};'
    + 'startUrgentBlink();}'
    + 'function escapeHtml(value){return String(value==null?"":value).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;");}'
    + 'function showAction(data, button, label){'
    + 'if(!data||data.ok===false){unlock(button,label);say(data&&data.message?data.message:"Не вдалося записати.");return;}'
    + 'endWork();'
    + 'if(data.tasks){showTasks(data);say(data.message||"");}'
    + 'else {say(data.message||"Записано.");loadTasks();}}'
    + 'function loadTasks(){'
    + 'var phone=localStorage.getItem(KEY)||"";'
    + 'if(digits(phone).length!==12){endWork();showLogin();return;}'
    + 'if(!busy){if(!beginWork("Оновлюю...",document.getElementById("refresh"),"Оновлюю..."))return;}'
    + 'else say("Оновлюю...");'
    + 'google.script.run.withSuccessHandler(function(data){'
    + 'endWork();'
    + 'if(!data||!data.ok){say(data&&data.message?data.message:"Не вдалося прочитати завдання.");showLogin();return;}'
    + 'say("");if(data.view==="load")showLoad(data);else showTasks(data);'
    + '}).withFailureHandler(function(err){unlock(document.getElementById("refresh"),"Оновити");say(err&&err.message?err.message:"Немає зв’язку з таблицею.");}).listMyTasks(phone);}'
    + 'function take(row,button){'
    + 'var phone=localStorage.getItem(KEY)||"";'
    + 'if(!beginWork("Беру деталь...",button,"Беру..."))return;'
    + 'google.script.run.withSuccessHandler(function(data){showAction(data,button,"Взяв");'
    + '}).withFailureHandler(function(err){unlock(button,"Взяв");say(err&&err.message?err.message:"Не вдалося записати.");}).takeMyTask(phone,Number(row));}'
    + 'function undoTake(row,button){'
    + 'var phone=localStorage.getItem(KEY)||"";'
    + 'if(!beginWork("Відміняю взяття...",button,"Відміняю..."))return;'
    + 'google.script.run.withSuccessHandler(function(data){showAction(data,button,"Відмінити");'
    + '}).withFailureHandler(function(err){unlock(button,"Відмінити");say(err&&err.message?err.message:"Не вдалося скасувати.");}).releaseMyTask(phone,Number(row));}'
    + 'function finish(row,button){'
    + 'var phone=localStorage.getItem(KEY)||"";'
    + 'if(!beginWork("Записую в таблицю...",button,"Записую..."))return;'
    + 'google.script.run.withSuccessHandler(function(data){showAction(data,button,"Зробив");'
    + '}).withFailureHandler(function(err){unlock(button,"Зробив");say(err&&err.message?err.message:"Не вдалося записати.");}).finishMyTask(phone,Number(row));}'
    + 'function report(row,count,button){'
    + 'var phone=localStorage.getItem(KEY)||"";'
    + 'if(count==null){var field=document.getElementById("made"+row);count=field?field.value:"";}'
    + 'if(!count){say("Впишіть, скільки зробили.");return;}'
    + 'var allDone=button&&button.getAttribute("data-act")==="all";'
    + 'var label=allDone?"Всі зроблено":"Зробив";'
    + 'if(!beginWork(allDone?"Закриваю всю кількість...":"Записую, скільки зробили...",button,allDone?"Закриваю...":"Здаю..."))return;'
    + 'google.script.run.withSuccessHandler(function(data){showAction(data,button,label);'
    + '}).withFailureHandler(function(err){unlock(button,label);say(err&&err.message?err.message:"Не вдалося записати.");}).reportMade(phone,Number(row),count);}'
    + 'if(digits(localStorage.getItem(KEY)||"").length===12)loadTasks();else showLogin();'
    + '</script></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle("Робота");
}
