/**
 * Допоміжна функція: видаляє дужки {...}, (...), [...] та їх вміст
 */
function cleanDetailName(name) {
  if (!name) return "";
  return String(name)
    .replace(/[\{\(\[].*?[\}\)\]]/g, "")
    .replace(/[\u200B-\u200D\uFEFF\u00A0]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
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
    .addItem('Поставити вибір «Обрати / Зробив»', 'applyStatusDropdowns')
    .addToUi();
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
const timestamp = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), "dd.MM.yyyy HH:mm");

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

let message = "Обробка завершена!\n• Розподілено позицій: " + assignedCount;
if (missingSheets.length) message += "\n\n⚠️ Не знайдено аркуші для робітників:\n• " + missingSheets.join("\n• ");
if (missingParts.length) message += "\n\nНе вдалося розподілити повністю:\n• " + uniqueTexts_(missingParts).join("\n• ");
if (writeError) message += "\n\nЗапис на аркуші перервано. Ці рядки лишились рожевими.\nПеред повтором перевірте, чи не з'явились жовті рядки.\n" + writeError;
SpreadsheetApp.getUi().alert(message);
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
