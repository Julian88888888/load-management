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
  
    // 1. Зчитування списку робітників з аркуша "Рівень"
    const levelSheet = ss.getSheetByName("Рівень");
    if (!levelSheet) {
      SpreadsheetApp.getUi().alert("Аркуш 'Рівень' не знайдено!");
      return;
    }
    const levelData = levelSheet.getRange("A2:B" + Math.max(levelSheet.getLastRow(), 2)).getValues();
    const workers = [];
    let locksmithSpecs = [];
  
    levelData.forEach(row => {
      const name = row[0] ? String(row[0]).trim() : "";
      const rawSpecs = row[1] ? String(row[1]).split(",") : [];
      const specsArray = rawSpecs.map(s => s.trim().toLowerCase()).filter(s => s !== "");
      if (name) {
        workers.push({ name: name, specs: specsArray });
        if (name.toLowerCase() === "слюсар") {
          locksmithSpecs = specsArray;
        }
      }
    });
  
    // 2. Зчитування "Довідник деталей"
    const catalogSheet = ss.getSheetByName("Довідник деталей");
    if (!catalogSheet) {
      SpreadsheetApp.getUi().alert("Аркуш 'Довідник деталей' не знайдено!");
      return;
    }
    const catalogData = catalogSheet.getRange("A2:C" + Math.max(catalogSheet.getLastRow(), 2)).getValues();
    const partsCatalog = {};
  
    catalogData.forEach(row => {
      const rawDetailName = row[0] ? String(row[0]) : "";
      const rawSpec = row[1] ? String(row[1]).trim() : "";
      const normTimeMinutes = Number(row[2]) || 0;
  
      if (rawDetailName && rawSpec) {
        const cleanedDetailName = cleanDetailName(rawDetailName);
        const key = cleanedDetailName.toLowerCase();
        if (!partsCatalog[key]) partsCatalog[key] = [];
  
        const specsList = rawSpec.includes(",") 
          ? rawSpec.split(",").map(s => s.trim()).filter(s => s !== "") 
          : [rawSpec];
        
        specsList.forEach(spec => {
          partsCatalog[key].push({
            originalName: cleanedDetailName,
            spec: spec,
            normTimeMinutes: normTimeMinutes
          });
        });
      }
    });
  
    // 3. Збирання поточного завантаження (НЕ рахуємо зелені рядки в стовпчику А)
    const workerState = {};
    workers.forEach(w => {
      const wSheet = getSheetCaseInsensitive(ss, w.name);
      let totalMinutes = 0;
  
      if (wSheet) {
        const lastRow = wSheet.getLastRow();
        if (lastRow >= 3) {
          const data = wSheet.getRange(3, 1, lastRow - 2, 3).getValues();
          const bgColors = wSheet.getRange(3, 1, lastRow - 2, 1).getBackgrounds();
  
          data.forEach((r, index) => {
            const taskName = r[0] ? String(r[0]).trim() : "";
            const minutes = Number(r[2]) || 0;
            const color = bgColors[index][0].toLowerCase();
  
            if (taskName && checkColorType(color) !== 'green') {
              totalMinutes += minutes;
            }
          });
        }
      }
  
      workerState[w.name] = { specs: w.specs, totalMinutes: totalMinutes, newTasks: [] };
    });
  
    const cuttingSpecs = ["відрізна", "пило-отрезная", "пило-відрізна", "заготівельна(різання)", "отрезная"];
    const weldingSpecs = ["дуговая сварка в смеси инертных и активных газов плавящимся электродом", "дугове зварювання в інертних газах електродом, що не плавиться, з присадним металом", "зварювання"];
    const cleaningSpecs = ["зачищення", "зачистка"];
  
    // 4. Зчитування та розподіл завдань з аркуша "Завдання"
    const taskSheet = ss.getSheetByName("Завдання");
    if (!taskSheet) {
      SpreadsheetApp.getUi().alert("Аркуш 'Завдання' не знайдено!");
      return;
    }
    const lastTaskRow = taskSheet.getLastRow();
    if (lastTaskRow < 4) return;
  
    const taskRange = taskSheet.getRange("A4:B" + lastTaskRow);
    const taskDataRaw = taskRange.getValues();
    const taskBgColors = taskRange.getBackgrounds();
  
    const missingParts = [];
    const missingRows = [];
  
    taskDataRaw.forEach((row, index) => {
      const rawTaskDetailName = row[0] ? String(row[0]) : "";
      const quantity = Number(row[1]) || 0;
      const rowColor = taskBgColors[index][0].toLowerCase();
      const currentRowNum = index + 4;
  
      // Сірий уже розподілений. Зелений — ланцюжок завершено: імена й закреслення лишаємо.
      if (rowColor === "#e0e0e0" || rowColor === "#d9d9d9" || rowColor === "#cccccc" || rowColor === "#b6d7a8") return;
      if (!rawTaskDetailName || !quantity) return;
  
      const cleanedTaskDetailName = cleanDetailName(rawTaskDetailName);
      const detailKey = cleanedTaskDetailName.toLowerCase();
      const operations = partsCatalog[detailKey];
  
      if (operations && operations.length > 0) {
        let allOpsAssigned = true;
        const workerGroupedOps = {};
        const assignedExecutors = [];
        const unassignedSpecs = [];
        let previousWorker = null;
        
        const assignedSpecsForDetail = {};
  
        const hasCuttingOp = operations.some(op => cuttingSpecs.includes(op.spec.trim().toLowerCase()));
        const hasWeldingOp = operations.some(op => {
          const s = op.spec.trim().toLowerCase();
          return weldingSpecs.includes(s) || s.includes("зварювання") || s.includes("сварка");
        });
        
        // Перевіряємо, чи є в операціях деталі ЧПК/ЧПУ
        const hasCncOp = operations.some(op => {
          const s = op.spec.trim().toLowerCase();
          return s.includes("чпк") || s.includes("чпу") || s.includes("cnc");
        });
  
        operations.forEach((op, i) => {
          const specClean = op.spec.trim().toLowerCase();
          
          let nextSpecClean = null;
          if (i < operations.length - 1) {
            nextSpecClean = operations[i + 1].spec.trim().toLowerCase();
          }
  
          const isTargetOp = specClean.includes("комплектування") || 
                             specClean.includes("слюсарна") || 
                             specClean.includes("слюсарно-складальна") || 
                             specClean.includes("зачищення") || 
                             specClean.includes("зачистка");
  
          let isAdjacentToWelding = false;
          if (hasWeldingOp && isTargetOp) {
            if (i > 0) {
              const prevSpec = operations[i - 1].spec.trim().toLowerCase();
              if (weldingSpecs.includes(prevSpec) || prevSpec.includes("зварювання") || prevSpec.includes("сварка")) {
                isAdjacentToWelding = true;
              }
            }
            if (i < operations.length - 1) {
              const nextSpec = operations[i + 1].spec.trim().toLowerCase();
              if (weldingSpecs.includes(nextSpec) || nextSpec.includes("зварювання") || nextSpec.includes("сварка")) {
                isAdjacentToWelding = true;
              }
            }
          }
  
          const isCuttingOrCleaning = specClean.includes("відріз") || specClean.includes("отрез") || specClean.includes("зачист") || specClean.includes("зачищ");
          const totalMinutes = isCuttingOrCleaning ? op.normTimeMinutes : op.normTimeMinutes * quantity;
  
          let chosenWorker = null;
          const isLocksmithOp = locksmithSpecs.includes(specClean);
  
          const candidates = Object.keys(workerState).filter(name => {
            const nameClean = name.trim().toLowerCase();
            const workerSpecs = workerState[name].specs;
            const isWorkerCnc = isWorkerCncMachine(name, workerSpecs);
  
            // Якщо на деталі взагалі немає ЧПК/ЧПУ операцій, ЧПК верстатам цю роботу НЕ даємо
            if (!hasCncOp && isWorkerCnc) {
              return false;
            }
  
            if (isAdjacentToWelding) {
              const isWelder = nameClean.includes("зварювальник") || workerSpecs.some(s => weldingSpecs.includes(s) || s.includes("зварювання") || s.includes("сварка"));
              return isWelder;
            }
  
            if (isLocksmithOp && isWorkerCnc) {
              const hasThisCncDonePriorOp = assignedExecutors.includes(name);
              const canThisCncDoIt = workerSpecs.includes(specClean);
              if (!(hasThisCncDonePriorOp && canThisCncDoIt)) {
                return false;
              }
            }
  
            let canDoCurrent = workerSpecs.includes(specClean);
            let canDoNext = nextSpecClean ? workerSpecs.includes(nextSpecClean) : false;
  
            if ((specClean.includes("розмітка") || specClean.includes("разметка")) && canDoNext) {
              canDoCurrent = true; 
            }
  
            if (!canDoCurrent) return false;
  
            if (nameClean.includes("зварювальник") && !hasWeldingOp) return false;
            
            const isCleaning = cleaningSpecs.includes(specClean);
            if (nameClean.includes("різальник") && isCleaning && !hasCuttingOp) return false;
  
            return true;
          }).map(name => ({
            name: name,
            totalMinutes: workerState[name].totalMinutes
          }));
  
          if (candidates.length > 0) {
            const previouslyAssignedWorkerForThisSpec = assignedSpecsForDetail[specClean];
            const isPreviouslyAssignedAvailable = previouslyAssignedWorkerForThisSpec && candidates.some(c => c.name === previouslyAssignedWorkerForThisSpec);
  
            const canPreviousWorkerDoIt = previousWorker && candidates.some(c => c.name === previousWorker);
  
            if (isPreviouslyAssignedAvailable) {
              chosenWorker = previouslyAssignedWorkerForThisSpec;
            } else if ((specClean.includes("розмітка") || specClean.includes("разметка")) && candidates.some(c => workerState[c.name].specs.includes(nextSpecClean))) {
              const nextCandidates = candidates.filter(c => workerState[c.name].specs.includes(nextSpecClean));
              nextCandidates.sort((a, b) => a.totalMinutes - b.totalMinutes);
              chosenWorker = nextCandidates[0].name;
            } else if (canPreviousWorkerDoIt) {
              chosenWorker = previousWorker;
            } else {
              candidates.sort((a, b) => a.totalMinutes - b.totalMinutes);
              chosenWorker = candidates[0].name;
            }
          }
  
          if (chosenWorker) {
            previousWorker = chosenWorker;
            assignedSpecsForDetail[specClean] = chosenWorker;
  
            if (!workerGroupedOps[chosenWorker]) {
              workerGroupedOps[chosenWorker] = { detailName: cleanedTaskDetailName, specs: [], totalMinutes: 0 };
            }
            if (op.spec) {
              workerGroupedOps[chosenWorker].specs.push(op.spec);
            }
            workerGroupedOps[chosenWorker].totalMinutes += totalMinutes;
            workerState[chosenWorker].totalMinutes += totalMinutes;
            
            if (!assignedExecutors.includes(chosenWorker)) {
              assignedExecutors.push(chosenWorker);
            }
          } else {
            allOpsAssigned = false;
            unassignedSpecs.push(op.spec);
            missingParts.push(cleanedTaskDetailName + " (операція '" + op.spec + "')");
          }
        });
  
        if (allOpsAssigned) {
          taskSheet.getRange(currentRowNum, 4).setValue(assignedExecutors.join(", "));
          taskSheet.getRange("A" + currentRowNum + ":E" + currentRowNum).setBackground("#e0e0e0");
  
          const timestamp = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), "dd.MM.yyyy HH:mm");
          Object.keys(workerGroupedOps).forEach(wName => {
            const group = workerGroupedOps[wName];
            const specsStr = group.specs.length > 0 ? " (" + group.specs.join(", ") + ")" : "";
            const label = group.detailName + specsStr;
            const roundedTime = Math.round(group.totalMinutes * 100) / 100;
  
            workerState[wName].newTasks.push({
              values: [label, quantity, roundedTime, timestamp]
            });
          });
        } else {
          let executorStatus = assignedExecutors.join(", ");
          if (unassignedSpecs.length > 0) {
            executorStatus += (executorStatus ? " " : "") + "[Нерозподілено: " + unassignedSpecs.join(", ") + "]";
          }
          taskSheet.getRange(currentRowNum, 4).setValue(executorStatus);
          missingRows.push(currentRowNum);
        }
      } else {
        taskSheet.getRange(currentRowNum, 4).setValue("[Немає в довіднику]");
        missingParts.push(cleanedTaskDetailName + " (немає в довіднику)");
        missingRows.push(currentRowNum);
      }
    });
  
    missingRows.forEach(rowNum => {
      taskSheet.getRange("A" + rowNum + ":E" + rowNum).setBackground("#FADBD8");
    });
  
    let assignedCount = 0;
    const missingSheets = [];
  
    Object.keys(workerState).forEach(workerName => {
      const workerSheet = getSheetCaseInsensitive(ss, workerName);
      const newTasksObj = workerState[workerName].newTasks;
  
      if (newTasksObj.length > 0) {
        if (!workerSheet) {
          missingSheets.push(workerName);
          return;
        }
        assignedCount += newTasksObj.length;
        const rowsToInsert = newTasksObj.map(t => t.values);
        const nextRow = Math.max(workerSheet.getLastRow() + 1, 3);
        const targetRange = workerSheet.getRange(nextRow, 1, rowsToInsert.length, 4);
        targetRange.setValues(rowsToInsert);
        workerSheet.getRange(nextRow, 1, rowsToInsert.length, 4).setBackground("#fff2cc");
      }
    });
  
    let message = `Обробка завершена!\n• Розподілено позицій: ${assignedCount}`;
    if (missingSheets.length > 0) message += "\n\n⚠️ Не знайдено аркуші для робітників:\n• " + missingSheets.join("\n• ");
    if (missingParts.length > 0) message += "\n\nНе вдалося розподілити повністю:\n• " + [...new Set(missingParts)].join("\n• ");
  
    SpreadsheetApp.getUi().alert(message);
  }
  
  /**
   * АВТОМАТИЧНЕ ЗАСТОСУВАННЯ УМОВНОГО ФОРМАТУВАННЯ НА ВСІ ВКЛАДКИ
   */
  function applyConditionalFormattingToAllSheets() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheets = ss.getSheets();
    const sheetsToIgnore = ["таблиця", "приход", "чистік", "задачі", "калькулятор розрахунку", "рівень", "довідник деталей", "завдання"];
  
    sheets.forEach(sheet => {
      const sheetName = sheet.getName();
      const lowerName = sheetName.toLowerCase().trim();
  
      if (sheetName.indexOf("Результати") === 0 || sheetsToIgnore.indexOf(lowerName) !== -1) {
        return;
      }
  
      const lastRow = Math.max(sheet.getLastRow(), 100);
      const range = sheet.getRange("H3:H" + lastRow);
  
      const redRule = SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied('=AND($H3<>""; $H3>$C3)')
        .setBackground("#EA9999")
        .setRanges([range])
        .build();
  
      const greenRule = SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied('=AND($H3<>""; $H3<$C3)')
        .setBackground("#B6D7A8")
        .setRanges([range])
        .build();
  
      const rules = sheet.getConditionalFormatRules();
      rules.push(redRule);
      rules.push(greenRule);
      sheet.setConditionalFormatRules(rules);
    });
  
    SpreadsheetApp.getUi().alert("Успіх!", "Умовне форматування для стовпчика H успішно застосовано до всіх аркушів робітників.", SpreadsheetApp.getUi().ButtonSet.OK);
  }
  
  /**
   * СКАНУВАННЯ ВСІХ АРКУШІВ (Автоматичний таймер фіксації часу)
   */
  function checkAllSheetsColors() {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheets = ss.getSheets();
    var sheetsToIgnore = ["таблиця", "приход", "чистік", "задачі", "калькулятор розрахунку", "рівень", "довідник деталей", "завдання"];
    var timeZone = Session.getScriptTimeZone();
    var dateOnly = Utilities.formatDate(new Date(), timeZone, "dd.MM.yyyy");
    var dateTime = Utilities.formatDate(new Date(), timeZone, "dd.MM.yyyy HH:mm:ss");
  
    for (var s = 0; s < sheets.length; s++) {
      var sheet = sheets[s];
      var sheetName = sheet.getName();
      var lowerSheetName = sheetName.toLowerCase().trim();
  
      if (sheetName.indexOf("Результати") === 0 || sheetsToIgnore.indexOf(lowerSheetName) !== -1) continue;
  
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
    
    var sheetsToIgnore = ["таблиця", "приход", "чистік"];
    
    var finder = ss.createTextFinder(query).matchCase(false);
    var matches = finder.findAll();
    var results = [];
    
    for (var i = 0; i < matches.length; i++) {
      var cell = matches[i];
      var sheet = cell.getSheet();
      var sheetName = sheet.getName();
      var lowerSheetName = sheetName.toLowerCase().trim();
      
      if (sheetName.indexOf("Результати") === 0 || sheetsToIgnore.indexOf(lowerSheetName) !== -1) {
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
    if (choice !== "обрати" && choice !== "зробив") return;
  
    var row = range.getRow();
    var nameCell = sheet.getRange(row, 1);
    if (!String(nameCell.getValue() || "").trim()) return;
  
    var timeZone = Session.getScriptTimeZone();
    var dateTime = Utilities.formatDate(new Date(), timeZone, "dd.MM.yyyy HH:mm:ss");
    var startCell = sheet.getRange(row, 6);
    var endCell = sheet.getRange(row, 7);
    var factCell = sheet.getRange(row, 8);
  
    if (choice === "обрати") {
      nameCell.setBackground("#00ffff");
      if (!startCell.getValue()) startCell.setValue(dateTime);
    } else {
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
    var ignore = ["таблиця", "приход", "чистік", "задачі", "калькулятор розрахунку", "рівень", "довідник деталей", "завдання"];
    if (name.indexOf("результати") === 0 || ignore.indexOf(name) !== -1) return false;
    return String(sheet.getRange("A1").getValue() || "").trim().toLowerCase() === "назва";
  }
  
  function applyStatusDropdowns() {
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
  