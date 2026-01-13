// === КОНФИГУРАЦИЯ ПРОЕКТА ===
// Все ключи хранятся в File -> Project Properties -> Script Properties
// Это обеспечивает безопасность и позволяет менять настройки без правки кода.

// Произвольный секретный токен для защиты веб-хука.
// Должен совпадать с полем 'apiKey' во входящем JSON-запросе.
const API_KEY = PropertiesService.getScriptProperties().getProperty('API_KEY');

// ID корневой папки Google Drive, в которой скрипт будет создавать
// структуру папок (Год -> Месяц) и сохранять файлы заказов.
//ROOT_FOLDER_ID 
const ROOT_FOLDER_ID = PropertiesService.getScriptProperties().getProperty('ROOT_FOLDER_ID');

// ID файла Google Таблицы, который используется как визуальный шаблон (Template).
// Скрипт копирует его, заполняет данными и конвертирует в Excel.
// ID вашего шаблона (ГУГЛ ТАБЛИЦА)
const TEMPLATE_SPREADSHEET_ID = PropertiesService.getScriptProperties().getProperty('TEMPLATE_SPREADSHEET_ID'); 

/*
В функцию `doPost` добавлены следующие изменения:
1.  Считывание массива `payments` из входящего JSON.
2.  Блок кода (в секции `fill-header`), который формирует данные платежей 
    и пакетно записывает их в ячейки **O6:Q...** (столбцы 15, 16, 17). 
    Используется часовой пояс `Asia/Almaty` для форматирования даты.
*/

/*
function testUrlFetchAuth() {
  // простой вызов внешнего запроса
  var resp = UrlFetchApp.fetch('https://www.google.com');
  Logger.log(resp.getResponseCode());
}
*/

function getMonthFolderName(orderMonth) {
  var monthNamesRu = [
    "01-январь", "02-февраль", "03-март", "04-апрель",
    "05-май", "06-июнь", "07-июль", "08-август",
    "09-сентябрь", "10-октябрь", "11-ноябрь", "12-декабрь"
  ];
  var idx = (orderMonth || 1) - 1;
  return monthNamesRu[idx >= 0 && idx <= 11 ? idx : 0];
}

function getOrCreateSubFolder(parentFolder, name) {
  var it = parentFolder.getFoldersByName(name);
  return it.hasNext() ? it.next() : parentFolder.createFolder(name);
}

function makeJsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Удаляет все существующие XLSX-файлы с данным именем
 * в указанной папке (перемещает в корзину).
 * Нужна, чтобы имя файла заказа было уникальным в пределах папки месяца.
 */
function removeExistingXlsxByName(folder, fileName) {
  var files = folder.getFilesByName(fileName);
  while (files.hasNext()) {
    var f = files.next();
    try {
      f.setTrashed(true);
      Logger.log("Удалён старый файл: " + f.getName() + " (" + f.getId() + ")");
    } catch (e) {
      Logger.log("Ошибка при удалении старого файла '" + fileName + "': " + e);
    }
  }
}

// === ОСНОВНАЯ ФУНКЦИЯ ===
function doPost(e) {
  // Переменные объявляем здесь, чтобы видеть их в блоке catch

  var debugLogs = []; // Массив для логов

  var debugStage = 'start';
  var copyFile = null; 
  var tempSpreadsheetName = "";

  function customLog(msg) {
    debugLogs.push(new Date().toISOString() + ": " + msg);
  }

  try {

    customLog("Запрос получен");

    if (!e || !e.postData || !e.postData.contents) {
      return makeJsonResponse({ success: false, error: 'Empty request' });
    }

    var data = JSON.parse(e.postData.contents);
    customLog("Данные: " + JSON.stringify(data));

    debugStage = 'check-api-key';
    if (!data.apiKey || data.apiKey !== API_KEY) {
      return makeJsonResponse({
        success: false,
        error: 'Invalid API key'
      });
    }

    debugStage = 'parse-data';
    var orderName       = data.orderName         || 'Без названия';
    var orderId         = data.orderId           || 'NO_ID';
    var prisadkaName    = data.prisadkaName      || '';
    var prisadkaDesignerName = data.prisadkaDesignerName || '';
    var orderDate       = data.orderDate         || '';
    var clientName      = data.clientName        || 'Клиент';
    var clientPhone     = data.clientPhone       || '';
    var millingSummary  = data.millingSummary    || '';
    var edgeSummary     = data.edgeSummary       || '';
    var filmSummary     = data.filmSummary       || '';
    var materialSummary = data.materialSummary   || '';
    var orderYear       = data.orderYear         || new Date().getFullYear();
    var orderMonth      = data.orderMonth        || (new Date().getMonth() + 1);
    var items           = data.items             || [];
    // Получение платежей из payload
    var payments        = data.payments          || [];

    debugStage = 'prepare-names';

    // Годовая папка
    var rootFolder  = DriveApp.getFolderById(ROOT_FOLDER_ID);
    var yearFolder  = getOrCreateSubFolder(rootFolder, String(orderYear));
    var monthFolder = getOrCreateSubFolder(yearFolder, getMonthFolderName(orderMonth));

    var shortYear   = String(orderYear).slice(-2);
    var orderPrefix = 'Ф' + shortYear;
    var finalFileNameBase = 'заказ-' + orderPrefix + '-' + orderId + '-' + orderName + '-' + clientName;
    var finalXlsxName = finalFileNameBase + '.xlsx';

    // Имя временной таблицы (Гугл Таблица)
    tempSpreadsheetName = 'TEMP_' + finalFileNameBase;

    debugStage = 'copy-template';

    // Находим шаблонный файл
    var templateFile = DriveApp.getFileById(TEMPLATE_SPREADSHEET_ID);
    if (!templateFile) {
      customLog("Не найден файл шаблона по ID: " + TEMPLATE_SPREADSHEET_ID);
      throw new Error("Не найден файл шаблона по ID: " + TEMPLATE_SPREADSHEET_ID);
    }

    // Делаем копию шаблона в нужную папку
    copyFile = templateFile.makeCopy(tempSpreadsheetName, monthFolder);
    console.log("Создана копия шаблона: " + copyFile.getUrl());

    debugStage = 'open-sheet';

    // Открываем созданную таблицу как Spreadsheet
    var ss = SpreadsheetApp.openById(copyFile.getId());
    var sheet = ss.getSheets()[0]; // Предполагаем, что всё в первом листе

    // ===  Заполняем данные по заказу ===
    debugStage = 'fill-header';

    // Префикс года
    sheet.getRange('A1').setValue("'" + shortYear); 
    // Название заказа
    sheet.getRange("C1").setValue(orderName);
    // Присадка
    sheet.getRange('D2').setValue(prisadkaName);
    // prisadkaDesignerName
    //sheet.getRange('F8').setValue(prisadkaDesignerName);
    if (prisadkaDesignerName !== '') {
      sheet.getRange('F8').setValue('конструктор ' + prisadkaDesignerName);
    }
    // Имя клиента
    sheet.getRange("E2").setValue(clientName);
    // Телефон клиента
    sheet.getRange("H8").setValue(clientPhone);
    // Дата заказа
    sheet.getRange("C8").setValue(orderDate);
    
    // Агрегация
    sheet.getRange("A5").setValue(millingSummary);
    sheet.getRange("D5").setValue(edgeSummary);
    sheet.getRange("F5").setValue(filmSummary);
    sheet.getRange("H5").setValue(materialSummary);

    customLog("Шапка заказа заполнена");

    // === NEW: Заполнение платежей (O, P, Q начиная со строки 6) ===
    if (payments.length > 0) {
      // Формируем двумерный массив для batch записи
      var paymentValues = payments.map(function(p) {
        var dateVal = '';
        if (p.paymentDate) {
          try {
            dateVal = Utilities.formatDate(new Date(p.paymentDate), 'Asia/Almaty', 'dd.MM.yyyy');
          } catch (e) {
            dateVal = String(p.paymentDate); // fallback если дата некорректна
          }
        }
        return [
          p.paymentType || '', // Col O (15)
          dateVal,             // Col P (16)
          p.amount || ''       // Col Q (17)
        ];
      });

      // Записываем все платежи одним вызовом
      // 6 - начальная строка, 15 - начальный столбец (O), кол-во строк, 3 столбца
      sheet.getRange(6, 15, paymentValues.length, 3).setValues(paymentValues);
    }

    customLog("Платежи добавлены");

    debugStage = 'fill-items';

    // === Детали (позиции) ===
    // Стартовая строка и максимальное количество строк под позиции
    var startRow = 12;
    var maxRows  = 50;

    // 1) Сортируем позиции по номеру detailNumber (1, 3, 4, 5, ...)
    //    Пропуски номеров сохраняются, мы их НЕ перенумеровываем.
    //    Позиции без detailNumber отправляем в конец.
    items.sort(function(a, b) {
      var na = Number(a && a.detailNumber);
      var nb = Number(b && b.detailNumber);

      var aHas = !isNaN(na);
      var bHas = !isNaN(nb);

      if (aHas && bHas) {
        return na - nb; // обычная сортировка по номеру позиции
      }
      if (aHas && !bHas) return -1; // с номером раньше
      if (!aHas && bHas) return 1;  // без номера позже
      return 0;                     // оба без номера — порядок не важен
    });

    // 2) Готовим массивы для пачечной записи в лист
    var colNumbers = []; // колонка "№" (A)
    var colGroup1  = []; // B,C,D
    var colGroup2  = []; // F,G,H,I
    var colGroup3  = []; // K

    for (var i = 0; i < maxRows; i++) {
      var item = items[i];

      if (item) {
        colNumbers.push([ item.detailNumber || '' ]);
        colGroup1.push([ item.height || '', item.width || '', item.quantity || '' ]);
        colGroup2.push([ item.itemType || '', item.edge || '', item.note || '', item.price || '' ]);
        colGroup3.push([ item.film || '' ]);
      } else {
        colNumbers.push(['']);
        colGroup1.push(['', '', '']);
        colGroup2.push(['', '', '', '']);
        colGroup3.push(['']);
      }
    }

    // 3) Записываем всё в таблицу
    sheet.getRange(startRow, 1, maxRows, 1).setValues(colNumbers); // №
    sheet.getRange(startRow, 2, maxRows, 3).setValues(colGroup1);  // высота/ширина/кол-во
    sheet.getRange(startRow, 6, maxRows, 4).setValues(colGroup2);  // тип/кромка/примечание/цена
    sheet.getRange(startRow, 11, maxRows, 1).setValues(colGroup3); // плёнка

    customLog("Детали добавлены");


    // ВАЖНО: Принудительно сохраняем изменения
    SpreadsheetApp.flush(); 
    debugStage = 'after-fill';
    
    // Пауза перед экспортом
    console.log("Ждем сохранения данных перед экспортом...");
    Utilities.sleep(7000); 

    debugStage = 'before-export';
    console.log("Конвертация в Excel...");

    // --- 5. Конвертация в Excel ---
    var xlsxBlob = getExcelBlob(ss);

    if (!xlsxBlob) {
      customLog("Не удалось скачать файл в формате Excel");
      throw new Error("Не удалось скачать файл в формате Excel");
    }

    // Удаляем все старые версии файла с тем же именем
    removeExistingXlsxByName(monthFolder, finalXlsxName);

    // Присваиваем имя блобу
    xlsxBlob.setName(finalXlsxName);

    console.log("Попытка создать файл Excel...");
    // Создаем файл в папке
    var finalFile = monthFolder.createFile(xlsxBlob);
    console.log("Excel файл создан: " + finalFile.getUrl());
    customLog("Excel файл создан: " + finalFile.getUrl());
    debugStage = 'after-export';

    
	// ВЫЗОВ ФУНКЦИИ ЛОГИРОВАНИЯ - добавление/обновление ЗАПИСИ в СВОДНОЙ ГУГЛ-ТАБЛИЦЕ
    saveToLogSheet(data, debugLogs, finalFile.getUrl());
    
    // --- 6. Удаляем временную Гугл Таблицу ---
    try {
      copyFile.setTrashed(true);
      console.log("Временный файл удален в корзину.");
    } catch (e) {
      console.warn("Ошибка при удалении временного файла: " + e);
    }
    debugStage = 'after-remove-temp';

    return makeJsonResponse({
      success: true,
      fileName: finalXlsxName,
      folder: monthFolder.getName(),
      xlsxUrl: finalFile.getUrl(),
      debug_info: debugLogs // <--- Возвращаем логи здесь
    });

  } catch (err) {
    console.error("CRITICAL ERROR: " + err);
    customLog("CRITICAL ERROR: " + err);
    
    // Если произошла ошибка, но файл успел создаться - попробуем его пометить
    if (copyFile) {
      try { copyFile.setName("ERROR_" + tempSpreadsheetName); } catch(e){}
    }
    
    return makeJsonResponse({
      success: false,
      error: String(err),
      stage: debugStage,
      debug_info: debugLogs // Возвращаем логи даже при ошибке
    });
  }
}

// === ФУНКЦИЯ ПОЛУЧЕНИЯ BLOB (содержимого) EXCEL ===
function getExcelBlob(spreadsheet) {
  console.log("function getExcelBlob");
  var id = spreadsheet.getId();
  // Специальная ссылка для экспорта
  var url = "https://docs.google.com/spreadsheets/d/" + id + "/export?format=xlsx";

  var params = {
    method: "GET",
    headers: {
      "Authorization": "Bearer " + ScriptApp.getOAuthToken()
    },
    muteHttpExceptions: true
  };

  var response = UrlFetchApp.fetch(url, params);
  var responseCode = response.getResponseCode();

  if (responseCode === 200) {
    return response.getBlob();
  } else {
    console.error("Ошибка экспорта. Код ответа: " + responseCode);
    console.error("Текст ошибки: " + response.getContentText());
    return null;
  }
}


// === ФУНКЦИЯ ЛОГИРОВАНИЯ - добавление/обновление ЗАПИСИ в СВОДНОЙ ГУГЛ-ТАБЛИЦЕ ===
// === НАСТРОЙКИ РЕЕСТРА ===
// ID сводной Google Таблицы (Реестра), которая выступает в роли базы данных.
// Сюда записывается строка с итоговой информацией по каждому заказу.
//DB_SPREADSHEET_ID
const DB_SPREADSHEET_ID = PropertiesService.getScriptProperties().getProperty('DB_SPREADSHEET_ID');

function saveToLogSheet(data, debugLogs, fileUrl) {

  function customLog(msg) {
    debugLogs.push(new Date().toISOString() + ": " + msg);
  }

  customLog("Данные для записи в гугл-таблицу получены");

  try {
    var ss = SpreadsheetApp.openById(DB_SPREADSHEET_ID);
    
    // Получаем текущий год для имени листа
    var currentYear = String(new Date().getFullYear()); 
    var sheet = ss.getSheetByName(currentYear);
    
    if (!sheet) {
      console.log("Лист '" + currentYear + "' не найден!!!");
      customLog("Лист '" + currentYear + "' не найден!!!");
      return; 
    }

    // === 1. ИСПРАВЛЕННЫЙ БЛОК МАТЕРИАЛОВ ===
    var materialSummary = '16мм';

    if (typeof data.materialSummary === 'string' && data.materialSummary.trim() !== '') {
      // Берем исходную строку
      materialSummary = data.materialSummary;
      
      customLog("data.materialSummary raw: " + materialSummary);

      // ПОСЛЕДОВАТЕЛЬНЫЕ ЗАМЕНЫ (ЦЕПОЧКА)
      
      // 1. Удаляем "МДФ" (с пробелом или без, регистронезависимо)
      // \s* означает "любое количество пробелов или их отсутствие"
      materialSummary = materialSummary.replace(/МДФ\s*/gi, '');

      // 2. Заменяем длинные названия ЛДСП на короткие
      // Делаем это последовательно, не используя 'original'
      materialSummary = materialSummary.replace(/ЛДСП 16мм - 2800\*2070/gi, 'ЛДСП');
      materialSummary = materialSummary.replace(/ЛДСП 16мм - 2750\*1830/gi, 'ЛДСП');

      // 3. Убираем лишние запятые или пробелы по краям, если остались
      materialSummary = materialSummary.trim();
      
      customLog("data.materialSummary processed: " + materialSummary);
    } else {
        materialSummary = '-';
    }
    // ========================================

    // Фрезеровка
    var millingSummary = 'Модерн';
    if (typeof data.millingSummary === 'string') {
        var lowerMilling = data.millingSummary.toLowerCase();
        if (lowerMilling.includes('выборка')) {
            millingSummary = 'Выборка';
        } else if (lowerMilling !== 'модерн') {
            millingSummary = 'Фрезеровка';
        }
    } else {
        millingSummary = '-';
    }

    // Статус заказа
    var orderStatusName = '-';
    if (typeof data.orderStatusName === 'string') {
        var lowerStatusName = data.orderStatusName.toLowerCase();
        if (lowerStatusName.includes('готов')) {
            orderStatusName = 'Готов';
        } else if (lowerStatusName === 'распилен') {
            orderStatusName = 'Распилен';
        } else if (lowerStatusName === 'выдан') {
            orderStatusName = 'Выдан';
        }
    }

    // Статус оплаты
    var paymentStatusName = '-';
    if (typeof data.paymentStatusName === 'string') {
        var lowerPaymentStatus = data.paymentStatusName.toLowerCase();
        if (lowerPaymentStatus.includes('частично')) {
            paymentStatusName = 'частично';
        } else if (lowerPaymentStatus === 'в долг') {
            paymentStatusName = 'в долг';
        } else if (lowerPaymentStatus === 'не оплачен') {
            paymentStatusName = 'не оплачен';
        } else if (lowerPaymentStatus === 'за счет фирмы') {
            paymentStatusName = 'за счет фирмы';
        } else if (lowerPaymentStatus === 'оплачен') {
            paymentStatusName = 'оплачен';
        }
    }

    // Статусы производства
    var productionStatusFileCNC = '-';
    var productionStatusFilm = '-';
    var productionStatusCutting = '-';
    var productionStatusShlif = '-';
    var productionStatusZakatka = '-';
    var productionStatusPack = '-';
    var productionStatusIssue = '-';

    if (typeof data.productionStatusName === 'string') {
        var lowerProductionStatus = data.productionStatusName.toLowerCase();
        if (lowerProductionStatus.includes('пленки') || lowerProductionStatus.includes('плёнки')) {
            productionStatusFilm = 'Готов';
        } else if (lowerProductionStatus === 'отрисован') {
            productionStatusFileCNC = 'отрисован';
        } else if (lowerProductionStatus === 'распилен') {
            productionStatusCutting = 'Готов';
        } else if (lowerProductionStatus === 'отшлифован') {
            productionStatusShlif = 'Готов';
        } else if (lowerProductionStatus === 'закатан') {
            productionStatusZakatka = 'Готов';
        } else if (lowerProductionStatus === 'упакован') {
            productionStatusPack = 'Готов';
        } else if (lowerProductionStatus === 'выдан') {
            productionStatusIssue = 'Готов';
        }
    }

    // Формируем массив данных строки
    var rowArray = new Array(22).fill(''); 
    
    rowArray[0]  = data.orderDate || '';          // A
    rowArray[1]  = data.orderName || '';          // B
    rowArray[2]  = data.prisadkaName || '';       // C 
    rowArray[3]  = data.clientName || '';         // D
    rowArray[4]  = data.totalArea || '',    	  // E
    rowArray[5]  = millingSummary,             	  // F
    rowArray[6]  = data.plannedCompletionDate || ''; // G (Имя переменной исправлено)
    rowArray[7]  = orderStatusName,   	          // H
    rowArray[8]  = paymentStatusName,             // I
    rowArray[10] = data.issueDate || '';          // K
    rowArray[11] = data.clientPhone || '',    	  // L
    rowArray[12] = productionStatusFileCNC,   	  // M
    rowArray[13] = materialSummary,           	  // N
    rowArray[14] = productionStatusFilm,          // O
    rowArray[15] = productionStatusCutting,       // P
    rowArray[16] = productionStatusShlif,         // Q
    rowArray[17] = productionStatusZakatka,       // R
    rowArray[18] = productionStatusPack,          // S
    rowArray[19] = productionStatusIssue,         // T
    rowArray[20] = data.orderId || '';            // U
    rowArray[21] = new Date();                    // V

    // Строка для технической ячейки
    var resultArrayString = rowArray.join(';');
    customLog("преобразованный массив данных: " + resultArrayString);

    // Оборачиваем в двойной массив для .setValues()
    var rowData = [ rowArray ];

    // Поиск строки для обновления
    var searchDate = String(rowData[0][0]).trim(); 
    var searchName = String(rowData[0][1]).trim(); 

    var lastRow = sheet.getLastRow();
    var rowIndexToWrite = -1;

    if (lastRow > 1) {
      var existingData = sheet.getRange(2, 1, lastRow - 1, 2).getDisplayValues();
      for (var i = 0; i < existingData.length; i++) {
        var rowDateString = existingData[i][0].trim();
        var rowName = existingData[i][1].trim(); 

        if (compareDates(searchDate, rowDateString) && rowName === searchName) {
          rowIndexToWrite = i + 2; 
          break;
        }
      }
    }

    // Определение новой строки
    if (rowIndexToWrite === -1) {
      var colA = sheet.getRange("A:A").getValues(); 
      var realLastRow = 0;
      for (var j = colA.length - 1; j >= 0; j--) {
        if (colA[j][0] !== "") {
          realLastRow = j + 1;
          break;
        }
      }
      rowIndexToWrite = realLastRow + 1;
      customLog("Новая запись в строку " + rowIndexToWrite);
    } else {
      customLog("Обновляем запись в строке " + rowIndexToWrite);
    }

    // === ЗАПИСЬ В ТАБЛИЦУ ===
    // 1. Записываем основной массив данных (используем setValues, т.к. это массив массивов)
    sheet.getRange(rowIndexToWrite, 1, 1, rowData[0].length).setValues(rowData);
    
    // 2. ИСПРАВЛЕНО: Записываем техническую строку (используем setValue, т.к. это одна строка)
    sheet.getRange(rowIndexToWrite, rowData[0].length + 1, 1, 1).setValue(resultArrayString);

  } catch (e) {
    customLog("Ошибка записи заказа в гугл-таблицу: " + e);
    console.error("Ошибка реестра: " + e);
  }

  // Функция сравнения дат
  function compareDates(jsonStringDate, sheetStringDate) {
      if (!jsonStringDate || !sheetStringDate) return false;
      var parts = jsonStringDate.split("."); 
      if (parts.length !== 3) return false;
      var inputDate = new Date(parts[2], parts[1] - 1, parts[0]);

      var sheetParts = sheetStringDate.split(".");
      if (sheetParts.length !== 3) return false; 
      var sheetDateObject = new Date(sheetParts[2], sheetParts[1] - 1, sheetParts[0]);

      var timeZone = Session.getScriptTimeZone();
      var formattedInput = Utilities.formatDate(inputDate, timeZone, "yyyy-MM-dd");
      var formattedSheet = Utilities.formatDate(sheetDateObject, timeZone, "yyyy-MM-dd");

      return formattedInput === formattedSheet;
  }
}