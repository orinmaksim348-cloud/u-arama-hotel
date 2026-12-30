/**
 * ===================================================================
 * ГОСТЕВОЙ ДОМ «У АРАМА» (г. Шахты, Ростовская обл.)
 * Google Apps Script для автоматического учёта бронирований
 * и блокировки занятых дат на сайте.
 * ===================================================================
 * 
 * @OnlyCurrentDoc
 * Инструкция по обновлению веб-приложения находится в GOOGLE_SHEETS_SETUP.md.
 */

// Только номера с онлайн-заявкой. История квартир на Советской сохраняется в прежних листах.
var ROOMS_CONFIG = [
  { id: 'studio-comfort', name: 'Студия комфорт' },
  { id: 'room-2-comfort', name: '2-х комнатная комфорт+' },
  { id: 'room-3-comfort-plus', name: '3-х комнатная комфорт+', dailyOnly: true },
  { id: 'studio-loft', name: 'Студия-лофт' },
  { id: 'studio-loft-premium', name: 'Студия-лофт премиум' }
];

var HEADERS = [
  'ID заявки',
  'Дата заявки',
  'Имя гостя',
  'Телефон',
  'Формат',
  'Заезд / Дата',
  'Выезд / Длительность',
  'Гостей',
  'Стоимость',
  'Статус',
  'Пожелания гостя'
];

/**
 * 1. ОБРАБОТКА POST-ЗАПРОСА (Когда гость отправляет заявку на сайте)
 * Добавляет новую строку в лист нужной квартиры со статусом «Ожидание».
 */
function doPost(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var data;
    
    if (e && e.postData && e.postData.contents) {
      try {
        data = JSON.parse(e.postData.contents);
      } catch (jsonErr) {
        data = e.parameter || {};
      }
    } else if (e && e.parameter) {
      data = e.parameter;
    } else {
      data = {};
    }

    var roomTitle = String(data.room || '').trim();
    var room = ROOMS_CONFIG.find(function(item) { return item.name === roomTitle; });
    if (!room) throw new Error('Для этого объекта нет онлайн-бронирования');
    var phone = String(data.phone || '').trim();
    if (!String(data.name || '').trim() || !/^[+\d\s().-]+$/.test(phone) || !/^\d{7,15}$/.test(phone.replace(/\D/g, ''))) {
      throw new Error('Не указаны имя или телефон');
    }

    var now = new Date();
    var dateOrder = Utilities.formatDate(now, 'GMT+3', 'dd.MM.yyyy HH:mm');
    var bookingId = 'UA-' + Utilities.formatDate(now, 'GMT+3', 'yyyyMMdd-HHmmss') + '-' + Utilities.getUuid().slice(0, 4);

    var isHourly = data.tariff === 'hourly' || (data.tariffLine && String(data.tariffLine).indexOf('По часам') !== -1);
    var tariffName = isHourly ? 'По часам' : 'Посуточно';
    var checkinVal = isHourly ? (data.hourlyDate || data.checkin || '') : (data.checkin || '');
    var checkoutVal = isHourly ? (data.hourlyDuration || '3 часа') : (data.checkout || '');

    if (room.dailyOnly && isHourly) throw new Error('Доступна только посуточная аренда');
    if (!validDate(checkinVal) || checkinVal < Utilities.formatDate(now, 'GMT+3', 'yyyy-MM-dd') ||
        (!isHourly && (!validDate(checkoutVal) || checkoutVal <= checkinVal))) {
      throw new Error('Проверьте даты проживания');
    }

    var sheet = getOrCreateRoomSheet(ss, roomTitle);
    var dates = getRoomDates(sheet);
    var conflict = dates.daily.concat(dates.hourly).some(function(day) {
      return isHourly ? day === checkinVal : day >= checkinVal && day < checkoutVal;
    });
    if (conflict) throw new Error('На выбранные даты номер занят');

    var newRow = [
      bookingId,
      dateOrder,
      sheetText(data.name),
      sheetText(phone),
      tariffName,
      checkinVal,
      isHourly ? sheetText(checkoutVal) : checkoutVal,
      sheetText(data.guests || '2'),
      data.price ? sheetText(data.price + (String(data.price).indexOf('₽') === -1 ? ' ₽' : '')) : '',
      'Ожидание', // Начальный статус!
      sheetText(data.comment)
    ];

    var lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      sheet.appendRow(newRow);
      SpreadsheetApp.flush();
      // Сбой оформления не должен приводить к повторной заявке после записи строки.
      try {
        formatBookingRow_(sheet, sheet.getLastRow());
      } catch (formatError) {
        console.warn('Не удалось оформить строку ' + bookingId);
      }
    } finally {
      lock.releaseLock();
    }

    var notified = notifyBooking_(roomTitle, bookingId, data.name === 'ТЕСТ — не бронировать');
    return ContentService.createTextOutput(JSON.stringify({
      status: 'success',
      id: bookingId,
      room: roomTitle,
      notified: notified,
      message: 'Заявка получена и ожидает подтверждения'
    })).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      status: 'error',
      message: 'Не удалось сохранить заявку. Проверьте даты и контактные данные.'
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

// Уведомляем владельца только с сервера и только после записи заявки.
// Не передаём в ntfy данные, которые ввёл гость. Тему берём из настроек проекта.
function notifyBooking_(roomTitle, bookingId, test) {
  try {
    var topic = PropertiesService.getScriptProperties().getProperty('NTFY_TOPIC');
    if (!topic) throw new Error('Не настроена тема');
    // Ограничиваем частоту уведомлений, сохраняя все поступившие заявки.
    var cache = CacheService.getScriptCache();
    var key = 'alerts:' + Math.floor(Date.now() / 60000);
    var count = Number(cache.get(key) || 0);
    if (count >= 10) return false;
    cache.put(key, String(count + 1), 65);

    var payload = {
      topic: topic,
      title: test ? 'ТЕСТ — не бронировать' : 'Новая заявка · ' + roomTitle,
      message: test
        ? 'Проверка сайта · ' + bookingId + '. Звонить не нужно. Заявку можно отклонить.'
        : 'Заявка ' + bookingId + '. Проверьте даты и контакты гостя в Google Таблице.',
      priority: test ? 2 : 5,
      tags: ['hotel', 'bell']
    };
    var response = UrlFetchApp.fetch('https://ntfy.sh/', {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    if (response.getResponseCode() !== 200) {
      console.warn('ntfy HTTP ' + response.getResponseCode());
      return false;
    }
    var result = JSON.parse(response.getContentText());
    return result.event === 'message' && !!result.id && result.topic === topic;
  } catch (err) {
    console.warn('Уведомление не подтверждено для ' + bookingId);
    return false;
  }
}

function formatBookingRow_(sheet, lastRow) {

  var statusCell = sheet.getRange(lastRow, 10);
  var rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Ожидание', 'Забронировано', 'Отклонено'], true)
    .setAllowInvalid(true)
    .build();
  statusCell.setDataValidation(rule);

  // Задаем текстовый формат для ячейки телефона (колонка 4)
  sheet.getRange(lastRow, 4).setNumberFormat('@');

  // Выравнивание и форматирование новой строки
  sheet.getRange(lastRow, 1, 1, HEADERS.length).setVerticalAlignment('middle');
  sheet.getRange(lastRow, 1, 1, HEADERS.length).setFontFamily('Arial');
  sheet.setRowHeight(lastRow, 28);
}

/**
 * 2. ОБРАБОТКА GET-ЗАПРОСА (Сайт запрашивает занятые даты для календарей)
 * Сканирует листы номеров. Если статус строки === «Забронировано»,
 * возвращает эти даты сайту для закрытия.
 */
function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    setupSheetsIfMissing(ss);

    var bookedResult = {};

    ROOMS_CONFIG.forEach(function(room) {
      var sheet = getSheetByNameCaseInsensitive(ss, room.name);
      var dates = getRoomDates(sheet);
      bookedResult[room.id] = { title: room.name, daily: dates.daily, hourly: dates.hourly };
    });

    return ContentService.createTextOutput(JSON.stringify({
      status: 'success',
      updatedAt: Utilities.formatDate(new Date(), 'GMT+3', 'yyyy-MM-dd HH:mm:ss'),
      booked: bookedResult
    })).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      status: 'error',
      message: 'Не удалось прочитать календарь.'
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

// При записи в таблицу все поля гостя должны оставаться текстом.
function sheetText(value) {
  var text = String(value || '').trim();
  return /^[=+@-]/.test(text) ? "'" + text : text;
}

function validDate(value) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) return false;
  var date = new Date(value + 'T00:00:00Z');
  return !isNaN(date.getTime()) && date.toISOString().slice(0, 10) === value;
}

// И календарь, и запись заявки используют одни и те же подтверждённые даты.
function getRoomDates(sheet) {
  var dates = { daily: [], hourly: [] };
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return dates;
  var zone = sheet.getParent().getSpreadsheetTimeZone();
  // E–J: формат, заезд, выезд, гости, стоимость, статус.
  sheet.getRange(2, 5, lastRow - 1, 6).getValues().forEach(function(row) {
    var status = String(row[5] || '').trim().toLowerCase();
    if (['забронировано', 'забронироано', 'забронирован', 'подтверждено'].indexOf(status) === -1) return;
    var start = formatDateISO(row[1], zone);
    if (!validDate(start)) return;
    if (String(row[0]).toLowerCase().indexOf('час') !== -1) {
      if (dates.hourly.indexOf(start) === -1) dates.hourly.push(start);
    } else {
      getDaysRange(start, formatDateISO(row[2], zone)).forEach(function(day) {
        if (dates.daily.indexOf(day) === -1) dates.daily.push(day);
      });
    }
  });
  return dates;
}

/**
 * Поиск листа без учёта регистра и лишних пробелов
 */
function getSheetByNameCaseInsensitive(ss, name) {
  var target = String(name).trim().toLowerCase();
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    if (sheets[i].getName().trim().toLowerCase() === target) {
      return sheets[i];
    }
  }
  return null;
}

/**
 * Создать или получить лист номера
 */
function getOrCreateRoomSheet(ss, roomName) {
  var sheet = getSheetByNameCaseInsensitive(ss, roomName);
  if (!sheet) {
    sheet = ss.insertSheet(roomName);
    formatSheetHeader(sheet);
  }
  return sheet;
}

/**
 * Оформление шапки таблицы, ширины колонок и условного форматирования статусов
 */
function formatSheetHeader(sheet) {
  sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  sheet.getRange(1, 1, 1, HEADERS.length)
    .setBackground('#1055D6')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setFontFamily('Arial')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 36);
  sheet.setFrozenRows(1);

  // Ширина колонок
  sheet.setColumnWidth(1, 150); // ID
  sheet.setColumnWidth(2, 140); // Дата заявки
  sheet.setColumnWidth(3, 140); // Имя
  sheet.setColumnWidth(4, 140); // Телефон
  sheet.setColumnWidth(5, 110); // Формат
  sheet.setColumnWidth(6, 120); // Заезд
  sheet.setColumnWidth(7, 130); // Выезд
  sheet.setColumnWidth(8, 80);  // Гостей
  sheet.setColumnWidth(9, 110); // Стоимость
  sheet.setColumnWidth(10, 150); // Статус
  sheet.setColumnWidth(11, 260); // Пожелания

  // Колонка D (Телефон) - принудительно устанавливаем формат Plain Text (@),
  // чтобы при любом редактировании номера с плюсом не возникало #ERROR!
  try {
    sheet.getRange(2, 4, Math.max(100, sheet.getMaxRows() - 1), 1).setNumberFormat('@');
  } catch(e) {}

  // Условное форматирование для колонки J (Статус):
  // «Ожидание» -> янтарный, «Забронировано» -> зелёный, «Отклонено» -> светло-красный
  try {
    var statusRange = sheet.getRange("J2:J1000");
    var rulePending = SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo("Ожидание")
      .setBackground("#FEF3C7")
      .setFontColor("#92400E")
      .setRanges([statusRange])
      .build();

    var ruleBooked = SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo("Забронировано")
      .setBackground("#D1FAE5")
      .setFontColor("#065F46")
      .setRanges([statusRange])
      .build();

    var ruleRejected = SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo("Отклонено")
      .setBackground("#FEE2E2")
      .setFontColor("#991B1B")
      .setRanges([statusRange])
      .build();

    sheet.setConditionalFormatRules([rulePending, ruleBooked, ruleRejected]);
  } catch (e) {
    // В старых версиях API правила пропускаются без падения
  }
}

/**
 * Создаёт недостающие листы для номеров с онлайн-бронированием
 */
function setupSheetsIfMissing(ss) {
  ROOMS_CONFIG.forEach(function(room) {
    if (!getSheetByNameCaseInsensitive(ss, room.name)) {
      var sh = ss.insertSheet(room.name);
      formatSheetHeader(sh);
    }
  });
}

/**
 * Преобразует любую дату таблицы в строку YYYY-MM-DD
 */
function formatDateISO(val, zone) {
  if (!val) return null;
  if (val instanceof Date) {
    return Utilities.formatDate(val, zone, 'yyyy-MM-dd');
  }
  var s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  var match = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})/);
  if (match) {
    return match[3] + '-' + ('0' + match[2]).slice(-2) + '-' + ('0' + match[1]).slice(-2);
  }
  return null;
}

/**
 * Возвращает массив всех дней между датой заезда и выезда (включительно все ночи)
 */
function getDaysRange(inStr, outStr) {
  var list = [];
  if (!inStr) return list;
  var start = Date.parse(inStr + 'T00:00:00Z');
  var end = validDate(outStr) ? Date.parse(outStr + 'T00:00:00Z') : start;
  var day = 86400000;
  for (var t = start; t < Math.max(start + day, end); t += day) {
    list.push(new Date(t).toISOString().slice(0, 10));
  }
  return list;
}

/**
 * Вспомогательное исправление старых ячеек с ошибкой #ERROR! в колонке телефона (Колонка D)
 * Если в ячейке находится формула вида =+7904... или значение #ERROR!,
 * функция конвертирует её в чистый текст '+7... и форматирует как Plain text.
 */
function fixPhoneErrors(sheet) {
  try {
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return;
    var range = sheet.getRange(2, 4, lastRow - 1, 1);
    var formulas = range.getFormulas();
    var values = range.getValues();
    for (var i = 0; i < values.length; i++) {
      var formula = String(formulas[i][0] || '').trim();
      var val = String(values[i][0] || '').trim();
      if (formula && (formula.indexOf('=+') === 0 || formula.indexOf('+') === 0)) {
        var cleanPhone = formula.replace(/^=/, '');
        range.getCell(i + 1, 1).setNumberFormat('@').setValue("'" + cleanPhone);
      } else if (val === '#ERROR!' && formula) {
        var cleanPhone = formula.replace(/^=/, '');
        range.getCell(i + 1, 1).setNumberFormat('@').setValue("'" + cleanPhone);
      }
    }
  } catch (err) {
    // Безопасный перехват без остановки выполнения
  }
}
