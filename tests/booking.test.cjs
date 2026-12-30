// node --test tests/booking.test.cjs
// Изолированная проверка контракта сайта и Apps Script. Не обращается к Google или ntfy.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const source = name => fs.readFileSync(path.join(__dirname, '..', name), 'utf8');
const script = source('google-apps-script.js');
const html = source('index.html');
const rooms = vm.runInNewContext(html.match(/const ROOMS = (\[[\s\S]*?\n    \]);/)[1]);
const online = rooms.filter(r => !r.phoneOnly);

function mockService(pushStatus = 200) {
  const sheets = [];
  const alerts = [];
  const cache = new Map();
  const ss = { getSheets: () => sheets, getSpreadsheetTimeZone: () => 'Europe/Moscow' };
  const ctx = vm.createContext({
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ss,
      flush() {},
      newDataValidation: () => ({
        requireValueInList() { return this; }, setAllowInvalid() { return this; }, build() {}
      })
    },
    ContentService: {
      MimeType: { JSON: 'json' },
      createTextOutput: json => ({ setMimeType: () => JSON.parse(json) })
    },
    PropertiesService: { getScriptProperties: () => ({ getProperty: () => 'local-test' }) },
    CacheService: { getScriptCache: () => ({ get: key => cache.get(key), put: (k, v) => cache.set(k, v) }) },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    UrlFetchApp: { fetch(url, options) {
      alerts.push({ payload: JSON.parse(options.payload), recorded: sheets.some(s => s.rows.length) });
      return {
        getResponseCode: () => pushStatus,
        getContentText: () => JSON.stringify({ event: 'message', id: 'test', topic: 'local-test' })
      };
    } },
    Utilities: {
      getUuid: () => 'abcd',
      formatDate: (_date, _zone, fmt) => fmt === 'yyyy-MM-dd' ? '2030-01-01' : '20300101-123456'
    }
  });
  vm.runInContext(script, ctx);
  for (const room of online) {
    const rows = [];
    sheets.push({
      rows, getName: () => room.title, getParent: () => ss,
      getLastRow: () => rows.length + 1, appendRow: row => rows.push(row), setRowHeight() {},
      getRange: (r, c, size, width) => ({
        setDataValidation() {}, setNumberFormat() {}, setVerticalAlignment() {}, setFontFamily() {},
        getValues: () => rows.slice(r - 2, r - 2 + size).map(row => row.slice(c - 1, c - 1 + width))
      })
    });
  }
  const post = overrides => ctx.doPost({ postData: { contents: JSON.stringify({
    name: 'Проверка', phone: '+70000000000', room: online[0].title,
    tariff: 'daily', checkin: '2030-01-10', checkout: '2030-01-12', ...overrides
  }) } });
  return { sheets, post, alerts, get: () => ctx.doGet() };
}

test('Карточки показывают телефон своего адреса, возврат к форме сохраняет две квартиры только для звонков', () => {
  const phones = { sovetskaya: 'tel:+79044444491', tyumenskiy: 'tel:+79613047603' };
  const script = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)]
    .find(([, code]) => code.includes('function buildRoomCardHtml'))[1];
  const page = html.replace(/<(script|style|template)\b[^>]*>[\s\S]*?<\/\1>/g, '');
  const header = page.match(/<header\b[\s\S]*?<\/header>/)[0];
  assert.deepEqual([...header.matchAll(/href="(tel:[^"]+)"/g)].map(m => m[1]), Object.values(phones));
  assert.doesNotMatch(page, /data-action="open-booking"|id="booking-form"|Забронировать/);
  assert.equal(rooms.length, 7);
  for (const enabled of [false, true]) {
    const ctx = vm.createContext({ document: { addEventListener() {} }, ONLINE_BOOKING_ENABLED: enabled });
    vm.runInContext(script, ctx);
    for (const [i, room] of rooms.entries()) {
      const card = ctx.buildRoomCardHtml(room, i);
      if (enabled && !room.phoneOnly) {
        assert.match(card, /data-action="open-booking"/);
      } else {
        const links = [...card.matchAll(/href="(tel:[^"]+)"/g)].map(m => m[1]);
        assert.deepEqual(links, [phones[room.addressKey]], room.title);
        assert.doesNotMatch(card, /open-booking|Забронировать/);
      }
    }
  }
});

test('В календаре ровно пять гостиничных вариантов, заявки попадают на свои листы', () => {
  const { get, post, sheets } = mockService();
  const ids = ['studio-comfort', 'studio-loft', 'studio-loft-premium', 'room-2-comfort', 'room-3-comfort-plus'];
  assert.deepEqual(Object.keys(get().booked).sort(), ids.sort());
  for (const room of online) {
    const result = post({ room: room.title });
    assert.equal(result.status, 'success');
    assert.equal(result.room, room.title);
    const rows = sheets.find(s => s.getName() === room.title).rows;
    assert.equal(rows[0][0], result.id);
    assert.equal(rows[0][9], 'Ожидание');
    assert.equal(post({ room: room.title, tariff: 'hourly', hourlyDate: '2030-01-12' }).status,
      room.allowHourly ? 'success' : 'error');
  }
});

test('Обе квартиры на Советской доступны только по телефону, включая старое имя трёхкомнатной', () => {
  const { post, sheets } = mockService();
  const apartments = rooms.filter(room => room.phoneOnly);
  assert.equal(apartments.length, 2);
  for (const room of apartments) {
    assert.equal(room.addressFull, 'ул. Советская, 94');
    assert.equal(room.allowHourly, false);
    assert.equal(room.extraGuestPrice, 0);
    assert.equal(room.price, room.id === 'room-1' ? 2200 : 3500);
    assert.equal(post({ room: room.title }).status, 'error');
  }
  assert.equal(post({ room: '3-х комнатная комфорт' }).status, 'error');
  assert.equal(sheets.some(s => s.rows.length > 0), false);
});

test('Учитываются только подтверждённые ночи, можно выехать в день другого заезда', () => {
  const { post, get, sheets } = mockService();
  post({});
  assert.deepEqual(get().booked['studio-comfort'].daily, []);
  sheets[0].rows[0][9] = 'Забронировано';
  assert.deepEqual(get().booked['studio-comfort'].daily, ['2030-01-10', '2030-01-11']);
  assert.equal(post({ checkin: '2030-01-09', checkout: '2030-01-10' }).status, 'success');
  assert.equal(post({ checkin: '2030-01-09', checkout: '2030-01-13' }).status, 'error');
  assert.equal(post({ tariff: 'hourly', hourlyDate: '2030-01-11' }).status, 'error');
  assert.equal(post({ checkin: '2030-01-12', checkout: '2030-01-13' }).status, 'success');
  sheets[0].rows[0][9] = 'Отклонено';
  assert.equal(post({}).status, 'success');
});

test('Почасовая бронь, неверный период, прошедшие даты и текстовые поля', () => {
  const { post, get, sheets } = mockService();
  assert.equal(post({ tariff: 'hourly', hourlyDate: '2030-01-11', comment: '=1+2' }).status, 'success');
  assert.equal(sheets[0].rows[0][10], "'=1+2");
  assert.equal(sheets[0].rows[0][3], "'+70000000000");
  sheets[0].rows[0][9] = 'Забронировано';
  assert.deepEqual(get().booked['studio-comfort'].hourly, ['2030-01-11']);
  assert.equal(post({}).status, 'error');
  assert.equal(post({ checkin: '2029-12-31', checkout: '2030-01-01' }).status, 'error');
  assert.equal(post({ checkin: '2030-02-29', checkout: '2030-03-01' }).status, 'error');
  assert.equal(post({ checkout: '2030-01-10' }).status, 'error');
});

test('Уведомление отправляется после записи, без имени, телефона и комментария', () => {
  const { post, alerts } = mockService();
  assert.equal(post({ room: '1-комнатная квартира' }).status, 'error');
  assert.equal(alerts.length, 0);
  const result = post({ name: 'Имя гостя', comment: 'Личные данные' });
  assert.equal(result.notified, true);
  assert.equal(alerts.length, 1);
  assert.ok(alerts[0].recorded);
  assert.ok(alerts[0].payload.message.includes(result.id));
  assert.ok(alerts[0].payload.title.includes(result.room));
  assert.doesNotMatch(JSON.stringify(alerts), /Имя гостя|Личные данные|70000000000/);
  post({ name: 'ТЕСТ — не бронировать' });
  assert.equal(alerts[1].payload.title, 'ТЕСТ — не бронировать');
});

test('Сбой уведомления не отменяет запись в таблице', () => {
  const { post, sheets } = mockService(503);
  const result = post({});
  assert.equal(result.status, 'success');
  assert.equal(result.notified, false);
  assert.equal(sheets[0].rows.length, 1);
});
