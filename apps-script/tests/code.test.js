#!/usr/bin/env node
/**
 * Тесты Apps Script таблицы «Список оборудования» на моках (без Google).
 * Запуск: node apps-script/tests/code.test.js
 * Проверяет раскладку столбцов по заголовкам и сценарии, найденные на ревью 0999.
 * Формулы движком Sheets не вычисляются — проверяется только их текст.
 */
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');

const CODE = fs.readFileSync(process.env.CODE_GS || path.join(__dirname, '..', 'Code.gs'), 'utf8');
const STUB = fs.readFileSync(path.join(__dirname, '..', 'rollback', 'SafeStub.gs'), 'utf8');

// ── Моки ──────────────────────────────────────────────
function colL(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function colN(l) { let n = 0; for (const ch of l) n = n * 26 + ch.charCodeAt(0) - 64; return n; }

function mkSheet(name, rows) {
  // ячейка: { v, f, link }
  const grid = rows.map(r => r.map(v => (v && typeof v === 'object' && !Array.isArray(v)) ? Object.assign({}, v) : { v }));
  const cell = (r, c) => {
    while (grid.length < r) grid.push([]);
    const row = grid[r - 1];
    while (row.length < c) row.push({ v: '' });
    return row[c - 1];
  };
  const peek = (r, c) => (grid[r - 1] && grid[r - 1][c - 1]) || { v: '' };
  const nonEmpty = x => x && ((x.v !== '' && x.v !== undefined && x.v !== null) || x.f);
  // строки, добавленные тестом через grid.push, приводим к виду { v }
  const fix = () => grid.forEach(row => row.forEach((x, i) => { if (!(x && typeof x === 'object')) row[i] = { v: x }; }));
  const sheet = {
    grid,
    getName: () => name,
    getMaxRows: () => 1000,
    getLastRow: () => { fix(); for (let r = grid.length; r >= 1; r--) if (grid[r - 1].some(nonEmpty)) return r; return 0; },
    getLastColumn: () => { fix(); let m = 0; grid.forEach(row => row.forEach((x, i) => { if (nonEmpty(x)) m = Math.max(m, i + 1); })); return m; },
    getRange(r, c, nr = 1, nc = 1) {
      fix();
      if (typeof r === 'string') {
        const m = r.match(/^([A-Z]+)(\d+)$/); c = colN(m[1]); r = +m[2]; nr = 1; nc = 1;
      }
      const each = fn => { for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) fn(cell(r + i, c + j), i, j); };
      const rng = {
        getRow: () => r, getColumn: () => c,
        getA1Notation: () => colL(c) + r,
        getValues: () => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => { const x = peek(r + i, c + j); return x.f ? (x.v === undefined ? '' : x.v) : (x.v === undefined ? '' : x.v); })),
        getValue: () => rng.getValues()[0][0],
        getFormula: () => peek(r, c).f || '',
        getRichTextValue: () => { const x = peek(r, c); return { getText: () => String(x.v), getLinkUrl: () => x.link || null }; },
        getRichTextValues: () => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => { const x = peek(r + i, c + j); return { getText: () => String(x.v), getLinkUrl: () => x.link || null }; })),
        setValue: v => { each(x => { if (x.dv && v !== '' && !x.dv.includes(String(v))) { const err = new Error('В ячейке нарушены правила проверки данных: ' + v); if (sheet.deferred) { sheet.deferred.push(err); return; } throw err; } x.v = v; delete x.f; delete x.link; }); return rng; },
        getDataValidation: () => { const x = peek(r, c); return x.dv ? { getCriteriaType: () => 'VALUE_IN_LIST', getCriteriaValues: () => [x.dv, true], getAllowInvalid: () => false } : null; },
        setFormula: f => { each(x => { x.f = f; x.v = ''; delete x.link; }); return rng; },
        setFormulas: fs2 => { each((x, i, j) => { x.f = fs2[i][j]; x.v = ''; }); return rng; },
        setRichTextValue: rt => { each(x => { x.v = rt.text; x.link = rt.link; delete x.f; }); return rng; },
        clearContent: () => { each(x => { x.v = ''; delete x.f; delete x.link; }); return rng; },
        clearDataValidations: () => rng, setDataValidation: () => rng,
        setBackground: () => rng, setNumberFormat: () => rng, setFontWeight: () => rng,
        sort: ({ column, ascending }) => {
          const block = grid.slice(r - 1, r - 1 + nr).map(row => { const out = []; for (let j = 0; j < nc; j++) out.push(row[c - 1 + j] || { v: '' }); return out; });
          const k = column - c;
          block.sort((a, b) => { const x = String(a[k].v), y = String(b[k].v); return (ascending ? 1 : -1) * x.localeCompare(y, 'ru'); });
          block.forEach((row, i) => { for (let j = 0; j < nc; j++) cell(r + i, c + j); grid[r - 1 + i].splice(c - 1, nc, ...row); });
          return rng;
        },
      };
      return rng;
    },
    getRangeList: a1s => ({
      clearContent: () => { a1s.forEach(a => sheet.getRange(a).clearContent()); },
      setBackground: () => {},
    }),
  };
  return sheet;
}

function mkEnv({ locale = 'ru_RU', simpleMode = false } = {}) {
  const props = {};
  const alerts = [];
  const toasts = [];
  const triggers = [];
  const sheets = {};
  const ss = {
    getSpreadsheetLocale: () => locale,
    getSheetByName: n => sheets[n] || null,
    toast: (m) => toasts.push(m),
    insertSheet: n => (sheets[n] = mkSheet(n, [[]])),
  };
  const ui = {
    alert: (a, b) => { alerts.push(b || a); return 'OK'; },
    ButtonSet: { OK_CANCEL: 'OK_CANCEL' }, Button: { OK: 'OK' },
    createMenu: () => { const m = { addItem: () => m, addSeparator: () => m, addSubMenu: () => m, addToUi: () => m }; return m; },
  };
  const ctx = {
    console,
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ss, getActive: () => ss, getUi: () => ui,
      // как в Google: ошибка проверки данных всплывает при сбросе изменений
      flush: () => { for (const n of Object.keys(sheets)) { const d = sheets[n].deferred; if (d && d.length) throw d.splice(0)[0]; } },
      DataValidationCriteria: { VALUE_IN_LIST: 'VALUE_IN_LIST', VALUE_IN_RANGE: 'VALUE_IN_RANGE' },
      newRichTextValue: () => { const b = { text: '', link: null, setText: t => { b.text = t; return b; }, setLinkUrl: l => { b.link = l; return b; }, build: () => ({ text: b.text, link: b.link }) }; return b; },
      newDataValidation: () => { const b = { requireValueInList: () => b, setAllowInvalid: () => b, setHelpText: () => b, build: () => ({}) }; return b; },
    },
    CacheService: { getScriptCache: () => ({ get: () => null, put: () => {}, remove: () => {} }) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => (k in props ? props[k] : null), setProperty: (k, v) => { props[k] = String(v); }, deleteProperty: k => { delete props[k]; } }) },
    ScriptApp: {
      getProjectTriggers: () => { if (ctx.__simple) throw new Error('нет прав в простом триггере'); return triggers.slice(); },
      deleteTrigger: t => { const i = triggers.indexOf(t); if (i >= 0) triggers.splice(i, 1); },
      newTrigger: h => { const b = { timeBased: () => b, after: () => b, forSpreadsheet: () => b, onEdit: () => b, create: () => { const t = { getHandlerFunction: () => h }; triggers.push(t); return t; } }; return b; },
    },
    LockService: { getScriptLock: () => ({ tryLock: () => true, waitLock: () => {}, releaseLock: () => {} }) },
    Session: { getActiveUser: () => ({ getEmail: () => 'test@example.com' }) },
    UrlFetchApp: { fetch: () => { throw new Error('сеть в тестах не используется'); } },
  };
  vm.createContext(ctx);
  vm.runInContext(CODE, ctx, { filename: 'Code.gs' });
  const run = src => vm.runInContext(src, ctx);
  return { ctx, run, props, alerts, toasts, triggers, sheets, reset: () => run('colsCache_ = null; formulaSep_ = null;') };
}

// Раскладка Романа после 03.12.2026
const EQ_HEAD = ['Номер на плане', 'Категория', 'Фото', 'Название производителя и ссылка ', 'Количество ', 'Размеры \nШ-Г-В', 'кВт', 'Подключение к воде', 'Цена', 'Сумма '];
const LIB_HEAD = ['Тип', 'Фото', 'Название ', 'ШхГхВ', 'кВт', 'Подлючение к воде', 'Цена', 'Категория', 'Ссылка на фото'];
const libRow = (type, model, link, price, cat, photo) =>
  [type, { v: '', f: '=IF(I2="";"";IMAGE(I2))' }, { v: model, link }, '1x1x1', '1,5', 'нет', price, cat, photo];

function standardEnv(opts) {
  const env = mkEnv(opts);
  env.sheets['Оборудование'] = mkSheet('Оборудование', [EQ_HEAD,
    [1, 'Кофемашины', { v: '', f: '=PHOTO2' }, 'Sanremo D8', 2, '808x555x500', '4,5', 'да', 656100, { v: '', f: '=E2*I2' }],
    [2, '', { v: '', f: '=PHOTO3' }, '', 1, '', '', '', '', ''],
  ]);
  env.sheets['Бибилиотека оборудования'] = mkSheet('Бибилиотека оборудования', [LIB_HEAD,
    libRow('Кофемашина', 'Sanremo D8', 'https://shop/a', 656100, 'Кофемашины', 'https://img/a.jpg'),
    libRow('Кофемолка', 'Anfim SP2', 'https://shop/b', 120000, 'Кофемолки', 'https://img/b.jpg'),
  ]);
  env.reset();
  return env;
}

const tests = [];
const test = (name, fn) => tests.push({ name, fn });

// ── Раскладка ─────────────────────────────────────────
test('столбцы библиотеки и «Оборудования» по заголовкам в раскладке Романа', () => {
  const env = standardEnv();
  const lib = env.run('({NAME:LIB.NAME,PHOTO:LIB.PHOTO,PRODUCER:LIB.PRODUCER,DIMENSIONS:LIB.DIMENSIONS,KW:LIB.KW,WATER:LIB.WATER,PRICE:LIB.PRICE,CATEGORY:LIB.CATEGORY,PHOTO_URL:LIB.PHOTO_URL,DATA_START:LIB.DATA_START})');
  assert.deepStrictEqual({ ...lib }, { NAME: 0, PHOTO: 1, PRODUCER: 2, DIMENSIONS: 3, KW: 4, WATER: 5, PRICE: 6, CATEGORY: 7, PHOTO_URL: 8, DATA_START: 2 });
  const eq = env.run('({NUMBER:EQ.NUMBER,CATEGORY:EQ.CATEGORY,PHOTO:EQ.PHOTO,NAME:EQ.NAME,QTY:EQ.QTY,DIMENSIONS:EQ.DIMENSIONS,KW:EQ.KW,WATER:EQ.WATER,PRICE:EQ.PRICE,TOTAL:EQ.TOTAL})');
  assert.deepStrictEqual({ ...eq }, { NUMBER: 1, CATEGORY: 2, PHOTO: 3, NAME: 4, QTY: 5, DIMENSIONS: 6, KW: 7, WATER: 8, PRICE: 9, TOTAL: 10 });
});

test('без обязательного заголовка — понятная ошибка, а не запись в чужой столбец', () => {
  const env = standardEnv();
  env.sheets['Оборудование'].grid[0][8] = { v: 'Стоимость' };
  env.reset();
  assert.throws(() => env.run('EQ.PRICE'), /не найдены столбцы: «цена»/);
});

test('формулы фото: «;» для ru, «,» для en', () => {
  const ru = standardEnv();
  assert.strictEqual(ru.run('libPhotoFormula_(5)'), '=IF(I5="";"";IMAGE(I5))');
  assert.ok(ru.run('eqPhotoFormula_(7)').includes('REGEXEXTRACT(D7;" • (.+)$");D7'));
  const en = standardEnv({ locale: 'en_US' });
  assert.strictEqual(en.run('libPhotoFormula_(5)'), '=IF(I5="","",IMAGE(I5))');
});

test('фото со страницы: og → twitter → JSON-LD @graph, относительные ссылки', () => {
  const env = standardEnv();
  const html = '<meta property="og:image" content="/upload/a.jpg"><meta name="twitter:image" content="https://cdn/b.png">' +
    '<script type="application/ld+json">{"@graph":[{"@type":"Product","image":["//cdn2/c.jpg",{"url":"https://cdn3/d.jpg"}]}]}</script>';
  const got = env.run(`extractPhotoCandidates_(${JSON.stringify(html)}, 'https://shop.ru/cat/item.html')`);
  assert.deepStrictEqual(Array.from(got).slice(0, 4), ['https://shop.ru/upload/a.jpg', 'https://cdn/b.png', 'https://cdn2/c.jpg', 'https://cdn3/d.jpg']);
});

// ── Очистка и заполнение ──────────────────────────────
test('очистка строки не трогает «Фото» и «Количество»', () => {
  const env = standardEnv();
  env.run("clearAutoFilledCells(SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Оборудование'), 2)");
  const r = env.sheets['Оборудование'].grid[1];
  assert.strictEqual(r[2].f, '=PHOTO2');
  assert.strictEqual(r[4].v, 2);
  assert.strictEqual(r[3].v, '');
  assert.strictEqual(r[8].v, '');
});

// ── Замечание 1: импорт не затирает недозаполненную позицию ──
test('импорт: строка с типом и ценой без модели считается занятой', () => {
  const env = standardEnv();
  const lib = env.sheets['Бибилиотека оборудования'];
  lib.grid.push(['Холодильник', { v: '', f: '=IF(I4="";"";IMAGE(I4))' }, '', '600x600x850', '', '', 90000, '', '']);
  const row = env.run("firstFreeLibraryRow_(SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Бибилиотека оборудования'))");
  assert.strictEqual(row, 5);
});

test('импорт: одни формулы превью строку не занимают', () => {
  const env = standardEnv();
  const lib = env.sheets['Бибилиотека оборудования'];
  lib.grid.push(['', { v: '', f: '=IF(I4="";"";IMAGE(I4))' }, '', '', '', '', '', '', '']);
  const row = env.run("firstFreeLibraryRow_(SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Бибилиотека оборудования'))");
  assert.strictEqual(row, 4);
});

// ── Замечание 2: итог переживает повторное открытие ──
test('«Обновить итоги» → onOpen (санация): строка ИТОГО и формула суммы остаются', () => {
  const env = standardEnv();
  env.run('updateTotalsRow(); sanitizeEquipmentSheet_();');
  const eq = env.sheets['Оборудование'];
  const tot = eq.grid.findIndex(r => r[3] && r[3].v === 'ИТОГО');
  assert.ok(tot > 0, 'строка ИТОГО есть');
  assert.strictEqual(eq.grid[tot][9].f, '=SUM(J2:J2)');
});

test('санация по-прежнему чистит мусор в строке без категории', () => {
  const env = standardEnv();
  const eq = env.sheets['Оборудование'];
  eq.grid[2][6] = { v: '3,3' };
  env.run('sanitizeEquipmentSheet_()');
  assert.strictEqual(eq.grid[2][6].v, '');
  assert.strictEqual(eq.grid[2][2].f, '=PHOTO3', 'формула фото на месте');
});

// ── Замечание 3: одна вставка URL — одно задание ──
function editEvent(env, sheetName, row, col, value, installable) {
  const sheet = env.sheets[sheetName];
  sheet.getRange(row, col).setValue(value);
  const e = { source: { getActiveSheet: () => sheet }, range: sheet.getRange(row, col), value };
  if (installable) e.triggerUid = 'uid-1';
  env.ctx.__simple = !installable;
  env.ctx.__e = e;
  try { env.run('onEdit(__e)'); } catch (err) { if (!installable) { /* простой вызов может падать на правах, как в Google */ } else throw err; }
  env.ctx.__simple = false;
}

test('вставка URL: простой и устанавливаемый вызов вместе дают одно задание', () => {
  const env = standardEnv();
  env.sheets['Бибилиотека оборудования'].grid.push(['', '', '', '', '', '', '', '', '']);
  editEvent(env, 'Бибилиотека оборудования', 4, 3, 'https://shop/new', false);
  editEvent(env, 'Бибилиотека оборудования', 4, 3, 'https://shop/new', true);
  const q = JSON.parse(env.props.URL_QUEUE);
  assert.strictEqual(q.length, 1);
  assert.strictEqual(env.triggers.filter(t => t.getHandlerFunction() === 'processQueuedUrl_').length, 1);
});

test('правка «Оборудования» устанавливаемым вызовом ничего не делает (её делает простой)', () => {
  const env = standardEnv();
  const before = JSON.stringify(env.sheets['Оборудование'].grid);
  env.ctx.__e = { source: { getActiveSheet: () => env.sheets['Оборудование'] }, range: env.sheets['Оборудование'].getRange(2, 2), value: 'Кофемолки', triggerUid: 'uid-1' };
  env.run('onEdit(__e)');
  assert.strictEqual(JSON.stringify(env.sheets['Оборудование'].grid), before);
});

// ── Замечание 4: сортировка и очереди ──
test('сортировка запрещена, пока в очереди есть задания', () => {
  const env = standardEnv();
  env.props.PRICE_REFRESH_QUEUE = JSON.stringify([{ row: 2, url: 'https://shop/a', name: 'Кофемашина' }]);
  const before = JSON.stringify(env.sheets['Бибилиотека оборудования'].grid);
  env.run('sortLibraryByCategory()');
  assert.strictEqual(JSON.stringify(env.sheets['Бибилиотека оборудования'].grid), before);
  assert.ok(env.alerts.some(a => /импорт по ссылке или обновление цен/.test(a)));
});

test('цена после сдвига строк попадает в свою модель, а не в чужую', () => {
  const env = standardEnv();
  env.props.PRICE_REFRESH_QUEUE = JSON.stringify([{ row: 2, url: 'https://shop/a', name: 'Кофемашина' }]);
  env.props.PRICE_REFRESH_TOTAL = '1';
  // Сдвигаем строки в обход меню (ручная сортировка): Anfim теперь в строке 2, Sanremo в 3
  const g = env.sheets['Бибилиотека оборудования'].grid;
  [g[1], g[2]] = [g[2], g[1]];
  env.ctx.fetchPriceFromUrl_ = () => 700000;
  env.run('processPriceRefreshQueue_()');
  assert.strictEqual(g[1][2].v, 'Anfim SP2');
  assert.strictEqual(g[1][6].v, 120000, 'чужая цена не тронута');
  assert.strictEqual(g[2][6].v, 700000, 'своя цена обновлена');
});

test('импорт по URL после сдвига строк пишет в строку, где лежит ссылка', () => {
  const env = standardEnv();
  const g = env.sheets['Бибилиотека оборудования'].grid;
  g.push(['', '', 'https://shop/new', '', '', '', '', '', '']);
  env.props.URL_QUEUE = JSON.stringify([{ url: 'https://shop/new', row: 4, sheetName: 'Бибилиотека оборудования' }]);
  // ссылку сдвинули на строку 2
  g.splice(1, 0, g.pop());
  env.ctx.fetchEquipmentFromUrl_ = () => ({ name: 'Блендер', producer: 'Vitamix', dimensions: '1x1x1', kw: '1,2', water: 'нет', price: 50000, category: 'Блендеры', photo: 'https://img/v.jpg' });
  env.run('processQueuedUrl_()');
  assert.strictEqual(g[1][2].v, 'Vitamix');
  assert.strictEqual(g[1][2].link, 'https://shop/new');
  assert.strictEqual(g[1][8].v, 'https://img/v.jpg');
  assert.strictEqual(g[2][2].v, 'Sanremo D8', 'соседняя позиция не тронута');
});

test('сортировка без очередей двигает строку целиком и пересобирает превью', () => {
  const env = standardEnv();
  env.run('sortLibraryByPriceAsc()');
  const g = env.sheets['Бибилиотека оборудования'].grid;
  // сортировка мока строковая: «120000» < «656100»
  assert.strictEqual(g[1][2].v, 'Anfim SP2');
  assert.strictEqual(g[1][8].v, 'https://img/b.jpg');
  assert.strictEqual(g[1][1].f, '=IF(I2="";"";IMAGE(I2))');
  assert.strictEqual(g[2][1].f, '=IF(I3="";"";IMAGE(I3))');
});

// ── Живая приёмка 03.12: строгий список в «Подключение к воде» ──
const WATER = ['нет', 'обычная водопроводная', 'фильтрованная вода'];
function importWithWater(water) {
  const env = standardEnv();
  const g = env.sheets['Бибилиотека оборудования'].grid;
  g.push(['', '', '', '', '', { v: '', dv: WATER }, '', '', '']);
  env.ctx.fetchEquipmentFromUrl_ = () => ({ name: 'Льдогенератор', producer: 'Cooleq IC-65', dimensions: '448x400x798', kw: '0,28', water, price: 60306, category: 'Лёд', photo: 'https://img/c.jpg' });
  env.ctx.__ui = null;
  const ui = env.ctx.SpreadsheetApp.getUi();
  ui.prompt = () => ({ getSelectedButton: () => 'OK', getResponseText: () => 'https://entero.ru/item/93761' });
  env.run('importFromUrlMenu()');
  return { env, row: g[3] };
}

test('импорт: значение воды из списка записывается, остальные поля тоже', () => {
  const { env, row } = importWithWater('обычная водопроводная');
  assert.strictEqual(row[5].v, 'обычная водопроводная');
  assert.strictEqual(row[2].v, 'Cooleq IC-65');
  assert.strictEqual(row[2].link, 'https://entero.ru/item/93761');
  assert.strictEqual(row[6].v, 60306);
  assert.strictEqual(row[7].v, 'Лёд');
  assert.strictEqual(row[8].v, 'https://img/c.jpg');
  assert.ok(env.alerts.some(a => /Добавлено в строку 4/.test(a)));
});

test('импорт: «Фильтрованная  Вода» с другим регистром и пробелами — точное значение из списка', () => {
  const { row } = importWithWater('Фильтрованная  Вода');
  assert.strictEqual(row[5].v, 'фильтрованная вода');
});

test('вода: смысл фраз не угадывается — всё, кроме значения списка, пусто (ревью d1ff67e, 3e96ffe)', () => {
  const env = standardEnv();
  const g = env.sheets['Бибилиотека оборудования'].grid;
  g.push(['', '', '', '', '', { v: '', dv: WATER }, '', '', '']);
  env.ctx.__cell = env.sheets['Бибилиотека оборудования'].getRange(4, 6);
  const fit = v => { env.ctx.__v = v; return env.run('fitToValidation_(__cell, __v)'); };
  const cases = {
    'нет': 'нет', 'Нет': 'нет', ' НЕТ ': 'нет',
    'фильтрованная вода': 'фильтрованная вода', 'обычная  водопроводная': 'обычная водопроводная',
    'да': '', 'да, фильтр не нужен': '',
    'подключение к водопроводу обязательно, фильтр не требуется': '',
    'фильтрованная вода не требуется, обычная водопроводная': '',
    'нет, подключение не требуется': '', 'без подключения к водопроводу': '',
    'нет, фильтр не нужен': '', 'без фильтра': '', 'обратный осмос': '',
    'уточнить у поставщика': '',
  };
  for (const [inp, out] of Object.entries(cases)) assert.strictEqual(fit(inp), out, inp);
});

test('вода: без списка в ячейке значение пишется как есть', () => {
  const env = standardEnv();
  env.ctx.__cell = env.sheets['Бибилиотека оборудования'].getRange(2, 4);
  env.ctx.__v = 'да, фильтр не нужен';
  assert.strictEqual(env.run('fitToValidation_(__cell, __v)'), 'да, фильтр не нужен');
});

test('импорт: «да, фильтр не нужен» не превращается в «нет» — ячейка пустая, импорт проходит', () => {
  const { row, env } = importWithWater('да, фильтр не нужен');
  assert.strictEqual(row[5].v, '');
  assert.strictEqual(row[2].v, 'Cooleq IC-65');
  assert.ok(env.alerts.some(a => /Добавлено/.test(a)));
});

test('автозаполнение «Оборудования»: фраза не из списка не переносится как «нет»', () => {
  const env = standardEnv();
  const lib = env.sheets['Бибилиотека оборудования'];
  lib.grid[2][5] = { v: 'да, фильтр не нужен' };
  const eq = env.sheets['Оборудование'];
  eq.grid[2][7] = { v: '', dv: WATER };
  eq.grid[2][1] = { v: 'Кофемолки' };
  eq.getRange(3, 4).setValue('Кофемолка • Anfim SP2');
  env.ctx.__e = { source: { getActiveSheet: () => eq }, range: eq.getRange(3, 4), value: 'Кофемолка • Anfim SP2' };
  env.run('onEdit(__e)');
  assert.strictEqual(eq.grid[2][7].v, '');
  assert.strictEqual(eq.grid[2][8].v, 120000);
  assert.strictEqual(eq.grid[2][4].v, 1, 'количество не тронуто');
});

test('промпт OpenAI получает точные значения воды из списка библиотеки', () => {
  const env = standardEnv();
  env.sheets['Бибилиотека оборудования'].grid[1][5] = { v: 'нет', dv: WATER };
  assert.deepStrictEqual(Array.from(env.run('waterChoices_()')), WATER);
  const env2 = standardEnv();
  assert.deepStrictEqual(Array.from(env2.run('waterChoices_()')), []);
});

test('импорт: отложенная ошибка записи показывается как ошибка, без «Добавлено»', () => {
  const env = standardEnv();
  const lib = env.sheets['Бибилиотека оборудования'];
  lib.deferred = [];
  lib.grid.push(['', '', '', '', '', { v: '', dv: WATER }, '', '', '']);
  env.ctx.fetchEquipmentFromUrl_ = () => ({ name: 'Льдогенератор', producer: 'Cooleq IC-65', water: 'да', price: 1, category: 'Лёд' });
  env.ctx.fitToValidation_ = (cell, v) => v;  // имитируем значение, которое список отклонит
  env.ctx.SpreadsheetApp.getUi().prompt = () => ({ getSelectedButton: () => 'OK', getResponseText: () => 'https://entero.ru/item/93761' });
  env.run('importFromUrlMenu()');
  assert.ok(env.alerts.some(a => /❌ Ошибка: В ячейке нарушены правила/.test(a)), JSON.stringify(env.alerts));
  assert.ok(!env.alerts.some(a => /Добавлено/.test(a)));
});

// ── Аварийная заглушка (откат) ────────────────────────
test('аварийная заглушка: правки и открытие ничего не меняют в таблице', () => {
  const env = standardEnv();
  const ctx = env.ctx;
  const stubCtx = Object.assign({}, ctx);
  vm.createContext(stubCtx);
  vm.runInContext(STUB, stubCtx);
  const before = JSON.stringify(env.sheets['Оборудование'].grid) + JSON.stringify(env.sheets['Бибилиотека оборудования'].grid);
  stubCtx.__e = { source: { getActiveSheet: () => env.sheets['Оборудование'] }, range: env.sheets['Оборудование'].getRange(2, 2), value: 'Кофемолки' };
  vm.runInContext('onOpen(); onEdit(__e); __e.triggerUid = "x"; onEdit(__e); processQueuedUrl_(); processPriceRefreshQueue_();', stubCtx);
  const after = JSON.stringify(env.sheets['Оборудование'].grid) + JSON.stringify(env.sheets['Бибилиотека оборудования'].grid);
  assert.strictEqual(after, before);
});

// ── Запуск ────────────────────────────────────────────
let failed = 0;
for (const t of tests) {
  try { t.fn(); console.log('ok   ' + t.name); }
  catch (e) { failed++; console.log('FAIL ' + t.name + '\n     ' + (e && e.message)); }
}
console.log(`\n${tests.length - failed}/${tests.length} пройдено`);
process.exit(failed ? 1 : 0);
