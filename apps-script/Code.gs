/**
 * Барная эргономика — автозаполнение оборудования
 *
 * УСТАНОВКА (один раз):
 * 1. Откройте таблицу → Расширения → Apps Script
 * 2. Скопируйте этот файл в Code.gs
 * 3. Создайте файл Dialog.html → скопируйте содержимое Dialog.html
 * 4. Сохраните (Ctrl+S)
 * 5. Запустите функцию setupTriggers() → разрешите права доступа
 * 6. Обновите таблицу — появится меню «🔧 Оборудование»
 */

// ──────────────────────────────────────────
// Константы
// ──────────────────────────────────────────

const EQUIPMENT_SHEET  = 'Оборудование';
const LIBRARY_SHEET    = 'Бибилиотека оборудования';
const LOG_SHEET        = 'Лог изменений';

// ──────────────────────────────────────────
// Столбцы ищутся по заголовкам, а не по номерам.
// Столбцы можно переставлять как угодно — важно не менять текст заголовков.
// Совпадение: заголовок (без регистра, лишних пробелов и переносов) равен
// одному из вариантов или начинается с него.
// ──────────────────────────────────────────

// Библиотека: индексы 0-based (позиция в строке getValues)
const LIB_HEADERS = {
  NAME:       ['тип'],                                 // Тип: «Кофемашина», «Термос»
  PRODUCER:   ['название', 'производитель'],           // Модель, в ячейке — ссылка на товар
  DIMENSIONS: ['шхгхв', 'размеры', 'ш-г-в'],
  KW:         ['квт'],
  WATER:      ['подлючение к воде', 'подключение к воде', 'вода'],
  PRICE:      ['цена'],
  CATEGORY:   ['категория'],                           // Раздел сметы: «Кофемашины», «Лёд»
  PHOTO_URL:  ['ссылка на фото'],
  PHOTO:      ['фото'],                                // Формула =IMAGE(ссылка на фото)
};
const LIB_REQUIRED = ['NAME', 'PRODUCER', 'DIMENSIONS', 'KW', 'WATER', 'PRICE', 'CATEGORY'];

// «Оборудование»: номера 1-based (для getRange)
const EQ_HEADERS = {
  NUMBER:     ['номер на плане', 'номер'],
  CATEGORY:   ['категория'],
  NAME:       ['название производителя', 'название', 'модель'],
  QTY:        ['количество'],
  DIMENSIONS: ['размеры'],
  KW:         ['квт'],
  WATER:      ['подключение к воде', 'подлючение к воде', 'вода'],
  PRICE:      ['цена'],
  TOTAL:      ['сумма'],
  PHOTO:      ['фото'],
};
const EQ_REQUIRED = ['NUMBER', 'CATEGORY', 'NAME', 'QTY', 'DIMENSIONS', 'KW', 'WATER', 'PRICE', 'TOTAL'];

// Авто-поля строки «Оборудование», которые скрипт заполняет и очищает.
// Количество и Фото (формула) не трогаем.
const EQ_AUTO_KEYS = ['DIMENSIONS', 'KW', 'WATER', 'PRICE', 'TOTAL'];
// Столбцы, которые подсвечиваются зелёным после выбора модели
const EQ_HIGHLIGHT_KEYS = ['NAME', 'QTY', 'DIMENSIONS', 'KW', 'WATER', 'PRICE'];

const LIB_CACHE_KEY = 'LIBRARY_DATA_V2';

let colsCache_ = null;  // живёт одно выполнение скрипта

function normHeader_(s) {
  return String(s || '').toLowerCase().replace(/ё/g, 'е').replace(/\s+/g, ' ').trim();
}

/** Находит строку заголовков (первая из 1–3, где есть «цена») и столбцы по вариантам */
function resolveColumns_(sheet, spec, required, oneBased) {
  const lastCol = sheet.getLastColumn();
  const top     = sheet.getRange(1, 1, Math.min(3, sheet.getMaxRows()), lastCol).getValues();
  let headerRow = 1;
  for (let r = 0; r < top.length; r++) {
    if (top[r].some(v => normHeader_(v).indexOf('цена') === 0)) { headerRow = r + 1; break; }
  }
  const headers = top[headerRow - 1].map(normHeader_);
  const map  = { HEADER_ROW: headerRow, DATA_START: headerRow + 1, LAST_COL: lastCol };
  const used = new Set();
  // Сначала точные совпадения, затем «начинается с» — чтобы «фото» не забрал «ссылка на фото»
  for (const pass of ['exact', 'prefix']) {
    for (const key of Object.keys(spec)) {
      if (map[key] !== undefined) continue;
      for (const variant of spec[key].map(normHeader_)) {
        const idx = headers.findIndex((h, i) => !used.has(i) && h &&
          (pass === 'exact' ? h === variant : h.indexOf(variant) === 0));
        if (idx !== -1) { map[key] = oneBased ? idx + 1 : idx; used.add(idx); break; }
      }
    }
  }
  const missing = required.filter(k => map[k] === undefined);
  if (missing.length) {
    const names = missing.map(k => '«' + spec[k][0] + '»').join(', ');
    throw new Error(`На листе «${sheet.getName()}» не найдены столбцы: ${names}. ` +
      'Проверьте текст заголовков в первой строке.');
  }
  return map;
}

function cols_() {
  if (colsCache_) return colsCache_;
  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  const lib = ss.getSheetByName(LIBRARY_SHEET);
  const eq  = ss.getSheetByName(EQUIPMENT_SHEET);
  colsCache_ = {
    lib: lib ? resolveColumns_(lib, LIB_HEADERS, LIB_REQUIRED, false) : {},
    eq:  eq  ? resolveColumns_(eq,  EQ_HEADERS,  EQ_REQUIRED,  true)  : {},
  };
  return colsCache_;
}

// LIB.X / EQ.X читаются как раньше, но значения берутся из заголовков
const LIB = {};
const EQ  = {};
Object.keys(LIB_HEADERS).concat(['HEADER_ROW', 'DATA_START', 'LAST_COL'])
  .forEach(k => Object.defineProperty(LIB, k, { get: () => cols_().lib[k] }));
Object.keys(EQ_HEADERS).concat(['HEADER_ROW', 'DATA_START', 'LAST_COL'])
  .forEach(k => Object.defineProperty(EQ, k, { get: () => cols_().eq[k] }));

/** Номер первой строки данных библиотеки */
function libDataStart_() { return LIB.DATA_START; }

/** Буква столбца по номеру 1-based */
function colLetter_(n) {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

/** Диапазоны отдельных ячеек строки по списку ключей EQ — для RangeList */
function eqCellsA1_(sheet, row, keys) {
  return keys.filter(k => EQ[k]).map(k => sheet.getRange(row, EQ[k]).getA1Notation());
}

// Каноничный список категорий — единый источник истины для GPT-prompt и валидаций
const KNOWN_CATEGORIES = [
  'Кофемашины', 'Кофемолки', 'Аксессуары эспрессо', 'Фильтр кофе',
  'Лёд', 'Холодильное оборудование', 'Блендеры', 'Соковыжималки',
  'Горячая вода', 'Водоподготовка', 'Спешиалти напитки', 'Посудомойка',
  'Аксессуары бара', 'Сантехника', 'Касса', 'Кухонное оборудование',
];

const MAX_EQ_ROWS = 200;  // макс. число строк оборудования

// ──────────────────────────────────────────
// Меню
// ──────────────────────────────────────────

function onOpen() {
  try {
    sanitizeEquipmentSheet_(); // чистим строки с пустой категорией но непустыми авто-полями
    resetGreenHighlights_();   // сбрасываем зелёный фон с прошлой сессии
  } catch(initErr) { /* не блокируем открытие таблицы */ }
  try {
    SpreadsheetApp.getUi()
      .createMenu('🔧 Оборудование')
      .addItem('➕ Добавить из библиотеки', 'showAddEquipmentDialog')
      .addSeparator()
      .addItem('🔄 Обновить выпадающие списки', 'refreshDropdowns')
      .addItem('🔢 Обновить итоги', 'updateTotalsRow')
      .addItem('🗑 Очистить строку', 'clearSelectedRow')
      .addItem('🧹 Санировать таблицу', 'sanitizeEquipmentSheet_')
      .addSeparator()
      .addItem('🔒 Защитить библиотеку', 'protectLibrary')
      .addItem('🔑 Настроить OpenAI ключ', 'setOpenAIKey')
      .addItem('🔗 Импортировать из URL', 'importFromUrlMenu')
      .addItem('💰 Обновить цены из URL', 'refreshPricesFromUrls')
      .addItem('🖼 Подтянуть фото по ссылкам', 'fillMissingPhotos')
      .addSeparator()
      .addSubMenu(
        SpreadsheetApp.getUi().createMenu('📊 Сортировка библиотеки')
          .addItem('По категории (А→Я)', 'sortLibraryByCategory')
          .addItem('По названию (А→Я)', 'sortLibraryByName')
          .addItem('По цене (↑ дешевле)', 'sortLibraryByPriceAsc')
          .addItem('По цене (↓ дороже)', 'sortLibraryByPriceDesc')
          .addItem('По подключению к воде', 'sortLibraryByWater')
          .addItem('По потреблению кВт (↑)', 'sortLibraryByKw')
      )
      .addItem('❓ Справка', 'showHelp')
      .addToUi();
  } catch(e) {
    // getUi() недоступен вне UI-контекста (time-based trigger) — пропускаем меню
  }
}

// ──────────────────────────────────────────
// Автозаполнение при редактировании (onEdit)
// ──────────────────────────────────────────

/**
 * onEdit вызывается двумя путями: простым триггером (всегда, без прав на UrlFetch и триггеры)
 * и устанавливаемым (если запускали «Установить триггер»; у события есть triggerUid).
 * Чтобы одна правка не обрабатывалась дважды, работа поделена:
 *  - простой вызов — «Оборудование» и сброс кэша библиотеки;
 *  - устанавливаемый — только постановка URL из библиотеки в очередь импорта.
 */
function onEdit(e) {
  const sheet = e.source.getActiveSheet();
  const installable = !!(e && e.triggerUid);

  // ── Библиотека: сброс кэша (простой вызов) и импорт URL (устанавливаемый) ──
  if (sheet.getName() === LIBRARY_SHEET) {
    if (installable) handleLibraryUrlInput_(sheet, e);
    else CacheService.getScriptCache().remove(LIB_CACHE_KEY);
    return;
  }

  if (installable) return;  // «Оборудование» обрабатывает простой вызов
  if (sheet.getName() !== EQUIPMENT_SHEET) return;

  const col = e.range.getColumn();
  const row = e.range.getRow();
  if (row < 2) return;

  // ── B изменён: выбрана категория ──
  if (col === EQ.CATEGORY) {
    // Сбрасываем C и авто-поля
    sheet.getRange(row, EQ.NAME).clearContent().clearDataValidations();
    clearAutoFilledCells(sheet, row);
    const cat = e.value;
    if (cat && cat.trim()) setModelDropdown_(sheet, row, cat.trim());
    return;
  }

  // ── C изменён: выбрана модель → автозаполнение ──
  if (col !== EQ.NAME) return;

  const selectedName = e.value;
  if (!selectedName || selectedName.trim() === '') {
    clearAutoFilledCells(sheet, row);
    return;
  }

  const libData = getLibraryData_();
  const match   = findByName_(libData, selectedName);
  if (!match) return;

  // Извлекаем чистое название модели (убираем префикс «Название • »)
  const sepIdx_    = selectedName.indexOf(' • ');
  const cleanName_ = sepIdx_ !== -1 ? selectedName.slice(sepIdx_ + 3).trim() : selectedName;

  // #11: предупреждение о дубликате
  const dupRow = findDuplicate_(sheet, row, cleanName_);
  if (dupRow) {
    SpreadsheetApp.getUi().alert(`⚠️ «${cleanName_}» уже есть в строке ${dupRow}`);
  }

  fillRow_(sheet, row, match);

  // Переносим гиперссылку из библиотеки в ячейку C — только если её там ещё нет.
  // Проверка обрывает каскад: 1-й вызов onEdit → ссылки нет → устанавливаем → onEdit снова.
  // 2-й вызов onEdit → ссылка уже есть → пропускаем → цикл остановлен.
  const existingRt_ = sheet.getRange(row, EQ.NAME).getRichTextValue();
  if (!existingRt_ || !existingRt_.getLinkUrl()) {
    const libRt_ = getLibraryRichText_(selectedName);
    if (libRt_ && libRt_.getLinkUrl()) {
      const linked_ = SpreadsheetApp.newRichTextValue()
        .setText(selectedName)
        .setLinkUrl(libRt_.getLinkUrl())
        .build();
      sheet.getRange(row, EQ.NAME).setRichTextValue(linked_);
    }
  }

  // Восстанавливаем dropdown с полным списком категории —
  // выбранное значение есть в списке, поэтому ошибки нет, стрелка остаётся.
  // setDataValidation меняет только метаданные ячейки, не значение → не триггерит onEdit.
  const cat_ = String(sheet.getRange(row, EQ.CATEGORY).getValue() || '').trim();
  if (cat_) setModelDropdown_(sheet, row, cat_);

  flashGreen_(sheet, row);
  logChange_(cleanName_, row);  // #9
}

// ──────────────────────────────────────────
// Импорт оборудования из URL (вставка в столбец B библиотеки)
// ──────────────────────────────────────────

/**
 * Срабатывает при вставке значения в столбец B библиотеки.
 * Если значение — URL, ставит его в очередь и создаёт отложенный триггер (1 сек).
 * Сам UrlFetchApp вызывать нельзя из onEdit — нет прав.
 */
function handleLibraryUrlInput_(sheet, e) {
  const col = e.range.getColumn();
  const row = e.range.getRow();
  // Любая ручная правка библиотеки — сбрасываем кэш, чтобы списки сразу видели изменения
  CacheService.getScriptCache().remove(LIB_CACHE_KEY);
  if (col !== LIB.PRODUCER + 1) return;   // URL вставляют в столбец «Название»
  if (row < libDataStart_()) return;

  const val = String(e.value || '').trim();
  if (!/^https?:\/\//i.test(val)) return;

  // Добавляем задание в очередь (поддерживает вставку нескольких URL подряд)
  const props_  = PropertiesService.getScriptProperties();
  const rawQ    = props_.getProperty('URL_QUEUE');
  const queue_  = rawQ ? JSON.parse(rawQ) : [];
  queue_.push({ url: val, row: row, sheetName: sheet.getName() });
  props_.setProperty('URL_QUEUE', JSON.stringify(queue_));

  // Создаём триггер только если его ещё нет — избегаем дублей
  const alreadyScheduled = ScriptApp.getProjectTriggers()
    .some(t => t.getHandlerFunction() === 'processQueuedUrl_');
  if (!alreadyScheduled) {
    ScriptApp.newTrigger('processQueuedUrl_')
      .timeBased()
      .after(2000)
      .create();
  }

  SpreadsheetApp.getActiveSpreadsheet()
    .toast('⏳ URL получен, запускаю распознавание…', 'Импорт URL', 30);
}

/**
 * Запускается отложенным триггером — имеет полные права, может вызывать UrlFetchApp.
 * Читает задание из очереди, загружает страницу, заполняет строку библиотеки.
 */
function processQueuedUrl_() {
  // Удаляем себя
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'processQueuedUrl_')
    .forEach(t => ScriptApp.deleteTrigger(t));

  const props__ = PropertiesService.getScriptProperties();
  const rawQ__  = props__.getProperty('URL_QUEUE');
  if (!rawQ__) return;

  let queue__;
  try { queue__ = JSON.parse(rawQ__); } catch(e) { props__.deleteProperty('URL_QUEUE'); return; }
  if (!queue__.length) { props__.deleteProperty('URL_QUEUE'); return; }

  // Извлекаем первую задачу
  const task = queue__.shift();

  if (queue__.length > 0) {
    // Остались ещё URL — сохраняем и планируем следующий триггер
    props__.setProperty('URL_QUEUE', JSON.stringify(queue__));
    ScriptApp.newTrigger('processQueuedUrl_').timeBased().after(2000).create();
  } else {
    props__.deleteProperty('URL_QUEUE');
  }

  const { url, sheetName } = task;
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return;

  // Строку могли сдвинуть (сортировка, вставка строк) — ищем ячейку, где лежит этот URL
  const row = findLibraryRow_(sheet, task.row, r => String(r.value).trim() === url);
  if (!row) {
    ss.toast('⚠️ Ссылка уже не на своём месте — импорт пропущен. Вставьте её ещё раз.', 'Импорт URL', 10);
    return;
  }

  ss.toast('⏳ Загружаю страницу и распознаю оборудование…', 'Импорт URL', 60);

  try {
    const data = fetchEquipmentFromUrl_(url);
    if (!data || !data.producer) {
      ss.toast('❌ Не удалось распознать оборудование на странице', 'Ошибка', 8);
      return;
    }

    // Пока шла загрузка, строки могли сдвинуть — ищем ещё раз и пишем под блокировкой
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    let target;
    try {
      target = findLibraryRow_(sheet, row, r => String(r.value).trim() === url);
      if (target) writeLibraryRow_(sheet, target, data, url);
    } finally { lock.releaseLock(); }
    if (!target) {
      ss.toast('⚠️ Ссылка уже не на своём месте — импорт пропущен. Вставьте её ещё раз.', 'Импорт URL', 10);
      return;
    }

    ss.toast(`✅ Добавлено: ${data.name} — ${data.producer}` +
      (data.photo ? ' (с фото)' : ' (фото не найдено)'), 'Готово', 6);
  } catch (err) {
    ss.toast('❌ ' + err.message, 'Ошибка импорта', 10);
    logChange_('❌ Ошибка импорта URL: ' + url + ' — ' + err.message, 0);
  }
}

/** Загружает страницу и через OpenAI извлекает характеристики оборудования */
function fetchEquipmentFromUrl_(url) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('OPENAI_API_KEY');
  if (!apiKey) throw new Error('API ключ не настроен — запустите меню «🔑 Настроить OpenAI ключ»');

  // 1. Загружаем страницу
  let pageText = '';
  let photoCandidates = [];
  try {
    const resp = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      followRedirects: true,
      headers: {
        'Accept-Encoding': 'gzip',
        'User-Agent': 'Mozilla/5.0 (iPhone; CPU iPhone OS 17_0 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.0 Mobile/15E148 Safari/604.1',
        'Accept': 'text/html,application/xhtml+xml',
        'Accept-Language': 'ru-RU,ru;q=0.9',
      },
    });
    const code = resp.getResponseCode();
    if (code !== 200) throw new Error(`HTTP ${code} при загрузке страницы`);
    const html = resp.getContentText('UTF-8');
    // Фото товара ищем в разметке до того, как вырежем теги
    photoCandidates = extractPhotoCandidates_(html, url);
    pageText = html
      .replace(/<script[\s\S]*?<\/script>/gi, ' ')
      .replace(/<style[\s\S]*?<\/style>/gi, ' ')
      .replace(/<[^>]+>/g, ' ')
      .replace(/&nbsp;/g, ' ')
      .replace(/\s+/g, ' ')
      .slice(0, 10000);
    if (pageText.trim().length < 50) throw new Error('Страница пустая или заблокирована');
  } catch (e) {
    if (e.message.indexOf('HTTP') === 0 || e.message.indexOf('Страница') === 0) throw e;
    throw new Error('Не удалось загрузить страницу: ' + e.message);
  }

  // 2. GPT-4o-mini: извлекаем структурированные данные
  const prompt =
    'Ты эксперт по барному оборудованию. Извлеки из текста страницы данные об оборудовании ' +
    'и верни ONLY JSON без markdown:\n' +
    '{\n' +
    '  "name": "общее название на русском (например: Кофемашина)",\n' +
    '  "producer": "Бренд и ПОЛНОЕ название модели без слова ‘Кофемашина’/юридического типа. ' +
    'Сохраняй все цифры, версии, опции полностью — не обрезай. ' +
    'Например: Sanremo D8 PRO 2 высокие группы, подсветка групп+Cold Touch",\n' +
    '  "dimensions": "габариты самого прибора без упаковки строго в порядке: Ширина x Глубина x Высота в мм (например: 560x580x430). Если на сайте порядок другой — переставь правильно. Если несколько вариантов — бери рабочие (меньшие) размеры. Или пусто",\n' +
    '  "kw": число_кВт_или_пустая_строка,\n' +
    (waterChoices_().length
      ? '  "water": "строго одно значение из списка, дословно: ' + waterChoices_().join(' | ') +
        '. Если по странице нельзя понять — пустая строка",\n'
      : '  "water": "да / нет / опционально или пусто",\n') +
    '  "price": число_в_рублях_или_пустая_строка,\n' +
    '  "category": "одна из: ' + KNOWN_CATEGORIES.join(' | ') + '"\n' +
    '}\n\nТекст страницы:\n' + pageText;

  let apiResp;
  try {
    apiResp = UrlFetchApp.fetch('https://api.openai.com/v1/chat/completions', {
      method:      'post',
      contentType: 'application/json',
      headers:     { 'Authorization': 'Bearer ' + apiKey },
      payload:     JSON.stringify({
        model:       'gpt-4o-mini',
        messages:    [{ role: 'user', content: prompt }],
        temperature: 0,
        max_tokens:  400,
      }),
      muteHttpExceptions: true,
    });
  } catch (e) {
    throw new Error('Нет доступа к OpenAI API: ' + e.message);
  }

  const json = JSON.parse(apiResp.getContentText());
  if (json.error) throw new Error('OpenAI: ' + json.error.message);

  const raw   = json.choices[0].message.content.trim();
  const clean = raw.replace(/^```json\s*/i, '').replace(/```\s*$/, '').trim();

  let result;
  try {
    result = JSON.parse(clean);
  } catch (e) {
    throw new Error('GPT вернул некорректный JSON: ' + clean.slice(0, 200));
  }
  // 3. Фото: первая ссылка из разметки, которая реально отдаёт картинку
  result.photo = pickWorkingPhoto_(photoCandidates);
  return result;
}

// ──────────────────────────────────────────
// Фото товара
// ──────────────────────────────────────────

/**
 * Достаёт из HTML страницы товара ссылки на главное фото, в порядке надёжности:
 * og:image → twitter:image → image из JSON-LD Product → link rel=image_src → itemprop=image.
 * Относительные ссылки приводятся к абсолютным.
 */
function extractPhotoCandidates_(html, pageUrl) {
  const out  = [];
  const add  = u => {
    if (!u) return;
    u = String(u).trim().replace(/&amp;/g, '&');
    if (!u || /^data:/i.test(u)) return;
    const abs = absoluteUrl_(u, pageUrl);
    if (abs && out.indexOf(abs) === -1) out.push(abs);
  };
  const metaContent = (attr, name) => {
    const re1 = new RegExp('<meta[^>]+' + attr + '=["\']' + name + '["\'][^>]*content=["\']([^"\']+)["\']', 'gi');
    const re2 = new RegExp('<meta[^>]+content=["\']([^"\']+)["\'][^>]*' + attr + '=["\']' + name + '["\']', 'gi');
    let m;
    while ((m = re1.exec(html))) add(m[1]);
    while ((m = re2.exec(html))) add(m[1]);
  };
  metaContent('property', 'og:image:secure_url');
  metaContent('property', 'og:image');
  metaContent('name', 'og:image');
  metaContent('name', 'twitter:image');
  metaContent('property', 'twitter:image');

  // JSON-LD: {"@type":"Product","image": "..." | ["..."] | {"url":"..."}}
  const ldRe = /<script[^>]+type=["']application\/ld\+json["'][^>]*>([\s\S]*?)<\/script>/gi;
  let ld;
  while ((ld = ldRe.exec(html))) {
    try {
      const walk = node => {
        if (!node || typeof node !== 'object') return;
        if (Array.isArray(node)) { node.forEach(walk); return; }
        const type = [].concat(node['@type'] || []).join(',');
        if (/Product/i.test(type) && node.image) {
          [].concat(node.image).forEach(img => add(typeof img === 'string' ? img : (img && (img.url || img.contentUrl))));
        }
        if (node['@graph']) walk(node['@graph']);
      };
      walk(JSON.parse(ld[1].trim()));
    } catch (e) { /* битый JSON-LD — пропускаем */ }
  }

  let m;
  const linkRe = /<link[^>]+rel=["']image_src["'][^>]*href=["']([^"']+)["']/gi;
  while ((m = linkRe.exec(html))) add(m[1]);
  const itemRe = /<(?:img|meta|link)[^>]+itemprop=["']image["'][^>]*(?:src|content|href)=["']([^"']+)["']/gi;
  while ((m = itemRe.exec(html))) add(m[1]);

  // Логотипы и заглушки — в конец списка
  const bad = /logo|placeholder|no[-_]?image|noimage|sprite|favicon|icon/i;
  return out.filter(u => !bad.test(u)).concat(out.filter(u => bad.test(u))).slice(0, 6);
}

function absoluteUrl_(u, base) {
  if (/^https?:\/\//i.test(u)) return u;
  const origin = (String(base).match(/^(https?:\/\/[^\/?#]+)/i) || [])[1];
  if (!origin) return '';
  if (u.indexOf('//') === 0) return origin.split(':')[0] + ':' + u;
  if (u.charAt(0) === '/') return origin + u;
  const dir = String(base).replace(/[?#].*$/, '').replace(/[^\/]*$/, '');
  return dir + u;
}

/**
 * Проверяет кандидатов: ответ 200, тип image/*, размер не меньше 5 КБ
 * (меньше — обычно иконка или заглушка). Возвращает первую рабочую ссылку или ''.
 */
function pickWorkingPhoto_(candidates) {
  for (const u of candidates || []) {
    try {
      const r = UrlFetchApp.fetch(u, {
        muteHttpExceptions: true, followRedirects: true,
        headers: { 'User-Agent': 'Mozilla/5.0 (compatible; GoogleDocs; apps-spreadsheets)' },
      });
      if (r.getResponseCode() !== 200) continue;
      const type = String(r.getHeaders()['Content-Type'] || r.getHeaders()['content-type'] || '');
      if (!/^image\//i.test(type) || /svg/i.test(type)) continue;
      if (r.getContent().length < 5000) continue;
      return u;
    } catch (e) { /* следующий кандидат */ }
  }
  return '';
}

/**
 * Разделитель аргументов формул зависит от локали таблицы:
 * там, где дробная часть пишется через запятую (ru и др.), аргументы делятся «;».
 * setFormula принимает формулу в синтаксисе локали — иначе #ERROR!.
 */
let formulaSep_ = null;
function fsep_() {
  if (formulaSep_) return formulaSep_;
  let sep = ';';
  try {
    const loc = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetLocale().replace('_', '-');
    sep = (1.5).toLocaleString(loc).indexOf(',') !== -1 ? ';' : ',';
  } catch (e) { /* по умолчанию «;» — таблица русская */ }
  formulaSep_ = sep;
  return sep;
}
/** Подставляет разделитель локали вместо «§» в шаблоне формулы */
function withSep_(tpl) { return tpl.replace(/§/g, fsep_()); }

/** Формула превью в библиотеке: =IMAGE(<ссылка на фото>) */
function libPhotoFormula_(row) {
  const urlCol = colLetter_(LIB.PHOTO_URL + 1);
  return withSep_(`=IF(${urlCol}${row}=""§""§IMAGE(${urlCol}${row}))`);
}

/**
 * Формула фото в «Оборудование»: ищет модель из столбца «Название» в библиотеке
 * и показывает её фото. Работает и для «Тип • Модель», и для просто «Модель».
 */
function eqPhotoFormula_(row) {
  const lib  = `'${LIBRARY_SHEET}'`;
  const nm   = colLetter_(EQ.NAME) + row;
  const prod = colLetter_(LIB.PRODUCER + 1);
  const url  = colLetter_(LIB.PHOTO_URL + 1);
  const s    = LIB.DATA_START;
  const key  = `TRIM(IFERROR(REGEXEXTRACT(${nm}§" • (.+)$")§${nm}))`;
  return withSep_(`=IF(${nm}=""§""§LET(u§IFNA(XLOOKUP(${key}§ARRAYFORMULA(TRIM(${lib}!$${prod}$${s}:$${prod}$2000))§` +
         `${lib}!$${url}$${s}:$${url}$2000)§"")§IF(u=""§""§IMAGE(u))))`);
}

/** Ставит формулу фото в строку «Оборудование», если столбец есть и ячейка пустая */
function ensureEqPhotoFormula_(sheet, row) {
  if (!EQ.PHOTO || LIB.PHOTO_URL === undefined) return;
  const cell = sheet.getRange(row, EQ.PHOTO);
  if (!cell.getFormula()) cell.setFormula(eqPhotoFormula_(row));
}

/**
 * Записывает распознанную позицию в строку библиотеки — каждое поле в свой столбец
 * по заголовку, ссылку на товар — в «Название», фото — в «Ссылка на фото».
 */
/** Значения выпадающего списка ячейки или null, если списка нет */
function validationList_(range) {
  const rule = range.getDataValidation();
  if (!rule) return null;
  const C = SpreadsheetApp.DataValidationCriteria;
  const type = rule.getCriteriaType();
  let list;
  if (type === C.VALUE_IN_LIST) list = rule.getCriteriaValues()[0];
  else if (type === C.VALUE_IN_RANGE) list = [].concat.apply([], rule.getCriteriaValues()[0].getValues());
  else return null;
  return { rule, values: list.map(x => String(x)).filter(x => x.trim()) };
}

/** Сравнение без регистра, лишних пробелов и разницы ё/е */
function normChoice_(s) {
  return String(s).toLowerCase().replace(/ё/g, 'е').replace(/\s+/g, ' ').trim();
}

/**
 * Подгоняет значение под выпадающий список ячейки, если он есть.
 * Без этого строгая проверка данных (например, «Подключение к воде») отклоняет запись,
 * а ошибка всплывает только при сбросе изменений — уже после сообщения «Добавлено».
 * Принимается только точное совпадение со значением списка (без учёта регистра и ё/е).
 * Смысл фраз не угадывается: «да, фильтр не нужен» могло бы превратиться в противоположное.
 * Нет совпадения: строгий список → пусто, нестрогий → значение как есть.
 * Чтобы OpenAI отвечал значением из списка, список передаётся ему в промпте (waterChoices_).
 */
function fitToValidation_(range, value) {
  if (value === undefined || value === null || String(value).trim() === '') return '';
  const dv = validationList_(range);
  if (!dv) return value;
  const v = normChoice_(value);
  const exact = dv.values.find(x => normChoice_(x) === v);
  if (exact) return exact;
  return dv.rule.getAllowInvalid() ? value : '';
}

/** Допустимые значения «Подключение к воде» из выпадающего списка библиотеки, или [] */
function waterChoices_() {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LIBRARY_SHEET);
    if (!sheet || LIB.WATER === undefined) return [];
    const dv = validationList_(sheet.getRange(libDataStart_(), LIB.WATER + 1));
    return dv ? dv.values : [];
  } catch (e) { return []; }
}

function writeLibraryRow_(sheet, row, data, pageUrl) {
  const set = (key, value) => {
    if (LIB[key] === undefined) return;
    const cell = sheet.getRange(row, LIB[key] + 1);
    cell.setValue(fitToValidation_(cell, value));
  };
  set('NAME',       data.name       || '');
  set('DIMENSIONS', data.dimensions || '');
  set('KW',         data.kw         || '');
  set('WATER',      data.water      || '');
  set('PRICE',      data.price      || '');
  set('CATEGORY',   data.category   || '');

  const richText = SpreadsheetApp.newRichTextValue()
    .setText(data.producer)
    .setLinkUrl(pageUrl)
    .build();
  sheet.getRange(row, LIB.PRODUCER + 1).setRichTextValue(richText);

  if (LIB.PHOTO_URL !== undefined && data.photo) {
    sheet.getRange(row, LIB.PHOTO_URL + 1).setValue(data.photo);
  }
  if (LIB.PHOTO !== undefined && LIB.PHOTO_URL !== undefined) {
    sheet.getRange(row, LIB.PHOTO + 1).setFormula(libPhotoFormula_(row));
  }
  // Сбрасываем изменения здесь: ошибка записи должна попасть в catch вызывающего,
  // а не всплыть после сообщения об успехе
  SpreadsheetApp.flush();
  CacheService.getScriptCache().remove(LIB_CACHE_KEY);
}

/**
 * Меню «🖼 Подтянуть фото по ссылкам»: для позиций библиотеки без фото открывает
 * страницу товара (ссылка в «Название») и берёт главное фото. Без OpenAI.
 * За один запуск — до ~5 минут; если позиций много, меню запускают ещё раз.
 */
function fillMissingPhotos() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(LIBRARY_SHEET);
  const ui    = SpreadsheetApp.getUi();
  if (!sheet) { ui.alert('Вкладка библиотеки не найдена'); return; }
  if (LIB.PHOTO_URL === undefined) {
    ui.alert('В библиотеке нет столбца «Ссылка на фото» — добавьте его в первой строке.');
    return;
  }
  const start   = libDataStart_();
  const lastRow = sheet.getLastRow();
  if (lastRow < start) { ui.alert('Библиотека пуста'); return; }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(3000)) { ui.alert('⏳ Библиотеку сейчас меняет другая операция. Попробуйте через минуту.'); return; }
  try {
    fillMissingPhotosLocked_(sheet, start, lastRow, ui);
  } finally { lock.releaseLock(); }
}

function fillMissingPhotosLocked_(sheet, start, lastRow, ui) {
  const n      = lastRow - start + 1;
  const prodRt = sheet.getRange(start, LIB.PRODUCER + 1, n, 1).getRichTextValues();
  const photos = sheet.getRange(start, LIB.PHOTO_URL + 1, n, 1).getValues();

  const t0 = Date.now();
  let found = 0, failed = 0, left = 0;
  for (let i = 0; i < n; i++) {
    if (String(photos[i][0] || '').trim()) continue;
    const rt  = prodRt[i][0];
    const url = rt && rt.getLinkUrl();
    if (!url || !/^https?:\/\//i.test(url)) continue;
    if (Date.now() - t0 > 5 * 60 * 1000) { left++; continue; }
    const row = start + i;
    try {
      const resp = UrlFetchApp.fetch(url, {
        muteHttpExceptions: true, followRedirects: true,
        headers: {
          'User-Agent': 'Mozilla/5.0 (iPhone; CPU iPhone OS 17_0 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.0 Mobile/15E148 Safari/604.1',
          'Accept-Language': 'ru-RU,ru;q=0.9',
        },
      });
      const photo = resp.getResponseCode() === 200
        ? pickWorkingPhoto_(extractPhotoCandidates_(resp.getContentText('UTF-8'), url)) : '';
      // Проверяем, что в строке всё ещё та же позиция (на случай ручной правки во время загрузки)
      const stillHere = findLibraryRow_(sheet, row, r => r.link === url) === row;
      if (photo && stillHere) {
        sheet.getRange(row, LIB.PHOTO_URL + 1).setValue(photo);
        if (LIB.PHOTO !== undefined) sheet.getRange(row, LIB.PHOTO + 1).setFormula(libPhotoFormula_(row));
        found++;
      } else {
        failed++;
      }
    } catch (e) { failed++; }
  }
  CacheService.getScriptCache().remove(LIB_CACHE_KEY);
  ui.alert(`🖼 Фото: найдено ${found}, не найдено ${failed}` +
    (left ? `\nНе успел обработать ${left} — запустите меню ещё раз.` : '') +
    '\n\nПозиции без ссылки на товар пропущены: фото для них вставьте в «Ссылка на фото» вручную.');
}

/**
 * Импорт из URL через меню — резервный способ если onEdit не срабатывает.
 * Спрашивает URL, затем спрашивает строку, заполняет библиотеку.
 */
function importFromUrlMenu() {
  const ui = SpreadsheetApp.getUi();

  const urlResult = ui.prompt(
    '🔗 Импорт оборудования по URL',
    'Вставьте ссылку на страницу товара:',
    ui.ButtonSet.OK_CANCEL
  );
  if (urlResult.getSelectedButton() !== ui.Button.OK) return;
  const url = urlResult.getResponseText().trim();
  if (!/^https?:\/\//i.test(url)) {
    ui.alert('❌ Это не ссылка. Должна начинаться с http:// или https://');
    return;
  }

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(LIBRARY_SHEET);
  if (!sheet) { ui.alert('❌ Вкладка библиотеки не найдена'); return; }

  // Первая строка после последней заполненной позиции (по столбцу «Название»)
  const insertAt = firstFreeLibraryRow_(sheet);

  ss.toast('⏳ Загружаю страницу и распознаю оборудование…', 'Импорт URL', 60);

  try {
    const data = fetchEquipmentFromUrl_(url);
    if (!data || !data.producer) {
      ui.alert('❌ Не удалось распознать оборудование на странице');
      return;
    }

    writeLibraryRow_(sheet, insertAt, data, url);

    ui.alert(`✅ Добавлено в строку ${insertAt}:\n${data.name} — ${data.producer}\nКатегория: ${data.category}\n` +
      (data.photo ? 'Фото: найдено' : 'Фото: не найдено — вставьте ссылку в «Ссылка на фото» вручную'));
  } catch (err) {
    ui.alert('❌ Ошибка: ' + err.message);
  }
}

/**
 * Первая свободная строка библиотеки: после последней строки, где заполнена хоть одна ячейка.
 * Столбец превью «Фото» не считается — в нём формула. Так импорт не перезапишет
 * недозаполненную позицию (тип и цена есть, модели ещё нет).
 */
function firstFreeLibraryRow_(sheet) {
  const start = libDataStart_();
  const last  = sheet.getLastRow();
  if (last < start) return start;
  const vals = sheet.getRange(start, 1, last - start + 1, sheet.getLastColumn()).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    const busy = vals[i].some((v, j) => j !== LIB.PHOTO && String(v === null ? '' : v).trim() !== '');
    if (busy) return start + i + 1;
  }
  return start;
}

/**
 * Находит строку библиотеки, где ячейка «Название» отвечает признаку.
 * Сначала проверяет запомненную строку, иначе ищет по всему столбцу.
 * Признак получает { value, link }. Совпадений нет или больше одного — null.
 */
function findLibraryRow_(sheet, hintRow, pred) {
  const start = libDataStart_();
  const last  = sheet.getLastRow();
  if (last < start) return null;
  const col   = LIB.PRODUCER + 1;
  const cell  = r => {
    const rng = sheet.getRange(r, col);
    const rt  = rng.getRichTextValue();
    return { value: rng.getValue(), link: rt ? rt.getLinkUrl() : null };
  };
  if (hintRow >= start && hintRow <= last && pred(cell(hintRow))) return hintRow;
  const n    = last - start + 1;
  const vals = sheet.getRange(start, col, n, 1).getValues();
  const rts  = sheet.getRange(start, col, n, 1).getRichTextValues();
  const hits = [];
  for (let i = 0; i < n; i++) {
    const rt = rts[i][0];
    if (pred({ value: vals[i][0], link: rt ? rt.getLinkUrl() : null })) hits.push(start + i);
  }
  return hits.length === 1 ? hits[0] : null;
}

/** Есть ли незавершённые фоновые задания, которые помнят номера строк библиотеки */
function libraryQueuesBusy_() {
  const props = PropertiesService.getScriptProperties();
  const busy = key => {
    const raw = props.getProperty(key);
    if (!raw) return false;
    try { return JSON.parse(raw).length > 0; } catch (e) { return false; }
  };
  return busy('URL_QUEUE') || busy('PRICE_REFRESH_QUEUE');
}

/** Сохраняет OpenAI API ключ в Script Properties */
function setOpenAIKey() {
  const ui     = SpreadsheetApp.getUi();
  const result = ui.prompt(
    '🔑 OpenAI API ключ',
    'Вставьте ваш ключ (начинается с sk-):',
    ui.ButtonSet.OK_CANCEL
  );
  if (result.getSelectedButton() !== ui.Button.OK) return;
  const key = result.getResponseText().trim();
  if (!key.startsWith('sk-')) {
    ui.alert('❌ Неверный формат — ключ должен начинаться с sk-');
    return;
  }
  PropertiesService.getScriptProperties().setProperty('OPENAI_API_KEY', key);
  ui.alert('✅ Ключ сохранён!\n\nТеперь вставьте любую ссылку на оборудование в столбец B библиотеки.');
}

// ──────────────────────────────────────────
// Работа с библиотекой
// ──────────────────────────────────────────

/** Возвращает все строки данных библиотеки (начиная с libDataStart_()) */
function getLibraryData_() {
  // #5: кэшируем на 10 минут — избегаем лишних запросов к Sheets
  // Кэш привязан к расположению столбцов: переставили столбцы — кэш не подходит
  const sig    = JSON.stringify(cols_().lib);
  const cache  = CacheService.getScriptCache();
  const cached = cache.get(LIB_CACHE_KEY);
  if (cached) {
    try {
      const c = JSON.parse(cached);
      if (c && c.sig === sig) return c.data;
    } catch(e) {}
  }
  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  const lib = ss.getSheetByName(LIBRARY_SHEET);
  if (!lib) return [];
  const lastRow = lib.getLastRow();
  if (lastRow < libDataStart_()) return [];
  const data = lib
    .getRange(libDataStart_(), 1, lastRow - libDataStart_() + 1, lib.getLastColumn())
    .getValues();
  try { cache.put(LIB_CACHE_KEY, JSON.stringify({ sig: sig, data: data }), 600); } catch(e) {}
  return data;
}

/**
 * Ищет строку в библиотеке по имени производителя и возвращает RichTextValue ячейки B.
 * Используется для переноса гиперссылки в столбец C «Оборудование».
 */
function getLibraryRichText_(producerName) {
  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  const lib = ss.getSheetByName(LIBRARY_SHEET);
  if (!lib) return null;
  const lastRow = lib.getLastRow();
  if (lastRow < libDataStart_()) return null;
  const norm   = s => String(s).trim().toLowerCase().replace(/\s+/g, ' ');
  // Поддержка составной строки «Название • Производитель»
  const sepIdx = producerName.indexOf(' • ');
  const searchName = sepIdx !== -1 ? producerName.slice(sepIdx + 3).trim() : producerName;
  const target = norm(searchName);
  const values = lib.getRange(libDataStart_(), LIB.PRODUCER + 1, lastRow - libDataStart_() + 1, 1).getValues();
  for (let i = 0; i < values.length; i++) {
    if (norm(values[i][0]) === target) {
      return lib.getRange(libDataStart_() + i, LIB.PRODUCER + 1).getRichTextValue();
    }
  }
  return null;
}

/** Поиск строки по модели/производителю (столбец B библиотеки), с fallback на название */
function findByName_(libData, name) {
  const norm   = s => String(s).trim().toLowerCase().replace(/\s+/g, ' ');
  const target = norm(name);

  // Если строка в формате «Название • Производитель» — извлекаем часть после « • »
  const sepIdx = target.indexOf(' • ');
  const producerTarget = sepIdx !== -1 ? target.slice(sepIdx + 3).trim() : target;

  // Точное совпадение по столбцу B (Производитель / модель)
  for (const row of libData) {
    if (norm(row[LIB.PRODUCER]) === producerTarget) return row;
  }
  // Частичное по столбцу B
  for (const row of libData) {
    const n = norm(row[LIB.PRODUCER]);
    if (n && (n.includes(producerTarget) || producerTarget.includes(n))) return row;
  }
  // Fallback: точное по столбцу A (Название)
  for (const row of libData) {
    if (norm(row[LIB.NAME]) === target) return row;
  }
  return null;
}

/**
 * Устанавливает зависимый дропдаун в C(row) — список моделей выбранной категории.
 * Вызывается из onEdit при изменении B.
 */
function setModelDropdown_(sheet, row, category) {
  const libData = getLibraryData_();
  const models  = [];
  for (const r of libData) {
    const cat      = String(r[LIB.CATEGORY] || '').trim();
    const name     = String(r[LIB.NAME]     || '').trim();
    const producer = String(r[LIB.PRODUCER] || '').trim();
    if (cat === category && producer) {
      // Показываем «Название • Производитель/Модель» для наглядности
      const label = name ? `${name} • ${producer}` : producer;
      models.push(label);
    }
  }
  if (models.length === 0) return;
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(models, true)
    .setAllowInvalid(true)
    .setHelpText('Выберите модель из библиотеки')
    .build();
  sheet.getRange(row, EQ.NAME).setDataValidation(rule);
}

/** Очищает строку цены "р.110 000" → число 110000 (или оставляет как есть) */
function parsePrice_(raw) {
  if (!raw) return '';
  const s = String(raw)
    .replace(/р\.\s*/i, '')   // убираем "р."
    .replace(/\u00a0/g, '')   // убираем неразрывные пробелы
    .replace(/\s/g, '')       // убираем обычные пробелы
    .replace(',', '.');       // запятая → точка
  const n = parseFloat(s);
  return isNaN(n) ? raw : n;  // если число — отдаём число, иначе оригинал
}

/** Заполняет авто-поля строки в «Оборудование» */
function fillRow_(sheet, row, libRow) {
  const kw = String(libRow[LIB.KW] || '').trim();

  // Каждое поле — в свой столбец по заголовку (столбцы могут стоять в любом порядке)
  sheet.getRange(row, EQ.DIMENSIONS).setValue(libRow[LIB.DIMENSIONS] || '');
  // кВт — текстом, как в библиотеке: у столбца может стоять формат даты, и «3,3» превращалось в 3 марта
  sheet.getRange(row, EQ.KW).setNumberFormat('@').setValue(kw);
  const waterCell = sheet.getRange(row, EQ.WATER);
  waterCell.setValue(fitToValidation_(waterCell, libRow[LIB.WATER]));
  sheet.getRange(row, EQ.PRICE).setValue(parsePrice_(libRow[LIB.PRICE]));

  // #6: автоформула суммы = Количество × Цена, если ячейка пустая
  const totalCell = sheet.getRange(row, EQ.TOTAL);
  if (!totalCell.getFormula() && !totalCell.getValue()) {
    totalCell.setFormula(`=${colLetter_(EQ.QTY)}${row}*${colLetter_(EQ.PRICE)}${row}`);
  }

  // Фото подтягивается формулой по модели — ставим её, если в строке её нет
  ensureEqPhotoFormula_(sheet, row);
}

/** Очищает авто-заполненные поля C и E..I при сбросе строки. D (количество) не трогаем. */
function clearAutoFilledCells(sheet, row) {
  // Модель и авто-поля; Количество и формулу Фото не трогаем
  sheet.getRangeList(eqCellsA1_(sheet, row, ['NAME'].concat(EQ_AUTO_KEYS))).clearContent();
  sheet.getRangeList(eqCellsA1_(sheet, row, EQ_HIGHLIGHT_KEYS)).setBackground(null);
}

/** Подсветка зелёным — визуальная обратная связь. Сбрасывается при следующем onOpen. */
function flashGreen_(sheet, row) {
  sheet.getRangeList(eqCellsA1_(sheet, row, EQ_HIGHLIGHT_KEYS)).setBackground('#c8e6c9');
  // #1: запоминаем строку — сбросим фон при следующем открытии таблицы
  const props    = PropertiesService.getScriptProperties();
  const existing = props.getProperty('GREEN_ROWS') || '';
  const set      = new Set(existing ? existing.split(',') : []);
  set.add(sheet.getName() + ':' + row);
  props.setProperty('GREEN_ROWS', Array.from(set).join(','));
}

/** Очищает строки где B (категория) пустая, но C/E-I содержат остаточные данные.
 * Вызывается при каждом открытии таблицы (onOpen). */
function sanitizeEquipmentSheet_() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(EQUIPMENT_SHEET);
  if (!sheet) return;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  // Читаем всю ширину листа за один запрос
  const vals = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  const residueKeys = ['NAME', 'QTY'].concat(EQ_AUTO_KEYS);  // Фото (формула) не считаем

  const rowsToClear = [];
  for (let i = 0; i < vals.length; i++) {
    const cat = String(vals[i][EQ.CATEGORY - 1] || '').trim();
    if (cat) continue;                             // категория есть — строка ок
    if (String(vals[i][EQ.NAME - 1] || '').trim() === 'ИТОГО') continue;  // строка итога — не мусор
    const hasResidue = residueKeys.some(k => EQ[k] && String(vals[i][EQ[k] - 1] || '').trim() !== '');
    if (hasResidue) rowsToClear.push(i + 2);
  }

  if (rowsToClear.length === 0) return;

  for (const row of rowsToClear) clearAutoFilledCells(sheet, row);
}

/** Сбрасывает зелёный фон со всех запомненных строк (#1) — batch по листу */
function resetGreenHighlights_() {
  const props  = PropertiesService.getScriptProperties();
  const stored = props.getProperty('GREEN_ROWS');
  if (!stored) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  // Группируем строки по имени листа → один setBackground на диапазон
  const bySheet = {};
  for (const key of stored.split(',')) {
    if (!key) continue;
    const [sheetName, rowStr] = key.split(':');
    const r = parseInt(rowStr);
    if (isNaN(r)) continue;
    if (!bySheet[sheetName]) bySheet[sheetName] = [];
    bySheet[sheetName].push(r);
  }
  for (const [sheetName, rows] of Object.entries(bySheet)) {
    const s = ss.getSheetByName(sheetName);
    if (!s) continue;
    // Сбрасываем все строки одним batch-запросом через RangeList
    const a1 = [];
    rows.forEach(r => eqCellsA1_(s, r, EQ_HIGHLIGHT_KEYS).forEach(x => a1.push(x)));
    if (a1.length) s.getRangeList(a1).setBackground(null);
  }
  props.deleteProperty('GREEN_ROWS');
}

// ──────────────────────────────────────────
// Диалог выбора по категориям (Sidebar)
// ──────────────────────────────────────────

/** Открывает боковую панель «Добавить из библиотеки» */
function showAddEquipmentDialog() {
  const html = HtmlService.createHtmlOutputFromFile('Dialog')
    .setTitle('Добавить оборудование')
    .setWidth(400);
  SpreadsheetApp.getUi().showSidebar(html);
}

/** Возвращает уникальные категории для диалога */
function getCategories() {
  const libData = getLibraryData_();
  const cats    = new Set();
  for (const row of libData) {
    const cat = String(row[LIB.CATEGORY] || '').trim();
    if (cat) cats.add(cat);
  }
  const sorted = Array.from(cats).sort();
  sorted.unshift('— Все —');
  return sorted;
}

/** Возвращает оборудование (с деталями) по категории */
function getEquipmentByCategory(category) {
  const libData = getLibraryData_();
  const result  = [];
  for (const row of libData) {
    const name = String(row[LIB.NAME] || '').trim();
    const cat  = String(row[LIB.CATEGORY] || '').trim();
    if (!name) continue;
    if (category !== '— Все —' && cat !== category) continue;

    const kw = String(row[LIB.KW] || '').trim();

    result.push({
      name:       name,
      producer:   String(row[LIB.PRODUCER]   || '').trim(),
      dimensions: String(row[LIB.DIMENSIONS] || '').trim(),
      kw:         kw,
      water:      String(row[LIB.WATER]      || '').trim(),
      price:      parsePrice_(row[LIB.PRICE]),  // #10: число вместо строки
      category:   cat,
      photo:      LIB.PHOTO_URL !== undefined ? String(row[LIB.PHOTO_URL] || '').trim() : '',
    });
  }
  return result;
}

/** Возвращает строки «Оборудование» для выбора в диалоге: заполненные + первая пустая (#5) */
function getEquipmentRows() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(EQUIPMENT_SHEET);
  const last  = Math.max(sheet.getLastRow(), 25);
  const values = sheet.getRange(2, 1, last - 1, sheet.getLastColumn()).getValues();
  const rows = [];
  let firstEmptyAdded = false;
  for (let i = 0; i < values.length; i++) {
    const num  = String(values[i][EQ.NUMBER - 1] || '').trim();
    const name = String(values[i][EQ.NAME - 1]   || '').trim();  // модель
    if (name && name !== 'ИТОГО') {
      // Заполненная строка — всегда показываем
      rows.push({ row: i + 2, num: num || '—', name: name });
    } else if (!name && !firstEmptyAdded) {
      // Первая пустая строка — показываем одну (#5)
      rows.push({ row: i + 2, num: num || '—', name: '' });
      firstEmptyAdded = true;
    }
  }
  return rows;
}

/** Записывает оборудование в строку (вызывается из диалога) */
function addEquipmentToRow(rowNumber, equipmentName) {
  if (rowNumber < 2 || rowNumber > MAX_EQ_ROWS) {
    return { success: false, error: `Неверный номер строки (макс. ${MAX_EQ_ROWS})` };
  }
  const libData = getLibraryData_();
  const match   = findByName_(libData, equipmentName);
  if (!match) {
    return { success: false, error: 'Оборудование не найдено в библиотеке' };
  }

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(EQUIPMENT_SHEET);

  const eqName = match[LIB.PRODUCER] || match[LIB.NAME];
  sheet.getRange(rowNumber, EQ.CATEGORY).setValue(match[LIB.CATEGORY] || '');
  sheet.getRange(rowNumber, EQ.NAME).setValue(eqName);

  // Переносим гиперссылку из библиотеки (столбец B) в столбец C «Оборудование»
  const rt = getLibraryRichText_(eqName);
  if (rt && rt.getLinkUrl()) {
    const linked = SpreadsheetApp.newRichTextValue()
      .setText(eqName)
      .setLinkUrl(rt.getLinkUrl())
      .build();
    sheet.getRange(rowNumber, EQ.NAME).setRichTextValue(linked);
  }

  fillRow_(sheet, rowNumber, match);
  flashGreen_(sheet, rowNumber);
  logChange_(match[LIB.PRODUCER] || match[LIB.NAME], rowNumber);  // #9

  return { success: true, row: rowNumber, name: match[LIB.NAME] };
}

// ──────────────────────────────────────────
// Обновление выпадающих списков
// ──────────────────────────────────────────

function refreshDropdowns() {
  const libData = getLibraryData_();
  const cats    = new Set();

  for (const row of libData) {
    const cat = String(row[LIB.CATEGORY] || '').trim();
    if (cat) cats.add(cat);
  }

  if (cats.size === 0) {
    SpreadsheetApp.getUi().alert('Библиотека пуста — список не обновлён');
    return;
  }

  const catList = Array.from(cats).sort();  // #3: алфавитный порядок
  CacheService.getScriptCache().remove(LIB_CACHE_KEY);  // #5: сброс кэша

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(EQUIPMENT_SHEET);

  // Диапазон: до lastRow + 10 запасных строк, минимум 50
  const lastEqRow = Math.max(sheet.getLastRow() + 10, 50);

  // B — список категорий
  const catRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(catList, true)
    .setAllowInvalid(true)
    .setHelpText('Выберите категорию оборудования')
    .build();
  sheet.getRange(2, EQ.CATEGORY, lastEqRow - 1, 1).setDataValidation(catRule);

  // C — очищаем старые валидации (будут проставляться динамически onEdit)
  sheet.getRange(2, EQ.NAME, lastEqRow - 1, 1).clearDataValidations();

  // Восстанавливаем выпадающий список C для строк, где уже выбрана категория в B
  const existingLastRow = sheet.getLastRow();
  if (existingLastRow >= 2) {
    const catValues = sheet.getRange(2, EQ.CATEGORY, existingLastRow - 1, 1).getValues();
    for (let i = 0; i < catValues.length; i++) {
      const cat = String(catValues[i][0] || '').trim();
      if (cat) {
        setModelDropdown_(sheet, i + 2, cat);
      }
    }
  }

  SpreadsheetApp.getUi().alert(`✅ Обновлено: ${catList.length} категорий в столбце B (строки 2–${lastEqRow})\nВыпадающие списки в столбце C восстановлены для уже заполненных строк`);
}

// ──────────────────────────────────────────
// Очистка строки
// ──────────────────────────────────────────

function clearSelectedRow() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  if (sheet.getName() !== EQUIPMENT_SHEET) {
    SpreadsheetApp.getUi().alert('Перейдите на вкладку «Оборудование»');
    return;
  }
  const row = sheet.getActiveRange().getRow();
  if (row < 2) return;

  // Очищаем B (категория), C (модель + валидация), E-I (авто) — не трогаем A и D
  sheet.getRange(row, EQ.CATEGORY).clearContent();
  sheet.getRange(row, EQ.NAME).clearContent().clearDataValidations();
  clearAutoFilledCells(sheet, row);
}

// ──────────────────────────────────────────
// Установка триггеров (запустить один раз)
// ──────────────────────────────────────────

function setupTriggers() {
  // Удаляем дублирующиеся onEdit-триггеры
  for (const t of ScriptApp.getProjectTriggers()) {
    if (t.getHandlerFunction() === 'onEdit') ScriptApp.deleteTrigger(t);
  }
  // Создаём installable-триггер (надёжнее simple trigger)
  ScriptApp.newTrigger('onEdit')
    .forSpreadsheet(SpreadsheetApp.getActive())
    .onEdit()
    .create();
  SpreadsheetApp.getUi().alert(
    '✅ Триггер установлен!\n\nТеперь при выборе категории в столбце B ' +
    'появится список моделей в столбце C, а характеристики заполнятся автоматически.'
  );
}

// ──────────────────────────────────────────
// Валидация дубликатов (#11)
// ──────────────────────────────────────────

/** Возвращает номер строки где уже выбрано это оборудование, или null */
function findDuplicate_(sheet, currentRow, name) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  const values = sheet.getRange(2, EQ.NAME, lastRow - 1, 1).getValues();
  // Убираем префикс «Тип • » при сравнении — корректно работает и со старыми строками
  const stripPrefix = s => { const sep = s.indexOf(' • '); return sep !== -1 ? s.slice(sep + 3).trim() : s; };
  const norm = s => stripPrefix(String(s).trim().toLowerCase());
  const normName = norm(name);
  for (let i = 0; i < values.length; i++) {
    const r = i + 2;
    if (r === currentRow) continue;
    if (norm(values[i][0]) === normName) return r;
  }
  return null;
}

// ──────────────────────────────────────────
// Лог изменений (#9)
// ──────────────────────────────────────────

/** Записывает событие в вкладку «Лог изменений» */
function logChange_(equipmentName, rowNumber) {
  try {
    const ss  = SpreadsheetApp.getActiveSpreadsheet();
    let   log = ss.getSheetByName(LOG_SHEET);
    if (!log) {
      log = ss.insertSheet(LOG_SHEET);
      log.getRange(1, 1, 1, 4)
         .setValues([['Дата', 'Пользователь', 'Строка', 'Оборудование']])
         .setFontWeight('bold');
      log.setFrozenRows(1);
    }
    const user = Session.getActiveUser().getEmail() || '—';
    log.appendRow([new Date(), user, rowNumber, equipmentName]);
  } catch(e) { /* не блокируем основной поток */ }
}

// ──────────────────────────────────────────
// Итоги (#7)
// ──────────────────────────────────────────

/** Добавляет/обновляет строку ИТОГО с суммой столбца I */
function updateTotalsRow() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(EQUIPMENT_SHEET);
  if (!sheet) return;

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  // Находим последнюю непустую строку в B
  const bVals = sheet.getRange(2, EQ.NAME, lastRow - 1, 1).getValues();
  let dataEnd = 1;
  for (let i = 0; i < bVals.length; i++) {
    if (String(bVals[i][0]).trim() && String(bVals[i][0]).trim() !== 'ИТОГО') {
      dataEnd = i + 2;
    }
  }
  if (dataEnd < 2) return;

  const totRow = dataEnd + 1;
  // Очищаем все существующие строки ИТОГО во всём листе
  const allB = sheet.getRange(2, EQ.NAME, lastRow - 1, 1).getValues();
  for (let i = 0; i < allB.length; i++) {
    if (String(allB[i][0]).trim() === 'ИТОГО') {
      sheet.getRangeList([sheet.getRange(i + 2, EQ.NAME).getA1Notation(),
                          sheet.getRange(i + 2, EQ.TOTAL).getA1Notation()]).clearContent();
    }
  }

  sheet.getRange(totRow, EQ.NAME).setValue('ИТОГО').setFontWeight('bold');
  sheet.getRange(totRow, EQ.TOTAL)
       .setFormula(`=SUM(${colLetter_(EQ.TOTAL)}2:${colLetter_(EQ.TOTAL)}${dataEnd})`)
       .setFontWeight('bold');

  SpreadsheetApp.getUi().alert(`✅ Итого обновлено (строки 2–${dataEnd})`);
}

// ──────────────────────────────────────────
// Защита библиотеки (#8)
// ──────────────────────────────────────────

/** Включает защиту вкладки «Библиотека оборудования» (режим предупреждения) */
function protectLibrary() {
  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  const lib = ss.getSheetByName(LIBRARY_SHEET);
  if (!lib) {
    SpreadsheetApp.getUi().alert('Вкладка библиотеки не найдена');
    return;
  }
  // Снимаем старые защиты
  lib.getProtections(SpreadsheetApp.ProtectionType.SHEET)
     .forEach(p => p.remove());
  lib.protect()
     .setDescription('Библиотека оборудования — не редактировать вручную')
     .setWarningOnly(true);
  SpreadsheetApp.getUi().alert(
    '🔒 Библиотека защищена!\n\n' +
    'При попытке редактировать появится предупреждение.\n' +
    'Для снятия: Данные → Защищённые листы и диапазоны.'
  );
}

// ──────────────────────────────────────────
// Обновление цен из URL
// ──────────────────────────────────────────

/**
 * Запускает обновление цен для всех позиций библиотеки с сохранёнными URL.
 * Ссылки берутся из гиперссылок в столбце B (Производитель / модель).
 */
function refreshPricesFromUrls() {
  const ui    = SpreadsheetApp.getUi();
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(LIBRARY_SHEET);
  if (!sheet) { ui.alert('Вкладка библиотеки не найдена'); return; }

  const lastRow = sheet.getLastRow();
  if (lastRow < libDataStart_()) { ui.alert('Библиотека пуста'); return; }

  // Собираем строки с гиперссылками в столбце B
  const queue = [];
  for (let row = libDataStart_(); row <= lastRow; row++) {
    const rt = sheet.getRange(row, LIB.PRODUCER + 1).getRichTextValue();
    if (rt) {
      const url = rt.getLinkUrl();
      if (url && /^https?:\/\//i.test(url)) {
        const name = String(sheet.getRange(row, LIB.NAME + 1).getValue() || '').trim();
        queue.push({ row, url, name });
      }
    }
  }

  if (queue.length === 0) {
    ui.alert('❌ В библиотеке нет позиций с сохранёнными ссылками.\n\nСсылки сохраняются автоматически при импорте через URL.');
    return;
  }

  const confirm = ui.alert(
    '💰 Обновление цен',
    `Найдено позиций со ссылками: ${queue.length}\n\nЗапустить обновление цен? Это может занять несколько минут.`,
    ui.ButtonSet.OK_CANCEL
  );
  if (confirm !== ui.Button.OK) return;

  // Сохраняем очередь в ScriptProperties
  const props = PropertiesService.getScriptProperties();
  props.setProperty('PRICE_REFRESH_QUEUE', JSON.stringify(queue));
  props.setProperty('PRICE_REFRESH_TOTAL', String(queue.length));
  props.setProperty('PRICE_REFRESH_DONE',  '0');
  props.setProperty('PRICE_REFRESH_UPDATED', '0');

  // Создаём триггер если ещё нет
  const already = ScriptApp.getProjectTriggers()
    .some(t => t.getHandlerFunction() === 'processPriceRefreshQueue_');
  if (!already) {
    ScriptApp.newTrigger('processPriceRefreshQueue_').timeBased().after(1000).create();
  }

  ss.toast(`⏳ Запускаю обновление цен для ${queue.length} позиций…`, 'Обновление цен', 15);
}

/** Обрабатывает одну позицию из очереди обновления цен (запускается триггером) */
function processPriceRefreshQueue_() {
  // Удаляем себя
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'processPriceRefreshQueue_')
    .forEach(t => ScriptApp.deleteTrigger(t));

  const props = PropertiesService.getScriptProperties();
  const rawQ  = props.getProperty('PRICE_REFRESH_QUEUE');
  if (!rawQ) return;

  let queue;
  try { queue = JSON.parse(rawQ); } catch(e) { props.deleteProperty('PRICE_REFRESH_QUEUE'); return; }
  if (!queue.length) { props.deleteProperty('PRICE_REFRESH_QUEUE'); return; }

  const task    = queue.shift();
  const total   = parseInt(props.getProperty('PRICE_REFRESH_TOTAL')   || '0');
  const done    = parseInt(props.getProperty('PRICE_REFRESH_DONE')    || '0') + 1;
  const updated = parseInt(props.getProperty('PRICE_REFRESH_UPDATED') || '0');

  if (queue.length > 0) {
    props.setProperty('PRICE_REFRESH_QUEUE', JSON.stringify(queue));
    props.setProperty('PRICE_REFRESH_DONE', String(done));
    ScriptApp.newTrigger('processPriceRefreshQueue_').timeBased().after(2000).create();
  } else {
    // Очередь закончилась — чистим после обработки последнего элемента
    props.deleteProperty('PRICE_REFRESH_QUEUE');
  }

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(LIBRARY_SHEET);
  if (!sheet) return;

  ss.toast(`⏳ [${done}/${total}] Проверяю цену: ${task.name || '…'}`, 'Обновление цен', 30);

  let updatedCount = updated;
  try {
    const newPrice = fetchPriceFromUrl_(task.url);
    if (newPrice !== null) {
      // Строки могли сдвинуть сортировкой — пишем только в позицию с той же ссылкой
      const lock = LockService.getScriptLock();
      lock.waitLock(30000);
      let row, oldRaw;
      try {
        row = findLibraryRow_(sheet, task.row, r => r.link === task.url);
        if (row) {
          oldRaw = sheet.getRange(row, LIB.PRICE + 1).getValue();
          sheet.getRange(row, LIB.PRICE + 1).setValue(newPrice);
        }
      } finally { lock.releaseLock(); }
      if (!row) throw new Error('позиция с этой ссылкой не найдена — цена не записана');
      task.row = row;
      const oldPrice = parseFloat(String(oldRaw).replace(/[\s\u00a0]/g, '').replace(',', '.')) || 0;
      CacheService.getScriptCache().remove(LIB_CACHE_KEY);

      // Логируем если цена изменилась
      if (oldPrice && Math.abs(newPrice - oldPrice) > 0.01) {
        logChange_(`💰 Цена обновлена: ${task.name} — ${oldPrice.toLocaleString('ru-RU')} → ${newPrice.toLocaleString('ru-RU')} ₽`, task.row);
        updatedCount++;
        props.setProperty('PRICE_REFRESH_UPDATED', String(updatedCount));
      }
    }
  } catch(err) {
    // Ошибка на одной позиции — не останавливаем всю очередь
    logChange_(`⚠️ Не удалось обновить цену: ${task.name} — ${err.message}`, task.row);
  }

  // Финальный тост при завершении очереди
  if (queue.length === 0) {
    const finalUpdated = parseInt(props.getProperty('PRICE_REFRESH_UPDATED') || '0');
    props.deleteProperty('PRICE_REFRESH_TOTAL');
    props.deleteProperty('PRICE_REFRESH_DONE');
    props.deleteProperty('PRICE_REFRESH_UPDATED');
    ss.toast(
      finalUpdated > 0
        ? `✅ Готово: проверено ${total}, обновлено ${finalUpdated} цен`
        : `✅ Готово: проверено ${total}, цены актуальны`,
      'Обновление цен', 8
    );
  }
}

/**
 * Загружает страницу и через GPT-4o-mini извлекает только текущую цену.
 * Лёгкий запрос (max_tokens: 20) — дешевле полного парсинга.
 */
function fetchPriceFromUrl_(url) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('OPENAI_API_KEY');
  if (!apiKey) throw new Error('API ключ не настроен');

  // Загружаем страницу
  let pageText = '';
  try {
    const resp = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      followRedirects: true,
      headers: {
        'Accept-Encoding': 'gzip',
        'User-Agent': 'Mozilla/5.0 (iPhone; CPU iPhone OS 17_0 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.0 Mobile/15E148 Safari/604.1',
        'Accept': 'text/html,application/xhtml+xml',
        'Accept-Language': 'ru-RU,ru;q=0.9',
      },
    });
    if (resp.getResponseCode() !== 200) return null;
    const html = resp.getContentText('UTF-8');
    pageText = html
      .replace(/<script[\s\S]*?<\/script>/gi, ' ')
      .replace(/<style[\s\S]*?<\/style>/gi, ' ')
      .replace(/<[^>]+>/g, ' ')
      .replace(/&nbsp;/g, ' ')
      .replace(/\s+/g, ' ')
      .slice(0, 6000);  // меньше чем при полном парсинге — экономим токены
    if (pageText.trim().length < 50) return null;
  } catch(e) { return null; }

  // GPT: только цена
  const prompt =
    'Найди текущую цену товара на странице. ' +
    'Верни ТОЛЬКО число в рублях без пробелов, знаков и слов. Например: 125000\n' +
    'Если цена не найдена или товар недоступен — верни null.\n\n' +
    'Текст страницы:\n' + pageText;

  let apiResp;
  try {
    apiResp = UrlFetchApp.fetch('https://api.openai.com/v1/chat/completions', {
      method: 'post', contentType: 'application/json',
      headers: { 'Authorization': 'Bearer ' + apiKey },
      payload: JSON.stringify({
        model:       'gpt-4o-mini',
        messages:    [{ role: 'user', content: prompt }],
        temperature: 0,
        max_tokens:  20,
      }),
      muteHttpExceptions: true,
    });
  } catch(e) { throw new Error('OpenAI недоступен: ' + e.message); }

  const json = JSON.parse(apiResp.getContentText());
  if (json.error) throw new Error('OpenAI: ' + json.error.message);

  const raw = json.choices[0].message.content.trim();
  if (raw === 'null' || raw === '') return null;
  const n = parseFloat(raw.replace(/[\s\u00a0]/g, '').replace(',', '.'));
  return isNaN(n) ? null : n;
}

// ──────────────────────────────────────────
// Сортировка библиотеки
// ──────────────────────────────────────────

/**
 * Сортирует библиотеку оборудования по указанному столбцу.
 * @param {number} col       - 1-based номер столбца для сортировки
 * @param {boolean} ascending - направление сортировки
 * @param {string} label     - человекочитаемое название для сообщения
 */
function sortLibrary_(col, ascending, label) {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(LIBRARY_SHEET);
  if (!sheet) {
    SpreadsheetApp.getUi().alert('Вкладка библиотеки не найдена');
    return;
  }
  const lastRow = sheet.getLastRow();
  if (lastRow < libDataStart_()) {
    SpreadsheetApp.getUi().alert('Библиотека пуста');
    return;
  }
  // Фоновые импорт и обновление цен помнят номера строк — во время них не сортируем
  if (libraryQueuesBusy_()) {
    SpreadsheetApp.getUi().alert('⏳ Сейчас идёт импорт по ссылке или обновление цен.\n' +
      'Отсортируйте библиотеку, когда появится сообщение «Готово».');
    return;
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(3000)) {
    SpreadsheetApp.getUi().alert('⏳ Библиотеку сейчас меняет другая операция. Попробуйте через минуту.');
    return;
  }
  try {
    // Сортируем только строки с данными, не трогая заголовок
    // Сортируем всю ширину строки, чтобы фото и ссылки ехали вместе с моделью
    const start = libDataStart_();
    const n     = lastRow - start + 1;
    sheet
      .getRange(start, 1, n, sheet.getLastColumn())
      .sort({ column: col, ascending: ascending });

    // Формулы превью ссылаются на свою строку — пересобираем после сортировки
    if (LIB.PHOTO !== undefined && LIB.PHOTO_URL !== undefined) {
      const f = [];
      for (let r = start; r <= lastRow; r++) f.push([libPhotoFormula_(r)]);
      sheet.getRange(start, LIB.PHOTO + 1, n, 1).setFormulas(f);
    }
  } finally { lock.releaseLock(); }

  // Сбрасываем кэш — данные изменились
  CacheService.getScriptCache().remove(LIB_CACHE_KEY);

  SpreadsheetApp.getActiveSpreadsheet()
    .toast(`✅ Библиотека отсортирована: ${label}`, 'Сортировка', 4);
}

function sortLibraryByCategory()  { sortLibrary_(LIB.CATEGORY  + 1, true,  'по категории А→Я'); }
function sortLibraryByName()      { sortLibrary_(LIB.NAME      + 1, true,  'по названию А→Я'); }
function sortLibraryByPriceAsc()  { sortLibrary_(LIB.PRICE     + 1, true,  'по цене ↑ дешевле'); }
function sortLibraryByPriceDesc() { sortLibrary_(LIB.PRICE     + 1, false, 'по цене ↓ дороже'); }
function sortLibraryByWater()     { sortLibrary_(LIB.WATER     + 1, true,  'по подключению к воде'); }
function sortLibraryByKw()        { sortLibrary_(LIB.KW        + 1, true,  'по потреблению кВт ↑'); }

// ──────────────────────────────────────────
// Справка
// ──────────────────────────────────────────

function showHelp() {
  SpreadsheetApp.getUi().alert(
    '🔧 Барная эргономика — справка\n\n' +

    '─── ДОБАВЛЕНИЕ ОБОРУДОВАНИЯ ───\n\n' +

    '1. Вручную через таблицу:\n' +
    '   • В «Категория» выберите раздел →\n' +
    '   • В «Название» появится список моделей →\n' +
    '   • Выберите модель — размеры, кВт, вода, цена\n' +
    '     и фото заполнятся сами\n\n' +

    '2. Через боковую панель:\n' +
    '   • Меню → «➕ Добавить из библиотеки»\n' +
    '   • Выберите категорию, модель, строку → «Добавить»\n\n' +

    '3. Импорт по URL (автоматически через GPT):\n' +
    '   • Вставьте ссылку на товар в «Название» библиотеки\n' +
    '   • Или: Меню → «🔗 Импортировать из URL»\n' +
    '   • Характеристики, цена и фото заполнятся сами\n\n' +

    '─── ОБСЛУЖИВАНИЕ ───\n\n' +

    '🔄 Обновить выпадающие списки\n' +
    '   После добавления новых позиций в Библиотеку\n\n' +

    '💰 Обновить цены из URL\n' +
    '   Перезагружает страницы всех позиций с ссылками\n' +
    '   и обновляет изменившиеся цены. Изменения\n' +
    '   фиксируются в «Лог изменений»\n\n' +

    '🖼 Подтянуть фото по ссылкам\n' +
    '   Для позиций библиотеки без фото открывает\n' +
    '   страницу товара и берёт главное фото\n\n' +

    '🔢 Обновить итоги\n' +
    '   Добавляет/пересчитывает строку ИТОГО (столбец «Сумма»)\n\n' +

    '🗑 Очистить строку\n' +
    '   Удаляет данные выделенной строки (номер и количество не трогает)\n\n' +

    '🧹 Санировать таблицу\n' +
    '   Убирает «мусорные» данные в строках без категории\n\n' +

    '📊 Сортировка библиотеки\n' +
    '   По категории, названию, цене, воде, кВт\n\n' +

    '─── НАСТРОЙКА ───\n\n' +

    '🔑 Настроить OpenAI ключ — необходим для импорта\n' +
    '   по URL и обновления цен (ключ начинается с sk-)\n\n' +

    '🔒 Защитить библиотеку — включает предупреждение\n' +
    '   при попытке редактировать библиотеку вручную\n\n' +

    '─── СТРУКТУРА ТАБЛИЦЫ ───\n\n' +
    'Столбцы скрипт находит по заголовкам в первой строке,\n' +
    'поэтому их можно переставлять. Не меняйте текст заголовков:\n' +
    'Оборудование — Номер на плане, Категория, Фото, Название,\n' +
    'Количество, Размеры, кВт, Подключение к воде, Цена, Сумма.\n' +
    'Библиотека — Тип, Название, ШхГхВ, кВт, Подлючение к воде,\n' +
    'Цена, Категория, Ссылка на фото, Фото.'
  );
}
