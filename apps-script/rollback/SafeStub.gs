/**
 * АВАРИЙНАЯ ЗАГЛУШКА для таблицы «Список оборудования».
 *
 * Когда ставить: новый Code.gs ведёт себя неправильно, а старый (527952f) вернуть нельзя —
 * он работает по номерам столбцов и после перестановки Романа стирает «Фото» и «Количество».
 *
 * Как ставить: в редакторе скрипта заменить всё содержимое Code.gs этим файлом и сохранить.
 * Таблица остаётся обычной таблицей: формулы фото, суммы и выпадающие списки работают,
 * скрипт ничего не пишет и не стирает. Меню «🔧 Оборудование» исчезает.
 * Испорченные ячейки восстанавливаются из резервной копии таблицы, снятой перед установкой.
 *
 * Обработчики с теми же именами нужны, чтобы оставшиеся триггеры (onEdit, отложенные
 * задания импорта и цен) не падали с «функция не найдена»: отложенные — снимают себя.
 */

function onOpen() {}

function onEdit(e) {}

function processQueuedUrl_() { dropOwnTriggers_('processQueuedUrl_'); }

function processPriceRefreshQueue_() { dropOwnTriggers_('processPriceRefreshQueue_'); }

function dropOwnTriggers_(handler) {
  try {
    ScriptApp.getProjectTriggers()
      .filter(function (t) { return t.getHandlerFunction() === handler; })
      .forEach(function (t) { ScriptApp.deleteTrigger(t); });
  } catch (e) { /* без прав — триггер просто отработает впустую */ }
}
