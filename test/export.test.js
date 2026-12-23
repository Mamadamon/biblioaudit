"use strict";

/* Имя файла и блоки отчёта для вставки в Word. */

const { BA, P, check } = require("./harness");

const doc = P([
  "Тезис опирается на источники [1, 4, 8] и на массив [3–12].",
  "Ещё тезис со ссылкой на отсутствующий [99].",
  "Список литературы",
  ...Array.from({ length: 14 }, (_, i) => `${i + 1}. Автор ${i + 1}. Работа номер ${i + 1}. — М., 20${10 + i}. — 100 с.`)
]);

const report = BA.auditDocument(doc, { bulkThreshold: 7, scanWholeDocument: false, checkOrder: true });

// --- file name --------------------------------------------------------------
report.source = { fileName: "Статья о дорогах (2)" };
check("имя файла", BA.buildExportFileName(report), "АудитЛит Статья о дорогах (2)");

report.source = { fileName: 'Отчёт: черновик/май*2026' };
check("запрещённые символы вычищены", BA.buildExportFileName(report), "АудитЛит Отчёт черновик май 2026");

report.source = { fileName: "" };
check("пустое имя", BA.buildExportFileName(report), "АудитЛит Документ");
delete report.source;
check("source отсутствует", BA.buildExportFileName(report), "АудитЛит Документ");

// --- blocks -----------------------------------------------------------------
report.source = { fileName: "Статья о дорогах" };
const name = BA.buildExportFileName(report);
const blocks = BA.buildExportBlocks(report, name);

check("первый блок — заголовок с именем файла", [blocks[0].type, blocks[0].text], ["title", "АудитЛит Статья о дорогах"]);

const headings = blocks.filter(b => b.type === "h").map(b => b.text.slice(0, 2));
check("пять разделов", headings, ["1.", "2.", "3.", "4.", "5."]);

const tables = blocks.filter(b => b.type === "table");
check("три таблицы: сводная, годы, библиометрия", tables.length, 3);
check("таблица идёт сразу после раздела 1", blocks[blocks.findIndex(b => b.type === "h") + 1].type, "table");
check("шапка таблицы", tables[0].header, ["Показатель", "Значение"]);
check("все строки таблицы из 2 ячеек", tables[0].rows.every(r => r.length === 2), true);
check("строк в таблице", tables[0].rows.length, 12);

const asMap = Object.fromEntries(tables[0].rows);
check("записей в списке", asMap["Записей в списке литературы"], "14");
check("уникальных в тексте", asMap["Уникальных источников, упомянутых в тексте"], "12");
check("охват", asMap["Охват списка"], "79%");
check("цитируемые номера", asMap["Цитируемые номера"], "1, 3–12, 99");

check("нет пустых блоков", blocks.every(b => b.type === "table" || (b.text && b.text.trim().length)), true);
check("только известные типы", [...new Set(blocks.map(b => b.type))].sort(),
  ["h", "li", "meta", "p", "table", "title"]);

// --- formatting constants ---------------------------------------------------
check("шрифт", BA.CONFIG.exportFontName, "Times New Roman");
check("кегль", BA.CONFIG.exportFontSize, 12);
check("одинарный интервал (12pt)", BA.CONFIG.exportLineSpacing, 12);
