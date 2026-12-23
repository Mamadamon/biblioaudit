"use strict";

/* Годы издания, язык записей, DOI, пометки Scopus и Web of Science. */

const { BA, P, check } = require("./harness");

const Y = new Date().getFullYear();

// ============================================================================
// Извлечение года
// ============================================================================
check("ГОСТ: год в конце", BA.extractYear("Иванов И. И. Методология. — М.: Наука, 2020. — 320 с.", Y), 2020);
check("англ. журнальная запись", BA.extractYear("Smith J. Title. Journal. 2021;15(3):45-60.", Y), 2021);
check("закон в редакции: берём позднейшую", BA.extractYear("Закон РТ (в редакции от 30.07.2007г.№312, от 28.12.2013г.№1050)", Y), 2013);
check("ГОСТ в номере стандарта", BA.extractYear("ГОСТ 7.32-2017. Отчёт о НИР.", Y), 2017);
check("год отсутствует", BA.extractYear("Иванов И. И. Без года. — М.: Наука.", Y), null);
check("будущее за горизонтом отбрасывается", BA.extractYear("Прогноз до 2095 года. — М., 2019.", Y), 2019);
check("номер 1050 не год", BA.extractYear("Приказ №1050 от 12.05.2018", Y), 2018);
check("DOI с годом в суффиксе", BA.extractYear("Smith J. Title. doi:10.1016/j.jclepro.2022.131234", Y), 2022);

// ============================================================================
// Язык записи
// ============================================================================
check("русская запись", BA.entryLanguage("Иванов И. И. Методология научного исследования. — М.: Наука, 2020."), "ru");
check("английская запись", BA.entryLanguage("Smith J. Improving road pavement durability. Journal of Roads, 2021."), "en");
check("русская запись с DOI остаётся русской",
  BA.entryLanguage("Иванов И. И. Методология исследования. — М.: Наука, 2020. doi:10.1234/abcdef.2020.1"), "ru");
check("таджикская запись",
  BA.entryLanguage("Қонуни Ҷумҳурии Тоҷикистон дар бораи нақлиёт. — Душанбе, 2007."), "tj");

// ============================================================================
// Полный профиль
// ============================================================================
const entries = [
  { number: 1, description: "Иванов И. И. Методология. — М.: Наука, " + Y + ". — 320 с." },
  { number: 2, description: "Петров П. П. Цифровизация. — СПб.: Питер, " + (Y - 2) + "." },
  { number: 3, description: "Smith J. Road durability. J. Roads, " + (Y - 1) + ". doi:10.1016/j.jr.2024.101234" },
  { number: 4, description: "Brown A. Weighing systems. Transport Research, " + (Y - 7) + ". https://doi.org/10.1234/tr.5678" },
  { number: 5, description: "Сидоров С. С. Анализ данных. — М.: ДМК, " + (Y - 12) + "." },
  { number: 6, description: "Old K. Ancient work. Some Journal, " + (Y - 30) + "." },
  { number: 7, description: "Кузнецов К. К. Без года издания. — М.: МИФИ." },
  { number: 8, description: "Lee H. Indexed paper. Journal (Scopus, Web of Science), " + (Y - 3) + ". doi:10.9999/x.1" }
];
const bib = BA.analyseBibliometrics(entries.map(e => Object.assign({}, e)), Y);

check("всего записей", bib.total, 8);
check("год определён", bib.datedCount, 7);
check("год не определён", bib.undatedCount, 1);
check("диапазон лет", [bib.oldest, bib.newest], [Y - 30, Y]);
check("за последние 5 лет", bib.recent5, 4);          // Y, Y-1, Y-2, Y-3
check("за последние 10 лет", bib.recent10, 5);        // + Y-7
check("источников с DOI", bib.doiCount, 3);
check("англоязычных", bib.englishCount, 4);           // 3, 4, 6, 8
check("англоязычных с DOI", bib.englishWithDoi, 3);
check("русскоязычных", bib.russianCount, 4);
check("пометка Scopus", bib.scopusMentions, 1);
check("пометка Web of Science", bib.wosMentions, 1);

// ============================================================================
// Корзины по годам
// ============================================================================
const labels = bib.buckets.map(b => b.label);
check("первые пять корзин — отдельные годы", labels.slice(0, 5),
  [String(Y), String(Y - 1), String(Y - 2), String(Y - 3), String(Y - 4)]);
check("шестая корзина — пятилетие", labels[5], (Y - 9) + "–" + (Y - 5));
check("сумма по корзинам равна числу датированных",
  bib.buckets.reduce((s, b) => s + b.count, 0), bib.datedCount);
check("текущий год попал в первую корзину", bib.buckets[0].count, 1);

// ============================================================================
// Таблицы отчёта
// ============================================================================
const doc = P([
  "Текст статьи со ссылками [1] и [2].",
  "Список литературы",
  ...entries.map(e => `${e.number}. ${e.description}`)
]);
const report = BA.auditDocument(doc, { bulkThreshold: 7, scanWholeDocument: false, checkOrder: false });
check("библиометрия попала в отчёт", report.bibliometrics.total, 8);

const yt = BA.buildYearTable(report);
check("шапка таблицы годов", yt.header, ["Период", "Источников", "Доля"]);
check("строка «год не определён» присутствует",
  yt.rows.some(r => r[0] === "год не определён"), true);
check("пустые пятилетия скрыты, последние 5 лет показаны",
  yt.rows.slice(0, 5).map(r => r[0]),
  [String(Y), String(Y - 1), String(Y - 2), String(Y - 3), String(Y - 4)]);

const bt = BA.buildBibliometricTable(report);
const asMap = Object.fromEntries(bt.rows);
check("строка про DOI", asMap["Источников с DOI"], "3 (38%)");
check("строка про англоязычные", asMap["Англоязычных источников"], "4 (50%)");
check("строка про Scopus", asMap["Явная пометка Scopus в записи"], "1");
check("строка про WoS", asMap["Явная пометка Web of Science в записи"], "1");

const md = BA.reportToMarkdown(report);
check("оговорка про индексацию в Markdown", md.indexOf("Scopus и Web of Science по тексту записи не определяется") !== -1, true);
check("таблица годов в Markdown", md.indexOf("Распределение источников по годам издания") !== -1, true);

const blocks = BA.buildExportBlocks(report, "АудитЛит Тест");
check("в Word-экспорте три таблицы", blocks.filter(b => b.type === "table").length, 3);
