"use strict";

/* Русская, английская и таджикская версии со своими списками. */

const { BA, P, check } = require("./harness");

const LAWS = [
  "Закон Республики Таджикистан о транспорте. — Душанбе, 2007. — 48 с.",
  "Закон Республики Таджикистан о безопасности транспорта. — Душанбе, 2012. — 36 с.",
  "Закон Республики Таджикистан об автомобильных дорогах. — Душанбе, 2009. — 52 с."
];

const doc = P([
  // --- русский раздел -------------------------------------------------------
  "ПОВЫШЕНИЕ ДОЛГОВЕЧНОСТИ ДОРОЖНЫХ ПОКРЫТИЙ",
  "Перегруженные транспортные средства являются основной причиной разрушения дорожного полотна [1]. Нормативная база закреплена законодательно [2, 3].",
  "Системы весового контроля снижают ущерб и продлевают срок службы покрытия [1].",
  "Список литературы",
  ...LAWS.map((s, i) => `${i + 1}. ${s}`),

  // --- английский раздел ----------------------------------------------------
  { t: "IMPROVING ROAD PAVEMENT DURABILITY", s: "Heading 1" },
  "Overloaded vehicles are the main cause of road deterioration [1]. Weighing control systems reduce the damage significantly [2].",
  "The legal framework of the Republic of Tajikistan regulates axle load limits and establishes penalties for violations.",
  "References",
  ...LAWS.map((s, i) => `${i + 1}. Law of the Republic of Tajikistan number ${i + 1}. Dushanbe, 20${10 + i}. ${s.length} p.`),

  // --- таджикский раздел ----------------------------------------------------
  { t: "БАЛАНД БАРДОШТАНИ УСТУВОРИИ РОҲҲО", s: "Heading 1" },
  "Дар ин мақола масъалаҳои баланд бардоштани устувории роҳҳои автомобилгард баррасӣ мешаванд [1]. Воситаҳои нақлиёти вазнин сабаби асосии вайроншавии роҳҳо мебошанд.",
  "Системаҳои назорати вазнӣ имкон медиҳанд, ки зарар кам карда шавад ва мӯҳлати хизматрасонии роҳҳо дароз гардад.",
  "Рӯйхати адабиёт",
  ...LAWS.map((s, i) => `${i + 1}. Қонуни Ҷумҳурии Тоҷикистон рақами ${i + 1}. — Душанбе, 20${10 + i}.`)
]);

const r = BA.auditDocument(doc, { bulkThreshold: 7, scanWholeDocument: false, checkOrder: false });

// --- раскладка --------------------------------------------------------------
check("секций найдено", r.layout.length, 6);
check("чередование секций", r.layout.map(s => s.kind),
  ["body", "references", "body", "references", "body", "references"]);
check("языки секций", r.layout.map(s => s.language), ["ru", "ru", "en", "en", "tj", "tj"]);
check("списков литературы", r.metrics.referenceListCount, 3);
check("заголовки списков", r.layout.filter(s => s.kind === "references").map(s => s.heading),
  ["Список литературы", "References", "Рӯйхати адабиёт"]);
check("записей в каждом списке", r.layout.filter(s => s.kind === "references").map(s => s.entryCount), [3, 3, 3]);

// --- сводные показатели -----------------------------------------------------
check("всего записей", r.metrics.totalReferences, 9);
check("уникальных номеров в тексте", r.metrics.uniqueCited, 3);
check("вхождений ссылок", r.metrics.occurrenceCount, 6);

// ru цитирует 1,2,3 -> мёртвых 0; en цитирует 1,2 -> мёртв 3; tj цитирует 1 -> мёртвы 2,3
check("мёртвых источников", r.metrics.deadCount, 3);
check("мёртвые по языкам", r.deadSources.map(d => d.language + ":" + d.number), ["en:3", "tj:2", "tj:3"]);
check("фантомных ссылок", r.metrics.phantomCount, 0);

// --- языковой разрез --------------------------------------------------------
const byLang = {};
r.languages.forEach(l => { byLang[l.code] = l; });
check("три языка в разрезе", Object.keys(byLang).sort(), ["en", "ru", "tj"]);
check("ru: ссылок", byLang.ru.citations, 3);
check("en: ссылок", byLang.en.citations, 2);
check("tj: ссылок", byLang.tj.citations, 1);
check("у каждого языка свой список", [byLang.ru.hasList, byLang.en.hasList, byLang.tj.hasList], [true, true, true]);
check("ru: мёртвых", byLang.ru.deadCount, 0);
check("en: мёртвых", byLang.en.deadCount, 1);
check("tj: мёртвых", byLang.tj.deadCount, 2);

// --- межъязыковая сверка ----------------------------------------------------
check("объёмы списков совпадают", r.crossLanguage.lists.map(l => l.count), [3, 3, 3]);
check("расхождений нет", r.crossLanguage.issues.length, 0);
check("сверка согласована", r.crossLanguage.consistent, true);

// ============================================================================
// Расхождение объёма списков между языками
// ============================================================================
const doc2 = P([
  "Русский текст статьи со ссылками [1] и [2] на источники, оформленные по ГОСТ.",
  "Список литературы",
  "1. Иванов И. И. Работа первая. — М., 2020.",
  "2. Петров П. П. Работа вторая. — М., 2021.",
  "3. Сидоров С. С. Работа третья. — М., 2022.",
  { t: "ENGLISH VERSION OF THE ARTICLE", s: "Heading 1" },
  "The English version of this article cites only one source [1] and omits the rest entirely.",
  "References",
  "1. Ivanov I. I. The first paper. Moscow, 2020."
]);

const r2 = BA.auditDocument(doc2, { bulkThreshold: 7, scanWholeDocument: false, checkOrder: false });
check("два списка", r2.metrics.referenceListCount, 2);
check("объёмы расходятся", r2.crossLanguage.lists.map(l => l.count), [3, 1]);
check("расхождение зафиксировано", r2.crossLanguage.issues.length >= 1, true);
check("уровень расхождения", r2.crossLanguage.issues[0].level, "danger");
check("оценка снижена за расхождение",
  r2.verdict.penalties.some(p => p.text.indexOf("языковыми версиями") !== -1), true);

// ============================================================================
// Один список обслуживает все языки (типовая двуязычная статья)
// ============================================================================
const doc3 = P([
  "Русский текст статьи со ссылкой [1] на нормативный документ, принятый ранее.",
  "Список литературы",
  "1. Иванов И. И. Работа первая. — М., 2020.",
  "2. Петров П. П. Работа вторая. — М., 2021.",
  { t: "ENGLISH VERSION", s: "Heading 1" },
  "The English version of this article also refers to the second source [2] without its own list."
]);

const r3 = BA.auditDocument(doc3, { bulkThreshold: 7, scanWholeDocument: false, checkOrder: false });
check("список один", r3.metrics.referenceListCount, 1);
check("английские ссылки не стали фантомными", r3.metrics.phantomCount, 0);
check("мёртвых нет", r3.metrics.deadCount, 0);
check("охват 100%", Math.round(r3.metrics.coverage * 100), 100);

// ============================================================================
// Определение языка
// ============================================================================
check("таджикский распознан",
  BA.detectLanguage("Дар ин мақола масъалаҳои устувории роҳҳо баррасӣ мешаванд"), "tj");
check("русский не спутан с таджикским",
  BA.detectLanguage("В этой статье рассматриваются вопросы долговечности дорожных покрытий"), "ru");
check("русский с одним таджикским именем остаётся русским",
  BA.detectLanguage("Автор Ҷумъаев рассматривает вопросы долговечности дорожных покрытий страны"), "ru");
check("английский распознан",
  BA.detectLanguage("This paper analyses the durability of road pavements"), "en");
check("короткий заголовок на таджикском", BA.detectLanguageShort("Рӯйхати адабиёт"), "tj");
check("короткий заголовок на русском", BA.detectLanguageShort("Список литературы"), "ru");
check("короткий заголовок на английском", BA.detectLanguageShort("References"), "en");
