"use strict";

/* Русская статья с английской версией после списка литературы. */

const { BA, P, check } = require("./harness");

// Bilingual: RU article -> Литература -> 3 laws -> EN version citing [1]-[3]
const doc = P([
  "ПОВЫШЕНИЕ ДОЛГОВЕЧНОСТИ ДОРОЖНЫХ ПОКРЫТИЙ",
  "Русский текст статьи без внутритекстовых ссылок вообще.",
  "Ещё один абзац русского текста, тоже без ссылок.",
  "Литература",
  "1. Закон Республики Таджикистан о транспорте. (в редакции от 30.07.2007г.№312)",
  "2. Закон Республики Таджикистан о безопасность транспорта. (от 03.07.2012г. №847)",
  "3. Закон Республики Таджикистан об автомобильных дорогах. (от 5.08.2009г. №543)",
  { t: "IMPROVING ROAD PAVEMENT DURABILITY", s: "Heading 1" },
  "Overloaded vehicles are the main causes of road deterioration [1].",
  "Weighing control systems reduce damage [2, 3] and extend service life.",
  "Legal basis is established by national transport law [1-3]."
]);

const r = BA.auditDocument(doc, { bulkThreshold: 7, scanWholeDocument: false, checkOrder: false });
check("записей в списке", r.metrics.totalReferences, 3);
check("описание [3] не проглотило EN-часть", r.deadSources.length + r.metrics.uniqueCited, 3);
check("уникальных в тексте", r.metrics.uniqueCited, 3);
check("вхождений ссылок", r.metrics.occurrenceCount, 3);
check("мёртвых источников", r.deadSources.map(d => d.number), []);
check("фантомных", r.phantomReferences.map(p => p.number), []);
check("охват 100%", Math.round(r.metrics.coverage * 100), 100);
check("хвост возвращён в анализ", r.detection.tailParagraphCount, 4);
check("абзацев списка", r.detection.referenceParagraphCount, 3);
