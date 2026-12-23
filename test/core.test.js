"use strict";

/* Разбор скобок, поиск списка литературы, сводные показатели. */

const { BA, P, check } = require("./harness");

// --- bracket parsing --------------------------------------------------------
check("single [7]", BA.parseBracketContent("7").numbers instanceof Set
  ? [...BA.parseBracketContent("7").numbers] : null, [7]);
check("list [1, 4, 8]", [...BA.parseBracketContent("1, 4, 8").numbers], [1, 4, 8]);
check("en-dash range [3–12]", [...BA.parseBracketContent("3–12").numbers],
  [3,4,5,6,7,8,9,10,11,12]);
check("em-dash range [2—5]", [...BA.parseBracketContent("2—5").numbers], [2,3,4,5]);
check("hyphen range [2-4]", [...BA.parseBracketContent("2-4").numbers], [2,3,4]);
check("mixed [1-3, 7; 9]", [...BA.parseBracketContent("1-3, 7; 9").numbers], [1,2,3,7,9]);
check("page locator [5, с. 25]", [...BA.parseBracketContent("5, с. 25").numbers], [5]);
check("page locator kept", BA.parseBracketContent("5, с. 25").pageLocators, ["с. 25"]);
check("latin p. [5, p. 25-30]", [...BA.parseBracketContent("5, p. 25-30").numbers], [5]);
check("non-citation [см. далее]", BA.parseBracketContent("см. далее").isCitation, false);
check("reversed range malformed", BA.parseBracketContent("12–3").malformed.length, 1);
check("dedupe [1, 1, 2-3]", [...BA.parseBracketContent("1, 1, 2-3").numbers], [1,2,3]);

// --- range compression ------------------------------------------------------
check("compressRanges", BA.compressRanges([1,2,3,7,9,10,15]), "1–3, 7, 9, 10, 15");

// --- end-to-end -------------------------------------------------------------
const doc = P([
  "Введение",
  "Первый тезис опирается на классические работы [1, 4, 8].",
  "Второй тезис подкреплён массивом источников [3–12].",
  "Третий тезис ссылается на отсутствующую позицию [99] и на [2, с. 47].",
  "Четвёртый тезис: см. [1] повторно, а также [4-6].",
  "Список литературы",
  "1. Иванов И. И. Методология научного исследования. — М.: Наука, 2020. — 320 с.",
  "2. Петров П. П. Цифровая трансформация. — СПб.: Питер, 2021. — 240 с.",
  "3. Сидоров С. С. Анализ данных. — М.: ДМК, 2019. — 410 с.",
  "4. Кузнецов К. К. Машинное обучение. — М.: МИФИ, 2022. — 288 с.",
  "5. Смирнов А. А. Нейросети. — Казань: КФУ, 2018. — 190 с.",
  "6. Волков В. В. Онтологии. — Томск: ТГУ, 2017. — 155 с.",
  "7. Морозов М. М. Семантический веб. — М.: РГГУ, 2016. — 210 с.",
  "8. Егоров Е. Е. Интеллектуальные системы. — Уфа: УГАТУ, 2015. — 175 с.",
  "9. Николаев Н. Н. Big Data. — М.: Эксмо, 2014. — 300 с.",
  "10. Орлов О. О. Экспертные системы. — М.: Мир, 2013. — 265 с.",
  "11. Павлов П. А. Логика предикатов. — Новосибирск: НГУ, 2012. — 198 с.",
  "12. Романов Р. Р. Теория графов. — М.: Физматлит, 2011. — 340 с.",
  "13. Фёдоров Ф. Ф. Комбинаторика. — М.: Лань, 2010. — 220 с.",
  "14. Яковлев Я. Я. Дискретная математика. — М.: Юрайт, 2009. — 410 с."
]);

const report = BA.auditDocument(doc, {
  bulkThreshold: 7,
  scanWholeDocument: false,
  checkOrder: true
});

check("detection method", report.detection.method, "heading");
check("total references", report.metrics.totalReferences, 14);
check("unique cited", report.metrics.uniqueCited, 13); // 1-12 + 99
check("cited compressed", report.citedCompressed, "1–12, 99");
check("dead sources", report.deadSources.map(d => d.number), [13, 14]);
check("phantom refs", report.phantomReferences.map(p => p.number), [99]);
check("bulk intervals", report.bulkCitations.map(b => b.raw), ["[3–12]"]);
check("bulk size", report.bulkCitations[0].size, 10);
check("occurrence count", report.metrics.occurrenceCount, 6);
check("verdict band present", typeof report.verdict.band.label, "string");

// --- fallback detection (no heading) ---------------------------------------
const doc2 = P([
  "Тезис [1] и [2].",
  "1. Иванов И. И. Работа один. — М., 2020.",
  "2. Петров П. П. Работа два. — М., 2021.",
  "3. Сидоров С. С. Работа три. — М., 2022."
]);
const r2 = BA.auditDocument(doc2, { bulkThreshold: 7, scanWholeDocument: false, checkOrder: false });
check("fallback method", r2.detection.method, "trailing-block");
check("fallback refs", r2.metrics.totalReferences, 3);
check("fallback dead", r2.deadSources.map(d => d.number), [3]);

// --- auto-numbered list (listString) ---------------------------------------
const doc3 = [
  { index: 0, text: "Тезис [1].", listString: "", isListItem: false, style: "", effective: "Тезис [1]." },
  { index: 1, text: "References", listString: "", isListItem: false, style: "", effective: "References" },
  { index: 2, text: "Ivanov I. Paper one. 2020.", listString: "1.", isListItem: true, style: "", effective: "1. Ivanov I. Paper one. 2020." },
  { index: 3, text: "Petrov P. Paper two. 2021.", listString: "2.", isListItem: true, style: "", effective: "2. Petrov P. Paper two. 2021." }
];
const r3 = BA.auditDocument(doc3, { bulkThreshold: 7, scanWholeDocument: false, checkOrder: false });
check("autonumber refs parsed", r3.metrics.totalReferences, 2);
check("autonumber dead", r3.deadSources.map(d => d.number), [2]);

// --- serialisers ------------------------------------------------------------
const md = BA.reportToMarkdown(report);
check("markdown has 5 sections", (md.match(/^## \d\./gm) || []).length, 5);
check("json parses", typeof JSON.parse(BA.reportToJson(report)), "object");
