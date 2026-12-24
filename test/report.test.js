"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const loadTaskpane = require("./load-taskpane.js");
const manuscript = require("./fixtures/manuscript.js");
// Снято с версии main до появления проверки DOI.
const before = require("./fixtures/report-before-doi-check.json");

const OPTIONS = { bulkThreshold: 7, checkOrder: true };
const plain = (value) => JSON.parse(JSON.stringify(value));

function audit() {
  const { BiblioAudit, BiblioAuditDoi } = loadTaskpane(["doi-check.js", "taskpane.js"]);
  return { BiblioAudit, BiblioAuditDoi, report: BiblioAudit.auditDocument(manuscript, OPTIONS) };
}

test("без проверки DOI отчёт совпадает с прежним во всех форматах", () => {
  const { BiblioAudit, report } = audit();
  assert.equal(BiblioAudit.reportToMarkdown(report), before.markdown);
  assert.equal(BiblioAudit.reportToJson(report), before.json);
  assert.deepEqual(plain(BiblioAudit.buildExportBlocks(report, "Отчёт")), before.blocks);
});

test("аудит работает и без файла doi-check.js", () => {
  const { BiblioAudit } = loadTaskpane(["taskpane.js"]);
  const report = BiblioAudit.auditDocument(manuscript, OPTIONS);
  assert.equal(BiblioAudit.reportToMarkdown(report), before.markdown);
});

test("DOI за пределами 400 символов описания не теряется", () => {
  const { BiblioAuditDoi, report } = audit();
  assert.ok(BiblioAuditDoi.planDois(report.doiSources).dois.includes("10.5555/long-entry.2022"));
});

test("после проверки прежние разделы не меняются, добавляется раздел 6 с оговоркой", async () => {
  const { BiblioAudit, BiblioAuditDoi, report } = audit();
  report.doiCheck = await BiblioAuditDoi.checkDois(report.doiSources, {
    fetch: async () => ({ ok: false, status: 404 }),
    wait: async () => {}
  });

  const markdown = BiblioAudit.reportToMarkdown(report);
  assert.ok(markdown.startsWith(before.markdown));
  const added = markdown.slice(before.markdown.length);
  assert.match(added, /## 6\. Проверка DOI в Crossref/);
  assert.match(added, /не подтверждает индексацию в Scopus и Web of Science/);
  assert.match(added, /другим агентством/);

  const blocks = plain(BiblioAudit.buildExportBlocks(report, "Отчёт"));
  assert.deepEqual(blocks.slice(0, before.blocks.length), before.blocks);
  assert.equal(blocks.at(-1).text, BiblioAuditDoi.CAVEAT);
  assert.equal(JSON.parse(BiblioAudit.reportToJson(report)).doiCheck.counts.notfound, 4);
});
