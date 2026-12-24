"use strict";

/* Загружает taskpane.js под Node без Word и без сети и даёт общие помощники тестов. */

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const vm = require("node:vm");

const TASKPANE = path.join(__dirname, "..", "src", "taskpane", "taskpane.js");

function loadBiblioAudit() {
  global.window = global;
  global.document = {
    createElement: () => ({ style: {}, setAttribute() {}, select() {} }),
    body: {}
  };
  global.Office = { onReady: () => {}, HostType: { Word: "Word" } };
  vm.runInThisContext(fs.readFileSync(TASKPANE, "utf8"), { filename: TASKPANE });
  return global.BiblioAudit;
}

/** Модель абзацев Word: строка либо { t: текст, s: стиль }. */
function paragraphs(list) {
  return list.map((item, index) => {
    const text = typeof item === "string" ? item : item.t;
    const style = typeof item === "string" ? "" : item.s || "";
    return { index, text, listString: "", isListItem: false, style, effective: text };
  });
}

/** Одна проверка = один тест, чтобы отчёт называл каждое расхождение. */
function check(label, actual, expected) {
  test(label, () => assert.equal(JSON.stringify(actual), JSON.stringify(expected)));
}

module.exports = { BA: loadBiblioAudit(), P: paragraphs, check };
