"use strict";

/* Загружает скрипты панели в изолированный контекст без Word и без сети. */

const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const SOURCE_DIR = path.join(__dirname, "..", "src", "taskpane");
const FIXED_NOW = Date.UTC(2026, 11, 23, 9, 0, 0);

class FixedDate extends Date {
  constructor(...args) {
    if (args.length) super(...args);
    else super(FIXED_NOW);
  }
  toLocaleString() { return this.toISOString(); }
}

/** @param {string[]} files  @param {object} [extra] дополнительные глобальные объекты */
module.exports = function loadTaskpane(files, extra) {
  const sandbox = {
    Date: FixedDate,
    setTimeout,
    clearTimeout,
    AbortController,
    Office: { onReady() {} },
    fetch() { throw new Error("Сеть в тестах запрещена"); },
    ...extra
  };
  sandbox.window = sandbox;
  vm.createContext(sandbox);

  for (const file of files) {
    vm.runInContext(fs.readFileSync(path.join(SOURCE_DIR, file), "utf8"), sandbox, { filename: file });
  }
  return sandbox;
};
