"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const loadTaskpane = require("./load-taskpane.js");

// Настоящий Date: модуль измеряет им паузу между запросами.
const { BiblioAuditDoi: Doi } = loadTaskpane(["doi-check.js"], { Date });
const plain = (value) => JSON.parse(JSON.stringify(value));
const extract = (text) => plain(Doi.extractDois(text));

const DEEP = "LeCun Y. Deep learning // Nature. 2015. Vol. 521. DOI: 10.1038/nature14539.";
const deepRecord = {
  DOI: "10.1038/nature14539",
  title: ["Deep learning"],
  issued: { "date-parts": [[2015, 5, 27]] }
};
const source = (text, number = 1) => ({ number, language: "ru", text });
const ok = (message) => ({ ok: true, status: 200, json: async () => ({ message }) });
const fail = (status) => ({ ok: false, status });

/** Запускает проверку с подменённым fetch; ответы выдаются по очереди. */
async function run(sources, replies, options) {
  const calls = [];
  const pauses = [];
  const check = await Doi.checkDois(sources, {
    fetch: async (url, init) => {
      calls.push({ url, init });
      const reply = typeof replies === "function" ? replies(url) : replies[calls.length - 1];
      if (reply instanceof Error) throw reply;
      return reply;
    },
    wait: async (ms) => { pauses.push(ms); },
    ...options
  });
  return { check: check && plain(check), calls, pauses };
}

test("извлечение DOI: пунктуация, скобки, адреса, повторы", () => {
  assert.deepEqual(extract(DEEP), ["10.1038/nature14539"]);
  assert.deepEqual(extract("(doi:10.1016/S0140-6736(05)67890-1)."), ["10.1016/s0140-6736(05)67890-1"]);
  assert.deepEqual(extract("10.1002/(SICI)1097-4571(199806)49:8<693::AID-ASI4>3.0.CO;2-O"),
    ["10.1002/(sici)1097-4571(199806)49:8<693::aid-asi4>3.0.co;2-o"]);
  assert.deepEqual(extract("DOI: 10.1/x. https://doi.org/10.1234/AbC, DOI 10.1234/abc"), ["10.1234/abc"]);
  assert.deepEqual(extract("https://doi.org/10.1234/a%28b%29?utm=1"), ["10.1234/a(b)"]);
  assert.deepEqual(extract("https://onlinelibrary.wiley.com/doi/10.1111/abc.123/full"), ["10.1111/abc.123"]);
  assert.deepEqual(extract("https://doi.org/10.1234/ab\u00ADc\u200B"), ["10.1234/abc"]);
  assert.deepEqual(extract("Иванов И. И. Книга. М., 2010. 240 с."), []);
});

test("найден: название и год совпали", async () => {
  const { check } = await run([source(DEEP)], [ok(deepRecord)]);
  assert.deepEqual(check.counts, { found: 1, mismatch: 0, notfound: 0, error: 0 });
  assert.equal(check.items[0].titleMatches, true);
  assert.equal(check.items[0].yearMatches, true);
});

test("не найден: ответ 404 без повторов", async () => {
  const { check, calls } = await run([source(DEEP)], [fail(404)]);
  assert.equal(check.items[0].status, "notfound");
  assert.equal(calls.length, 1);
});

test("расхождение названия и года", async () => {
  const other = { ...deepRecord, title: ["Protein folding kinetics"], issued: { "date-parts": [[1999]] } };
  const { check } = await run([source(DEEP)], [ok(other)]);
  assert.equal(check.items[0].status, "mismatch");
  assert.equal(check.items[0].detail, "расходится название и год");
  assert.match(Doi.describeItem(check.items[0]), /«Protein folding kinetics», 1999/);
});

test("расхождение только в годе", async () => {
  const { check } = await run([source(DEEP)], [ok({ ...deepRecord, issued: { "date-parts": [[2016]] } })]);
  assert.equal(check.items[0].detail, "расходится год");
});

test("подходит год любой из публикаций: онлайн или печатной", async () => {
  const record = {
    ...deepRecord,
    issued: { "date-parts": [[2014]] },
    "published-print": { "date-parts": [[2015, 1]] }
  };
  const { check } = await run([source(DEEP)], [ok(record)]);
  assert.equal(check.items[0].status, "found");
});

test("дата обращения и цифры внутри DOI годом издания не считаются", () => {
  assert.equal(Doi.compareYear("Smith J. Roads. 2015. (дата обращения: 12.05.2024)", [2024]), false);
  assert.equal(Doi.compareYear("Smith J. Roads. DOI 10.1234/x.2019.5", [2019]), null);
});

test("сравнение названий: разметка, дефисы, другой язык", () => {
  assert.equal(Doi.compareTitle("Li A. Growth of E. coli in non-linear media. 2020", ["Growth of <i>E. coli</i> in nonlinear media"]), true);
  assert.equal(Doi.compareTitle("Иванов И. Анализ потоков // Вестник. 2019", ["Traffic flow analysis"]), null);
  assert.equal(Doi.compareTitle("Иванов И. Анализ потоков // Вестник. 2019", ["Traffic flow analysis", "Анализ потоков"]), true);
});

test("опущенный подзаголовок не считается расхождением", () => {
  const title = "Molecular Structure of Nucleic Acids: A Structure for Deoxyribose Nucleic Acid";
  assert.equal(Doi.compareTitle("Watson J. Molecular structure of nucleic acids // Nature. 1953", [title]), true);
  assert.equal(Doi.compareTitle("Watson J. Kinetics of enzymes // Nature. 1953", [title]), false);
});

test("название на другом языке не объявляется расхождением", async () => {
  const text = "Иванов И. Глубокое обучение // Природа. 2015. DOI 10.1038/nature14539";
  const { check } = await run([source(text)], [ok(deepRecord)]);
  assert.equal(check.items[0].status, "found");
  assert.equal(check.items[0].detail, "сравнить нельзя: название");
});

test("сбой сети и 429 повторяются с паузой и могут закончиться успехом", async () => {
  const { check, calls, pauses } = await run([source(DEEP)], [new TypeError("Failed to fetch"), fail(429), ok(deepRecord)]);
  assert.equal(check.items[0].status, "found");
  assert.equal(calls.length, 3);
  assert.deepEqual(pauses.filter((ms) => ms >= 1000), [1000, 3000]);
});

test("нераспознанный ответ и зависший запрос дают ошибку, а не «не найден»", async () => {
  const broken = { ok: true, status: 200, json: async () => { throw new SyntaxError("html"); } };
  assert.equal((await run([source(DEEP)], () => broken)).check.items[0].status, "error");

  const hung = await Doi.checkDois([source(DEEP)], {
    fetch: () => new Promise(() => {}), wait: async () => {}, timeout: 5
  });
  assert.equal(hung.items[0].detail, "Crossref не ответил вовремя");
});

test("после трёх сбоев подряд и после 403 запросы прекращаются", async () => {
  const many = [1, 2, 3, 4, 5].map((n) => source("DOI 10.1234/n" + n, n));

  const offline = await run(many, () => new TypeError("Failed to fetch"));
  assert.equal(offline.calls.length, 9);
  assert.equal(offline.check.counts.error, 5);

  const blocked = await run(many, () => fail(403));
  assert.equal(blocked.calls.length, 1);
  assert.equal(blocked.check.counts.error, 5);
});

test("наружу уходит только DOI", async () => {
  const text = "Секретов С. Тайная рукопись. 2015. secret@example.org DOI 10.1234/a(b)";
  const { calls } = await run([source(text)], [fail(404)]);
  assert.equal(calls[0].url, "https://api.crossref.org/works/10.1234%2Fa(b)");
  const { signal, ...init } = calls[0].init;
  assert.deepEqual(plain(init), { method: "GET", credentials: "omit", referrerPolicy: "no-referrer" });
});

test("повтор DOI запрашивается один раз, повторный запуск добирает только сбои", async () => {
  const cache = new Map();
  const sources = [source(DEEP, 1), source(DEEP, 7), source("DOI 10.1234/b", 2)];

  const first = await run(sources, (url) => url.includes("nature") ? ok(deepRecord) : fail(400), { cache });
  assert.equal(first.calls.length, 2);
  assert.deepEqual(first.check.counts, { found: 2, mismatch: 0, notfound: 0, error: 1 });

  const second = await run(sources, () => fail(404), { cache });
  assert.equal(second.calls.length, 1);
  assert.deepEqual(second.check.counts, { found: 2, mismatch: 0, notfound: 1, error: 0 });
});

test("запросы последовательные и не чаще четырёх в секунду", async () => {
  let active = 0;
  let peak = 0;
  const starts = [];
  await Doi.checkDois([1, 2, 3].map((n) => source("DOI 10.1234/n" + n, n)), {
    fetch: async () => {
      starts.push(Date.now());
      peak = Math.max(peak, ++active);
      await new Promise((resolve) => setTimeout(resolve, 5));
      active--;
      return fail(404);
    }
  });
  assert.equal(peak, 1);
  // Таймер Node может сработать на миллисекунду раньше.
  assert.ok(starts[1] - starts[0] >= 245 && starts[2] - starts[1] >= 245);
});

test("отменённая проверка возвращает null", async () => {
  const { check, calls } = await run([source(DEEP)], [ok(deepRecord)], { isCancelled: () => true });
  assert.equal(check, null);
  assert.equal(calls.length, 0);
});
