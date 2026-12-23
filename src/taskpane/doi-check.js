/* =============================================================================
 * BiblioAudit Assistant — проверка DOI через Crossref REST API
 * -----------------------------------------------------------------------------
 * Модуль ничего не отправляет сам: запросы идут только из checkDois(), которую
 * панель вызывает по нажатию кнопки. В адрес запроса попадает только DOI.
 *
 * Ограничения API (crossref.org, «Access and authentication», декабрь 2026):
 * без указания почты до 5 запросов в секунду и не более одного одновременно.
 * Поэтому запросы последовательные, с паузой. Выборка фильтром ?filter=doi:…
 * не используется: у неё лимит 1 запрос в секунду, а отсутствие записи в ответе
 * не отличить от ошибки разбора DOI. Одиночный запрос даёт явный код 404.
 * ===========================================================================*/

(function () {
  "use strict";

  var SETTINGS = {
    endpoint: "https://api.crossref.org/works/",
    /** Пауза между началами запросов, мс: не более четырёх запросов в секунду. */
    minInterval: 250,
    timeout: 15000,
    /** Паузы перед повторами, мс. */
    retryDelays: [1000, 3000],
    /** После стольких сбоев подряд оставшиеся DOI не запрашиваются. */
    maxConsecutiveFailures: 3,
    /** Доля слов названия из Crossref, которая должна найтись в записи. */
    titleThreshold: 0.75
  };

  var CAVEAT =
    "Crossref не подтверждает индексацию в Scopus и Web of Science. DOI, выданный другим " +
    "агентством (например, DataCite), в Crossref может отсутствовать, поэтому «не найден» " +
    "ещё не означает, что DOI не существует: проверьте его на doi.org.";

  /* ---------------------------------------------------------------------------
   * Извлечение DOI
   * -------------------------------------------------------------------------*/

  /** Убирает знаки препинания и непарные скобки, приставшие к концу DOI. */
  function trimDoi(doi) {
    var pairs = { ")": "(", "]": "[", ">": "<", "}": "{" };

    while (doi) {
      var last = doi.charAt(doi.length - 1);
      if (/[.,;:!?'"«»“”‘’…]/.test(last)) {
        doi = doi.slice(0, -1);
        continue;
      }
      if (pairs[last] && doi.split(last).length > doi.split(pairs[last]).length) {
        doi = doi.slice(0, -1);
        continue;
      }
      break;
    }
    return doi;
  }

  /** Все DOI записи в нижнем регистре (DOI нечувствительны к регистру), без повторов. */
  function extractDois(text) {
    // Мягкие переносы и пробелы нулевой ширины Word оставляет внутри адресов.
    var clean = String(text || "").replace(/[\u00AD\u200B-\u200D\u2060\uFEFF]/g, "");
    var pattern = /(https?:\/\/\S*?)?\b(10\.\d{4,9}\/\S+)/gi;
    var found = [];
    var match;

    while ((match = pattern.exec(clean)) !== null) {
      var doi = match[2];

      if (match[1]) {
        doi = doi.replace(/[?#].*$/, "");
        try { doi = decodeURIComponent(doi); } catch (error) { /* не процентное кодирование */ }
        // Адрес статьи на сайте издателя: за DOI следует служебный хвост.
        if (!/^https?:\/\/(?:dx\.)?doi\.org\/$/i.test(match[1])) {
          doi = trimDoi(doi).replace(/(?:\/(?:full|fulltext(?:\.html)?|pdf|abstract|epdf|html)|\.pdf)$/i, "");
        }
      }

      doi = trimDoi(doi).toLowerCase();
      if (/^10\.\d{4,9}\/\S+$/.test(doi) && found.indexOf(doi) === -1) found.push(doi);
    }
    return found;
  }

  /* ---------------------------------------------------------------------------
   * Сравнение с записью Crossref
   * -------------------------------------------------------------------------*/

  function toWords(text) {
    return String(text || "")
      .replace(/<[^>]*>/g, "")
      .replace(/&(?:amp|lt|gt|quot|nbsp|#\d+);/g, " ")
      .toLowerCase()
      .normalize("NFKD")
      .replace(/[\u0300-\u036f\u00AD]/g, "")
      .split(/[^0-9a-z\u0370-\u03ff\u0400-\u04ff]+/)
      .filter(Boolean);
  }

  function isCyrillic(text) {
    var cyrillic = (text.match(/[\u0400-\u04ff]/g) || []).length;
    var latin = (text.match(/[a-z]/gi) || []).length;
    return cyrillic > latin;
  }

  /** Описание без адресов и DOI: в них встречаются посторонние слова и годы. */
  function stripIdentifiers(text) {
    return String(text || "")
      .replace(/https?:\/\/\S+/gi, " ")
      .replace(/\b10\.\d{4,9}\/\S+/g, " ");
  }

  /** Подзаголовок в списках литературы часто опускают, поэтому годится и основная часть. */
  function withMainTitles(titles) {
    var main = titles.map(function (title) { return title.split(/[:.]\s/)[0]; });
    return titles.concat(main.filter(function (title) { return toWords(title).length >= 3; }));
  }

  /** @returns {boolean|null} null — сравнить нельзя. */
  function compareTitle(text, titles) {
    var source = stripIdentifiers(text);
    var sourceCyrillic = isCyrillic(source);
    var comparable = withMainTitles(titles).filter(function (title) {
      return toWords(title).length && isCyrillic(title) === sourceCyrillic;
    });
    if (!comparable.length) return null;

    var words = toWords(source);
    var joined = words.join("");

    return comparable.some(function (title) {
      var titleWords = toWords(title);
      // Слитное сравнение не замечает разной расстановки дефисов и переносов.
      if (titleWords.length > 1 && joined.indexOf(titleWords.join("")) !== -1) return true;

      var hits = titleWords.filter(function (word) { return words.indexOf(word) !== -1; }).length;
      return hits / titleWords.length >= SETTINGS.titleThreshold;
    });
  }

  /** Все годы записи, кроме даты обращения к электронному ресурсу. */
  function entryYears(text) {
    var clean = stripIdentifiers(text).replace(
      /(?:дата\s+обращения|санаи\s+муроҷиат|accessed|retrieved)[^)]{0,40}?(?:19|20)\d{2}/gi, " ");
    return (clean.match(/\b(?:1[89]|20)\d{2}\b/g) || []).map(Number);
  }

  /** Годы онлайн- и печатной публикации могут различаться, подходит любой. */
  function recordYears(record) {
    var years = [];
    ["issued", "published", "published-print", "published-online", "published-other"]
      .forEach(function (key) {
        var parts = record[key] && record[key]["date-parts"];
        var year = parts && parts[0] && Number(parts[0][0]);
        if (year && years.indexOf(year) === -1) years.push(year);
      });
    return years.sort();
  }

  function compareYear(text, years) {
    var own = entryYears(text);
    if (!own.length || !years.length) return null;
    return own.some(function (year) { return years.indexOf(year) !== -1; });
  }

  /** Сводит ответ API и текст записи к одному результату. */
  function evaluate(source, doi, answer) {
    var result = {
      number: source.number,
      language: source.language || "",
      doi: doi,
      status: answer.status,
      titleMatches: null,
      yearMatches: null,
      crossrefTitle: "",
      crossrefYears: [],
      detail: answer.detail || ""
    };
    if (answer.status !== "found") return result;

    result.crossrefTitle = answer.titles[0] || "";
    result.crossrefYears = answer.years;
    result.titleMatches = compareTitle(source.text, answer.titles);
    result.yearMatches = compareYear(source.text, answer.years);

    var problems = [];
    if (result.titleMatches === false) problems.push("название");
    if (result.yearMatches === false) problems.push("год");

    if (problems.length) {
      result.status = "mismatch";
      result.detail = "расходится " + problems.join(" и ");
    } else {
      var skipped = [];
      if (result.titleMatches === null) skipped.push("название");
      if (result.yearMatches === null) skipped.push("год");
      if (skipped.length) result.detail = "сравнить нельзя: " + skipped.join(", ");
    }
    return result;
  }

  /* ---------------------------------------------------------------------------
   * Запросы
   * -------------------------------------------------------------------------*/

  function wait(ms) {
    return new Promise(function (resolve) { setTimeout(resolve, ms); });
  }

  async function requestOnce(doi, fetchFn, timeout) {
    var controller = typeof AbortController === "function" ? new AbortController() : null;
    var timer;
    var expired = new Promise(function (resolve, reject) {
      timer = setTimeout(function () {
        reject(new Error("timeout"));
        if (controller) controller.abort();
      }, timeout);
    });

    async function load() {
      var response = await fetchFn(SETTINGS.endpoint + encodeURIComponent(doi), {
        method: "GET",
        credentials: "omit",
        referrerPolicy: "no-referrer",
        signal: controller ? controller.signal : undefined
      });

      if (response.status === 404) return { status: "notfound" };
      if (response.status === 403) {
        return { status: "error", detail: "Crossref отклонил запрос (HTTP 403)", fatal: true };
      }
      if (!response.ok) {
        return {
          status: "error",
          detail: response.status === 429
            ? "превышен лимит запросов Crossref (HTTP 429)"
            : "ответ сервера HTTP " + response.status,
          retry: response.status === 429 || response.status >= 500
        };
      }

      var record = null;
      try { record = (await response.json()).message; } catch (error) {
        if (controller && controller.signal.aborted) throw error;
      }
      if (!record || !record.DOI) {
        return { status: "error", detail: "ответ Crossref не распознан", retry: true };
      }

      return {
        status: "found",
        titles: [].concat(record.title || [], record["original-title"] || []).map(function (title) {
          return String(title).replace(/<[^>]*>/g, "").replace(/\s+/g, " ").trim();
        }).filter(Boolean),
        years: recordYears(record)
      };
    }

    try {
      return await Promise.race([load(), expired]);
    } catch (error) {
      // Ответ 429 приходит без заголовков CORS, и браузер показывает его как сбой сети.
      return {
        status: "error",
        detail: error && error.message === "timeout"
          ? "Crossref не ответил вовремя"
          : "нет связи с Crossref или превышен лимит запросов",
        retry: true
      };
    } finally {
      clearTimeout(timer);
    }
  }

  /**
   * Проверяет DOI всех записей.
   * @param {Array<{number, language, text}>} sources
   * @param {{fetch, wait, cache: Map, onProgress, isCancelled}} [options]
   * @returns {Promise<object|null>} null, если проверка отменена
   */
  async function checkDois(sources, options) {
    var opts = options || {};
    var fetchFn = opts.fetch || function (url, init) { return window.fetch(url, init); };
    var pause = opts.wait || wait;
    var cache = opts.cache || new Map();
    var isCancelled = opts.isCancelled || function () { return false; };

    var plan = planDois(sources);
    var answers = new Map();
    var failures = 0;
    var stopped = false;
    var lastStart = 0;

    for (var i = 0; i < plan.dois.length; i++) {
      var doi = plan.dois[i];
      var answer = cache.get(doi);

      if (!answer && stopped) {
        answer = { status: "error", detail: "не запрашивался: проверка остановлена после сбоев" };
      }

      for (var attempt = 0; !answer; attempt++) {
        var gap = lastStart + SETTINGS.minInterval - Date.now();
        if (gap > 0) await pause(gap);
        if (isCancelled()) return null;

        lastStart = Date.now();
        var reply = await requestOnce(doi, fetchFn, opts.timeout || SETTINGS.timeout);
        if (isCancelled()) return null;

        if (reply.retry && attempt < SETTINGS.retryDelays.length) {
          await pause(SETTINGS.retryDelays[attempt]);
          continue;
        }
        answer = reply;

        if (reply.status === "error") {
          failures++;
          if (reply.fatal || failures >= SETTINGS.maxConsecutiveFailures) stopped = true;
        } else {
          failures = 0;
          cache.set(doi, reply);
        }
      }

      answers.set(doi, answer);
      if (opts.onProgress) opts.onProgress(i + 1, plan.dois.length);
    }

    var items = plan.pairs.map(function (pair) {
      return evaluate(pair.source, pair.doi, answers.get(pair.doi));
    });
    var counts = { found: 0, mismatch: 0, notfound: 0, error: 0 };
    items.forEach(function (item) { counts[item.status]++; });

    return {
      service: "Crossref REST API",
      checkedAt: new Date().toISOString(),
      uniqueDois: plan.dois.length,
      counts: counts,
      items: items,
      caveat: CAVEAT
    };
  }

  /** Пары «запись — DOI» и список уникальных DOI для запроса. */
  function planDois(sources) {
    var pairs = [];
    var dois = [];
    sources.forEach(function (source) {
      extractDois(source.text).forEach(function (doi) {
        pairs.push({ source: source, doi: doi });
        if (dois.indexOf(doi) === -1) dois.push(doi);
      });
    });
    return { pairs: pairs, dois: dois };
  }

  /* ---------------------------------------------------------------------------
   * Тексты для панели и отчёта
   * -------------------------------------------------------------------------*/

  var STATUS_LABELS = {
    found: "найден",
    mismatch: "данные расходятся",
    notfound: "не найден в Crossref",
    error: "ошибка сети, не проверен"
  };

  function describeItem(item) {
    var text = "[" + item.number + "] " + item.doi + ": " + STATUS_LABELS[item.status];
    if (item.detail) text += " (" + item.detail + ")";
    if (item.crossrefTitle || item.crossrefYears.length) {
      text += ". В Crossref: " + [
        item.crossrefTitle ? "«" + item.crossrefTitle + "»" : "",
        item.crossrefYears.join("/")
      ].filter(Boolean).join(", ");
    }
    return text + ".";
  }

  /** Раздел отчёта: найденные без замечаний только подсчитываются. */
  function buildReportSection(check) {
    var c = check.counts;
    return {
      title: "6. Проверка DOI в Crossref",
      summary: "Проверено " + new Date(check.checkedAt).toLocaleString("ru-RU") +
        ". Найдено: " + c.found + "; данные расходятся: " + c.mismatch +
        "; не найдено: " + c.notfound + "; не проверено из-за ошибки сети: " + c.error + ".",
      items: check.items
        .filter(function (item) { return item.status !== "found"; })
        .map(describeItem),
      caveat: check.caveat
    };
  }

  window.BiblioAuditDoi = {
    SETTINGS: SETTINGS,
    CAVEAT: CAVEAT,
    extractDois: extractDois,
    planDois: planDois,
    compareTitle: compareTitle,
    compareYear: compareYear,
    checkDois: checkDois,
    describeItem: describeItem,
    buildReportSection: buildReportSection
  };
})();
