// Run with: node --test tests/config.test.cjs
// Exercise real server/client functions with in-memory Apps Script and DOM adapters.
const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");
const crypto = require("node:crypto");
const configSource = fs.readFileSync("Config.gs", "utf8");
const serverSource = fs.readFileSync("Code.gs", "utf8");
const browserSource = fs
  .readFileSync("Index.html", "utf8")
  .match(/<script>\s*([\s\S]*?)<\/script>/)[1];

test('submission status reads rejected, completed and uncertain saves without writing', () => {
  const f = fixture(), api = f.context;
  const revision = api.getData().workspaceRevision;
  const input = { requestId: 'background_receipt_check', workspaceRevision: revision };
  const before = JSON.stringify(f.expense.cells);
  assert.equal(api.getSubmissionStatus(input).status, 'notStarted');
  assert.equal(f.properties['request:' + input.requestId], undefined);
  f.properties['request:' + input.requestId] = JSON.stringify({ status: 'started' });
  assert.equal(api.getSubmissionStatus(input).status, 'uncertain');
  f.properties['request:' + input.requestId] = JSON.stringify({ status: 'success', result: { ok: true, row: 8 } });
  const receipt = f.properties['request:' + input.requestId];
  assert.equal(api.getSubmissionStatus(input).status, 'saved');
  assert.equal(api.getSubmissionStatus(input).result.row, 8);
  assert.equal(f.properties['request:' + input.requestId], receipt);
  assert.equal(JSON.stringify(f.expense.cells), before);
  assert.equal(f.getLockCount(), 0);
});

test('submission status rejects stale workspaces, invalid IDs and unauthorized callers', () => {
  const f = fixture(), api = f.context;
  const input = { requestId: 'background_auth_check', workspaceRevision: api.getData().workspaceRevision };
  assert.throws(() => api.getSubmissionStatus({ ...input, workspaceRevision: -1 }), /Workspace settings changed/);
  assert.throws(() => api.getSubmissionStatus({ ...input, requestId: '../invalid' }), /Invalid submission/);
  f.setActiveEmail('other.person@example.test');
  assert.throws(() => api.getSubmissionStatus(input), /private to the owner/);
  assert.equal(f.getLockCount(), 0);
});

// Existing transaction fixtures must now create their reusable description first.
// Admission/canonicalization tests below call the raw endpoint directly.
function addSavedTransaction(api, input) {
  if (input && typeof input.description === "string" && input.description.trim() && input.description.trim().length <= 180) {
    const config = api.workspaceConfig_(), book = api.book_(), type = input.type, name = input.description.trim(), c = config.layout.lookup;
    const sheet = book.getSheetByName(config.lookupSheets[type]);
    const normalize = value => String(value || "").trim().toLowerCase();
    const exists = Object.values(config.lookupSheets).some(label => api.mappingRows_(book.getSheetByName(label))
      .some(row => normalize(row[c.description - 1]) === normalize(name)));
    if (sheet && !exists) {
      const category = api.lookupCategories_(sheet, type)[0];
      if (category) {
        const rows = api.mappingRows_(sheet), used = rows.reduce((last, row, i) => row[c.description - 1] ? i + c.firstDataRow : last, c.firstDataRow - 1);
        if (used + 1 > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 1);
        sheet.getRange(used + 1, c.description).setValue(name);
        sheet.getRange(used + 1, c.category).setValue(category);
        sheet.getRange(c.firstDataRow, Math.min(c.description, c.category), used + 2 - c.firstDataRow, Math.abs(c.category - c.description) + 1)
          .sort([{ column: c.category, ascending: true }, { column: c.description, ascending: true }]);
      }
    }
  }
  return api.addTransaction(input);
}

class Sheet {
  constructor() {
    this.cells = Array.from({ length: 30 }, () => Array(30).fill(""));
    this.copies = [];
    this.validations = new Map();
    this.operations = [];
  }
  getLastRow() {
    let last = 0;
    this.cells.forEach((row, index) => { if (row.some(value => value !== "")) last = index + 1; });
    return last;
  }
  getMaxRows() {
    return this.cells.length;
  }
  getRange(row, col, height = 1, width = 1) {
    if (typeof row === "string") {
      const match = row.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/i);
      assert.ok(match, row);
      const column = (letters) =>
        [...letters.toUpperCase()].reduce(
          (n, letter) => n * 26 + letter.charCodeAt(0) - 64,
          0,
        );
      row = Number(match[2]);
      col = column(match[1]);
      height = match[4] ? Number(match[4]) - row + 1 : 1;
      width = match[3] ? column(match[3]) - col + 1 : 1;
    }
    const values = () =>
      Array.from({ length: height }, (_, r) =>
        Array.from(
          { length: width },
          (_, c) => this.cells[row - 1 + r][col - 1 + c],
        ),
      );
    const range = {
      row,
      col,
      height,
      width,
      getValues: values,
      getDataValidations: () =>
        Array.from({ length: height }, (_, r) =>
          Array.from(
            { length: width },
            (_, c) => this.validations.get(`${row + r}:${col + c}`) || null,
          ),
        ),
      setDataValidation: rule => range.setDataValidations(Array.from({ length: height }, () => Array(width).fill(rule))),
      setDataValidations: (rules) => {
        rules.forEach((line, r) =>
          line.forEach((rule, c) =>
            this.validations.set(`${row + r}:${col + c}`, rule),
          ),
        );
        this.copies.push({ type: "PASTE_DATA_VALIDATION" });
        return range;
      },
      copyFormatToRange: () => this.copies.push({ type: "PASTE_FORMAT" }),
      autoFill: (destination) =>
        range.copyTo({ ...destination, repeat: true }, "PASTE_FORMULA"),
      getA1Notation: () => {
        const column = (n) => {
          let text = "";
          while (n) {
            n--;
            text = String.fromCharCode(65 + (n % 26)) + text;
            n = Math.floor(n / 26);
          }
          return text;
        };
        return (
          column(col) +
          row +
          (height === 1 && width === 1
            ? ""
            : ":" + column(col + width - 1) + (row + height - 1))
        );
      },
      getRow: () => row,
      getColumn: () => col,
      getFormula: () => range.getFormulas()[0][0],
      setFormula: (formula) => range.setFormulas([[formula]]),
      setFormulas: (matrix) => {
        this.operations.push({ kind: "formulaWrite", row, col, height, width });
        matrix.forEach((line, r) =>
          line.forEach((formula, c) => {
            this.cells[row - 1 + r][col - 1 + c] = formula;
          }),
        );
        return range;
      },
      getFormulas: () =>
        values().map((row) =>
          row.map((value) =>
            typeof value === "string" && value.startsWith("=") ? value : "",
          ),
        ),
      getDisplayValues: () => values().map((r) => r.map(String)),
      setValue: (value) => {
        this.cells[row - 1][col - 1] = value;
        return range;
      },
      setValues: (matrix) => {
        assert.equal(matrix.length, height);
        this.operations.push({ kind: "valuesWrite", row, col, height, width });
        matrix.forEach((line, r) => {
          assert.equal(line.length, width);
          line.forEach((value, c) => { this.cells[row - 1 + r][col - 1 + c] = value; });
        });
        return range;
      },
      setRichTextValue: (value) => range.setValue(value),
      setRichTextValues: (matrix) => {
        this.operations.push({ kind: "richText", row, col, height, width });
        matrix.forEach((line, r) =>
          line.forEach((value, c) => {
            this.cells[row - 1 + r][col - 1 + c] = value;
          }),
        );
        return range;
      },
      setNumberFormat: () => range,
      setWrap: () => range,
      sort: (specs) => {
        const entries = this.cells
          .slice(row - 1, row - 1 + height)
          .map((r) => r.slice(col - 1, col - 1 + width));
        entries.sort((a, b) => {
          for (const spec of specs) {
            const index = spec.column - col;
            const compared = String(a[index]).localeCompare(String(b[index]));
            if (compared) return spec.ascending ? compared : -compared;
          }
          return 0;
        });
        entries.forEach((r, i) =>
          r.forEach((v, j) => {
            this.cells[row - 1 + i][col - 1 + j] = v;
          }),
        );
        return range;
      },
      setBackground: () => range,
      setFontColor: () => range,
      setFontWeight: () => range,
      clearContent: () => {
        for (let r = 0; r < height; r++)
          for (let c = 0; c < width; c++)
            this.cells[row - 1 + r][col - 1 + c] = "";
        return range;
      },
      copyTo: (destination, type) => {
        this.copies.push({ row, col, height, width, destination, type });
        if (type !== "PASTE_FORMULA") return;
        const source = values();
        for (
          let r = 0;
          r < (destination.repeat ? destination.height : height);
          r++
        )
          for (
            let c = 0;
            c < (destination.repeat ? destination.width : width);
            c++
          ) {
            const formula = source[r % height][c % width];
            if (typeof formula !== "string" || !formula.startsWith("="))
              continue;
            const dr = destination.row + r - (row + (r % height)),
              dc = destination.col + c - (col + (c % width));
            this.cells[destination.row - 1 + r][destination.col - 1 + c] =
              formula.replace(
                /(\$?)([A-Z]+)(\$?)(\d+)/g,
                (_, absCol, letters, absRow, number) => {
                  let n =
                      [...letters].reduce(
                        (v, x) => v * 26 + x.charCodeAt(0) - 64,
                        0,
                      ) + (absCol ? 0 : dc),
                    label = "";
                  while (n > 0) {
                    n--;
                    label = String.fromCharCode(65 + (n % 26)) + label;
                    n = Math.floor(n / 26);
                  }
                  return (
                    absCol +
                    label +
                    absRow +
                    (Number(number) + (absRow ? 0 : dr))
                  );
                },
              );
          }
      },
    };
    return range;
  }
  getRangeList(addresses) {
    this.operations.push({ kind: "rangeList", addresses: [...addresses] });
    return {
      setValue: (value) => {
        this.operations.push({
          kind: "rangeListWrite",
          value,
          addresses: [...addresses],
        });
        for (const address of addresses) {
          const match = address.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
          assert.ok(match, address);
          const col = [...match[1]].reduce(
            (n, char) => n * 26 + char.charCodeAt(0) - 64,
            0,
          );
          assert.equal(match[1], match[3]);
          for (let row = Number(match[2]); row <= Number(match[4]); row++)
            this.cells[row - 1][col - 1] = value;
        }
      },
    };
  }
  deleteColumns(col, count) { this.cells.forEach(row => row.splice(col - 1, count)); }
  deleteRows(row, count) {
    this.operations.push({ kind: "deleteRows", row, count });
    this.cells.splice(row - 1, count);
  }
  deleteRow(row) {
    this.cells.splice(row - 1, 1);
  }
  getMaxColumns() {
    return this.cells[0].length;
  }
  insertColumnsAfter(after, count) {
    this.cells.forEach((row) => row.splice(after, 0, ...Array(count).fill("")));
  }
  insertRowsAfter(after, count = 1) {
    this.cells.splice(
      after,
      0,
      ...Array.from({ length: count }, () =>
        Array(this.getMaxColumns()).fill(""),
      ),
    );
  }
  autoResizeRows() {}
  setColumnWidth() {}
  setFrozenRows() {}
}

function fixture(overrides = {}) {
  const configContext = vm.createContext({});
  vm.runInContext(configSource, configContext);
  const config = JSON.parse(
    vm.runInContext("JSON.stringify(FINANCE)", configContext),
  );
  // A connected fixture has saved profile settings; product Config.gs contains no personal data.
  Object.assign(config, {
    year: 2026,
    spreadsheetId: "test-workbook-000000000000000000",
    ownerEmail: "owner@example.test",
  });
  Object.assign(config.display, {
    ownerName: "Test Owner",
    ownerInitials: "TO",
    locale: "en-IN",
    currency: "INR",
  });
  overrides.apply?.(config);
  const sheets = {};
  const resolve = (name) => overrides.legacy ? name.replace(/\{year\}/g, String(config.year)) : name.replace(/\{year\}/g, "").replace(/\s+/g, " ").trim();
  for (const name of [
    ...Object.values(config.sheets),
    ...Object.values(config.lookupSheets),
    config.dashboardSheet,
    config.groupSummarySheet,
  ])
    sheets[resolve(name)] = new Sheet();
  const journal = config.layout.journal,
    lookup = config.layout.lookup;
  for (const name of Object.values(config.lookupSheets)) {
    const sheet = sheets[resolve(name)];
    sheet
      .getRange(lookup.firstDataRow, lookup.description)
      .setValue("Known item");
    const category =
      name === config.lookupSheets.investment
        ? config.categories.investment
        : "Food";
    sheet.getRange(lookup.firstDataRow, lookup.category).setValue(category);
    sheet
      .getRange(lookup.firstDataRow, lookup.categoryOptions)
      .setValue(category);
    sheet
      .getRange(lookup.firstDataRow, lookup.trips)
      .setValue(config.year + " Holiday");
  }
  const expense = sheets[resolve(config.sheets.expense)];
  for (const [key, value] of Object.entries({
    description: "Known item",
    amount: 50,
    date: new Date(Date.UTC(config.year, 0, 4)),
    category: "Food",
    trip: config.year + " Holiday",
    duplicateIssue: "Possible duplicate",
  }))
    expense.getRange(journal.firstDataRow, journal[key]).setValue(value);
  const properties = {
    "kashlo:workspace:v1": JSON.stringify({
      year: config.year,
      spreadsheetId: config.spreadsheetId,
      ownerEmail: config.ownerEmail,
      ...config.display,
      timeZone: "Asia/Kolkata",
      revision: 1,
    }),
  };
  if (!overrides.legacy) {
    properties["kashlo:multi-year:v1:" + config.spreadsheetId] = JSON.stringify({ complete: true });
    const months = sheets[config.monthReviewSheet] = new Sheet();
    months.getRange(1, 1, 1, 3).setValues([["Year", "Month", "Status"]]);
  }
  const configureSheet = (sheet, initial) => {
    sheet.getName = () => Object.keys(sheets).find(name => sheets[name] === sheet) || initial;
    sheet.setName = next => {
      const current = sheet.getName();
      if (sheets[next] && sheets[next] !== sheet) throw new Error("Sheet already exists");
      delete sheets[current]; sheets[next] = sheet; return sheet;
    };
    return sheet;
  };
  Object.entries(sheets).forEach(([name, sheet]) => configureSheet(sheet, name));
  let backupCount = 0;
  let zone = "Asia/Kolkata";
  let activeEmail = config.ownerEmail,
    lockCount = 0;
  const book = {
    getSheetByName: (name) => sheets[name] || null,
    insertSheet: (name) => (sheets[name] = configureSheet(new Sheet(), name)),
    getSheets: () => Object.values(sheets),
    copy: () => { backupCount++; return { getUrl: () => "https://example.test/private-backup" }; },
    getSpreadsheetTimeZone: () => zone,
    setSpreadsheetTimeZone: (value) => {
      zone = value;
    },
    getUrl: () => "https://example.test/workbook",
  };
  const books = new Map([[config.spreadsheetId, book]]);
  const sandbox = {
    Date,
    console,
    Session: {
      getEffectiveUser: () => ({ getEmail: () => config.ownerEmail }),
      getActiveUser: () => ({ getEmail: () => activeEmail }),
    },
    SpreadsheetApp: {
      newDataValidation: () => ({ requireDateBetween() { return this; }, setAllowInvalid() { return this; }, build() { return { dateRange: "1900-9999" }; } }),
      AutoFillSeries: { DEFAULT_SERIES: "DEFAULT_SERIES" },
      CopyPasteType: {
        PASTE_FORMAT: "PASTE_FORMAT",
        PASTE_DATA_VALIDATION: "PASTE_DATA_VALIDATION",
        PASTE_FORMULA: "PASTE_FORMULA",
      },
      openById: (id) => {
        if (!books.has(id)) throw new Error("Workbook unavailable");
        return books.get(id);
      },
      flush() {},
      newRichTextValue: () => ({
        setText(value) {
          this.value = value;
          return this;
        },
        build() {
          return this.value;
        },
      }),
    },
    Utilities: {
      formatDate: (date, timeZone = "Asia/Kolkata") =>
        new Intl.DateTimeFormat("en-CA", {
          timeZone,
          year: "numeric",
          month: "2-digit",
          day: "2-digit",
        }).format(date),
      DigestAlgorithm: { SHA_256: "sha256" },
      computeDigest: (_, value) =>
        crypto.createHash("sha256").update(value).digest(),
      base64EncodeWebSafe: (bytes) => Buffer.from(bytes).toString("base64url"),
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (key) => properties[key],
        setProperty: (key, value) => {
          properties[key] = value;
        },
        getProperties: () => ({ ...properties }),
        deleteProperty: (key) => {
          delete properties[key];
        },
      }),
    },
    LockService: {
      getScriptLock: () => ({
        waitLock: (timeout) => {
          assert.equal(timeout, config.limits.writeLockTimeoutMs);
          lockCount++;
        },
        releaseLock: () => {
          lockCount--;
        },
      }),
    },
  };
  const context = vm.createContext(sandbox);
  // Deliberately evaluate Code.gs first to catch cross-file initialization dependencies.
  vm.runInContext(serverSource, context);
  vm.runInContext("const FINANCE = " + JSON.stringify(config), context);
  return {
    config,
    context: new Proxy(context, {
      get(target, key) {
        const value = target[key];
        const writes = [
          "saveAutomaticEntry",
          "addTransaction",
          "updateTransaction",
          "deleteTransaction",
          "deleteTransactions",
          "updateTransactions",
          "setReview",
          "bulkReview",
          "setMonthStatus",
          "setGroupStatus",
          "createExpenseGroup",
          "managePaymentOption",
          "addPaymentType",
          "addLookupOption",
          "manageChoice",
        ];
        if (key === "getData") return input => value(input ?? { year: config.year });
        if (writes.includes(key))
          return (input) =>
            value(
              input && {
                ...input,
                workspaceRevision:
                  input.workspaceRevision ??
                  JSON.parse(properties["kashlo:workspace:v1"] || "{}")
                    .revision,
              },
            );
        return value;
      },
    }),
    rawContext: context,
    properties,
    books,
    book,
    clearSetup: () => {
      delete properties["kashlo:workspace:v1"];
      vm.runInContext("workspaceConfigCache_ = null", context);
    },
    sheets,
    expense,
    resolve,
    setActiveEmail: (value) => {
      activeEmail = value;
    },
    getLockCount: () => lockCount,
    getBackupCount: () => backupCount,
  };
}

for (const year of [2026, 2027, 2028]) {
  test(`configured ${year} workbook: reads, dates, writes, retries, and reviews`, () => {
    const f = fixture({
      apply(config) {
        config.year = year;
        config.ownerEmail = "new.owner@example.test";
        config.spreadsheetId = "different-workbook";
        config.display.ownerName = "New Owner";
        config.sheets.income = "Salary {year}";
        config.lookupSheets.income = "Income sources";
        config.categories.investment = "Long term savings";
      },
    });
    const api = f.context,
      c = f.config;
    const data = api.getData();
    assert.equal(data.year, year);
    assert.equal(data.config.ownerName, "New Owner");
    assert.equal(data.transactions[0].date, `${year}-01-04`);
    assert.equal(data.transactions[0].issues[0], "Possible duplicate");
    assert.equal(data.categories.investment[0], "Long term savings");
    assert.equal("ownerEmail" in data.config, false);
    assert.equal("spreadsheetId" in data.config, false);
    assert.ok(api.dateSerial_(`${year - 1}-01-01`) > 0);
    assert.throws(() => api.dateSerial_(`${year}-02-30`), /Invalid date/);
    if (year === 2028) assert.ok(api.dateSerial_("2028-02-29") > 0);
    else assert.throws(() => api.dateSerial_(`${year}-02-29`), /Invalid date/);
    const input = {
      requestId: `expense_request_${year}`,
      type: "expense",
      description: "New item",
      amount: 125,
      date: `${year}-02-01`,
      category: "Food",
      notes: "=not a formula",
      trip: `${year} Holiday`,
    };
    const saved = addSavedTransaction(api, input);
    assert.equal(saved.row, 3);
    assert.equal(
      f.expense.cells[2][c.layout.journal.notes - 1],
      "=not a formula",
    );
    assert.equal(addSavedTransaction(api, input).row, 3);
    assert.equal(api.getData().transactions.length, 2);
    assert.equal(api.getData().mappings.expense.length, 2);
    const investment = addSavedTransaction(api, {
      ...input,
      requestId: `investment_request_${year}`,
      description: "New investment item",
      type: "investment",
      category: "",
    });
    assert.equal(
      f.sheets[f.resolve(c.sheets.investment)].cells[investment.row - 1][
        c.layout.journal.category - 1
      ],
      c.categories.investment,
    );
    addSavedTransaction(api, {
      ...input,
      requestId: `income_request_${year}`,
      description: "New income item",
      type: "income",
      amount: 10,
      trip: "",
    });
    api.setReview({
      requestId: `review_request_${year}`,
      type: "expense",
      row: 2,
      fingerprint: data.transactions[0].fingerprint,
      decision: "Okay",
      note: "Expected",
    });
    assert.equal(api.getData().transactions[0].issues.length, 0);
    f.expense.getRange(2, c.layout.journal.amount).setValue(99);
    assert.throws(
      () =>
        api.setReview({
          requestId: `changed_review_${year}`,
          type: "expense",
          row: 2,
          fingerprint: data.transactions[0].fingerprint,
          decision: "Okay",
        }),
      /changed in the sheet/,
    );
    api.setMonthStatus({
      requestId: `month_request_${year}`,
      month: 12,
      status: "Complete",
    });
    assert.equal(api.getData().monthStatus[11], "Complete");
    assert.equal(f.getLockCount(), 0);
    f.setActiveEmail("someone.else@example.test");
    assert.throws(() => api.getData(), /private to the owner/);
  });
}

test("configured worksheet coordinates control reads and writes", () => {
  const f = fixture({
    apply(c) {
      Object.assign(c.layout.journal, {
        firstDataRow: 4,
        description: 4,
        amount: 5,
        date: 10,
        category: 11,
        notes: 12,
        trip: 13,
        duplicateIssue: 22,
        otherIssues: [23, 24],
        decision: 25,
        reviewNote: 26,
        fingerprintColumns: [4, 5, 10, 11, 12, 13],
      });
      Object.assign(c.layout.lookup, {
        firstDataRow: 3,
        description: 2,
        category: 3,
        categoryOptions: 5,
        trips: 9,
      });
      Object.assign(c.layout.dashboard, { firstMonthRow: 5, statusColumn: 7 });
    },
  });
  const api = f.context;
  const data = api.getData();
  assert.equal(data.transactions[0].row, 4);
  const result = addSavedTransaction(api, {
    requestId: "moved_columns_request",
    type: "expense",
    description: "New item",
    amount: 7,
    date: "2026-01-01",
    category: "Food",
  });
  assert.equal(result.row, 5);
  assert.equal(f.expense.cells[4][3], "New item");
  api.setReview({
    requestId: "moved_review_request",
    type: "expense",
    row: 4,
    fingerprint: data.transactions[0].fingerprint,
    decision: "Okay",
    note: "Checked",
  });
  assert.equal(f.expense.cells[3][25], "Checked");
  api.setMonthStatus({
    requestId: "moved_status_request",
    month: 1,
    status: "Complete",
  });
  assert.equal(api.getData().monthStatus[0], "Complete");
});

test("browser uses configured year, profile, currency, dates, and investment category", async () => {
  const f = fixture({
    apply(c) {
      c.year = 2027;
      c.display.ownerName = "Another Owner";
      c.display.currency = "USD";
      c.display.locale = "en-US";
      c.categories.investment = "Savings";
    },
  });
  const elements = new Map();
  const element = (selector) => {
    if (!elements.has(selector))
      elements.set(selector, {
        value: selector === "#entryType" ? "investment" : "",
        innerHTML: "",
        textContent: "",
        classList: { add() {}, remove() {}, toggle() {} },
        addEventListener() {},
        setAttribute(name, value) {
          this[name] = value;
        },
        focus() {},
      });
    return elements.get(selector);
  };
  const browser = vm.createContext({
    console,
    Intl,
    Date,
    crypto,
    setTimeout: () => 0,
    window: {},
    document: {
      querySelector: element,
      querySelectorAll: () => [],
      addEventListener() {},
    },
  });
  // Run the entire initialization path to check that the disconnected preview still works.
  vm.runInContext(browserSource, browser);
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(element("#monthSelect").disabled, true);
  browser.data = JSON.parse(JSON.stringify(f.context.getData()));
  // Exercise the RPC refresh path, including first-load month selection.
  const runner = {
    withSuccessHandler(handler) {
      this.success = handler;
      return this;
    },
    withFailureHandler() {
      return this;
    },
    getData() {
      browser.data = JSON.parse(JSON.stringify(f.context.getData()));
      this.success(browser.data);
    },
    updateTransaction(input) {
      this.success(f.context.updateTransaction(input));
    },
    deleteTransaction(input) {
      this.success(f.context.deleteTransaction(input));
    },
  };
  browser.google = { script: { run: runner } };
  browser.window.google = browser.google;
  await vm.runInContext("refresh()", browser);
  assert.equal(
    vm.runInContext("state.month", browser),
    Number(browser.data.config.defaultDate.slice(5, 7)) - 1,
  );
  vm.runInContext("state.month = 0; render();", browser);
  assert.equal(element("#ownerName").textContent, "Another Owner");
  assert.match(element("#monthSelect").innerHTML, /January 2027/);
  assert.match(element("#content").innerHTML, /2027/);
  assert.equal(vm.runInContext('monthly("expense").length', browser), 1);
  assert.equal(vm.runInContext("money(123)", browser), "$123.00");
  vm.runInContext('state.view = "transactions"; openEntry(); $("#entryType").value="investment"; $("#entryType").onchange()', browser);
  assert.equal(element("#entryDate").min, "1900-01-01");
  assert.equal(element("#entryDate").max, "9999-12-31");
  assert.equal(element("#entryDate").value, "");
  assert.equal(element("#entryCategory").value, "Savings");
  const transaction = browser.data.transactions[0];
  browser.transaction = transaction;
  vm.runInContext("openEntry(transaction)", browser);
  assert.equal(element("#entryType").disabled, transaction.type === "income");
  assert.equal(element("#entryDescription").value, transaction.description);
  assert.equal(element("#entryDate").value, transaction.date);
  element("#entryAmount").value = "90";
  element("#entryPaymentMethod").value = "Cash";
  await element("#entryForm").onsubmit({ preventDefault() {} });
  assert.equal(f.context.getData().transactions[0].amount, 90);
  browser.transaction = browser.data.transactions[0];
  vm.runInContext("openDelete(transaction)", browser);
  assert.match(element("#modalContainer").innerHTML, /Delete this transaction/);
  // Opening and canceling confirmation must not remove anything.
  element("#cancelDelete").onclick();
  assert.equal(f.context.getData().transactions.length, 1);
  vm.runInContext("openDelete(transaction)", browser);
  await element("#confirmDelete").onclick();
  assert.equal(f.context.getData().transactions.length, 0);
  for (const view of [
    "overview",
    "transactions",
    "trips",
    "review",
  ])
    vm.runInContext(`navigate(${JSON.stringify(view)})`, browser);
});

for (const type of ["expense", "income", "investment"]) {
  test(`${type}: delete the actual row, preserve the remaining entry, and retry safely`, () => {
    const f = fixture(),
      api = f.context,
      c = f.config.layout.journal;
    const sheet = f.sheets[f.resolve(f.config.sheets[type])];
    if (type !== "expense") sheet.cells[1] = [...f.expense.cells[1]];
    // Identical neighboring values must not allow a stale view to delete the shifted entry.
    sheet.cells[1][0] = "=ROW()";
    sheet.cells[1][3] = "=MONTH(F2)";
    sheet.cells[2] = [...sheet.cells[1]];
    const before = api
      .getData()
      .transactions.find((t) => t.type === type && t.row === 2);
    const neighbor = [...sheet.cells[2]];
    const shifted = api
      .getData()
      .transactions.find((t) => t.type === type && t.row === 3);
    const input = {
      requestId: `delete_duplicate_${type}`,
      type,
      row: 2,
      fingerprint: before.fingerprint,
      confirmed: true,
    };
    assert.throws(
      () => api.deleteTransaction({ ...input, confirmed: false }),
      /Confirm/,
    );
    assert.throws(
      () =>
        api.deleteTransaction({
          ...input,
          requestId: `stale_delete_${type}`,
          fingerprint: "stale",
        }),
      /changed/,
    );
    assert.equal(sheet.cells[1][c.amount - 1], 50);
    api.deleteTransaction(input);
    assert.equal(sheet.getMaxRows(), 29);
    assert.deepEqual(sheet.cells[1], neighbor);
    api.deleteTransaction(input);
    assert.equal(sheet.getMaxRows(), 29);
    assert.deepEqual(sheet.cells[1], neighbor);
    // The old fingerprint must fail even though the newly shifted row is identical.
    assert.throws(
      () =>
        api.deleteTransaction({ ...input, requestId: `second_delete_${type}` }),
      /changed/,
    );
    assert.throws(
      () =>
        api.updateTransaction({
          ...input,
          requestId: `shifted_edit_${type}`,
          amount: 999,
        }),
      /changed/,
    );
    assert.throws(
      () =>
        api.setReview({
          ...input,
          requestId: `shifted_review_${type}`,
          decision: "Okay",
        }),
      /changed/,
    );
    assert.throws(
      () =>
        api.deleteTransaction({
          ...input,
          requestId: `old_neighbor_${type}`,
          row: shifted.row,
          fingerprint: shifted.fingerprint,
        }),
      /changed/,
    );
    assert.equal(
      api.getData().transactions.filter((t) => t.type === type).length,
      1,
    );
    f.setActiveEmail("unauthorized@example.test");
    assert.throws(
      () =>
        api.deleteTransaction({
          ...input,
          requestId: `unauthorized_delete_${type}`,
        }),
      /private/,
    );
    assert.equal(f.getLockCount(), 0);
  });
}

test("corrections validate fields, preserve other rows and formulas, reset review, and reject stale writes", () => {
  const f = fixture(),
    api = f.context,
    c = f.config.layout.journal;
  f.expense.cells[1][3] = "=MONTH(F2)";
  f.expense.cells[1][c.decision - 1] = "Okay";
  f.expense.cells[1][c.reviewNote - 1] = "Keep this review note";
  const before = api.getData().transactions[0];
  const input = {
    requestId: "correct_transaction_request",
    type: "expense",
    row: before.row,
    fingerprint: before.fingerprint,
    description: "Corrected item",
    amount: 75,
    date: "2026-02-05",
    category: "Food",
    trip: "2026 Holiday",
    notes: "=literal text",
  };
  assert.throws(
    () =>
      api.updateTransaction({
        ...input,
        requestId: "invalid_correction_request",
        amount: -1,
      }),
    /positive/,
  );
  assert.equal(f.expense.cells[1][c.amount - 1], 50);
  const neighbor = [...f.expense.cells[2]];
  api.updateTransaction(input);
  api.updateTransaction(input);
  const after = api.getData().transactions[0];
  assert.equal(after.row, before.row);
  assert.equal(after.amount, 75);
  assert.equal(after.description, "Corrected item");
  assert.equal(after.date, "2026-02-05");
  assert.equal(after.notes, "=literal text");
  assert.equal(after.decision, "Pending");
  assert.equal(after.reviewNote, "Keep this review note");
  assert.equal(f.expense.cells[1][3], "=MONTH(F2)");
  assert.deepEqual(f.expense.cells[2], neighbor);
  assert.throws(
    () =>
      api.updateTransaction({
        ...input,
        requestId: "stale_correction_request",
      }),
    /changed/,
  );
  f.setActiveEmail("unauthorized@example.test");
  assert.throws(
    () =>
      api.updateTransaction({
        ...input,
        requestId: "unauthorized_correction_request",
      }),
    /private/,
  );
  assert.equal(f.getLockCount(), 0);
});

test("review groups duplicates together and all action buttons target the displayed transaction", async () => {
  const elements = new Map();
  const element = (key) => {
    if (!elements.has(key))
      elements.set(key, {
        value: key,
        innerHTML: "",
        textContent: "",
        classList: { add() {}, remove() {}, toggle() {} },
        addEventListener() {},
        setAttribute(name, value) {
          this[name] = value;
        },
        focus() {},
      });
    return elements.get(key);
  };
  const buttons = Object.fromEntries(
    ["okay", "correct", "delete"].map((action) => [
      action,
      Array.from({ length: 4 }, (_, i) => ({
        dataset: { [action]: String(i) },
      })),
    ]),
  );
  const browser = vm.createContext({
    console,
    Intl,
    Date,
    crypto,
    setTimeout: () => 0,
    window: {},
    document: {
      querySelector: element,
      querySelectorAll: (selector) => {
        const action = selector.match(/^\[data-(okay|correct|delete)\]$/)?.[1];
        return action ? buttons[action] : [];
      },
      addEventListener() {},
    },
  });
  vm.runInContext(browserSource, browser);
  await new Promise((resolve) => setImmediate(resolve));
  const record = (description, row, amount) => ({
    type: "investment",
    description,
    row,
    amount,
    date: "2026-01-01",
    category: "Investments",
    issues: ["Possible duplicate"],
    reviewNote: "",
    fingerprint: `fingerprint-${row}`,
    duplicateGroup: description.trim().toLowerCase(),
  });
  browser.data = {
    config: { year: 2026, locale: "en-IN", currency: "INR", monthStatuses: [] },
    transactions: [
      record("Gold", 2, 4000),
      record("BitSave", 3, 1000),
      record("BitSave", 5, 1000),
      record(" gold ", 6, 4000),
    ],
  };
  vm.runInContext(
    'state.data = data; state.view = "review"; render();',
    browser,
  );
  assert.deepEqual(
    Array.from(vm.runInContext("reviewRows().map(t => t.row)", browser)),
    [3, 5, 2, 6],
  );
  const html = element("#content").innerHTML;
  assert.ok(html.indexOf("row 3") < html.indexOf("row 5"));
  assert.ok(html.indexOf("row 5") < html.indexOf("row 2"));
  assert.ok(html.indexOf("row 2") < html.indexOf("row 6"));
  vm.runInContext(
    "openEntry = t => { selected = t; }; openDelete = t => { selected = t; }; rpc = async (name, payload) => { captured = {name, payload}; }; refresh = async () => {};",
    browser,
  );
  const expected = [3, 5, 2, 6];
  for (let i = 0; i < expected.length; i++) {
    buttons.correct[i].onclick();
    assert.equal(browser.selected.row, expected[i]);
    buttons.delete[i].onclick();
    assert.equal(browser.selected.row, expected[i]);
    await buttons.okay[i].onclick();
    assert.equal(browser.captured.payload.row, expected[i]);
    assert.equal(
      browser.captured.payload.fingerprint,
      `fingerprint-${expected[i]}`,
    );
    assert.equal(browser.captured.payload.note, `#note_${i}`);
    assert.deepEqual(
      Array.from(browser.captured.payload.entries, (entry) => entry.row),
      i < 2 ? [3, 5] : [2, 6],
    );
  }
  assert.deepEqual(
    browser.data.transactions.map((t) => t.row),
    [2, 3, 5, 6],
  );
});

for (const type of ["expense", "income", "investment"]) {
  test(`${type}: Okay accepts all exact duplicates without changing totals or unrelated entries`, () => {
    const f = fixture(),
      api = f.context,
      c = f.config.layout.journal;
    const sheet = f.sheets[f.resolve(f.config.sheets[type])];
    if (type !== "expense") sheet.cells[1] = [...f.expense.cells[1]];
    sheet.cells[2] = [...sheet.cells[1]];
    sheet.cells[2][c.reviewNote - 1] = "Preserve the other note";
    sheet.cells[3] = [...sheet.cells[1]];
    sheet.cells[3][c.amount - 1] = 100;
    sheet.cells[4] = [...sheet.cells[1]];
    sheet.cells[4][c.date - 1] = new Date(Date.UTC(2026, 0, 5));
    const before = api.getData().transactions.filter((t) => t.type === type);
    const selected = before[0];
    const entries = before
      .filter((t) => t.duplicateGroup === selected.duplicateGroup)
      .map((t) => ({ row: t.row, fingerprint: t.fingerprint }));
    const input = {
      type,
      row: selected.row,
      fingerprint: selected.fingerprint,
      entries,
      requestId: `accept_exact_group_${type}`,
      decision: "Okay",
      note: "Both payments are valid",
    };
    assert.deepEqual(Array.from(api.setReview(input).reviewedRows), [2, 3]);
    api.setReview(input);
    const after = api.getData().transactions.filter((t) => t.type === type);
    assert.equal(after.filter((t) => t.issues.length).length, 2);
    assert.equal(after[1].reviewNote, "Preserve the other note");
    assert.equal(after[0].reviewNote, "Both payments are valid");
    assert.deepEqual(
      Array.from(after, (t) => t.amount),
      Array.from(before, (t) => t.amount),
    );
    assert.equal(sheet.cells[3][c.decision - 1], "");
    assert.equal(sheet.cells[4][c.decision - 1], "");
  });
}

test("investments use exact groups rather than monthly description rules and preserve other issues", () => {
  const f = fixture(),
    api = f.context,
    c = f.config.layout.journal;
  const sheet = f.sheets[f.resolve(f.config.sheets.investment)];
  for (let i = 1; i <= 5; i++) sheet.cells[i] = [...f.expense.cells[1]];
  for (const [row, description, day, month, amount] of [
    [2, "Gold", 1, 0, 4000],
    [3, "Gold", 20, 0, 5000],
    [4, "BitSave", 1, 0, 1000],
    [5, "Gold", 1, 1, 4000],
    [6, " Gold ", 1, 0, 4000],
  ]) {
    sheet.cells[row - 1][c.description - 1] = description;
    sheet.cells[row - 1][c.date - 1] = new Date(Date.UTC(2026, month, day));
    sheet.cells[row - 1][c.amount - 1] = amount;
  }
  sheet.cells[2][c.otherIssues[0] - 1] = "Missing category";
  const records = api
    .getData()
    .transactions.filter((t) => t.type === "investment");
  const clicked = records[0];
  const entries = records
    .filter((t) => t.duplicateGroup === clicked.duplicateGroup)
    .map((t) => ({ row: t.row, fingerprint: t.fingerprint }));
  api.setReview({
    type: "investment",
    row: 2,
    fingerprint: clicked.fingerprint,
    entries,
    requestId: "accept_exact_investment_group",
    decision: "Okay",
  });
  const after = api
    .getData()
    .transactions.filter((t) => t.type === "investment");
  assert.equal(after[0].issues.length, 0);
  assert.deepEqual(Array.from(after[1].issues), [
    "Possible duplicate",
    "Missing category",
  ]);
  assert.equal(after[1].decision, "Pending");
  assert.equal(after[4].decision, "Okay");
  assert.equal(after[2].decision, "Pending");
  assert.equal(after[3].decision, "Pending");
  assert.deepEqual(
    Array.from(after, (t) => t.amount),
    [4000, 5000, 1000, 4000, 4000],
  );
});

test("changed duplicate group is rejected before any review decisions are written", () => {
  const f = fixture(),
    api = f.context,
    c = f.config.layout.journal;
  f.expense.cells[2] = [...f.expense.cells[1]];
  const before = api.getData().transactions;
  const input = {
    type: "expense",
    row: 2,
    fingerprint: before[0].fingerprint,
    entries: before.map((t) => ({ row: t.row, fingerprint: t.fingerprint })),
    requestId: "stale_group_acceptance",
    decision: "Okay",
  };
  f.expense.cells[2][c.amount - 1] = 99;
  assert.throws(() => api.setReview(input), /group changed/);
  assert.equal(f.expense.cells[1][c.decision - 1], "");
  assert.equal(f.expense.cells[2][c.decision - 1], "");
  f.expense.cells[2][c.amount - 1] = 50;
  f.expense.cells[3] = [...f.expense.cells[1]];
  assert.throws(
    () => api.setReview({ ...input, requestId: "new_member_acceptance" }),
    /group changed/,
  );
  assert.equal(f.expense.cells[1][c.decision - 1], "");
});

test("new transactions require an explicitly selected date before any cells are written", () => {
  const f = fixture(),
    api = f.context;
  const before = JSON.stringify(f.expense.cells);
  assert.throws(
    () =>
      addSavedTransaction(api, {
        requestId: "blank_date_submission",
        type: "expense",
        description: "New item",
        amount: 20,
        category: "Food",
        date: "",
      }),
    /Choose a valid date/,
  );
  assert.equal(JSON.stringify(f.expense.cells), before);
  assert.match(browserSource, /id="entryDate" type="date" required/);
});

test("Transactions edit and delete the selected journal row with confirmation and cancel", async () => {
  const f = fixture(),
    c = f.config.layout.journal;
  // All journals deliberately share row 2, so a row number alone cannot identify an entry.
  for (const type of ["income", "investment"]) {
    const sheet = f.sheets[f.resolve(f.config.sheets[type])];
    sheet.cells[1] = [...f.expense.cells[1]];
    sheet.cells[1][c.description - 1] =
      type === "income" ? "Salary" : "Savings";
    sheet.cells[1][c.duplicateIssue - 1] = "";
    if (type === "investment")
      sheet.cells[1][c.category - 1] = f.config.categories.investment;
  }
  f.expense.cells[1][c.duplicateIssue - 1] = "";
  const elements = new Map();
  const element = (selector) => {
    if (!elements.has(selector))
      elements.set(selector, {
        value: "",
        innerHTML: "",
        textContent: "",
        classList: { add() {}, remove() {}, toggle() {} },
        addEventListener() {},
        setAttribute(name, value) {
          this[name] = value;
        },
        focus() {},
      });
    return elements.get(selector);
  };
  let editButtons = [];
  let deleteButtons = [];
  const runner = {
    withSuccessHandler(handler) {
      this.success = handler;
      return this;
    },
    withFailureHandler(handler) {
      this.failure = handler;
      return this;
    },
    getData() {
      this.success(JSON.parse(JSON.stringify(f.context.getData())));
    },
    deleteTransaction(payload) {
      try {
        this.success(f.context.deleteTransaction(payload));
      } catch (error) {
        this.failure(error);
      }
    },
    updateTransaction(payload) {
      try {
        this.success(f.context.updateTransaction(payload));
      } catch (error) {
        this.failure(error);
      }
    },
  };
  const google = { script: { run: runner } };
  const browser = vm.createContext({
    console,
    Intl,
    Date,
    crypto,
    setTimeout: () => 0,
    google,
    window: { google },
    document: {
      querySelector: element,
      querySelectorAll: (selector) => {
        if (selector === "[data-delete-row]") {
          deleteButtons = Array.from(
            element("#content").innerHTML.matchAll(
              /data-delete-type="([^"]+)" data-delete-row="(\d+)"/g,
            ),
            (match) => ({
              dataset: { deleteType: match[1], deleteRow: match[2] },
            }),
          );
          return deleteButtons;
        }
        if (selector !== "[data-edit-row]") return [];
        editButtons = Array.from(
          element("#content").innerHTML.matchAll(
            /data-edit-type="([^"]+)" data-edit-row="(\d+)"/g,
          ),
          (match) => ({ dataset: { editType: match[1], editRow: match[2] } }),
        );
        return editButtons;
      },
      addEventListener() {},
    },
  });
  vm.runInContext(browserSource, browser);
  await new Promise((resolve) => setImmediate(resolve));
  for (const [view, type] of [
    ["transactions", "expense"],
    ["transactions", "income"],
    ["transactions", "investment"],
  ]) {
    vm.runInContext(
      `state.month = 0; navigate(${JSON.stringify(view)})`,
      browser,
    );
    assert.match(element("#content").innerHTML, /<th>Actions<\/th>/);
    const button = editButtons.find(
      (b) => b.dataset.editType === type && b.dataset.editRow === "2",
    );
    assert.ok(button, `${view} must show an Edit button for ${type} row 2`);
    const before = f.context
      .getData()
      .transactions.find((t) => t.type === type);
    const sheet = f.sheets[f.resolve(f.config.sheets[type])];
    const original = JSON.stringify(sheet.cells);
    button.onclick();
    assert.equal(element("#entryTitle").textContent, "Edit transaction");
    assert.equal(element("#entryDescription").value, before.description);
    assert.equal(element("#entryDate").value, before.date);
    assert.equal(element("#entryAmount").value, before.amount);
    assert.equal(element("#entryType").value, type);
    assert.equal(element("#entryType").disabled, type === "income");
    element("#cancelEntry").onclick();
    assert.equal(JSON.stringify(sheet.cells), original);
    button.onclick();
    element("#entryAmount").value = "77";
    element("#entryPaymentMethod").value = "Cash";
    await element("#entryForm").onsubmit({ preventDefault() {} });
    assert.equal(sheet.cells[1][c.amount - 1], 77);
    assert.equal(f.context.getData().transactions.length, 3);
    assert.equal(element("#modalContainer").innerHTML, "");
  }
  // Trip tables remain read-only; the requested pages opt into the Actions column.
  vm.runInContext(
    'state.view = "trips"; state.trip = "2026 Holiday"; render()',
    browser,
  );
  assert.equal(editButtons.length, 0);
  // Existing entries retain the same stale-write protection when edited outside Review.
  vm.runInContext('state.month = 0; navigate("transactions")', browser);
  editButtons.find((b) => b.dataset.editType === "expense").onclick();
  f.expense.cells[1][c.amount - 1] = 88;
  element("#entryAmount").value = "99";
  element("#entryPaymentMethod").value = "Cash";
  await element("#entryForm").onsubmit({ preventDefault() {} });
  assert.equal(f.expense.cells[1][c.amount - 1], 88);
  assert.match(vm.runInContext('transactionSaves.find(job => job.status === "failed").error', browser), /changed in the sheet/);
  assert.equal(element("#modalContainer").innerHTML, "");
  await vm.runInContext("refresh()", browser);
  for (const [view, type] of [
    ["transactions", "expense"],
    ["transactions", "income"],
    ["transactions", "investment"],
  ]) {
    vm.runInContext(
      `state.month = 0; navigate(${JSON.stringify(view)})`,
      browser,
    );
    assert.match(
      element("#content").innerHTML,
      /Edit<\/button><button[^>]+data-delete-type=/,
    );
    const button = deleteButtons.find(
      (b) => b.dataset.deleteType === type && b.dataset.deleteRow === "2",
    );
    assert.ok(button, `${view} must show Delete for ${type} row 2`);
    const before = JSON.stringify(f.context.getData().transactions);
    button.onclick();
    assert.match(
      element("#modalContainer").innerHTML,
      /Delete this transaction\?/,
    );
    assert.match(
      element("#modalContainer").innerHTML,
      /This permanently removes the selected transaction from your journal and totals. Other entries are kept./,
    );
    assert.equal(JSON.stringify(f.context.getData().transactions), before);
    element("#cancelDelete").onclick();
    assert.equal(element("#modalContainer").innerHTML, "");
    assert.equal(JSON.stringify(f.context.getData().transactions), before);
    button.onclick();
    await element("#confirmDelete").onclick();
    assert.equal(
      f.context.getData().transactions.some((t) => t.type === type),
      false,
    );
    assert.equal(element("#modalContainer").innerHTML, "");
    assert.equal(
      deleteButtons.some((b) => b.dataset.deleteType === type),
      false,
    );
  }
  assert.equal(f.context.getData().transactions.length, 0);
});

test("expense groups create literal names, reuse existing names, validate inputs, and preserve old tags", () => {
  const f = fixture(),
    api = f.context;
  api.getData(); // Initialize additive payment headers before comparing journal cells.
  const before = JSON.stringify(f.expense.cells);
  const first = api.createExpenseGroup({
    name: " Wedding ",
    requestId: "create_wedding_group",
  });
  assert.equal(first.name, "Wedding");
  assert.equal(first.created, true);
  assert.equal(
    api.createExpenseGroup({
      name: "Wedding",
      requestId: "create_wedding_group",
    }).name,
    "Wedding",
  );
  const duplicate = api.createExpenseGroup({
    name: "wedding",
    requestId: "existing_wedding_group",
  });
  assert.equal(duplicate.created, false);
  assert.equal(duplicate.name, "Wedding");
  assert.equal(duplicate.groups.filter((name) => name === "Wedding").length, 1);
  api.createExpenseGroup({
    name: "House construction",
    requestId: "create_house_group",
  });
  const literal = "=SUM(A1:A9)";
  api.createExpenseGroup({ name: literal, requestId: "create_literal_group" });
  assert.ok(api.getData().trips.includes(literal));
  assert.ok(api.getData().trips.includes("2026 Holiday"));
  assert.equal(JSON.stringify(f.expense.cells), before);
  assert.throws(
    () =>
      api.createExpenseGroup({ name: " ", requestId: "empty_group_request" }),
    /group name/,
  );
  assert.throws(
    () =>
      api.createExpenseGroup({
        name: "x".repeat(101),
        requestId: "long_group_request",
      }),
    /group name/,
  );
  f.setActiveEmail("someone.else@example.test");
  assert.throws(
    () =>
      api.createExpenseGroup({
        name: "Private",
        requestId: "unauthorized_group_request",
      }),
    /private/,
  );
});

test("expense groups use configured lookup coordinates and expand master/summary capacity", () => {
  const f = fixture({
    apply(c) {
      c.layout.lookup.trips = 10;
      c.groupSummarySheet = "Projects {year}";
    },
  });
  const lookup = f.sheets[f.resolve(f.config.lookupSheets.expense)];
  const column = f.config.layout.lookup.trips;
  lookup.cells[lookup.cells.length - 1][column - 1] = "Last prepared group";
  const summary = f.sheets[f.resolve(f.config.groupSummarySheet)];
  summary.cells = Array.from({ length: 8 }, () => Array(6).fill(""));
  f.context.createExpenseGroup({
    name: "Construction",
    requestId: "expanded_group_request",
  });
  assert.equal(lookup.getMaxRows(), 31);
  assert.equal(lookup.cells[30][column - 1], "Construction");
  assert.ok(summary.getMaxRows() >= 50);
  assert.ok(summary.getMaxColumns() >= 10);
});

test("Manage owns group creation and confirmed removal clears tags while keeping expenses", async () => {
  const f = fixture();
  const elements = new Map();
  const element = (selector) => {
    if (!elements.has(selector))
      elements.set(selector, {
        value: selector === "#entryType" ? "expense" : "",
        innerHTML: "",
        textContent: "",
        classList: { add() {}, remove() {}, toggle() {} },
        addEventListener(type, handler) {
          this["on" + type] = handler;
        },
        setAttribute(name, value) {
          this[name] = value;
        },
        focus() {},
        click() {
          this.onclick?.();
        },
      });
    return elements.get(selector);
  };
  let choiceButtons = [];
  const runner = {
    withSuccessHandler(handler) {
      this.success = handler;
      return this;
    },
    withFailureHandler(handler) {
      this.failure = handler;
      return this;
    },
    getData() {
      this.success(JSON.parse(JSON.stringify(f.context.getData())));
    },
    createExpenseGroup(input) {
      try {
        this.success(
          JSON.parse(JSON.stringify(f.context.createExpenseGroup(input))),
        );
      } catch (error) {
        this.failure(error);
      }
    },
    manageChoice(input) {
      try { this.success(f.context.manageChoice(input)); }
      catch (error) { this.failure(error); }
    },
    addTransaction(input) {
      try {
        this.success(addSavedTransaction(f.context, input));
      } catch (error) {
        this.failure(error);
      }
    },
  };
  const google = { script: { run: runner } };
  const browser = vm.createContext({
    console,
    Intl,
    Date,
    crypto,
    setTimeout: () => 0,
    google,
    window: { google },
    document: {
      querySelector: element,
      querySelectorAll(selector) {
        if (selector !== "[data-manage-choice]") return [];
        choiceButtons = Array.from(element("#content").innerHTML.matchAll(/data-manage-choice="([^"]+)"/g),
          match => ({ dataset: { manageChoice: match[1].replaceAll("&quot;", '"') } }));
        return choiceButtons;
      },
      addEventListener() {},
    },
  });
  vm.runInContext(browserSource, browser);
  await new Promise((resolve) => setImmediate(resolve));
  vm.runInContext('navigate("trips")', browser);
  assert.equal(element("#breadcrumb").textContent, "Dashboards");
  assert.match(element("#content").innerHTML, /Manage groups/);
  assert.doesNotMatch(element("#content").innerHTML, /New group/);
  element("#manageGroupsButton").onclick();
  assert.equal(vm.runInContext("state.view", browser), "payments");
  assert.equal(vm.runInContext("state.manageSection", browser), "groups");
  assert.match(element("#content").innerHTML, /Saved expense groups/);
  element("#addExpenseGroup").onclick();
  element("#groupName").value = "Wedding";
  await element("#groupForm").onsubmit({ preventDefault() {} });
  assert.ok(f.context.getData().trips.includes("Wedding"));
  assert.match(element("#content").innerHTML, /Wedding/);
  vm.runInContext('navigate("trips"); state.trip = "Wedding"; render()', browser);
  element("#addGroupExpense").onclick();
  assert.equal(element("#entryTrip").value, "Wedding");
  assert.equal(element("#entryDate").value, "");
  assert.doesNotMatch(element("#modalContainer").innerHTML, /newEntryGroup|inlineGroup/);
  assert.match(element("#modalContainer").innerHTML, /Manage → Expense groups/);
  element("#entryDate").value = "2026-10-14";
  element("#entryDescription").value = "Known item";
  element("#entryAmount").value = "88";
  element("#entryCategory").value = "Food";
  element("#entryPaymentMethod").value = "Cash";
  await element("#entryForm").onsubmit({ preventDefault() {} });
  const saved = f.context.getData().transactions.find(t => t.amount === 88);
  assert.equal(saved.trip, "Wedding");
  assert.equal(saved.amount, 88);
  vm.runInContext('state.manageSection="groups"; navigate("payments")', browser);
  const remove = () => choiceButtons.find(button => { const choice = JSON.parse(button.dataset.manageChoice); return choice.name === "Wedding" && choice.action === "remove"; }).onclick();
  remove();
  assert.match(element("#modalContainer").innerHTML, /Confirm removal/);
  element("#cancelManageChoice").onclick();
  assert.ok(f.context.getData().trips.includes("Wedding"));
  remove();
  await element("#manageChoiceForm").onsubmit({ preventDefault() {} });
  assert.equal(f.context.getData().trips.includes("Wedding"), false);
  assert.equal(f.context.getData().transactions.find(t => t.amount === 88).trip, "");
  browser.saved = JSON.parse(JSON.stringify(f.context.getData().transactions.find(t => t.amount === 88)));
  vm.runInContext("openEntry(saved)", browser);
  assert.equal(element("#entryTrip").value, "");
  vm.runInContext("openEntry()", browser);
  assert.doesNotMatch(element("#entryTrip").innerHTML, /Wedding/);
});

test("payment account deletion clears only the matching detail and re-adding does not restore it", () => {
  const f = fixture(),
    api = f.context,
    c = f.config.layout.journal;
  api.getData();
  assert.equal(f.expense.cells[0][c.paymentMethod - 1], "Payment method");
  let n = 0;
  const manage = (action, method, name) =>
    api.managePaymentOption({
      action,
      method,
      name,
      requestId: `payment_option_${++n}`,
    });
  for (const [method, name] of [
    ["Bank transfer", "SBI Savings"],
    ["Card", "HDFC Card"],
    ["UPI", "Google Pay"],
  ]) {
    manage("add", method, name);
    manage("add", method, name.toUpperCase());
    assert.equal(api.getData().paymentOptions[method].length, 1);
  }
  const payload = {
    type: "expense",
    description: "Known item",
    amount: "90",
    date: "2026-10-14",
    category: "Food",
    paymentMethod: "Bank transfer",
    paymentDetail: "SBI Savings",
  };
  addSavedTransaction(api, { ...payload, requestId: "bank_payment_transaction" });
  const bank = api.getData().transactions.find((t) => t.amount === 90);
  assert.equal(bank.paymentDetail, "SBI Savings");
  const before = JSON.stringify(f.expense.cells);
  const master = f.sheets[f.config.paymentMethodsSheet];
  const masterRowsBefore = master.getMaxRows();
  const removeRequest = {
    action: "remove",
    method: "Bank transfer",
    name: "SBI Savings",
    requestId: "delete_payment_master_row",
  };
  api.managePaymentOption(removeRequest);
  assert.equal(master.getMaxRows(), masterRowsBefore - 1);
  assert.equal(
    master.cells.some((row) => row[1] === "SBI Savings"),
    false,
  );
  const afterRemoval = JSON.stringify(master.cells);
  api.managePaymentOption(removeRequest); // Retrying must not delete a shifted neighbour.
  assert.equal(JSON.stringify(master.cells), afterRemoval);
  const expected = JSON.parse(before);
  expected[bank.row - 1][c.paymentDetail - 1] = "";
  assert.equal(JSON.stringify(f.expense.cells), JSON.stringify(expected));
  assert.equal(api.getData().paymentOptions["Bank transfer"].length, 0);
  assert.throws(() => api.updateTransaction({ ...payload, row: bank.row,
    fingerprint: bank.fingerprint, amount: "91", requestId: "reject_stale_removed_payment" }), /changed/);
  assert.equal(api.getData().transactions.find(t => t.row === bank.row).paymentDetail, "");
  assert.throws(
    () =>
      addSavedTransaction(api, { ...payload, requestId: "reject_archived_payment" }),
    /available payment account \/ app/,
  );
  manage("add", "Bank transfer", "SBI Savings");
  assert.equal(api.getData().paymentOptions["Bank transfer"][0], "SBI Savings");
  assert.equal(api.getData().transactions.find(t => t.row === bank.row).paymentDetail, "");
  for (const method of ["Card", "UPI", "Cash"]) {
    const detail = method === "Card" ? "HDFC Card" : "Google Pay";
    addSavedTransaction(api, {
      ...payload,
      paymentMethod: method,
      paymentDetail: detail,
      requestId: `add_payment_${method}`,
    });
    const entry = api
      .getData()
      .transactions.find((t) => t.paymentMethod === method);
    assert.equal(entry.paymentDetail, method === "Cash" ? "" : detail);
  }
  addSavedTransaction(api, {
    ...payload,
    paymentMethod: "",
    paymentDetail: "",
    requestId: "empty_payment_method",
  });
  assert.throws(
    () =>
      addSavedTransaction(api, {
        ...payload,
        paymentMethod: "UPI",
        paymentDetail: "Unavailable app",
        requestId: "invalid_upi_app_name",
      }),
    /available payment account \/ app/,
  );
  assert.throws(
    () => manage("add", "Cash", "Wallet"),
    /Choose an available payment method/,
  );
  assert.throws(() => manage("add", "Card", " "), /enter an account \/ app name/);
  const current = api.getData().transactions.find((t) => t.row === bank.row);
  f.expense.cells[bank.row - 1][c.paymentDetail - 1] = "Changed directly";
  assert.throws(
    () =>
      api.deleteTransaction({
        ...current,
        confirmed: true,
        requestId: "stale_payment_delete",
      }),
    /changed in the sheet/,
  );
  manage("add", "Card", "=SUM(A1:A9)");
  assert.ok(api.getData().paymentOptions.Card.includes("=SUM(A1:A9)"));
});

test("payment UI manages optional accounts/apps without losing transaction fields", async () => {
  const f = fixture(),
    elements = new Map();
  const element = (selector) => {
    if (!elements.has(selector))
      elements.set(selector, {
        value: selector === "#entryType" ? "expense" : "",
        innerHTML: "",
        textContent: "",
        classList: { add() {}, remove() {}, toggle() {} },
        addEventListener() {},
        setAttribute(name, value) {
          this[name] = value;
        },
        focus() {},
        click() {
          return this.onclick?.();
        },
      });
    return elements.get(selector);
  };
  let removeButtons = [];
  const runner = {
    withSuccessHandler(fn) {
      this.success = fn;
      return this;
    },
    withFailureHandler(fn) {
      this.failure = fn;
      return this;
    },
  };
  for (const name of [
    "getData",
    "managePaymentOption",
    "manageChoice",
    "addPaymentType",
    "addTransaction",
    "updateTransaction",
    "getSubmissionStatus",
  ])
    runner[name] = function (input) {
      try {
        this.success(JSON.parse(JSON.stringify(f.context[name](input))));
      } catch (error) {
        this.failure(error);
      }
    };
  const google = { script: { run: runner } };
  const browser = vm.createContext({
    console,
    Intl,
    Date,
    crypto,
    setTimeout: () => 0,
    google,
    window: { google },
    document: {
      querySelector: element,
      addEventListener() {},
      querySelectorAll(selector) {
        if (selector !== "[data-manage-choice]") return [];
        removeButtons = Array.from(element("#content").innerHTML.matchAll(/data-manage-choice="([^"]+)"/g),
          m => ({ dataset: { manageChoice: m[1].replaceAll("&quot;", '\"') } }));
        return removeButtons;
      },
    },
  });
  vm.runInContext(browserSource, browser);
  await new Promise((resolve) => setImmediate(resolve));
  vm.runInContext(
    'state.manageSection = "payments"; navigate("payments")',
    browser,
  );
  assert.equal(element("#monthSelect").hidden, true);
  element("#addManagePaymentMethod").onclick();
  element("#managePaymentTypeName").value = "Wallet";
  await element("#manageSavePaymentType").onclick();
  assert.equal(vm.runInContext("state.paymentOptionType", browser), "Wallet");
  assert.match(element("#content").innerHTML, /<h2>Wallet<\/h2>/);
  assert.ok(f.context.getData().config.paymentMethods.includes("Wallet"));
  for (const [method, name] of [
    ["Bank transfer", "Savings"],
    ["Card", "Visa"],
    ["UPI", "PhonePe"],
  ]) {
    element("#addManagePaymentAccount").onclick();
    element("#paymentOptionType").value = method;
    element("#paymentOptionType").onchange({ target: { value: method } });
    element("#paymentOptionName").value = name;
    await element("#paymentOptionForm").onsubmit({ preventDefault() {} });
    assert.ok(f.context.getData().paymentOptions[method].includes(name));
    assert.equal(element("#paymentOptionType").value, method);
    assert.equal(vm.runInContext("state.paymentOptionType", browser), method);
    assert.match(element("#content").innerHTML, /Add account \/ app/);
  }
  vm.runInContext('navigate("transactions"); openEntry()', browser);
  assert.doesNotMatch(
    element("#modalContainer").innerHTML,
    /id="entryPaymentMethod" required/,
  );
  assert.equal(element("#entryPaymentMethod").required, false);
  element("#entryDescription").value = "Unsubmitted purchase";
  element("#entryAmount").value = "234";
  assert.doesNotMatch(element("#modalContainer").innerHTML, /id="(?:newEntryPaymentType|newPaymentName|inlinePayment)"/);
  assert.equal(element("#entryDescription").value, "Unsubmitted purchase");
  assert.equal(element("#entryAmount").value, "234");
  for (const [method, label, name] of [
    ["Bank transfer", "Payment account / app", "Savings"],
    ["Card", "Payment account / app", "Visa"],
    ["UPI", "Payment account / app", "PhonePe"],
  ]) {
    element("#entryPaymentMethod").value = method;
    element("#entryPaymentMethod").onchange();
    assert.equal(element("#paymentDetailField").hidden, false);
    assert.equal(element("#entryPaymentDetail").required, false);
    assert.equal(element("#paymentDetailLabel").textContent, label + " (optional)");
    assert.match(element("#entryPaymentDetail").innerHTML, new RegExp(name));
    assert.equal(element("#entryPaymentDetail").value, "");
  }
  element("#entryType").value = "income";
  element("#entryType").onchange();
  assert.equal(element("#paymentMethodField").hidden, true);
  assert.equal(element("#paymentDetailField").hidden, true);
  assert.equal(element("#entryPaymentMethod").required, false);
  assert.equal(element("#entryPaymentDetail").required, false);
  assert.match(element("#modalContainer").innerHTML, /entryDescriptionTrigger/);
  element("#entryType").value = "expense";
  element("#entryType").onchange();
  assert.equal(element("#paymentMethodField").hidden, false);
  assert.equal(element("#entryPaymentMethod").required, false);
  element("#entryPaymentMethod").value = "UPI";
  element("#entryPaymentMethod").onchange();
  assert.match(element("#modalContainer").innerHTML, /entryDescriptionTrigger/);
  element("#entryCategory").value = "";
  element("#entryDescription").value = "known item";
  element("#entryDescription").oninput();
  assert.equal(element("#entryCategory").value, "Food");
  element("#entryDescription").value = "Known item";
  element("#entryDate").value = "2026-10-14";
  element("#entryAmount").value = "135";
  element("#entryCategory").value = "Food";
  // New reusable names are created in Manage before selecting them in the form.
  await f.context.managePaymentOption({ action: "add", method: "UPI", name: "Google Pay", requestId: "manage_added_test_app" });
  await vm.runInContext("refresh()", browser);
  element("#entryPaymentMethod").value = "UPI";
  element("#entryPaymentMethod").onchange();
  element("#entryPaymentDetail").value = "Google Pay";
  assert.equal(element("#entryPaymentDetail").value, "Google Pay");
  assert.equal(element("#entryAmount").value, "135");
  assert.equal(element("#entryDate").value, "2026-10-14");
  await element("#entryForm").onsubmit({ preventDefault() {} });
  await new Promise(resolve => setImmediate(resolve));
  let entry = f.context.getData().transactions.find((t) => t.amount === 135);
  assert.equal(entry.paymentMethod, "UPI");
  assert.equal(entry.paymentDetail, "Google Pay");
  addSavedTransaction(f.context, {
    type: "investment",
    description: "Paid investment",
    amount: "246",
    date: "2026-10-14",
    paymentMethod: "UPI",
    paymentDetail: "Google Pay",
    requestId: "investment_upi_visibility",
  });
  await vm.runInContext("refresh()", browser);
  for (const view of ["overview", "transactions"]) {
    vm.runInContext(
      `state.month = 9; navigate(${JSON.stringify(view)})`,
      browser,
    );
    assert.match(element("#content").innerHTML, /Google Pay/);
  }
  vm.runInContext(
    'state.manageSection = "payments"; navigate("payments")',
    browser,
  );
  await removeButtons
    .find((b) => {
      const choice = JSON.parse(b.dataset.manageChoice);
      return choice.kind === "paymentName" && choice.name === "Google Pay" && choice.action === "remove";
    }).onclick();
  assert.ok(f.context.getData().paymentOptions.UPI.includes("Google Pay"));
  await element("#manageChoiceForm").onsubmit({ preventDefault() {} });
  assert.equal(
    f.context.getData().paymentOptions.UPI.includes("Google Pay"),
    false,
  );
  for (const view of ["overview", "transactions"]) {
    vm.runInContext(
      `state.month = 9; navigate(${JSON.stringify(view)})`,
      browser,
    );
    assert.doesNotMatch(element("#content").innerHTML, /Google Pay/);
    assert.match(
      element("#content").innerHTML,
      /id="(?:overview-[^"]+-)?transaction-[^"]+-detail"><span class="mobile-field-label">Payment account \/ app<\/span><\/td>/,
    );
    if (view === "transactions") assert.match(element("#content").innerHTML,
      /Payment method<\/span>UPI<\/td>/);
  }
  browser.entry = JSON.parse(JSON.stringify(f.context.getData().transactions.find(t => t.amount === 135)));
  vm.runInContext("openEntry(entry)", browser);
  assert.equal(element("#entryPaymentMethod").value, "UPI");
  assert.equal(element("#entryPaymentDetail").value, "");
  assert.doesNotMatch(element("#entryPaymentDetail").innerHTML, /Google Pay/);
  assert.match(element("#entryPaymentDetail").innerHTML, /PhonePe/);
  element("#entryPaymentMethod").value = "Cash";
  element("#entryPaymentMethod").onchange();
  assert.equal(element("#paymentDetailField").hidden, true);
  assert.equal(element("#entryPaymentDetail").required, false);
  assert.equal(element("#entryPaymentDetail").value, "");
  await element("#entryForm").onsubmit({ preventDefault() {} });
  entry = f.context.getData().transactions.find((t) => t.amount === 135);
  assert.equal(entry.paymentMethod, "Cash");
  assert.equal(entry.paymentDetail, "");
  vm.runInContext('state.month = 9; navigate("transactions")', browser);
  assert.match(element("#content").innerHTML, /Payment method/);
  assert.match(element("#content").innerHTML, /Cash/);
  vm.runInContext('navigate("transactions"); openEntry()', browser);
  element("#entryType").value = "investment";
  element("#entryType").onchange();
  element("#entryDate").value = "2026-10-15";
  element("#entryDescription").value = "Known item";
  element("#entryAmount").value = "200";
  element("#entryPaymentMethod").value = "Cash";
  await element("#entryForm").onsubmit({ preventDefault() {} });
  await new Promise(resolve => setImmediate(resolve));
  assert.match(
    element("#celebrationContainer").innerHTML,
    /Future you says thanks/,
  );
  assert.match(element("#celebrationContainer").innerHTML, /200/);
  element("#celebrationContainer").innerHTML = "";
  browser.investment = JSON.parse(
    JSON.stringify(
      f.context
        .getData()
        .transactions.find((t) => t.type === "investment" && t.amount === 200),
    ),
  );
  vm.runInContext("openEntry(investment)", browser);
  element("#entryAmount").value = "300";
  await element("#entryForm").onsubmit({ preventDefault() {} });
  assert.equal(element("#celebrationContainer").innerHTML, "");
  vm.runInContext("openEntry()", browser);
  element("#entryType").value = "investment";
  element("#entryType").onchange();
  element("#entryDate").value = "";
  element("#entryDescription").value = "Known item";
  element("#entryAmount").value = "100";
  element("#entryPaymentMethod").value = "Cash";
  await element("#entryForm").onsubmit({ preventDefault() {} });
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(element("#celebrationContainer").innerHTML, "");
  assert.match(vm.runInContext('transactionSaves.find(job => job.status === "failed").error', browser), /Choose a valid date/);
});

test("payment storage expands trimmed journals without moving existing cells and works in every journal", () => {
  const f = fixture(),
    api = f.context,
    c = f.config.layout.journal;
  const snapshots = {};
  for (const type of ["expense", "income", "investment"]) {
    const sheet = f.sheets[f.resolve(f.config.sheets[type])];
    sheet.cells.forEach((row) => row.splice(21));
    snapshots[type] = JSON.stringify(sheet.cells);
  }
  api.getData();
  for (const type of ["expense", "income", "investment"]) {
    const sheet = f.sheets[f.resolve(f.config.sheets[type])];
    assert.equal(sheet.getMaxColumns(), 23);
    assert.equal(
      JSON.stringify(sheet.cells.map((row) => row.slice(0, 21))),
      snapshots[type],
    );
    const result = addSavedTransaction(api, {
      type,
      description: "Paid in cash " + type,
      amount: "25",
      date: "2026-10-15",
      category: type === "investment" ? "Investments" : "Food",
      paymentMethod: "Cash",
      paymentDetail: "",
      requestId: `cash_journal_${type}`,
    });
    assert.equal(
      sheet.cells[result.row - 1][c.paymentMethod - 1],
      type === "income" ? "" : "Cash",
    );
    assert.equal(sheet.cells[result.row - 1][c.paymentDetail - 1], "");
  }
  const after = JSON.stringify(f.expense.cells);
  api.getData();
  assert.equal(JSON.stringify(f.expense.cells), after);
});

test("shared activity status covers initial load, chained refresh, overlap, failure, and stale timers", async () => {
  const f = fixture(),
    elements = new Map(),
    requests = [],
    timers = [];
  const element = (selector) => {
    if (!elements.has(selector))
      elements.set(selector, {
        value: "",
        innerHTML: "",
        textContent: "",
        classList: { add() {}, remove() {}, toggle() {} },
        addEventListener() {},
        setAttribute(name, value) {
          this[name] = value;
        },
        focus() {},
      });
    return elements.get(selector);
  };
  const google = {
    script: {
      get run() {
        const request = {};
        return {
          withSuccessHandler(fn) {
            request.success = fn;
            return this;
          },
          withFailureHandler(fn) {
            request.failure = fn;
            return this;
          },
          getData() {
            request.name = "getData";
            requests.push(request);
          },
          addTransaction() {
            request.name = "addTransaction";
            requests.push(request);
          },
          deleteTransaction() {
            request.name = "deleteTransaction";
            requests.push(request);
          },
        };
      },
    },
  };
  const browser = vm.createContext({
    Intl,
    Date,
    crypto,
    google,
    window: { google },
    setTimeout(fn, delay) {
      timers.push({ fn, delay });
      return timers.length;
    },
    document: {
      querySelector: element,
      querySelectorAll: () => [],
      addEventListener() {},
    },
  });
  const flush = () => new Promise((resolve) => setImmediate(resolve));
  const runTimer = (delay) => {
    const index = timers.findIndex((timer) => timer.delay === delay);
    assert.notEqual(index, -1, `Expected a ${delay}ms timer`);
    timers.splice(index, 1)[0].fn();
  };
  const snapshot = () => JSON.parse(JSON.stringify(f.context.getData()));
  vm.runInContext(browserSource, browser);
  assert.equal(requests[0].name, "getData");
  assert.match(element("#activityContainer").innerHTML, /In progress/);
  requests.shift().success(snapshot());
  await flush();
  runTimer(150);
  assert.match(element("#activityContainer").innerHTML, /Completed/);

  vm.runInContext(
    'var work = (async () => { await rpc("addTransaction", {}); await refresh(); })()',
    browser,
  );
  assert.match(element("#activityContainer").innerHTML, /In progress/);
  // An old completion's hide timer must never hide a newer operation.
  runTimer(3000);
  assert.match(element("#activityContainer").innerHTML, /In progress/);
  requests.shift().success({ ok: true });
  await flush();
  assert.equal(requests[0].name, "getData");
  runTimer(150); // Save finished, but its follow-up refresh is still pending.
  assert.match(element("#activityContainer").innerHTML, /In progress/);
  requests.shift().success(snapshot());
  await browser.work;
  runTimer(150);
  assert.match(element("#activityContainer").innerHTML, /Completed/);

  vm.runInContext(
    'var first = rpc("deleteTransaction", {}); var second = rpc("addTransaction", {}).catch(() => {});',
    browser,
  );
  requests.shift().success({ ok: true });
  await browser.first;
  assert.match(element("#activityContainer").innerHTML, /In progress/);
  runTimer(3000);
  assert.match(element("#activityContainer").innerHTML, /In progress/);
  requests.shift().failure({ message: "Request failed" });
  await browser.second;
  runTimer(150);
  assert.match(element("#activityContainer").innerHTML, /Couldn’t complete/);
  assert.doesNotMatch(
    element("#activityContainer").innerHTML,
    /Completed|In progress/,
  );
  runTimer(3000);
  assert.equal(element("#activityContainer").innerHTML, "");

  vm.runInContext("var invalidRefresh = refresh()", browser);
  requests.shift().success({ transactions: null });
  await browser.invalidRefresh;
  runTimer(150);
  assert.match(element("#activityContainer").innerHTML, /Couldn’t complete/);
  assert.match(element("#toastContainer").innerHTML, /unexpected response/);
});

test("Kashlo cash-flow states reflect records without monthly checkpoints", () => {
  const f = fixture();
  const browser = vm.createContext({
    Intl,
    Date,
    crypto,
    document: {
      querySelector: () => ({ classList: { toggle() {} }, setAttribute() {} }),
      querySelectorAll: () => [],
      addEventListener() {},
    },
  });
  vm.runInContext(
    browserSource.replace(/render\(\);\s*refresh\(\);\s*$/, ""),
    browser,
  );
  browser.data = JSON.parse(JSON.stringify(f.context.getData()));
  vm.runInContext("state.data = data; state.month = 0", browser);
  assert.match(vm.runInContext("overview()", browser), /flow-vault shortfall/);
  assert.doesNotMatch(vm.runInContext("overview()", browser), /Monthly checkpoints|checkpoint-ring|REAL MOMENTUM/);
  vm.runInContext(
    `state.data.transactions.push(
    {type:"income", date:"2026-01-05", description:"Salary", amount:1000, row:2, issues:[]},
    {type:"investment", date:"2026-01-05", description:"Savings", amount:100, row:2, issues:[]}
  ); state.data.monthStatus[0] = "Complete"`,
    browser,
  );
  const before = vm.runInContext("JSON.stringify(state.data)", browser);
  assert.match(vm.runInContext("overview()", browser), /flow-vault positive/);

  assert.equal(vm.runInContext("JSON.stringify(state.data)", browser), before);
  assert.match(
    vm.runInContext("transactions()", browser),
    /<th>Expense group/,
  );
  vm.runInContext("state.month = 1", browser);
  assert.match(vm.runInContext("overview()", browser), /flow-vault neutral/);

  vm.runInContext("state.data = null", browser);
  assert.match(
    vm.runInContext("overview()", browser),
    /Waiting for your sheet/,
  );
});

test("legacy No payment rows are deleted bottom-up and a header-only master sheet stays usable", () => {
  const f = fixture(),
    api = f.context;
  api.getData();
  const master = f.sheets[f.config.paymentMethodsSheet];
  master.cells.splice(6);
  const entries = [
    ["Bank transfer", "Super Money", "No"],
    ["Bank transfer", "SBI", "Yes"],
    ["UPI", "Super Money", "No"],
    ["Card", "Old card", " no "],
    ["UPI", "PhonePe", "Yes"],
  ];
  entries.forEach((values, i) =>
    values.forEach((value, j) => (master.cells[i + 1][j] = value)),
  );
  const journalBefore = JSON.stringify(f.expense.cells);
  const result = api.getData();
  assert.equal(master.getMaxRows(), 3);
  assert.equal(master.cells[0][0], "Payment method");
  assert.equal(master.cells[1][1], "SBI");
  assert.equal(master.cells[2][1], "PhonePe");
  assert.equal(result.paymentOptions["Bank transfer"][0], "SBI");
  assert.equal(result.paymentOptions.UPI[0], "PhonePe");
  assert.equal(JSON.stringify(f.expense.cells), journalBefore);
  for (const [method, name] of [
    ["Bank transfer", "SBI"],
    ["UPI", "PhonePe"],
  ])
    api.managePaymentOption({
      action: "remove",
      method,
      name,
      requestId: `delete_last_${name}`,
    });
  assert.equal(master.getMaxRows(), 1);
  assert.equal(api.getData().paymentOptions.UPI.length, 0);
  api.managePaymentOption({
    action: "add",
    method: "Card",
    name: "New card",
    requestId: "add_after_last_deleted",
  });
  assert.equal(master.getMaxRows(), 2);
  assert.equal(master.cells[1][1], "New card");
  assert.equal(master.cells[1][2], "Yes");
});

test("Dashboards nests the existing groups and calculates spending comparisons and cash flow", () => {
  const f = fixture(),
    elements = new Map();
  let buttons = [];
  const element = (selector) => {
    if (!elements.has(selector))
      elements.set(selector, {
        innerHTML: "",
        value: "",
        classList: { add() {}, remove() {}, toggle() {} },
        addEventListener() {},
        setAttribute() {},
      });
    return elements.get(selector);
  };
  const browser = vm.createContext({
    Intl,
    Date,
    crypto,
    document: {
      querySelector: element,
      querySelectorAll(selector) {
        if (selector !== "[data-dashboard]") return [];
        buttons = Array.from(
          element("#content").innerHTML.matchAll(/data-dashboard="([^"]+)"/g),
          (match) => ({ dataset: { dashboard: match[1] } }),
        );
        return buttons;
      },
      addEventListener() {},
    },
  });
  vm.runInContext(
    browserSource.replace(/render\(\);\s*refresh\(\);\s*$/, ""),
    browser,
  );
  browser.data = JSON.parse(JSON.stringify(f.context.getData()));
  vm.runInContext(
    'state.data = data; state.month = 0; navigate("dashboards")',
    browser,
  );
  assert.equal(element("#breadcrumb").textContent, "Dashboards");
  assert.equal(element("#monthSelect").hidden, true);
  assert.equal(buttons.length, 3);
  assert.ok(vm.runInContext("dashboards().endsWith(trips())", browser));
  buttons.find((b) => b.dataset.dashboard === "spending").onclick();
  assert.equal(element("#monthSelect").hidden, false);
  assert.match(element("#content").innerHTML, /December 2025/);
  assert.match(element("#content").innerHTML, /No repeated descriptions/);
  vm.runInContext(
    `state.data.transactions.push(
    {type:"expense",description:"Known item",amount:30,date:"2026-01-05",category:"Food",row:3,issues:[]},
    {type:"expense",description:"February item",amount:100,date:"2026-02-02",category:"Food",row:4,issues:[]},
    {type:"income",description:"Salary",amount:200,date:"2026-02-01",row:2,issues:[]},
    {type:"investment",description:"Savings",amount:50,date:"2026-02-02",row:2,issues:[]}
  ); render()`,
    browser,
  );
  assert.match(element("#content").innerHTML, /Known item/);
  assert.match(element("#content").innerHTML, /<td>2<\/td>/);
  vm.runInContext("state.month = 1; render()", browser);
  assert.match(element("#content").innerHTML, /Up 25.0% compared with January/);
  buttons.find((b) => b.dataset.dashboard === "cashflow").onclick();
  assert.equal(element("#monthSelect").hidden, false);
  assert.match(element("#content").innerHTML, /Month by month/);
  assert.match(element("#content").innerHTML, /₹50.00/);
  assert.match(element("#content").innerHTML, /style="color:var\(--red\)"/);
  buttons.find((b) => b.dataset.dashboard === "groups").onclick();
  assert.equal(element("#monthSelect").hidden, true);
  assert.ok(vm.runInContext("dashboards().endsWith(trips())", browser));
});

test("income saves without payment metadata and expenses can leave payment optional", () => {
  const f = fixture(),
    api = f.context;
  api.getData();
  const payload = {
    type: "income",
    description: "Income source",
    amount: "500",
    date: "2026-10-15",
    category: "Food",
  };
  const saved = addSavedTransaction(api, {
    ...payload,
    requestId: "income_without_payment",
  });
  let entry = api.getData().transactions.find((t) => t.type === "income");
  assert.equal(entry.paymentMethod, "");
  assert.equal(entry.paymentDetail, "");
  api.updateTransaction({
    ...payload,
    row: saved.row,
    fingerprint: entry.fingerprint,
    amount: "600",
    paymentMethod: "UPI",
    paymentDetail: "Old app",
    requestId: "income_clears_payment",
  });
  entry = api.getData().transactions.find((t) => t.type === "income");
  assert.equal(entry.amount, 600);
  assert.equal(entry.paymentMethod, "");
  assert.equal(entry.paymentDetail, "");
  addSavedTransaction(api, {
    ...payload,
    type: "expense",
    description: "Optional payment expense",
    paymentMethod: "",
    paymentDetail: "",
    requestId: "expense_optional_payment",
  });
  assert.ok(
    api
      .getData()
      .transactions.some(
        (t) =>
          t.type === "expense" &&
          t.description === "Optional payment expense" &&
          t.paymentMethod === "",
      ),
  );
});

test("saved investment descriptions stay separate and sorted without moving adjacent lists", () => {
  const f = fixture(),
    api = f.context,
    c = f.config.layout.lookup;
  const expense = f.sheets[f.config.lookupSheets.expense],
    investment = f.sheets[f.config.lookupSheets.investment];
  const oldExpense = JSON.stringify(expense.cells);
  investment.cells[c.firstDataRow - 1][c.description - 1] = "Zeta fund";
  investment.cells[c.firstDataRow][c.description - 1] = "Alpha fund";
  investment.cells[c.firstDataRow][c.category - 1] =
    f.config.categories.investment;
  const optionsBefore = investment.cells.map((r) => r[c.categoryOptions - 1]);
  const groupsBefore = investment.cells.map((r) => r[c.trips - 1]);
  const payload = {
    type: "investment",
    description: "Beta fund",
    amount: "250",
    date: "2026-10-16",
    paymentMethod: "Cash",
  };
  addSavedTransaction(api, { ...payload, requestId: "learn_investment_beta" });
  assert.deepEqual(
    api
      .getData()
      .mappings.investment.map((r) => r.description)
      .join(","),
    "Alpha fund,Beta fund,Zeta fund",
  );
  assert.equal(JSON.stringify(expense.cells), oldExpense);
  assert.deepEqual(
    investment.cells.map((r) => r[c.categoryOptions - 1]),
    optionsBefore,
  );
  assert.deepEqual(
    investment.cells.map((r) => r[c.trips - 1]),
    groupsBefore,
  );
  addSavedTransaction(api, { ...payload, requestId: "reuse_investment_beta" });
  assert.equal(
    api
      .getData()
      .mappings.investment.filter((r) => r.description === "Beta fund").length,
    1,
  );
});

test("legacy aliases cannot create new transactions until saved in Manage", () => {
  const f = fixture(), api = f.context;
  const alias = (f.sheets[f.config.legacyItemAliasesSheet] = new Sheet());
  alias.cells[1][0] = "Old fictional label";
  assert.throws(() => api.addTransaction({ type: "expense", description: "Old fictional label", category: "Food", amount: 30,
    date: "2026-10-16", requestId: "legacy_unsaved_description" }), /Choose a saved description/);
  assert.equal(api.getData().transactions.length, 1);
  assert.equal(f.properties["request:legacy_unsaved_description"], undefined);
});

test("Manage adds journal-specific choices, rejects remapping, and preserves adjacent data", () => {
  const f = fixture(),
    api = f.context,
    c = f.config.layout.lookup;
  api.getData(); // Initialize payment headers before checking that Manage preserves journals.
  const journalsBefore = Object.values(f.config.sheets).map((name) =>
    JSON.stringify(f.sheets[f.resolve(name)].cells),
  );
  for (const type of ["expense", "income", "investment"]) {
    const sheet = f.sheets[f.config.lookupSheets[type]],
      groupBefore = sheet.cells.map((r) => r[c.trips - 1]);
    const request = {
      kind: "description",
      type,
      name: "  New choice " + type + "  ",
      category: type === "investment" ? "Investments" : "Food",
      requestId: "manage_description_" + type,
    };
    assert.equal(api.addLookupOption(request).created, true);
    assert.equal(api.addLookupOption(request).created, true); // Cached receipt, no second write.
    const data = api.getData();
    assert.equal(
      data.mappings[type].filter((r) => r.description === "New choice " + type).length,
      1,
    );
    assert.deepEqual(
      sheet.cells.map((r) => r[c.trips - 1]),
      groupBefore,
    );
    assert.equal(
      api.addLookupOption({
        ...request,
        name: "new CHOICE " + type,
        requestId: "manage_duplicate_" + type,
      }).created,
      false,
    );
  }
  assert.deepEqual(
    Object.values(f.config.sheets).map((name) =>
      JSON.stringify(f.sheets[f.resolve(name)].cells),
    ),
    journalsBefore,
  );
  const category = {
    kind: "category",
    type: "income",
    name: " Freelance ",
    requestId: "manage_income_category",
  };
  assert.equal(api.addLookupOption(category).created, true);
  assert.equal(
    api.addLookupOption({
      ...category,
      name: "FREELANCE",
      requestId: "manage_existing_category",
    }).created,
    false,
  );
  assert.equal(api.getData().categories.expense.includes("Freelance"), false);
  assert.equal(
    api.getData().categories.income.filter((v) => v === "Freelance").length,
    1,
  );
  api.addLookupOption({
    kind: "description",
    type: "income",
    name: "Design work",
    category: "freelance",
    requestId: "manage_canonical_category",
  });
  assert.equal(
    api.getData().mappings.income.find((r) => r.description === "Design work")
      .category,
    "Freelance",
  );
  api.addLookupOption({
    kind: "description",
    type: "expense",
    name: "Books",
    newCategory: "Education",
    requestId: "manage_inline_category",
  });
  assert.ok(api.getData().categories.expense.includes("Education"));
  assert.equal(
    api.getData().mappings.expense.find((r) => r.description === "Books")
      .category,
    "Education",
  );
  assert.throws(
    () =>
      api.addLookupOption({
        kind: "description",
        type: "expense",
        name: "Known item",
        category: "Education",
        requestId: "manage_conflicting_category",
      }),
    /different category/,
  );
  assert.throws(
    () =>
      api.addLookupOption({
        kind: "description",
        type: "income",
        name: "Invalid",
        category: "Unknown",
        requestId: "manage_invalid_category",
      }),
    /valid category/,
  );
  assert.equal(api.addLookupOption({ kind: "category", type: "investment", name: "Stocks",
    requestId: "manage_investment_category" }).created, true);
  assert.ok(api.getData().categories.investment.includes("Stocks"));
  assert.throws(
    () =>
      api.addLookupOption({
        kind: "category",
        type: "toString",
        name: "Unsafe",
        requestId: "manage_invalid_journal",
      }),
    /valid journal/,
  );
  assert.throws(
    () =>
      api.addLookupOption({
        kind: "category",
        type: "expense",
        name: " ",
        requestId: "manage_blank_category",
      }),
    /Enter a name/,
  );
  f.setActiveEmail("someone@example.test");
  assert.throws(
    () =>
      api.addLookupOption({
        kind: "category",
        type: "expense",
        name: "Private",
        requestId: "manage_private_category",
      }),
    /private/,
  );
});

test("Manage grows only the target list and protects historical aliases", () => {
  const f = fixture(),
    api = f.context,
    c = f.config.layout.lookup,
    sheet = f.sheets[f.config.lookupSheets.expense];
  sheet.getRange(sheet.getMaxRows(), c.description).setValue("Last entry");
  sheet.getRange(sheet.getMaxRows(), c.category).setValue("Food");
  api.addLookupOption({
    kind: "description",
    type: "expense",
    name: "=literal name",
    category: "Food",
    requestId: "manage_full_master",
  });
  assert.equal(sheet.getMaxRows(), 31);
  assert.ok(
    api
      .getData()
      .mappings.expense.some((r) => r.description === "=literal name"),
  );
  api
    .book_()
    .insertSheet(f.config.legacyItemAliasesSheet)
    .getRange(2, 1)
    .setValue("Old spelling");
  assert.throws(
    () =>
      api.addLookupOption({
        kind: "description",
        type: "expense",
        name: "old SPELLING",
        newCategory: "Unused category",
        requestId: "manage_legacy_alias",
      }),
    /historical description/,
  );
  assert.equal(
    api.getData().categories.expense.includes("Unused category"),
    false,
  );
});

test("optional payment saves in each spending journal and can be cleared on an edit", () => {
  for (const type of ["expense", "investment"]) {
    const f = fixture(),
      api = f.context;
    api.getData();
    const payload = {
      type,
      description: "Optional payment",
      category: type === "expense" ? "Food" : "Investments",
      amount: "250",
      date: "2026-10-18",
    };
    const result = addSavedTransaction(api, {
      ...payload,
      paymentMethod: "",
      paymentDetail: "Stale detail",
      requestId: "optional_" + type,
    });
    let entry = api
      .getData()
      .transactions.find((t) => t.type === type && t.row === result.row);
    assert.equal(entry.paymentMethod, "");
    assert.equal(entry.paymentDetail, "");
    api.updateTransaction({
      ...payload,
      row: entry.row,
      fingerprint: entry.fingerprint,
      paymentMethod: "Cash",
      requestId: "add_cash_" + type,
    });
    entry = api
      .getData()
      .transactions.find((t) => t.type === type && t.row === result.row);
    assert.equal(entry.paymentMethod, "Cash");
    api.updateTransaction({
      ...payload,
      row: entry.row,
      fingerprint: entry.fingerprint,
      paymentMethod: "",
      paymentDetail: "",
      requestId: "clear_payment_" + type,
    });
    entry = api
      .getData()
      .transactions.find((t) => t.type === type && t.row === result.row);
    assert.equal(entry.paymentMethod, "");
    assert.equal(entry.paymentDetail, "");
    assert.equal(entry.amount, 250);
    assert.throws(
      () =>
        addSavedTransaction(api, {
          ...payload,
          paymentMethod: "Unsupported",
          requestId: "bad_method_" + type,
        }),
      /valid payment method/,
    );
    for (const method of ["Bank transfer", "Card", "UPI"]) {
      const saved = addSavedTransaction(api, { ...payload, paymentMethod: method,
        paymentDetail: "", requestId: "optional_account_" + type + method.replaceAll(" ", "_") });
      let current = api.getData().transactions.find(t => t.type === type && t.row === saved.row);
      assert.equal(current.paymentMethod, method);
      assert.equal(current.paymentDetail, "");
      api.updateTransaction({ ...payload, row: current.row, fingerprint: current.fingerprint,
        paymentMethod: method, paymentDetail: "", requestId: "edit_optional_account_" + type + method.replaceAll(" ", "_") });
      current = api.getData().transactions.find(t => t.type === type && t.row === saved.row);
      assert.equal(current.paymentMethod, method);
      assert.equal(current.paymentDetail, "");
      assert.throws(() => addSavedTransaction(api, { ...payload, paymentMethod: method,
        paymentDetail: "Unavailable account", requestId: "invalid_account_" + type + method.replaceAll(" ", "_") }),
        /available payment account \/ app/);
    }
  }
});

test("custom payment types persist separately, deduplicate, and work with optional names", () => {
  const f = fixture(),
    api = f.context;
  api.getData();
  const journalBefore = Object.values(f.config.sheets).map((s) =>
    JSON.stringify(f.sheets[f.resolve(s)].cells),
  );
  const create = { name: " Wallet ", requestId: "create_wallet_type" };
  assert.equal(api.addPaymentType(create).name, "Wallet");
  assert.equal(api.addPaymentType(create).created, true); // Receipt replay is the same.
  assert.equal(
    api.addPaymentType({ name: "wALLET", requestId: "duplicate_wallet_type" })
      .created,
    false,
  );
  assert.equal(
    api.addPaymentType({ name: " cash ", requestId: "reuse_cash_type" }).name,
    "Cash",
  );
  const types = f.sheets[f.config.paymentTypesSheet];
  assert.equal(
    types.cells.flat().filter((value) => value === "Wallet").length,
    1,
  );
  assert.deepEqual(
    Object.values(f.config.sheets).map((s) =>
      JSON.stringify(f.sheets[f.resolve(s)].cells),
    ),
    journalBefore,
  );
  assert.ok(api.getData().config.paymentMethods.includes("Wallet"));
  for (const type of ["expense", "investment"]) {
    const payload = {
      type,
      description: "Custom type purchase " + type,
      amount: "200",
      date: "2026-10-18",
      category: type === "expense" ? "Food" : "Investments",
      paymentMethod: "Wallet",
      paymentDetail: "",
    };
    const result = addSavedTransaction(api, {
      ...payload,
      requestId: "save_custom_type_" + type,
    });
    let entry = api
      .getData()
      .transactions.find((t) => t.type === type && t.row === result.row);
    assert.equal(entry.paymentMethod, "Wallet");
    assert.equal(entry.paymentDetail, "");
    api.managePaymentOption({
      action: "add",
      method: "Wallet",
      name: "Travel wallet",
      requestId: "name_custom_type_" + type,
    });
    api.updateTransaction({
      ...payload,
      row: entry.row,
      fingerprint: entry.fingerprint,
      paymentDetail: "Travel wallet",
      requestId: "update_custom_type_" + type,
    });
    entry = api
      .getData()
      .transactions.find((t) => t.type === type && t.row === result.row);
    assert.equal(entry.paymentDetail, "Travel wallet");
  }
  api.managePaymentOption({
    action: "remove",
    method: "Wallet",
    name: "Travel wallet",
    requestId: "remove_custom_type_name",
  });
  assert.ok(api.getData().config.paymentMethods.includes("Wallet"));
  assert.equal(api.getData().paymentOptions.Wallet.length, 0);
  assert.throws(
    () => api.addPaymentType({ name: " ", requestId: "empty_custom_type" }),
    /Enter a payment method/,
  );
  assert.throws(
    () =>
      api.addPaymentType({
        name: "X".repeat(61),
        requestId: "long_custom_type",
      }),
    /Enter a payment method/,
  );
  assert.throws(
    () =>
      api.addPaymentType({
        name: "__proto__",
        requestId: "reserved_custom_type",
      }),
    /Enter a payment method/,
  );
  f.setActiveEmail("other@example.test");
  assert.throws(
    () =>
      api.addPaymentType({
        name: "Private",
        requestId: "unauthorized_custom_type",
      }),
    /private/,
  );
});

test("custom payment types expand a header-only list and store formula-like names literally", () => {
  const f = fixture(),
    api = f.context;
  api.getData();
  const sheet = f.sheets[f.config.paymentTypesSheet];
  sheet.cells = sheet.cells.slice(0, 1);
  api.addPaymentType({
    name: "=literal type",
    requestId: "literal_custom_type",
  });
  assert.equal(sheet.getMaxRows(), 2);
  assert.equal(sheet.cells[1][0], "=literal type");
  assert.ok(api.getData().config.paymentMethods.includes("=literal type"));
});

for (const type of ["expense", "income", "investment"]) {
  test(`${type}: duplicate review respects recorded payment details and normalized text`, () => {
    const f = fixture(),
      api = f.context,
      c = f.config.layout.journal;
    const sheet = f.sheets[f.resolve(f.config.sheets[type])];
    for (let i = 1; i <= 8; i++) sheet.cells[i] = [...f.expense.cells[1]];
    for (let i = 1; i <= 8; i++) {
      sheet.cells[i][c.description - 1] = "Regular contribution";
      sheet.cells[i][c.paymentMethod - 1] = "UPI";
      sheet.cells[i][c.paymentDetail - 1] = "Google Pay";
    }
    sheet.cells[2][c.description - 1] = " REGULAR   contribution ";
    sheet.cells[2][c.paymentMethod - 1] = " upi ";
    sheet.cells[2][c.paymentDetail - 1] = " google   PAY ";
    sheet.cells[3][c.paymentDetail - 1] = "PhonePe";
    sheet.cells[4][c.paymentMethod - 1] = "Card";
    sheet.cells[5][c.paymentDetail - 1] = "";
    sheet.cells[6][c.paymentMethod - 1] = "";
    sheet.cells[6][c.paymentDetail - 1] = "";
    sheet.cells[7][c.amount - 1] = 75;
    sheet.cells[8][c.date - 1] = new Date(Date.UTC(2026, 0, 5));
    sheet.cells[2][c.otherIssues[0] - 1] = "Missing category";
    const before = api
        .getData()
        .transactions.filter((entry) => entry.type === type),
      clicked = before[0];
    assert.equal(before[1].duplicateGroup, clicked.duplicateGroup);
    for (const entry of before.slice(2))
      assert.notEqual(entry.duplicateGroup, clicked.duplicateGroup);
    api.setReview({
      type,
      row: clicked.row,
      fingerprint: clicked.fingerprint,
      entries: before
        .slice(0, 2)
        .map((entry) => ({ row: entry.row, fingerprint: entry.fingerprint })),
      decision: "Okay",
      requestId: "payment_aware_review_" + type,
    });
    const after = api
      .getData()
      .transactions.filter((entry) => entry.type === type);
    assert.equal(after[0].issues.length, 0);
    assert.deepEqual(Array.from(after[1].issues), ["Missing category"]);
    for (const entry of after.slice(2)) assert.equal(entry.decision, "Pending");
    assert.deepEqual(
      Array.from(after, (t) => t.amount),
      Array.from(before, (t) => t.amount),
    );
  });
}

test("duplicate formulas use generic literal matches and configured journal coordinates", () => {
  const f = fixture({
    apply(config) {
      config.layout.journal.paymentMethod = 25;
      config.layout.journal.paymentDetail = 26;
    },
  });
  const formula = f.context.duplicateFormula_(3, 80);
  assert.match(formula, /SUMPRODUCT\(ARRAYFORMULA/);
  assert.match(formula, /\$Y\$2:\$Y\$80/);
  assert.match(formula, /\$Z3/);
  assert.match(formula, /ISNUMBER\(\$C3\)/);
  assert.match(formula, /INT\(\$F3\)/);
  assert.doesNotMatch(formula, /IIFL|Gold|BitSave|COUNTIF|MONTH/i);
  assert.doesNotMatch(
    configSource,
    /monthlyInvestmentDescriptions|Repeated IIFL|Gold and BitSave/,
  );
  assert.throws(
    () => f.context.duplicateFormula_(1, 80),
    /prepared journal row/,
  );
});

test("review keeps payment-aware duplicate groups adjacent without reordering journals", () => {
  const records = [
    {
      type: "expense",
      description: "Train",
      date: "2026-10-18",
      amount: 100,
      paymentMethod: "UPI",
      paymentDetail: "Google Pay",
      row: 2,
      issues: ["Possible duplicate"],
    },
    {
      type: "expense",
      description: "Train",
      date: "2026-10-18",
      amount: 100,
      paymentMethod: "UPI",
      paymentDetail: "PhonePe",
      row: 3,
      issues: ["Possible duplicate"],
    },
    {
      type: "expense",
      description: " TRAIN ",
      date: "2026-10-18",
      amount: 100,
      paymentMethod: " upi ",
      paymentDetail: " google   PAY ",
      row: 4,
      issues: ["Possible duplicate"],
    },
  ];
  const reviewSource = browserSource.match(
    /function reviewRows\(\) \{[\s\S]*?\n      \}/,
  )[0];
  const context = vm.createContext({ rows: () => records });
  vm.runInContext(reviewSource, context);
  assert.deepEqual(
    Array.from(context.reviewRows(), (r) => r.row),
    [2, 4, 3],
  );
  assert.deepEqual(
    records.map((r) => r.row),
    [2, 3, 4],
  );
  const f = fixture();
  assert.equal(f.context.duplicateText_("  GOOGLE\t  pay  "), "google pay");
  // Nonbreaking spaces remain literal in both JavaScript and Sheets/RE2.
  assert.equal(
    f.context.duplicateText_("\u00a0Name\u00a0"),
    "\u00a0name\u00a0",
  );
});

function prepareProfileWorkbook(f) {
  for (const name of Object.values(f.config.sheets)) {
    const sheet = f.sheets[f.resolve(name)];
    sheet
      .getRange(
        f.config.layout.journal.firstDataRow,
        f.config.layout.journal.duplicateIssue,
      )
      .setValue(f.rawContext.duplicateFormula_(2, sheet.getMaxRows()));
  }
}
function profileInput(f, additions = {}) {
  return {
    requestId: "profile_settings_request_" + crypto.randomUUID(),
    revision: 1,
    ownerName: "Jordan Doe",
    workspaceLabel: "My finances",
    workbook: f.config.spreadsheetId,
    currency: "EUR",
    locale: "fr-FR",
    timeZone: "Europe/Paris",
    year: f.config.year,
    ...additions,
  };
}

test("first-time setup derives the owner and connects a validated existing workbook", () => {
  const f = fixture(),
    api = f.rawContext;
  f.clearSetup();
  const beforeSheets = Object.keys(f.sheets);
  const initial = api.getData();
  assert.equal(initial.setupRequired, true);
  assert.equal(initial.profile.ownerName, "");
  assert.equal(initial.profile.ownerEmail, f.config.ownerEmail);
  assert.equal(initial.profile.workbook, "");
  assert.deepEqual(Object.keys(f.sheets), beforeSheets);
  assert.throws(
    () =>
      api.addPaymentType({
        name: "Wallet",
        requestId: "before_setup_payment_type",
      }),
    /Complete Profile/,
  );
  prepareProfileWorkbook(f);
  const amounts = Object.values(f.config.sheets).map((name) =>
    f.sheets[f.resolve(name)].cells.map(
      (row) => row[f.config.layout.journal.amount - 1],
    ),
  );
  const payload = profileInput(f, {
    revision: 0,
    currency: "eur",
    ownerEmail: "attacker@example.test",
    workbook:
      "https://docs.google.com/spreadsheets/d/" +
      f.config.spreadsheetId +
      "/edit#gid=0",
  });
  const result = api.saveWorkspaceSettings(payload);
  assert.equal(result.profile.ownerEmail, f.config.ownerEmail);
  assert.equal(result.profile.revision, 1);
  assert.equal(result.profile.setupRequired, false);
  assert.equal(api.saveWorkspaceSettings(payload).profile.revision, 1);
  const data = api.getData();
  assert.equal(data.workspaceRevision, 1);
  assert.equal(data.config.ownerName, "Jordan Doe");
  assert.equal(data.config.ownerInitials, "JD");
  assert.equal(data.config.currency, "EUR");
  assert.equal(data.config.locale, "fr-FR");
  assert.equal(data.config.timeZone, "Europe/Paris");
  assert.equal(f.book.getSpreadsheetTimeZone(), "Europe/Paris");
  assert.deepEqual(
    Object.values(f.config.sheets).map((name) =>
      f.sheets[f.resolve(name)].cells.map(
        (row) => row[f.config.layout.journal.amount - 1],
      ),
    ),
    amounts,
  );
  assert.equal(f.getLockCount(), 0);
  assert.doesNotMatch(
    configSource,
    /deepukv97|1zmB0UwS24|ownerName: "Deepak"|year: 2026/,
  );
});

test("settings validation rejects inaccessible or incompatible workbooks and leaves the connection unchanged", () => {
  const f = fixture(),
    api = f.rawContext;
  prepareProfileWorkbook(f);
  const previous = f.properties["kashlo:workspace:v1"],
    zone = f.book.getSpreadsheetTimeZone();
  for (const invalid of [
    { ownerName: "" },
    { workspaceLabel: "" },
    { currency: "INVALID" },
    { locale: "not_a_locale" },
    { locale: "zz-ZZ" },
    { timeZone: "Mars/Olympus" },
    { year: 2026.5 },
    { workbook: "https://example.com/sheet" },
    { workbook: "not-a-workbook-000000000000000" },
  ]) {
    assert.throws(() => api.saveWorkspaceSettings(profileInput(f, invalid)));
    assert.equal(f.properties["kashlo:workspace:v1"], previous);
    assert.equal(f.book.getSpreadsheetTimeZone(), zone);
    assert.equal(f.getLockCount(), 0);
  }
  f.sheets[f.config.lookupSheets.income].cells = f.sheets[
    f.config.lookupSheets.income
  ].cells.slice(0, 1);
  assert.throws(
    () => api.saveWorkspaceSettings(profileInput(f)),
    /required rows/,
  );
  assert.equal(f.properties["kashlo:workspace:v1"], previous);
});

test("workbook/year switches reject stale tabs and route new saves to the chosen workbook", () => {
  const f = fixture(),
    api = f.rawContext,
    next = fixture({
      apply(c) {
        c.year = 2027;
      },
    });
  prepareProfileWorkbook(f);
  prepareProfileWorkbook(next);
  const initial = api.getData(),
    oldEntry = initial.transactions[0];
  const nextId = "next-workbook-000000000000000000";
  f.books.set(nextId, next.book);
  const before = JSON.stringify(f.expense.cells);
  api.saveWorkspaceSettings(
    profileInput(f, {
      workbook: nextId,
      year: 2027,
      currency: "USD",
      locale: "en-US",
    }),
  );
  assert.equal(api.getWorkspaceSettings().revision, 2);
  assert.throws(
    () => api.saveWorkspaceSettings(profileInput(f)),
    /changed in another tab/,
  );
  const payload = {
    requestId: "stale_workspace_transaction",
    workspaceRevision: 1,
    type: "expense",
    description: "Known item",
    category: "Food",
    date: "2027-01-10",
    amount: 10,
    paymentMethod: "",
  };
  assert.throws(
    () => addSavedTransaction(api, payload),
    /Workspace settings changed/,
  );
  assert.throws(
    () =>
      addSavedTransaction(api, {
        ...payload,
        requestId: "missing_workspace_revision",
        workspaceRevision: undefined,
      }),
    /Workspace settings changed/,
  );
  const loaded = api.getData({ year: 2027 });
  assert.equal(loaded.config.year, 2027);
  assert.equal(loaded.workspaceRevision, 2);
  const result = addSavedTransaction(api, {
    ...payload,
    requestId: "current_workspace_transaction",
    workspaceRevision: 2,
  });
  assert.equal(
    next.expense.cells[result.row - 1][next.config.layout.journal.amount - 1],
    10,
  );
  assert.equal(JSON.stringify(f.expense.cells), before);
  assert.throws(
    () =>
      api.deleteTransaction({
        type: "expense",
        row: oldEntry.row,
        fingerprint: oldEntry.fingerprint,
        confirmed: true,
        workspaceRevision: 1,
        requestId: "stale_workspace_deletion",
      }),
    /Workspace settings changed/,
  );
});

test("profile setup cannot change access identity or silently reuse another owner's saved workbook", () => {
  const f = fixture(),
    api = f.rawContext;
  prepareProfileWorkbook(f);
  f.setActiveEmail("other@example.test");
  assert.throws(() => api.getWorkspaceSettings(), /private/);
  assert.throws(() => api.saveWorkspaceSettings(profileInput(f)), /private/);
  f.setActiveEmail(f.config.ownerEmail);
  const record = JSON.parse(f.properties["kashlo:workspace:v1"]);
  record.ownerEmail = "previous.owner@example.test";
  f.properties["kashlo:workspace:v1"] = JSON.stringify(record);
  vm.runInContext("workspaceConfigCache_=null", api);
  assert.equal(api.getData().setupRequired, true);
  assert.equal(api.getWorkspaceSettings().workbook, "");
  api.saveWorkspaceSettings(profileInput(f, { revision: 0 }));
  assert.equal(api.getWorkspaceSettings().ownerEmail, f.config.ownerEmail);
});

test("profile validation requires prepared formulas before changing workbook settings", () => {
  const f = fixture(),
    api = f.rawContext;
  const previous = f.properties["kashlo:workspace:v1"];
  assert.throws(
    () => api.saveWorkspaceSettings(profileInput(f)),
    /prepared duplicate-check formulas/,
  );
  assert.equal(f.properties["kashlo:workspace:v1"], previous);
  assert.equal(f.book.getSpreadsheetTimeZone(), "Asia/Kolkata");
});

test("profile save rolls the workbook time zone back if settings persistence fails", () => {
  const f = fixture(),
    api = f.rawContext;
  prepareProfileWorkbook(f);
  const before = f.properties["kashlo:workspace:v1"],
    original = api.PropertiesService.getScriptProperties;
  api.PropertiesService.getScriptProperties = () => {
    const store = original();
    return {
      ...store,
      setProperty(key, value) {
        if (key === "kashlo:workspace:v1")
          throw new Error("Settings storage unavailable");
        store.setProperty(key, value);
      },
    };
  };
  assert.throws(
    () => api.saveWorkspaceSettings(profileInput(f)),
    /storage unavailable/,
  );
  assert.equal(f.properties["kashlo:workspace:v1"], before);
  assert.equal(f.book.getSpreadsheetTimeZone(), "Asia/Kolkata");
  assert.equal(f.getLockCount(), 0);
});

test("profile validation rejects a read-only workbook even when its time zone already matches", () => {
  const f = fixture(),
    api = f.rawContext;
  prepareProfileWorkbook(f);
  const previous = f.properties["kashlo:workspace:v1"],
    readOnlyId = "readonly-workbook-000000000000000";
  f.books.set(readOnlyId, {
    ...f.book,
    setSpreadsheetTimeZone() {
      throw new Error("Read only");
    },
  });
  assert.throws(
    () =>
      api.saveWorkspaceSettings(
        profileInput(f, { workbook: readOnlyId, timeZone: "Asia/Kolkata" }),
      ),
    /must be editable/,
  );
  assert.equal(f.properties["kashlo:workspace:v1"], previous);
  assert.equal(
    api.getWorkspaceSettings().workbook.includes(f.config.spreadsheetId),
    true,
  );
});

for (const type of ["expense", "income", "investment"]) {
  test(`${type}: adding beyond prepared rows grows safely and remains retry-safe`, () => {
    const f = fixture(),
      api = f.context,
      c = f.config.layout.journal;
    const sheet = f.sheets[f.resolve(f.config.sheets[type])];
    sheet.getRange(30, c.description).setValue("Existing final entry");
    sheet.getRange(30, c.amount).setValue(77);
    sheet.getRange(30, c.date).setValue(46023);
    sheet.getRange(30, c.decision).setValue("Okay");
    sheet.getRange(30, c.reviewNote).setValue("Keep this note");
    const dateRule = { condition: "DATE_IS_VALID" };
    sheet.getRange(30, c.date).setDataValidations([[dateRule]]);
    sheet.getRange(2, 10).setValue("Unrelated summary");
    sheet.getRange(2, c.category).setValue("Manual category");
    sheet.getRange(3, c.category).setFormula('=IF(B3="","","Food")');
    sheet
      .getRange(2, c.otherIssues[0])
      .setFormula('=IF(B2="","","Missing category")');
    sheet
      .getRange(2, c.otherIssues[1])
      .setFormula('=IF(F2="","Incomplete entry","")');
    sheet
      .getRange(2, c.dateDerived.year)
      .setFormula('=ARRAYFORMULA(IF(F2:F30="","",YEAR(F2:F30)))');
    const before = sheet.cells.map((row) => [...row]);
    const input = {
      requestId: `journal_growth_${type}`,
      type,
      description: "New entry",
      amount: 25,
      date: "2026-02-01",
      category: type === "investment" ? "Investments" : "Food",
    };
    const saved = addSavedTransaction(api, input);
    assert.equal(saved.row, 31);
    assert.equal(sheet.getMaxRows(), 280);
    assert.equal(sheet.getRange(32, c.description).getValues()[0][0], "");
    assert.equal(sheet.getRange(31, c.decision).getValues()[0][0], "");
    assert.equal(sheet.getRange(31, c.reviewNote).getValues()[0][0], "");
    assert.match(sheet.getRange(32, c.category).getFormula(), /B32/);
    assert.match(sheet.getRange(280, c.otherIssues[0]).getFormula(), /B280/);
    assert.match(sheet.getRange(2, c.dateDerived.year).getFormula(), /F2:F280/);
    assert.equal(
      sheet.getRange(2, c.duplicateIssue).getFormula(),
      api.duplicateArrayFormula_(280),
    );
    assert.ok(sheet.copies.some((copy) => copy.type === "PASTE_FORMAT"));
    assert.deepEqual(sheet.getRange(280, c.date).getDataValidations(), [
      [dateRule],
    ]);
    assert.ok(
      sheet.copies.some((copy) => copy.type === "PASTE_DATA_VALIDATION"),
    );
    const editable = [
      c.description,
      c.amount,
      c.date,
      c.category,
      c.notes,
      c.trip,
      c.paymentMethod,
      c.paymentDetail,
      c.decision,
      c.reviewNote,
      10,
    ];
    before.forEach((row, i) =>
      editable.forEach((column) =>
        assert.equal(sheet.cells[i][column - 1], row[column - 1]),
      ),
    );
    assert.equal(addSavedTransaction(api, input).row, 31);
    assert.equal(sheet.getMaxRows(), 280);
    sheet.getRange(280, c.description).setValue("Another final entry");
    assert.equal(
      addSavedTransaction(api, { ...input, requestId: `grow_again_${type}` }).row,
      281,
    );
    assert.equal(sheet.getMaxRows(), 530);
  });
}

test("capacity growth preserves incomplete rows and works beyond 20,000 entries", () => {
  const f = fixture(),
    api = f.context,
    c = f.config.layout.journal,
    sheet = f.expense;
  sheet.insertRowsAfter(30, 19970);
  sheet.getRange(20000, c.amount).setValue(42);
  const result = addSavedTransaction(api, {
    requestId: "large_journal_growth",
    type: "expense",
    description: "New entry",
    amount: 10,
    date: "2026-02-01",
    category: "Food",
  });
  assert.equal(result.row, 20001);
  assert.equal(sheet.getMaxRows(), 20250);
  assert.equal(sheet.getRange(20000, c.amount).getValues()[0][0], 42);
  assert.match(
    sheet.getRange(20001, c.otherIssues[0]).getFormula(),
    /Missing category/,
  );
  assert.match(
    sheet.getRange(20250, c.otherIssues[1]).getFormula(),
    /Incomplete entry/,
  );
});

test("invalid submissions cannot expand a journal", () => {
  const f = fixture(),
    c = f.config.layout.journal;
  f.expense.getRange(30, c.description).setValue("Final entry");
  assert.throws(
    () =>
      addSavedTransaction(f.context, {
        requestId: "invalid_grow",
        type: "expense",
        description: "New",
        amount: 10,
        date: "",
        category: "Food",
      }),
    /date/i,
  );
  assert.equal(f.expense.getMaxRows(), 30);
});

test("deleting the first entry restores generated spill anchors and preserves remaining values", () => {
  const f = fixture(),
    api = f.context,
    c = f.config.layout.journal,
    sheet = f.expense;
  sheet.getRange(3, c.description).setValue("Remaining entry");
  sheet.getRange(3, c.amount).setValue(17);
  sheet.getRange(3, c.date).setValue(46024);
  sheet.getRange(3, c.reviewNote).setValue("Preserve note");
  api.installDuplicateArray_(sheet);
  sheet
    .getRange(2, c.dateDerived.year)
    .setFormula('=ARRAYFORMULA(IF(F2:F30="","",YEAR(F2:F30)))');
  const entry = api
    .getData()
    .transactions.find((t) => t.type === "expense" && t.row === 2);
  api.deleteTransaction({
    requestId: "delete_array_anchor",
    type: "expense",
    row: 2,
    fingerprint: entry.fingerprint,
    confirmed: true,
  });
  assert.equal(sheet.getMaxRows(), 29);
  assert.equal(
    sheet.getRange(2, c.description).getValues()[0][0],
    "Remaining entry",
  );
  assert.equal(
    sheet.getRange(2, c.reviewNote).getValues()[0][0],
    "Preserve note",
  );
  assert.equal(
    sheet.getRange(2, c.duplicateIssue).getFormula(),
    api.duplicateArrayFormula_(29),
  );
  assert.match(sheet.getRange(2, c.dateDerived.year).getFormula(), /F2:F29/);
});

test("large-journal checks preserve configured columns without per-row full scans", () => {
  const f = fixture({
    apply(config) {
      config.layout.journal.paymentMethod = 25;
      config.layout.journal.paymentDetail = 26;
    },
  });
  const formula = f.context.duplicateArrayFormula_(20001);
  assert.match(formula, /\$Y\$2:\$Y\$20001/);
  assert.match(formula, /\$Z\$2:\$Z\$20001/);
  assert.match(formula, /SORT\(HSTACK/);
  assert.doesNotMatch(formula, /SUMPRODUCT|COUNTIF|MAP\(/);
  assert.equal(
    f.context.duplicateArrayFormula_(2),
    '=LET(descriptions,"",IF(TRUE,"",""))',
  );
});

test("journal growth expands the optional native review sheet and its entry links", () => {
  const f = fixture(),
    api = f.context,
    c = f.config.layout.journal;
  const review = f.book.insertSheet(f.resolve(f.config.reviewSheet));
  review
    .getRange(5, 8)
    .setFormula(
      '=MAP(A5:A30,G5:G30,LAMBDA(journal,sourceRow,IF(journal="","",sourceRow)))',
    );
  review.getRange(1, 1).setValue("Review heading");
  f.expense.getRange(30, c.description).setValue("Final entry");
  addSavedTransaction(api, {
    requestId: "review_capacity_growth",
    type: "expense",
    description: "New entry",
    amount: 10,
    date: "2026-02-01",
    category: "Food",
  });
  assert.equal(review.getMaxRows(), 341);
  assert.match(review.getRange(5, 8).getFormula(), /A5:A341,G5:G341/);
  assert.equal(review.getRange(1, 1).getValues()[0][0], "Review heading");
});

// Model the blank distributable template without rewriting an existing user's journals.
function freshYearTemplate() {
  const f = fixture();
  prepareProfileWorkbook(f);
  delete f.properties["kashlo:multi-year:v1:" + f.config.spreadsheetId];
  f.clearSetup();
  for (const template of [
    ...Object.values(f.config.sheets),
    f.config.dashboardSheet,
    f.config.groupSummarySheet,
  ]) {
    const old = f.resolve(template);
    f.sheets[template] = f.sheets[old];
    delete f.sheets[old];
  }
  for (const template of Object.values(f.config.sheets)) {
    const sheet = f.sheets[template];
    const c = f.config.layout.journal;
    for (const column of [
      c.description,
      c.amount,
      c.date,
      c.category,
      c.notes,
      c.trip,
      c.decision,
      c.reviewNote,
      c.paymentMethod,
      c.paymentDetail,
    ])
      sheet
        .getRange(
          c.firstDataRow,
          column,
          sheet.getMaxRows() - c.firstDataRow + 1,
          1,
        )
        .clearContent();
  }
  const guide = f.book.insertSheet(f.config.workbookYear.sheet);
  guide.getRange(16, 1).setValue("Workbook year");
  f.sheets["{year} Expense Summary"] = new Sheet();
  for (const [initial, sheet] of Object.entries(f.sheets)) {
    let name = initial;
    sheet.getName = () => name;
    sheet.setName = (next) => {
      if (f.sheets[next]) throw new Error("Sheet already exists");
      delete f.sheets[name];
      name = next;
      f.sheets[name] = sheet;
      return sheet;
    };
  }
  f.book.getSheets = () => Object.values(f.sheets);
  return { ...f, guide };
}
for (const year of [2027, 2028, 2031]) {
  test(`fresh template upgrades once and accepts transactions in ${year} and later years`, () => {
    const f = freshYearTemplate(), api = f.rawContext;
    const input = profileInput(f, { revision: 0, year });
    api.saveWorkspaceSettings(input);
    api.getData({ year });
    assert.equal(f.guide.getRange(16, 2).getValues()[0][0], "Multi-year");
    assert.ok(f.sheets["Expense Summary"]);
    assert.equal(Object.keys(f.sheets).some(name => name.includes("{year}")), false);
    addSavedTransaction(api, { requestId: `new_year_${year}`, workspaceRevision: 1, type: "expense", description: "Known item",
      category: "Food", amount: 21, date: `${year}-02-28` });
    addSavedTransaction(api, { requestId: `following_year_${year}`, workspaceRevision: 1, type: "expense", description: "Known item",
      category: "Food", amount: 32, date: `${year + 1}-01-01` });
    assert.equal(api.getData({ year }).transactions.length, 1);
    assert.equal(api.getData({ year: year + 1 }).transactions.length, 1);
    assert.ok(api.getData({ year }).years.includes(year + 1));
    assert.equal(f.getBackupCount(), 0); // Blank templates need no financial backup.
  });
}
test("setup refuses ambiguous journals and missing formulas without changing records", () => {
  for (const problem of ["collision", "formulas"]) {
    const f = freshYearTemplate(), c = f.config.layout.journal;
    if (problem === "collision") {
      const sheet = f.book.insertSheet("Expense Journal");
      sheet.getRange(c.firstDataRow, c.duplicateIssue).setFormula("=IF(TRUE,1,0)");
    } else f.sheets[f.config.sheets.income].getRange(c.firstDataRow, c.duplicateIssue).clearContent();
    const before = Object.keys(f.sheets);
    assert.throws(() => f.rawContext.saveWorkspaceSettings(profileInput(f, { revision: 0, year: 2027 })), /Multiple worksheets|formulas are missing/);
    assert.deepEqual(Object.keys(f.sheets), before);
  }
});
test("fresh setup rolls back tab names, year, and time zone if saving fails", () => {
  const f = freshYearTemplate(),
    api = f.rawContext;
  const original = api.PropertiesService.getScriptProperties;
  api.PropertiesService.getScriptProperties = () => {
    const store = original();
    return {
      ...store,
      setProperty(key, value) {
        if (key === "kashlo:workspace:v1")
          throw new Error("Settings storage unavailable");
        store.setProperty(key, value);
      },
    };
  };
  const before = Object.keys(f.sheets).sort();
  assert.throws(
    () =>
      api.saveWorkspaceSettings(profileInput(f, { revision: 0, year: 2028 })),
    /storage unavailable/,
  );
  assert.deepEqual(Object.keys(f.sheets).sort(), before);
  assert.equal(f.guide.getRange(16, 2).getValues()[0][0], "");
  assert.equal(f.book.getSpreadsheetTimeZone(), "Asia/Kolkata");
});
test("a migrated workbook reconnects without a permanent year restriction", () => {
  const f = freshYearTemplate(), api = f.rawContext;
  api.saveWorkspaceSettings(profileInput(f, { revision: 0, year: 2027 }));
  api.getData({ year: 2027 });
  f.clearSetup();
  api.saveWorkspaceSettings(profileInput(f, { revision: 0, year: 2028 }));
  assert.equal(api.getData({ year: 2028 }).config.year, 2028);
  assert.equal(f.guide.getRange(16, 2).getValues()[0][0], "Multi-year");
});

test("an interrupted upgrade resumes after partial renames without recopying the workbook", () => {
  const f = fixture({ legacy: true }), api = f.rawContext;
  prepareProfileWorkbook(f);
  const dashboard = f.sheets[f.resolve(f.config.dashboardSheet)], rename = dashboard.setName;
  dashboard.setName = () => { throw new Error("Sample rename interrupted"); };
  assert.throws(() => api.getData({ year: 2026 }), /interrupted/);
  assert.equal(f.getBackupCount(), 1);
  dashboard.setName = rename;
  assert.equal(api.getData({ year: 2026 }).transactions.length, 1);
  api.getData({ year: 2027 });
  assert.equal(f.getBackupCount(), 1);
});

test("fresh setup checks edit access before assigning a year or renaming tabs", () => {
  const f = freshYearTemplate(),
    api = f.rawContext;
  f.book.setSpreadsheetTimeZone = () => {
    throw new Error("Read only");
  };
  const before = Object.keys(f.sheets).sort();
  assert.throws(
    () =>
      api.saveWorkspaceSettings(profileInput(f, { revision: 0, year: 2028 })),
    /must be editable/,
  );
  assert.deepEqual(Object.keys(f.sheets).sort(), before);
  assert.equal(f.guide.getRange(16, 2).getValues()[0][0], "");
  assert.equal(api.getWorkspaceSettings().setupRequired, true);
});

test("snapshot reuses lookup reads and date conversions without retaining stale data", () => {
  const f = fixture(),
    c = f.config.layout.journal;
  f.context.managePaymentOption({
    action: "add",
    method: "UPI",
    name: "Sample app",
    requestId: "optimization_payment_seed",
  });
  f.expense.insertRowsAfter(30, 971);
  for (let row = 2; row <= 1001; row++) {
    f.expense.getRange(row, c.description).setValue("Synthetic entry");
    f.expense.getRange(row, c.amount).setValue(row);
    f.expense.getRange(row, c.date).setValue(new Date(Date.UTC(2026, 0, 4)));
  }
  const before = JSON.stringify(f.expense.cells);
  const reads = new Map();
  let metadataReads = 0,
    dateFormats = 0;
  for (const [name, sheet] of Object.entries(f.sheets)) {
    const range = sheet.getRange.bind(sheet),
      maxRows = sheet.getMaxRows.bind(sheet);
    sheet.getMaxRows = () => {
      metadataReads++;
      return maxRows();
    };
    sheet.getRange = (...args) => {
      const value = range(...args),
        display = value.getDisplayValues;
      value.getDisplayValues = () => {
        reads.set(name, (reads.get(name) || 0) + 1);
        return display();
      };
      return value;
    };
  }
  const format = f.rawContext.Utilities.formatDate;
  f.rawContext.Utilities.formatDate = (...args) => {
    dateFormats++;
    return format(...args);
  };
  const snapshot = f.context.getData();
  assert.equal(snapshot.transactions.length, 1000);
  assert.equal(snapshot.transactions[0].date, "2026-01-04");
  assert.ok(dateFormats <= 2, `formatted dates ${dateFormats} times`);
  assert.ok(metadataReads < 50, `read row metadata ${metadataReads} times`);
  for (const name of [
    ...Object.values(f.config.lookupSheets),
    f.config.paymentMethodsSheet,
    f.config.paymentTypesSheet,
  ])
    assert.equal(reads.get(name), name === f.config.paymentTypesSheet ? 2 : 1, name);
  assert.deepEqual(Array.from(snapshot.paymentOptions.UPI), ["Sample app"]);
  assert.equal(JSON.stringify(f.expense.cells), before);
  const fingerprint = snapshot.transactions[0].fingerprint;
  f.expense.getRange(2, c.amount).setValue(987);
  f.book.setSpreadsheetTimeZone("America/Los_Angeles");
  const updated = f.context.getData();
  assert.equal(updated.transactions[0].amount, 987);
  assert.equal(updated.transactions[0].date, "2026-01-03");
  assert.notEqual(updated.transactions[0].fingerprint, fingerprint);
  assert.equal(JSON.stringify(snapshot.transactions[0].amount), "2");
});

test("multi-year migration preserves source rows and decisions and performs a single private backup", () => {
  const f = fixture({ legacy: true }), api = f.rawContext, c = f.config.layout.journal;
  prepareProfileWorkbook(f);
  const dashboard = f.sheets[f.resolve(f.config.dashboardSheet)];
  dashboard.getRange(12, 6).setValue("Complete");
  dashboard.getRange(13, 6).setValue("In progress");
  dashboard.getRange(12, 1).setFormula("=DATE(2026,1,1)");
  dashboard.getRange(12, 2).setFormula("=SUMIFS('2026 Income Journal'!$C$2:$C,'2026 Income Journal'!$F$2:$F,\">=\"&A12,'2026 Income Journal'!$F$2:$F,\"<\"&EDATE(A12,1))");
  const before = f.expense.getRange(2, 1, 1, 23).getValues()[0];
  const count = Object.keys(f.sheets).length;
  api.ensureMultiYearWorkbook_(f.book);
  assert.equal(f.getBackupCount(), 1);
  assert.equal(Object.keys(f.sheets).length, count + 1);
  assert.equal(f.sheets["Expense Journal"], f.expense);
  assert.equal(f.expense.getRange(2, c.description).getValues()[0][0], before[c.description - 1]);
  assert.equal(f.expense.getRange(2, c.amount).getValues()[0][0], before[c.amount - 1]);
  assert.equal(f.expense.getRange(2, c.date).getValues()[0][0], before[c.date - 1]);
  assert.equal(f.expense.getRange(2, c.decision).getValues()[0][0], before[c.decision - 1]);
  assert.deepEqual(Array.from(api.monthStatuses_(f.book, 2026)).slice(0, 2), ["Complete", "In progress"]);
  assert.ok(Array.from(api.monthStatuses_(f.book, 2027)).every(status => status === "Not started"));
  assert.equal(dashboard.getRange(12, 1).getFormula(), "=DATE(YEAR($B$3),1,1)");
  assert.match(dashboard.getRange(12, 6).getFormula(), /Month Review.*YEAR\(A12\).*MONTH\(A12\)/);
  assert.match(dashboard.getRange(12, 2).getFormula(), /'Income Journal'!\$C\$2:\$C\$30/);
  assert.deepEqual(f.expense.validations.get("2:" + c.date), { dateRange: "1900-9999" });
  const after = JSON.stringify(Object.values(f.sheets).map(sheet => sheet.cells));
  api.ensureMultiYearWorkbook_(f.book);
  assert.equal(JSON.stringify(Object.values(f.sheets).map(sheet => sheet.cells)), after);
  assert.equal(f.getBackupCount(), 1);
});

test("a failed private backup prevents all migration writes", () => {
  const f = fixture({ legacy: true }), api = f.rawContext;
  prepareProfileWorkbook(f);
  f.book.copy = () => { throw new Error("Sample backup permission error"); };
  const before = JSON.stringify(Object.entries(f.sheets).map(([name, sheet]) => [name, sheet.cells]));
  assert.throws(() => api.getData({ year: 2027 }), /backup permission/);
  assert.equal(JSON.stringify(Object.entries(f.sheets).map(([name, sheet]) => [name, sheet.cells])), before);
  assert.equal(f.getLockCount(), 0);
});

test("year-scoped snapshots retain lifetime group totals and global saved choices", () => {
  const f = fixture(), api = f.context;
  f.expense.getRange(2, f.config.layout.journal.date).setValue(new Date(Date.UTC(2026, 11, 31)));
  const before = api.getData({ year: 2026 });
  addSavedTransaction(api, { requestId: "multi_year_expense_2027", type: "expense", description: "Known item", category: "Food",
    date: "2027-01-04", amount: 75, trip: "2026 Holiday" });
  const next = api.getData({ year: 2027 });
  assert.equal(next.transactions.length, 1);
  assert.equal(next.transactions[0].date, "2027-01-04");
  assert.equal(next.config.year, 2027);
  assert.deepEqual(next.mappings.expense, before.mappings.expense);
  assert.deepEqual(next.trips, before.trips);
  assert.equal(next.lifetimeGroups["2026 Holiday"].amount, 125);
  assert.equal(next.lifetimeGroups["2026 Holiday"].count, 2);
  assert.equal(next.previousDecemberExpense, 50);
  assert.equal(api.getData({ year: 2026 }).transactions.length, 1);
  assert.ok(next.years.includes(2026) && next.years.includes(2027));
});

test("month decisions are keyed by year and invalid year requests do not write receipts", () => {
  const f = fixture(), api = f.context;
  api.setMonthStatus({ year: 2026, month: 1, status: "Complete", requestId: "month_year_2026_status" });
  api.setMonthStatus({ year: 2027, month: 1, status: "In progress", requestId: "month_year_2027_status" });
  assert.equal(api.getData({ year: 2026 }).monthStatus[0], "Complete");
  assert.equal(api.getData({ year: 2027 }).monthStatus[0], "In progress");
  assert.equal(api.getData({ year: 2028 }).monthStatus[0], "Not started");
  assert.throws(() => api.setMonthStatus({ year: 10000, month: 1, status: "Complete", requestId: "month_invalid_year_status" }), /Choose a year/);
  assert.equal(f.properties["request:month_invalid_year_status"], undefined);
  for (const year of [0, 1899, 10000, 2026.5, "bad"]) assert.throws(() => api.getData({ year }), /Choose a year/);
});

test("automatic schedules span years, clamp leap anniversaries and respect end dates", () => {
  const f = fixture(), api = f.context, input = { action: "save", type: "expense", description: "Known item", category: "Food",
    amount: 19, firstDate: "2026-12-31", endDate: "2027-02-28", requestId: "schedule_across_years" };
  api.automaticToday_ = () => "2027-03-31";
  api.saveAutomaticEntry(input);
  assert.deepEqual(Array.from(api.getData({ year: 2027 }).transactions.filter(entry => entry.reviewNote.startsWith("Automatic entry:")), entry => entry.date), ["2027-01-31", "2027-02-28"]);
  assert.equal(api.getData({ year: 2027 }).transactions.filter(entry => entry.reviewNote.startsWith("Automatic entry:")).length, 2);
  assert.equal(api.getData({ year: 2026 }).transactions.filter(entry => entry.reviewNote.startsWith("Automatic entry:")).length, 1);
  assert.deepEqual(Array.from(api.automaticDueDates_("2028-02-29", "2032-02-29", 12, "months")),
    ["2028-02-29", "2029-02-28", "2030-02-28", "2031-02-28", "2032-02-29"]);
  assert.throws(() => api.saveAutomaticEntry({ ...input, endDate: "2026-12-01", requestId: "schedule_invalid_end" }), /End date/);
  api.saveAutomaticEntry({ ...input, id: input.requestId, endDate: undefined, requestId: "schedule_preserve_end" });
  assert.equal(api.automaticEntries_(f.book)[0].endDate, "2027-02-28");
});

async function optimizationBrowser(intl = Intl) {
  const elements = new Map();
  const element = (selector) => {
    if (!elements.has(selector))
      elements.set(selector, {
        value: "",
        innerHTML: "",
        textContent: "",
        dataset: {},
        classList: { add() {}, remove() {}, toggle() {} },
        addEventListener() {},
        setAttribute() {},
        focus() {},
        setSelectionRange() {},
      });
    return elements.get(selector);
  };
  const browser = vm.createContext({
    console,
    Intl: intl,
    Date,
    crypto,
    setTimeout: () => 0,
    window: {},
    document: {
      querySelector: element,
      querySelectorAll: () => [],
      addEventListener() {},
    },
  });
  vm.runInContext(browserSource, browser);
  await new Promise((resolve) => setImmediate(resolve));
  browser.data = JSON.parse(JSON.stringify(fixture().context.getData()));
  vm.runInContext("state.data=data;state.month=0;", browser);
  return browser;
}

test("browser reuses number/date formatters and responds to in-place regional setting changes", async () => {
  let numbers = 0,
    dates = 0;
  const browser = await optimizationBrowser({
    NumberFormat: function (...args) {
      numbers++;
      return new Intl.NumberFormat(...args);
    },
    DateTimeFormat: function (...args) {
      dates++;
      return new Intl.DateTimeFormat(...args);
    },
    supportedValuesOf: Intl.supportedValuesOf,
  });
  const formatted = vm.runInContext(
    'Array.from({length:1000},()=>[money(1234.5),short(1234.5),currencySymbol(),dateLabel("2026-01-04")])',
    browser,
  );
  assert.equal(
    formatted[0][0],
    new Intl.NumberFormat("en-IN", {
      style: "currency",
      currency: "INR",
      maximumFractionDigits: 2,
    }).format(1234.5),
  );
  assert.deepEqual(Array.from(formatted[999]), Array.from(formatted[0]));
  assert.equal(numbers, 3);
  assert.equal(dates, 1);
  assert.equal(
    vm.runInContext(
      'state.data.config.locale="en-US";state.data.config.currency="USD";money(1234.5)',
      browser,
    ),
    "$1,234.50",
  );
  assert.equal(numbers, 4);
  assert.equal(
    vm.runInContext('dateLabel("2026-01-04")', browser),
    new Intl.DateTimeFormat("en-US", {
      day: "numeric",
      month: "short",
      year: "numeric",
    }).format(new Date("2026-01-04T12:00:00")),
  );
  assert.equal(dates, 2);
});

test("single-pass cash flow keeps monthly and all-recorded totals including refunds and missing dates", async () => {
  const browser = await optimizationBrowser();
  browser.entries = Array.from({ length: 2000 }, (_, i) => ({
    type: ["expense", "income", "investment"][i % 3],
    date:
      i % 31 === 0
        ? ""
        : `${i % 37 === 0 ? 2025 : 2026}-${String((i % 12) + 1).padStart(2, "0")}-04`,
    amount: i % 19 === 0 ? null : i % 17 === 0 ? -2.5 : 3.25,
  }));
  vm.runInContext("state.data.transactions=entries;", browser);
  const totals = vm.runInContext("cashFlowTotals()", browser);
  for (const type of ["expense", "income", "investment"]) {
    for (let month = 0; month < 12; month++)
      assert.equal(
        totals.months[type][month],
        vm.runInContext(
          `sum(monthly(${JSON.stringify(type)},${month}))`,
          browser,
        ),
      );
    assert.equal(
      totals.annual[type],
      browser.entries
        .filter((t) => t.type === type)
        .reduce((value, t) => value + (Number(t.amount) || 0), 0),
    );
  }
  const chart = vm.runInContext("chart()", browser);
  assert.equal((chart.match(/<rect /g) || []).length, 36);
  const before = JSON.stringify(browser.entries);
  vm.runInContext("chart();cashFlowDashboard();overview();", browser);
  assert.equal(JSON.stringify(browser.entries), before);
});

test("phone navigation opens a focus-contained drawer, closes on selection, and resets on desktop", async () => {
  const elements = new Map(),
    listeners = new Map();
  let resize;
  const media = {
    matches: true,
    addEventListener(type, callback) {
      assert.equal(type, "change");
      resize = callback;
    },
  };
  let document;
  const element = (selector) => {
    if (!elements.has(selector)) {
      const classes = new Set();
      const node = {
        value: "",
        innerHTML: "",
        textContent: "",
        dataset: {},
        attributes: {},
        classList: {
          add(name) {
            classes.add(name);
          },
          remove(name) {
            classes.delete(name);
          },
          toggle(name, on) {
            on ? classes.add(name) : classes.delete(name);
          },
          contains(name) {
            return classes.has(name);
          },
        },
        addEventListener() {},
        setAttribute(key, value) {
          this.attributes[key] = value;
        },
        removeAttribute(key) {
          delete this.attributes[key];
        },
        focus() {
          document.activeElement = this;
        },
        setSelectionRange() {},
      };
      elements.set(selector, node);
    }
    return elements.get(selector);
  };
  const views = [
    "overview",
    "transactions",
    "dashboards",
    "review",
    "payments",
  ];
  const buttons = views.map((view) => {
    const button = element("nav:" + view);
    button.dataset.view = view;
    return button;
  });
  element("#navigationPanel").querySelectorAll = () => [
    element("#closeMobileMenu"),
    ...buttons,
  ];
  document = {
    body: element("body"),
    activeElement: null,
    querySelector: element,
    querySelectorAll: (selector) => (selector === "[data-view]" ? buttons : []),
    addEventListener(type, callback) {
      listeners.set(type, callback);
    },
  };
  const browser = vm.createContext({
    Intl,
    Date,
    crypto,
    setTimeout: () => 0,
    window: {},
    matchMedia: () => media,
    document,
  });
  vm.runInContext(browserSource, browser);
  await new Promise((resolve) => setImmediate(resolve));
  browser.data = JSON.parse(JSON.stringify(fixture().context.getData()));
  vm.runInContext("state.data=data;render();", browser);
  const toggle = element("#mobileMenuButton"),
    panel = element("#navigationPanel"),
    backdrop = element("#navigationBackdrop");
  assert.equal(panel.inert, true);
  toggle.onclick();
  assert.equal(toggle.attributes["aria-expanded"], "true");
  assert.equal(panel.inert, false);
  assert.equal(panel.attributes["aria-modal"], "true");
  assert.equal(element("#mainWorkspace").inert, true);
  assert.equal(document.body.classList.contains("mobile-menu-open"), true);
  assert.equal(backdrop.hidden, false);
  assert.equal(document.activeElement, element("#closeMobileMenu"));
  let prevented = 0;
  buttons.at(-1).focus();
  listeners.get("keydown")({
    key: "Tab",
    preventDefault() {
      prevented++;
    },
  });
  assert.equal(document.activeElement, element("#closeMobileMenu"));
  listeners.get("keydown")({
    key: "Tab",
    shiftKey: true,
    preventDefault() {
      prevented++;
    },
  });
  assert.equal(document.activeElement, buttons.at(-1));
  listeners.get("keydown")({
    key: "Escape",
    preventDefault() {
      prevented++;
    },
  });
  assert.equal(prevented, 3);
  assert.equal(toggle.attributes["aria-expanded"], "false");
  assert.equal(document.activeElement, toggle);
  for (const [index, view] of views.entries()) {
    toggle.onclick();
    buttons[index].onclick();
    assert.equal(vm.runInContext("state.view", browser), view);
    assert.equal(toggle.attributes["aria-expanded"], "false");
    assert.equal(element("#mainWorkspace").inert, false);
  }
  toggle.onclick();
  backdrop.onclick();
  assert.equal(backdrop.hidden, true);
  toggle.onclick();
  element("#closeMobileMenu").onclick();
  assert.equal(panel.inert, true);
  toggle.onclick();
  media.matches = false;
  resize();
  assert.equal(panel.inert, false);
  assert.equal(panel.attributes.role, undefined);
  assert.equal(document.body.classList.contains("mobile-menu-open"), false);
  toggle.onclick();
  assert.equal(toggle.attributes["aria-expanded"], "false");
  media.matches = true;
  resize();
  assert.equal(panel.inert, true);
});

async function pullRefreshBrowser() {
  const elements = new Map(),
    listeners = new Map(),
    changes = new Map(),
    requests = [];
  let drafts = [];
  const media = {
    matches: true,
    addEventListener(type, callback) {
      changes.set(type, callback);
    },
  };
  const element = (selector) => {
    if (!elements.has(selector))
      elements.set(selector, {
        value: "",
        innerHTML: "",
        textContent: "",
        dataset: {},
        attributes: {},
        classList: { add() {}, remove() {}, toggle() {} },
        addEventListener() {},
        setAttribute(key, value) {
          this.attributes[key] = value;
        },
        removeAttribute(key) {
          delete this.attributes[key];
        },
        focus() {},
        setSelectionRange() {},
      });
    return elements.get(selector);
  };
  const document = {
    body: element("body"),
    activeElement: null,
    scrollingElement: { scrollTop: 0 },
    querySelector: element,
    querySelectorAll: (selector) =>
      selector === "#content form input, #content form textarea" ? drafts : [],
    addEventListener(type, callback) {
      listeners.set(type, callback);
    },
  };
  const browser = vm.createContext({
    Intl,
    Date,
    crypto,
    setTimeout: () => 0,
    window: {},
    matchMedia: () => media,
    document,
  });
  vm.runInContext(browserSource, browser);
  await new Promise((resolve) => setImmediate(resolve));
  browser.data = JSON.parse(JSON.stringify(fixture().context.getData()));
  vm.runInContext(
    'state.data=data;state.view="transactions";state.month=4;state.search="Known";render();',
    browser,
  );
  const runner = {
    withSuccessHandler(handler) {
      this.success = handler;
      return this;
    },
    withFailureHandler(handler) {
      this.failure = handler;
      return this;
    },
    getData() {
      requests.push({ success: this.success, failure: this.failure });
    },
  };
  browser.google = { script: { run: runner } };
  browser.window.google = browser.google;
  const target = {
    closest() {
      return null;
    },
  };
  const event = (x, y, extra = {}) => ({
    target,
    touches: [{ clientX: x, clientY: y }],
    cancelable: true,
    preventDefault() {
      this.prevented = true;
    },
    ...extra,
  });
  return {
    browser,
    element,
    listeners,
    requests,
    media,
    document,
    event,
    changes,
    setDrafts(value) {
      drafts = value;
    },
  };
}

test("pull-to-refresh requests one snapshot, shows progress, and preserves page, month, and search", async () => {
  const f = await pullRefreshBrowser();
  f.listeners.get("touchstart")(f.event(100, 100));
  const pull = f.event(100, 140);
  f.listeners.get("touchmove")(pull);
  assert.equal(pull.prevented, true);
  assert.equal(f.element("#pullRefreshLabel").textContent, "Pull to refresh");
  f.listeners.get("touchmove")(f.event(100, 200));
  assert.equal(
    f.element("#pullRefreshLabel").textContent,
    "Release to refresh",
  );
  const finished = f.listeners.get("touchend")(
    f.event(100, 200, { touches: [] }),
  );
  assert.equal(f.requests.length, 1);
  assert.equal(f.element("#pullRefreshLabel").textContent, "Refreshing…");
  assert.equal(f.element("#pullRefreshIndicator").hidden, false);
  f.listeners.get("touchstart")(f.event(100, 100));
  f.listeners.get("touchmove")(f.event(100, 220));
  await f.listeners.get("touchend")(f.event(100, 220, { touches: [] }));
  assert.equal(f.requests.length, 1);
  const updated = JSON.parse(JSON.stringify(f.browser.data));
  updated.transactions[0].amount = 321;
  f.requests[0].success(updated);
  await finished;
  assert.equal(f.element("#pullRefreshIndicator").hidden, true);
  assert.equal(f.element("#refreshButton").disabled, false);
  assert.equal(
    vm.runInContext("state.data.transactions[0].amount", f.browser),
    321,
  );
  assert.equal(vm.runInContext("state.view", f.browser), "transactions");
  assert.equal(vm.runInContext("state.month", f.browser), 4);
  assert.equal(vm.runInContext("state.search", f.browser), "Known");
});

test("pull-to-refresh ignores short, cancelled, horizontal, nested, busy, draft, and desktop gestures", async () => {
  const f = await pullRefreshBrowser(),
    start = f.listeners.get("touchstart"),
    move = f.listeners.get("touchmove"),
    end = f.listeners.get("touchend");
  const finish = () => end(f.event(100, 220, { touches: [] }));
  start(f.event(100, 100));
  move(f.event(100, 140));
  await finish();
  start(f.event(100, 100));
  move(f.event(100, 220));
  move(f.event(100, 130));
  await finish();
  start(f.event(100, 100));
  move(f.event(230, 120));
  await finish();
  start(f.event(100, 100));
  move(f.event(100, 220));
  f.listeners.get("touchcancel")();
  await finish();
  start(f.event(100, 100));
  move(f.event(100, 220, { cancelable: false }));
  await finish();
  start(f.event(100, 100, { touches: [{}, {}] }));
  move(f.event(100, 220));
  await finish();
  for (const reason of [
    "scroll",
    "target",
    "focus",
    "modal",
    "drawer",
    "busy",
    "loading",
    "profile",
    "draft",
    "desktop",
  ]) {
    if (reason === "scroll") f.document.scrollingElement.scrollTop = 100;
    if (reason === "focus")
      f.document.activeElement = {
        closest() {
          return {};
        },
      };
    if (reason === "modal")
      f.element("#modalContainer").innerHTML = "<form>Draft</form>";
    if (reason === "drawer") f.element("#mobileMenuButton").onclick();
    if (reason === "busy") vm.runInContext("state.saveBusy=true", f.browser);
    if (reason === "loading") vm.runInContext("state.loading=true", f.browser);
    if (reason === "profile")
      vm.runInContext('state.view="profile"', f.browser);
    if (reason === "draft") {
      vm.runInContext('state.view="payments"', f.browser);
      f.setDrafts([{ value: "Unfinished description" }]);
    }
    if (reason === "desktop") f.media.matches = false;
    const target =
      reason === "target"
        ? {
            closest() {
              return {};
            },
          }
        : undefined;
    start(f.event(100, 100, target ? { target } : {}));
    move(f.event(100, 220));
    await finish();
    f.document.scrollingElement.scrollTop = 0;
    f.document.activeElement = null;
    f.element("#modalContainer").innerHTML = "";
    if (reason === "drawer") f.element("#closeMobileMenu").onclick();
    vm.runInContext(
      'state.loading=false;state.saveBusy=false;state.view="transactions"',
      f.browser,
    );
    f.setDrafts([]);
    f.media.matches = true;
  }
  assert.equal(f.requests.length, 0);
  assert.equal(f.element("#pullRefreshIndicator").hidden, true);
});

test("failed pull-to-refresh retains data, clears progress, and permits a new pull", async () => {
  const f = await pullRefreshBrowser();
  const pull = () => {
    f.listeners.get("touchstart")(f.event(100, 100));
    f.listeners.get("touchmove")(f.event(100, 220));
    return f.listeners.get("touchend")(f.event(100, 220, { touches: [] }));
  };
  const failed = pull();
  f.requests[0].failure(new Error("Synthetic connection failure"));
  await failed;
  assert.equal(f.element("#pullRefreshIndicator").hidden, true);
  assert.equal(vm.runInContext("state.loading", f.browser), false);
  assert.equal(
    vm.runInContext("state.data.transactions[0].amount", f.browser),
    50,
  );
  assert.match(
    f.element("#toastContainer").innerHTML,
    /Synthetic connection failure/,
  );
  const retry = pull();
  assert.equal(f.requests.length, 2);
  f.requests[1].success(f.browser.data);
  await retry;
  assert.equal(f.element("#pullRefreshIndicator").hidden, true);
});

function bulkFixture() {
  const f = fixture(),
    api = f.context,
    c = f.config.layout.journal;
  for (const type of ["expense", "income", "investment"]) {
    const sheet = f.sheets[f.resolve(f.config.sheets[type])];
    sheet.cells[1] = [...f.expense.cells[1]];
    sheet.cells[2] = [...sheet.cells[1]];
    sheet.cells[3] = [...sheet.cells[1]];
    sheet.cells[4] = [...sheet.cells[1]];
    sheet.cells[4][c.amount - 1] = 987;
    sheet.cells[4][c.duplicateIssue - 1] = "";
  }
  const entries = api
    .getData()
    .transactions.map(
      ({ type, row, fingerprint, decision, reviewNote, duplicateGroup }) => ({
        type,
        row,
        fingerprint,
        decision,
        reviewNote,
        duplicateGroup,
      }),
    );
  return { ...f, api, c, entries };
}

test("bulk Okay accepts all exact groups and preserves amounts and other validation issues", () => {
  const f = bulkFixture();
  f.expense.cells[4][f.c.otherIssues[0] - 1] = "Missing category";
  f.entries = f.api
    .getData()
    .transactions.map(
      ({ type, row, fingerprint, decision, reviewNote, duplicateGroup }) => ({
        type,
        row,
        fingerprint,
        decision,
        reviewNote,
        duplicateGroup,
      }),
    );
  f.entries[0].note = "Intentional payments";
  const before = f.api.getData().transactions.map((t) => t.amount);
  const input = {
    action: "okay",
    entries: f.entries,
    requestId: "bulk_okay_request",
  };
  assert.equal(f.api.bulkReview(input).count, 9);
  assert.equal(f.api.bulkReview(input).count, 9);
  const after = f.api.getData().transactions;
  assert.deepEqual(
    Array.from(after, (t) => t.amount),
    Array.from(before),
  );
  assert.equal(
    after.filter((t) => t.issues.includes("Possible duplicate")).length,
    0,
  );
  assert.equal(
    after.filter((t) => t.issues.includes("Missing category")).length,
    1,
  );
  assert.equal(after[0].reviewNote, "Intentional payments");
  assert.equal(after.find(t => t.type === "expense" && t.row === 5).decision, "Pending");
});

test("bulk delete keeps one per group across all journals, preserves unrelated records and retries safely", () => {
  const f = bulkFixture();
  const input = {
    action: "delete",
    entries: f.entries,
    confirmed: true,
    requestId: "bulk_delete_request",
  };
  assert.equal(f.api.bulkReview(input).count, 6);
  assert.equal(f.api.bulkReview(input).count, 6);
  for (const type of ["expense", "income", "investment"]) {
    const sheet = f.sheets[f.resolve(f.config.sheets[type])];
    assert.equal(
      sheet.cells[1][f.c.amount - 1],
      f.expense.cells[1][f.c.amount - 1],
    );
    assert.equal(sheet.cells[2][f.c.amount - 1], 987);
    assert.equal(sheet.getMaxRows(), 28);
  }
});

test("bulk deletion validates confirmation and the entire snapshot before any deletion", () => {
  for (const mutation of [
    "changed",
    "new",
    "removed",
    "missing",
    "confirmation",
    "reviewed",
  ]) {
    const f = bulkFixture();
    const input = {
      action: "delete",
      entries: f.entries,
      confirmed: true,
      requestId: "bulk_guard_" + mutation,
    };
    if (mutation === "reviewed") f.expense.cells[2][f.c.decision - 1] = "Okay";
    if (mutation === "changed") f.expense.cells[2][f.c.amount - 1] = 999;
    if (mutation === "new") f.expense.cells[5] = [...f.expense.cells[1]];
    if (mutation === "removed") f.expense.cells[2] = Array(30).fill("");
    if (mutation === "missing") input.entries = input.entries.slice(1);
    if (mutation === "confirmation") input.confirmed = false;
    const before = JSON.stringify(f.expense.cells);
    assert.throws(() => f.api.bulkReview(input), /changed|Confirm/);
    assert.equal(JSON.stringify(f.expense.cells), before);
    assert.equal(f.expense.getMaxRows(), 30);
  }
});

test("bulk deletion excludes accepted groups and distinguishes payment details", () => {
  const f = bulkFixture();
  for (let i = 1; i <= 3; i++) f.expense.cells[i][f.c.decision - 1] = "Okay";
  const investment = f.sheets[f.resolve(f.config.sheets.investment)];
  investment.cells[3][f.c.paymentDetail - 1] = "Other fictional source";
  const entries = f.api
    .getData()
    .transactions.map(
      ({ type, row, fingerprint, decision, reviewNote, duplicateGroup }) => ({
        type,
        row,
        fingerprint,
        decision,
        reviewNote,
        duplicateGroup,
      }),
    );
  assert.equal(
    f.api.bulkReview({
      action: "delete",
      entries,
      confirmed: true,
      requestId: "bulk_scope_request",
    }).count,
    3,
  );
  assert.equal(f.expense.getMaxRows(), 30);
  assert.equal(investment.getMaxRows(), 29);
  assert.equal(
    investment.cells[2][f.c.paymentDetail - 1],
    "Other fictional source",
  );
});

test("bulk review rejects oversized notes and wrong workspace without writing decisions", () => {
  for (const invalid of ["note", "workspace"]) {
    const f = bulkFixture();
    const input = {
      action: "okay",
      entries: f.entries,
      requestId: "bulk_invalid_" + invalid,
    };
    if (invalid === "note")
      input.entries[0].note = "x".repeat(f.config.limits.noteLength + 1);
    else input.workspaceRevision = 999;
    const before = JSON.stringify(f.expense.cells);
    assert.throws(() => f.api.bulkReview(input), /note|Workspace/);
    assert.equal(JSON.stringify(f.expense.cells), before);
  }
});

test("bulk Review UI confirms counts, sends notes and snapshot, and reuses request ID on retry", async () => {
  const nodes = new Map();
  const element = (key) => {
    if (!nodes.has(key))
      nodes.set(key, {
        innerHTML: "",
        textContent: "",
        value: "",
        hidden: false,
        classList: { add() {}, remove() {}, toggle() {} },
        addEventListener() {},
        setAttribute() {},
        focus() {},
      });
    return nodes.get(key);
  };
  const browser = vm.createContext({
    console,
    Intl,
    Date,
    crypto,
    setTimeout: () => 0,
    window: {},
    document: {
      querySelector: element,
      querySelectorAll: () => [],
      addEventListener() {},
    },
  });
  vm.runInContext(browserSource, browser);
  await new Promise((resolve) => setImmediate(resolve));
  browser.snapshot = {
    config: { year: 2026, locale: "en-US", currency: "USD", monthStatuses: [] },
    transactions: [2, 3, 4].map((row) => ({
      type: "expense",
      row,
      description: "Fictional snack",
      date: "2026-01-05",
      amount: 20,
      category: "Food",
      issues: ["Possible duplicate"],
      decision: "Pending",
      reviewNote: "",
      duplicateGroup: "group-a",
      fingerprint: "fp-" + row,
    })),
  };
  vm.runInContext(
    'state.data = snapshot; state.view = "review"; render(); refresh = async () => {}; var calls = []; rpc = async (name, payload) => { if(name === "getSubmissionStatus") return {status:"notStarted"}; calls.push({name,payload}); if (calls.length === 1) throw new Error("Network failure"); return {count:2}; };',
    browser,
  );
  assert.match(element("#content").innerHTML, /id="okayAll"/);
  assert.match(element("#content").innerHTML, /id="deleteAllDuplicates"/);
  element("#note_0").value = "Keep this review note";
  vm.runInContext('openBulkReview("delete", reviewRows());', browser);
  assert.match(
    element("#modalContainer").innerHTML,
    /Permanently delete 2 extra/,
  );
  assert.match(element("#modalContainer").innerHTML, /earliest entry/);
  assert.equal(browser.calls.length, 0);
  element("#cancelBulk").onclick();
  assert.equal(element("#modalContainer").innerHTML, "");
  vm.runInContext('openBulkReview("delete", reviewRows());', browser);
  await element("#confirmBulk").onclick();
  assert.match(vm.runInContext('transactionSaves.find(job => job.status === "failed").error', browser), /Network failure/);
  vm.runInContext('reviewTransactionSave(transactionSaves.find(job => job.status === "failed"))', browser);
  await element("#retryUnconfirmedSave").onclick();
  assert.equal(browser.calls[0].name, "bulkReview");
  assert.equal(
    browser.calls[0].payload.requestId,
    browser.calls[1].payload.requestId,
  );
  assert.equal(browser.calls[1].payload.confirmed, true);
  assert.equal(
    browser.calls[1].payload.entries[0].note,
    "Keep this review note",
  );
  assert.ok(browser.calls[1].payload.entries.every(entry => entry.note === "Keep this review note"));
  assert.equal(element("#modalContainer").innerHTML, "");
  vm.runInContext('openBulkReview("okay", reviewRows());', browser);
  assert.match(
    element("#modalContainer").innerHTML,
    /every transaction and amount unchanged/,
  );
  await element("#confirmBulk").onclick();
  assert.equal(browser.calls[2].payload.action, "okay");
});

test("edit refresh patches the current view, preserves focus/caret and scroll, and uses authoritative totals", async () => {
  const f = await pullRefreshBrowser(),
    b = f.browser;
  const search = f.element("#search"),
    viewport = { isConnected: true, scrollLeft: 85, scrollTop: 12 };
  search.isConnected = true;
  search.selectionStart = 1;
  search.selectionEnd = 4;
  search.selectionDirection = "backward";
  search.focus = (options) => {
    f.document.activeElement = search;
    search.focusOptions = options;
  };
  search.setSelectionRange = (start, end, direction) => {
    search.restored = [start, end, direction];
  };
  f.document.activeElement = search;
  f.document.querySelectorAll = (selector) =>
    selector === "#content .tablewrap, #content .chartwrap" ? [viewport] : [];
  b.scrollX = 3;
  b.scrollY = 420;
  b.scrollTo = (x, y) => {
    b.restoredScroll = [x, y];
  };
  vm.runInContext(
    "var patches = []; patchView = html => { patches.push(html); return true; };",
    b,
  );
  const content = f.element("#content").innerHTML;
  const task = vm.runInContext("refresh({incremental:true})", b);
  b.scrollX = 7;
  b.scrollY = 630;
  viewport.scrollLeft = 120;
  const updated = structuredClone(b.data);
  updated.transactions[0].amount = 321;
  f.requests[0].success(updated);
  assert.equal(await task, true);
  assert.equal(f.element("#content").innerHTML, content);
  assert.equal(b.patches.length, 1);
  assert.equal(vm.runInContext("rows()[0].amount", b), 321);
  assert.equal(f.document.activeElement, search);
  assert.deepEqual(search.restored, [1, 4, "backward"]);
  assert.equal(search.focusOptions.preventScroll, true);
  assert.equal(viewport.scrollLeft, 120);
  assert.deepEqual(b.restoredScroll, [7, 630]);
});

test("edit refresh waits for an earlier read and fetches again instead of leaving stale edited data", async () => {
  const f = await pullRefreshBrowser(),
    b = f.browser;
  const first = vm.runInContext("refresh()", b);
  const edit = vm.runInContext("refresh({incremental:true})", b);
  assert.equal(f.requests.length, 1);
  f.requests[0].success(structuredClone(b.data));
  await first;
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(f.requests.length, 2);
  const fresh = structuredClone(b.data);
  fresh.transactions[0].amount = 555;
  f.requests[1].success(fresh);
  assert.equal(await edit, true);
  assert.equal(vm.runInContext("rows()[0].amount", b), 555);
});

test("incremental refresh retains stale data on read failure and fully renders a different workspace", async () => {
  const f = await pullRefreshBrowser(),
    b = f.browser;
  vm.runInContext(
    "var patches = 0; patchView = () => { patches++; return true; };",
    b,
  );
  const initial = f.element("#content").innerHTML;
  const failure = vm.runInContext("refresh({incremental:true})", b);
  f.requests[0].failure(new Error("Snapshot unavailable"));
  assert.equal(await failure, false);
  assert.equal(b.patches, 0);
  assert.equal(f.element("#content").innerHTML, initial);
  assert.match(f.element("#connectionLabel").textContent, /stale/);
  const retry = vm.runInContext("refresh({incremental:true})", b);
  const next = structuredClone(b.data);
  next.workspaceRevision++;
  f.requests[1].success(next);
  assert.equal(await retry, true);
  assert.equal(b.patches, 0);
});

test("view context does not restore old focus or scrolling after navigation", async () => {
  const f = await pullRefreshBrowser(),
    b = f.browser;
  b.scrollTo = () => {
    throw new Error("Must not restore previous page scroll");
  };
  vm.runInContext(
    'var context = captureViewContext(); state.view="overview"; restoreViewContext(context);',
    b,
  );
});

async function paginationBrowser() {
  const f = await pullRefreshBrowser();
  f.browser.data.transactions = Array.from({ length: 155 }, (_, i) => ({
    type: "expense",
    row: i + 2,
    description: i === 0 ? "Needle offpage" : "Fictional item " + i,
    date: "2026-01-10",
    amount: i + 1,
    category: "Food",
    trip: "Fictional group",
    issues: [],
    fingerprint: "test-" + i,
  }));
  vm.runInContext(
    'state.data=data;state.view="transactions";state.month=0;state.type="all";state.search="";render();',
    f.browser,
  );
  return f;
}
const tableKeys = (html) =>
  [...html.matchAll(/data-transaction-key="([^"]+)"/g)].map(
    (match) => match[1],
  );

test("pagination exposes every matching record once across bounded pages", async () => {
  const f = await paginationBrowser(),
    b = f.browser,
    all = [];
  for (let page = 1; page <= 7; page++) {
    const html = vm.runInContext(
      `state.transactionPage=${page};transactions()`,
      b,
    );
    const keys = tableKeys(html);
    all.push(...keys);
    assert.equal(keys.length, page === 7 ? 5 : 25);
    assert.match(html, new RegExp(`Page ${page} of 7`));
    if (page === 1)
      assert.match(html, /aria-label="Previous transaction page" disabled/);
    if (page === 7)
      assert.match(html, /aria-label="Next transaction page" disabled/);
  }
  assert.equal(all.length, 155);
  assert.equal(new Set(all).size, 155);
  assert.equal(all[0], "expense:156");
  assert.equal(all.at(-1), "expense:2");
});

test("search scans beyond the visible page and resets pagination while month/type changes reset it too", async () => {
  const f = await paginationBrowser(),
    b = f.browser;
  vm.runInContext("state.transactionPage=5;render();", b);
  assert.equal(
    tableKeys(f.element("#content").innerHTML).includes("expense:2"),
    false,
  );
  f.element("#search").oninput({ target: { value: "Needle offpage" } });
  assert.deepEqual(tableKeys(f.element("#content").innerHTML), ["expense:2"]);
  assert.equal(vm.runInContext("state.transactionPage", b), 1);
  assert.doesNotMatch(
    f.element("#content").innerHTML,
    /aria-label="Transaction pages"/,
  );
  vm.runInContext(
    'state.search="";transactions();state.transactionPage=6;state.type="income";transactions();',
    b,
  );
  assert.equal(vm.runInContext("state.transactionPage", b), 1);
  vm.runInContext(
    'state.type="all";transactions();state.transactionPage=6;state.month=1;transactions();',
    b,
  );
  assert.equal(vm.runInContext("state.transactionPage", b), 1);
  assert.match(vm.runInContext("transactions()", b), /No transactions/);
});

test("pagination clamps after fewer results and keeps filtered investment totals independent of the visible page", async () => {
  const f = await paginationBrowser(),
    b = f.browser;
  vm.runInContext(
    "state.transactionPage=7;state.data.transactions=state.data.transactions.slice(0,50);var reduced=transactions();",
    b,
  );
  assert.equal(vm.runInContext("state.transactionPage", b), 2);
  assert.match(b.reduced, /Showing 26–50 of 50/);
  vm.runInContext(
    'state.data.transactions.forEach(t=>t.type="investment");state.view="transactions";state.type=["investment"];transactions();state.transactionPage=2;var html=transactions();',
    b,
  );
  assert.equal(tableKeys(b.html).length, 25);
  const total = vm.runInContext("money(sum(rows()))", b);
  assert.equal(b.html.split(total).length - 1, 1);
  assert.match(b.html, /<th>Expense group<\/th>/);
});

test("expense group records paginate while Overview shows five recent entries and three per method", async () => {
  const f = await paginationBrowser(),
    b = f.browser;
  vm.runInContext(
    'state.view="dashboards";state.dashboard="groups";state.trip="Fictional group";var grouped=trips();',
    b,
  );
  assert.equal(tableKeys(b.grouped).length, 25);
  assert.match(b.grouped, /Page 1 of 7/);
  vm.runInContext('state.view="overview";var overviewHtml=overview();', b);
  assert.equal((b.overviewHtml.match(/class="recent-description"/g) || []).length, 5);
  assert.equal(tableKeys(b.overviewHtml).filter(key => key.startsWith("overview-method-0|")).length, 3);
  assert.doesNotMatch(b.overviewHtml, /data-edit-row|data-delete-row|data-select-row|id="selectPageTransactions"|<th>Actions/);
  assert.doesNotMatch(b.overviewHtml, /aria-label="Transaction pages"/);
});

test("mobile transaction details toggle only the selected record and render accessible controls", async () => {
  const f = await pullRefreshBrowser(),
    b = f.browser;
  const entry = b.data.transactions[0],
    attributes = {},
    toggles = [];
  const button = {
    dataset: { detailsType: entry.type, detailsRow: String(entry.row) },
    firstChild: { nodeValue: "Details" },
    setAttribute: (name, value) => {
      attributes[name] = value;
    },
    closest: () => ({
      classList: { toggle: (name, open) => toggles.push([name, open]) },
    }),
  };
  f.document.querySelectorAll = (selector) =>
    selector === "[data-details-row]" ? [button] : [];
  vm.runInContext("bindContent([])", b);
  button.onclick();
  assert.equal(attributes["aria-expanded"], "true");
  assert.equal(button.firstChild.nodeValue, "Less details");
  const expanded = vm.runInContext("transactionTable(rows(),100,true)", b);
  assert.match(expanded, /transaction-record details-open/);
  assert.match(
    expanded,
    /aria-controls="transaction-expense-2-category transaction-expense-2-group transaction-expense-2-method transaction-expense-2-detail transaction-expense-2-actions"/,
  );
  assert.equal((expanded.match(/data-edit-row=/g) || []).length, 1);
  button.onclick();
  assert.equal(attributes["aria-expanded"], "false");
  assert.equal(button.firstChild.nodeValue, "Details");
  assert.deepEqual(toggles, [
    ["details-open", true],
    ["details-open", false],
  ]);
  assert.doesNotMatch(
    vm.runInContext("transactionTable(rows(),100,false)", b),
    /data-edit-row=|data-delete-row=/,
  );
  assert.doesNotMatch(
    vm.runInContext("transactionTable(rows(),100,true,false)", b),
    /Expense group/,
  );
});

test("mobile card expansion follows a successful edit but not shifted rows after deletion", async () => {
  const f = await pullRefreshBrowser(),
    b = f.browser;
  vm.runInContext(
    "var edited=rows()[0];expandedTransactions.add(transactionDetailKey(edited));",
    b,
  );
  const task = vm.runInContext(
    "refresh({incremental:true,editedTransaction:edited})",
    b,
  );
  const updated = structuredClone(b.data);
  updated.transactions[0].fingerprint = "after-edit";
  updated.transactions[0].amount = 444;
  f.requests[0].success(updated);
  assert.equal(await task, true);
  assert.equal(
    vm.runInContext(
      "expandedTransactions.has(transactionDetailKey(rows()[0]))",
      b,
    ),
    true,
  );
  const read = vm.runInContext("refresh()", b);
  const shifted = structuredClone(updated);
  shifted.transactions[0].fingerprint = "after-deleting-another-row";
  f.requests[1].success(shifted);
  assert.equal(await read, true);
  assert.equal(vm.runInContext("expandedTransactions.size", b), 0);
});

function reviewSnapshot(api) {
  return api
    .getData()
    .transactions.map(
      ({ type, row, fingerprint, decision, reviewNote, duplicateGroup }) => ({
        type,
        row,
        fingerprint,
        decision,
        reviewNote,
        duplicateGroup,
      }),
    );
}
function fragmentedDuplicates() {
  const f = fixture(),
    c = f.config.layout.journal;
  const pattern = [
    ["Group A", 50],
    ["Group A", 50],
    ["Unrelated", 999],
    ["Group A", 50],
    ["Group A", 50],
    ["Group B", 80],
    ["Group B", 80],
    ["Group B", 80],
    ["Group B", 80],
    ["Accepted", 120],
    ["Accepted", 120],
  ];
  for (const type of ["expense", "income", "investment"]) {
    const sheet = f.sheets[f.resolve(f.config.sheets[type])];
    sheet.cells.forEach((row) => row.fill(""));
    pattern.forEach(([description, amount], i) => {
      const row = sheet.cells[i + 1];
      row[c.description - 1] = description;
      row[c.amount - 1] = amount;
      row[c.date - 1] = 46026;
      row[c.category - 1] =
        type === "investment" ? f.config.categories.investment : "Food";
      row[c.duplicateIssue - 1] =
        description === "Unrelated" ? "" : "Possible duplicate";
      row[c.decision - 1] = description === "Accepted" ? "Okay" : "";
      row[c.reviewNote - 1] = "Preserve row " + (i + 2);
    });
  }
  return { ...f, c, api: f.context };
}

test("bulk Okay uses one decision batch and one contiguous note batch per journal", () => {
  const f = bulkFixture();
  const entries = f.entries.map((entry) => ({
    ...entry,
    note: entry.row === 2 ? "=SUM(1,2)" : "Reviewed " + entry.row,
  }));
  const input = {
    action: "okay",
    entries,
    requestId: "batch_review_notes_receipt",
  };
  assert.equal(f.api.bulkReview(input).count, 9);
  for (const type of ["expense", "income", "investment"]) {
    const sheet = f.sheets[f.resolve(f.config.sheets[type])];
    assert.equal(
      sheet.operations.filter((op) => op.kind === "rangeListWrite").length,
      1,
    );
    assert.deepEqual(
      sheet.operations.filter((op) => op.kind === "richText"),
      [{ kind: "richText", row: 2, col: f.c.reviewNote, height: 3, width: 1 }],
    );
    assert.equal(sheet.cells[1][f.c.reviewNote - 1], "=SUM(1,2)");
    assert.equal(sheet.cells[4][f.c.reviewNote - 1], "");
  }
  const counts = Object.values(f.sheets).map(
    (sheet) => sheet.operations.length,
  );
  f.api.bulkReview(input);
  assert.deepEqual(
    Object.values(f.sheets).map((sheet) => sheet.operations.length),
    counts,
  );
});

test("individual group Okay batches nonadjacent decisions and preserves other notes with relocated columns", () => {
  const f = fixture({
      apply(config) {
        config.layout.journal.decision = 28;
        config.layout.journal.reviewNote = 29;
      },
    }),
    api = f.context,
    c = f.config.layout.journal,
    sheet = f.expense;
  for (const row of [3, 5, 6]) sheet.cells[row - 1] = [...sheet.cells[1]];
  sheet.cells[3] = [...sheet.cells[1]];
  sheet.cells[3][c.amount - 1] = 999;
  sheet.cells[3][c.duplicateIssue - 1] = "";
  for (const row of [2, 3, 4, 5, 6])
    sheet.cells[row - 1][c.reviewNote - 1] = "Keep " + row;
  const snapshot = api.getData().transactions,
    clicked = snapshot.find((t) => t.row === 5);
  const members = snapshot.filter(
    (t) => t.duplicateGroup === clicked.duplicateGroup,
  );
  api.setReview({
    type: "expense",
    row: 5,
    fingerprint: clicked.fingerprint,
    entries: members.map(({ row, fingerprint }) => ({ row, fingerprint })),
    decision: "Okay",
    note: "=literal review text",
    requestId: "batch_single_group_receipt",
  });
  assert.deepEqual(
    sheet.operations
      .filter((op) => op.kind === "rangeListWrite")
      .map((op) => op.addresses),
    [["AB2:AB3", "AB5:AB6"]],
  );
  assert.equal(sheet.cells[3][c.decision - 1], "");
  assert.equal(sheet.cells[4][c.reviewNote - 1], "=literal review text");
  for (const row of [2, 3, 4, 6])
    assert.equal(sheet.cells[row - 1][c.reviewNote - 1], "Keep " + row);
});

test("bulk deletion groups consecutive extras bottom-up and repairs each journal once", () => {
  const f = fragmentedDuplicates(),
    api = f.api,
    c = f.c;
  const repairs = [],
    installs = [],
    originalRefresh = api.refreshDateArrays_,
    originalInstall = api.installDuplicateArray_;
  for (const type of ["expense", "income", "investment"]) {
    const sheet = f.sheets[f.resolve(f.config.sheets[type])];
    api.installDuplicateArray_(sheet);
    // The adapter stores formulas without calculating spill results; supply the
    // worksheet's duplicate flags below the live anchor for this fixture.
    for (let row = 3; row <= 12; row++)
      sheet.cells[row - 1][c.duplicateIssue - 1] =
        sheet.cells[row - 1][c.description - 1] === "Unrelated"
          ? ""
          : "Possible duplicate";

    sheet
      .getRange(2, c.dateDerived.year)
      .setFormula('=ARRAYFORMULA(IF(F2:F30="","",YEAR(F2:F30)))');
  }
  api.refreshDateArrays_ = (sheet, restore) => {
    repairs.push(sheet);
    return originalRefresh(sheet, restore);
  };
  api.installDuplicateArray_ = (sheet) => {
    installs.push(sheet);
    return originalInstall(sheet);
  };
  const input = {
    action: "delete",
    entries: reviewSnapshot(api),
    confirmed: true,
    requestId: "grouped_delete_all_receipt",
  };
  assert.equal(api.bulkReview(input).count, 18);
  assert.equal(repairs.length, 3);
  assert.equal(installs.length, 3);
  for (const type of ["expense", "income", "investment"]) {
    const sheet = f.sheets[f.resolve(f.config.sheets[type])];
    assert.deepEqual(
      sheet.operations.filter((op) => op.kind === "deleteRows"),
      [
        { kind: "deleteRows", row: 8, count: 3 },
        { kind: "deleteRows", row: 5, count: 2 },
        { kind: "deleteRows", row: 3, count: 1 },
      ],
    );
    assert.deepEqual(
      sheet.cells.slice(1, 6).map((row) => row[c.description - 1]),
      ["Group A", "Unrelated", "Group B", "Accepted", "Accepted"],
    );
    assert.deepEqual(
      sheet.cells.slice(1, 6).map((row) => row[c.reviewNote - 1]),
      [
        "Preserve row 2",
        "Preserve row 4",
        "Preserve row 7",
        "Preserve row 11",
        "Preserve row 12",
      ],
    );
    assert.match(sheet.getRange(2, c.dateDerived.year).getFormula(), /F2:F24/);
    assert.match(
      sheet.getRange(2, c.duplicateIssue).getFormula(),
      /\$B\$2:\$B\$24/,
    );
  }
  api.bulkReview(input);
  assert.equal(repairs.length, 3);
  assert.equal(installs.length, 3);
});

test("fragmented review queues use bounded decision batches without writing intervening rows", () => {
  const f = fixture(),
    api = f.context,
    c = f.config.layout.journal,
    sheet = f.expense;
  sheet.insertRowsAfter(30, 1000);
  const source = [...sheet.cells[1]];
  for (let i = 0; i < 501; i++) sheet.cells[2 * i + 1] = [...source];
  const input = {
    action: "okay",
    entries: reviewSnapshot(api),
    requestId: "fragmented_review_receipt",
  };
  assert.equal(api.bulkReview(input).count, 501);
  assert.deepEqual(
    sheet.operations
      .filter((op) => op.kind === "rangeListWrite")
      .map((op) => op.addresses.length),
    [250, 250, 1],
  );
  assert.equal(
    sheet.operations.filter((op) => op.kind === "richText").length,
    0,
  );
  for (let row = 3; row < 1002; row += 2)
    assert.equal(sheet.cells[row - 1][c.decision - 1], "");
});

test("partially failed grouped deletions repair formulas and block replay before another row can be removed", () => {
  for (const failAfterWrite of [false, true]) {
    const f = fragmentedDuplicates(),
      api = f.api,
      c = f.c,
      sheet = f.expense;
    sheet
      .getRange(2, c.dateDerived.year)
      .setFormula('=ARRAYFORMULA(IF(F2:F30="","",YEAR(F2:F30)))');
    const input = {
      action: "delete",
      entries: reviewSnapshot(api),
      confirmed: true,
      requestId: "partial_batch_delete_" + failAfterWrite,
    };
    const original = sheet.deleteRows.bind(sheet);
    let calls = 0;
    sheet.deleteRows = (row, count) => {
      calls++;
      if (calls === 2 && !failAfterWrite)
        throw new Error("Simulated deletion failure");
      original(row, count);
      if (calls === 2 && failAfterWrite)
        throw new Error("Simulated lost response");
    };
    assert.throws(() => api.bulkReview(input), /Simulated/);
    const after = JSON.stringify(sheet.cells);
    assert.match(
      sheet.getRange(2, c.dateDerived.year).getFormula(),
      new RegExp("F2:F" + sheet.getMaxRows()),
    );
    assert.throws(() => api.bulkReview(input), /may already have started/);
    assert.equal(calls, 2);
    assert.equal(JSON.stringify(sheet.cells), after);
    assert.equal(
      sheet.cells.filter((row) => row[c.description - 1] === "Unrelated")
        .length,
      1,
    );
    assert.equal(
      sheet.cells.filter((row) => row[c.description - 1] === "Accepted").length,
      2,
    );
  }
});

test("partially failed decision batches block replay without rewriting notes or later journals", () => {
  const f = bulkFixture(),
    sheet = f.expense;
  const original = sheet.getRangeList.bind(sheet);
  let calls = 0;
  sheet.getRangeList = (addresses) => {
    const range = original(addresses),
      write = range.setValue;
    range.setValue = (value) => {
      calls++;
      write(value);
      throw new Error("Simulated decision response loss");
    };
    return range;
  };
  const input = {
    action: "okay",
    entries: f.entries,
    requestId: "partial_decision_receipt",
  };
  assert.throws(() => f.api.bulkReview(input), /Simulated/);
  const after = JSON.stringify(sheet.cells);
  assert.throws(() => f.api.bulkReview(input), /may already have started/);
  assert.equal(calls, 1);
  assert.equal(JSON.stringify(sheet.cells), after);
  assert.equal(
    f.sheets[f.resolve(f.config.sheets.income)].operations.length,
    0,
  );
});

test("generated duplicate and date anchors are not rewritten when already current", () => {
  const f = fixture(),
    api = f.context,
    sheet = f.expense,
    c = f.config.layout.journal;
  api.installDuplicateArray_(sheet);
  for (const [part, column] of Object.entries(c.dateDerived))
    sheet
      .getRange(2, column)
      .setFormula(
        '=ARRAYFORMULA(IF(F2:F30="","",' + part.toUpperCase() + "(F2:F30)))",
      );
  const writes = sheet.operations.filter(
    (op) => op.kind === "formulaWrite",
  ).length;
  api.installDuplicateArray_(sheet);
  api.refreshDateArrays_(sheet);
  assert.equal(
    sheet.operations.filter((op) => op.kind === "formulaWrite").length,
    writes,
  );
  sheet.getRange(2, c.dateDerived.year).setValue("");
  api.refreshDateArrays_(sheet, [c.dateDerived.year]);
  assert.match(
    sheet.getRange(2, c.dateDerived.year).getFormula(),
    /YEAR\(F2:F30\)/,
  );
  assert.equal(
    sheet.operations.filter((op) => op.kind === "formulaWrite").length,
    writes + 1,
  );
});

test("duplicate spill formula binds source values and numeric checks once", () => {
  const f = fixture(),
    formula = f.context.duplicateArrayFormula_(20001);
  assert.equal(formula.split("$C$2:$C$20001").length - 1, 1);
  assert.equal(formula.split("$F$2:$F$20001").length - 1, 1);
  assert.equal(formula.split("ISNUMBER(sourceAmounts)").length - 1, 1);
  assert.equal(formula.split("ISNUMBER(sourceDates)").length - 1, 1);
  assert.match(formula, /validAmounts\*validDates/);
  assert.match(formula, /SEQUENCE\(19999\)/);
});

test("capacity range rewriting preserves quoted text, deliberate subranges, and other sheets", () => {
  const f = fixture(),
    api = f.context;
  const caps = new Map([
    ["Year Journal", { before: 650, after: 900 }],
    ["Owner's Journal", { before: 30, after: 280 }],
  ]);
  const input =
    "=SUM('Year Journal'!$C$2:$C)+SUM('Year Journal'!F2:F650)+SUM('Year Journal'!C2:C10)+SUM('Other'!C2:C)+\"'Year Journal'!C2:C\"+SUM('Owner''s Journal'!B2:B)";
  const actual = api.boundJournalFormula_(input, caps);
  assert.match(actual, /\$C\$2:\$C\$900/);
  assert.match(actual, /F2:F900/);
  assert.match(actual, /C2:C10/);
  assert.match(actual, /'Other'!C2:C/);
  assert.match(actual, /"'Year Journal'!C2:C"/);
  assert.match(actual, /'Owner''s Journal'!B2:B280/);
  assert.equal(api.boundJournalFormula_(actual, caps), actual);
});

test("growth bounds managed summary formulas in batches and preserves manual cells and status", () => {
  const f = fixture(),
    api = f.context,
    dashboard = f.sheets[f.resolve(f.config.dashboardSheet)];
  const expense = f.resolve(f.config.sheets.expense),
    income = f.resolve(f.config.sheets.income);
  dashboard.getRange(12, 2).setFormula("=SUM('" + income + "'!$C$2:$C)");
  dashboard.getRange(12, 3).setFormula("=SUM('" + expense + "'!$C$2:$C$30)");
  dashboard.getRange(12, 4).setValue(67);
  dashboard.getRange(12, 6).setValue("Complete");
  dashboard
    .getRange(12, 8)
    .setFormula("=FILTER('" + expense + "'!G2:G,'" + expense + '\'!B2:B<>"")');
  dashboard.getRange(30, 3).setFormula("=SUM('" + expense + "'!C2:C)");
  dashboard.operations = [];
  api.ensureJournalCapacity_(f.expense, 31, f.book);
  assert.match(dashboard.getRange(12, 2).getFormula(), /\$C\$2:\$C\$30/);
  assert.match(dashboard.getRange(12, 3).getFormula(), /\$C\$2:\$C\$280/);
  assert.match(dashboard.getRange(12, 8).getFormula(), /G2:G280/);
  assert.equal(dashboard.getRange(12, 4).getValues()[0][0], 67);
  assert.equal(dashboard.getRange(12, 6).getValues()[0][0], "Complete");
  assert.equal(
    dashboard.getRange(30, 3).getFormula(),
    "=SUM('" + expense + "'!C2:C)",
  );
  assert.deepEqual(
    dashboard.operations
      .filter((op) => op.kind === "formulaWrite")
      .map(({ row, col, height, width }) => ({ row, col, height, width })),
    [
      { row: 12, col: 2, height: 1, width: 2 },
      { row: 12, col: 8, height: 1, width: 1 },
    ],
  );
  dashboard.operations = [];
  api.ensureJournalCapacity_(f.expense, 100, f.book);
  api.getData();
  assert.equal(dashboard.operations.length, 0);
});

test("managed bounds advance at successive capacity expansions and remain idempotent", () => {
  const f = fixture(),
    api = f.context,
    dashboard = f.sheets[f.resolve(f.config.dashboardSheet)];
  const name = f.resolve(f.config.sheets.expense);
  dashboard.getRange(12, 3).setFormula("=SUM('" + name + "'!C2:C)");
  api.ensureJournalCapacity_(f.expense, 31, f.book);
  assert.match(dashboard.getRange(12, 3).getFormula(), /C2:C280/);
  api.ensureJournalCapacity_(f.expense, 281, f.book);
  assert.match(dashboard.getRange(12, 3).getFormula(), /C2:C530/);
  dashboard.operations = [];
  api.refreshWorkbookFormulaRanges_(f.book, f.expense, 280);
  assert.equal(dashboard.operations.length, 0);
});

test("native Review source ranges follow growth without changing its decision logic or link cells", () => {
  const f = fixture(),
    api = f.context,
    review = new Sheet(),
    name = f.resolve(f.config.sheets.expense);
  f.sheets[f.resolve(f.config.reviewSheet)] = review;
  const formula =
    "=LET(entries,FILTER('" +
    name +
    "'!B2:B,'" +
    name +
    '\'!T2:T<>"Okay"),entries)';
  review.getRange(5, 1).setFormula(formula);
  review.getRange(5, 8).setValue("Preserve action");
  api.ensureJournalCapacity_(f.expense, 31, f.book);
  assert.equal(
    review.getRange(5, 1).getFormula(),
    formula.replace("B2:B", "B2:B280").replace("T2:T", "T2:T280"),
  );
  assert.equal(review.getRange(5, 8).getValues()[0][0], "Preserve action");
});

async function transactionFiltersBrowser() {
  const f = await paginationBrowser();
  f.browser.data.paymentOptions = {
    UPI: ["Example Pay"],
    "Bank transfer": ["Example Bank"],
  };
  f.browser.data.transactions = [
    [
      2,
      "2026-01-14",
      "expense",
      "Food",
      "Journey",
      "UPI",
      "Example Pay",
      "Before range",
    ],
    [
      3,
      "2026-01-15",
      "expense",
      "Food",
      "Journey",
      "UPI",
      "Example Pay",
      "Platform snack",
    ],
    [
      4,
      "2026-01-21",
      "expense",
      "Food",
      "Journey",
      "Bank transfer",
      "Example Bank",
      "Water",
      "Fictional note",
    ],
    [5, "2026-01-22", "expense", "Travel", "Journey", "Cash", "", "Train"],
    [6, "2026-03-31", "income", "Salary", "", "", "", "Salary"],
    [7, "2026-04-01", "investment", "Investments", "", "", "", "Fund"],
    [8, "2026-12-31", "expense", "Home", "", "", "Removed name", "Lamp"],
    [9, "2025-12-31", "expense", "Food", "", "", "", "Old year"],
    [10, "2027-01-01", "expense", "Food", "", "", "", "Next year"],
  ].map(
    ([
      row,
      date,
      type,
      category,
      trip,
      paymentMethod,
      paymentDetail,
      description,
      notes,
    ]) => ({
      row,
      date,
      type,
      category,
      trip,
      paymentMethod,
      paymentDetail,
      description,
      notes,
      amount: 10,
      issues: [],
      fingerprint: "filter-" + row,
    }),
  );
  return f;
}

test("transaction date presets and inclusive custom dates stay within the configured year", async () => {
  const f = await transactionFiltersBrowser(),
    b = f.browser;
  const keys = (code) =>
    tableKeys(vm.runInContext(code + ";transactions()", b));
  assert.equal(keys('state.transactionFilters.period="year"').length, 7);
  assert.deepEqual(
    keys(
      'state.transactionFilters.period="quarter";state.transactionFilters.quarter="2"',
    ),
    ["investment:7"],
  );
  assert.equal(keys('state.transactionFilters.quarter="1"').length, 5);
  assert.deepEqual(
    keys(
      'state.transactionFilters.period="custom";state.transactionFilters.from="2026-01-15";state.transactionFilters.to="2026-01-21"',
    ),
    ["expense:4", "expense:3"],
  );
  assert.deepEqual(keys('state.transactionFilters.to="2026-01-15"'), [
    "expense:3",
  ]);
  for (const end of ["", "2026-01-14", "2027-01-01"]) {
    b.testEnd = end;
    const html = vm.runInContext(
      "state.transactionFilters.to=testEnd;transactions()",
      b,
    );
    assert.match(
      html,
      end ? /Choose a valid start and end date/ : /Confirm From and To/,
    );
    assert.deepEqual(tableKeys(html), []);
  }
  vm.runInContext(
    'state.data.config.year=2028;state.month=1;state.transactionFilters.period="month";var leapRange=transactionDateRange()',
    b,
  );
  assert.deepEqual(Array.from(b.leapRange), ["2028-02-01", "2028-02-29"]);
});

test("transaction search covers visible payments, notes, groups, categories, dates and journal types", async () => {
  const f = await transactionFiltersBrowser(),
    b = f.browser;
  vm.runInContext('state.transactionFilters.period="year"', b);
  for (const [query, expected] of [
    ["UPI", 2],
    ["bank transfer", 1],
    ["Example Bank", 1],
    ["EXAMPLE PAY", 2],
    ["Fictional note", 1],
    ["Journey", 4],
    ["Food", 3],
    ["2026-01-21", 1],
    ["income", 1],
    ["Removed name", 0],
  ]) {
    b.query = query;
    assert.equal(
      tableKeys(vm.runInContext("state.search=query;transactions()", b)).length,
      expected,
      query,
    );
  }
});

test("transaction filters combine with search, reset pagination, retain all choices, and clear together", async () => {
  const f = await transactionFiltersBrowser(),
    b = f.browser;
  vm.runInContext(
    'state.transactionFilters.period="year";state.transactionFilters.category="Food";state.transactionFilters.method="UPI";state.transactionFilters.group="Journey";state.search="snack";state.transactionPage=6;var html=transactions()',
    b,
  );
  assert.deepEqual(tableKeys(b.html), ["expense:3"]);
  assert.equal(vm.runInContext("state.transactionPage", b), 1);
  assert.ok(vm.runInContext('transactionMultiSpec("category").options.some(([value]) => value === "Home")',b));
  assert.ok(vm.runInContext('transactionMultiSpec("method").options.some(([value]) => value === "Cash")',b));
  vm.runInContext(
    'state.search="";state.transactionFilters.category="";state.transactionFilters.method="__blank__";state.transactionFilters.group="__blank__";var blanks=transactions()',
    b,
  );
  assert.deepEqual(tableKeys(b.blanks), [
    "expense:8",
    "investment:7",
    "income:6",
  ]);
  vm.runInContext("bindContent([])", b);
  f.element("#clearTransactionFilters").onclick();
  assert.equal(vm.runInContext("state.transactionFilters.period", b), "month");
  assert.equal(vm.runInContext("state.transactionFilters.method", b), "");
  assert.equal(vm.runInContext("state.search", b), "");
  assert.equal(vm.runInContext("state.type", b), "all");
});

test("expanded filter controls support investment records in Transactions", async () => {
  const f = await transactionFiltersBrowser(),
    b = f.browser;
  vm.runInContext(
    'state.transactionFilters.period="custom";state.transactionFilters.from="2026-01-15";state.transactionFilters.to="2026-01-21";render()',
    b,
  );
  assert.equal(f.element("#monthSelect").hidden, true);
  const html = f.element("#content").innerHTML;
  assert.match(
    html,
    /id="transactionFilter-from" data-transaction-calendar="from"/,
  );
  assert.match(
    html,
    /id="transactionFilter-to" data-transaction-calendar="to"/,
  );
  vm.runInContext('state.view="transactions";state.month=3;state.type=["investment"];state.transactionFilters.period="month";state.transactionFilters.month=[3];render()', b);
  assert.equal(f.element("#monthSelect").hidden, true);
  assert.match(
    f.element("#content").innerHTML,
    /data-transaction-filter=/,
  );
  assert.deepEqual(tableKeys(f.element("#content").innerHTML), [
    "investment:7",
  ]);
});

async function calendarBrowser() {
  const f = await transactionFiltersBrowser();
  const original = f.document.querySelectorAll;
  f.document.querySelectorAll = (selector) => {
    if (selector !== "[data-calendar-date]") return original(selector);
    return [
      ...f
        .element("#modalContainer")
        .innerHTML.matchAll(
          /id="(calendarDay-\d+)" data-calendar-date="([^"]+)"[^>]*>/g,
        ),
    ].map((match) => {
      const button = f.element("#" + match[1]);
      button.id = match[1];
      button.dataset = { calendarDate: match[2] };
      button.disabled = match[0].includes(" disabled");
      return button;
    });
  };
  vm.runInContext(
    'state.transactionFilters.period="custom";render()',
    f.browser,
  );
  return f;
}

test("calendar day taps remain pending until its checkmark, then both confirmed dates filter automatically", async () => {
  const f = await calendarBrowser(),
    b = f.browser;
  vm.runInContext('openTransactionCalendar("from")', b);
  assert.equal(vm.runInContext("state.transactionFilters.from", b), "");
  assert.doesNotMatch(
    f.element("#modalContainer").innerHTML,
    /aria-pressed="true"/,
  );
  assert.doesNotMatch(
    f.element("#content").innerHTML,
    /Apply dates|applyTransactionDates/,
  );
  f.element("#calendarMonth").onchange({ target: { value: "0" } });
  const before = f.element("#content").innerHTML;
  f.element("#calendarDay-15").onclick();
  assert.equal(vm.runInContext("state.transactionFilters.from", b), "");
  assert.equal(f.element("#content").innerHTML, before);
  assert.match(
    f.element("#modalContainer").innerHTML,
    /data-calendar-date="2026-01-15"[^>]*aria-pressed="true"/,
  );
  f.element("#confirmCalendar").onclick();
  assert.equal(
    vm.runInContext("state.transactionFilters.from", b),
    "2026-01-15",
  );
  assert.deepEqual(tableKeys(f.element("#content").innerHTML), []);
  vm.runInContext('openTransactionCalendar("to")', b);
  f.element("#calendarDay-21").onclick();
  assert.equal(vm.runInContext("state.transactionFilters.to", b), "");
  f.element("#confirmCalendar").onclick();
  assert.equal(vm.runInContext("state.transactionFilters.to", b), "2026-01-21");
  assert.deepEqual(tableKeys(f.element("#content").innerHTML), [
    "expense:4",
    "expense:3",
  ]);
});

test("calendar Cancel, native dismissal and pending Reset leave confirmed dates and results unchanged", async () => {
  const f = await calendarBrowser(),
    b = f.browser;
  vm.runInContext(
    'state.transactionFilters.from="2026-01-15";state.transactionFilters.to="2026-01-21";render();openTransactionCalendar("from")',
    b,
  );
  const before = f.element("#content").innerHTML;
  f.element("#calendarDay-22").onclick();
  f.element("#cancelCalendar").onclick();
  assert.equal(
    vm.runInContext("state.transactionFilters.from", b),
    "2026-01-15",
  );
  assert.equal(f.element("#content").innerHTML, before);
  vm.runInContext('openTransactionCalendar("from")', b);
  f.element("#resetCalendar").onclick();
  assert.equal(
    vm.runInContext("state.transactionFilters.from", b),
    "2026-01-15",
  );
  // The real-browser suite exercises native Escape/cancel. This adapter has no
  // HTMLDialogElement, so exercise its shared cleanup path here.
  vm.runInContext("closeModal()", b);
  assert.equal(f.element("#modalContainer").innerHTML, "");
  assert.equal(f.element("#content").innerHTML, before);
  vm.runInContext('openTransactionCalendar("from")', b);
  f.element("#resetCalendar").onclick();
  f.element("#confirmCalendar").onclick();
  assert.equal(vm.runInContext("state.transactionFilters.from", b), "");
});

test("calendar To limits, equal dates and configured leap year boundaries are enforced", async () => {
  const f = await calendarBrowser(),
    b = f.browser;
  vm.runInContext(
    'state.transactionFilters.from="2026-01-22";openTransactionCalendar("to")',
    b,
  );
  assert.equal(f.element("#calendarDay-21").disabled, true);
  f.element("#calendarDay-21").onclick();
  assert.doesNotMatch(
    f.element("#modalContainer").innerHTML,
    /aria-pressed="true"/,
  );
  assert.equal(f.element("#calendarDay-22").disabled, false);
  f.element("#calendarDay-22").onclick();
  f.element("#confirmCalendar").onclick();
  assert.deepEqual(tableKeys(f.element("#content").innerHTML), ["expense:5"]);
  vm.runInContext(
    'state.data.config.year=2028;state.transactionFilters.from="2028-02-01";state.transactionFilters.to="";openTransactionCalendar("to")',
    b,
  );
  assert.match(
    f.element("#modalContainer").innerHTML,
    /data-calendar-date="2028-02-29"/,
  );
  f.element("#calendarMonth").onchange({ target: { value: "11" } });
  assert.match(
    f.element("#modalContainer").innerHTML,
    /id="calendarNext"[^>]* disabled/,
  );
  f.element("#calendarNext").onclick();
  assert.doesNotMatch(f.element("#modalContainer").innerHTML, /2029/);
});

test("a later From clears an invalid To only after the calendar checkmark", async () => {
  const f = await calendarBrowser(),
    b = f.browser;
  vm.runInContext(
    'state.transactionFilters.from="2026-01-15";state.transactionFilters.to="2026-01-21";render();openTransactionCalendar("from")',
    b,
  );
  f.element("#calendarDay-22").onclick();
  assert.equal(vm.runInContext("state.transactionFilters.to", b), "2026-01-21");
  f.element("#confirmCalendar").onclick();
  assert.equal(
    vm.runInContext("state.transactionFilters.from", b),
    "2026-01-22",
  );
  assert.equal(vm.runInContext("state.transactionFilters.to", b), "");
});

test("Transactions keeps the month selector in the filter panel and uses it to change results", async () => {
  const f = await transactionFiltersBrowser(),
    b = f.browser;
  vm.runInContext("render()", b);
  assert.equal(f.element("#monthSelect").hidden, true);
  assert.match(
    f.element("#content").innerHTML,
    /class="transaction-period-fields">[\s\S]*id="transactionFilter-period"[\s\S]*id="transactionFilter-month"/,
  );
  vm.runInContext('setTransactionFilterValues("month",["3"])',b);
  assert.equal(vm.runInContext("state.month", b), 3);
  assert.deepEqual(tableKeys(f.element("#content").innerHTML), [
    "investment:7",
  ]);
  vm.runInContext('state.view="overview";render()', b);
  assert.equal(f.element("#monthSelect").hidden, false);
});

test("category options follow journal type, include unused configured categories, and retain All", async () => {
  const f = await transactionFiltersBrowser(),
    b = f.browser;
  b.data.categories = {
    expense: ["Food", "Travel", "Unused expense"],
    income: ["Salary", "Unused income"],
    investment: ["Investments"],
  };
  vm.runInContext(
    'state.transactionFilters.period="year";state.transactionFilters.category="Food";bindContent([])',
    b,
  );
  vm.runInContext('setTransactionFilterValues("type",["income"])',b);
  assert.deepEqual(Array.from(vm.runInContext("state.transactionFilters.category", b)), []);
  const categoryOptions = () => vm.runInContext('JSON.stringify(transactionMultiSpec("category"))',b);
  assert.match(categoryOptions(), /All categories/);
  assert.match(categoryOptions(), /Unused income/);
  assert.doesNotMatch(categoryOptions(), /Food|Investments/);
  assert.deepEqual(tableKeys(f.element("#content").innerHTML), ["income:6"]);
  vm.runInContext('setTransactionFilterValues("type",["investment"])',b);
  assert.match(categoryOptions(), /Investments/);
  assert.doesNotMatch(categoryOptions(), /Salary|Food/);
  vm.runInContext('setTransactionFilterValues("type",["expense"])',b);
  assert.match(categoryOptions(), /Unused expense/);
  assert.doesNotMatch(categoryOptions(), /Salary|Investments/);
  vm.runInContext('setTransactionFilterValues("type",[])',b);
  assert.match(categoryOptions(), /Salary/);
  assert.match(categoryOptions(), /Investments/);
  assert.match(categoryOptions(), /Food/);
});

for (const type of ["expense", "income", "investment"]) {
  test(`${type} rejects nonpositive amounts without consuming the submission, then saves corrected input once`, () => {
    const f = fixture(),
      api = f.context;
    const input = {
      requestId: "correct_invalid_amount_" + type,
      type,
      description: "Known item",
      amount: 10,
      date: "2026-01-05",
      category: type === "investment" ? f.config.categories.investment : "Food",
      trip: "",
      notes: "",
    };
    const before = JSON.stringify(
      Object.values(f.sheets).map((sheet) => sheet.cells),
    );
    for (const amount of [
      0,
      -1,
      "",
      null,
      "not a number",
      Infinity,
      f.config.limits.maximumAmount + 1,
    ]) {
      assert.throws(
        () => addSavedTransaction(api, { ...input, amount }),
        /positive amount greater than 0/,
      );
      assert.equal(f.properties["request:" + input.requestId], undefined);
      assert.equal(
        JSON.stringify(Object.values(f.sheets).map((sheet) => sheet.cells)),
        before,
      );
      assert.equal(f.getLockCount(), 0);
    }
    const result = addSavedTransaction(api, input);
    const replay = addSavedTransaction(api, { ...input, amount: 20 });
    assert.equal(replay.row, result.row);
    assert.equal(
      f.sheets[f.resolve(f.config.sheets[type])].cells[result.row - 1][
        f.config.layout.journal.amount - 1
      ],
      10,
    );
    assert.equal(
      api
        .getData()
        .transactions.filter(
          (entry) => entry.type === type && entry.amount === 10,
        ).length,
      1,
    );
  });

  test(`${type} corrections can retry a rejected amount using the same request and fingerprint`, () => {
    const f = fixture(),
      api = f.context;
    const base = {
      type,
      description: "Known item",
      amount: 50,
      date: "2026-01-05",
      category: type === "investment" ? f.config.categories.investment : "Food",
      trip: "",
      notes: "",
    };
    const added = addSavedTransaction(api, {
      ...base,
      requestId: "seed_edit_retry_" + type,
    });
    const entry = api
      .getData()
      .transactions.find((t) => t.type === type && t.row === added.row);
    const input = {
      ...base,
      row: entry.row,
      fingerprint: entry.fingerprint,
      requestId: "edit_amount_retry_" + type,
    };
    assert.throws(
      () => api.updateTransaction({ ...input, amount: -10 }),
      /positive amount greater than 0/,
    );
    assert.equal(f.properties["request:" + input.requestId], undefined);
    assert.equal(
      api
        .getData()
        .transactions.find((t) => t.type === type && t.row === entry.row)
        .amount,
      50,
    );
    api.updateTransaction({ ...input, amount: 10 });
    api.updateTransaction({ ...input, amount: 20 });
    assert.equal(
      api
        .getData()
        .transactions.find((t) => t.type === type && t.row === entry.row)
        .amount,
      10,
    );
  });
}

test("transaction preflight lets users correct date, description, category, group and payment validation errors", () => {
  const f = fixture(),
    api = f.context;
  const base = {
    requestId: "correct_all_validation_fields",
    type: "expense",
    description: "Known item",
    amount: 10,
    date: "2026-01-05",
    category: "Food",
    trip: "",
    notes: "",
  };
  for (const invalid of [
    { date: "" },
    { description: "" },
    { category: "Missing category" },
    { trip: "Missing group" },
    { paymentMethod: "UPI", paymentDetail: "Unavailable app" },
  ]) {
    assert.throws(() => addSavedTransaction(api, { ...base, ...invalid }));
    assert.equal(f.properties["request:" + base.requestId], undefined);
  }
  assert.equal(addSavedTransaction(api, base).ok, true);
});

test("transaction retries remain blocked once a write starts, including partial add and edit failures", () => {
  for (const action of ["addTransaction", "updateTransaction"]) {
    const f = fixture(),
      api = f.context;
    const entry = api.getData().transactions[0];
    const input = {
      requestId: "partial_positive_write_" + action,
      type: "expense",
      description: "Known item",
      amount: 10,
      date: "2026-01-05",
      category: "Food",
      trip: "",
      notes: "",
      ...(action === "updateTransaction"
        ? { row: entry.row, fingerprint: entry.fingerprint }
        : {}),
    };
    let writes = 0;
    f.rawContext.writeTransaction_ = (sheet, row, values) => {
      writes++;
      sheet
        .getRange(row, f.config.layout.journal.amount)
        .setValue(values.amount);
      throw new Error("Simulated partial write");
    };
    assert.throws(() => api[action](input), /Simulated partial write/);
    assert.equal(
      JSON.parse(f.properties["request:" + input.requestId]).status,
      "started",
    );
    assert.throws(
      () => api[action]({ ...input, amount: 20 }),
      /may already have started/,
    );
    assert.equal(writes, 1);
    assert.equal(f.getLockCount(), 0);
  }
});

test("new-entry and edit forms require a positive amount with the decimal keyboard", async () => {
  const f = await pullRefreshBrowser(),
    b = f.browser;
  vm.runInContext("openEntry()", b);
  assert.match(
    f.element("#modalContainer").innerHTML,
    /id="entryAmount" type="number" inputmode="decimal" min="0\.01" step="0\.01"[^>]*required/,
  );
  vm.runInContext("openEntry(rows()[0])", b);
  assert.match(
    f.element("#modalContainer").innerHTML,
    /id="entryAmount" type="number" inputmode="decimal" min="0\.01" step="0\.01"[^>]*required/,
  );
});

for (const type of ["expense", "income", "investment"]) {
  test(`${type}: Manage edits choices and clears removed category references without moving adjacent lists`, () => {
    const f = fixture(), api = f.context, c = f.config.layout.lookup;
    api.getData();
    const master = f.sheets[f.config.lookupSheets[type]],
      original = type === "investment" ? "Investments" : "Food";
    const journals = Object.values(f.config.sheets).map(name => JSON.stringify(f.sheets[f.resolve(name)].cells));
    const groups = master.cells.map(row => row[c.trips - 1]);
    let n = 0;
    const manage = input => api.manageChoice({ type, ...input, requestId: `master_${type}_${++n}` });
    api.addLookupOption({ kind: "category", type, name: "Other", requestId: `other_category_${type}` });
    const renamed = { kind: "description", type, action: "edit", name: "Known item", newName: "Updated item",
      previousCategory: original, category: "Other", requestId: `rename_description_${type}` };
    assert.equal(api.manageChoice(renamed).ok, true);
    assert.equal(api.manageChoice(renamed).ok, true); // Completed request replay.
    assert.equal(api.getData().mappings[type][0].description, "Updated item");
    assert.equal(api.getData().mappings[type][0].category, "Other");
    manage({ kind: "category", action: "edit", name: "Other", newName: "General" });
    assert.equal(api.getData().mappings[type][0].category, "General");
    // Category removal clears dependent mappings instead of requiring a replacement.
    const removal = { kind: "category", type, action: "remove", name: "General", confirmed: true,
      requestId: `remove_category_${type}` };
    api.manageChoice(removal);
    assert.equal(api.getData().categories[type].includes("General"), false);
    assert.equal(api.getData().mappings[type][0].category, "");
    assert.throws(() => manage({ kind: "description", action: "remove", name: "Updated item",
      previousCategory: "" }), /Confirm/);
    manage({ kind: "description", action: "remove", name: "Updated item", previousCategory: "", confirmed: true });
    manage({ kind: "category", action: "remove", name: original, confirmed: true });
    assert.equal(api.getData().mappings[type].length, 0);
    assert.equal(api.getData().categories[type].length, 0);
    assert.equal(api.getData().categories[type].length, 0); // No default resurrection on refresh.
    assert.deepEqual(master.cells.map(row => row[c.trips - 1]), groups);
    const expected = journals.map(value => JSON.parse(value));
    if (type === "expense") expected[0][1][f.config.layout.journal.category - 1] = "";
    assert.deepEqual(Object.values(f.config.sheets).map(name => JSON.stringify(f.sheets[f.resolve(name)].cells)), expected.map(value => JSON.stringify(value)));
  });
}

test("payment types migrate once, allow default/name edits, delete dependent names and never resurrect", () => {
  const f = fixture(), api = f.context;
  const types = f.sheets[f.config.paymentTypesSheet] = new Sheet();
  types.cells[0][0] = "Custom payment type";
  types.cells[1][0] = "Wallet";
  let data = api.getData();
  assert.deepEqual(Array.from(data.config.paymentMethods), ["Bank transfer", "Card", "UPI", "Cash", "Wallet"]);
  api.managePaymentOption({ action: "add", method: "UPI", name: "Example app", requestId: "add_app_for_master_edit" });
  addSavedTransaction(api, { type: "expense", description: "Known item", amount: 20, date: "2026-10-21",
    category: "Food", paymentMethod: "UPI", paymentDetail: "Example app", requestId: "master_payment_history" });
  const history = JSON.stringify(f.expense.cells);
  const rename = { kind: "paymentType", action: "edit", name: "UPI", newName: "Mobile payment",
    requestId: "rename_default_payment_type" };
  api.manageChoice(rename);
  api.manageChoice(rename);
  data = api.getData();
  assert.equal(data.config.paymentMethods.includes("UPI"), false);
  assert.deepEqual(Array.from(data.paymentOptions["Mobile payment"]), ["Example app"]);
  api.manageChoice({ kind: "paymentName", action: "edit", method: "Mobile payment", name: "Example app",
    newName: '=literal "name"', requestId: "rename_payment_name_literal" });
  assert.deepEqual(Array.from(api.getData().paymentOptions["Mobile payment"]), ['=literal "name"']);
  const remove = { kind: "paymentType", action: "remove", name: "Mobile payment", confirmed: true,
    requestId: "remove_default_payment_type" };
  api.manageChoice(remove);
  api.manageChoice(remove);
  assert.equal(api.paymentRecords_(f.book).length, 0);
  for (const name of Array.from(api.getData().config.paymentMethods))
    api.manageChoice({ kind: "paymentType", action: "remove", name, confirmed: true,
      requestId: "remove_all_types_" + name.replaceAll(" ", "_") });
  assert.equal(api.getData().config.paymentMethods.length, 0);
  assert.equal(api.getData().config.paymentMethods.length, 0);
  assert.equal(JSON.stringify(f.expense.cells), history);
  api.addPaymentType({ name: "UPI", requestId: "recreate_removed_default" });
  assert.deepEqual(Array.from(api.getData().config.paymentMethods), ["UPI"]);
});

test("Manage rejects stale choices, conflicts, unsafe names and another workspace before writing", () => {
  const f = fixture(), api = f.context;
  api.getData();
  const original = JSON.stringify(f.sheets[f.config.lookupSheets.expense].cells);
  const edit = { kind: "description", type: "expense", name: "Known item", action: "edit",
    previousCategory: "Wrong", newName: "Changed", category: "Food", requestId: "stale_master_choice" };
  assert.throws(() => api.manageChoice(edit), /changed/);
  assert.equal(f.properties["request:stale_master_choice"], undefined);
  assert.throws(() => api.manageChoice({ ...edit, previousCategory: "Food", workspaceRevision: 99 }), /settings changed/);
  assert.equal(JSON.stringify(f.sheets[f.config.lookupSheets.expense].cells), original);
  assert.throws(() => api.manageChoice({ kind: "paymentType", name: "UPI", action: "edit", newName: "card",
    requestId: "conflicting_type_name" }), /already exists/);
  assert.throws(() => api.manageChoice({ kind: "paymentType", name: "UPI", action: "edit", newName: "__proto__",
    requestId: "unsafe_managed_type" }), /another payment method/);
  api.manageChoice({ ...edit, previousCategory: "Food" });
  assert.throws(() => api.manageChoice({ ...edit, previousCategory: "Food", requestId: "obsolete_master_choice" }), /changed/);
  f.setActiveEmail("different@example.test");
  assert.throws(() => api.manageChoice({ kind: "paymentType", name: "UPI", action: "remove", confirmed: true,
    requestId: "unauthorized_master_edit" }), /private/);
});

test("category renaming updates computed native categories and rejects the old choice", () => {
  const f = fixture(), api = f.context, c = f.config.layout.journal;
  api.getData();
  const lookup = f.sheets[f.resolve(f.config.lookupSheets.expense)];
  const masterColumn = f.config.layout.lookup.categoryOptions;
  let allowed = [];
  f.context.SpreadsheetApp.flush = () => {
    allowed = lookup.cells.slice(1).map(row => row[masterColumn - 1]);
  };
  f.context.SpreadsheetApp.flush();
  const sheet = f.expense, getRange = sheet.getRange.bind(sheet);
  sheet.getRange(2, c.category).setFormula('=VLOOKUP(B2,\'Item & Category\'!A:B,2,FALSE)');
  // Emulate Sheets' evaluated result, while getFormulas still exposes the real formula.
  sheet.getRange = (...args) => {
    const range = getRange(...args), values = range.getValues;
    range.getValues = () => values().map(row => row.map(value =>
      typeof value === "string" && value.startsWith("=VLOOKUP") ? "Food" : value));
    if (args[1] === c.category) {
      const write = range.setRichTextValues;
      range.setRichTextValues = values => {
        for (const [value] of values)
          if (!allowed.includes(value)) throw new Error("Choose a category from the list.");
        return write(values);
      };
    }
    return range;
  };
  api.manageChoice({ kind: "category", type: "expense", action: "edit", name: "Food", newName: "Meals",
    requestId: "freeze_native_history_category" });
  assert.equal(sheet.cells[1][c.category - 1], "Meals");
  const entry = api.getData().transactions[0];
  api.updateTransaction({ type: "expense", row: entry.row, fingerprint: entry.fingerprint,
    description: entry.description, category: "Meals", amount: 65, date: "2026-01-04",
    requestId: "edit_retained_historical_category" });
  assert.equal(api.getData().transactions[0].category, "Meals");
  assert.throws(() => addSavedTransaction(api, { type: "expense", description: "New entry", category: "Food", amount: 1,
    date: "2026-10-21", requestId: "reject_new_removed_category" }), /valid category/);
});

test("partial master deletion cannot replay after a lost or failed write", () => {
  const f = fixture(), api = f.context;
  api.getData();
  for (const name of ["First app", "Second app"])
    api.managePaymentOption({ action: "add", method: "UPI", name, requestId: "partial_master_" + name.replaceAll(" ", "_") });
  const sheet = f.sheets[f.config.paymentMethodsSheet], remove = sheet.deleteRow.bind(sheet);
  let calls = 0;
  sheet.deleteRow = row => { if (++calls === 2) throw new Error("Connection lost"); return remove(row); };
  const payload = { kind: "paymentType", action: "remove", name: "UPI", confirmed: true,
    requestId: "partial_delete_payment_type" };
  assert.throws(() => api.manageChoice(payload), /Connection lost/);
  assert.throws(() => api.manageChoice(payload), /may already have started/);
  assert.equal(calls, 2);
});

test("Manage UI confirms removals, edits every choice, refreshes selectors and escapes master names", async () => {
  const f = fixture(), elements = new Map();
  const element = selector => {
    if (!elements.has(selector)) elements.set(selector, {
      value: selector === "#entryType" ? "expense" : "", innerHTML: "", textContent: "",
      classList: { add() {}, remove() {}, toggle() {} }, addEventListener() {},
      setAttribute() {}, focus() {},
    });
    return elements.get(selector);
  };
  let buttons = [], calls = 0;
  const decode = value => value.replaceAll("&quot;", '"').replaceAll("&#39;", "'")
    .replaceAll("&lt;", "<").replaceAll("&gt;", ">").replaceAll("&amp;", "&");
  const runner = {
    withSuccessHandler(fn) { this.success = fn; return this; },
    withFailureHandler(fn) { this.failure = fn; return this; },
  };
  for (const name of ["getData", "manageChoice", "addLookupOption", "addPaymentType"])
    runner[name] = function(input) {
      if (name === "manageChoice") calls++;
      try { this.success(JSON.parse(JSON.stringify(f.context[name](input)))); }
      catch (error) { this.failure(error); }
    };
  const google = { script: { run: runner } };
  const browser = vm.createContext({ console, Intl, Date, crypto, google, setTimeout: () => 0,
    window: { google }, document: { querySelector: element, addEventListener() {},
      querySelectorAll(selector) {
        if (selector !== "[data-manage-choice]") return [];
        buttons = Array.from(element("#content").innerHTML.matchAll(/data-manage-choice="([^"]+)"/g),
          match => ({ dataset: { manageChoice: decode(match[1]) } }));
        return buttons;
      },
    },
  });
  vm.runInContext(browserSource, browser);
  await new Promise(resolve => setImmediate(resolve));
  const open = (kind, name, action) => buttons.find(button => {
    const choice = JSON.parse(button.dataset.manageChoice);
    return choice.kind === kind && choice.name === name && choice.action === action;
  }).onclick();
  vm.runInContext('state.manageSection="payments"; navigate("payments")', browser);
  for (const name of ["UPI", "Cash", "Card", "Bank transfer"])
    assert.ok(buttons.some(button => { const choice = JSON.parse(button.dataset.manageChoice);
      return choice.kind === "paymentType" && choice.name === name && choice.action === "remove"; }));
  open("paymentType", "UPI", "remove");
  assert.match(element("#modalContainer").innerHTML, /Confirm removal/);
  assert.equal(calls, 0);
  element("#cancelManageChoice").onclick();
  assert.equal(calls, 0);
  open("paymentType", "UPI", "remove");
  await element("#manageChoiceForm").onsubmit({ preventDefault() {} });
  assert.equal(f.context.getData().config.paymentMethods.includes("UPI"), false);
  browser.removed = { paymentMethod: "UPI", paymentDetail: "Old name" };
  assert.equal(vm.runInContext("visiblePaymentMethod(removed)", browser), "");
  open("paymentType", "Cash", "edit");
  element("#manageChoiceName").value = 'Wallet "<sample>"';
  await element("#manageChoiceForm").onsubmit({ preventDefault() {} });
  assert.doesNotMatch(element("#content").innerHTML, /<sample>/);
  assert.ok(f.context.getData().config.paymentMethods.includes('Wallet "<sample>"'));
  for (const type of ["expense", "income", "investment"]) {
    browser.journal = type;
    vm.runInContext('state.lookupType=journal; state.manageSection="descriptions"; navigate("payments")', browser);
    open("description", "Known item", "edit");
    element("#manageChoiceName").value = "Updated " + type;
    element("#manageChoiceCategory").value = type === "investment" ? "Investments" : "Food";
    await element("#manageChoiceForm").onsubmit({ preventDefault() {} });
    assert.equal(f.context.getData().mappings[type][0].description, "Updated " + type);
    open("description", "Updated " + type, "remove");
    await element("#manageChoiceForm").onsubmit({ preventDefault() {} });
    assert.equal(f.context.getData().mappings[type].length, 0);
    vm.runInContext('state.manageSection="categories"; render()', browser);
    open("category", type === "investment" ? "Investments" : "Food", "edit");
    element("#manageChoiceName").value = "Custom category";
    await element("#manageChoiceForm").onsubmit({ preventDefault() {} });
    assert.deepEqual(Array.from(f.context.getData().categories[type]), ["Custom category"]);
    open("category", "Custom category", "remove");
    await element("#manageChoiceForm").onsubmit({ preventDefault() {} });
    assert.equal(f.context.getData().categories[type].length, 0);
  }
  assert.equal(element("#modalContainer").innerHTML, "");
});

test("investment master migration updates only prepared future formulas and accepts custom categories", () => {
  const f = fixture(), api = f.context, c = f.config.layout.journal;
  api.getData();
  const sheet = f.sheets[f.resolve(f.config.sheets.investment)];
  sheet.getRange(3, c.category).setFormula('=IF(B3="","","Investments")');
  sheet.getRange(4, c.category).setFormula('=IF(B4="","","Investments")');
  sheet.getRange(5, c.category).setValue("Keep manual value");
  api.addLookupOption({ kind: "category", type: "investment", name: "Funds", requestId: "initialize_custom_investments" });
  assert.match(sheet.getRange(3, c.category).getFormula(), /XLOOKUP\(TRIM\(B3\)/);
  assert.match(sheet.getRange(3, c.category).getFormula(), /'Investment Items'!\$A\$2:\$A/);
  assert.match(sheet.getRange(4, c.category).getFormula(), /TRIM\(B4\)/);
  assert.equal(sheet.getRange(5, c.category).getValues()[0][0], "Keep manual value");
  const oldFormula = sheet.getRange(3, c.category).getFormula();
  api.addLookupOption({ kind: "category", type: "investment", name: "Bonds", requestId: "add_another_investment_category" });
  assert.equal(sheet.getRange(3, c.category).getFormula(), oldFormula);
  addSavedTransaction(api, { type: "investment", description: "Index fund", amount: 100, date: "2026-10-21",
    category: "Funds", requestId: "save_custom_investment_category" });
  assert.ok(api.getData().transactions.some(entry => entry.type === "investment" && entry.category === "Funds"));
});

test("removing an expense group clears matching tags and preserves all other financial data", () => {
  const f = fixture(), api = f.context, c = f.config.layout.lookup;
  api.getData();
  api.createExpenseGroup({ name: "Wedding", requestId: "new_group_to_preserve" });
  const master = f.sheets[f.config.lookupSheets.expense];
  const before = master.cells.map(row => row.slice());
  const journalBefore = Object.values(f.config.sheets).map(name => JSON.stringify(f.sheets[f.resolve(name)].cells));
  const input = { kind: "group", action: "remove", name: "2026 Holiday", requestId: "confirmed_group_removal" };
  assert.throws(() => api.manageChoice(input), /Confirm removal/);
  assert.equal(f.properties["request:confirmed_group_removal"], undefined);
  assert.equal(api.manageChoice({ ...input, confirmed: true }).ok, true);
  assert.equal(api.manageChoice({ ...input, confirmed: true }).ok, true);
  assert.deepEqual(Array.from(api.getData().trips), ["Wedding"]);
  master.cells.forEach((row, index) => row.forEach((value, column) => {
    if (column !== c.trips - 1) assert.equal(value, before[index][column]);
  }));
  const expected = journalBefore.map(text => JSON.parse(text));
  expected[0][1][f.config.layout.journal.trip - 1] = "";
  assert.deepEqual(Object.values(f.config.sheets).map(name => JSON.stringify(f.sheets[f.resolve(name)].cells)), expected.map(rows => JSON.stringify(rows)));
  assert.throws(() => api.manageChoice({ ...input, confirmed: true, requestId: "stale_removed_group" }), /changed/);
  api.createExpenseGroup({ name: "2026 Holiday", requestId: "readd_removed_group" });
  assert.ok(api.getData().trips.includes("2026 Holiday"));
});

test("group removal invalidates stale corrections and removed tags cannot be restored", () => {
  const f = fixture(), api = f.context;
  const entry = api.getData().transactions[0];
  api.manageChoice({ kind: "group", action: "remove", name: entry.trip, confirmed: true, requestId: "remove_used_expense_group" });
  const input = { type: "expense", description: entry.description, amount: 20, date: entry.date,
    category: entry.category, trip: entry.trip };
  assert.throws(() => addSavedTransaction(api, { ...input, requestId: "new_removed_expense_group" }), /Manage → Expense groups/);
  assert.throws(() => api.updateTransaction({ ...input, row: entry.row, fingerprint: entry.fingerprint,
    requestId: "stale_historical_expense_group" }), /changed/);
  const current = api.getData().transactions[0];
  assert.equal(current.trip, "");
  assert.throws(() => api.updateTransaction({ ...input, row: current.row, fingerprint: current.fingerprint,
    requestId: "restore_removed_expense_group" }), /Manage → Expense groups/);
  api.updateTransaction({ ...input, trip: "", row: current.row, fingerprint: current.fingerprint,
    requestId: "edit_ungrouped_transaction" });
  assert.equal(api.getData().transactions[0].amount, 20);
  assert.equal(api.getData().transactions[0].trip, "");
});

test("group removal batches only matching tags, preserves other groups and blocks partial replay", () => {
  const f = fixture(), api = f.context, c = f.config.layout.journal;
  api.getData();
  api.createExpenseGroup({ name: "Other group", requestId: "other_group_for_tag_clear" });
  f.expense.getRange(3, c.trip).setValue("Other group");
  f.expense.getRange(4, c.trip).setValue(" 2026 HOLIDAY ");
  f.expense.getRange(5, c.trip).setValue("2026 Holiday");
  const before = JSON.stringify(f.expense.cells), original = f.expense.getRange.bind(f.expense);
  let calls = [];
  f.expense.getRange = (...args) => {
    const range = original(...args), clear = range.clearContent;
    range.clearContent = () => {
      calls.push({ row: range.row, height: range.height, col: range.col, width: range.width });
      if (calls.length === 2) throw new Error("Connection lost");
      return clear();
    };
    return range;
  };
  const input = { kind: "group", action: "remove", name: "2026 Holiday", confirmed: true,
    requestId: "partial_group_tag_clear" };
  assert.throws(() => api.manageChoice(input), /Connection lost/);
  assert.throws(() => api.manageChoice(input), /may already have started/);
  assert.deepEqual(calls, [{ row: 2, height: 1, col: c.trip, width: 1 },
    { row: 4, height: 2, col: c.trip, width: 1 }]);
  assert.ok(api.getData().trips.includes("2026 Holiday"));
  f.expense.getRange = original;
  api.manageChoice({ ...input, requestId: "reconciled_group_tag_clear" });
  const expected = JSON.parse(before);
  for (const row of [2, 4, 5]) expected[row - 1][c.trip - 1] = "";
  assert.equal(JSON.stringify(f.expense.cells), JSON.stringify(expected));
  assert.equal(f.expense.cells[2][c.trip - 1], "Other group");
  assert.equal(api.getData().trips.includes("2026 Holiday"), false);
});

for (const type of ["expense", "income", "investment"]) {
  test(`${type}: deleted accounts/apps clear only matching details, and deleted methods clear both payment fields`, () => {
    const f = fixture(), api = f.context, c = f.config.layout.journal;
    api.getData();
    for (const [method, name] of [["Bank transfer", "Example savings"], ["Bank transfer", "Other savings"], ["UPI", "Example savings"]])
      api.managePaymentOption({ action: "add", method, name, requestId: "payment_ref_" + method.replaceAll(" ", "_") + name.replaceAll(" ", "_") });
    const sheet = f.sheets[f.resolve(f.config.sheets[type])];
    for (const [row, method, name] of [[2, "Bank transfer", "Example savings"], [3, "Bank transfer", "Other savings"],
      [4, "UPI", "Example savings"], [5, " bank TRANSFER ", " EXAMPLE savings "]]) {
      sheet.getRange(row, c.description).setValue("Recorded entry " + row);
      sheet.getRange(row, c.amount).setValue(100 + row);
      sheet.getRange(row, c.date).setValue(new Date("2026-10-21T12:00:00Z"));
      sheet.getRange(row, c.paymentMethod).setValue(method);
      sheet.getRange(row, c.paymentDetail).setValue(name);
    }
    const before = JSON.stringify(sheet.cells);
    const remove = { kind: "paymentName", action: "remove", method: "Bank transfer", name: "Example savings", confirmed: true,
      requestId: "delete_account_refs_" + type };
    api.manageChoice(remove);
    api.manageChoice(remove);
    const expected = JSON.parse(before);
    for (const row of [2, 5]) expected[row - 1][c.paymentDetail - 1] = "";
    assert.equal(JSON.stringify(sheet.cells), JSON.stringify(expected));
    api.manageChoice({ kind: "paymentType", action: "remove", name: "Bank transfer", confirmed: true,
      requestId: "delete_method_refs_" + type });
    for (const row of [2, 3, 5]) {
      expected[row - 1][c.paymentMethod - 1] = "";
      expected[row - 1][c.paymentDetail - 1] = "";
    }
    assert.equal(JSON.stringify(sheet.cells), JSON.stringify(expected));
    assert.equal(sheet.cells[3][c.paymentMethod - 1], "UPI");
    assert.equal(sheet.cells[3][c.paymentDetail - 1], "Example savings");
    api.addPaymentType({ name: "Bank transfer", requestId: "readd_method_refs_" + type });
    api.managePaymentOption({ action: "add", method: "Bank transfer", name: "Example savings", requestId: "readd_account_refs_" + type });
    assert.equal(JSON.stringify(sheet.cells), JSON.stringify(expected));
  });

  test(`${type}: removing descriptions/categories keeps transactions and exposes missing labels in Review`, () => {
    const f = fixture(), api = f.context, c = f.config.layout.journal;
    api.getData();
    const sheet = f.sheets[f.resolve(f.config.sheets[type])];
    const category = type === "investment" ? "Investments" : "Food";
    sheet.getRange(2, c.description).setValue("Known item");
    sheet.getRange(2, c.amount).setValue(80);
    sheet.getRange(2, c.date).setValue(new Date("2026-10-21T12:00:00Z"));
    sheet.getRange(2, c.category).setValue(category);
    sheet.getRange(2, c.decision).setValue("Okay");
    const before = JSON.stringify(sheet.cells);
    api.manageChoice({ kind: "description", action: "remove", type, name: "Known item", previousCategory: category,
      confirmed: true, requestId: "clear_description_" + type });
    let current = api.getData().transactions.find(entry => entry.type === type && entry.row === 2);
    assert.equal(current.description, "");
    assert.equal(current.category, category);
    assert.ok(current.issues.includes("Missing description"));
    assert.equal(current.decision, "Okay"); // Acceptance never suppresses missing required fields.
    api.manageChoice({ kind: "category", action: "remove", type, name: category, confirmed: true,
      requestId: "clear_category_" + type });
    current = api.getData().transactions.find(entry => entry.type === type && entry.row === 2);
    assert.equal(current.category, "");
    assert.ok(current.issues.includes("Missing description"));
    assert.ok(current.issues.includes("Missing category"));
    assert.equal(current.amount, 80);
    const expected = JSON.parse(before);
    expected[1][c.description - 1] = "";
    expected[1][c.category - 1] = "";
    assert.equal(JSON.stringify(sheet.cells), JSON.stringify(expected));
    api.addLookupOption({ kind: "description", type, name: "Corrected description", newCategory: "Corrected category",
      requestId: "repair_master_labels_" + type });
    api.updateTransaction({ type, row: current.row, fingerprint: current.fingerprint, description: "Corrected description",
      category: "Corrected category", amount: 80, date: current.date, notes: current.notes, trip: current.trip,
      requestId: "repair_transaction_labels_" + type });
    current = api.getData().transactions.find(entry => entry.type === type && entry.row === 2);
    assert.equal(current.issues.includes("Missing description"), false);
    assert.equal(current.issues.includes("Missing category"), false);
    assert.equal(current.amount, 80);
  });
}

test("category deletion retains descriptions with missing mappings so Manage can repair them", () => {
  const f = fixture(), api = f.context;
  api.getData();
  api.manageChoice({ kind: "category", type: "expense", action: "remove", name: "Food", confirmed: true,
    requestId: "delete_dependent_category" });
  let mapping = api.getData().mappings.expense.find(entry => entry.description === "Known item");
  assert.ok(mapping);
  assert.equal(mapping.category, "");
  api.addLookupOption({ kind: "category", type: "expense", name: "New category", requestId: "new_repair_category" });
  api.manageChoice({ kind: "description", type: "expense", action: "edit", name: "Known item", newName: "Known item",
    previousCategory: "", category: "New category", requestId: "repair_empty_mapping" });
  mapping = api.getData().mappings.expense.find(entry => entry.description === "Known item");
  assert.equal(mapping.category, "New category");
  assert.equal(api.getData().transactions[0].category, ""); // Correct the recorded entry in Review separately.
});

test("payment method clearing preserves gaps in custom layouts and blocks partial-write replay", () => {
  const f = fixture({ apply(config) { config.layout.journal.paymentMethod = 24; config.layout.journal.paymentDetail = 28; } });
  const api = f.context, c = f.config.layout.journal;
  api.getData();
  api.managePaymentOption({ action: "add", method: "UPI", name: "Example app", requestId: "custom_payment_ref" });
  f.expense.getRange(2, c.paymentMethod).setValue("UPI");
  f.expense.getRange(2, c.paymentDetail).setValue("Example app");
  f.expense.getRange(2, 26).setValue("Keep intervening field");
  const original = f.expense.getRange.bind(f.expense), calls = [];
  f.expense.getRange = (...args) => {
    const range = original(...args), clear = range.clearContent;
    range.clearContent = () => {
      calls.push({ col: range.col, width: range.width });
      if (calls.length === 2) throw new Error("Connection lost");
      return clear();
    };
    return range;
  };
  const input = { kind: "paymentType", action: "remove", name: "UPI", confirmed: true, requestId: "partial_method_clear" };
  assert.throws(() => api.manageChoice(input), /Connection lost/);
  assert.throws(() => api.manageChoice(input), /may already have started/);
  assert.deepEqual(calls, [{ col: 28, width: 1 }, { col: 24, width: 1 }]);
  assert.ok(api.getData().config.paymentMethods.includes("UPI"));
  assert.equal(f.expense.cells[1][25], "Keep intervening field");
  f.expense.getRange = original;
  api.manageChoice({ ...input, requestId: "reconciled_method_clear" });
  assert.equal(f.expense.cells[1][c.paymentMethod - 1], "");
  assert.equal(f.expense.cells[1][c.paymentDetail - 1], "");
  assert.equal(f.expense.cells[1][25], "Keep intervening field");
});

test("description deletion preserves a native computed category and Review names the missing field", () => {
  const f = fixture(), api = f.context, c = f.config.layout.journal;
  api.getData();
  const sheet = f.expense, original = sheet.getRange.bind(sheet);
  sheet.getRange(2, c.category).setFormula('=VLOOKUP(B2,\'Item & Category\'!A:B,2,FALSE)');
  sheet.getRange(2, c.otherIssues[1]).setValue("Incomplete entry");
  sheet.getRange(2, c.decision).setValue("Okay");
  sheet.getRange = (...args) => {
    const range = original(...args), values = range.getValues;
    range.getValues = () => values().map(row => row.map(value =>
      typeof value === "string" && value.startsWith("=VLOOKUP") ? "Food" : value));
    return range;
  };
  api.manageChoice({ kind: "description", type: "expense", action: "remove", name: "Known item", previousCategory: "Food",
    confirmed: true, requestId: "remove_native_description" });
  const current = api.getData().transactions[0];
  assert.equal(current.description, "");
  assert.equal(current.category, "Food");
  assert.deepEqual(Array.from(current.issues), ["Missing description"]);
  assert.equal(current.amount, 50);
});

test("legacy removed payment names clear references without clearing an active duplicate account", () => {
  for (const activeDuplicate of [false, true]) {
    const f = fixture(), api = f.context, c = f.config.layout.journal;
    api.getData();
    api.managePaymentOption({ action: "add", method: "UPI", name: "Example app", requestId: "legacy_account_setup" });
    const master = f.sheets[f.config.paymentMethodsSheet];
    master.getRange(2, 3).setValue("No");
    if (activeDuplicate) {
      master.getRange(3, 1).setValue("UPI");
      master.getRange(3, 2).setValue("Example app");
      master.getRange(3, 3).setValue("Yes");
    }
    f.expense.getRange(2, c.paymentMethod).setValue("UPI");
    f.expense.getRange(2, c.paymentDetail).setValue("Example app");
    const current = api.getData().transactions[0];
    assert.equal(current.paymentDetail, activeDuplicate ? "Example app" : "");
    assert.equal(current.paymentMethod, "UPI");
    assert.equal(current.amount, 50);
    assert.equal(api.paymentRecords_(f.book).some(record => record.removed), false);
  }
});


test("selected deletion validates all journals before writes and retries without deleting shifted rows", () => {
  const f = fixture(), api = f.context;
  api.getData();
  const expense = addSavedTransaction(api, {type:"expense", description:"Selected expense", amount:35,
    date:"2026-01-06", category:"Food", requestId:"bulk_select_expense"});
  const income = addSavedTransaction(api, {type:"income", description:"Selected income", amount:70,
    date:"2026-01-06", category:"Food", requestId:"bulk_select_income"});
  const entries = api.getData().transactions.filter(t =>
    t.type === "expense" && t.row === expense.row || t.type === "income" && t.row === income.row)
    .map(({type,row,fingerprint}) => ({type,row,fingerprint}));
  const before = JSON.stringify(Object.values(f.sheets).map(s => s.cells));
  const input = {entries, confirmed:true, requestId:"selected_delete_request"};
  assert.throws(() => api.deleteTransactions({...input,confirmed:false}), /Confirm/);
  assert.throws(() => api.deleteTransactions({...input,entries:[]}), /Select between/);
  assert.throws(() => api.deleteTransactions({...input,entries:[entries[0],entries[0]]}), /repeated/);
  assert.throws(() => api.deleteTransactions({...input,entries:[entries[0],{...entries[1],fingerprint:"stale"}]}), /changed/);
  assert.equal(JSON.stringify(Object.values(f.sheets).map(s => s.cells)),before);
  assert.equal(f.properties["request:"+input.requestId],undefined);
  assert.equal(api.deleteTransactions(input).count,2);
  const after = JSON.stringify(Object.values(f.sheets).map(s => s.cells));
  assert.equal(api.deleteTransactions(input).count,2);
  assert.equal(JSON.stringify(Object.values(f.sheets).map(s => s.cells)),after);
  assert.ok(api.getData().transactions.some(t => t.description === "Known item"));
});

test("selected deletion batches consecutive rows, keeps gaps, and blocks partial replay", () => {
  const f=fixture(),api=f.context;
  for(let i=0;i<5;i++) addSavedTransaction(api, {type:"expense",description:"Selection entry "+i,
    amount:10+i,date:"2026-01-08",category:"Food",requestId:"selected_row_setup_"+i});
  const entries=api.getData().transactions.filter(t => t.type === "expense" &&
    ["Selection entry 0","Selection entry 1","Selection entry 3"].includes(t.description));
  const expected=entries.map(t=>t.row).sort((a,b)=>a-b);
  const original=f.expense.deleteRows.bind(f.expense), calls=[];
  f.expense.deleteRows=(row,count)=>{ calls.push([row,count]); if(calls.length===2) throw new Error("Connection lost"); return original(row,count); };
  const input={entries:entries.map(({type,row,fingerprint})=>({type,row,fingerprint})),confirmed:true,requestId:"selected_partial_delete"};
  assert.throws(()=>api.deleteTransactions(input),/Connection lost/);
  assert.deepEqual(calls,[[expected[2],1],[expected[0],2]]);
  const after=JSON.stringify(f.expense.cells);
  assert.throws(()=>api.deleteTransactions(input),/may already have started/);
  assert.equal(JSON.stringify(f.expense.cells),after);
  assert.ok(api.getData().transactions.some(t=>t.description === "Selection entry 2"));
  assert.throws(()=>api.deleteTransactions({...input,requestId:"selected_stale_new_request"}),/changed/);
});


test("expense group renaming updates matching tags only and validates names before writing", () => {
  const f=fixture(),api=f.context,c=f.config.layout.journal;
  const data=api.getData(), old=data.trips[0];
  api.createExpenseGroup({name:"Other group",requestId:"rename_other_group"});
  f.expense.getRange(3,c.trip).setValue("Other group");
  f.expense.getRange(4,c.trip).setValue("  "+old.toUpperCase()+"  ");
  f.expense.getRange(5,c.trip).setValue(old);
  const before=JSON.stringify(f.expense.cells), original=data.transactions[0];
  const input={kind:"group",action:"edit",name:old,newName:"Family celebration",requestId:"rename_group_request"};
  for(const name of ["", "x".repeat(f.config.limits.groupNameLength+1), " OTHER GROUP "])
    assert.throws(()=>api.manageChoice({...input,newName:name}));
  assert.equal(JSON.stringify(f.expense.cells),before);
  assert.equal(f.properties["request:"+input.requestId],undefined);
  assert.equal(api.manageChoice(input).ok,true);
  assert.equal(api.manageChoice(input).ok,true);
  const expected=JSON.parse(before);for(const row of [2,4,5])expected[row-1][c.trip-1]=input.newName;
  assert.equal(JSON.stringify(f.expense.cells),JSON.stringify(expected));
  assert.ok(api.getData().trips.includes(input.newName));
  assert.ok(!api.getData().trips.includes(old));
  assert.throws(()=>api.deleteTransaction({...original,confirmed:true,requestId:"stale_group_rename_delete"}),/changed/);
  api.manageChoice({...input,name:input.newName,newName:"family CELEBRATION",requestId:"rename_case_only_group"});
  assert.equal(f.expense.cells[1][c.trip-1],"family CELEBRATION");
  api.manageChoice({...input,name:"family CELEBRATION",newName:"=SUM(A1:A9)",requestId:"rename_literal_group"});
  assert.ok(f.expense.operations.some(op => op.kind === "richText" && op.col === c.trip));
  assert.equal(f.expense.cells[1][c.trip-1],"=SUM(A1:A9)");
});

test("interrupted expense group renaming blocks replay and can be reconciled after refresh", () => {
  const f=fixture(),api=f.context,c=f.config.layout.journal;
  const old=api.getData().trips[0];f.expense.getRange(4,c.trip).setValue(old);
  const original=f.expense.getRange.bind(f.expense);let writes=0;
  f.expense.getRange=(...args)=>{
    const range=original(...args),set=range.setRichTextValues;
    range.setRichTextValues=value=>{if(++writes===2)throw new Error("Connection lost");return set(value)};
    return range;
  };
  const input={kind:"group",action:"edit",name:old,newName:"Renamed event",requestId:"partial_group_rename"};
  assert.throws(()=>api.manageChoice(input),/Connection lost/);
  assert.throws(()=>api.manageChoice(input),/may already have started/);
  assert.ok(api.getData().trips.includes(old));
  f.expense.getRange=original;
  api.manageChoice({...input,requestId:"reconciled_group_rename"});
  for(const row of [2,4])assert.equal(f.expense.cells[row-1][c.trip-1],"Renamed event");
  assert.ok(api.getData().trips.includes("Renamed event"));
});


for (const type of ["expense", "income", "investment"]) {
  test(`${type}: category renaming updates recorded categories and mappings without changing other data`, () => {
    const f=fixture(),api=f.context,c=f.config.layout.journal;
    api.getData();
    const old=type === "investment" ? "Investments" : "Food";
    const journal=f.sheets[f.resolve(f.config.sheets[type])];
    for (const [row,category] of [[2,old],[3,"Unrelated category"],[4,"  "+old.toUpperCase()+"  "],[5,old]]) {
      journal.getRange(row,c.description).setValue("Fictional entry "+row);
      journal.getRange(row,c.amount).setValue(10+row);
      journal.getRange(row,c.date).setValue(new Date("2026-10-24T12:00:00Z"));
      journal.getRange(row,c.category).setValue(category);
    }
    const before=JSON.stringify(journal.cells),data=api.getData();
    const stale=data.transactions.find(t=>t.type===type && t.row===2);
    const others=Object.keys(f.config.sheets).filter(t=>t!==type).map(t=>JSON.stringify(f.sheets[f.resolve(f.config.sheets[t])].cells));
    const input={kind:"category",action:"edit",type,name:old,newName:"Updated category",requestId:"rename_recorded_category_"+type};
    assert.equal(api.manageChoice(input).ok,true);
    assert.equal(api.manageChoice(input).ok,true);
    const expected=JSON.parse(before);for (const row of [2,4,5]) expected[row-1][c.category-1]="Updated category";
    assert.equal(JSON.stringify(journal.cells),JSON.stringify(expected));
    const current=api.getData();
    assert.equal(current.mappings[type][0].category,"Updated category");
    assert.ok(current.categories[type].includes("Updated category"));
    assert.ok(!current.categories[type].includes(old));
    assert.deepEqual(Object.keys(f.config.sheets).filter(t=>t!==type).map(t=>JSON.stringify(f.sheets[f.resolve(f.config.sheets[t])].cells)),others);
    assert.throws(()=>api.deleteTransaction({...stale,confirmed:true,requestId:"stale_category_delete_"+type}),/changed/);
  });
}

test("category rename preserves native computed category results and blocks interrupted replay", () => {
  const f=fixture(),api=f.context,c=f.config.layout.journal;
  api.getData();
  f.expense.getRange(2,c.category).setFormula("=LOOKUP_CATEGORY()");
  f.expense.getRange(4,c.category).setValue("Food");
  f.expense.getRange(4,c.description).setValue("Another fictional entry");
  const original=f.expense.getRange.bind(f.expense);let writes=0;
  f.expense.getRange=(...args)=>{
    const range=original(...args),get=range.getValues,set=range.setRichTextValues;
    range.getValues=()=>get().map(row=>row.map(value=>value==="=LOOKUP_CATEGORY()" ? "Food" : value));
    range.setRichTextValues=values=>{if(++writes===2)throw new Error("Connection lost");return set(values)};
    return range;
  };
  const input={kind:"category",action:"edit",type:"expense",name:"Food",newName:"New category",requestId:"interrupted_category_rename"};
  assert.throws(()=>api.manageChoice(input),/Connection lost/);
  assert.throws(()=>api.manageChoice(input),/may already have started/);
  f.expense.getRange=original;
  const lookup = f.sheets[f.resolve(f.config.lookupSheets.expense)];
  const column = f.config.layout.lookup.categoryOptions;
  const staged = lookup.cells.findIndex(row => row[column - 1] === "New category");
  assert.ok(staged > 0, "An interrupted rename leaves both names available");
  lookup.getRange(staged + 1, column).clearContent();
  api.manageChoice({...input,requestId:"reconciled_category_rename"});
  for(const row of [2,4])assert.equal(f.expense.cells[row-1][c.category-1],"New category");
  assert.equal(api.getData().mappings.expense[0].category,"New category");
});


test("transaction search matches plain, decimal, and displayed currency amounts with existing filters", async () => {
  const f=await transactionFiltersBrowser(),b=f.browser;
  vm.runInContext('state.transactionFilters.period="year";state.data.transactions[0].amount=1234.5;state.data.transactions[1].amount=987.65',b);
  const expected=vm.runInContext('state.data.transactions[0].type+":"+state.data.transactions[0].row',b);
  for (const query of ["1234", "1234.50", "1,234.50", "₹1,234.50"]) {
    b.query=query;
    assert.deepEqual(tableKeys(vm.runInContext('state.search=query;transactions()',b)),[expected]);
  }
  b.query="987.65";
  assert.equal(tableKeys(vm.runInContext('state.search=query;transactions()',b)).length,1);
  assert.equal(tableKeys(vm.runInContext('state.search="1234.50";state.transactionFilters.category="No matching category";transactions()',b)).length,0);
});


for (const [sourceType,type] of [["expense","investment"],["investment","expense"]]) {
  test(`${sourceType} to ${type}: moves one entry, preserves details and safely replays the completed request`, () => {
    const f=fixture(),api=f.context,c=f.config.layout.journal;
    api.getData();
    api.managePaymentOption({action:"add",method:"UPI",name:"Example app",requestId:"move_payment_setup_"+sourceType});
    const created=addSavedTransaction(api, {type:sourceType,description:"Fictional move",amount:123.45,date:"2026-10-24",
      category:sourceType==="expense"?"Food":"Investments",trip:sourceType==="expense"?"2026 Holiday":"",
      notes:"Preserve notes",paymentMethod:"UPI",paymentDetail:"Example app",requestId:"move_source_setup_"+sourceType});
    const source=api.getData().transactions.find(t=>t.type===sourceType&&t.row===created.row);
    const sheet=f.sheets[f.resolve(f.config.sheets[sourceType])];
    sheet.getRange(source.row,c.reviewNote).setValue("Preserve review note");
    const refreshed=api.getData().transactions.find(t=>t.type===sourceType&&t.row===created.row);
    const before=api.getData().transactions.length;
    const input={sourceType,type,row:source.row,fingerprint:refreshed.fingerprint,description:source.description,amount:source.amount,
      date:source.date,category:type==="expense"?"Food":"Investments",trip:"2026 Holiday",notes:source.notes,
      paymentMethod:source.paymentMethod,paymentDetail:source.paymentDetail,requestId:"move_transaction_"+sourceType};
    const result=api.updateTransaction(input);
    assert.equal(result.moved,true);assert.equal(result.sourceType,sourceType);
    assert.equal(api.updateTransaction(input).row,result.row);
    const data=api.getData();assert.equal(data.transactions.length,before);
    assert.ok(!data.transactions.some(t=>t.type===sourceType&&t.description===source.description));
    const moved=data.transactions.find(t=>t.type===type&&t.row===result.row);
    assert.equal(moved.description,source.description);assert.equal(moved.amount,123.45);assert.equal(moved.date,source.date);
    assert.equal(moved.notes,"Preserve notes");assert.equal(moved.paymentMethod,"UPI");assert.equal(moved.paymentDetail,"Example app");
    assert.equal(moved.trip,type==="expense"?"2026 Holiday":"");assert.equal(moved.decision,"Pending");assert.equal(moved.reviewNote,"Preserve review note");
    assert.ok(!data.mappings[type].some(m=>m.description===source.description));
    assert.ok(data.mappings[sourceType].some(m=>m.description===source.description));
    assert.equal(data.transactions.filter(t=>t.description===source.description).length,1);
  });
}

test("journal move preflight rejects stale rows, invalid destination fields, and income moves without writes", () => {
  const f=fixture(),api=f.context;const entry=api.getData().transactions[0];
  const input={...entry,sourceType:"expense",type:"investment",category:"Investments",requestId:"move_validation_request"};
  const before=JSON.stringify(Object.values(f.sheets).map(s=>s.cells));
  for(const invalid of [{amount:0},{category:"Not an investment category"},{fingerprint:"stale"},{type:"income"}])
    assert.throws(()=>api.updateTransaction({...input,...invalid}));
  assert.equal(JSON.stringify(Object.values(f.sheets).map(s=>s.cells)),before);
  assert.equal(f.properties["request:"+input.requestId],undefined);
  assert.equal(api.updateTransaction(input).moved,true);
});

test("failed destination writes preserve the original transaction and block move replay", () => {
  const f=fixture(),api=f.context,c=f.config.layout.journal;const entry=api.getData().transactions[0];
  const destination=f.sheets[f.resolve(f.config.sheets.investment)],original=destination.getRange.bind(destination);
  const sourceBefore=JSON.stringify(f.expense.cells);
  destination.getRange=(...args)=>{const range=original(...args);if(args[1]===c.amount)range.setValue=()=>{throw new Error("Connection lost")};return range};
  const input={...entry,sourceType:"expense",type:"investment",category:"Investments",requestId:"partial_move_destination"};
  assert.throws(()=>api.updateTransaction(input),/Connection lost/);
  assert.equal(JSON.stringify(f.expense.cells),sourceBefore);
  assert.throws(()=>api.updateTransaction(input),/may already have started/);
});

test("failed source removal keeps the complete destination, preserves source, and cannot replay", () => {
  const f=fixture(),api=f.context;const entry=api.getData().transactions[0];const before=JSON.stringify(f.expense.cells);
  f.expense.deleteRows=()=>{throw new Error("Connection lost")};
  const input={...entry,sourceType:"expense",type:"investment",category:"Investments",requestId:"partial_move_source_delete"};
  assert.throws(()=>api.updateTransaction(input),/Connection lost/);
  assert.equal(JSON.stringify(f.expense.cells),before);
  const moved=api.getData().transactions.filter(t=>t.type==="investment"&&t.description===entry.description);
  assert.equal(moved.length,1);assert.equal(moved[0].amount,entry.amount);
  assert.throws(()=>api.updateTransaction(input),/may already have started/);
  assert.equal(api.getData().transactions.filter(t=>t.type==="investment"&&t.description===entry.description).length,1);
});

test("edit form moves Expense to Investment and back with destination categories and explicit move notice", async () => {
  const f=fixture(),elements=new Map();
  const element=selector=>{
    if(!elements.has(selector))elements.set(selector,{value:"",innerHTML:"",textContent:"",classList:{add(){},remove(){},toggle(){}},addEventListener(){},setAttribute(){},focus(){}});
    return elements.get(selector);
  };
  let submitted;
  const runner={withSuccessHandler(fn){this.success=fn;return this},withFailureHandler(fn){this.failure=fn;return this},
    getData(){this.success(JSON.parse(JSON.stringify(f.context.getData())))},
    updateTransaction(input){submitted=input;try{this.success(f.context.updateTransaction(input))}catch(error){this.failure(error)}}};
  const google={script:{run:runner}};
  const browser=vm.createContext({console,Intl,Date,crypto,setTimeout:()=>0,google,window:{google},
    document:{querySelector:element,querySelectorAll:()=>[],addEventListener(){}}});
  vm.runInContext(browserSource,browser);await new Promise(resolve=>setImmediate(resolve));
  for(const [from,to] of [["expense","investment"],["investment","expense"]]){
    browser.entry=JSON.parse(JSON.stringify(f.context.getData().transactions.find(t=>t.type===from)));
    vm.runInContext("openEntry(entry)",browser);
    assert.equal(element("#entryType").disabled,false);
    assert.doesNotMatch(element("#entryType").innerHTML,/value="income"/);
    const amount=element("#entryAmount").value,date=element("#entryDate").value;
    element("#entryType").value=to;element("#entryType").onchange();
    assert.equal(element("#journalChangeNotice").hidden,false);
    assert.equal(element("#saveEntry").textContent,"Move transaction");
    assert.equal(element("#tripField").hidden,to!=="expense");
    assert.equal(element("#entryAmount").value,amount);assert.equal(element("#entryDate").value,date);
    assert.equal(element("#entryCategory").value,to==="expense"?"Food":"Investments");
    await element("#entryForm").onsubmit({preventDefault(){}});
    assert.equal(submitted.sourceType,from);assert.equal(submitted.type,to);
    assert.equal(element("#modalContainer").innerHTML,"");
    const data=f.context.getData();assert.equal(data.transactions.length,1);assert.equal(data.transactions[0].type,to);
    assert.equal(vm.runInContext('sum(monthly("expense",0))',browser),to==="expense"?50:0);
    assert.equal(vm.runInContext('sum(monthly("investment",0))',browser),to==="investment"?50:0);
  }
});

test("journal moves grow the destination and restore source array anchors when the first entry moves", () => {
  const f=fixture(),api=f.context,c=f.config.layout.journal;
  api.getData();api.installDuplicateArray_(f.expense);api.refreshDateArrays_(f.expense,Object.values(c.dateDerived));
  const destination=f.sheets[f.resolve(f.config.sheets.investment)];
  const last=destination.getMaxRows();
  destination.getRange(last,c.description).setValue("Keep existing last entry");
  destination.getRange(last,c.amount).setValue(90);
  const entry=api.getData().transactions.find(t=>t.type==="expense");
  const result=api.updateTransaction({...entry,sourceType:"expense",type:"investment",category:"Investments",requestId:"move_capacity_and_arrays"});
  assert.equal(result.row,last+1);assert.ok(destination.getMaxRows()>last);
  assert.match(f.expense.getRange(c.firstDataRow,c.duplicateIssue).getFormula(),/LET\(descriptions,/);
  for (const column of Object.values(c.dateDerived))
    assert.match(f.expense.getRange(c.firstDataRow,column).getFormula(),/ARRAYFORMULA/);
  assert.equal(destination.cells[last-1][c.description-1],"Keep existing last entry");
  assert.equal(api.getData().transactions.filter(t=>t.type==="expense").length,0);
});

test("transaction count and amount summarize every filtered page and sit between filters and journal", async () => {
  const f=await paginationBrowser(),b=f.browser;
  const summary=html=>html.match(/<section class="card transaction-summary"[\s\S]*?<\/section>/)[0];
  let original;
  for(const page of [1,4,7]){
    const html=vm.runInContext(`state.transactionPage=${page};transactions()`,b);
    assert.match(html,/<strong id="filteredTransactionCount">155<\/strong>/);
    assert.match(html,/<strong id="filteredTransactionTotal">₹12,090\.00<\/strong>/);
    assert.ok(html.indexOf('id="clearTransactionFilters"')<html.indexOf('id="transactionTotals"'));
    assert.ok(html.indexOf('id="transactionTotals"')<html.indexOf('<h2>Transaction journal</h2>'));
    if(original)assert.equal(summary(html),original);else original=summary(html);
  }
  const filtered=vm.runInContext('state.search="Needle offpage";transactions()',b);
  assert.match(filtered,/<strong id="filteredTransactionCount">1<\/strong>/);
  assert.match(filtered,/<strong id="filteredTransactionTotal">₹1\.00<\/strong>/);
  const empty=vm.runInContext('state.search="No matching record";transactions()',b);
  assert.match(empty,/<strong id="filteredTransactionCount">0<\/strong>/);
  assert.match(empty,/<strong id="filteredTransactionTotal">₹0\.00<\/strong>/);
  const investments=vm.runInContext('state.search="";state.type=["investment"];transactions()',b);
  assert.match(investments,/id="transactionTotals"/);
});

test("transaction totals respond to dates, journal/category filters, and mixed transaction amounts", async () => {
  const f=await transactionFiltersBrowser(),b=f.browser;
  const html=vm.runInContext('state.transactionFilters.period="year";transactions()',b);
  assert.match(html,/<strong id="filteredTransactionCount">7<\/strong>/);
  assert.match(html,/<strong id="filteredTransactionTotal">₹70\.00<\/strong>/);
  const custom=vm.runInContext('state.transactionFilters.period="custom";state.transactionFilters.from="2026-01-15";state.transactionFilters.to="2026-01-21";transactions()',b);
  assert.match(custom,/<strong id="filteredTransactionCount">2<\/strong>/);
  assert.match(custom,/<strong id="filteredTransactionTotal">₹20\.00<\/strong>/);
  const income=vm.runInContext('state.transactionFilters.period="year";state.type="income";transactions()',b);
  assert.match(income,/<strong id="filteredTransactionCount">1<\/strong>/);
  assert.match(income,/<strong id="filteredTransactionTotal">₹10\.00<\/strong>/);
  const updated=vm.runInContext('state.type="all";state.data.transactions[0].amount=25.5;transactions()',b);
  assert.match(updated,/<strong id="filteredTransactionTotal">₹85\.50<\/strong>/);
  const category=vm.runInContext('state.transactionFilters.category="Food";transactions()',b);
  assert.match(category,/<strong id="filteredTransactionCount">3<\/strong>/);
  assert.match(category,/<strong id="filteredTransactionTotal">₹45\.50<\/strong>/);
  const payment=vm.runInContext('state.transactionFilters.method="UPI";state.transactionFilters.group="Journey";transactions()',b);
  assert.match(payment,/<strong id="filteredTransactionCount">2<\/strong>/);
  assert.match(payment,/<strong id="filteredTransactionTotal">₹35\.50<\/strong>/);
});

test("transaction notes are escaped, retain line breaks, and stay available across pagination and search", async () => {
  const f=await paginationBrowser(),b=f.browser;
  b.note='Fictional note\n<script>alert("test")</script> & more';
  const first=vm.runInContext('state.data.transactions[154].notes=note;state.data.transactions[0].notes="Offpage note";transactions()',b);
  assert.match(first,/<th>Notes<\/th>/);
  assert.match(first,/class="transaction-notes"/);
  assert.match(first,/Fictional note\n&lt;script&gt;alert\(&quot;test&quot;\)&lt;\/script&gt; &amp; more/);
  assert.doesNotMatch(first,/<script>alert/);
  const last=vm.runInContext('state.transactionPage=7;transactions()',b);
  assert.match(last,/Offpage note/);
  const search=vm.runInContext('state.search="Offpage note";transactions()',b);
  assert.deepEqual(tableKeys(search),["expense:2"]);
  assert.match(search,/<strong id="filteredTransactionCount">1<\/strong>/);
  const unchanged=vm.runInContext('transactionTable(rows(),25,true,true)',b);
  assert.doesNotMatch(unchanged,/<th>Notes<\/th>/);
});

test("multi-select filters combine alternatives within each field and narrow across fields", async () => {
  const f = await transactionFiltersBrowser(), b = f.browser;
  const keys = code => tableKeys(vm.runInContext(code + ';transactions()', b));
  assert.equal(keys('state.transactionFilters.period="year";state.type=["expense","income"]').length, 6);
  assert.equal(keys('state.transactionFilters.category=["Food","Travel"]').length, 4);
  assert.deepEqual(keys('state.transactionFilters.method=["UPI","Bank transfer"]'), ["expense:4", "expense:3", "expense:2"]);
  assert.equal(keys('state.transactionFilters.category=[];state.transactionFilters.method=["UPI","__blank__"];state.transactionFilters.group=["Journey","__blank__"]').length, 4);
  assert.equal(keys('state.transactionFilters.group=["Journey"]').length, 2);
  const html = vm.runInContext('transactions()', b);
  assert.match(html, /<strong id="filteredTransactionCount">2<\/strong>/);
  assert.match(html, /<strong id="filteredTransactionTotal">₹20\.00<\/strong>/);
});

test("multiple months and quarters exclude gaps and All covers the configured year", async () => {
  const f = await transactionFiltersBrowser(), b = f.browser;
  const keys = code => tableKeys(vm.runInContext(code + ';transactions()', b));
  assert.equal(keys('state.transactionFilters.period="month";state.transactionFilters.month=["0","11"]').length, 5);
  assert.deepEqual(keys('state.transactionFilters.month=["0","3"]').sort(), ["expense:2","expense:3","expense:4","expense:5","investment:7"]);
  assert.equal(keys('state.transactionFilters.month=[]').length, 7);
  assert.equal(keys('state.transactionFilters.period="quarter";state.transactionFilters.quarter=["1","4"]').length, 6);
  assert.equal(keys('state.transactionFilters.quarter=[]').length, 7);
  assert.deepEqual(keys('state.transactionFilters.period="custom";state.transactionFilters.from="2026-01-15";state.transactionFilters.to="2026-01-21"'), ["expense:4","expense:3"]);
});

test("category multi-selection keeps valid choices when journal selections change", async () => {
  const f = await transactionFiltersBrowser(), b = f.browser;
  b.data.categories = {expense:["Food","Travel"],income:["Salary"],investment:["Investments"]};
  vm.runInContext('setTransactionFilterValues("type",["expense","income"]);setTransactionFilterValues("category",["Food","Salary"]);setTransactionFilterValues("type",["expense"])', b);
  assert.deepEqual(Array.from(vm.runInContext('state.transactionFilters.category',b)), ["Food"]);
  vm.runInContext('setTransactionFilterValues("type",["income"])',b);
  assert.deepEqual(Array.from(vm.runInContext('state.transactionFilters.category',b)), []);
});

test("multi-select dialog stages changes until Apply and supports cancelling and All", async () => {
  const f = await transactionFiltersBrowser(), b = f.browser;
  const original = f.browser.document.querySelectorAll.bind(f.browser.document);
  let boxes = [];
  f.browser.document.querySelectorAll = selector => {
    if (selector === '[data-multi-choice]') {
      boxes = [...f.element('#modalContainer').innerHTML.matchAll(/id="(transactionChoice-\d+)" data-multi-choice="([^"]+)"/g)].map(([,id,value]) => {
        const node = f.element('#'+id); node.dataset.multiChoice=value; return node;
      });
      return boxes;
    }
    return original(selector);
  };
  vm.runInContext('state.transactionFilters.period="year";openTransactionMultiSelect("category")',b);
  f.element('#transactionMultiAll').onchange({target:{checked:false}});
  const food = boxes.find(node => node.dataset.multiChoice === 'Food');
  food.checked=true; food.onchange();
  assert.equal(vm.runInContext('state.transactionFilters.category',b), '');
  f.element('#cancelTransactionMulti').onclick();
  assert.equal(vm.runInContext('state.transactionFilters.category',b), '');
  vm.runInContext('openTransactionMultiSelect("category")',b);
  f.element('#transactionMultiAll').onchange({target:{checked:false}});
  for (const value of ['Food','Travel']) { const box=boxes.find(node=>node.dataset.multiChoice===value);box.checked=true;box.onchange(); }
  f.element('#applyTransactionMulti').onclick();
  assert.deepEqual(Array.from(vm.runInContext('state.transactionFilters.category',b)), ['Food','Travel']);
  assert.equal(tableKeys(f.element('#content').innerHTML).length,4);
  vm.runInContext('openTransactionMultiSelect("category")',b);
  f.element('#transactionMultiAll').onchange({target:{checked:true}});
  f.element('#applyTransactionMulti').onclick();
  assert.deepEqual(Array.from(vm.runInContext('state.transactionFilters.category',b)), []);
  assert.equal(tableKeys(f.element('#content').innerHTML).length,7);
});

test("multi-selected filters keep totals stable across pages and reset paging on change", async () => {
  const f = await paginationBrowser(), b = f.browser;
  vm.runInContext('setTransactionFilterValues("type",["expense","investment"]);setTransactionFilterValues("category",["Food"])',b);
  for (const page of [1,4,7]) {
    const html=vm.runInContext('state.transactionPage='+page+';transactions()',b);
    assert.match(html,/<strong id="filteredTransactionCount">155<\/strong>/);
    assert.match(html,/<strong id="filteredTransactionTotal">₹12,090\.00<\/strong>/);
  }
  vm.runInContext('setTransactionFilterValues("month",["0","2"])',b);
  assert.equal(vm.runInContext('state.transactionPage',b),1);
  vm.runInContext('state.search="Needle offpage"',b);
  assert.deepEqual(tableKeys(vm.runInContext('transactions()',b)),['expense:2']);
});

async function descriptionJournalBrowser() {
  const f=fixture(), elements=new Map();
  const element=selector=>{
    if(!elements.has(selector)) elements.set(selector,{value:"",innerHTML:"",textContent:"",classList:{add(){},remove(){},toggle(){}},addEventListener(){},setAttribute(){},focus(){}});
    return elements.get(selector);
  };
  let submitted;
  const runner={withSuccessHandler(fn){this.success=fn;return this},withFailureHandler(fn){this.failure=fn;return this},
    getData(){this.success(JSON.parse(JSON.stringify(f.context.getData())))},
    addTransaction(input){submitted=input;this.success({ok:true,type:input.type,row:2})}};
  const google={script:{run:runner}};
  const browser=vm.createContext({console,Intl,Date,crypto,setTimeout:()=>0,google,window:{google},
    document:{querySelector:element,querySelectorAll:()=>[],addEventListener(){}}});
  vm.runInContext(browserSource,browser);await new Promise(resolve=>setImmediate(resolve));
  vm.runInContext(`state.data.categories={expense:["Food"],income:["Salary"],investment:["Funds"]};
    state.data.mappings={expense:[{description:"Lunch",category:"Food"}],income:[{description:"Monthly salary",category:"Salary"}],investment:[{description:"Example portfolio",category:"Funds"}]};
    openEntry()`,browser);
  element('#entryType').value='expense';element('#entryType').onchange();
  return {browser,element,submitted:()=>submitted};
}

test("known descriptions discover other journals and save new entries in the matched journal", async()=>{
  const {browser:b,element:e,submitted}=await descriptionJournalBrowser();
  e('#entryDate').value='2026-10-24';e('#entryAmount').value='123.45';e('#entryNotes').value='Fictional note';
  e('#entryDescription').value='Exam';e('#entryDescription').oninput();
  assert.match(e('#entryDescriptionTrigger span').textContent,/Exam/);
  assert.equal(e('#entryType').value,'expense');
  e('#entryDescription').value=' EXAMPLE PORTFOLIO ';e('#entryDescription').oninput();
  assert.equal(e('#entryType').value,'investment');assert.equal(e('#entryCategory').value,'Funds');
  assert.equal(e('#tripField').hidden,true);assert.equal(e('#knownDescriptions').innerHTML,'');
  assert.equal(e('#entryDate').value,'2026-10-24');assert.equal(e('#entryAmount').value,'123.45');assert.equal(e('#entryNotes').value,'Fictional note');
  await e('#entryForm').onsubmit({preventDefault(){}});
  assert.equal(submitted().type,'investment');assert.equal(submitted().category,'Funds');assert.equal(submitted().amount,'123.45');
});

test("description matching switches between all new-entry journals but leaves partial and unknown text alone",async()=>{
  const {element:e}=await descriptionJournalBrowser();
  for(const [description,type,category] of [['Monthly salary','income','Salary'],['Example portfolio','investment','Funds'],['Lunch','expense','Food']]){
    e('#entryDescription').value=description;e('#entryDescription').oninput();
    assert.equal(e('#entryType').value,type);assert.equal(e('#entryCategory').value,category);
    assert.equal(e('#paymentMethodField').hidden,type==='income');assert.equal(e('#tripField').hidden,type!=='expense');
  }
  for(const query of ['Monthly','Unknown description','']){
    e('#entryDescription').value=query;e('#entryDescription').oninput();assert.equal(e('#entryType').value,'expense');
  }
  assert.equal(e('#knownDescriptions').innerHTML,'');
});

test("shared description names prefer the current journal, avoid guessing, and never move edited entries automatically",async()=>{
  const {browser:b,element:e}=await descriptionJournalBrowser();
  vm.runInContext(`state.data.mappings.income.push({description:"Shared label",category:"Salary"});
    state.data.mappings.investment.push({description:"Shared label",category:"Funds"})`,b);
  e('#entryDescription').value='Shared';e('#entryDescription').oninput();
  assert.equal(e('#entryDescriptionTrigger span').textContent,"Shared");
  e('#entryDescription').value='Shared label';e('#entryDescription').oninput();assert.equal(e('#entryType').value,'expense');
  e('#entryType').value='income';e('#entryType').onchange();e('#entryDescription').oninput();
  assert.equal(e('#entryType').value,'income');assert.equal(e('#entryCategory').value,'Salary');
  vm.runInContext('openEntry(rows()[0])',b);
  e('#entryDescription').value='Example';e('#entryDescription').oninput();assert.equal(e('#knownDescriptions').innerHTML,'');
  e('#entryDescription').value='Example portfolio';e('#entryDescription').oninput();assert.equal(e('#entryType').value,'expense');
});

function bulkEditFixture() {
  const f=fixture(), api=f.context;
  addSavedTransaction(api, {type:'expense',description:'Second fictional entry',amount:25,date:'2026-01-08',category:'Food',notes:'Keep this note',requestId:'bulk_edit_second_entry'});
  return {...f,api,entries:()=>api.getData().transactions.map(({type,row,fingerprint})=>({type,row,fingerprint}))};
}

test('bulk edit updates only selected fields and rows, preserves formulas, and safely replays',()=>{
  const f=bulkEditFixture(), {api}=f,c=f.config.layout.journal;
  api.managePaymentOption({action:'add',method:'UPI',name:'Example app',requestId:'bulk_edit_add_account'});
  const before=api.getData().transactions, selected=f.entries().slice(0,1);
  const input={entries:selected,changes:{paymentMethod:'UPI',paymentDetail:'Example app'},confirmed:true,requestId:'bulk_edit_payment_request'};
  assert.equal(api.updateTransactions(input).count,1);
  const after=api.getData().transactions;
  const changed=after.find(t=>t.row===selected[0].row);
  assert.equal(changed.paymentMethod,'UPI');assert.equal(changed.paymentDetail,'Example app');assert.equal(changed.decision,'Pending');
  for(const key of ['description','amount','date','category','trip','notes'])assert.equal(changed[key],before.find(t=>t.row===changed.row)[key]);
  assert.equal(JSON.stringify(after.filter(t=>t.row!==changed.row)),JSON.stringify(before.filter(t=>t.row!==changed.row)));
  const snapshot=JSON.stringify(f.expense.cells);
  assert.equal(api.updateTransactions(input).count,1);assert.equal(JSON.stringify(f.expense.cells),snapshot);
  assert.equal(f.expense.cells[changed.row-1][c.paymentMethod-1],'UPI');
});

test('bulk edit validates every fingerprint and patch before writing and allows corrected validation retries',()=>{
  const f=bulkEditFixture(),{api}=f,entries=f.entries();
  const input={entries,changes:{amount:0},confirmed:true,requestId:'bulk_edit_validation_request'};
  const before=JSON.stringify(Object.values(f.sheets).map(s=>s.cells));
  for(const changes of [{amount:0},{amount:-5},{amount:'bad'},{date:'2026-02-30'},{date:'1899-01-01'},{category:''},{category:'Missing'},{trip:'Missing'},{notes:'x'.repeat(f.config.limits.noteLength+1)},{paymentMethod:'Unknown'},{paymentMethod:'UPI',paymentDetail:'Unknown'}, {unsupportedField:'Forbidden'},{}]){
    assert.throws(()=>api.updateTransactions({...input,changes}));
  }
  assert.throws(()=>api.updateTransactions({...input,changes:{amount:10},entries:[entries[0],{...entries[1],fingerprint:'stale'}]}),/changed/);
  assert.throws(()=>api.updateTransactions({...input,entries:[entries[0],entries[0]],changes:{amount:10}}),/repeated/);
  assert.throws(()=>api.updateTransactions({...input,confirmed:false}),/Confirm/);
  assert.throws(()=>api.updateTransactions({...input,entries:[],changes:{amount:10}}),/Select between/);
  assert.equal(JSON.stringify(Object.values(f.sheets).map(s=>s.cells)),before);
  assert.equal(f.properties['request:'+input.requestId],undefined);
  assert.equal(api.updateTransactions({...input,changes:{amount:10,date:'2026-03-02',notes:'=Literal text'}}).count,2);
  for(const t of api.getData().transactions){assert.equal(t.amount,10);assert.equal(t.date,'2026-03-02');assert.equal(t.notes,'=Literal text');}
});

test('bulk edit permits explicit clearing, preserves incomplete fields, and enforces journal restrictions',()=>{
  const f=bulkEditFixture(),{api}=f,c=f.config.layout.journal;
  f.expense.getRange(2,c.description).setValue('');f.expense.getRange(2,c.category).setValue('');
  api.updateTransactions({entries:f.entries(),changes:{notes:'',trip:'',paymentMethod:'',paymentDetail:''},confirmed:true,requestId:'bulk_edit_clear_fields'});
  assert.equal(f.expense.cells[1][c.description-1],'');assert.equal(f.expense.cells[1][c.category-1],'');
  addSavedTransaction(api, {type:'income',description:'Fictional salary',amount:80,date:'2026-01-04',category:'Food',requestId:'bulk_edit_income_setup'});
  const entries=f.entries();
  for(const changes of [{category:'Food'},{trip:''},{paymentMethod:'Cash'}]) assert.throws(()=>api.updateTransactions({entries,changes,confirmed:true,requestId:'bulk_edit_mixed_journals'}));
  assert.equal(api.updateTransactions({entries,changes:{amount:12},confirmed:true,requestId:'bulk_edit_mixed_amounts'}).count,3);
});

test('bulk edit partial failures retain retry protection',()=>{
  const f=bulkEditFixture(),{api}=f,c=f.config.layout.journal;
  addSavedTransaction(api, {type:'expense',description:'Third fictional entry',amount:18,date:'2026-01-09',category:'Food',requestId:'bulk_edit_partial_third'});
  const all=f.entries(),entries=[all[0],all[2]];
  const original=f.expense.getRange.bind(f.expense);
  f.expense.getRange=(...args)=>{const range=original(...args);if(args[0]===entries[1].row&&args[1]===c.amount)range.setValues=()=>{throw new Error('Connection lost')};return range;};
  const input={entries,changes:{amount:9},confirmed:true,requestId:'bulk_edit_partial_failure'};
  assert.throws(()=>api.updateTransactions(input),/Connection lost/);
  assert.throws(()=>api.updateTransactions(input),/may already have started/);
});

async function bulkEditBrowser() {
  const f=await descriptionJournalBrowser(),b=f.browser,e=f.element;
  const original=b.document.querySelectorAll;
  b.document.querySelectorAll=selector=>selector==='[data-bulk-field]' ? ['description','payment','category','trip','notes','amount','date'].map(key=>{
    const box=e('#bulkUse-'+key);box.dataset={bulkField:key};box.style={};box.checked=false;box.disabled=false;return box;
  }):original(selector);
  for(const key of ['description','payment','category','trip','notes','amount','date']) e('#bulkFields-'+key).querySelectorAll=()=>[];
  vm.runInContext('state.data.transactions.push({...rows()[0],row:30,fingerprint:"offpage-30"},{...rows()[0],row:60,fingerprint:"offpage-60"});selectedTransactions.clear();rows().forEach(t=>selectedTransactions.set(t.type+":"+t.row,t));openSelectedEdit()',b);
  let submitted;
  b.google.script.run.updateTransactions=input=>{submitted=input;b.google.script.run.success({ok:true,count:input.entries.length});};
  return {...f,submission:()=>submitted};
}

test('bulk edit UI stages an explicit payment-only patch, previews selection, and confirms once',async()=>{
  const f=await bulkEditBrowser(),e=f.element;
  assert.match(e('#modalContainer').innerHTML,/Only checked fields will change/);
  e('#bulkUse-payment').checked=true;e('#bulkUse-payment').onchange();
  e('#bulkPaymentMethod').value='UPI';e('#bulkPaymentDetail').value='';
  await e('#bulkEditForm').onsubmit({preventDefault(){}});
  assert.equal(f.submission(),undefined);assert.equal(e('#saveBulkEdit').textContent,'Confirm changes');
  assert.match(e('#bulkEditPreview').innerHTML,/Payment: UPI/);
  await e('#bulkEditForm').onsubmit({preventDefault(){}});
  assert.deepEqual(JSON.parse(JSON.stringify(f.submission().changes)),{paymentMethod:'UPI',paymentDetail:''});
  assert.equal(f.submission().entries.length,3);assert.equal(f.submission().confirmed,true);
  assert.deepEqual(Array.from(f.submission().entries,entry=>entry.row),[2,30,60]);
  assert.equal(e('#modalContainer').innerHTML,'');
});

test('bulk edit UI requires fields and positive amounts, previews full selected total and supports Back/Cancel',async()=>{
  const f=await bulkEditBrowser(),e=f.element;
  await e('#bulkEditForm').onsubmit({preventDefault(){}});assert.match(e('#bulkEditError').textContent,/at least one/);
  e('#bulkUse-amount').checked=true;e('#bulkAmount').value='0';
  await e('#bulkEditForm').onsubmit({preventDefault(){}});assert.match(e('#bulkEditError').textContent,/greater than 0/);
  e('#bulkAmount').value='20';await e('#bulkEditForm').onsubmit({preventDefault(){}});
  assert.match(e('#bulkEditPreview').innerHTML,/for each transaction/);assert.match(e('#bulkEditPreview').innerHTML,/Selected total/);
  e('#backBulkEdit').onclick();assert.equal(e('#bulkEditFields').hidden,false);
  e('#cancelBulkEdit').onclick();assert.equal(f.submission(),undefined);assert.equal(e('#modalContainer').innerHTML,'');
});

test('bulk edits batch consecutive cells, preserve gaps and formula columns, and reject stale workspaces',()=>{
  const f=bulkEditFixture(),{api}=f,c=f.config.layout.journal;
  addSavedTransaction(api, {type:'expense',description:'Third fictional purchase',amount:18,date:'2026-01-09',category:'Food',requestId:'bulk_edit_batch_third'});
  const entries=f.entries(),initial=JSON.stringify(f.expense.cells.map(row=>row[c.duplicateIssue-1]));
  assert.throws(()=>api.updateTransactions({entries,changes:{amount:7},confirmed:true,workspaceRevision:999,requestId:'bulk_edit_wrong_workspace'}),/settings changed/);
  const start=f.expense.operations.length;
  api.updateTransactions({entries,changes:{amount:7,notes:'Fictional bulk note'},confirmed:true,requestId:'bulk_edit_batch_columns'});
  const writes=f.expense.operations.slice(start).filter(op=>op.kind==='valuesWrite'&&op.col===c.amount);
  assert.equal(writes.length,1);assert.equal(writes[0].height,3);
  assert.equal(JSON.stringify(f.expense.cells.map(row=>row[c.duplicateIssue-1])),initial);
  const fresh=f.entries();
  api.updateTransactions({entries:[fresh[0],fresh[2]],changes:{amount:11},confirmed:true,requestId:'bulk_edit_gap_untouched'});
  const values=api.getData().transactions;
  assert.equal(values.find(t=>t.row===fresh[1].row).amount,7);
  assert.equal(values.find(t=>t.row===fresh[0].row).amount,11);
});

test('amount calculator parses arithmetic with precedence, brackets, decimals and unary signs without executing code',async()=>{
  const f=await descriptionJournalBrowser(),b=f.browser;
  for(const [expression,expected] of [['1+3+5',9],['2+3×4',14],['(2+3)×4',20],['10÷4',2.5],['.5+.25',.75],['10−2−3',5],['-2*-3',6],['1+-2',-1],['2*(3+(4/2))',10]]){
    b.expression=expression;assert.equal(vm.runInContext('calculateAmount(expression)',b),expected);
  }
  for(const expression of ['','1+','1/0','0/0','(1+2','1..2','2(3)','1;alert(1)','Math.random()','2**3','Infinity','9'.repeat(161)]){
    b.expression=expression;assert.throws(()=>vm.runInContext('calculateAmount(expression)',b));
  }
});

async function calculatorBrowser() {
  const f=await descriptionJournalBrowser(),b=f.browser,e=f.element;
  const keys=['C','(',')','⌫','7','8','9','÷','4','5','6','×','1','2','3','−','0','.','+','='];
  const buttons=keys.map((key,i)=>{const button=e('#calculatorTestKey-'+i);button.dataset={calculatorKey:key};return button;});
  const original=b.document.querySelectorAll;
  b.document.querySelectorAll=selector=>selector==='[data-calculator-key]'?buttons:original(selector);
  vm.runInContext('bindAmountCalculator()',b);
  e('#amountCalculator').hidden=true;
  return {...f,press:key=>buttons[keys.indexOf(key)].onclick()};
}

test('calculator keypad previews results and fills only Amount after Use amount, while Close preserves the form',async()=>{
  const f=await calculatorBrowser(),e=f.element;
  e('#entryAmount').value='';e('#entryDescription').value='Fictional item';e('#entryDate').value='2026-01-02';e('#entryNotes').value='Keep this note';
  e('#openAmountCalculator').onclick();
  for(const key of ['1','+','3','+','5','='])f.press(key);
  assert.equal(e('#entryAmount').value,'');assert.equal(e('#useCalculatedAmount').disabled,false);
  assert.match(e('#calculatorResult').textContent,/9/);
  e('#useCalculatedAmount').onclick();assert.equal(e('#entryAmount').value,'9.00');assert.equal(e('#amountCalculator').hidden,true);
  assert.equal(e('#entryDescription').value,'Fictional item');assert.equal(e('#entryDate').value,'2026-01-02');assert.equal(e('#entryNotes').value,'Keep this note');
  e('#openAmountCalculator').onclick();f.press('+');f.press('1');f.press('=');e('#closeAmountCalculator').onclick();
  assert.equal(e('#entryAmount').value,'9.00');
});

test('calculator rejects zero, negative, excessive and invalid results, rounds cents and supports chained results',async()=>{
  const f=await calculatorBrowser(),e=f.element;
  e('#entryAmount').value='';e('#openAmountCalculator').onclick();
  for(const keys of [['0','='],['1','−','2','='],['1','÷','0','='],['1','+','=']]){
    f.press('C');keys.forEach(f.press);assert.equal(e('#useCalculatedAmount').disabled,true);
    e('#useCalculatedAmount').onclick();assert.equal(e('#entryAmount').value,'');assert.ok(e('#calculatorError').textContent);
  }
  f.press('C');for(const key of ['1','÷','3','='])f.press(key);
  assert.equal(e('#useCalculatedAmount').disabled,false);e('#useCalculatedAmount').onclick();assert.equal(e('#entryAmount').value,'0.33');
  e('#openAmountCalculator').onclick();f.press('C');['2','+','3','=','×','4','='].forEach(f.press);
  e('#useCalculatedAmount').onclick();assert.equal(e('#entryAmount').value,'20.00');
  e('#openAmountCalculator').onclick();f.press('C');['1','0','0','0','0','0','0','0','0','+','1','='].forEach(f.press);
  assert.equal(e('#useCalculatedAmount').disabled,true);
});

test('calculator keyboard Enter calculates without submitting and Escape closes only the calculator',async()=>{
  const f=await calculatorBrowser(),e=f.element;
  e('#entryAmount').value='';e('#openAmountCalculator').onclick();
  let prevented=0,stopped=0;
  const keydown=key=>e('#amountCalculator').onkeydown({key,target:{tagName:'INPUT'},preventDefault(){prevented++},stopPropagation(){stopped++}});
  ['8','/','2','Enter'].forEach(keydown);assert.equal(prevented,4);assert.equal(e('#entryAmount').value,'');
  assert.equal(e('#useCalculatedAmount').disabled,false);
  keydown('Escape');assert.equal(stopped,1);assert.equal(e('#amountCalculator').hidden,true);
  assert.match(e('#modalContainer').innerHTML,/id="entryForm"/);
});

test('editing a transaction starts the calculator with its current amount and refreshes it on reopening',async()=>{
  const f=await calculatorBrowser(),e=f.element,b=f.browser;
  vm.runInContext('openEntry({...rows()[0],amount:125.5,notes:"Keep saved notes"})',b);
  e('#amountCalculator').hidden=true;
  e('#openAmountCalculator').onclick();
  assert.equal(e('#calculatorExpression').value,'125.5');
  assert.match(e('#calculatorResult').textContent,/125\.50/);
  assert.equal(e('#useCalculatedAmount').disabled,false);
  f.press('+');f.press('5');f.press('=');e('#useCalculatedAmount').onclick();
  assert.equal(e('#entryAmount').value,'130.50');assert.equal(e('#entryNotes').value,'Keep saved notes');
  e('#entryAmount').value='250';e('#openAmountCalculator').onclick();
  assert.equal(e('#calculatorExpression').value,'250');assert.match(e('#calculatorResult').textContent,/250\.00/);
  e('#closeAmountCalculator').onclick();assert.equal(e('#entryAmount').value,'250');
});

test('calculator offers amount only or amount with the calculation appended to existing notes',async()=>{
  const f=await calculatorBrowser(),e=f.element;
  e('#entryAmount').value='';e('#entryNotes').value='Fictional purchase note';e('#openAmountCalculator').onclick();
  ['1','+','3','+','5','='].forEach(f.press);
  assert.equal(e('#useCalculatedAmountWithNotes').disabled,false);
  e('#useCalculatedAmountWithNotes').onclick();
  assert.equal(e('#entryAmount').value,'9.00');
  assert.equal(e('#entryNotes').value,'Fictional purchase note\nCalculation: 1 + 3 + 5 = 9.00');
  e('#openAmountCalculator').onclick();['+','1','='].forEach(f.press);e('#useCalculatedAmount').onclick();
  assert.equal(e('#entryAmount').value,'10.00');assert.equal(e('#entryNotes').value,'Fictional purchase note\nCalculation: 1 + 3 + 5 = 9.00');
});

test('calculator note action handles blank notes, duplicate lines and note limits without losing amount or notes',async()=>{
  const f=await calculatorBrowser(),e=f.element,b=f.browser;
  e('#entryAmount').value='';e('#entryNotes').value='';e('#openAmountCalculator').onclick();['2','×','5','='].forEach(f.press);
  e('#useCalculatedAmountWithNotes').onclick();assert.equal(e('#entryNotes').value,'Calculation: 2 × 5 = 10.00');
  e('#openAmountCalculator').onclick();f.press('C');['2','×','5','='].forEach(f.press);e('#useCalculatedAmountWithNotes').onclick();
  assert.equal(e('#entryNotes').value,'Calculation: 2 × 5 = 10.00');
  vm.runInContext('state.data.config.limits.noteLength=20',b);
  e('#entryNotes').value='Existing note';e('#openAmountCalculator').onclick();['+','5','='].forEach(f.press);
  e('#useCalculatedAmountWithNotes').onclick();
  assert.equal(e('#entryAmount').value,'10.00');assert.equal(e('#entryNotes').value,'Existing note');assert.equal(e('#amountCalculator').hidden,false);
  assert.match(e('#calculatorError').textContent,/not enough space/);
  e('#useCalculatedAmount').onclick();assert.equal(e('#entryAmount').value,'15.00');assert.equal(e('#entryNotes').value,'Existing note');
});

test('both calculator actions remain disabled until a valid positive result is calculated',async()=>{
  const f=await calculatorBrowser(),e=f.element;
  e('#entryAmount').value='';e('#entryNotes').value='Keep notes';e('#openAmountCalculator').onclick();
  for(const keys of [['1','+'],['0','='],['1','÷','0','=']]) {
    f.press('C');keys.forEach(f.press);assert.equal(e('#useCalculatedAmountWithNotes').disabled,true);
    e('#useCalculatedAmountWithNotes').onclick();assert.equal(e('#entryNotes').value,'Keep notes');assert.equal(e('#entryAmount').value,'');
  }
});

for(const key of ['type','category','method','group','month','quarter']) {
  test(`All checks every ${key} option, supports excluding items and clears the filter on Apply`,async()=>{
    const f=await transactionFiltersBrowser(),b=f.browser,e=f.element;
    let boxes=[];
    const original=b.document.querySelectorAll.bind(b.document);
    b.document.querySelectorAll=selector=>{
      if(selector==='[data-multi-choice]') {
        boxes=[...e('#modalContainer').innerHTML.matchAll(/id="(transactionChoice-\d+)" data-multi-choice="([^"]+)"/g)].map(([,id,value])=>{
          const node=e('#'+id);node.dataset.multiChoice=value;return node;
        });return boxes;
      }
      return original(selector);
    };
    b.filterKey=key;
    vm.runInContext('if(filterKey==="type")state.type=[];else state.transactionFilters[filterKey]=[];openTransactionMultiSelect(filterKey)',b);
    assert.ok(boxes.length>1);assert.ok(boxes.every(box=>box.checked));assert.equal(e('#transactionMultiAll').checked,true);
    boxes[0].checked=false;boxes[0].onchange();
    assert.equal(e('#transactionMultiAll').checked,false);assert.equal(e('#transactionMultiAll').indeterminate,true);
    assert.ok(boxes.slice(1).every(box=>box.checked));
    const excluded=boxes[0].dataset.multiChoice;
    e('#applyTransactionMulti').onclick();
    assert.ok(!Array.from(vm.runInContext('filterKey==="type"?state.type:state.transactionFilters[filterKey]',b)).includes(excluded));
    vm.runInContext('openTransactionMultiSelect(filterKey)',b);
    e('#transactionMultiAll').onchange({target:{checked:true}});
    assert.ok(boxes.every(box=>box.checked));assert.equal(e('#transactionMultiAll').indeterminate,false);
    e('#transactionMultiAll').onchange({target:{checked:false}});
    assert.ok(boxes.every(box=>!box.checked));assert.equal(e('#applyTransactionMulti').disabled,true);
    e('#transactionMultiAll').onchange({target:{checked:true}});e('#applyTransactionMulti').onclick();
    assert.deepEqual(Array.from(vm.runInContext('filterKey==="type"?state.type:state.transactionFilters[filterKey]',b)),[]);
    vm.runInContext('openTransactionMultiSelect(filterKey)',b);assert.ok(boxes.every(box=>box.checked));
  });
}

for(const owner of ['expense','income','investment']) {
  for(const target of ['expense','income','investment'].filter(type=>type!==owner)) {
    test(`saved descriptions cannot be copied from ${owner} to ${target}, ignoring case and surrounding spaces`,()=>{
      const f=fixture(),api=f.context;
      api.addLookupOption({kind:'description',type:owner,name:'Exclusive fictional name',category:owner==='investment'?'Investments':'Food',requestId:'unique_owner_'+owner});
      const before=JSON.stringify(Object.values(f.sheets).map(s=>s.cells));
      const input={kind:'description',type:target,name:'  EXCLUSIVE FICTIONAL NAME  ',newCategory:'Blocked category',requestId:'unique_target_'+target};
      assert.throws(()=>api.addLookupOption(input),/already belongs to/);
      assert.equal(JSON.stringify(Object.values(f.sheets).map(s=>s.cells)),before);
      assert.equal(f.properties['request:'+input.requestId],undefined);
      assert.equal(api.addLookupOption({...input,name:'Different fictional name'}).created,true);
      assert.equal(api.addLookupOption({...input,name:'Different fictional name'}).created,true);
    });
  }
}

test('renaming a saved description rejects names owned by another journal without changing mappings or consuming the request',()=>{
  const f=fixture(),api=f.context;
  api.addLookupOption({kind:'description',type:'investment',name:'Portfolio contribution',category:'Investments',requestId:'unique_rename_owner'});
  const input={kind:'description',action:'edit',type:'expense',name:'Known item',newName:' portfolio CONTRIBUTION ',previousCategory:'Food',category:'Food',requestId:'unique_rename_attempt'};
  const before=JSON.stringify(Object.values(f.sheets).map(s=>s.cells));
  assert.throws(()=>api.manageChoice(input),/already belongs to Investments/);
  assert.equal(JSON.stringify(Object.values(f.sheets).map(s=>s.cells)),before);
  assert.equal(f.properties['request:'+input.requestId],undefined);
  assert.equal(api.manageChoice({...input,newName:'Lunch purchase'}).ok,true);
});

test('transactions cannot create a description in another journal, including edits, but can retry corrected names',()=>{
  const f=fixture(),api=f.context;
  api.addLookupOption({kind:'description',type:'investment',name:'Portfolio contribution',category:'Investments',requestId:'unique_transaction_owner'});
  const input={type:'expense',description:' PORTFOLIO Contribution ',amount:10,date:'2026-01-04',category:'Food',requestId:'unique_transaction_save'};
  api.getData();
  const before=JSON.stringify(Object.values(f.sheets).map(s=>s.cells));
  assert.throws(()=>addSavedTransaction(api, input),/already belongs to Investments/);
  const entry=api.getData().transactions[0];
  assert.throws(()=>api.updateTransaction({...input,row:entry.row,fingerprint:entry.fingerprint,requestId:'unique_transaction_edit'}),/already belongs to/);
  assert.equal(JSON.stringify(Object.values(f.sheets).map(s=>s.cells)),before);
  assert.equal(f.properties['request:'+input.requestId],undefined);
  assert.equal(addSavedTransaction(api, {...input,description:'Distinct purchase'}).ok,true);
});

test('moving a transaction preserves its historical name without creating a duplicate saved description',()=>{
  const f=fixture(),api=f.context;
  const created=addSavedTransaction(api, {type:'expense',description:'Fictional journal move',amount:30,date:'2026-01-04',category:'Food',requestId:'unique_move_setup'});
  const current=api.getData().transactions.find(t=>t.type==='expense'&&t.row===created.row);
  const result=api.updateTransaction({...current,sourceType:'expense',type:'investment',category:'Investments',requestId:'unique_move_transaction'});
  const data=api.getData();
  assert.ok(data.mappings.expense.some(m=>m.description===current.description));
  assert.ok(!data.mappings.investment.some(m=>m.description===current.description));
  const moved=data.transactions.find(t=>t.type==='investment'&&t.row===result.row);
  assert.equal(moved.description,current.description);
  assert.equal(api.updateTransaction({...moved,amount:35,requestId:'unique_move_correction'}).ok,true);
});

test('bulk description edits update selected records only, preserve other fields and mappings, and replay safely',()=>{
  const f=bulkEditFixture(),{api}=f,c=f.config.layout.journal;
  addSavedTransaction(api, {type:'expense',description:'Keep separate record',amount:18,date:'2026-01-09',category:'Food',requestId:'bulk_description_unselected'});
  const before=api.getData(),entries=f.entries().slice(0,2),other=before.transactions.find(t=>t.row===4);
  const input={entries,changes:{description:'  Corrected purchase  '},confirmed:true,requestId:'bulk_description_correct'};
  const start=f.expense.operations.length;
  assert.equal(api.updateTransactions(input).count,2);
  const after=api.getData();
  for(const t of after.transactions.filter(t=>t.row!==4)) {
    const old=before.transactions.find(x=>x.row===t.row);
    assert.equal(t.description,'Corrected purchase');assert.equal(t.decision,'Pending');
    for(const field of ['date','amount','category','trip','notes','paymentMethod','paymentDetail'])assert.equal(t[field],old[field]);
  }
  assert.equal(JSON.stringify(after.transactions.find(t=>t.row===4)),JSON.stringify(other));
  assert.equal(JSON.stringify(after.mappings),JSON.stringify(before.mappings));
  assert.ok(f.expense.operations.slice(start).some(op=>op.kind==='richText'&&op.col===c.description&&op.height===2));
  const snapshot=JSON.stringify(f.expense.cells);assert.equal(api.updateTransactions(input).count,2);assert.equal(JSON.stringify(f.expense.cells),snapshot);
});

test('bulk description validation rejects blanks, oversized names, cross-journal conflicts, mixed journals, and stale rows before writes',()=>{
  const f=bulkEditFixture(),{api}=f;
  api.addLookupOption({kind:'description',type:'investment',name:'Fictional fund',category:'Investments',requestId:'bulk_description_other_owner'});
  addSavedTransaction(api, {type:'income',description:'Fictional salary',category:'Food',amount:90,date:'2026-01-06',requestId:'bulk_description_mixed_setup'});
  const entries=f.entries().filter(t=>t.type==='expense'),input={entries,changes:{description:''},confirmed:true,requestId:'bulk_description_validation'};
  const snapshot=JSON.stringify(Object.values(f.sheets).map(s=>s.cells));
  for(const description of ['', '  ',null,42,'x'.repeat(f.config.limits.descriptionLength+1),' FICTIONAL FUND '])assert.throws(()=>api.updateTransactions({...input,changes:{description}}));
  assert.throws(()=>api.updateTransactions({...input,entries:f.entries(),changes:{description:'New name'}}),/one journal/);
  assert.throws(()=>api.updateTransactions({...input,entries:[entries[0],{...entries[1],fingerprint:'stale'}],changes:{description:'New name'}}),/changed/);
  assert.equal(JSON.stringify(Object.values(f.sheets).map(s=>s.cells)),snapshot);assert.equal(f.properties['request:'+input.requestId],undefined);
  assert.equal(api.updateTransactions({...input,changes:{description:'=Literal purchase'}}).count,2);
  assert.ok(api.getData().transactions.filter(t=>t.type==='expense').every(t=>t.description==='=Literal purchase'));
});

test('bulk description edits freeze formula-derived categories unless Category is explicitly selected',()=>{
  const f=bulkEditFixture(),{api}=f,c=f.config.layout.journal;
  api.getData();const entries=f.entries(),original=f.expense.getRange.bind(f.expense);
  f.expense.getRange(2,c.category).setFormula('=IF(B2="Known item","Food","Different category")');
  f.expense.getRange=(...args)=>{
    const range=original(...args),read=range.getValues;
    if(args[0]===2&&args[1]===1&&args[3]===api.journalWidth_())range.getValues=()=>{const values=read();values[0][c.category-1]='Food';return values;};
    return range;
  };
  // Compute a fresh fingerprint from the effective row, as Sheets does in production.
  const values=f.expense.getRange(2,1,1,api.journalWidth_()).getValues()[0];
  entries[0].fingerprint=api.fingerprint_(values,f.book.getSpreadsheetTimeZone(),f.expense.getMaxRows());
  const start=f.expense.operations.length;
  api.updateTransactions({entries,changes:{description:'Another purchase'},confirmed:true,requestId:'bulk_description_freeze_category'});
  assert.equal(f.expense.cells[1][c.category-1],'Food');
  const writes=f.expense.operations.slice(start).filter(op=>op.kind==='richText');
  assert.ok(writes.findIndex(op=>op.col===c.category)<writes.findIndex(op=>op.col===c.description));
  assert.equal(f.expense.getRange(2,c.category).getFormula(),'');
  f.expense.getRange=original;
  api.addLookupOption({kind:'category',type:'expense',name:'Travel',requestId:'bulk_description_new_category'});
  const fresh=f.entries();
  api.updateTransactions({entries:fresh,changes:{description:'Travel purchase',category:'Travel'},confirmed:true,requestId:'bulk_description_and_category'});
  assert.ok(api.getData().transactions.every(t=>t.description==='Travel purchase'&&t.category==='Travel'));
});

test('bulk description UI requires a name, escapes its preview, and submits only the chosen field across pages',async()=>{
  const f=await bulkEditBrowser(),e=f.element;
  assert.match(e('#modalContainer').innerHTML,/Update Description/);
  e('#bulkUse-description').checked=true;e('#bulkUse-description').onchange();
  e('#bulkDescription').value='  ';await e('#bulkEditForm').onsubmit({preventDefault(){}});assert.match(e('#bulkEditError').textContent,/Enter a description/);
  e('#bulkDescription').value=' <b>Corrected purchase</b> ';await e('#bulkEditForm').onsubmit({preventDefault(){}});
  assert.match(e('#bulkEditPreview').innerHTML,/Description: &lt;b&gt;Corrected purchase&lt;\/b&gt;/);assert.equal(f.submission(),undefined);
  await e('#bulkEditForm').onsubmit({preventDefault(){}});
  assert.deepEqual(JSON.parse(JSON.stringify(f.submission().changes)),{description:'<b>Corrected purchase</b>'});
  assert.equal(f.submission().entries.length,3);
});

test('bulk descriptions prefill the shared existing name and suggest only saved descriptions from that journal',async()=>{
  const f=await bulkEditBrowser(),e=f.element,b=f.browser;
  assert.equal(e('#bulkDescription').value,'Known item');
  assert.match(e('#modalContainer').innerHTML,/list="bulkKnownDescriptions"/);
  e('#bulkDescription').value='';e('#bulkDescription').oninput();
  assert.match(e('#bulkKnownDescriptions').innerHTML,/Lunch/);
  assert.doesNotMatch(e('#bulkKnownDescriptions').innerHTML,/Monthly salary|Example portfolio/);
  vm.runInContext('state.data.mappings.expense.push({description:"Luggage",category:"Food"},{description:"<Lunch & drink>",category:"Food"})',b);
  vm.runInContext('openSelectedEdit()',b);
  e('#bulkDescription').value=' lu ';e('#bulkDescription').oninput();
  assert.match(e('#bulkKnownDescriptions').innerHTML,/Lunch|Luggage/);
  e('#bulkDescription').value='LUNCH';e('#bulkDescription').oninput();assert.equal(e('#bulkKnownDescriptions').innerHTML,'');
  e('#bulkDescription').value='';e('#bulkDescription').oninput();
  assert.match(e('#bulkKnownDescriptions').innerHTML,/&lt;Lunch &amp; drink&gt;/);
  e('#bulkDescription').value='xyz';e('#bulkDescription').oninput();assert.equal(e('#bulkKnownDescriptions').innerHTML,'');
});

test('bulk descriptions leave mixed names blank and preserve categories when a saved suggestion is chosen',async()=>{
  const f=await bulkEditBrowser(),e=f.element,b=f.browser;
  vm.runInContext('state.data.transactions[1].description="Different entry";selectedTransactions.clear();rows().forEach(t=>selectedTransactions.set(t.type+":"+t.row,t));openSelectedEdit()',b);
  assert.equal(e('#bulkDescription').value,'');assert.match(e('#bulkKnownDescriptions').innerHTML,/Lunch/);
  e('#bulkUse-description').checked=true;e('#bulkDescription').value='Lunch';e('#bulkDescription').oninput();
  await e('#bulkEditForm').onsubmit({preventDefault(){}});
  assert.match(e('#bulkEditPreview').innerHTML,/Description: Lunch/);
  await e('#bulkEditForm').onsubmit({preventDefault(){}});
  assert.deepEqual(JSON.parse(JSON.stringify(f.submission().changes)),{description:'Lunch'});
});

const reviewRecord = (row, overrides = {}) => ({type:'expense',row,description:'Fictional purchase',date:'2026-01-05',amount:25,category:'Food',paymentMethod:'',paymentDetail:'',issues:[],decision:'Pending',reviewNote:'',fingerprint:'review-fp-'+row,duplicateGroup:'',...overrides});

test('correction-only Review shows issue explanations and correction without duplicate actions',async()=>{
  const f=await transactionFiltersBrowser(),b=f.browser;
  b.data.transactions=[reviewRecord(2,{category:'',issues:['Missing category']})];
  const html=vm.runInContext('review()',b);
  assert.match(html,/Needs correction/);assert.match(html,/Choose the correct category/);
  assert.match(html,/data-correct="0"/);assert.match(html,/Monthly completeness/);
  assert.doesNotMatch(html,/data-delete=|data-okay=|id="okayAll"|id="deleteAllDuplicates"/);
  assert.doesNotMatch(html,/class="review-duplicate-group"/);
});

test('Review separates exact server duplicate groups, shows accepted context, and retains other issues inside a group',async()=>{
  const f=await transactionFiltersBrowser(),b=f.browser;
  b.data.transactions=[
    reviewRecord(2,{duplicateGroup:'exact-a',decision:'Okay'}),
    reviewRecord(8,{duplicateGroup:'exact-b',paymentMethod:'Cash',issues:['Possible duplicate']}),
    reviewRecord(4,{issues:['Missing description'],description:''}),
    reviewRecord(9,{duplicateGroup:'exact-a',category:'',issues:['Possible duplicate','Missing category']}),
    reviewRecord(10,{duplicateGroup:'exact-b',paymentMethod:'Cash',issues:['Possible duplicate']}),
    reviewRecord(12,{description:'<Invalid & item>',issues:['Invalid date'],date:''}),
  ];
  const html=vm.runInContext('review()',b);
  const groups=[...html.matchAll(/<section class="review-duplicate-group"[\s\S]*?<\/section>/g)].map(m=>m[0]);
  assert.equal(groups.length,2);
  const a=groups.find(group=>group.includes('row 2')),other=groups.find(group=>group.includes('row 8'));
  assert.ok(a.includes('row 9'));assert.ok(!a.includes('row 8'));assert.match(a,/Already accepted/);assert.match(a,/Missing category/);
  assert.ok(other.includes('row 10'));assert.ok(!other.includes('row 9'));
  assert.equal((html.match(/data-okay=/g)||[]).length,2);
  assert.equal((html.match(/id="note_\d+"/g)||[]).length,2);
  assert.equal((html.match(/data-delete=/g)||[]).length,3);
  assert.match(html,/&lt;Invalid &amp; item&gt;/);assert.match(html,/Check and correct the transaction date/);
  const correctionSection=html.slice(html.indexOf('<section aria-label="Transactions needing correction">'));
  assert.doesNotMatch(correctionSection,/data-delete=|data-okay=/);
  assert.equal((html.match(/data-review-key="expense:9"/g)||[]).length,1);
  assert.deepEqual(b.data.transactions.map(t=>t.row),[2,8,4,9,10,12]);
});

test('grouped Review buttons use the original flagged indexes for edits, deletions, and group acceptance',async()=>{
  const f=await transactionFiltersBrowser(),b=f.browser,e=f.element;
  b.data.transactions=[reviewRecord(3,{description:'A correction',issues:['Missing category'],category:''}),
    reviewRecord(7,{duplicateGroup:'exact-group',issues:['Possible duplicate']}),
    reviewRecord(9,{duplicateGroup:'exact-group',issues:['Possible duplicate']})];
  const original=b.document.querySelectorAll.bind(b.document),buttons={};
  b.document.querySelectorAll=selector=>{
    const action=selector.match(/^\[data-(okay|correct|delete)\]$/)?.[1];
    if(!action)return original(selector);
    buttons[action]=[...e('#content').innerHTML.matchAll(new RegExp('data-'+action+'="(\\d+)"','g'))].map(([,index])=>{
      const button=e('#review-'+action+'-'+index);button.dataset={[action]:index};return button;
    });return buttons[action];
  };
  vm.runInContext('state.view="review";render();openEntry=t=>{selectedEntry=t};openDelete=t=>{selectedEntry=t};refresh=async()=>{};rpc=async(name,payload)=>{captured={name,payload}}',b);
  buttons.correct[0].onclick();assert.equal(b.selectedEntry.row,7);
  buttons.delete[1].onclick();assert.equal(b.selectedEntry.row,9);
  buttons.correct[2].onclick();assert.equal(b.selectedEntry.row,3);
  await buttons.okay[0].onclick();assert.equal(b.captured.name,'setReview');
  assert.equal(b.captured.payload.row,7);assert.deepEqual(Array.from(b.captured.payload.entries,t=>t.row),[7,9]);
});

test('a lone duplicate flag cannot offer deleting the only loaded matching entry',async()=>{
  const f=await transactionFiltersBrowser(),b=f.browser;
  b.data.transactions=[reviewRecord(2,{duplicateGroup:'stale-group',issues:['Possible duplicate']})];
  const html=vm.runInContext('review()',b);
  assert.match(html,/Only one matching entry is loaded/);assert.match(html,/data-okay=/);
  assert.doesNotMatch(html,/data-delete=|id="deleteAllDuplicates"/);
});

test('bulk Okay leaves a correction-only queue and its saved notes unchanged',()=>{
  const f=fixture(),api=f.context,c=f.config.layout.journal;
  f.expense.getRange(2,c.duplicateIssue).setValue('');
  f.expense.getRange(2,c.category).setValue('');
  f.expense.getRange(2,c.reviewNote).setValue('Fictional correction note');
  const loaded=api.getData(),entry=loaded.transactions[0];
  const entries=loaded.transactions.map(({type,row,fingerprint,decision,reviewNote,duplicateGroup})=>({type,row,fingerprint,decision,reviewNote,duplicateGroup,note:'Must not replace correction note'}));
  const before=JSON.stringify(f.expense.cells);
  assert.equal(api.bulkReview({action:'okay',entries,requestId:'review_corrections_only_okay'}).count,0);
  assert.equal(JSON.stringify(f.expense.cells),before);
  assert.ok(entry.issues.includes('Missing category'));
});

test("saved amounts validate, deduplicate, rename with descriptions and can be removed", () => {
  const f = fixture(), api = f.context;
  const snapshot = api.getData(), description = snapshot.mappings.expense[0].description;
  const input = { type: "expense", description, amounts: [12, 25.5, 12],
    workspaceRevision: snapshot.workspaceRevision, requestId: "saved_amounts_sample_001" };
  api.saveDescriptionAmounts(input);
  assert.deepEqual(Array.from(api.getData().savedAmounts[0].amounts), [12, 25.5]);
  api.saveDescriptionAmounts(input);
  assert.equal(api.getData().savedAmounts.length, 1);
  for (const amounts of [[0], [-1], [NaN], [1.234], ["12"], Array(21).fill(1)])
    assert.throws(() => api.saveDescriptionAmounts({ ...input, amounts, requestId: crypto.randomUUID() }), /amounts/);
  assert.throws(() => api.saveDescriptionAmounts({ ...input, description: "Unknown fictional item",
    requestId: crypto.randomUUID() }), /existing description/);
  api.manageChoice({ type: "expense", kind: "description", action: "edit", name: description,
    previousCategory: snapshot.mappings.expense[0].category, category: snapshot.mappings.expense[0].category,
    newName: "Renamed sample item", requestId: crypto.randomUUID() });
  assert.equal(api.getData().savedAmounts[0].description, "Renamed sample item");
  api.saveDescriptionAmounts({ ...input, description: "Renamed sample item", amounts: [],
    requestId: crypto.randomUUID() });
  assert.equal(api.getData().savedAmounts.length, 0);
});


test("description creation and editing store validated optional defaults atomically", () => {
  const f = fixture(), api = f.context;
  api.getData();
  api.managePaymentOption({ action: "add", method: "UPI", name: "Sample pay", requestId: crypto.randomUUID() });
  const input = { kind: "description", type: "expense", name: "Sample service", category: "Food",
    defaults: { amounts: [15, 30], paymentMethod: "UPI", paymentDetail: "Sample pay" },
    requestId: crypto.randomUUID() };
  api.addLookupOption(input);
  let preset = api.getData().savedAmounts.find(record => record.description === input.name);
  assert.equal(preset.paymentDetail, "Sample pay");
  assert.deepEqual(Array.from(preset.amounts), [15, 30]);
  api.manageChoice({ kind: "description", action: "edit", type: "expense", name: input.name,
    newName: "Sample service renamed", previousCategory: "Food", category: "Food",
    defaults: { amounts: [], paymentMethod: "Cash", paymentDetail: "" }, requestId: crypto.randomUUID() });
  preset = api.getData().savedAmounts.find(record => record.description === "Sample service renamed");
  assert.equal(preset.paymentMethod, "Cash");
  assert.equal(preset.amounts.length, 0);
  api.manageChoice({ kind: "paymentType", action: "remove", name: "Cash", confirmed: true,
    requestId: crypto.randomUUID() });
  assert.equal(api.getData().savedAmounts.find(record => record.description === "Sample service renamed").paymentMethod, "");
  assert.throws(() => api.addLookupOption({ ...input, name: "Invalid sample",
    defaults: { amounts: [1], paymentMethod: "Unknown", paymentDetail: "" }, requestId: crypto.randomUUID() }), /payment method/);
  assert.equal(api.getData().mappings.expense.some(record => record.description === "Invalid sample"), false);
});

test("monthly automatic entries catch up once, require review, and survive receipt cleanup and deletion", () => {
  const f = fixture(), api = f.context;
  api.getData();
  api.automaticToday_ = () => "2026-03-31";
  const input = { action: "save", type: "expense", description: "Sample subscription",
    amount: 19, category: "Food", firstDate: "2026-01-31", notes: "Sample monthly note",
    paymentMethod: "Cash", requestId: crypto.randomUUID() };
  api.addLookupOption({ kind: "description", type: "expense", name: input.description, category: input.category, requestId: crypto.randomUUID() });
  api.saveAutomaticEntry(input);
  let snapshot = api.getData();
  let generated = snapshot.transactions.filter(entry => entry.description === input.description);
  assert.deepEqual(Array.from(generated, entry => entry.date), ["2026-01-31", "2026-02-28", "2026-03-31"]);
  assert.ok(generated.every(entry => entry.issues.includes("Automatic entry awaiting review")));
  api.getData();
  assert.equal(api.getData().transactions.filter(entry => entry.description === input.description).length, 3);
  const entry = generated[0];
  api.setReview({ type: entry.type, row: entry.row, fingerprint: entry.fingerprint,
    decision: "Okay", acceptAutomatic: true, note: entry.reviewNote, requestId: crypto.randomUUID() });
  assert.equal(api.getData().transactions.find(item => item.description === input.description && item.date === entry.date).issues.length, 0);
  api.deleteTransaction({ type: entry.type, row: entry.row, fingerprint: entry.fingerprint, confirmed: true,
    requestId: crypto.randomUUID() });
  for (const key of Object.keys(f.properties)) if (key.startsWith("request:")) delete f.properties[key];
  assert.equal(api.getData().transactions.filter(entry => entry.description === input.description).length, 2);
  api.saveAutomaticEntry({ action: "pause", id: input.requestId, requestId: crypto.randomUUID() });
  api.automaticToday_ = () => "2026-04-30";
  assert.equal(api.getData().transactions.filter(entry => entry.description === input.description).length, 2);
  api.saveAutomaticEntry({ action: "resume", id: input.requestId, requestId: crypto.randomUUID() });
  assert.equal(api.getData().transactions.filter(entry => entry.description === input.description).length, 3);
});

test("automatic dates handle leap years and future dates", () => {
  const api = fixture().context;
  assert.deepEqual(Array.from(api.automaticDueDates_("2028-01-31", "2028-02-29")), ["2028-01-31", "2028-02-29"]);
  assert.equal(api.automaticDueDates_("2026-12-23", "2026-12-03").length, 0);
});

test("automatic recurrence distinguishes calendar months from exact weeks across year boundaries", () => {
  const api = fixture().context;
  const due = (...args) => Array.from(api.automaticDueDates_(...args));
  assert.deepEqual(due("2026-01-31", "2026-05-31", 2, "months"), ["2026-01-31", "2026-03-31", "2026-05-31"]);
  assert.deepEqual(due("2026-01-31", "2026-12-31", 3, "months"), ["2026-01-31", "2026-04-30", "2026-07-31", "2026-10-31"]);
  assert.deepEqual(due("2028-02-29", "2029-12-31", 12, "months"), ["2028-02-29", "2029-02-28"]);
  assert.deepEqual(due("2026-01-01", "2026-03-01", 4, "weeks"), ["2026-01-01", "2026-01-29", "2026-02-26"]);
  assert.deepEqual(due("2026-03-01", "2026-03-22", 1, "weeks"), ["2026-03-01", "2026-03-08", "2026-03-15", "2026-03-22"]);
  assert.deepEqual(due("2026-12-28", "2027-02-01", 1, "weeks"), ["2026-12-28", "2027-01-04", "2027-01-11", "2027-01-18", "2027-01-25", "2027-02-01"]);
  assert.deepEqual(due("2026-01-31", "2026-12-31", 5, "months"), ["2026-01-31", "2026-06-30", "2026-11-30"]);
  assert.deepEqual(due("2026-04-01", "2026-03-31", 1, "weeks"), []);
});

test("automatic recurrence validation rejects invalid inputs before storing a schedule", () => {
  const f = fixture(), api = f.context;
  const data = api.getData();
  const input = { action: "save", type: "expense", description: data.mappings.expense[0].description,
    category: "Food", amount: 19, firstDate: "2026-12-23" };
  for (const repeatEvery of [0, -1, 1.5, 121, "", "invalid"]) {
    assert.throws(() => api.saveAutomaticEntry({ ...input, repeatEvery, repeatUnit: "weeks", requestId: crypto.randomUUID() }), /repeat interval/);
  }
  assert.throws(() => api.saveAutomaticEntry({ ...input, repeatEvery: 1, repeatUnit: "days", requestId: crypto.randomUUID() }), /repeat interval/);
  assert.equal(api.automaticEntries_(f.book).length, 0);
});

test("weekly occurrences share a month without collisions and never replay after deletion", () => {
  const f = fixture(), api = f.context;
  const data = api.getData(), description = data.mappings.expense[0].description;
  api.automaticToday_ = () => "2026-01-29";
  const requestId = crypto.randomUUID();
  api.saveAutomaticEntry({ action: "save", type: "expense", description, category: "Food", amount: 19,
    firstDate: "2026-01-01", repeatEvery: 4, repeatUnit: "weeks", requestId });
  let entries = api.getData().transactions.filter(entry => entry.reviewNote.startsWith("Automatic entry:"));
  assert.deepEqual(Array.from(entries, entry => entry.date), ["2026-01-01", "2026-01-29"]);
  assert.ok(entries.every(entry => entry.issues.includes("Automatic entry awaiting review")));
  const receipts = f.sheets[f.config.automaticRunsSheet].getRange(2, 1, 2, 3).getValues();
  assert.deepEqual(receipts.map(row => row[0]), [requestId + ":2026-01-01", requestId + ":2026-01-29"]);
  api.deleteTransaction({ type: entries[0].type, row: entries[0].row, fingerprint: entries[0].fingerprint,
    confirmed: true, requestId: crypto.randomUUID() });
  entries = api.getData().transactions.filter(entry => entry.reviewNote.startsWith("Automatic entry:"));
  assert.deepEqual(Array.from(entries, entry => entry.date), ["2026-01-29"]);
  api.saveAutomaticEntry({ action: "pause", id: requestId, requestId: crypto.randomUUID() });
  assert.equal(api.automaticEntries_(f.book)[0].repeatEvery, 4);
  assert.equal(api.automaticEntries_(f.book)[0].repeatUnit, "weeks");
});

test("legacy monthly schedules and receipts remain valid when recurrence columns are added", () => {
  const f = fixture(), api = f.context;
  const data = api.getData(), description = data.mappings.expense[0].description;
  const id = crypto.randomUUID();
  api.automaticToday_ = () => "2026-01-31";
  api.saveAutomaticEntry({ action: "save", type: "expense", description, category: "Food", amount: 19,
    firstDate: "2026-01-31", requestId: id });
  api.getData();
  const schedules = f.sheets[f.config.automaticEntriesSheet];
  schedules.cells.forEach(row => row.splice(12)); // Original 12-column workbook.
  const runs = f.sheets[f.config.automaticRunsSheet];
  runs.cells[1][0] = id + ":2026-01"; // Original monthly receipt key.
  runs.cells[1][2] = new Date("2026-01-30T18:30:00Z");
  assert.equal(api.automaticEntries_(f.book)[0].repeatEvery, 1);
  assert.equal(api.automaticEntries_(f.book)[0].repeatUnit, "months");
  assert.equal(api.getData().transactions.filter(entry => entry.reviewNote.startsWith("Automatic entry:")).length, 1);
  api.saveAutomaticEntry({ action: "save", id, type: "expense", description, category: "Food", amount: 19,
    firstDate: "2026-01-31", repeatEvery: 1, repeatUnit: "weeks", requestId: crypto.randomUUID() });
  assert.equal(schedules.getMaxColumns(), 15);
  assert.deepEqual(schedules.cells[0].slice(12), ["Repeat every", "Repeat unit", "End date"]);
  api.automaticToday_ = () => "2026-02-07";
  assert.deepEqual(Array.from(api.getData().transactions.filter(entry => entry.reviewNote.startsWith("Automatic entry:")), entry => entry.date), ["2026-01-31", "2026-02-07"]);
});

test("weekly backlog remains bounded and resumes without duplicated occurrences", () => {
  const f = fixture(), api = f.context;
  const data = api.getData();
  api.automaticToday_ = () => "2026-12-31";
  api.saveAutomaticEntry({ action: "save", type: "expense", description: data.mappings.expense[0].description,
    category: "Food", amount: 19, firstDate: "2026-01-01", repeatEvery: 1, repeatUnit: "weeks", requestId: crypto.randomUUID() });
  let dataAfter = api.getData();
  assert.equal(dataAfter.transactions.filter(entry => entry.reviewNote.startsWith("Automatic entry:")).length, 24);
  assert.match(dataAfter.automaticErrors.join(" "), /More automatic entries/);
  api.getData();
  dataAfter = api.getData();
  const dates = Array.from(dataAfter.transactions.filter(entry => entry.reviewNote.startsWith("Automatic entry:")), entry => entry.date);
  assert.equal(dates.length, 53);
  assert.equal(new Set(dates).size, 53);
  assert.equal(dataAfter.automaticErrors.length, 0);
});

test("interrupted recurrence edits stay inactive and malformed stored intervals do not generate entries", () => {
  const f = fixture(), api = f.context;
  const data = api.getData(), id = crypto.randomUUID();
  const input = { action: "save", type: "expense", description: data.mappings.expense[0].description,
    category: "Food", amount: 19, firstDate: "2026-12-23" };
  api.saveAutomaticEntry({ ...input, requestId: id });
  const literal = api.literal_;
  api.literal_ = (range, value) => {
    if (value === "weeks") throw new Error("Sample interrupted schedule write");
    return literal(range, value);
  };
  assert.throws(() => api.saveAutomaticEntry({ ...input, id, repeatEvery: 4, repeatUnit: "weeks", requestId: crypto.randomUUID() }), /interrupted/);
  api.literal_ = literal;
  api.automaticToday_ = () => "2026-12-31";
  assert.equal(api.automaticEntries_(f.book)[0].active, false);
  assert.equal(api.getData().transactions.filter(entry => entry.reviewNote.startsWith("Automatic entry:")).length, 0);
  const sheet = f.sheets[f.config.automaticEntriesSheet];
  sheet.getRange(2, 11).setValue("Yes");
  sheet.getRange(2, 13).setValue(0);
  const result = api.getData();
  assert.match(result.automaticErrors.join(" "), /repeat interval/);
  assert.equal(result.transactions.filter(entry => entry.reviewNote.startsWith("Automatic entry:")).length, 0);
});

test("automatic partial writes remain blocked and expose an uncertain result on refresh", () => {
  const f = fixture(), api = f.context;
  api.getData();
  api.automaticToday_ = () => "2026-01-23";
  api.addLookupOption({ kind: "description", type: "income", name: "Sample recurring income", category: api.getData().categories.income[0], requestId: crypto.randomUUID() });
  api.saveAutomaticEntry({ action: "save", type: "income", description: "Sample recurring income",
    amount: 100, category: api.getData().categories.income[0], firstDate: "2026-01-23", requestId: crypto.randomUUID() });
  const append = api.appendTransaction_;
  let appends = 0;
  api.appendTransaction_ = (...args) => {
    appends++;
    const result = append(...args);
    throw new Error("Sample interrupted response");
  };
  assert.equal(api.getData().automaticErrors.length, 1);
  api.appendTransaction_ = append;
  const snapshot = api.getData();
  assert.match(snapshot.automaticErrors[0], /uncertain/);
  assert.equal(appends, 1);
  assert.equal(snapshot.transactions.filter(entry => entry.description === "Sample recurring income").length, 1);
});

test("automatic schedules validate before storage and record income and investments", () => {
  const f = fixture(), api = f.context;
  api.getData();
  api.automaticToday_ = () => "2026-01-23";
  for (const type of ["income", "investment"]) {
    const category = api.getData().categories[type][0];
    const input = { action: "save", type, category, description: "Sample recurring " + type,
      amount: 100, firstDate: "2026-01-23", requestId: crypto.randomUUID() };
    assert.throws(() => api.saveAutomaticEntry({ ...input, amount: 0 }), /positive/);
    api.addLookupOption({ kind: "description", type, name: input.description, category, requestId: crypto.randomUUID() });
    api.saveAutomaticEntry(input);
    const entry = api.getData().transactions.find(entry => entry.description === input.description);
    assert.equal(entry.amount, 100);
    assert.ok(entry.issues.includes("Automatic entry awaiting review"));
  }
});


test("automatic schedules normalize native sheet dates and serials and tolerate malformed dates", () => {
  const f = fixture(), api = f.context;
  api.getData();
  api.automaticToday_ = () => "2026-01-23";
  const description = api.getData().mappings.expense[0].description;
  api.saveAutomaticEntry({ action: "save", type: "expense", description, amount: 19,
    category: "Food", firstDate: "2026-01-23", requestId: crypto.randomUUID() });
  const sheet = f.sheets[f.config.automaticEntriesSheet];
  for (const value of [new Date("2026-01-22T18:30:00Z"), 46045, "2026-01-23"]) {
    sheet.getRange(2, 6).setValue(value);
    const entry = api.automaticEntries_(f.book)[0];
    assert.match(entry.firstDate, /^2026-01-23$/);
    assert.doesNotThrow(() => api.getData());
  }
  sheet.getRange(2, 6).setValue("2026-99-99");
  assert.equal(api.automaticEntries_(f.book)[0].firstDate, "");
  sheet.getRange(2, 6).setValue("invalid sample date");
  const snapshot = api.getData();
  assert.equal(snapshot.automaticEntries[0].firstDate, "");
  assert.match(snapshot.automaticErrors[0], /first due date/);
});

test('group statuses initialize existing tags once, start new groups on save, and persist after deletion', () => {
  const f = fixture(), api = f.context;
  let data = api.getData();
  const existing = data.trips[0];
  assert.equal(data.groupStatuses.find(record => record.name === existing).status, 'In progress');
  api.createExpenseGroup({ name: 'Sample event', requestId: crypto.randomUUID() });
  data = api.getData();
  assert.equal(data.groupStatuses.find(record => record.name === 'Sample event').status, 'Not started');
  const request = { type: 'expense', description: 'Sample event payment', category: 'Food', amount: 15,
    date: '2026-02-03', trip: 'Sample event', requestId: crypto.randomUUID() };
  addSavedTransaction(api, request); addSavedTransaction(api, request);
  data = api.getData();
  assert.equal(data.groupStatuses.find(record => record.name === 'Sample event').status, 'In progress');
  const entries = data.transactions.filter(entry => entry.trip === 'Sample event');
  assert.equal(entries.length, 1);
  api.deleteTransaction({ ...entries[0], confirmed: true, requestId: crypto.randomUUID() });
  assert.equal(api.getData().groupStatuses.find(record => record.name === 'Sample event').status, 'In progress');
  const sheet = f.sheets[f.config.groupStatusesSheet];
  assert.equal(sheet.getRange(1, 1).getValues()[0][0], 'Expense group');
  assert.equal(sheet.getRange(1, 2).getValues()[0][0], 'Status');
});

test('completed groups reject new assignments, retain existing tags during corrections, and can be reopened', () => {
  const f = fixture(), api = f.context;
  let data = api.getData();
  const name = data.trips[0];
  const complete = { name, previousStatus: 'In progress', status: 'Completed', requestId: crypto.randomUUID() };
  api.setGroupStatus(complete); api.setGroupStatus(complete);
  const input = { type: 'expense', description: 'Sample blocked payment', amount: 12, date: '2026-02-03',
    category: 'Food', trip: name, requestId: crypto.randomUUID() };
  assert.throws(() => addSavedTransaction(api, input), /completed/);
  assert.equal(api.getSubmissionStatus({ requestId: input.requestId, workspaceRevision: 1 }).status, 'notStarted');
  const transaction = data.transactions.find(entry => entry.type === 'expense');
  assert.throws(() => addSavedTransaction(api, { ...input, row: transaction.row, fingerprint: transaction.fingerprint, requestId: crypto.randomUUID() }), /completed/);
  api.updateTransaction({ ...transaction, amount: 65, requestId: crypto.randomUUID() });
  data = api.getData();
  assert.equal(data.transactions.find(entry => entry.type === 'expense').trip, name);
  assert.equal(data.groupStatuses.find(record => record.name === name).status, 'Completed');
  api.setGroupStatus({ name, previousStatus: 'Completed', status: 'Not started', requestId: crypto.randomUUID() });
  assert.equal(api.getData().groupStatuses.find(record => record.name === name).status, 'Not started');
  addSavedTransaction(api, { ...input, requestId: crypto.randomUUID() });
  assert.equal(api.getData().groupStatuses.find(record => record.name === name).status, 'In progress');
});

test('group status updates validate stale snapshots, workspace, permissions and allowed labels before writing', () => {
  const f = fixture(), api = f.context, name = api.getData().trips[0];
  for (const patch of [ { name: 'Missing sample group' }, { status: 'Other' }, { previousStatus: 'Not started' }, { workspaceRevision: -1 } ]) {
    const input = { name, status: 'Completed', previousStatus: 'In progress', requestId: crypto.randomUUID(), ...patch };
    assert.throws(() => api.setGroupStatus(input), /valid expense group|changed/);
    assert.equal(api.getSubmissionStatus({ requestId: input.requestId, workspaceRevision: 1 }).status, 'notStarted');
  }
  f.setActiveEmail('someone@example.test');
  assert.throws(() => api.setGroupStatus({ name, status: 'Completed', previousStatus: 'In progress', requestId: crypto.randomUUID() }), /private/);
  assert.equal(f.getLockCount(), 0);
});

test('group renames preserve completion, including case-only edits, and removal clears metadata', () => {
  const f = fixture(), api = f.context, name = api.getData().trips[0];
  api.setGroupStatus({ name, previousStatus: 'In progress', status: 'Completed', requestId: crypto.randomUUID() });
  for (const [oldName, newName] of [[name, 'Sample renamed event'], ['Sample renamed event', 'SAMPLE RENAMED EVENT']]) {
    api.manageChoice({ kind: 'group', action: 'edit', name: oldName, newName, requestId: crypto.randomUUID() });
    const data = api.getData();
    assert.equal(data.groupStatuses.find(record => record.name === newName).status, 'Completed');
    assert.equal(data.transactions.find(entry => entry.type === 'expense').trip, newName);
  }
  api.manageChoice({ kind: 'group', action: 'remove', name: 'SAMPLE RENAMED EVENT', confirmed: true, requestId: crypto.randomUUID() });
  assert.equal(api.getData().groupStatuses.some(record => record.name === 'SAMPLE RENAMED EVENT'), false);
  api.createExpenseGroup({ name: 'SAMPLE RENAMED EVENT', requestId: crypto.randomUUID() });
  assert.equal(api.getData().groupStatuses.find(record => record.name === 'SAMPLE RENAMED EVENT').status, 'Not started');
});

test('single edits and bulk group assignments start groups and block completed destinations atomically', () => {
  const f = fixture(), api = f.context;
  api.createExpenseGroup({ name: 'Sample single edit event', requestId: crypto.randomUUID() });
  let transaction = api.getData().transactions.find(entry => entry.type === 'expense');
  api.updateTransaction({ ...transaction, trip: 'Sample single edit event', requestId: crypto.randomUUID() });
  assert.equal(api.getData().groupStatuses.find(record => record.name === 'Sample single edit event').status, 'In progress');
  api.createExpenseGroup({ name: 'Sample bulk event', requestId: crypto.randomUUID() });
  transaction = api.getData().transactions.find(entry => entry.type === 'expense');
  api.updateTransactions({ entries: [transaction], changes: { trip: 'Sample bulk event' }, confirmed: true, requestId: crypto.randomUUID() });
  assert.equal(api.getData().groupStatuses.find(record => record.name === 'Sample bulk event').status, 'In progress');
  api.setGroupStatus({ name: 'Sample single edit event', previousStatus: 'In progress', status: 'Completed', requestId: crypto.randomUUID() });
  transaction = api.getData().transactions.find(entry => entry.type === 'expense');
  const input = { entries: [transaction], changes: { trip: 'Sample single edit event', amount: 999 }, confirmed: true, requestId: crypto.randomUUID() };
  assert.throws(() => api.updateTransactions(input), /completed/);
  assert.equal(api.getData().transactions.find(entry => entry.type === 'expense').amount, transaction.amount);
});

test('automatic entries start active groups and skip completed groups without recording occurrence receipts', () => {
  const f = fixture(), api = f.context;
  api.getData(); api.automaticToday_ = () => '2026-01-23';
  api.createExpenseGroup({ name: 'Sample schedule event', requestId: crypto.randomUUID() });
  const description = api.getData().mappings.expense[0].description;
  api.saveAutomaticEntry({ action: 'save', type: 'expense', description, amount: 19, category: 'Food',
    trip: 'Sample schedule event', firstDate: '2026-01-23', requestId: crypto.randomUUID() });
  let data = api.getData();
  assert.equal(data.groupStatuses.find(record => record.name === 'Sample schedule event').status, 'In progress');
  api.setGroupStatus({ name: 'Sample schedule event', previousStatus: 'In progress', status: 'Completed', requestId: crypto.randomUUID() });
  api.automaticToday_ = () => '2026-02-23';
  data = api.getData();
  assert.equal(data.transactions.filter(entry => entry.trip === 'Sample schedule event').length, 1);
  assert.match(data.automaticErrors.join(' '), /completed/);
  const receipts = f.sheets[f.config.automaticRunsSheet].getRange(2, 1, 2, 2).getValues();
  assert.equal(receipts[1][0], '');
});

test('transaction form preferences default on and persist without changing workbook data', () => {
  const f = fixture(), api = f.context;
  const snapshot = api.getData();
  assert.deepEqual(JSON.parse(JSON.stringify(snapshot.transactionFormOptions)), { payments: true, groups: true, notes: true });
  const before = JSON.stringify(Object.fromEntries(Object.entries(f.sheets).map(([name, sheet]) => [name, sheet.cells])));
  const input = { requestId: 'form_options_save', workspaceRevision: snapshot.workspaceRevision, options: { payments: false, groups: false, notes: false } };
  assert.equal(api.saveTransactionFormOptions(input).ok, true);
  assert.deepEqual(JSON.parse(JSON.stringify(api.getData().transactionFormOptions)), input.options);
  assert.equal(JSON.stringify(Object.fromEntries(Object.entries(f.sheets).map(([name, sheet]) => [name, sheet.cells]))), before);
  // Replaying an already saved command cannot overwrite a later choice.
  api.saveTransactionFormOptions({ ...input, requestId: 'form_options_later', options: { payments: true, groups: false, notes: true } });
  api.saveTransactionFormOptions(input);
  assert.equal(api.getData().transactionFormOptions.payments, true);
  prepareProfileWorkbook(f);
  const profile = profileInput(f);
  api.saveWorkspaceSettings(profile);
  assert.equal(api.getData().transactionFormOptions.groups, false);
});

test('transaction form preferences reject malformed, stale and unauthorized updates', () => {
  const f = fixture(), api = f.context, revision = api.getData().workspaceRevision;
  const input = { requestId: 'form_options_validation', workspaceRevision: revision, options: { payments: true, groups: true, notes: true } };
  for (const options of [{}, { ...input.options, notes: 'false' }, { ...input.options, amount: false }, null]) {
    assert.throws(() => api.saveTransactionFormOptions({ ...input, options }), /valid setting/);
    assert.equal(f.properties['request:' + input.requestId], undefined);
  }
  assert.throws(() => api.saveTransactionFormOptions({ ...input, workspaceRevision: -1 }), /Workspace settings changed/);
  f.setActiveEmail('another.owner@example.test');
  assert.throws(() => api.saveTransactionFormOptions(input), /private to the owner/);
  assert.equal(f.getLockCount(), 0);
});

for (const type of ['expense', 'income', 'investment']) {
  test(`${type} new transactions require a saved description and store its canonical spelling`, () => {
    const f = fixture(), api = f.context, revision = api.getData().workspaceRevision;
    const category = api.getData().categories[type][0];
    const input = { type, description: ' unsaved fictional label ', category, amount: 10,
      date: '2026-12-15', requestId: 'saved_description_only_' + type, workspaceRevision: revision };
    const before = JSON.stringify(Object.fromEntries(Object.entries(f.sheets).map(([name, sheet]) => [name, sheet.cells])));
    // Raw endpoint: this assertion deliberately does not use the setup helper.
    assert.throws(() => api.addTransaction(input), /Choose a saved description/);
    assert.equal(f.properties['request:' + input.requestId], undefined);
    assert.equal(JSON.stringify(Object.fromEntries(Object.entries(f.sheets).map(([name, sheet]) => [name, sheet.cells]))), before);
    api.addLookupOption({ kind: 'description', type, name: 'Saved fictional label', category,
      requestId: 'save_fictional_description_' + type });
    const result = api.addTransaction({ ...input, description: '  sAVED FICTIONAL LABEL  ' });
    const sheet = f.sheets[f.resolve(f.config.sheets[type])];
    assert.equal(sheet.cells[result.row - 1][f.config.layout.journal.description - 1], 'Saved fictional label');
    assert.equal(api.addTransaction({ ...input, description: 'Saved fictional label' }).row, result.row);
    assert.equal(api.getData().mappings[type].filter(row => row.description === 'Saved fictional label').length, 1);
  });
}


test("initial reports use the workbook-time-zone current year instead of the legacy setup year", () => {
  const f = fixture({ apply: config => { config.year = 2020; } });
  const currentYear = Number(f.rawContext.Utilities.formatDate(new Date(), f.book.getSpreadsheetTimeZone()).slice(0, 4));
  const data = f.rawContext.getData();
  assert.equal(data.config.year, currentYear);
  assert.equal(data.config.currentYear, currentYear);
  assert.equal(f.rawContext.getData({ year: 2020 }).transactions.length, 1);
  assert.ok(data.years.includes(2020));
});


test("profile reporting years control the picker without deleting hidden history", () => {
  const f = fixture(), api = f.rawContext;
  prepareProfileWorkbook(f);
  api.getData({ year: 2026 }); // Initialize existing metadata before comparing journal contents.
  const original = JSON.stringify(f.expense.cells);
  api.saveWorkspaceSettings(profileInput(f, { reportingYears: [2028, 2027, 2028] }));
  assert.deepEqual(Array.from(api.getWorkspaceSettings().reportingYears), [2027, 2028]);
  const data = api.getData();
  assert.deepEqual(Array.from(data.years), [2028, 2027]);
  assert.ok([2027, 2028].includes(data.config.year));
  assert.equal(api.getData({ year: 2026 }).config.year, data.config.year);
  assert.equal(JSON.stringify(f.expense.cells), original);
  api.saveWorkspaceSettings(profileInput(f, { revision: 2, reportingYears: [2026] }));
  assert.equal(api.getData().transactions.length, 1);
  assert.deepEqual(Array.from(api.getData().years), [2026]);
  api.saveWorkspaceSettings(profileInput(f, { revision: 3 }));
  assert.deepEqual(Array.from(api.getWorkspaceSettings().reportingYears), [2026]);
});

test("invalid reporting years leave profile settings and workbook data unchanged", () => {
  for (const reportingYears of [[], [0], [1899], [10000], [2026.5], [null], ["bad"], "2026, 2027", Array(101).fill(2026)]) {
    const f = fixture(), api = f.rawContext;
    prepareProfileWorkbook(f);
    const before = f.properties["kashlo:workspace:v1"], cells = JSON.stringify(f.expense.cells);
    assert.throws(() => api.saveWorkspaceSettings(profileInput(f, { reportingYears })), /reporting years|Choose a year/);
    assert.equal(f.properties["kashlo:workspace:v1"], before);
    assert.equal(JSON.stringify(f.expense.cells), cells);
  }
});


test("legacy dashboard migration breaks the selected-month cycle and removes assigned-year titles", () => {
  const f = fixture({ legacy: true }), api = f.rawContext;
  prepareProfileWorkbook(f);
  const dashboard = f.sheets[f.resolve(f.config.dashboardSheet)];
  dashboard.getRange(1, 1).setFormula(`=IF('Start here'!$B$16="","Dashboard",'Start here'!$B$16&" Dashboard")`);
  dashboard.getRange(3, 2).setFormula("=A12");
  const getRange = dashboard.getRange.bind(dashboard), selectedDate = 46539;
  dashboard.getRange = (...args) => {
    const range = getRange(...args);
    if (args[0] === 3 && args[1] === 2) {
      const values = range.getValues;
      range.getValues = () => range.getFormula() === "=A12" ? [[selectedDate]] : values();
    }
    return range;
  };
  api.ensureMultiYearWorkbook_(f.book);
  assert.equal(dashboard.getRange(3, 2).getFormula(), "");
  assert.equal(dashboard.getRange(3, 2).getValues()[0][0], selectedDate);
  assert.equal(dashboard.getRange(1, 1).getFormula(), "");
  assert.equal(dashboard.getRange(1, 1).getValues()[0][0], "Dashboard");
  assert.equal(dashboard.getRange(12, 1).getFormula(), "=DATE(YEAR($B$3),1,1)");
});

// Entirely fictional alerts. Never use exported personal email messages here.
function gmailAlert(text, overrides = {}) {
  return { id: 'fictionalmail01', internalDate: String(Date.UTC(2026, 10, 18, 10)), payload: {
    mimeType: 'text/plain', headers: [
      { name: 'From', value: 'Example Alerts <alerts@example.test>' },
      { name: 'Authentication-Results', value: 'mx.google.com; dmarc=pass header.from=example.test' }
    ], body: { data: Buffer.from(text).toString('base64url') }
  }, ...overrides };
}
const fictionalCardAlert = 'Dear Customer,\nTransaction Amount: INR 125.50\nMerchant Name: Sample appliance\nExample Credit Card No. XX4321\nDate & Time: 18-11-2026, 11:00:00 IST\nAvailable Limit: INR 99999.00\nTotal Credit Limit: INR 100000.00';
function gmailFixture() {
  const f = fixture(), api = f.rawContext, source = { id: 'fictional-source', sender: 'alerts@example.test', last4: '4321', channel: 'card', method: 'Card', detail: 'Sample card' };
  api.Utilities.base64DecodeWebSafe = data => {
    if (typeof data !== 'string' || data.length % 4 || !/^[A-Za-z0-9_-]*={0,2}$/.test(data)) throw new Error('Could not decode string.');
    return Buffer.from(data, 'base64url');
  };
  api.Utilities.newBlob = bytes => ({ getDataAsString: () => Buffer.from(bytes).toString('utf8') });
  let gmailUuid = 0;
  api.Utilities.getUuid = () => 'fictional-id-' + ++gmailUuid;
  const payment = f.book.insertSheet(f.config.paymentMethodsSheet);
  payment.getRange(1, 1, 2, 3).setValues([['Payment method', 'Name', 'Available for new entries'], ['Card', 'Sample card', 'Yes']]);
  // The fixture's older shared labels are deliberately made journal-specific.
  const c = f.config.layout.lookup;
  f.sheets[f.resolve(f.config.lookupSheets.income)].getRange(c.firstDataRow, c.description).setValue('Sample salary');
  f.sheets[f.resolve(f.config.lookupSheets.investment)].getRange(c.firstDataRow, c.description).setValue('Sample fund');
  f.sheets[f.resolve(f.config.lookupSheets.expense)].getRange(c.firstDataRow, c.description).setValue('Sample appliance');
  const record = JSON.parse(f.properties['kashlo:workspace:v1']);
  record.gmailImports = { enabled: true, startDate: '2026-11-01', sources: [source], version: 1, triggerId: 'fictional-trigger', timeZone: 'Asia/Kolkata' };
  f.properties['kashlo:workspace:v1'] = JSON.stringify(record);
  const messages = [gmailAlert(fictionalCardAlert)], calls = [], triggers = [];
  api.Gmail = { Users: { getProfile: () => ({ emailAddress: 'owner@example.test' }), Messages: {
    list: (_, args) => { calls.push(args); return { messages: messages.map(m => ({ id: m.id })) }; },
    get: (_, id) => messages.find(m => m.id === id)
  } } };
  api.ScriptApp = { AuthMode: { FULL: 'FULL' }, AuthorizationStatus: { REQUIRED: 'REQUIRED', NOT_REQUIRED: 'NOT_REQUIRED' },
    getAuthorizationInfo: () => ({ getAuthorizationStatus: () => 'NOT_REQUIRED', getAuthorizationUrl: () => null }), newTrigger: name => {
    const builder = { timeBased: () => builder, atHour: hour => { assert.equal(hour, 1); return builder; }, nearMinute: minute => { assert.equal(minute, 0); return builder; },
      everyDays: days => { assert.equal(days, 1); return builder; }, inTimezone: zone => { assert.equal(zone, 'Asia/Kolkata'); return builder; },
      create: () => { const t = { getUniqueId: () => 'new-fictional-trigger', getHandlerFunction: () => name }; triggers.push(t); return t; } }; return builder;
  }, getProjectTriggers: () => [...triggers], deleteTrigger: t => { triggers.splice(triggers.indexOf(t), 1); } };
  return { ...f, api, source, messages, calls, triggers };
}

test('Gmail parsers bind the amount to the transaction, never the available balance', () => {
  const f = gmailFixture(), parsed = f.api.gmailParse_(gmailAlert(fictionalCardAlert));
  assert.equal(parsed.amount, 125.5); assert.equal(parsed.merchant, 'Sample appliance');
  assert.equal(parsed.date, '2026-11-18'); assert.equal(parsed.currency, 'INR'); assert.equal(parsed.channel, 'card');
  const upi = f.api.gmailParse_(gmailAlert('Rs.25.50 is debited from your account ending 4321 towards VPA sample@upi (Sample meal) on 18-11-26.\nUPI transaction reference no.: 123456789012.'));
  assert.equal(upi.amount, 25.5); assert.equal(upi.last4, '4321'); assert.equal(upi.channel, 'upi'); assert.equal(upi.date, '2026-11-18');
});
test('Gmail prefers plain MIME parts and ignores attachment bodies', () => {
  const f = gmailFixture(), email = gmailAlert('');
  email.payload.mimeType = 'multipart/mixed'; delete email.payload.body;
  email.payload.parts = [gmailAlert(fictionalCardAlert).payload, { mimeType: 'text/plain', filename: 'private.txt', body: { data: Buffer.from('ignored').toString('base64url') } },
    { mimeType: 'text/html', body: { data: Buffer.from('<b>Transaction Amount: INR 999</b>').toString('base64url') } }];
  assert.equal(f.api.gmailParse_(email).amount, 125.5);
  email.payload.parts = [{ mimeType: 'text/html', body: { data: Buffer.from(fictionalCardAlert.replace(/\n/g, '<br>')).toString('base64url') } }];
  assert.equal(f.api.gmailParse_(email).amount, 125.5);
});
test('Gmail rejects unauthenticated, failed, ambiguous, malformed and reminder emails', () => {
  const f = gmailFixture();
  for (const text of [fictionalCardAlert + '\nTransaction Amount: INR 3', fictionalCardAlert.replace('125.50', '1,2'), fictionalCardAlert.replace('18-11-2026', '31-02-2026'),
    fictionalCardAlert + '\nThis transaction failed', 'Your statement is ready. Available balance INR 100.00'])
    assert.ok(f.api.gmailParse_(gmailAlert(text)).issue, text);
  const email = gmailAlert(fictionalCardAlert);
  email.payload.headers[1].value = 'mx.google.com; dmarc=pass header.from=unrelated.test';
  assert.match(f.api.gmailParse_(email).issue, /authenticated/);
  email.payload.headers[1].value = 'untrusted.example; dmarc=pass header.from=example.test';
  assert.match(f.api.gmailParse_(email).issue, /authenticated/);
});
test('Gmail imports once, enters Review and keeps its receipt after transaction deletion', () => {
  const f = gmailFixture(), api = f.api;
  api.scanGmailImports({ workspaceRevision: 1 });
  const imported = api.getData({ year: 2026 }).transactions.find(t => t.notes.includes('Added automatically from Gmail.'));
  assert.ok(imported); assert.equal(imported.paymentDetail, 'Sample card');
  assert.ok(imported.issues.includes('Gmail import awaiting review'));
  api.scanGmailImports({ workspaceRevision: 1 });
  assert.equal(api.gmailRecords_(f.book).length, 1);
  api.deleteTransaction({ type: imported.type, row: imported.row, fingerprint: imported.fingerprint, confirmed: true, workspaceRevision: 1, requestId: 'gmail_delete_fictional' });
  api.scanGmailImports({ workspaceRevision: 1 });
  assert.equal(api.getData({ year: 2026 }).transactions.filter(t => t.notes.includes('Added automatically from Gmail.')).length, 0);
  assert.equal(api.gmailRecords_(f.book)[0].status, 'Imported');
});
test('Gmail Okay accepts an imported entry without changing the amount', () => {
  const f = gmailFixture(); f.api.scanGmailImports({ workspaceRevision: 1 });
  const entry = f.api.getData({ year: 2026 }).transactions.find(t => t.issues.includes('Gmail import awaiting review'));
  f.api.setReview({ ...entry, workspaceRevision: 1, requestId: 'gmail_accept_fictional', decision: 'Okay', acceptAutomatic: true, note: entry.reviewNote });
  const updated = f.api.getData({ year: 2026 }).transactions.find(t => t.row === entry.row && t.type === entry.type);
  assert.equal(updated.amount, 125.5); assert.ok(!updated.issues.includes('Gmail import awaiting review'));
});
test('Unmatched merchants and foreign currency become issues without changing totals', () => {
  const f = gmailFixture();
  f.messages[0] = gmailAlert(fictionalCardAlert.replace('Sample appliance', 'Unknown shop'));
  f.messages.push(gmailAlert(fictionalCardAlert.replace('INR 125.50', 'USD 125.50'), { id: 'fictionalmail02' }));
  f.api.scanGmailImports({ workspaceRevision: 1 });
  const issues = f.api.gmailSnapshot_(f.book).issues;
  assert.equal(issues.length, 2); assert.match(issues[0].issue, /description/); assert.match(issues[1].issue, /currency/);
  assert.equal(f.api.getData({ year: 2026 }).transactions.length, 1);
});
test('Correcting a Gmail issue uses saved descriptions and permanent receipts', () => {
  const f = gmailFixture(); f.messages[0] = gmailAlert(fictionalCardAlert.replace('Sample appliance', 'Unknown shop'));
  f.api.scanGmailImports({ workspaceRevision: 1 });
  const input = { requestId: 'gmail_resolve_fictional', workspaceRevision: 1, gmailMessageId: 'fictionalmail01', type: 'expense', description: 'Sample appliance', amount: '125.5', date: '2026-11-18', category: 'Food', notes: '' };
  const result = f.api.addTransaction(input);
  assert.equal(f.api.addTransaction(input).row, result.row);
  assert.equal(f.api.gmailRecords_(f.book)[0].status, 'Imported');
  assert.throws(() => f.api.addTransaction({ ...input, requestId: 'gmail_new_resolve_fictional' }), /no longer/);
  assert.equal(f.api.getData({ year: 2026 }).transactions.filter(t => t.notes === 'Added automatically from Gmail.').length, 1);
});
test('Uncertain Gmail writes are never retried and cannot be added through the issue editor', () => {
  const f = gmailFixture(), append = f.api.appendTransaction_;
  f.api.appendTransaction_ = () => { throw new Error('fictional interrupted write'); };
  assert.throws(() => f.api.scanGmailImports({ workspaceRevision: 1 }), /interrupted/);
  assert.equal(f.api.gmailRecords_(f.book)[0].status, 'Started');
  f.api.appendTransaction_ = append;
  f.api.scanGmailImports({ workspaceRevision: 1 });
  assert.equal(f.api.getData({ year: 2026 }).transactions.length, 1);
  assert.throws(() => f.api.gmailResolution_(f.book, 'fictionalmail01'), /no longer/);
  assert.match(f.api.gmailSnapshot_(f.book).issues[0].issue, /may have started/);
});
test('Gmail skips other accounts and reviews existing matching manual transactions', () => {
  const f = gmailFixture();
  f.messages[0] = gmailAlert(fictionalCardAlert.replace('XX4321', 'XX9876'));
  f.api.scanGmailImports({ workspaceRevision: 1 }); assert.equal(f.api.gmailRecords_(f.book).length, 0);
  f.messages[0] = gmailAlert(fictionalCardAlert);
  f.api.addTransaction({ requestId: 'gmail_manual_fictional', workspaceRevision: 1, type: 'expense', description: 'Sample appliance', amount: '125.5', date: '2026-11-18', category: 'Food' });
  f.api.scanGmailImports({ workspaceRevision: 1 });
  assert.match(f.api.gmailSnapshot_(f.book).issues[0].issue, /already exists/);
});
test('Gmail consent, identity, source selection and workspace revision are enforced', () => {
  const f = gmailFixture();
  assert.throws(() => f.api.scanGmailImports({ workspaceRevision: 0 }), /Workspace settings changed/);
  f.api.Gmail.Users.getProfile = () => ({ emailAddress: 'someone@example.test' });
  assert.throws(() => f.api.scanGmailImports({ workspaceRevision: 1 }), /Google account/);
  const input = { requestId: 'gmail_settings_fictional', workspaceRevision: 1, version: 1, enabled: true, startDate: '2026-11-01', sources: [f.source] };
  assert.throws(() => f.api.saveGmailImports(input), /Google account/);
  f.api.Gmail.Users.getProfile = () => ({ emailAddress: 'owner@example.test' });
  assert.throws(() => f.api.saveGmailImports({ ...input, sources: [{ ...f.source, sender: 'test) OR in:anywhere' }] }), /valid alert sender/);
  assert.throws(() => f.api.saveGmailImports({ ...input, sources: [{ ...f.source, detail: 'Not saved' }] }), /valid alert sender/);
  assert.throws(() => f.api.saveGmailImports({ ...input, sources: [f.source, f.source] }), /one alert source/);
  f.api.saveGmailImports(input); assert.equal(f.triggers.length, 1); assert.equal(f.api.gmailSettings_().version, 2);
  f.api.saveGmailImports({ ...input, requestId: 'gmail_disable_fictional', version: 2, enabled: false });
  assert.equal(f.triggers.length, 0); assert.throws(() => f.api.scanGmailImports({ workspaceRevision: 1 }), /Enable Gmail/);
  assert.equal(f.getLockCount(), 0);
});
test('Gmail triggers ignore obsolete IDs and disabled configurations', () => {
  const f = gmailFixture();
  f.api.scheduledGmailImport({ triggerUid: 'obsolete' }); assert.equal(f.calls.length, 0);
  f.api.scheduledGmailImport({ triggerUid: 'fictional-trigger' }); assert.equal(f.calls.length, 1);
  const record = JSON.parse(f.properties['kashlo:workspace:v1']); record.gmailImports.enabled = false;
  f.properties['kashlo:workspace:v1'] = JSON.stringify(record);
  f.api.scheduledGmailImport({ triggerUid: 'fictional-trigger' }); assert.equal(f.calls.length, 1);
});
test('Gmail pagination uses a stable window and only advances after a successful page', () => {
  const f = gmailFixture(), list = f.api.Gmail.Users.Messages.list;
  f.api.Gmail.Users.Messages.list = (_, args) => { f.calls.push(args); return { messages: [{ id: f.messages[0].id }], nextPageToken: 'fictional-page' }; };
  f.api.scanGmailImports({ workspaceRevision: 1 });
  const state = f.api.gmailState_(); assert.equal(state.pageToken, 'fictional-page');
  f.api.Gmail.Users.Messages.list = (_, args) => { f.calls.push(args); throw new Error('fictional unavailable'); };
  assert.throws(() => f.api.scanGmailImports({ workspaceRevision: 1 }), /unavailable/);
  assert.equal(f.api.gmailState_().pageToken, state.pageToken);
  assert.equal(f.calls[0].q, f.calls[1].q); assert.equal(f.calls[1].pageToken, 'fictional-page');
  f.api.Gmail.Users.Messages.list = list;
  f.api.scanGmailImports({ workspaceRevision: 1 }); assert.equal(f.api.gmailState_().pageToken, '');
});
test('Gmail dismissing an issue never deletes email or creates a journal entry', () => {
  const f = gmailFixture(); f.messages[0] = gmailAlert('A format not understood');
  f.api.scanGmailImports({ workspaceRevision: 1 });
  f.api.dismissGmailIssue({ requestId: 'gmail_dismiss_fictional', workspaceRevision: 1, messageId: 'fictionalmail01' });
  f.api.scanGmailImports({ workspaceRevision: 1 });
  assert.equal(f.api.gmailSnapshot_(f.book).issueCount, 0); assert.equal(f.api.getData({ year: 2026 }).transactions.length, 1);
  assert.equal(f.api.gmailRecords_(f.book)[0].status, 'Ignored');
});

test('Gmail settings remain off and create no sheets or API calls for an ordinary workbook', () => {
  const f = fixture();
  const data = f.context.getData();
  assert.equal(data.gmailImports.enabled, false);
  assert.equal(data.gmailImports.issueCount, 0);
  assert.equal(f.book.getSheetByName('Gmail Imports'), null);
});
test('Gmail profile saves preserve sources for the same workbook and disable them when switching', () => {
  const f = gmailFixture();
  prepareProfileWorkbook(f);
  f.api.saveWorkspaceSettings(profileInput(f, { revision: 1 }));
  assert.equal(f.api.gmailSettings_().sources[0].last4, '4321');
  const next = 'another-fictional-workbook-000000000';
  f.books.set(next, f.book);
  f.api.saveWorkspaceSettings(profileInput(f, { revision: 2, workbook: next }));
  assert.equal(f.api.gmailSettings_().enabled, false);
});
test('Gmail removed payment accounts are reviewed rather than silently reused', () => {
  const f = gmailFixture();
  f.book.getSheetByName(f.config.paymentMethodsSheet).getRange(2, 3).setValue('No');
  f.api.scanGmailImports({ workspaceRevision: 1 });
  assert.match(f.api.gmailSnapshot_(f.book).issues[0].issue, /removed/);
  assert.equal(f.api.getData({ year: 2026 }).transactions.length, 1);
});
test('Gmail permanent receipt row numbers survive gaps and ignored malicious spreadsheet text stays literal', () => {
  const f = gmailFixture();
  const richTexts = [], newRichText = f.api.SpreadsheetApp.newRichTextValue;
  f.api.SpreadsheetApp.newRichTextValue = () => { const builder = newRichText(), set = builder.setText; builder.setText = value => { richTexts.push(value); return set.call(builder, value); }; return builder; };
  f.messages[0] = gmailAlert(fictionalCardAlert.replace('Sample appliance', '=IMPORTXML("https://example.test", "x")'));
  f.api.scanGmailImports({ workspaceRevision: 1 });
  const sheet = f.book.getSheetByName('Gmail Imports');
  sheet.getRange(3, 1, 1, 11).setValues([['', '', '', '', '', '', '', '', '', '', '']]);
  sheet.getRange(4, 1, 1, 11).setValues([['fictionalmail02', 'Issue', '', '', '', '', '', '', 'Check alert', '', '']]);
  const record = f.api.gmailRecords_(f.book).find(r => r.id === 'fictionalmail02');
  assert.equal(record.row, 4);
  f.api.dismissGmailIssue({ requestId: 'gmail_gap_dismiss_fictional', workspaceRevision: 1, messageId: 'fictionalmail02' });
  assert.equal(sheet.getRange(4, 2).getValues()[0][0], 'Ignored');
  assert.equal(sheet.getRange(2, 5).getValues()[0][0], '=IMPORTXML("https://example.test", "x")');
  assert.ok(richTexts.includes('=IMPORTXML("https://example.test", "x")'));
});

test('Gmail scans require the caller workspace revision and never overwrite an unrelated sheet', () => {
  const f = gmailFixture();
  assert.throws(() => f.api.scanGmailImports({}), /Refresh before scanning/);
  const sheet = f.book.insertSheet('Gmail Imports');
  sheet.getRange(1, 1).setValue('Unrelated user data');
  const before = JSON.stringify(sheet.cells);
  assert.throws(() => f.api.scanGmailImports({ workspaceRevision: 1 }), /unexpected layout/);
  assert.equal(JSON.stringify(sheet.cells), before);
});


test('Gmail authentication checks unfold legitimate headers without combining different results', () => {
  const f = gmailFixture(), email = gmailAlert(fictionalCardAlert);
  email.payload.headers[1].value = 'mx.google.com;\r\n  dkim=pass;\r\n  dmarc=pass header.from=example.test';
  assert.equal(f.api.gmailParse_(email).issue, '');
  email.payload.headers[1].value = 'mx.google.com; dmarc=fail header.from=example.test';
  email.payload.headers.push({ name: 'Authentication-Results', value: 'untrusted.test; dmarc=pass header.from=example.test' });
  assert.match(f.api.gmailParse_(email).issue, /authenticated/);
});


test('Missing Gmail scheduling consent fails before the retry receipt and can be corrected using the same request', () => {
  const f = gmailFixture(), api = f.api, key = 'permission_retry_fictional', before = f.properties['kashlo:workspace:v1'];
  const input = { requestId: key, workspaceRevision: 1, version: 1, enabled: true, startDate: '2026-11-01', sources: [f.source] };
  api.ScriptApp.getAuthorizationInfo = (mode, scopes) => {
    assert.equal(mode, 'FULL'); assert.ok(scopes.includes('https://www.googleapis.com/auth/script.scriptapp'));
    return { getAuthorizationStatus: () => 'REQUIRED', getAuthorizationUrl: () => 'https://script.google.com/oauth/fictional' };
  };
  assert.equal(api.getGmailAuthorization().required, true);
  assert.throws(() => api.saveGmailImports(input), /scheduled-task permissions/);
  assert.equal(f.properties['request:' + key], undefined);
  assert.equal(f.properties['kashlo:workspace:v1'], before);
  assert.equal(f.triggers.length, 0);
  api.ScriptApp.getAuthorizationInfo = () => ({ getAuthorizationStatus: () => 'NOT_REQUIRED' });
  api.saveGmailImports(input);
  assert.equal(f.triggers.length, 1);
  assert.equal(api.gmailSettings_().version, 2);
});
test('A scheduling API permission error also stays outside the write receipt', () => {
  const f = gmailFixture(); f.api.ScriptApp.getProjectTriggers = () => { throw new Error('Missing scheduling scope'); };
  const input = { requestId: 'permission_api_fictional', workspaceRevision: 1, version: 1, enabled: true, startDate: '2026-11-01', sources: [f.source] };
  assert.throws(() => f.api.saveGmailImports(input), /Nothing was saved/);
  assert.equal(f.properties['request:' + input.requestId], undefined);
  assert.equal(f.triggers.length, 0);
});
test('Saving disabled alert sources needs neither Gmail nor scheduling consent', () => {
  const f = gmailFixture(), record = JSON.parse(f.properties['kashlo:workspace:v1']); delete record.gmailImports;
  f.properties['kashlo:workspace:v1'] = JSON.stringify(record);
  delete f.api.ScriptApp; delete f.api.Gmail;
  f.api.saveGmailImports({ requestId: 'permission_disabled_fictional', workspaceRevision: 1, version: 0, enabled: false, startDate: '2026-11-01', sources: [{ ...f.source, id: undefined }] });
  assert.equal(f.api.gmailSettings_().enabled, false);
  assert.equal(f.api.gmailSettings_().sources.length, 1);
});
test('Disabling imports remains effective after scheduling permission was revoked', () => {
  const f = gmailFixture(); f.api.ScriptApp.getProjectTriggers = () => { throw new Error('Revoked'); };
  f.api.saveGmailImports({ requestId: 'permission_revoke_fictional', workspaceRevision: 1, version: 1, enabled: false, startDate: '2026-11-01', sources: [f.source] });
  assert.equal(f.api.gmailSettings_().enabled, false);
  f.api.scheduledGmailImport({ triggerUid: 'fictional-trigger' });
  assert.equal(f.calls.length, 0);
});


test('Gmail alert sources allow a blank account/app and import without guessing one', () => {
  const f = gmailFixture();
  const input = { requestId: 'optional_account_fictional', workspaceRevision: 1, version: 1, enabled: true, startDate: '2026-11-01', sources: [{ ...f.source, detail: '' }] };
  f.api.saveGmailImports(input);
  f.book.getSheetByName(f.config.paymentMethodsSheet).getRange(2, 3).setValue('No');
  f.api.scanGmailImports({ workspaceRevision: 1 });
  const imported = f.api.getData({ year: 2026 }).transactions.find(t => t.notes.includes('Added automatically from Gmail.'));
  assert.ok(imported); assert.equal(imported.paymentMethod, 'Card'); assert.equal(imported.paymentDetail, '');
  assert.equal(f.api.gmailSnapshot_(f.book).issueCount, 0);
});
test('Editing an alert source keeps its identity and receipts and affects only later imports', () => {
  const f = gmailFixture(), api = f.api;
  api.scanGmailImports({ workspaceRevision: 1 });
  const oldEntry = api.getData({ year: 2026 }).transactions.find(t => t.notes.includes('Added automatically from Gmail.'));
  api.saveGmailImports({ requestId: 'edit_account_fictional', workspaceRevision: 1, version: 1, enabled: true, startDate: '2026-11-01', sources: [{ ...f.source, detail: '' }] });
  assert.equal(api.gmailSettings_().sources[0].id, f.source.id);
  f.messages.push(gmailAlert(fictionalCardAlert.replace('INR 125.50', 'INR 126.50'), { id: 'fictionalmail02' }));
  api.scanGmailImports({ workspaceRevision: 1 });
  const entries = api.getData({ year: 2026 }).transactions.filter(t => t.notes.includes('Added automatically from Gmail.'));
  assert.equal(entries.length, 2);
  assert.equal(entries.find(t => t.row === oldEntry.row).paymentDetail, 'Sample card');
  assert.equal(entries.find(t => t.amount === 126.5).paymentDetail, '');
  assert.equal(api.gmailRecords_(f.book).length, 2);
});
test('Editing a sender or suffix preserves the source ID and rejects stale or repeated IDs', () => {
  const f = gmailFixture(), api = f.api, input = { requestId: 'edit_sender_fictional', workspaceRevision: 1, version: 1, enabled: false, startDate: '2026-11-01', sources: [{ ...f.source, sender: 'other@example.test', last4: '9876', detail: '' }] };
  api.saveGmailImports(input);
  assert.equal(api.gmailSettings_().sources[0].id, f.source.id);
  assert.equal(api.gmailSettings_().sources[0].last4, '9876');
  const before = f.properties['kashlo:workspace:v1'];
  assert.throws(() => api.saveGmailImports({ ...input, requestId: 'stale_source_fictional', version: 2, sources: [{ ...f.source, id: 'not-a-saved-source' }] }), /changed/);
  assert.throws(() => api.saveGmailImports({ ...input, requestId: 'duplicate_source_fictional', version: 2, sources: [input.sources[0], { ...input.sources[0], last4: '1234' }] }), /cannot appear twice/);
  assert.equal(f.properties['kashlo:workspace:v1'], before);
});
test('Optional accounts do not permit invalid methods, unknown account labels or duplicate source identities', () => {
  const f = gmailFixture(), input = { requestId: 'invalid_optional_fictional', workspaceRevision: 1, version: 1, enabled: false, startDate: '2026-11-01', sources: [] };
  for (const source of [{ ...f.source, method: 'Not saved', detail: '' }, { ...f.source, detail: 'Unknown app' }, { ...f.source, method: '__proto__', detail: '' }])
    assert.throws(() => f.api.saveGmailImports({ ...input, sources: [source] }), /Choose a payment method/);
  assert.throws(() => f.api.saveGmailImports({ ...input, sources: [f.source, { ...f.source, detail: '' }] }), /one alert source/);
});

test('Automation logs are read-only on first visit and validate pagination and revision', () => {
  const f = gmailFixture();
  assert.equal(f.api.getAutomationLogs({ page: 0, workspaceRevision: 1 }).total, 0);
  assert.equal(f.book.getSheetByName('Automation Logs'), null);
  assert.equal(f.calls.length, 0);
  for (const page of [-1, 0.5, '0', Number.MAX_SAFE_INTEGER]) assert.throws(() => f.api.getAutomationLogs({ page }), /valid log page/);
  assert.throws(() => f.api.getAutomationLogs({ workspaceRevision: 0 }), /Workspace settings changed/);
});
test('Automation logs distinguish added, issue-only and skipped emails without storing bodies', () => {
  const f = gmailFixture();
  f.messages.push(gmailAlert(fictionalCardAlert.replace('Sample appliance', 'Unknown shop'), { id: 'fictionalmail02' }));
  f.messages.push(gmailAlert(fictionalCardAlert.replace('XX4321', 'XX9876'), { id: 'fictionalmail03' }));
  f.api.scanGmailImports({ workspaceRevision: 1 });
  const run = f.api.getAutomationLogs().runs[0];
  assert.equal(run.status, 'Completed'); assert.equal(run.trigger, 'Manual');
  assert.equal(run.checked, 3); assert.equal(run.added, 1); assert.equal(run.issues, 1);
  assert.equal(run.skipped, 1); assert.equal(run.failures, 0); assert.equal(run.pendingReview, 2);
  assert.equal(run.emails.length, 3); assert.equal(run.emails[0].receivedAt, new Date(Number(f.messages[0].internalDate)).toISOString());
  assert.match(run.emails[1].reason, /description/);
  assert.ok(!JSON.stringify(run).includes('Available balance'));
  f.api.scanGmailImports({ workspaceRevision: 1 });
  const next = f.api.getAutomationLogs().runs[0];
  assert.equal(next.added, 0); assert.equal(next.issues, 0); assert.equal(next.skipped, 3); assert.equal(next.pendingReview, 2);
});
test('Automation logs persist Started before Gmail access and record retrieval failures safely', () => {
  const f = gmailFixture(), get = f.api.Gmail.Users.Messages.get;
  f.api.Gmail.Users.Messages.get = () => {
    assert.equal(f.api.getAutomationLogs().runs[0].status, 'Started');
    throw new Error('private token should never be logged');
  };
  assert.throws(() => f.api.scanGmailImports({ workspaceRevision: 1 }), /private token/);
  const run = f.api.getAutomationLogs().runs[0];
  assert.equal(run.status, 'Failed'); assert.equal(run.failures, 1); assert.equal(run.added, 0);
  assert.equal(run.emails[0].id, 'fictionalmail01'); assert.match(run.message, /retrieve/);
  assert.ok(!JSON.stringify(run).includes('private token'));
  f.api.Gmail.Users.Messages.get = get;
  f.api.scanGmailImports({ workspaceRevision: 1 });
  assert.equal(f.api.getAutomationLogs().runs[0].added, 1);
});
test('Automation logs retain partial success and uncertain receipts prevent replay', () => {
  const f = gmailFixture(), append = f.api.appendTransaction_;
  f.messages.push(gmailAlert(fictionalCardAlert.replace('125.50', '126.50'), { id: 'fictionalmail02' }));
  let calls = 0;
  f.api.appendTransaction_ = (...args) => { if (++calls === 2) throw new Error('interrupted write'); return append(...args); };
  assert.throws(() => f.api.scanGmailImports({ workspaceRevision: 1 }), /interrupted/);
  const run = f.api.getAutomationLogs().runs[0];
  assert.equal(run.status, 'Partial'); assert.equal(run.added, 1); assert.equal(run.failures, 1); assert.equal(run.pendingReview, 2);
  assert.match(run.emails[1].status, /Uncertain/);
  f.api.appendTransaction_ = append;
  f.api.scanGmailImports({ workspaceRevision: 1 });
  assert.equal(f.api.getAutomationLogs().runs[0].added, 0);
  assert.equal(f.api.gmailRecords_(f.book).length, 2);
});
test('Automation logs retain 60 days including more than 100 runs and preserve receipts', () => {
  const f = gmailFixture(); f.api.scanGmailImports({ workspaceRevision: 1 });
  const receipt = JSON.stringify(f.api.gmailRecords_(f.book));
  const sheet = f.book.getSheetByName('Automation Logs');
  sheet.getRange(2, 3).setValue(new Date(Date.now() - 61 * 86400000).toISOString());
  const retained = f.api.startGmailLog_(f.book, 'Manual');
  assert.equal(sheet.getRange(2, 1).getValues()[0][0], retained.id);
  assert.equal(sheet.getLastRow(), 2); // Expired summary and email detail are removed together.
  for (let i = 0; i < 104; i++) f.api.startGmailLog_(f.book, 'Manual');
  const result = f.api.getAutomationLogs();
  assert.equal(result.total, 105); assert.equal(result.runs.length, 20); assert.equal(result.hasMore, true);
  assert.equal(result.runs[0].status, 'Started'); assert.equal(result.runs[0].pendingReview, null);
  assert.equal(f.api.getAutomationLogs({ page: 5 }).runs.length, 5);
  assert.equal(f.api.getAutomationLogs({ page: 5 }).hasMore, false);
  assert.equal(f.api.getAutomationLogs({ page: 99 }).page, 5);
  assert.equal(JSON.stringify(f.api.gmailRecords_(f.book)), receipt);
});
test('Automation log reads hide expired runs without modifying storage', () => {
  const f = gmailFixture(), old = f.api.startGmailLog_(f.book, 'Scheduled');
  old.sheet.getRange(old.row, 3).setValue(new Date(Date.now() - 61 * 86400000).toISOString());
  assert.equal(f.api.getAutomationLogs().total, 0);
  assert.equal(old.sheet.getLastRow(), 2);
  old.sheet.getRange(old.row, 3).setValue(new Date(Date.now() - 59 * 86400000).toISOString());
  assert.equal(f.api.getAutomationLogs().total, 1);
  assert.ok(f.api.getAutomationLogs().lastScheduledAt);
});
test('Scheduled empty scans are logged and obsolete triggers are not', () => {
  const f = gmailFixture(); f.messages.length = 0;
  f.api.scheduledGmailImport({ triggerUid: 'obsolete' }); assert.equal(f.api.getAutomationLogs().total, 0);
  f.api.scheduledGmailImport({ triggerUid: 'fictional-trigger' });
  const logs = f.api.getAutomationLogs();
  assert.equal(logs.runs[0].trigger, 'Scheduled'); assert.equal(logs.runs[0].checked, 0);
  assert.equal(logs.runs[0].status, 'Completed'); assert.ok(logs.lastScheduledAt);
});
test('Log completion failure cannot mask successful imports or replay them', () => {
  const f = gmailFixture();
  f.api.finishGmailLog_ = () => { throw new Error('log unavailable'); };
  assert.equal(f.api.scanGmailImports({ workspaceRevision: 1 }).ok, true);
  assert.equal(f.api.getAutomationLogs().runs[0].status, 'Started');
  assert.match(f.api.gmailState_().error, /log could not be completed/);
  f.api.scanGmailImports({ workspaceRevision: 1 });
  assert.equal(f.api.gmailRecords_(f.book).length, 1);
});
test('An unrelated Automation Logs sheet is preserved and stops scans before imports', () => {
  const f = gmailFixture(), sheet = f.book.insertSheet('Automation Logs');
  sheet.getRange(1, 1).setValue('Unrelated owner data');
  assert.throws(() => f.api.scanGmailImports({ workspaceRevision: 1 }), /unexpected layout/);
  assert.equal(sheet.getRange(1, 1).getValues()[0][0], 'Unrelated owner data'); assert.equal(f.calls.length, 0);
});

test('Automation log reads enforce the deployment owner', () => {
  const f = gmailFixture();
  f.api.Session.getActiveUser = () => ({ getEmail: () => 'another@example.test' });
  assert.throws(() => f.api.getAutomationLogs(), /Access denied|owner|authorized/i);
});
test('Automation logs store fixed permission errors and count accepted imports correctly', () => {
  const f = gmailFixture(), profile = f.api.Gmail.Users.getProfile;
  f.api.Gmail.Users.getProfile = () => { throw new Error('Permission denied: sensitive credential'); };
  assert.throws(() => f.api.scanGmailImports({ workspaceRevision: 1 }), /Permission denied/);
  let run = f.api.getAutomationLogs().runs[0];
  assert.match(run.message, /Google access/); assert.equal(run.pendingReview, null);
  assert.ok(!JSON.stringify(run).includes('sensitive credential'));
  f.api.Gmail.Users.getProfile = profile;
  f.api.scanGmailImports({ workspaceRevision: 1 });
  const entry = f.api.getData({ year: 2026 }).transactions.find(t => t.issues.includes('Gmail import awaiting review'));
  f.api.setReview({ ...entry, workspaceRevision: 1, requestId: 'log_accept_fictional', decision: 'Okay', acceptAutomatic: true });
  f.api.scanGmailImports({ workspaceRevision: 1 });
  run = f.api.getAutomationLogs().runs[0]; assert.equal(run.pendingReview, 0);
});

test('Optional payment account details persist leading zeroes and credit billing day in the existing sheet', () => {
  const f = gmailFixture(), before = f.api.getData({ year: 2026 }).transactions;
  const result = f.api.managePaymentOption({ workspaceRevision: 1, requestId: 'account_details_add', action: 'add', method: 'Card', name: 'Sample second card',
    accountDetails: { kind: 'card', cardType: 'credit', last4: '0012', billingDay: '23' } });
  assert.equal(result.accountDetails.last4, '0012'); assert.equal(result.accountDetails.billingDay, '23');
  const snapshot = f.api.getData({ year: 2026 });
  assert.equal(snapshot.paymentAccountDetails.find(record => record.name === 'Sample second card').cardType, 'credit');
  assert.equal(JSON.stringify(snapshot.transactions), JSON.stringify(before));
  const sheet = f.book.getSheetByName(f.config.paymentMethodsSheet);
  assert.deepEqual(Array.from(sheet.getRange(1, 4, 1, 4).getValues()[0]), ['Account kind', 'Card type', 'Last four digits', 'Billing day']);
  assert.equal(sheet.getRange(3, 6).getValues()[0][0], '0012');
});
test('Card details can be edited, cleared, and survive method/account renames without changing Gmail sources', () => {
  const f = gmailFixture(), sources = JSON.stringify(f.api.gmailSettings_());
  const edit = { workspaceRevision: 1, requestId: 'account_details_edit', action: 'edit', kind: 'paymentName', method: 'Card', name: 'Sample card', newName: 'Sample card',
    previousAccountDetails: {}, accountDetails: { kind: 'card', cardType: 'credit', last4: '0123', billingDay: '31' } };
  f.api.manageChoice(edit);
  assert.equal(JSON.stringify(f.api.gmailSettings_()), sources);
  assert.throws(() => f.api.manageChoice({ ...edit, requestId: 'account_details_stale' }), /details changed/);
  f.api.manageChoice({ ...edit, requestId: 'account_details_debit', previousAccountDetails: edit.accountDetails,
    accountDetails: { kind: 'card', cardType: 'debit', last4: '0123', billingDay: '' } });
  f.api.manageChoice({ workspaceRevision: 1, requestId: 'account_details_rename', action: 'edit', kind: 'paymentType', name: 'Card', newName: 'Payment cards' });
  f.api.manageChoice({ workspaceRevision: 1, requestId: 'account_details_rename_name', action: 'edit', kind: 'paymentName', method: 'Payment cards', name: 'Sample card', newName: 'Sample renamed card' });
  let saved = f.api.getData({ year: 2026 }).paymentAccountDetails.find(record => record.name === 'Sample renamed card');
  assert.equal(saved.kind, 'card'); assert.equal(saved.cardType, 'debit'); assert.equal(saved.last4, '0123'); assert.equal(saved.billingDay, '');
  f.api.manageChoice({ workspaceRevision: 1, requestId: 'account_details_clear', action: 'edit', kind: 'paymentName', method: saved.method, name: saved.name, newName: saved.name,
    previousAccountDetails: saved, accountDetails: { kind: '', cardType: '', last4: '', billingDay: '' } });
  saved = f.api.getData({ year: 2026 }).paymentAccountDetails.find(record => record.name === saved.name);
  assert.equal(saved.kind, ''); assert.equal(saved.last4, '');
});
test('Invalid optional account details reject before retry markers and corrected retries save', () => {
  const f = gmailFixture(), input = { workspaceRevision: 1, requestId: 'account_details_corrected', action: 'add', method: 'Bank transfer', name: 'Sample savings',
    accountDetails: { kind: 'bank', last4: '12345678' } };
  assert.throws(() => f.api.managePaymentOption(input), /last four/);
  f.api.managePaymentOption({ ...input, accountDetails: { kind: 'bank', last4: '0001' } });
  assert.equal(f.api.getData({ year: 2026 }).paymentAccountDetails.find(record => record.name === input.name).last4, '0001');
  for (const details of [null, [], { kind: 'wrong' }, { kind: 'bank', cardType: 'credit' }, { kind: 'card', last4: '=1+2' },
    { kind: 'card', cardType: 'credit', billingDay: '32' }, { kind: 'card', cardType: 'credit', billingDay: '0' },
    { kind: 'card', cardType: 'debit', billingDay: '23' }, { kind: 'card', cardType: 'credit', billingDay: '1.5' }])
    assert.throws(() => f.api.managePaymentOption({ ...input, requestId: 'account_invalid_' + Math.random().toString(36).slice(2), name: 'Sample new account', accountDetails: details }), /valid|four|billing/);
});
test('Legacy account saves remain valid, do not erase details, and removal deletes metadata too', () => {
  const f = gmailFixture();
  f.api.managePaymentOption({ workspaceRevision: 1, requestId: 'account_legacy_add', action: 'add', method: 'UPI', name: 'Sample app' });
  f.api.manageChoice({ workspaceRevision: 1, requestId: 'account_legacy_edit', action: 'edit', kind: 'paymentName', method: 'Card', name: 'Sample card', newName: 'Sample card', accountDetails: { kind: 'card', last4: '0002' } });
  f.api.managePaymentOption({ workspaceRevision: 1, requestId: 'account_legacy_readd', action: 'add', method: 'Card', name: 'Sample card' });
  assert.equal(f.api.getData({ year: 2026 }).paymentAccountDetails.find(record => record.name === 'Sample card').last4, '0002');
  f.api.manageChoice({ workspaceRevision: 1, requestId: 'account_legacy_remove', action: 'remove', kind: 'paymentName', method: 'Card', name: 'Sample card', confirmed: true });
  assert.ok(!f.api.getData({ year: 2026 }).paymentAccountDetails.some(record => record.name === 'Sample card'));
});
test('Optional metadata refuses to overwrite unrelated payment sheet columns', () => {
  for (const header of ['Private custom field', '']) {
    const f = gmailFixture(), sheet = f.book.getSheetByName(f.config.paymentMethodsSheet);
    sheet.getRange(1, 4).setValue(header); sheet.getRange(2, 4).setValue('Sample unrelated data');
    assert.throws(() => f.api.manageChoice({ workspaceRevision: 1, requestId: 'account_collision_test', action: 'edit', kind: 'paymentName', method: 'Card', name: 'Sample card', newName: 'Sample card', accountDetails: { kind: 'card' } }), /other data/);
    assert.equal(sheet.getRange(2, 4).getValues()[0][0], 'Sample unrelated data');
    assert.ok(f.api.getData({ year: 2026 }).paymentOptions.Card.includes('Sample card'));
  }
});

test('Gmail normalizes unpadded, padded and folded base64url bodies with a strict decoder', () => {
  const f = gmailFixture();
  for (const text of ['a', 'ab', 'abc', '\uffff', 'Sample alert body']) {
    const encoded = Buffer.from(text).toString('base64url');
    assert.equal(f.api.gmailDecodeBody_(encoded), text);
    assert.equal(f.api.gmailDecodeBody_(encoded + '='.repeat((4 - encoded.length % 4) % 4)), text);
    assert.equal(f.api.gmailDecodeBody_(encoded.slice(0, 1) + '\r\n ' + encoded.slice(1)), text);
  }
  const email = gmailAlert(fictionalCardAlert);
  assert.equal(f.api.gmailParse_(email).amount, 125.5);
});
test('Gmail accepts Advanced Service byte bodies without decoding them twice', () => {
  const f = gmailFixture();
  f.api.Utilities.base64DecodeWebSafe = () => { throw new Error('Byte bodies must not be decoded again'); };
  for (const text of ['Sample alert', 'Amount \u20b9125.50', fictionalCardAlert]) {
    const bytes = Array.from(Buffer.from(text));
    assert.equal(f.api.gmailDecodeBody_(bytes), text);
    assert.equal(f.api.gmailDecodeBody_(bytes.map(byte => byte > 127 ? byte - 256 : byte)), text);
  }
  const email = gmailAlert(fictionalCardAlert);
  email.payload.body.data = Array.from(Buffer.from(fictionalCardAlert));
  assert.equal(f.api.gmailParse_(email).amount, 125.5);
  for (const bytes of [[256], [-129], [1.5], ['65'], [null]])
    assert.throws(() => f.api.gmailDecodeBody_(bytes), /could not be decoded/);
});
test('Unreadable Gmail bodies become Review issues while later alerts import once', () => {
  const f = gmailFixture(), bad = gmailAlert(''); bad.payload.body.data = '%%%malformed%%%';
  f.messages[0] = bad;
  f.messages.push(gmailAlert(fictionalCardAlert, { id: 'fictionalmail02' }));
  assert.equal(f.api.scanGmailImports({ workspaceRevision: 1 }).ok, true);
  const records = f.api.gmailRecords_(f.book);
  assert.equal(records[0].status, 'Issue'); assert.match(records[0].issue, /could not be decoded/);
  assert.equal(records[0].amount, ''); assert.equal(records[0].description, '');
  assert.equal(records[1].status, 'Imported');
  const run = f.api.getAutomationLogs().runs[0];
  assert.equal(run.status, 'Completed'); assert.equal(run.issues, 1); assert.equal(run.added, 1); assert.equal(run.failures, 0);
  assert.match(run.emails[0].reason, /decoded/);
  f.api.scanGmailImports({ workspaceRevision: 1 });
  assert.equal(f.api.gmailRecords_(f.book).length, 2);
  assert.equal(f.api.getData({ year: 2026 }).transactions.filter(t => t.notes.includes('Added automatically from Gmail.')).length, 1);
});
test('Gmail refuses invalid encoding instead of extracting partial or alternate amounts', () => {
  const f = gmailFixture();
  for (const data of ['a', 'YQ=', 'YQ===', 'ab=c', 'YWJj$garbage', { unexpected: 'value' }]) {
    const email = gmailAlert(fictionalCardAlert); email.payload.body.data = data;
    const result = f.api.gmailParse_(email);
    assert.match(result.issue, /could not be decoded/); assert.equal(result.amount, undefined);
  }
  const email = gmailAlert(''); email.payload.mimeType = 'multipart/alternative'; delete email.payload.body;
  email.payload.parts = [{ mimeType: 'text/plain', body: { data: 'YQ=' } }, { ...gmailAlert(fictionalCardAlert).payload, mimeType: 'text/html' }];
  assert.match(f.api.gmailParse_(email).issue, /could not be decoded/);
});
test('Decoder exceptions become readable issues but service failures remain retryable', () => {
  const f = gmailFixture(), decode = f.api.Utilities.base64DecodeWebSafe;
  f.api.Utilities.base64DecodeWebSafe = () => { throw new Error('Could not decode string.'); };
  assert.match(f.api.gmailParse_(f.messages[0]).issue, /could not be decoded/);
  f.api.Utilities.base64DecodeWebSafe = () => { throw new Error('Service invoked too many times: base64DecodeWebSafe'); };
  assert.throws(() => f.api.scanGmailImports({ workspaceRevision: 1 }), /Service invoked/);
  assert.equal(f.api.gmailRecords_(f.book).length, 0);
  assert.equal(f.api.getAutomationLogs().runs[0].status, 'Failed');
  f.api.Utilities.base64DecodeWebSafe = decode;
  f.api.scanGmailImports({ workspaceRevision: 1 });
  assert.equal(f.api.gmailRecords_(f.book)[0].status, 'Imported');
});
test('Gmail authenticates the sender before decoding and retains unreadable-body reasons for ambiguous sources', () => {
  const f = gmailFixture(), email = gmailAlert(fictionalCardAlert);
  email.payload.headers[1].value = 'mx.google.com; dmarc=fail';
  f.api.Utilities.base64DecodeWebSafe = () => { throw new Error('Decoder should not be called'); };
  assert.match(f.api.gmailParse_(email).issue, /authenticated/);
  const record = JSON.parse(f.properties['kashlo:workspace:v1']);
  record.gmailImports.sources.push({ ...f.source, id: 'fictional-other-source', last4: '5678' });
  f.properties['kashlo:workspace:v1'] = JSON.stringify(record);
  f.messages[0].payload.body.data = 'bad#encoding';
  f.api.scanGmailImports({ workspaceRevision: 1 });
  assert.match(f.api.gmailRecords_(f.book)[0].issue, /could not be decoded/);
  assert.equal(f.api.gmailRecords_(f.book)[0].source, '');
});

test('Retry re-reads one Issue receipt in place and never replays imported or ignored alerts', () => {
  const f = gmailFixture();
  f.messages[0].payload.body.data = '%%%invalid%%%';
  f.api.scanGmailImports({ workspaceRevision: 1 });
  const before = JSON.stringify(f.api.gmailState_()), calls = f.calls.length;
  assert.equal(f.api.gmailRecords_(f.book)[0].status, 'Issue');
  f.messages[0] = gmailAlert(fictionalCardAlert);
  f.api.scanGmailImports({ workspaceRevision: 1, messageId: 'fictionalmail01' });
  assert.equal(f.calls.length, calls); // A retry fetches one message, never searches the mailbox.
  assert.equal(JSON.stringify(f.api.gmailState_()), before);
  assert.equal(f.api.gmailRecords_(f.book).length, 1);
  assert.equal(f.api.gmailRecords_(f.book)[0].status, 'Imported');
  const count = f.api.getData({ year: 2026 }).transactions.length;
  assert.throws(() => f.api.scanGmailImports({ workspaceRevision: 1, messageId: 'fictionalmail01' }), /Only failed alerts/);
  assert.equal(f.api.getData({ year: 2026 }).transactions.length, count);
  for (const status of ['Started', 'Ignored']) {
    f.book.getSheetByName('Gmail Imports').getRange(2, 2).setValue(status);
    assert.throws(() => f.api.scanGmailImports({ workspaceRevision: 1, messageId: 'fictionalmail01' }), /Only failed alerts/);
  }
  // Even an inconsistent Issue receipt cannot bypass an existing journal marker.
  f.book.getSheetByName('Gmail Imports').getRange(2, 2).setValue('Issue');
  assert.throws(() => f.api.scanGmailImports({ workspaceRevision: 1, messageId: 'fictionalmail01' }), /already has a journal entry/);
  assert.equal(f.api.getData({ year: 2026 }).transactions.length, count);
});
test('Retry refreshes unresolved details without creating a second receipt or transaction', () => {
  const f = gmailFixture();
  f.messages[0] = gmailAlert(fictionalCardAlert.replace('Sample appliance', 'Unmapped merchant'));
  f.api.scanGmailImports({ workspaceRevision: 1 });
  f.api.scanGmailImports({ workspaceRevision: 1, messageId: 'fictionalmail01' });
  const records = f.api.gmailRecords_(f.book);
  assert.equal(records.length, 1); assert.equal(records[0].status, 'Issue');
  assert.equal(records[0].merchant, 'Unmapped merchant'); assert.equal(records[0].amount, 125.5);
  assert.match(records[0].issue, /Choose a saved description/);
  assert.equal(f.api.gmailSnapshot_(f.book).issueCount, 1);
  assert.equal(f.api.getData({ year: 2026 }).transactions.length, 1);
});
test('Manual scan dates are inclusive in the workbook zone and do not move the daily checkpoint', () => {
  const f = gmailFixture();
  const state = { version: 1, since: Date.UTC(2026, 11, 1), until: Date.UTC(2026, 11, 2), windowSince: Date.UTC(2026, 10, 29), pageToken: 'daily-page' };
  f.api.gmailSaveState_(state);
  f.messages.splice(0, 1, ...[
    ['before', Date.UTC(2026, 10, 17, 18, 29, 59)],
    ['start', Date.UTC(2026, 10, 17, 18, 30)],
    ['end', Date.UTC(2026, 10, 18, 18, 29, 59)],
    ['after', Date.UTC(2026, 10, 18, 18, 30)]
  ].map(([id, time]) => gmailAlert(fictionalCardAlert.replace('Sample appliance', 'Unmapped merchant'), { id, internalDate: String(time) })));
  f.api.scanGmailImports({ workspaceRevision: 1, startDate: '2026-11-18', endDate: '2026-11-18' });
  assert.deepEqual(Array.from(f.api.gmailRecords_(f.book), r => r.id), ['start', 'end']);
  assert.equal(f.calls[0].pageToken, undefined);
  assert.equal(f.api.gmailState_().pageToken, 'daily-page');
  assert.equal(f.api.gmailState_().since, state.since);
  assert.equal(f.api.gmailState_().until, state.until);
  assert.equal(f.api.gmailState_().manual.startDate, '2026-11-18');
  assert.equal(f.api.gmailState_().manual.until, null);
});
test('Manual scans resume their own pages, survive failures and skip permanent receipts', () => {
  const f = gmailFixture(); let pages = 0;
  f.api.Gmail.Users.Messages.list = (_, args) => {
    f.calls.push(args); pages++;
    if (pages === 1) return { messages: [{ id: f.messages[0].id }], nextPageToken: 'manual-page' };
    if (pages === 2) throw new Error('Temporary service unavailable');
    return { messages: [{ id: f.messages[0].id }] };
  };
  const input = { workspaceRevision: 1, startDate: '2026-11-01', endDate: '2026-11-30' };
  f.api.scanGmailImports(input);
  const state = JSON.stringify(f.api.gmailState_());
  assert.equal(f.api.gmailState_().manual.pageToken, 'manual-page');
  assert.equal(f.api.gmailSnapshot_(f.book).manualScan.more, true);
  assert.equal(f.api.gmailSnapshot_(f.book).manualScan.pageToken, undefined);
  assert.throws(() => f.api.scanGmailImports(input), /unavailable/);
  assert.equal(JSON.stringify(f.api.gmailState_()), state);
  f.api.scanGmailImports(input);
  assert.equal(f.calls[1].pageToken, 'manual-page');
  assert.equal(f.calls[2].pageToken, 'manual-page');
  assert.equal(f.calls[0].q, f.calls[2].q);
  assert.equal(f.api.gmailRecords_(f.book).length, 1);
  assert.equal(f.api.gmailState_().manual.until, null);
});
test('Gmail rejects invalid ranges and conflicting retry inputs before accessing Gmail', () => {
  const f = gmailFixture();
  for (const extra of [{ startDate: '2026-02-30', endDate: '2026-03-01' },
    { startDate: '2026-11-20', endDate: '2026-11-01' }, { startDate: '2026-11-01' },
    { startDate: '2026-11-01', endDate: '2026-11-02', messageId: 'fictionalmail01' }, { messageId: {} }])
    assert.throws(() => f.api.scanGmailImports({ workspaceRevision: 1, ...extra }));
  assert.equal(f.calls.length, 0); assert.equal(f.book.getSheetByName('Gmail Imports'), null);
});
test('Manual backfills can precede the daily start date and daily scans retain manual progress', () => {
  const f = gmailFixture(), workspace = JSON.parse(f.properties['kashlo:workspace:v1']);
  workspace.gmailImports.startDate = '2026-12-01';
  f.properties['kashlo:workspace:v1'] = JSON.stringify(workspace);
  f.api.Gmail.Users.Messages.list = (_, args) => {
    f.calls.push(args);
    return { messages: [{ id: f.messages[0].id }], nextPageToken: 'range-next' };
  };
  f.api.scanGmailImports({ workspaceRevision: 1, startDate: '2026-11-01', endDate: '2026-11-30' });
  assert.equal(f.api.gmailRecords_(f.book)[0].status, 'Imported');
  const manual = JSON.stringify(f.api.gmailState_().manual);
  f.api.scanGmailImports({ workspaceRevision: 1 });
  assert.equal(f.calls[1].pageToken, undefined);
  assert.equal(JSON.stringify(f.api.gmailState_().manual), manual);
});
test('Failed retry preserves the Issue receipt and stale-workspace retries do not access Gmail', () => {
  const f = gmailFixture(); f.messages[0].payload.body.data = '%%%invalid%%%';
  f.api.scanGmailImports({ workspaceRevision: 1 });
  const before = JSON.stringify(f.api.gmailRecords_(f.book));
  let gets = 0;
  f.api.Gmail.Users.Messages.get = () => { gets++; throw new Error('Temporary service unavailable'); };
  assert.throws(() => f.api.scanGmailImports({ workspaceRevision: 99, messageId: 'fictionalmail01' }), /Workspace settings changed/);
  assert.equal(gets, 0);
  assert.throws(() => f.api.scanGmailImports({ workspaceRevision: 1, messageId: 'fictionalmail01' }), /unavailable/);
  assert.equal(JSON.stringify(f.api.gmailRecords_(f.book)), before);
});

test('Gmail Review normalizes spreadsheet dates, serials and ISO text for correction fields', () => {
  const f = gmailFixture();
  f.messages[0] = gmailAlert(fictionalCardAlert.replace('Sample appliance', 'Unmapped merchant'));
  f.api.scanGmailImports({ workspaceRevision: 1 });
  const sheet = f.book.getSheetByName('Gmail Imports');
  for (const date of ['2026-11-18', f.api.dateSerial_('2026-11-18'), new Date('2026-11-17T18:30:00.000Z')]) {
    sheet.getRange(2, 3).setValue(date);
    sheet.getRange(2, 6).setValue(date);
    const record = f.api.gmailSnapshot_(f.book).issues[0];
    assert.equal(record.date, '2026-11-18');
    assert.equal(record.received, '2026-11-18');
    assert.equal(record.amount, 125.5);
  }
  for (const date of ['', 'not a date', '2026-02-30', 0, new Date(NaN)]) {
    sheet.getRange(2, 6).setValue(date);
    assert.equal(f.api.gmailSnapshot_(f.book).issues[0].date, '');
  }
});

test('Manually completing a Gmail issue accepts it once while preserving permanent import protection', () => {
  const f = gmailFixture();
  f.messages[0] = gmailAlert(fictionalCardAlert.replace('Sample appliance', 'Unmapped merchant'));
  f.api.scanGmailImports({ workspaceRevision: 1 });
  const input = { requestId: 'gmail_manual_accept', workspaceRevision: 1, gmailMessageId: 'fictionalmail01',
    type: 'expense', description: 'Sample appliance', category: 'Food', amount: 125.5, date: '2026-11-18', notes: '' };
  const result = f.api.addTransaction(input);
  f.api.addTransaction(input);
  let entry = f.api.getData({ year: 2026 }).transactions.find(t => t.type === result.type && t.row === result.row);
  assert.equal(entry.decision, 'Okay');
  assert.ok(!entry.issues.includes('Gmail import awaiting review'));
  assert.ok(entry.reviewNote.startsWith('Gmail import:'));
  assert.equal(f.api.gmailSnapshot_(f.book).issueCount, 0);
  f.api.scanGmailImports({ workspaceRevision: 1 });
  assert.equal(f.api.gmailRecords_(f.book).length, 1);
  assert.equal(f.api.getData({ year: 2026 }).transactions.filter(t => t.reviewNote.startsWith('Gmail import:')).length, 1);
});
test('Editing Gmail and scheduled entries completes their review, including cross-journal moves', () => {
  for (const marker of ['Gmail import: fictionalmail01', 'Automatic entry: Sample schedule']) {
    for (const move of [false, true]) {
      const f = gmailFixture(), c = f.config.layout.journal;
      f.api.scanGmailImports({ workspaceRevision: 1 });
      let entry = f.api.getData({ year: 2026 }).transactions.find(t => t.reviewNote.startsWith('Gmail import:'));
      assert.ok(entry.issues.includes('Gmail import awaiting review')); // Untouched imports still require review.
      f.sheets[f.resolve(f.config.sheets.expense)].getRange(entry.row, c.reviewNote).setValue(marker);
      entry = f.api.getData({ year: 2026 }).transactions.find(t => t.row === entry.row && t.type === 'expense');
      const result = f.api.updateTransaction({ ...entry, sourceType: 'expense', type: move ? 'investment' : 'expense',
        description: move ? 'Sample fund' : entry.description, category: move ? 'Investments' : entry.category,
        notes: 'Manually checked', requestId: 'manual_automatic_edit', workspaceRevision: 1 });
      const updated = f.api.getData({ year: 2026 }).transactions.find(t => t.type === result.type && t.row === result.row);
      assert.equal(updated.decision, 'Okay');
      assert.equal(updated.reviewNote, marker);
      assert.ok(!updated.issues.some(issue => /awaiting review/.test(issue)));
    }
  }
});
test('Bulk edits accept automatic entries only and keep remaining missing fields in Review', () => {
  const f = gmailFixture(), c = f.config.layout.journal;
  f.api.scanGmailImports({ workspaceRevision: 1 });
  let entries = f.api.getData({ year: 2026 }).transactions;
  f.api.updateTransactions({ entries: entries.map(({ type, row, fingerprint }) => ({ type, row, fingerprint })),
    changes: { notes: 'Checked manually' }, confirmed: true, requestId: 'bulk_automatic_accept', workspaceRevision: 1 });
  entries = f.api.getData({ year: 2026 }).transactions;
  const imported = entries.find(t => t.reviewNote.startsWith('Gmail import:'));
  assert.equal(imported.decision, 'Okay');
  assert.equal(entries.find(t => !t.reviewNote.startsWith('Gmail import:')).decision, 'Pending');
  assert.ok(!imported.issues.includes('Gmail import awaiting review'));
  const sheet = f.sheets[f.resolve(f.config.sheets.expense)];
  sheet.getRange(imported.row, c.category).setValue('');
  sheet.getRange(imported.row, c.reviewNote).setValue('Automatic entry: Sample schedule');
  const current = f.api.getData({ year: 2026 }).transactions.find(t => t.row === imported.row && t.type === 'expense');
  f.api.updateTransactions({ entries: [{ type: current.type, row: current.row, fingerprint: current.fingerprint }],
    changes: { notes: 'Checked but category still missing' }, confirmed: true, requestId: 'bulk_missing_stays', workspaceRevision: 1 });
  const missing = f.api.getData({ year: 2026 }).transactions.find(t => t.row === current.row && t.type === 'expense');
  assert.ok(missing.issues.includes('Missing category'));
  assert.ok(!missing.issues.includes('Automatic entry awaiting review'));
});

function gmailScheduleFixture() {
  const f = gmailFixture();
  f.api.automaticToday_ = () => '2026-11-18';
  f.api.saveAutomaticEntry({ action: 'save', type: 'expense', description: 'Sample appliance', category: 'Food',
    amount: 125.5, firstDate: '2026-11-18', paymentMethod: 'Card', paymentDetail: 'Sample card', notes: 'Sample schedule note',
    repeatEvery: 1, repeatUnit: 'months', workspaceRevision: 1, requestId: 'sample_combined_schedule' });
  return f;
}
test('Gmail and a schedule create one transaction in either arrival order and keep one Review item', () => {
  for (const scheduleFirst of [false, true]) {
    const f = gmailScheduleFixture();
    if (scheduleFirst) f.api.getData({ year: 2026 });
    f.api.scanGmailImports({ workspaceRevision: 1 });
    let data = f.api.getData({ year: 2026 });
    const entries = data.transactions.filter(t => t.description === 'Sample appliance');
    assert.equal(entries.length, 1);
    const entry = entries[0];
    assert.equal(entry.amount, 125.5); assert.equal(entry.category, 'Food');
    assert.ok(entry.notes.includes('Sample schedule note')); assert.ok(entry.notes.includes('Added automatically from Gmail.'));
    assert.ok(entry.reviewNote.includes('Found in Gmail and automatic schedule'));
    assert.equal(entry.issues.filter(issue => /awaiting review/.test(issue)).length, 1);
    assert.equal(data.gmailImports.issueCount, 0);
    assert.equal(f.api.gmailRecords_(f.book)[0].status, 'Imported');
    const receipts = f.book.getSheetByName(f.config.automaticRunsSheet).getRange(2, 1, 1, 4).getValues()[0];
    assert.equal(receipts[1], 'Added'); assert.equal(receipts[3], 'fictionalmail01');
    f.api.scanGmailImports({ workspaceRevision: 1 });
    data = f.api.getData({ year: 2026 });
    assert.equal(data.transactions.filter(t => t.description === 'Sample appliance').length, 1);
    f.api.setReview({ ...entry, decision: 'Okay', acceptAutomatic: true, note: entry.reviewNote,
      workspaceRevision: 1, requestId: 'accept_combined_entry' });
    assert.equal(f.api.getData({ year: 2026 }).transactions.find(t => t.description === 'Sample appliance').issues.length, 0);
    const fresh = f.api.getData({ year: 2026 }).transactions.find(t => t.description === 'Sample appliance');
    f.api.deleteTransaction({ ...fresh, confirmed: true, workspaceRevision: 1, requestId: 'delete_combined_entry' });
    f.api.scanGmailImports({ workspaceRevision: 1 });
    assert.equal(f.api.getData({ year: 2026 }).transactions.filter(t => t.description === 'Sample appliance').length, 0);
  }
});
test('A second Gmail message cannot attach itself to an already linked scheduled occurrence', () => {
  const f = gmailScheduleFixture();
  f.messages.push(gmailAlert(fictionalCardAlert, { id: 'fictionalmail02' }));
  f.api.scanGmailImports({ workspaceRevision: 1 });
  const data = f.api.getData({ year: 2026 });
  assert.equal(data.transactions.filter(t => t.description === 'Sample appliance').length, 1);
  assert.equal(data.gmailImports.issueCount, 1);
  assert.match(data.gmailImports.issues[0].issue, /already has a Gmail alert/);
});
test('Combining preserves an already accepted scheduled transaction without asking for approval again', () => {
  const f = gmailScheduleFixture();
  const entry = f.api.getData({ year: 2026 }).transactions.find(t => t.description === 'Sample appliance');
  f.api.setReview({ ...entry, decision: 'Okay', acceptAutomatic: true, note: entry.reviewNote,
    workspaceRevision: 1, requestId: 'accept_before_gmail' });
  f.api.scanGmailImports({ workspaceRevision: 1 });
  const updated = f.api.getData({ year: 2026 }).transactions.find(t => t.description === 'Sample appliance');
  assert.equal(updated.decision, 'Okay'); assert.equal(updated.issues.length, 0);
  assert.ok(updated.reviewNote.includes('Found in Gmail and automatic schedule'));
});
test('Gmail never recreates a removed scheduled payment or merges ambiguous schedules', () => {
  const f = gmailScheduleFixture();
  const entry = f.api.getData({ year: 2026 }).transactions.find(t => t.description === 'Sample appliance');
  f.api.deleteTransaction({ ...entry, confirmed: true, workspaceRevision: 1, requestId: 'remove_before_gmail' });
  f.api.scanGmailImports({ workspaceRevision: 1 });
  assert.match(f.api.gmailSnapshot_(f.book).issues[0].issue, /removed or changed/);
  assert.equal(f.api.getData({ year: 2026 }).transactions.filter(t => t.description === 'Sample appliance').length, 0);
  const other = gmailScheduleFixture();
  other.api.saveAutomaticEntry({ action: 'save', type: 'expense', description: 'Sample appliance', category: 'Food', amount: 125.5,
    firstDate: '2026-11-18', workspaceRevision: 1, requestId: 'another_matching_schedule' });
  other.api.scanGmailImports({ workspaceRevision: 1 });
  assert.match(other.api.gmailSnapshot_(other.book).issues[0].issue, /More than one automatic schedule/);
  assert.equal(other.api.gmailRecords_(other.book)[0].status, 'Issue');
});
test('Different amounts, dates or payment details are not combined merely because descriptions match', () => {
  for (const text of [fictionalCardAlert.replace('125.50', '126.50'), fictionalCardAlert.replace('18-11-2026', '17-11-2026')]) {
    const f = gmailScheduleFixture(); f.messages[0] = gmailAlert(text);
    f.api.getData({ year: 2026 }); f.api.scanGmailImports({ workspaceRevision: 1 });
    assert.equal(f.api.getData({ year: 2026 }).transactions.filter(t => t.description === 'Sample appliance').length, 2);
    assert.ok(!f.api.getData({ year: 2026 }).transactions.some(t => t.reviewNote.includes('Found in Gmail and automatic schedule')));
  }
});
test('Interrupted combined writes retain receipts and never replay either automatic source', () => {
  for (const scheduleFirst of [false, true]) {
    const f = gmailScheduleFixture();
    if (scheduleFirst) f.api.getData({ year: 2026 });
    const finish = f.api.gmailFinish_;
    f.api.gmailFinish_ = () => { throw new Error('Sample interruption after journal write'); };
    assert.throws(() => f.api.scanGmailImports({ workspaceRevision: 1 }), /interruption/);
    f.api.gmailFinish_ = finish;
    f.api.scanGmailImports({ workspaceRevision: 1 });
    assert.equal(f.api.getData({ year: 2026 }).transactions.filter(t => t.description === 'Sample appliance').length, 1);
    assert.equal(f.api.gmailRecords_(f.book)[0].status, 'Started');
    assert.throws(() => f.api.scanGmailImports({ workspaceRevision: 1, messageId: 'fictionalmail01' }), /Only failed alerts/);
  }
});
test('Exact occurrence matching supports weekly intervals, month ends and end dates', () => {
  const f = gmailFixture(), api = f.api;
  assert.equal(api.automaticOccursOn_({ firstDate: '2026-01-31', repeatEvery: 1, repeatUnit: 'months' }, '2026-02-28'), true);
  assert.equal(api.automaticOccursOn_({ firstDate: '2026-01-31', repeatEvery: 1, repeatUnit: 'months' }, '2026-03-28'), false);
  assert.equal(api.automaticOccursOn_({ firstDate: '2026-01-01', repeatEvery: 4, repeatUnit: 'weeks' }, '2026-01-29'), true);
  assert.equal(api.automaticOccursOn_({ firstDate: '2026-01-01', repeatEvery: 4, repeatUnit: 'weeks', endDate: '2026-01-28' }, '2026-01-29'), false);
});

test('Choosing a description for an unknown Gmail merchant joins the scheduled payment instead of adding twice', () => {
  for (const scheduleFirst of [false, true]) {
    const f = gmailScheduleFixture();
    f.messages[0] = gmailAlert(fictionalCardAlert.replace('Sample appliance', 'Unmapped merchant'));
    if (scheduleFirst) f.api.getData({ year: 2026 });
    f.api.scanGmailImports({ workspaceRevision: 1 });
    assert.equal(f.api.gmailSnapshot_(f.book).issueCount, 1);
    const input = { gmailMessageId: 'fictionalmail01', type: 'expense', description: 'Sample appliance', category: 'Food',
      date: '2026-11-18', amount: 125.5, paymentMethod: 'Card', paymentDetail: 'Sample card', notes: 'Manually matched payment',
      requestId: 'manual_join_schedule', workspaceRevision: 1 };
    const saved = f.api.addTransaction(input);
    assert.equal(f.api.addTransaction(input).row, saved.row);
    const entries = f.api.getData({ year: 2026 }).transactions.filter(t => t.description === 'Sample appliance');
    assert.equal(entries.length, 1); assert.equal(entries[0].decision, 'Okay');
    assert.equal(entries[0].notes, 'Manually matched payment\nAdded automatically from Gmail.');
    assert.ok(entries[0].reviewNote.includes('Found in Gmail and automatic schedule'));
    assert.equal(f.api.gmailSnapshot_(f.book).issueCount, 0);
  }
});
test('Conflicting payment accounts and unrelated receipt columns cannot be silently combined', () => {
  const f = gmailScheduleFixture();
  f.book.getSheetByName(f.config.paymentMethodsSheet).getRange(3, 1, 1, 3).setValues([['Card', 'Other sample card', 'Yes']]);
  f.book.getSheetByName(f.config.automaticEntriesSheet).getRange(2, 8).setValue('Other sample card');
  f.api.getData({ year: 2026 }); f.api.scanGmailImports({ workspaceRevision: 1 });
  assert.ok(!f.api.getData({ year: 2026 }).transactions.some(t => t.reviewNote.includes('Found in Gmail and automatic schedule')));
  const g = gmailScheduleFixture(); g.api.getData({ year: 2026 });
  const runs = g.book.getSheetByName(g.config.automaticRunsSheet);
  runs.getRange(1, 4).setValue('Other existing data'); runs.getRange(2, 4).setValue('Keep this value');
  g.api.scanGmailImports({ workspaceRevision: 1 });
  assert.equal(runs.getRange(2, 4).getValues()[0][0], 'Keep this value');
  assert.equal(g.api.gmailRecords_(g.book)[0].status, 'Issue');
});
test('Gmail fills missing payment labels on an unaccepted scheduled entry and keeps its saved group', () => {
  const f = gmailScheduleFixture(), lc = f.config.layout.lookup;
  f.sheets[f.resolve(f.config.lookupSheets.expense)].getRange(lc.firstDataRow, lc.trips).setValue('Sample event');
  const schedules = f.book.getSheetByName(f.config.automaticEntriesSheet);
  schedules.getRange(2, 7, 1, 3).setValues([['', '', 'Sample event']]);
  const before = f.api.getData({ year: 2026 }).transactions.find(t => t.description === 'Sample appliance');
  assert.equal(before.paymentMethod, '');
  f.api.scanGmailImports({ workspaceRevision: 1 });
  const after = f.api.getData({ year: 2026 }).transactions.find(t => t.description === 'Sample appliance');
  assert.equal(after.paymentMethod, 'Card'); assert.equal(after.paymentDetail, 'Sample card');
  assert.equal(after.trip, 'Sample event');
  assert.ok(after.reviewNote.includes('Found in Gmail and automatic schedule'));
});

// Fictional interest receipt: no personal issuers, balances, account digits or email exports.
const fictionalInterestReceipt = 'Hello Sample Customer,\n₹90.00\nInterest credited to your Demat-linked bank account.\nBond:\nExample issuer\nInterest:\nMonthly\nPayout Date:\n18-Nov-2026\nInterest amount(Pre-TDS)\n₹100.00\nTDS deducted\n₹10.00\nISIN\nEXAMPLE000001\nNext payout date\n18-Dec-2026\nTotal payout received till date\n₹900.00';
function interestFixture() {
  const f = gmailFixture();
  const source = { ...f.source, channel: 'interest', last4: '', method: 'Bank transfer', detail: '', description: 'Sample salary' };
  const workspace = JSON.parse(f.properties['kashlo:workspace:v1']);
  workspace.gmailImports.sources = [source]; f.properties['kashlo:workspace:v1'] = JSON.stringify(workspace);
  f.messages[0] = gmailAlert(fictionalInterestReceipt, { internalDate: String(Date.UTC(2026, 10, 20, 12)) });
  return { ...f, source };
}
test('Bond-interest receipts use net credit and labelled payout date, not gross, total or next payout', () => {
  const f = interestFixture(), parsed = f.api.gmailParse_(f.messages[0]);
  assert.equal(parsed.amount, 90); assert.equal(parsed.date, '2026-11-18');
  assert.equal(parsed.currency, 'INR'); assert.equal(parsed.direction, 'credit'); assert.equal(parsed.channel, 'interest');
  assert.equal(parsed.last4, undefined);
  assert.match(parsed.merchant, /Example issuer/); assert.match(parsed.details, /before TDS: INR 100.00/);
  assert.match(parsed.details, /deducted: INR 10.00/);
  f.messages[0].payload.mimeType = 'text/html';
  f.messages[0].payload.body.data = Array.from(Buffer.from(fictionalInterestReceipt.replace(/\n/g, '<br>')));
  assert.equal(f.api.gmailParse_(f.messages[0]).amount, 90);
});
test('Interest parsing rejects inconsistent tax math, invalid dates, duplicate fields and SIP reminders', () => {
  const f = interestFixture();
  for (const text of [fictionalInterestReceipt.replace('₹90.00', '₹95.00'), fictionalInterestReceipt.replace('18-Nov-2026', '31-Nov-2026'),
    fictionalInterestReceipt + '\nPayout Date:\n19-Nov-2026', fictionalInterestReceipt + '\nTDS deducted\n₹10.00',
    fictionalInterestReceipt.replace('₹100.00', '₹1,00.00'), fictionalInterestReceipt.replace('₹100.00', '₹100.001'), fictionalInterestReceipt.replace('Example issuer', ''), fictionalInterestReceipt.replace('Interest credited', 'Interest will be credited'),
    'Your next Bond SIP instalment of ₹800.00 will be auto-deducted on 01 Jan. SIP Amount: ₹800.00']) {
    const parsed = f.api.gmailParse_(gmailAlert(text));
    assert.ok(parsed.issue); assert.equal(parsed.amount, undefined);
  }
  const spoof = gmailAlert(fictionalInterestReceipt);
  spoof.payload.headers[1].value = 'mx.google.com; dmarc=fail header.from=example.test';
  assert.match(f.api.gmailParse_(spoof).issue, /authenticated/);
});
test('Interest alerts use the chosen income description, preserve tax notes and need no account suffix', () => {
  const f = interestFixture();
  f.api.scanGmailImports({ workspaceRevision: 1 });
  const entries = f.api.getData({ year: 2026 }).transactions.filter(t => t.notes.includes('Bond: Example issuer'));
  assert.equal(entries.length, 1); assert.equal(entries[0].type, 'income'); assert.equal(entries[0].amount, 90);
  assert.equal(entries[0].description, 'Sample salary'); assert.equal(entries[0].date, '2026-11-18');
  assert.equal(entries[0].paymentMethod, ''); assert.equal(entries[0].paymentDetail, '');
  assert.match(entries[0].notes, /Received via Bank transfer/); assert.match(entries[0].notes, /TDS deducted: INR 10.00/);
  assert.ok(entries[0].issues.includes('Gmail import awaiting review'));
  f.api.scanGmailImports({ workspaceRevision: 1 });
  assert.equal(f.api.gmailRecords_(f.book).length, 1);
});
test('Duplicate payout emails do not add a second income transaction and missing mappings stay in Review', () => {
  const f = interestFixture();
  f.messages.push(gmailAlert(fictionalInterestReceipt, { id: 'fictionalInterest02', internalDate: f.messages[0].internalDate }));
  f.api.scanGmailImports({ workspaceRevision: 1 });
  assert.equal(f.api.getData({ year: 2026 }).transactions.filter(t => t.type === 'income').length, 1);
  assert.match(f.api.gmailSnapshot_(f.book).issues[0].issue, /already exists/);
  const g = interestFixture(), workspace = JSON.parse(g.properties['kashlo:workspace:v1']);
  workspace.gmailImports.sources[0].description = 'Removed description';
  g.properties['kashlo:workspace:v1'] = JSON.stringify(workspace);
  g.api.scanGmailImports({ workspaceRevision: 1 });
  assert.equal(g.api.gmailRecords_(g.book)[0].status, 'Issue');
});
test('Interest-source settings validate the selected income mapping and restrict empty suffixes to interest', () => {
  const f = interestFixture();
  const input = { requestId: 'interest_settings', workspaceRevision: 1, version: 1, enabled: true,
    startDate: '2026-11-01', sources: [f.source] };
  f.api.saveGmailImports(input);
  assert.equal(f.api.gmailSettings_().sources[0].description, 'Sample salary');
  for (const changes of [{ description: '' }, { description: 'Sample appliance' }, { last4: '4321' }, { channel: 'bank' }])
    assert.throws(() => f.api.saveGmailImports({ ...input, requestId: 'invalid_interest_' + Object.keys(changes)[0] + JSON.stringify(changes).length,
      version: 2, sources: [{ ...f.source, ...changes }] }));
});

test('Clearly labelled upcoming instalment reminders are skipped without creating a receipt or Review item', () => {
  const f = interestFixture();
  f.messages[0] = gmailAlert('Your next Bond SIP instalment of INR 800.00 will be auto-deducted on 01 Jan.');
  f.messages[0].payload.headers.push({ name: 'Subject', value: 'Reminder: Upcoming SIP instalment' });
  f.api.scanGmailImports({ workspaceRevision: 1 });
  assert.equal(f.api.gmailRecords_(f.book).length, 0);
  assert.equal(f.api.gmailSnapshot_(f.book).issueCount, 0);
});

const fictionalMandateAlert = 'Rs.250.75 has been debited from Example Bank Account Number XXXXXX4321 towards Example Settlement Services/12345 with UMRN EXAMPLEMANDATE0001 on 18-Nov-2026.';
function mandateFixture(sources) {
  const f = gmailFixture(), source = { ...f.source, channel: 'bank', method: 'Bank transfer', detail: '',
    payee: 'Example Settlement', description: 'Sample fund' };
  const workspace = JSON.parse(f.properties['kashlo:workspace:v1']);
  workspace.gmailImports.sources = sources || [source];
  f.properties['kashlo:workspace:v1'] = JSON.stringify(workspace);
  f.messages[0] = gmailAlert(fictionalMandateAlert);
  return { ...f, source };
}
test('Completed bank mandate debits extract transaction amount, masked suffix and explicit date', () => {
  const f = mandateFixture();
  for (const text of [fictionalMandateAlert, fictionalMandateAlert.replace('Rs.', 'INR ').replace('Example Bank', 'Other Sample Bank'),
    fictionalMandateAlert.replace('Rs.', '₹').replace('18-Nov-2026', '18/11/26')]) {
    const parsed = f.api.gmailParse_(gmailAlert(text));
    assert.equal(parsed.issue, ''); assert.equal(parsed.amount, 250.75); assert.equal(parsed.currency, 'INR');
    assert.equal(parsed.date, '2026-11-18'); assert.equal(parsed.last4, '4321'); assert.equal(parsed.channel, 'bank');
    assert.equal(parsed.merchant, 'Example Settlement Services/12345');
    assert.equal(parsed.mandate, 'EXAMPLEMANDATE0001');
    assert.ok(!parsed.details.includes('EXAMPLEMANDATE0001'));
  }
  for (const text of [fictionalMandateAlert.replace('has been debited', 'will be debited'),
    fictionalMandateAlert.replace('18-Nov-2026', '31-Nov-2026'), fictionalMandateAlert.replace('250.75', '0'),
    fictionalMandateAlert.replace('250.75', '1,2'), fictionalMandateAlert.replace('XXXXXX4321', '1234564321'),
    fictionalMandateAlert + '\n' + fictionalMandateAlert, 'Your deposit will be liquidated towards Sweep-In debit.'])
    assert.ok(f.api.gmailParse_(gmailAlert(text)).issue);
  const spoof = gmailAlert(fictionalMandateAlert); spoof.payload.headers[1].value = 'mx.google.com; dmarc=fail header.from=example.test';
  assert.match(f.api.gmailParse_(spoof).issue, /authenticated/);
});
test('Configurable payee mappings choose the saved journal and duplicate emails never add twice', () => {
  for (const [description, type] of [['Sample fund', 'investment'], ['Sample appliance', 'expense']]) {
    const f = mandateFixture(), workspace = JSON.parse(f.properties['kashlo:workspace:v1']);
    workspace.gmailImports.sources[0].description = description;
    workspace.gmailImports.sources[0].payee = 'example   SETTLEMENT';
    f.properties['kashlo:workspace:v1'] = JSON.stringify(workspace);
    f.messages.push(gmailAlert(fictionalMandateAlert, { id: 'fictional-bank-copy' }));
    f.api.scanGmailImports({ workspaceRevision: 1 });
    const entries = f.api.getData({ year: 2026 }).transactions.filter(t => t.amount === 250.75);
    assert.equal(entries.length, 1); assert.equal(entries[0].type, type); assert.equal(entries[0].description, description);
    assert.equal(entries[0].date, '2026-11-18'); assert.match(entries[0].notes, /Bank mandate debit to: Example Settlement/);
    assert.ok(entries[0].issues.includes('Gmail import awaiting review'));
    assert.match(f.api.gmailSnapshot_(f.book).issues[0].issue, /already exists/);
  }
});
test('Specific payee rules beat generic bank sources while ambiguous or missing mappings need Review', () => {
  const f = mandateFixture(), generic = { ...f.source, id: 'generic-bank' };
  delete generic.payee; delete generic.description;
  const workspace = JSON.parse(f.properties['kashlo:workspace:v1']);
  workspace.gmailImports.sources.push(generic); f.properties['kashlo:workspace:v1'] = JSON.stringify(workspace);
  f.api.scanGmailImports({ workspaceRevision: 1 });
  assert.equal(f.api.gmailRecords_(f.book)[0].status, 'Imported');
  for (const overlapping of [true, false]) {
    const g = mandateFixture(), record = JSON.parse(g.properties['kashlo:workspace:v1']);
    if (overlapping) record.gmailImports.sources.push({ ...g.source, id: 'overlapping-rule', payee: 'Settlement Services' });
    else record.gmailImports.sources[0].description = 'Removed description';
    g.properties['kashlo:workspace:v1'] = JSON.stringify(record);
    g.api.scanGmailImports({ workspaceRevision: 1 });
    assert.equal(g.api.gmailRecords_(g.book)[0].status, 'Issue');
    assert.equal(g.api.getData({ year: 2026 }).transactions.filter(t => t.amount === 250.75).length, 0);
  }
});
test('Bank source settings allow distinct payees and validate a saved debit description', () => {
  const f = mandateFixture(), input = { requestId: 'bank_rules_settings', workspaceRevision: 1, version: 1, enabled: true,
    startDate: '2026-11-01', sources: [f.source, { ...f.source, id: undefined, payee: 'Other Sample Payee' }] };
  f.api.saveGmailImports(input);
  assert.equal(f.api.gmailSettings_().sources.length, 2);
  for (const [index, changes] of [{ description: '' }, { description: 'Sample salary' }, { payee: '' }, { payee: 'ab' }].entries())
    assert.throws(() => f.api.saveGmailImports({ ...input, requestId: 'invalid_bank_' + index, version: 2,
      sources: [{ ...f.source, ...changes }] }));
  assert.throws(() => f.api.saveGmailImports({ ...input, requestId: 'duplicate_payee', version: 2,
    sources: [f.source, { ...f.source, id: undefined, payee: 'example   SETTLEMENT' }] }), /one alert source/);
});
test('Retrying a bank alert after adding a payee mapping resolves its existing receipt once', () => {
  const f = mandateFixture(), workspace = JSON.parse(f.properties['kashlo:workspace:v1']);
  delete workspace.gmailImports.sources[0].payee; delete workspace.gmailImports.sources[0].description;
  f.properties['kashlo:workspace:v1'] = JSON.stringify(workspace);
  f.api.scanGmailImports({ workspaceRevision: 1 });
  assert.equal(f.api.gmailRecords_(f.book)[0].status, 'Issue');
  workspace.gmailImports.sources = [f.source]; f.properties['kashlo:workspace:v1'] = JSON.stringify(workspace);
  const calls = f.calls.length;
  f.api.scanGmailImports({ workspaceRevision: 1, messageId: 'fictionalmail01' });
  assert.equal(f.calls.length, calls); assert.equal(f.api.gmailRecords_(f.book).length, 1);
  assert.equal(f.api.gmailRecords_(f.book)[0].status, 'Imported');
  assert.equal(f.api.getData({ year: 2026 }).transactions.filter(t => t.amount === 250.75).length, 1);
});

test('Distinct mandates separate investments from the same payee regardless of the debit amount', () => {
  const f = mandateFixture(), c = f.config.layout.lookup,
    lookup = f.sheets[f.resolve(f.config.lookupSheets.investment)],
    category = lookup.getRange(c.firstDataRow, c.category).getValues()[0][0];
  lookup.getRange(c.firstDataRow + 1, c.description, 1, 2).setValues([['Other sample fund', category]]);
  const workspace = JSON.parse(f.properties['kashlo:workspace:v1']);
  const first = { ...f.source, mandate: 'EXAMPLEMANDATE0001' },
    second = { ...f.source, id: 'other-mandate-source', mandate: 'EXAMPLEMANDATE0002', description: 'Other sample fund' };
  delete first.payee; delete second.payee;
  workspace.gmailImports.sources = [first, second, f.source]; // Exact mandates override this broad payee rule.
  f.properties['kashlo:workspace:v1'] = JSON.stringify(workspace);
  f.messages.push(gmailAlert(fictionalMandateAlert.replace('EXAMPLEMANDATE0001', 'examplemandate0002'), { id: 'other-fund-message' }),
    gmailAlert(fictionalMandateAlert.replace('250.75', '75.25'), { id: 'changed-amount-message' }));
  f.api.scanGmailImports({ workspaceRevision: 1 });
  const entries = f.api.getData({ year: 2026 }).transactions.filter(t => t.type === 'investment');
  assert.equal(entries.length, 3);
  assert.equal(entries.filter(t => t.description === 'Sample fund').length, 2);
  assert.equal(entries.find(t => t.description === 'Other sample fund').amount, 250.75);
  assert.ok(entries.some(t => t.description === 'Sample fund' && t.amount === 75.25));
  assert.ok(entries.every(t => !t.notes.includes('EXAMPLEMANDATE')));
});
test('Mandate filters require every supplied condition and never partially match an ID', () => {
  for (const mismatch of [{ mandate: 'EXAMPLEMANDATE000' }, { mandate: 'EXAMPLEMANDATE0001', payee: 'Different payee' }]) {
    const f = mandateFixture(), workspace = JSON.parse(f.properties['kashlo:workspace:v1']);
    workspace.gmailImports.sources = [{ ...f.source, ...mismatch }];
    f.properties['kashlo:workspace:v1'] = JSON.stringify(workspace);
    f.api.scanGmailImports({ workspaceRevision: 1 });
    assert.equal(f.api.gmailRecords_(f.book).length, 0);
    assert.equal(f.api.getData({ year: 2026 }).transactions.filter(t => t.amount === 250.75).length, 0);
  }
  const f = mandateFixture(), workspace = JSON.parse(f.properties['kashlo:workspace:v1']);
  workspace.gmailImports.sources[0].mandate = 'EXAMPLEMANDATE0001';
  f.properties['kashlo:workspace:v1'] = JSON.stringify(workspace);
  f.messages[0] = gmailAlert('An unfamiliar bank alert without reliable transaction details.');
  f.api.scanGmailImports({ workspaceRevision: 1 });
  assert.equal(f.api.gmailRecords_(f.book)[0].status, 'Issue');
});
test('Mandate source settings normalize exact identifiers and reject invalid or duplicate rules', () => {
  const f = mandateFixture(), first = { ...f.source, payee: '', mandate: 'examplemandate0001' },
    input = { requestId: 'mandate_rules_settings', workspaceRevision: 1, version: 1, enabled: true, startDate: '2026-11-01',
      sources: [first, { ...first, id: undefined, mandate: 'EXAMPLEMANDATE0002' }] };
  f.api.saveGmailImports(input);
  const saved = f.api.gmailSettings_().sources;
  assert.equal(saved.length, 2); assert.equal(saved[0].mandate, 'EXAMPLEMANDATE0001'); assert.equal(saved[0].payee, undefined);
  for (const [i, mandate] of ['abc', 'ABC DEF', 'A'.repeat(81), 'ABC.*'].entries())
    assert.throws(() => f.api.saveGmailImports({ ...input, version: 2, requestId: 'bad_mandate_' + i,
      sources: [{ ...first, mandate }] }), /complete mandate ID/);
  assert.throws(() => f.api.saveGmailImports({ ...input, version: 2, requestId: 'duplicate_mandate_rules',
    sources: [first, { ...first, id: undefined, mandate: 'EXAMPLEMANDATE0001' }] }), /one alert source/);
});
test('Overlapping mandate rules remain in Review and retry can use a newly configured mandate', () => {
  const f = mandateFixture(), workspace = JSON.parse(f.properties['kashlo:workspace:v1']);
  workspace.gmailImports.sources = [{ ...f.source, mandate: 'EXAMPLEMANDATE0001' },
    { ...f.source, id: 'overlapping-mandate', payee: 'Settlement Services', mandate: 'EXAMPLEMANDATE0001' }];
  f.properties['kashlo:workspace:v1'] = JSON.stringify(workspace);
  f.api.scanGmailImports({ workspaceRevision: 1 });
  assert.match(f.api.gmailRecords_(f.book)[0].issue, /more than one source/);
  workspace.gmailImports.sources = [workspace.gmailImports.sources[0]];
  f.properties['kashlo:workspace:v1'] = JSON.stringify(workspace);
  f.api.scanGmailImports({ workspaceRevision: 1, messageId: 'fictionalmail01' });
  assert.equal(f.api.gmailRecords_(f.book).length, 1);
  assert.equal(f.api.gmailRecords_(f.book)[0].status, 'Imported');
});
