// Profile settings belong to this owner-only installation, not to the shared source code.
const WORKSPACE_SETTINGS_KEY_ = "kashlo:workspace:v1";
let workspaceConfigCache_ = null;
function workspaceRecord_() {
  const raw = PropertiesService.getScriptProperties().getProperty(
    WORKSPACE_SETTINGS_KEY_,
  );
  if (!raw) return null;
  const record = JSON.parse(raw);
  // A copied script cannot silently connect a different owner to the original owner's workbook.
  return record.ownerEmail ===
    normalized_(Session.getEffectiveUser().getEmail())
    ? record
    : null;
}
function workspaceConfig_() {
  if (workspaceConfigCache_) return workspaceConfigCache_;
  const saved = workspaceRecord_();
  workspaceConfigCache_ = {
    ...FINANCE,
    year: saved?.year || new Date().getFullYear(),
    spreadsheetId: saved?.spreadsheetId || "",
    display: {
      ...FINANCE.display,
      ownerName: saved?.ownerName || "Your workspace",
      ownerInitials: saved?.ownerInitials || "—",
      workspaceLabel: saved?.workspaceLabel || FINANCE.display.workspaceLabel,
      currency: saved?.currency || "USD",
      locale: saved?.locale || "en-US",
    },
  };
  return workspaceConfigCache_;
}
function getWorkspaceSettings() {
  authorize_();
  const saved = workspaceRecord_();
  return {
    setupRequired: !saved,
    revision: saved?.revision || 0,
    ownerEmail: normalized_(Session.getEffectiveUser().getEmail()),
    ownerName: saved?.ownerName || "",
    workspaceLabel: saved?.workspaceLabel || "Personal workspace",
    workbook: saved
      ? "https://docs.google.com/spreadsheets/d/" +
        saved.spreadsheetId +
        "/edit"
      : "",
    currency: saved?.currency || "",
    locale: saved?.locale || "",
    timeZone: saved?.timeZone || "",
    year: saved?.year || new Date().getFullYear(),
    reportingYears: saved?.reportingYears || null,
  };
}
// Owner-installation preferences only; transaction records and workbook schema stay unchanged.
function transactionFormOptions_() {
  const saved = workspaceRecord_()?.transactionFormOptions;
  return { payments: saved?.payments !== false, groups: saved?.groups !== false, notes: saved?.notes !== false };
}
function saveTransactionFormOptions(input) {
  if (!input || typeof input !== "object") throw new Error("Choose transaction form options.");
  return withWorkspaceWrite_(input, options => {
    const record = workspaceRecord_();
    record.transactionFormOptions = options;
    PropertiesService.getScriptProperties().setProperty(WORKSPACE_SETTINGS_KEY_, JSON.stringify(record));
    return { ok: true, options };
  }, () => {
    const options = input.options;
    const keys = ["payments", "groups", "notes"];
    if (!options || typeof options !== "object" || Array.isArray(options) ||
      Object.keys(options).length !== keys.length || keys.some(key => typeof options[key] !== "boolean"))
      throw new Error("Choose a valid setting for each optional field.");
    return Object.fromEntries(keys.map(key => [key, options[key]]));
  });
}
function workbookId_(value) {
  const text = String(value || "").trim();
  const match = text.match(
    /^https:\/\/docs\.google\.com\/spreadsheets\/d\/([a-zA-Z0-9_-]{20,})(?:[/?#].*)?$/,
  );
  if (match) return match[1];
  if (/^[a-zA-Z0-9_-]{20,}$/.test(text)) return text;
  throw new Error("Enter a Google Sheets workbook URL or ID.");
}
function validateWorkspaceWorkbook_(book) {
  const missing = [];
  const required = [
    ...Object.values(FINANCE.sheets).map((template) => ({
      name: sheetName_(template),
      template,
      rows: FINANCE.layout.journal.firstDataRow,
      columns: Math.max(
        FINANCE.layout.journal.category,
        FINANCE.layout.journal.notes,
        FINANCE.layout.journal.duplicateIssue,
        ...FINANCE.layout.journal.otherIssues,
        FINANCE.layout.journal.reviewNote,
      ),
    })),
    ...Object.entries(FINANCE.lookupSheets).map(([type, name]) => ({
      name,
      rows: FINANCE.layout.lookup.firstDataRow,
      columns: Math.max(
        FINANCE.layout.lookup.categoryOptions,
        type === "expense" ? FINANCE.layout.lookup.trips : 0,
      ),
    })),
    {
      name: sheetName_(FINANCE.dashboardSheet),
      template: FINANCE.dashboardSheet,
      rows: FINANCE.layout.dashboard.firstMonthRow + 11,
      columns: FINANCE.layout.dashboard.statusColumn,
    },
  ];
  required.forEach(({ name, template, rows, columns }) => {
    const sheet =
      findWorkbookSheet_(book, template || name);
    if (!sheet) missing.push(name);
    else if (sheet.getMaxRows() < rows || sheet.getMaxColumns() < columns)
      missing.push(name + " (required rows/columns are missing)");
  });
  if (!missing.length) {
    Object.values(FINANCE.sheets).forEach((template) => {
      const name = sheetName_(template);
      const sheet =
        findWorkbookSheet_(book, template);
      if (
        !sheet
          .getRange(
            FINANCE.layout.journal.firstDataRow,
            FINANCE.layout.journal.duplicateIssue,
          )
          .getFormulas()[0][0]
      )
        missing.push(name + " (prepared duplicate-check formulas are missing)");
    });
  }
  if (missing.length)
    throw new Error(
      "This workbook is missing the required Kashlo layout: " +
        missing.join(", ") +
        ". Use a compatible Kashlo workbook.",
    );
}
function saveWorkspaceSettings(input) {
  if (!input || typeof input !== "object")
    throw new Error("Enter your workspace settings.");
  return withWrite_(input.requestId, () => {
    const previous = workspaceRecord_();
    if (input.revision !== (previous?.revision || 0))
      throw new Error(
        "These settings changed in another tab. Reload Profile & settings before saving.",
      );
    const ownerName = String(input.ownerName || "").trim(),
      workspaceLabel = String(input.workspaceLabel || "").trim(),
      currency = String(input.currency || "")
        .trim()
        .toUpperCase(),
      locale = String(input.locale || "").trim(),
      timeZone = String(input.timeZone || "").trim(),
      year = Number(input.year ?? previous?.year ?? new Date().getUTCFullYear()),
      reportingYears = input.reportingYears === undefined ? previous?.reportingYears : checkedReportingYears_(input.reportingYears),
      spreadsheetId = workbookId_(input.workbook);
    if (
      !ownerName ||
      ownerName.length > 80 ||
      !workspaceLabel ||
      workspaceLabel.length > 80
    )
      throw new Error(
        "Enter an owner and workspace name up to 80 characters each.",
      );
    if (!Number.isInteger(year) || year < 1900 || year > 9999)
      throw new Error("Enter a valid four-digit year.");
    // Intl validates the presentation choices before any sheet or settings change.
    if (!/^[A-Z]{3}$/.test(currency))
      throw new Error(
        "Choose a three-letter currency code, such as INR or USD.",
      );
    try {
      if (
        !locale ||
        !Intl.NumberFormat.supportedLocalesOf([locale]).length ||
        !Intl.DateTimeFormat.supportedLocalesOf([locale]).length
      )
        throw new Error();
      new Intl.NumberFormat(locale, { style: "currency", currency }).format(1);
    } catch (error) {
      throw new Error("Choose a supported locale and currency code.");
    }
    try {
      if (!timeZone) throw new Error();
      new Intl.DateTimeFormat("en-US", { timeZone }).format(new Date());
    } catch (error) {
      throw new Error("Choose a valid time zone, such as Asia/Kolkata or UTC.");
    }
    let book;
    try {
      book = SpreadsheetApp.openById(spreadsheetId);
    } catch (error) {
      throw new Error(
        "This Google account cannot open that workbook. Check its URL and access.",
      );
    }
    validateWorkspaceWorkbook_(book);
    const record = {
      ownerEmail: normalized_(Session.getEffectiveUser().getEmail()),
      ownerName,
      ownerInitials: ownerName
        .split(/\s+/)
        .slice(0, 2)
        .map((part) => Array.from(part)[0])
        .join("")
        .toUpperCase(),
      workspaceLabel,
      spreadsheetId,
      currency,
      locale: Intl.getCanonicalLocales(locale)[0],
      timeZone,
      year,
      reportingYears,
      transactionFormOptions: previous?.transactionFormOptions,
      gmailImports: previous?.spreadsheetId === spreadsheetId ? previous.gmailImports : undefined,
      revision: (previous?.revision || 0) + 1,
    };
    const previousZone = book.getSpreadsheetTimeZone();
    // Also verifies edit access when the selected time zone is unchanged.
    try {
      book.setSpreadsheetTimeZone(timeZone);
    } catch (error) {
      throw new Error(
        "This workbook must be editable by your Google account. Check workbook access and the selected time zone.",
      );
    }
    try {
      PropertiesService.getScriptProperties().setProperty(
        WORKSPACE_SETTINGS_KEY_,
        JSON.stringify(record),
      );
    } catch (error) {
      if (previousZone !== timeZone) book.setSpreadsheetTimeZone(previousZone);
      throw error;
    }
    workspaceConfigCache_ = null;
    return { ok: true, profile: getWorkspaceSettings() };
  });
}
// Every mutation must belong to the snapshot's workspace. An older tab cannot write to a new workbook.
function withWorkspaceWrite_(input, action, prepare) {
  const validateWorkspace = () => {
    const record = workspaceRecord_();
    if (!record) throw new Error("Complete Profile & settings before saving.");
    if (input.workspaceRevision !== record.revision)
      throw new Error(
        "Workspace settings changed. Refresh the app before saving.",
      );
    workspaceConfigCache_ = null;
  };
  return withWrite_(
    input.requestId,
    (prepared) => {
      if (!prepare) validateWorkspace();
      return action(prepared);
    },
    prepare
      ? () => {
          validateWorkspace();
          return prepare();
        }
      : undefined,
  );
}

// Config.gs supplies the shared schema; personal values come from saved profile settings.
// Read configuration inside functions so Apps Script file evaluation order does not matter.
function validateConfig_() {
  if (
    !Number.isInteger(workspaceConfig_().year) ||
    workspaceConfig_().year < 1900 ||
    workspaceConfig_().year > 9999
  )
    throw new Error("Choose a valid four-digit year in Profile & settings.");
  if (!workspaceConfig_().spreadsheetId)
    throw new Error("Complete Profile & settings to connect your workbook.");
}

// Canonical names are shared by every year. Legacy prepared templates remain compatible.
function sheetName_(template) {
  return template.replace(/\{year\}/g, "").replace(/\s+/g, " ").trim();
}
function findWorkbookSheet_(book, template, allSheets) {
  const canonical = sheetName_(template);
  if (!template.includes("{year}")) return book.getSheetByName(canonical);
  const escaped = template.replace(/[.*+?^${}()|[\]\\]/g, "\\$&").replace(/\\\{year\\\}/g, "(?:[0-9]{4}|\\{year\\})");
  const pattern = new RegExp("^" + escaped + "$"), matches = (allSheets || book.getSheets()).filter(sheet =>
    sheet.getName() === canonical || pattern.test(sheet.getName()));
  if (matches.length > 1) throw new Error("Multiple worksheets match " + canonical + ". Keep one shared journal/report before connecting; no rows were merged.");
  return matches[0] || null;
}
function requiredSheet_(book, template) {
  const sheet = book.getSheetByName(sheetName_(template)) || findWorkbookSheet_(book, template);
  if (!sheet) throw new Error("Worksheet not found: " + sheetName_(template) + ". Check Config.gs.");
  return sheet;
}
function checkedYear_(value) {
  const year = Number(value);
  if (!Number.isInteger(year) || year < 1900 || year > 9999) throw new Error("Choose a year from 1900 to 9999.");
  return year;
}
function checkedReportingYears_(values) {
  if (!Array.isArray(values) || !values.length || values.length > 100)
    throw new Error("Enter 1 to 100 reporting years, separated by commas.");
  return [...new Set(values.map(checkedYear_))].sort((a, b) => a - b);
}
function currentWorkbookYear_(book) {
  return Number(Utilities.formatDate(new Date(), book.getSpreadsheetTimeZone(), "yyyy-MM-dd").slice(0, 4));
}
// Read enough columns for configured inputs, formula checks, reviews, and fingerprints.
function journalWidth_() {
  const columns = workspaceConfig_().layout.journal;
  return Math.max(
    columns.description,
    columns.amount,
    columns.date,
    columns.category,
    columns.notes,
    columns.trip,
    columns.paymentMethod,
    columns.paymentDetail,
    columns.duplicateIssue,
    columns.decision,
    columns.reviewNote,
    ...columns.otherIssues,
    ...columns.fingerprintColumns,
  );
}

function mappingRows_(sheet, extraColumns = []) {
  const columns = workspaceConfig_().layout.lookup;
  return sheet
    .getRange(
      columns.firstDataRow,
      1,
      sheet.getMaxRows() - columns.firstDataRow + 1,
      Math.max(columns.description, columns.category, ...extraColumns),
    )
    .getDisplayValues();
}

// Send only presentation settings to the authorized browser, never the full server config.
// Use the workbook time zone for today's date; other years start on January 1.
function clientConfig_(zone, selectedYear, today = Utilities.formatDate(new Date(), zone, "yyyy-MM-dd")) {
  const defaultDate =
    Number(today.slice(0, 4)) === selectedYear
      ? today
      : selectedYear + "-01-01";
  return {
    year: selectedYear,
    currentYear: Number(today.slice(0, 4)),
    ...workspaceConfig_().display,
    categories: workspaceConfig_().categories,
    reviewHelp: workspaceConfig_().reviewHelp,
    monthStatuses: workspaceConfig_().monthStatuses,
    groupStatuses: workspaceConfig_().groupStatuses,
    paymentMethods: workspaceConfig_().paymentMethods,
    limits: {
      maximumAmount: workspaceConfig_().limits.maximumAmount,
      descriptionLength: workspaceConfig_().limits.descriptionLength,
      noteLength: workspaceConfig_().limits.noteLength,
      groupNameLength: workspaceConfig_().limits.groupNameLength,
    },
    timeZone: zone,
    defaultDate,
  };
}

// Web app entry point for an HTTP GET to the deployment URL.
// Check the caller before serving Index.html, then set the browser title and mobile viewport.
function doGet() {
  authorize_();
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle(workspaceConfig_().display.appTitle)
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

// Deployment stays owner-only and executes as its deployer. Profile input never chooses an account.
// When Google exposes an active user, it must be the same account as the execution user.
function authorize_() {
  const effective = normalized_(Session.getEffectiveUser().getEmail());
  const active = normalized_(Session.getActiveUser().getEmail());
  if (!effective || (active && active !== effective))
    throw new Error("This app is private to the owner of the expense tracker.");
}
// Open the configured spreadsheet. Public callers perform authorization before using this helper.
function book_() {
  validateConfig_();
  const book = SpreadsheetApp.openById(workspaceConfig_().spreadsheetId);
  ensureMultiYearWorkbook_(book);
  return book;
}
// A single, retryable schema upgrade, under the same script lock as all workbook writes.
// Backups and migration markers remain private to this installation; no extra OAuth scope.
function ensureMultiYearWorkbook_(book) {
  const store = PropertiesService.getScriptProperties();
  const key = "kashlo:multi-year:v1:" + workspaceConfig_().spreadsheetId;
  const state = JSON.parse(store.getProperty(key) || "{}");
  if (state.complete) return;
  const all = book.getSheets();
  const templates = [...Object.values(FINANCE.sheets), FINANCE.dashboardSheet, FINANCE.reviewSheet,
    FINANCE.groupSummarySheet, "{year} Expense Summary", "{year} Income Summary"].filter(Boolean);
  const plans = templates.map(template => ({ sheet: findWorkbookSheet_(book, template, all), name: sheetName_(template) }))
    .filter(plan => plan.sheet);
  validateWorkspaceWorkbook_(book);
  const c = FINANCE.layout.journal;
  if (!state.backupUrl) {
    const populated = Object.values(FINANCE.sheets).some(template => {
      const sheet = findWorkbookSheet_(book, template, all);
      return sheet.getRange(c.firstDataRow, 1, sheet.getMaxRows() - c.firstDataRow + 1, Math.min(journalWidth_(), sheet.getMaxColumns()))
        .getValues().some(row => row[c.description - 1] || row[c.amount - 1] !== "" || row[c.date - 1]);
    });
    if (populated) {
      state.backupUrl = book.copy("Kashlo backup before multi-year upgrade").getUrl();
      store.setProperty(key, JSON.stringify(state));
    }
  }
  const dashboard = findWorkbookSheet_(book, FINANCE.dashboardSheet, all);
  // Save the old twelve decisions before replacing their report cells with year-aware lookups.
  const monthStorage = book.getSheetByName(FINANCE.monthReviewSheet);
  if (monthStorage) {
    const headers = monthStorage.getRange(1, 1, 1, 3).getValues()[0];
    if (headers.some((value, index) => value && value !== ["Year", "Month", "Status"][index]))
      throw new Error("Month Review must have Year, Month, and Status columns. No existing records were replaced.");
  }
  if (!state.legacyStatuses && !monthStorage) {
    const journalName = findWorkbookSheet_(book, FINANCE.sheets.expense, all).getName();
    state.legacyYear = Number(journalName.match(/^(\d{4})\s/)?.[1]) || workspaceConfig_().year;
    state.legacyStatuses = dashboard.getRange(FINANCE.layout.dashboard.firstMonthRow,
      FINANCE.layout.dashboard.statusColumn, 12, 1).getDisplayValues().flat();
    store.setProperty(key, JSON.stringify(state));
  }
  const monthSheet = automaticStorage_(book, FINANCE.monthReviewSheet, ["Year", "Month", "Status"]);
  if (!monthStorage) {
    if (monthSheet.getMaxColumns() > 3) monthSheet.deleteColumns(4, monthSheet.getMaxColumns() - 3);
    if (monthSheet.getMaxRows() > 250) monthSheet.deleteRows(251, monthSheet.getMaxRows() - 250);
    monthSheet.setFrozenRows(1);
  }
  const existing = monthReviewRows_(book);
  (state.legacyStatuses || []).forEach((status, month) => {
    if (FINANCE.monthStatuses.includes(status) && !existing.some(row => Number(row[0]) === state.legacyYear && Number(row[1]) === month + 1)) {
      const row = monthSheet.getLastRow() + 1;
      if (row > monthSheet.getMaxRows()) monthSheet.insertRowsAfter(monthSheet.getMaxRows(), 250);
      monthSheet.getRange(row, 1, 1, 2).setValues([[state.legacyYear, month + 1]]);
      literal_(monthSheet.getRange(row, 3), status);
    }
  });
  const names = new Map(plans.map(plan => [plan.sheet.getName(), plan.name]));
  for (const plan of plans) if (plan.sheet.getName() !== plan.name) plan.sheet.setName(plan.name);
  const dateRule = SpreadsheetApp.newDataValidation().requireDateBetween(
    new Date(Date.UTC(1900, 0, 1)), new Date(Date.UTC(9999, 11, 31))).setAllowInvalid(false).build();
  const capacities = new Map();
  Object.keys(FINANCE.sheets).forEach(type => {
    const sheet = sheet_(book, type);
    if (sheet.getMaxColumns() < journalWidth_()) sheet.insertColumnsAfter(sheet.getMaxColumns(), journalWidth_() - sheet.getMaxColumns());
    sheet.getRange(c.firstDataRow, c.date, sheet.getMaxRows() - c.firstDataRow + 1, 1).setDataValidation(dateRule);
    refreshDateArrays_(sheet);
    installDuplicateArray_(sheet);
    capacities.set(sheetName_(FINANCE.sheets[type]), { before: sheet.getMaxRows(), after: sheet.getMaxRows() });
  });
  const dashboardName = sheetName_(FINANCE.dashboardSheet).replace(/'/g, "''");
  for (const plan of plans.filter(plan => !Object.values(FINANCE.sheets).map(sheetName_).includes(plan.name))) {
    const sheet = plan.sheet;
    const block = sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns());
    const formulas = block.getFormulas();
    formulas.forEach((row, r) => row.forEach((formula, col) => {
      if (!formula) return;
      // Only formula references and DATE's year argument change; quoted user text is untouched.
      let next = formula.replace(/"(?:[^"]|"")*"|'((?:[^']|'')+)'!/g, (match, name) =>
        name && names.has(name.replace(/''/g, "'")) ? "'" + names.get(name.replace(/''/g, "'")).replace(/'/g, "''") + "'!" : match);
      next = next.replace(/"(?:[^"]|"")*"|DATE\(\s*(?:\d{4}|\{year\})\s*,/gi, match => match.startsWith('"') ? match :
        "DATE(YEAR('" + dashboardName + "'!$B$3),");
      next = boundJournalFormula_(next, capacities);
      if (next !== formula) sheet.getRange(r + 1, col + 1).setFormula(next);
    }));
    const titleCell = sheet.getRange(1, 1), title = titleCell.getValues()[0][0];
    if (titleCell.getFormula().includes("'Start here'!$B$16")) literal_(titleCell, plan.name);
    else if (typeof title === "string" && /^(?:\d{4}|\{year\})\s/.test(title))
      literal_(titleCell, title.replace(/^(?:\d{4}|\{year\})\s+/, ""));
  }
  const monthSelector = dashboard.getRange(3, 2), selectedMonth = monthSelector.getValues()[0][0];
  // Legacy B3 can point at A12; make its current date independent before A12 starts reading B3.
  if (monthSelector.getFormula() || !selectedMonth)
    monthSelector.setValue(selectedMonth instanceof Date || typeof selectedMonth === "number" ? selectedMonth :
      dateSerial_(currentWorkbookYear_(book) + "-01-01")).setNumberFormat(c.dateFormat);
  dashboard.getRange(3, 2).setDataValidation(dateRule);
  dashboard.getRange(12, 1, 12, 1).setFormulas(Array.from({ length: 12 }, (_, month) => ["=DATE(YEAR($B$3)," + (month + 1) + ",1)"]));
  installMonthReviewFormulas_(book);
  const guide = book.getSheetByName(FINANCE.workbookYear.sheet);
  if (guide) {
    literal_(guide.getRange(FINANCE.workbookYear.row, FINANCE.workbookYear.labelColumn), "Workbook format");
    literal_(guide.getRange(FINANCE.workbookYear.row, FINANCE.workbookYear.yearColumn), "Multi-year");
    if (guide.getRange(7, 1).getValues()[0][0] === "5 · Connect")
      literal_(guide.getRange(7, 2), "Copy YOUR sheet URL into Welcome to Kashlo, then validate and connect. One workbook supports every year.");
    if (guide.getRange(12, 1).getValues()[0][0] === "One year per workbook") {
      literal_(guide.getRange(12, 1), "One workbook, every year");
      literal_(guide.getRange(12, 2), "Keep recording in this workbook. Use the app year selector to view each year's totals and review status. Saved choices and schedules are shared.");
    }
    if (guide.getRange(17, 1).getValues()[0][0] === "New year")
      literal_(guide.getRange(17, 2), "Keep the same workbook and private app. Automatic schedules continue into the new year unless paused or ended.");
  }
  SpreadsheetApp.flush();
  state.complete = true;
  delete state.legacyStatuses;
  store.setProperty(key, JSON.stringify(state));
}
function monthReviewRows_(book) {
  const sheet = book.getSheetByName(FINANCE.monthReviewSheet);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues();
}
function monthStatuses_(book, year) {
  const statuses = Array(12).fill("Not started"), seen = new Set();
  for (const row of monthReviewRows_(book)) {
    const month = Number(row[1]);
    if (Number(row[0]) === year && month >= 1 && month <= 12 && Number.isInteger(month) &&
      !seen.has(month) && FINANCE.monthStatuses.includes(row[2])) {
      statuses[month - 1] = row[2]; seen.add(month);
    }
  }
  return statuses;
}
function installMonthReviewFormulas_(book) {
  const sheet = requiredSheet_(book, FINANCE.dashboardSheet), last = book.getSheetByName(FINANCE.monthReviewSheet).getMaxRows();
  const name = FINANCE.monthReviewSheet.replace(/'/g, "''"), ref = col => "'" + name + "'!$" + col + "$2:$" + col + "$" + last;
  sheet.getRange(12, 6, 12, 1).setFormulas(Array.from({ length: 12 }, (_, i) =>
    ['=IFNA(INDEX(FILTER(' + ref("C") + ',' + ref("A") + '=YEAR(A' + (12 + i) + '),' + ref("B") + '=MONTH(A' + (12 + i) + ')),1),"Not started")']));
}
function writeMonthStatus_(book, year, month, status) {
  const sheet = book.getSheetByName(FINANCE.monthReviewSheet), values = monthReviewRows_(book);
  const matches = values.flatMap((value, index) => Number(value[0]) === year && Number(value[1]) === month ? [index + 2] : []);
  if (matches.length > 1) throw new Error("Duplicate month review records. Keep one record for this year and month in Month Review.");
  const row = matches[0] || sheet.getLastRow() + 1;
  if (row > sheet.getMaxRows()) { sheet.insertRowsAfter(sheet.getMaxRows(), 250); installMonthReviewFormulas_(book); }
  sheet.getRange(row, 1, 1, 2).setValues([[year, month]]);
  literal_(sheet.getRange(row, 3), status);
}
// Resolve a supported journal type and fail clearly if its worksheet is missing.
function sheet_(book, type) {
  // Check own keys so inherited object properties cannot be used as journal names.
  if (!Object.prototype.hasOwnProperty.call(workspaceConfig_().sheets, type))
    throw new Error("Unknown journal.");
  return requiredSheet_(book, workspaceConfig_().sheets[type]);
}
// Store user-supplied text as a rich-text value rather than a spreadsheet formula.
// String conversion gives descriptions, categories, notes, and status cells a text value.
function literal_(range, value) {
  range.setRichTextValue(
    SpreadsheetApp.newRichTextValue().setText(String(value)).build(),
  );
}
// Read a one-based worksheet column below its header, using visible cell text.
// Flatten the rows, trim spaces, discard blanks, and preserve each distinct option once.
// This uses all prepared rows, not just the last populated row.
function options_(sheet, column, rows) {
  // Reuse a caller's lookup read when multiple lists share the same sheet.
  const values = rows
    ? rows.map((row) => row[column - 1])
    : sheet
        .getRange(
          workspaceConfig_().layout.lookup.firstDataRow,
          column,
          sheet.getMaxRows() -
            workspaceConfig_().layout.lookup.firstDataRow +
            1,
          1,
        )
        .getDisplayValues()
        .flat();
  return [...new Set(values.map((s) => s.trim()).filter(Boolean))];
}
// Normalize descriptions for case-insensitive matching, ignoring surrounding spaces.
function normalized_(value) {
  return String(value || "")
    .trim()
    .toLowerCase();
}
// Convert a sheet date into the YYYY-MM-DD string sent to the browser.
// Date objects use the workbook time zone. Numeric dates use the spreadsheet serial-date
// base of 30 December 1899 and UTC arithmetic; unsupported or invalid values return an empty string.
function dateString_(date, zone, cache) {
  const isDate = date instanceof Date;
  if (
    isDate
      ? isNaN(date.getTime())
      : typeof date !== "number" || !isFinite(date) || date <= 0
  )
    return "";
  // The optional cache belongs to one snapshot and one time zone, never another request.
  const key = isDate ? "d" + date.getTime() : "n" + date;
  if (cache?.has(key)) return cache.get(key);
  const value = isDate
    ? Utilities.formatDate(date, zone, "yyyy-MM-dd")
    : new Date(Date.UTC(1899, 11, 30) + date * 86400000)
        .toISOString()
        .slice(0, 10);
  cache?.set(key, value);
  return value;
}
// Hash the configured source columns to detect changes before a review write.
// Normalize date values before JSON serialization. Fingerprints cover source and payment fields
// and excludes review fields T:U; the SHA-256 digest uses web-safe Base64.
// Include the worksheet row count so deletion invalidates stale row references,
// even when the next row contains an identical duplicate.
function fingerprint_(row, zone, rowCount, dates) {
  const payload = workspaceConfig_().layout.journal.fingerprintColumns.map(
    (column) => {
      const value = row[column - 1];
      return column === workspaceConfig_().layout.journal.date ||
        value instanceof Date
        ? dateString_(value, zone, dates)
        : value;
    },
  );
  return Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256,
      JSON.stringify({ rowCount, payload }),
    ),
  );
}
// Normalize only comparison text; never rewrite the recorded transaction.
function duplicateText_(value) {
  // Match the worksheet's RE2 \s class and TRIM exactly, including imported text.
  return String(value ?? "")
    .replace(/[ \t\n\f\r]+/g, " ")
    .replace(/^ +| +$/g, "")
    .toLowerCase();
}
// Every journal uses the same day, description, amount, and recorded payment details.
// The worksheet Q flag identifies candidates; Okay only accepts this exact matching group.
function duplicateGroup_(values, type, zone, dates) {
  const c = workspaceConfig_().layout.journal;
  if (!values[c.duplicateIssue - 1]) return "";
  const description = duplicateText_(values[c.description - 1]),
    date = dateString_(values[c.date - 1], zone, dates),
    amount = values[c.amount - 1];
  if (!description || !date || typeof amount !== "number" || !isFinite(amount))
    return "";
  return JSON.stringify([
    type,
    description,
    date,
    amount,
    duplicateText_(values[c.paymentMethod - 1]),
    duplicateText_(values[c.paymentDetail - 1]),
  ]);
}
// Generate the same policy for worksheet column Q. Used for audited migrations/template setup,
// never on each refresh. Bounded ranges avoid scanning entire columns for every prepared row.
function duplicateFormula_(row, lastRow) {
  const c = workspaceConfig_().layout.journal;
  if (
    !Number.isInteger(row) ||
    !Number.isInteger(lastRow) ||
    row < c.firstDataRow ||
    row > lastRow
  )
    throw new Error("Choose a prepared journal row.");
  const column = (number) => {
    let label = "";
    while (number > 0) {
      number--;
      label = String.fromCharCode(65 + (number % 26)) + label;
      number = Math.floor(number / 26);
    }
    return label;
  };
  const cell = (number) => "$" + column(number) + row;
  const range = (number) =>
    "$" +
    column(number) +
    "$" +
    c.firstDataRow +
    ":$" +
    column(number) +
    "$" +
    lastRow;
  const text = (ref) =>
    "LOWER(TRIM(REGEXREPLACE(TO_TEXT(" + ref + '),"\\s+"," ")))';
  const comparisons = [
    "N(" + text(range(c.description)) + "=" + text(cell(c.description)) + ")",
    "N(ISNUMBER(" + range(c.amount) + "))",
    "N(" + range(c.amount) + "=" + cell(c.amount) + ")",
    "N(ISNUMBER(" + range(c.date) + "))",
    "N(IFERROR(INT(" + range(c.date) + "),-1)=INT(" + cell(c.date) + "))",
    "N(" +
      text(range(c.paymentMethod)) +
      "=" +
      text(cell(c.paymentMethod)) +
      ")",
    "N(" +
      text(range(c.paymentDetail)) +
      "=" +
      text(cell(c.paymentDetail)) +
      ")",
  ];
  return (
    "=IF(OR(" +
    text(cell(c.description)) +
    '="",NOT(ISNUMBER(' +
    cell(c.amount) +
    ")),NOT(ISNUMBER(" +
    cell(c.date) +
    '))),"",IF(SUMPRODUCT(ARRAYFORMULA(' +
    comparisons.join("*") +
    '))>1,"Possible duplicate",""))'
  );
}

// Sort comparison fields once, compare neighboring records, then restore physical row order.
// One spilling formula avoids repeating full-journal text normalization for every entry.
function duplicateArrayFormula_(lastRow) {
  const c = workspaceConfig_().layout.journal;
  if (!Number.isInteger(lastRow) || lastRow < c.firstDataRow)
    throw new Error("Choose a prepared journal row.");
  const range = (column) => {
    let label = "";
    while (column > 0) {
      column--;
      label = String.fromCharCode(65 + (column % 26)) + label;
      column = Math.floor(column / 26);
    }
    return "$" + label + "$" + c.firstDataRow + ":$" + label + "$" + lastRow;
  };
  const text = (ref) =>
    "ARRAYFORMULA(LOWER(TRIM(REGEXREPLACE(TO_TEXT(" + ref + '),"\\s+"," "))))';
  const amount = range(c.amount),
    date = range(c.date);
  const size = lastRow - c.firstDataRow + 1;
  if (size === 1) return '=LET(descriptions,"",IF(TRUE,"",""))';
  const comparisons = [1, 2, 3, 4, 5].map(
    (column) =>
      "(CHOOSECOLS(earlier," + column + ")=CHOOSECOLS(later," + column + "))",
  );
  return (
    "=LET(descriptions," +
    text(range(c.description)) +
    ",sourceAmounts," +
    amount +
    ",sourceDates," +
    date +
    ",validAmounts,ARRAYFORMULA(ISNUMBER(sourceAmounts)),validDates,ARRAYFORMULA(ISNUMBER(sourceDates))," +
    "amounts,ARRAYFORMULA(IF(validAmounts,sourceAmounts,0)),days,ARRAYFORMULA(IFERROR(INT(sourceDates),0)),methods," +
    text(range(c.paymentMethod)) +
    ",details," +
    text(range(c.paymentDetail)) +
    ',valid,ARRAYFORMULA((descriptions<>"")*validAmounts*validDates),' +
    "ordered,SORT(HSTACK(descriptions,amounts,days,methods,details,SEQUENCE(ROWS(descriptions)),valid),1,TRUE,2,TRUE,3,TRUE,4,TRUE,5,TRUE)," +
    "earlier,CHOOSEROWS(ordered,SEQUENCE(" +
    (size - 1) +
    "))," +
    "later,CHOOSEROWS(ordered,SEQUENCE(" +
    (size - 1) +
    ",1,2))," +
    "matches,ARRAYFORMULA(CHOOSECOLS(earlier,7)*CHOOSECOLS(later,7)*" +
    comparisons.join("*") +
    ")," +
    'flags,ARRAYFORMULA(IF(VSTACK(0,matches)+VSTACK(matches,0)>0,"Possible duplicate","")),' +
    "CHOOSECOLS(SORT(HSTACK(CHOOSECOLS(ordered,6),flags),1,TRUE),2))"
  );
}

function installDuplicateArray_(sheet) {
  const c = workspaceConfig_().layout.journal;
  const lastRow = sheet.getMaxRows();
  const formula = duplicateArrayFormula_(lastRow);
  const anchor = sheet.getRange(c.firstDataRow, c.duplicateIssue);
  if (anchor.getFormula() === formula) return;
  const range = sheet.getRange(
    c.firstDataRow,
    c.duplicateIssue,
    lastRow - c.firstDataRow + 1,
    1,
  );
  // Q is a generated check column; decisions and notes in T:U are never cleared.
  range.clearContent();
  anchor.setFormula(formula);
}

function refreshDateArrays_(sheet, restore = []) {
  const c = workspaceConfig_().layout.journal;
  const dates = sheet
    .getRange(
      c.firstDataRow,
      c.date,
      sheet.getMaxRows() - c.firstDataRow + 1,
      1,
    )
    .getA1Notation();
  for (const [part, column] of Object.entries(c.dateDerived || {})) {
    const anchor = sheet.getRange(c.firstDataRow, column),
      current = anchor.getFormula();
    if (!restore.includes(column) && !/ARRAYFORMULA/i.test(current)) continue;
    const expected =
      "=ARRAYFORMULA(IF(" +
      dates +
      '="","",' +
      part.toUpperCase() +
      "(" +
      dates +
      ")))";
    if (current !== expected) anchor.setFormula(expected);
  }
}

// copyTo uses the destination's top-left cell; autofill explicitly extends the formula below it.
function fillJournalFormula_(source, sheet, column, start, count) {
  const first = sheet.getRange(start, column);
  source.copyTo(first, SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
  if (count > 1)
    first.autoFill(
      sheet.getRange(start, column, count, 1),
      SpreadsheetApp.AutoFillSeries.DEFAULT_SERIES,
    );
}

// Expand only when the next entry needs space. Never copy transaction values or review decisions.
function ensureJournalCapacity_(sheet, row, book) {
  const before = sheet.getMaxRows();
  if (row <= before) return;
  const c = workspaceConfig_().layout.journal;
  const batch = workspaceConfig_().limits.journalGrowthRows || 250;
  const count = Math.max(batch, row - before);
  sheet.insertRowsAfter(before, count);
  const target = sheet.getRange(before + 1, 1, count, journalWidth_());
  const exemplar = sheet.getRange(before, 1, 1, journalWidth_());
  exemplar.copyFormatToRange(
    sheet,
    1,
    journalWidth_(),
    before + 1,
    before + count,
  );
  const validation = exemplar.getDataValidations()[0];
  target.setDataValidations(
    Array.from({ length: count }, () => validation.slice()),
  );
  // Category cells can be manually overridden, so find an actual formula instead of copying a value.
  for (const column of [c.category, ...c.otherIssues]) {
    const formulas = sheet
      .getRange(c.firstDataRow, column, before - c.firstDataRow + 1, 1)
      .getFormulas();
    const source = formulas.findIndex(
      ([formula]) => formula && !/ARRAYFORMULA/i.test(formula),
    );
    if (source >= 0)
      fillJournalFormula_(
        sheet.getRange(c.firstDataRow + source, column),
        sheet,
        column,
        before + 1,
        count,
      );
    else if (
      c.otherIssues.indexOf(column) >= 0 &&
      c.otherIssues.indexOf(column) < 2
    ) {
      const ref = (number) =>
        sheet.getRange(before + 1, number).getA1Notation();
      const used =
        "OR(" +
        [c.description, c.amount, c.date]
          .map((number) => ref(number) + '<>""')
          .join(",") +
        ")";
      const formula =
        c.otherIssues.indexOf(column) === 0
          ? "=IF(AND(" +
            used +
            ",IFERROR(LEN(" +
            ref(c.category) +
            ')=0,TRUE)),"Missing category","")'
          : "=IF(AND(" +
            used +
            ",OR(" +
            ref(c.description) +
            '="",NOT(ISNUMBER(' +
            ref(c.amount) +
            ")),NOT(ISNUMBER(" +
            ref(c.date) +
            ')))),"Incomplete entry","")';
      sheet.getRange(before + 1, column).setFormula(formula);
      if (count > 1)
        sheet
          .getRange(before + 1, column)
          .autoFill(
            sheet.getRange(before + 1, column, count, 1),
            SpreadsheetApp.AutoFillSeries.DEFAULT_SERIES,
          );
    }
  }
  // Support both existing spilling columns and older per-row date formulas.
  for (const [part, column] of Object.entries(c.dateDerived || {})) {
    if (
      /ARRAYFORMULA/i.test(sheet.getRange(c.firstDataRow, column).getFormula())
    )
      continue;
    const date = sheet.getRange(before + 1, c.date).getA1Notation();
    sheet
      .getRange(before + 1, column)
      .setFormula(
        "=IF(" + date + '="","",' + part.toUpperCase() + "(" + date + "))",
      );
    if (count > 1)
      sheet
        .getRange(before + 1, column)
        .autoFill(
          sheet.getRange(before + 1, column, count, 1),
          SpreadsheetApp.AutoFillSeries.DEFAULT_SERIES,
        );
  }
  refreshDateArrays_(sheet);
  installDuplicateArray_(sheet);
  if (book) {
    ensureReviewCapacity_(book);
    refreshWorkbookFormulaRanges_(book, sheet, before);
  }
}

// Rewrite only quoted journal references, never quoted text or deliberate subranges.
// `before` identifies the previous capacity; already-updated and unrelated bounds stay intact.
function boundJournalFormula_(formula, capacities) {
  return formula.replace(
    /"(?:[^"]|"")*"|'((?:[^']|'')+)'!(\$?[A-Z]+)(\$?\d+):(\$?[A-Z]+)(\$?\d+)?/gi,
    (match, quotedName, firstColumn, firstRow, lastColumn, lastRow) => {
      if (!quotedName) return match;
      const capacity = capacities.get(quotedName.replace(/''/g, "'"));
      if (
        !capacity ||
        (lastRow && Number(lastRow.replace("$", "")) !== capacity.before)
      )
        return match;
      if (Number(firstRow.replace("$", "")) > capacity.after) return match;
      const absolute = lastRow
        ? lastRow.startsWith("$")
        : firstRow.startsWith("$");
      return (
        "'" +
        quotedName +
        "'!" +
        firstColumn +
        firstRow +
        ":" +
        lastColumn +
        (absolute ? "$" : "") +
        capacity.after
      );
    },
  );
}
// Capacity growth is the only caller. Ordinary reads, edits, and reviews do not
// scan or rewrite dashboard formulas. Blank cells and manual values are never replaced.
function refreshWorkbookFormulaRanges_(book, grownSheet, previousRows) {
  const config = workspaceConfig_(),
    capacities = new Map();
  Object.keys(config.sheets).forEach((type) => {
    const journal = sheet_(book, type),
      after = journal.getMaxRows();
    capacities.set(sheetName_(config.sheets[type]), {
      before: journal === grownSheet ? previousRows : after,
      after,
    });
  });
  for (const [key, addresses] of Object.entries(config.formulaRanges || {})) {
    const name = config[key + "Sheet"];
    if (!name) continue;
    const sheet = book.getSheetByName(sheetName_(name));
    if (!sheet) continue;
    for (const address of addresses) {
      const range = sheet.getRange(address),
        formulas = range.getFormulas();
      const firstRow = range.getRow(),
        firstColumn = range.getColumn();
      formulas.forEach((row, offset) => {
        let start = -1,
          updates = [];
        const flush = () => {
          if (start >= 0)
            sheet
              .getRange(
                firstRow + offset,
                firstColumn + start,
                1,
                updates.length,
              )
              .setFormulas([updates]);
          start = -1;
          updates = [];
        };
        row.forEach((formula, column) => {
          const updated = formula
            ? boundJournalFormula_(formula, capacities)
            : formula;
          if (updated === formula) {
            flush();
            return;
          }
          if (start < 0) start = column;
          updates.push(updated);
        });
        flush();
      });
    }
  }
}

// The optional native review sheet must also have room for every possible flagged entry.
function ensureReviewCapacity_(book) {
  const config = workspaceConfig_();
  if (!config.reviewSheet) return;
  const review = book.getSheetByName(sheetName_(config.reviewSheet));
  if (!review) return;
  const needed =
    4 +
    Object.keys(config.sheets).reduce(
      (total, type) =>
        total +
        Math.max(
          0,
          sheet_(book, type).getMaxRows() -
            config.layout.journal.firstDataRow +
            1,
        ),
      0,
    );
  const before = review.getMaxRows();
  if (needed <= before) return;
  review.insertRowsAfter(before, needed - before);
  review
    .getRange(before, 1, 1, review.getMaxColumns())
    .copyFormatToRange(review, 1, review.getMaxColumns(), before + 1, needed);
  const links = review.getRange(5, 8),
    formula = links.getFormula();
  if (/^=MAP\(A5:A\d+,G5:G\d+,/i.test(formula))
    links.setFormula(
      formula
        .replace(/A5:A\d+/g, "A5:A" + needed)
        .replace(/G5:G\d+/g, "G5:G" + needed),
    );
}

// Missing labels must reach Review even when a workbook's check formulas are absent.
function missingLabelIssues_(values) {
  const c = workspaceConfig_().layout.journal, issues = [];
  if (!String(values[c.description - 1] || "").trim()) issues.push("Missing description");
  if (!String(values[c.category - 1] || "").trim()) issues.push("Missing category");
  return issues;
}
// Initial load and refresh also process due schedules and initialize missing metadata records.
// Return transactions, review issues, dropdown options, mappings, month statuses, and the sheet URL.
// Sheet column numbers are one-based; arrays returned by getValues are zero-based.
function getData(input = {}) {
  authorize_();
  if (!input || typeof input !== "object" || Array.isArray(input)) throw new Error("Choose a valid year.");
  if (input.year !== undefined) checkedYear_(input.year);
  const lock = LockService.getScriptLock();
  lock.waitLock(FINANCE.limits.writeLockTimeoutMs);
  try {
    workspaceConfigCache_ = null;
    const automaticErrors = workspaceConfig_().spreadsheetId ? processAutomaticEntries_(book_()) : [];
    return { ...dataSnapshot_(input.year), automaticErrors };
  } finally {
    lock.releaseLock();
  }
}
function dataSnapshot_(requestedYear) {
  if (!workspaceConfig_().spreadsheetId)
    return { setupRequired: true, profile: getWorkspaceSettings() };
  const book = book_(),
    zone = book.getSpreadsheetTimeZone(),
    today = Utilities.formatDate(new Date(), zone, "yyyy-MM-dd"),
    currentYear = Number(today.slice(0, 4)),
    configuredYears = workspaceRecord_()?.reportingYears,
    preferredYear = checkedYear_(requestedYear ?? currentYear),
    selectedYear = configuredYears && !configuredYears.includes(preferredYear)
      ? (configuredYears.includes(currentYear) ? currentYear : configuredYears[configuredYears.length - 1]) : preferredYear,
    transactions = [],
    dates = new Map(),
    columns = workspaceConfig_().layout.journal;
  const paymentRecords = ensurePaymentStorage_(book),
    paymentMethods = paymentMethods_(book);
  ensureReviewCapacity_(book);
  // Read through payment details below the header of each journal, including formula-prepared rows.
  Object.keys(workspaceConfig_().sheets).forEach((type) => {
    const sheet = sheet_(book, type),
      rowCount = sheet.getMaxRows(),
      rows = sheet
        .getRange(
          columns.firstDataRow,
          1,
          rowCount - columns.firstDataRow + 1,
          journalWidth_(),
        )
        .getValues();
    rows.forEach((r, index) => {
      const date = dateString_(r[columns.date - 1], zone, dates);
      // Ignore rows with no description in B, no amount in C, and no usable date in F.
      if (!r[columns.description - 1] && r[columns.amount - 1] === "" && !date)
        return;
      if (date && Number(date.slice(0, 4)) !== selectedYear) {
        transactions.push({ type, date, amount: typeof r[columns.amount - 1] === "number" ? r[columns.amount - 1] : null,
          trip: type === "expense" ? String(r[columns.trip - 1] || "") : "" });
        return; // Historical years need aggregate fields, not browser fingerprints or review payloads.
      }
      // Review columns: Q = duplicate check, R and S = other sheet checks,
      // T = review decision, U = review note. An Okay decision suppresses only the Q issue.
      const decision = String(r[columns.decision - 1] || ""),
        issues = [];
      if (r[columns.duplicateIssue - 1] && decision !== "Okay")
        issues.push(String(r[columns.duplicateIssue - 1]));
      if (String(r[columns.reviewNote - 1] || "").startsWith("Automatic entry:") && decision !== "Okay")
        issues.push("Automatic entry awaiting review");
      if (String(r[columns.reviewNote - 1] || "").startsWith("Gmail import:") && decision !== "Okay")
        issues.push("Gmail import awaiting review");
      const missing = missingLabelIssues_(r);
      missing.forEach(issue => { if (!issues.includes(issue)) issues.push(issue); });
      columns.otherIssues.forEach((column) => {
        const issue = String(r[column - 1] || "");
        const descriptionExplainsIncomplete = issue === "Incomplete entry" && missing.includes("Missing description") &&
          typeof r[columns.amount - 1] === "number" && !!date;
        if (issue && !descriptionExplainsIncomplete && !issues.includes(issue)) issues.push(issue);
      });
      // Keep the physical sheet row for later review updates. Read B/C/F/G/H as
      //  description/amount/date/category/notes; read trip I only for expenses.
      //  Non-numeric amounts become null, and blank review decisions are shown as Pending.
      transactions.push({
        type,
        row: index + columns.firstDataRow,
        description: String(r[columns.description - 1] || ""),
        amount:
          typeof r[columns.amount - 1] === "number"
            ? r[columns.amount - 1]
            : null,
        date,
        category: String(r[columns.category - 1] || ""),
        notes: String(r[columns.notes - 1] || ""),
        trip: type === "expense" ? String(r[columns.trip - 1] || "") : "",
        paymentMethod: String(r[columns.paymentMethod - 1] || ""),
        paymentDetail: String(r[columns.paymentDetail - 1] || ""),
        issues,
        decision: decision || "Pending",
        reviewNote: String(r[columns.reviewNote - 1] || ""),
        fingerprint: fingerprint_(r, zone, rowCount, dates),
        duplicateGroup: duplicateGroup_(r, type, zone, dates),
      });
    });
  });
  // Lookup worksheets provide description/category pairs in A:B and category choices in D.
  const mapping = requiredSheet_(book, workspaceConfig_().lookupSheets.expense),
    incomeMapping = requiredSheet_(
      book,
      workspaceConfig_().lookupSheets.income,
    ),
    investmentMapping = requiredSheet_(
      book,
      workspaceConfig_().lookupSheets.investment,
    );
  const mappings = {},
    lookupRows = new Map(),
    lookupColumns = workspaceConfig_().layout.lookup;
  // Each journal has independent reusable descriptions and categories.
  [
    ["expense", mapping],
    ["income", incomeMapping],
    ["investment", investmentMapping],
  ].forEach(([type, sheet]) => {
    const width = Math.max(
      lookupColumns.description,
      lookupColumns.category,
      lookupColumns.categoryOptions,
      type === "expense" ? lookupColumns.trips : 0,
    );
    const rows = sheet
      .getRange(
        lookupColumns.firstDataRow,
        1,
        sheet.getMaxRows() - lookupColumns.firstDataRow + 1,
        width,
      )
      .getDisplayValues();
    lookupRows.set(sheet, rows);
    mappings[type] = rows
      .filter(
        (r) =>
          r[lookupColumns.description - 1].trim(),
      )
      .map((r) => ({
        description: r[lookupColumns.description - 1].trim(),
        category: r[lookupColumns.category - 1].trim(),
      }));
  });
  // Month review decisions are explicit, keyed by year and month in one shared table.
  // Expense group status and totals span every year.
  const groups = options_(mapping, workspaceConfig_().layout.lookup.trips, lookupRows.get(mapping));
  const groupStatuses = groupStatuses_(book, groups, transactions);
  const years = new Set([selectedYear, currentYear]), lifetimeGroups = {};
  let groupedTotal = 0, ungroupedTotal = 0, previousDecemberExpense = 0;
  for (const entry of transactions) {
    if (entry.date) years.add(Number(entry.date.slice(0, 4)));
    if (entry.type !== "expense") continue;
    const amount = Number(entry.amount) || 0;
    if (entry.date?.startsWith((selectedYear - 1) + "-12")) previousDecemberExpense += amount;
    if (!entry.trip) { ungroupedTotal += amount; continue; }
    groupedTotal += amount;
    if (!Object.prototype.hasOwnProperty.call(lifetimeGroups, entry.trip))
      Object.defineProperty(lifetimeGroups, entry.trip, { value: { count: 0, amount: 0 }, enumerable: true });
    lifetimeGroups[entry.trip].count++;
    lifetimeGroups[entry.trip].amount += amount;
  }
  const visibleTransactions = transactions.filter(entry => !entry.date || Number(entry.date.slice(0, 4)) === selectedYear);

  return {
    workspaceRevision: workspaceRecord_()?.revision || 0,
    year: selectedYear,
    years: [...(configuredYears || years)].filter(year => Number.isInteger(year) && year >= 1900 && year <= 9999).sort((a, b) => b - a),
    lifetimeGroups, previousDecemberExpense, groupLifetimeTotals: { grouped: groupedTotal, ungrouped: ungroupedTotal },
    config: { ...clientConfig_(zone, selectedYear, today), paymentMethods },
    updatedAt: new Date().toISOString(),
    transactions: visibleTransactions,
    categories: {
      expense: options_(
        mapping,
        workspaceConfig_().layout.lookup.categoryOptions,
        lookupRows.get(mapping),
      ),
      income: options_(
        incomeMapping,
        workspaceConfig_().layout.lookup.categoryOptions,
        lookupRows.get(incomeMapping),
      ),
      investment: lookupCategories_(investmentMapping, "investment", lookupRows.get(investmentMapping)),
    },
    mappings,
    transactionFormOptions: transactionFormOptions_(),
    savedAmounts: savedAmounts_(book),
    automaticEntries: automaticEntries_(book).filter(entry => !entry.deleted),
    gmailImports: gmailSnapshot_(book),
    paymentOptions: paymentOptions_(book, paymentMethods, paymentRecords),
    paymentAccountDetails: paymentAccountDetails_(paymentRecords),
    trips: groups,
    groupStatuses,
    monthStatus: monthStatuses_(book, selectedYear),
    sheetUrl: book.getUrl(),
  };
}

// Validate a real calendar date from 1900–9999 and convert it to a numeric sheet date.
// The component round trip rejects impossible dates such as 31 February instead of accepting Date rollover.
function dateSerial_(text) {
  if (
    typeof text !== "string" ||
    !/^\d{4}-\d{2}-\d{2}$/.test(text) ||
    Number(text.slice(0, 4)) < 1900 || Number(text.slice(0, 4)) > 9999
  )
    throw new Error("Choose a valid date from 1900 to 9999.");
  const [y, m, d] = text.split("-").map(Number),
    value = new Date(Date.UTC(y, m - 1, d));
  if (
    value.getUTCFullYear() !== y ||
    value.getUTCMonth() !== m - 1 ||
    value.getUTCDate() !== d
  )
    throw new Error("Invalid date.");
  return (value.getTime() - Date.UTC(1899, 11, 30)) / 86400000;
}
// Validate the client submission token and namespace its persistent retry record.
function requestId_(id) {
  if (typeof id !== "string" || !/^[a-zA-Z0-9_-]{12,100}$/.test(id))
    throw new Error("Invalid submission. Refresh and try again.");
  return "request:" + id;
}
// Common wrapper for all writes: authorize, serialize script writes, and record submission IDs.
// A completed request returns its saved result on retry. A started request is blocked from replay
// because it may have partially written. This is retry protection, not a transaction rollback.
function withWrite_(requestId, action, prepare) {
  authorize_();
  const key = requestId_(requestId),
    lock = LockService.getScriptLock();
  // Wait for another script write using the configured timeout; direct sheet edits do not use this lock.
  lock.waitLock(workspaceConfig_().limits.writeLockTimeoutMs);
  try {
    const properties = PropertiesService.getScriptProperties(),
      previous = properties.getProperty(key);
    // Look up the submission before running its action, so the same request does not write twice.
    if (previous) {
      const record = JSON.parse(previous);
      if (record.status === "success") return record.result;
      throw new Error(
        "This submission may already have started. Refresh and check the sheet before creating a new submission.",
      );
    }
    // Optional read-only validation runs under the lock, after receipt lookup but
    // before marking a write as started. Invalid fields can be corrected using the
    // same submission ID. Once action starts, any failure still blocks replay.
    const prepared = prepare ? prepare() : undefined;
    // Persist the started marker before calling action; failures leave it in place for inspection on retry.
    properties.setProperty(
      key,
      JSON.stringify({ at: Date.now(), status: "started" }),
    );
    const result = action(prepared);
    // Apply pending spreadsheet changes before recording the successful response.
    SpreadsheetApp.flush();
    properties.setProperty(
      key,
      JSON.stringify({ at: Date.now(), status: "success", result }),
    );
    // Retain retry protection for the configured number of days.
    const all = properties.getProperties();
    Object.keys(all)
      .filter((k) => k.startsWith("request:"))
      .forEach((k) => {
        // Remove old retry records; malformed records are ignored by this cleanup loop.
        try {
          if (
            JSON.parse(all[k]).at <
            Date.now() - workspaceConfig_().limits.retryRetentionDays * 86400000
          )
            properties.deleteProperty(k);
        } catch (e) {}
      });
    return result;
    // Release the script lock on both success and failure; completed cell writes are not undone.
  } finally {
    lock.releaseLock();
  }
}

// A reusable description belongs to one journal, independent of casing or edge spaces.
function otherDescriptionJournal_(book, type, name) {
  const key = normalized_(name), c = workspaceConfig_().layout.lookup;
  return Object.keys(workspaceConfig_().lookupSheets).find(journal => journal !== type &&
    mappingRows_(requiredSheet_(book, workspaceConfig_().lookupSheets[journal]))
      .some(row => normalized_(row[c.description - 1]) === key));
}
function assertDescriptionJournal_(book, type, name) {
  const journal = otherDescriptionJournal_(book, type, name);
  if (journal) throw new Error('This description already belongs to ' +
    ({expense:'Expenses',income:'Income',investment:'Investments'})[journal] +
    '. Choose a different description or use that journal.');
}

// Share the same validation for new entries and corrections. No cells are changed here.
function transactionValues_(book, input, recordedDescription = null, recordedGroup = "", requireSavedDescription = false) {
  let description = String(input.description || "").trim();
  const amount = Number(input.amount),
    date = dateSerial_(input.date),
    notes = String(input.notes || "");
  // Require a description and enforce the configured length and amount limits.
  if (
    !description ||
    description.length > workspaceConfig_().limits.descriptionLength
  )
    throw new Error(
      "Enter a description, up to " +
        workspaceConfig_().limits.descriptionLength +
        " characters.",
    );
  if (
    !isFinite(amount) ||
    amount <= 0 ||
    amount > workspaceConfig_().limits.maximumAmount
  )
    throw new Error(
      "Enter a positive amount greater than 0 and within the allowed limit.",
    );
  if (notes.length > workspaceConfig_().limits.noteLength)
    throw new Error(
      "Notes must be at most " +
        workspaceConfig_().limits.noteLength +
        " characters.",
    );
  // Keep expense, income, and investment descriptions in separate lookup lists.
  const lookup = requiredSheet_(
    book,
    workspaceConfig_().lookupSheets[input.type],
  );
  const lookupColumns = workspaceConfig_().layout.lookup;
  const mappings = mappingRows_(lookup, [
    lookupColumns.categoryOptions,
    ...(input.type === "expense" ? [lookupColumns.trips] : []),
  ]);
  const allowed = lookupCategories_(lookup, input.type, mappings);
  // Find an existing description without regard to case or surrounding spaces.
  const match = mappings.find(
    (r) =>
      normalized_(r[lookupColumns.description - 1]) ===
      normalized_(description),
  );
  const otherJournal = !match && otherDescriptionJournal_(book, input.type, description);
  // Historical labels can survive a correction/move, but must not create a second mapping.
  if (otherJournal && normalized_(recordedDescription) !== normalized_(description))
    assertDescriptionJournal_(book, input.type, description);
  if (requireSavedDescription && !match)
    throw new Error("Choose a saved description. Add new descriptions in Manage → Descriptions first.");
  if (match) description = String(match[lookupColumns.description - 1]).trim();
  // Removed master choices may be retained only on the same existing transaction.
  const category = String(input.category ||
    (match && match[lookupColumns.category - 1]) ||
    (input.type === "investment" ? allowed[0] : "") || "").trim();
  if (!allowed.includes(category)) {
    const current = input.row && input.fingerprint && checkedTransaction_(book, input);
    if (!current || current.sheet.getRange(current.row, workspaceConfig_().layout.journal.category)
      .getDisplayValues()[0][0] !== category)
      throw new Error("Choose a valid category.");
  }
  // The legacy trip field stores any expense group, including events and projects.
  let trip = input.type === "expense" ? String(input.trip || "").trim() : "";
  if (trip && !options_(lookup, lookupColumns.trips, mappings).includes(trip))
    throw new Error("Choose an existing expense group, or add one in Manage → Expense groups first.");
  if (trip && groupStatus_(book, trip) === "Completed" && normalized_(trip) !== normalized_(recordedGroup))
    throw new Error("This expense group is completed. Reopen it in Review before adding transactions.");
  const payment = paymentValues_(book, input);
  const aliases =
    input.type === "expense" && !match
      ? book.getSheetByName(workspaceConfig_().legacyItemAliasesSheet)
      : null;
  const legacyDescription =
    !!aliases &&
    options_(aliases, 1).some(
      (name) => normalized_(name) === normalized_(description),
    );
  return {
    ...payment,
    legacyDescription,
    rememberDescription: !otherJournal,
    description,
    amount,
    date,
    notes,
    lookup,
    lookupColumns,
    mappings,
    match,
    category,
    trip,
  };
}

// Write only editable cells; leave date-derived and review-check formulas intact.
function writeTransaction_(sheet, row, values, type) {
  const columns = workspaceConfig_().layout.journal;
  literal_(sheet.getRange(row, columns.description), values.description);
  sheet.getRange(row, columns.amount).setValue(values.amount);
  sheet
    .getRange(row, columns.date)
    .setValue(values.date)
    .setNumberFormat(columns.dateFormat);
  literal_(sheet.getRange(row, columns.category), values.category);
  literal_(sheet.getRange(row, columns.notes), values.notes);
  literal_(sheet.getRange(row, columns.paymentMethod), values.paymentMethod);
  literal_(sheet.getRange(row, columns.paymentDetail), values.paymentDetail);
  if (type === "expense")
    literal_(sheet.getRange(row, columns.trip), values.trip);
}

// Shared append path for new transactions and validated journal moves.
function appendTransaction_(book, sheet, values, type) {
  const columns = workspaceConfig_().layout.journal;
  const { description, category, lookup, lookupColumns, mappings, match } =
    values;
  // Append after the last recorded input, including incomplete native-sheet entries.
  // Formula-only rows and earlier gaps do not determine the append location.
  const inputColumns = [columns.description, columns.amount, columns.date];
  const firstColumn = Math.min(...inputColumns);
  const inputs = sheet
    .getRange(
      columns.firstDataRow,
      firstColumn,
      sheet.getMaxRows() - columns.firstDataRow + 1,
      Math.max(...inputColumns) - firstColumn + 1,
    )
    .getValues();
  let last = columns.firstDataRow - 1;
  for (let i = inputs.length - 1; i >= 0; i--) {
    const values = inputs[i];
    if (
      inputColumns.some((column) =>
        String(values[column - firstColumn] ?? "").trim(),
      )
    ) {
      last = i + columns.firstDataRow;
      break;
    }
  }
  const row = Math.max(last + 1, columns.firstDataRow);
  ensureJournalCapacity_(sheet, row, book);
  writeTransaction_(sheet, row, values, type);
  if (type === "expense") activateExpenseGroup_(book, values.trip);
  // Remember a genuinely new description once for subsequent automatic categorization.
  // Append a new description/category pair to lookup A:B, extending the lookup sheet if necessary.
  if (!match && !values.legacyDescription && values.rememberDescription !== false) {
    let mappingLast = lookupColumns.firstDataRow - 1;
    mappings.forEach((r, i) => {
      if (r[lookupColumns.description - 1].trim())
        mappingLast = i + lookupColumns.firstDataRow;
    });
    if (mappingLast + 1 > lookup.getMaxRows())
      lookup.insertRowsAfter(lookup.getMaxRows(), 1);
    literal_(
      lookup.getRange(mappingLast + 1, lookupColumns.description),
      description,
    );
    literal_(
      lookup.getRange(mappingLast + 1, lookupColumns.category),
      category,
    );
    // Sort the mapping pair only; adjacent category/group lists keep their positions.
    const firstColumn = Math.min(
      lookupColumns.description,
      lookupColumns.category,
    );
    lookup
      .getRange(
        lookupColumns.firstDataRow,
        firstColumn,
        mappingLast + 2 - lookupColumns.firstDataRow,
        Math.abs(lookupColumns.category - lookupColumns.description) + 1,
      )
      .sort([
        { column: lookupColumns.category, ascending: true },
        { column: lookupColumns.description, ascending: true },
      ]);
  }
  // Return the journal and physical row for a successful submission receipt.
  return { ok: true, type, row };
}

// Create an entry in the selected journal without replacing formula columns.
// The input includes requestId, type, description, amount, date, category, notes, and optional trip.
// Validation and writes run inside withWrite_ so duplicate submissions cannot append twice.
function addTransaction(input) {
  if (!input || typeof input !== "object")
    throw new Error("Missing transaction.");
  return withWorkspaceWrite_(
    input,
    ({ book, sheet, values, gmail }) => {
      if (gmail) gmailMark_(gmail.sheet, gmail.record, "Started");
      if (gmail?.combined) return gmailCommitMatch_(book, gmail.context, gmail.combined, values,
        { ...gmail.record, type: input.type, date: input.date }, gmail.sheet, true);
      const result = appendTransaction_(book, sheet, values, input.type);
      if (gmail) gmailFinish_(book, gmail.sheet, gmail.record, result, true);
      return result;
    },
    () => {
      const book = book_(), values = transactionValues_(book, input.gmailMessageId ? { ...input, notes: gmailNote_(input.notes) } : input, null, "", true),
        gmail = input.gmailMessageId ? gmailResolution_(book, input.gmailMessageId) : null;
      if (gmail) {
        const context = gmailAutomaticContext_(book), c = workspaceConfig_().layout.journal, journal = sheet_(book, input.type);
        if (context.schedules.length) {
          context.entries = journal.getRange(c.firstDataRow, 1, journal.getMaxRows() - c.firstDataRow + 1, journalWidth_()).getValues()
            .map((row, index) => ({ type: input.type, row: c.firstDataRow + index, values: row, date: dateString_(row[c.date - 1], book.getSpreadsheetTimeZone()) }));
          const combined = gmailAutomaticPlan_(context, { amount: values.amount, date: input.date }, { type: input.type, description: values.description },
            { method: values.paymentMethod, detail: values.paymentDetail });
          if (combined?.issue) throw new Error(combined.issue);
          if (combined) { gmailAutomaticStorage_(book, context); gmail.context = context; gmail.combined = combined; }
        }
      }
      return { book, sheet: sheet_(book, input.type), values, gmail };
    },
  );
}

// Read only: distinguish rejected validation from an uncertain or completed
// write before offering corrections to a background submission. Never replay it.
function getSubmissionStatus(input) {
  authorize_();
  if (!input || typeof input !== "object") throw new Error("Missing submission.");
  const key = requestId_(input.requestId), lock = LockService.getScriptLock();
  lock.waitLock(workspaceConfig_().limits.writeLockTimeoutMs);
  try {
    const workspace = workspaceRecord_();
    if (!workspace || workspace.revision !== input.workspaceRevision)
      throw new Error("Workspace settings changed. Refresh before checking this save.");
    const stored = PropertiesService.getScriptProperties().getProperty(key);
    if (!stored) return { status: "notStarted" };
    const receipt = JSON.parse(stored);
    return receipt.status === "success"
      ? { status: "saved", result: receipt.result }
      : { status: "uncertain" };
  } finally {
    lock.releaseLock();
  }
}

// Save a decision and optional note; Okay accepts the whole matching duplicate group.
// Compare the current source/payment fingerprint with the version the client loaded before writing T:U.
// A Needs correction decision records a flag; the underlying transaction is edited in the sheet.
function setReview(input) {
  if (!input || typeof input !== "object") throw new Error("Missing review.");
  return withWorkspaceWrite_(input, () => {
    const book = book_(),
      sheet = sheet_(book, input.type),
      row = Number(input.row),
      decision = String(input.decision || ""),
      note = String(input.note || ""),
      columns = workspaceConfig_().layout.journal;
    // Reject headers, rows outside the worksheet, unsupported decisions, and oversized notes.
    if (
      !Number.isInteger(row) ||
      row < columns.firstDataRow ||
      row > sheet.getMaxRows()
    )
      throw new Error("Invalid entry.");
    if (!["Pending", "Okay", "Needs correction"].includes(decision))
      throw new Error("Invalid decision.");
    if (note.length > workspaceConfig_().limits.noteLength)
      throw new Error("Review note is too long.");
    // Read the current A:U values immediately before checking for changes to the entry.
    const values = sheet.getRange(row, 1, 1, journalWidth_()).getValues()[0],
      zone = book.getSpreadsheetTimeZone(),
      rowCount = sheet.getMaxRows(),
      dates = new Map();
    if (
      !input.fingerprint ||
      fingerprint_(values, zone, rowCount, dates) !== input.fingerprint
    )
      throw new Error(
        "This entry changed in the sheet. Refresh before reviewing it.",
      );
    const group =
      decision === "Okay" && input.acceptAutomatic !== true
        ? duplicateGroup_(values, input.type, zone, dates)
        : "";
    let members = [{ row, values }];
    if (group) {
      const candidates = sheet
        .getRange(
          columns.firstDataRow,
          1,
          rowCount - columns.firstDataRow + 1,
          journalWidth_(),
        )
        .getValues();
      members = [];
      candidates.forEach((values, i) => {
        if (duplicateGroup_(values, input.type, zone, dates) === group)
          members.push({ row: i + columns.firstDataRow, values });
      });
      // Check every member before any write. A group that changed since loading must
      // be refreshed, even if the clicked entry itself still has the same fingerprint.
      const expected = members.map((entry) => [
        entry.row,
        fingerprint_(entry.values, zone, rowCount, dates),
      ]);
      const supplied = Array.isArray(input.entries)
        ? input.entries
            .map((entry) => [Number(entry.row), entry.fingerprint])
            .sort((a, b) => a[0] - b[0])
        : [[row, input.fingerprint]];
      if (JSON.stringify(expected) !== JSON.stringify(supplied))
        throw new Error(
          "This duplicate group changed in the sheet. Refresh before accepting it.",
        );
    }
    writeReviewDecisions_(
      sheet,
      members.map((entry) => entry.row),
      decision,
    );
    // Only the clicked entry receives its submitted note.
    writeReviewNotes_(sheet, [{ row, note }]);
    return { ok: true, reviewedRows: members.map((entry) => entry.row) };
  });
}

// Store one explicit review decision per year and month; the dashboard reads this same table.
function setMonthStatus(input) {
  if (!input || typeof input !== "object") throw new Error("Missing month.");
  return withWorkspaceWrite_(input, plan => {
    writeMonthStatus_(plan.book, plan.year, plan.month, plan.status);
    return { ok: true };
  }, () => {
    const month = Number(input.month), status = String(input.status || "");
    const year = checkedYear_(input.year ?? workspaceRecord_().year);
    if (!Number.isInteger(month) || month < 1 || month > 12 || !workspaceConfig_().monthStatuses.includes(status))
      throw new Error("Invalid month status.");
    return { book: book_(), year, month, status };
  });
}

// Check the exact transaction shown by the browser before correcting or removing it.
// Fingerprints include the worksheet row count so shifted duplicate rows require a refresh.
function checkedTransaction_(book, input) {
  const sheet = sheet_(book, input.type),
    columns = workspaceConfig_().layout.journal;
  const row = Number(input.row);
  if (
    !Number.isInteger(row) ||
    row < columns.firstDataRow ||
    row > sheet.getMaxRows()
  )
    throw new Error("Invalid entry.");
  const values = sheet.getRange(row, 1, 1, journalWidth_()).getValues()[0];
  if (
    !input.fingerprint ||
    fingerprint_(values, book.getSpreadsheetTimeZone(), sheet.getMaxRows()) !==
      input.fingerprint
  )
    throw new Error(
      "This entry changed in the sheet. Refresh before changing it.",
    );
  if (
    !values[columns.description - 1] &&
    values[columns.amount - 1] === "" &&
    !dateString_(values[columns.date - 1], book.getSpreadsheetTimeZone())
  )
    throw new Error("This entry has already been removed. Refresh the app.");
  return { sheet, row, values };
}

// A manual edit completes the automatic-entry review; other validation issues remain visible.
function reviewDecisionAfterEdit_(values) {
  return /^(?:Gmail import:|Automatic entry:)/.test(String(values[workspaceConfig_().layout.journal.reviewNote - 1] || "")) ? "Okay" : "Pending";
}

// Same-journal corrections stay in place. Expense/investment moves append the
// validated destination before removing the source, under the same write receipt.
function updateTransaction(input) {
  if (!input || typeof input !== "object") throw new Error("Missing transaction.");
  const sourceType = input.sourceType === undefined ? input.type : input.sourceType;
  const moving = sourceType !== input.type;
  if (moving && !(["expense", "investment"].includes(sourceType) &&
      ["expense", "investment"].includes(input.type)))
    throw new Error("Only expenses and investments can be moved between journals.");
  return withWorkspaceWrite_(input, ({ book, current, values }) => {
    const c = workspaceConfig_().layout.journal;
    if (moving) {
      const destination = sheet_(book, input.type);
      const result = appendTransaction_(book, destination, values, input.type);
      literal_(destination.getRange(result.row, c.decision), reviewDecisionAfterEdit_(current.values));
      literal_(destination.getRange(result.row, c.reviewNote), current.values[c.reviewNote - 1] || "");
      // Never remove the source until the complete destination is persisted.
      // A failed/uncertain move retains a started receipt and cannot replay.
      SpreadsheetApp.flush();
      deleteCheckedTransaction_(checkedTransaction_(book, { ...input, type: sourceType }));
      return { ...result, moved: true, sourceType, sourceRow: current.row };
    }
    writeTransaction_(current.sheet, current.row, values, input.type);
    if (input.type === "expense" && normalized_(values.trip) !== normalized_(current.values[c.trip - 1])) activateExpenseGroup_(book, values.trip);
    literal_(current.sheet.getRange(current.row, c.decision), reviewDecisionAfterEdit_(current.values));
    return { ok: true, type: input.type, row: current.row };
  }, () => {
    const book = book_();
    const current = checkedTransaction_(book, { ...input, type: sourceType });
    // Destination validation must not retain a historical source category/account.
    const target = moving ? { ...input, row: undefined, fingerprint: undefined } : input;
    if (moving && input.paymentMethod === undefined && input.paymentDetail === undefined) {
      const c = workspaceConfig_().layout.journal;
      target.paymentMethod = current.values[c.paymentMethod - 1];
      target.paymentDetail = current.values[c.paymentDetail - 1];
    }
    return { book, current, values: transactionValues_(book, target, current.values[workspaceConfig_().layout.journal.description - 1],
      !moving && sourceType === "expense" ? current.values[workspaceConfig_().layout.journal.trip - 1] : "") };
  });
}

// Remove the actual sheet row after confirmation so no blank gap remains.
// Sheets adjusts remaining formulas and references; stale snapshots are invalidated
// by the changed row count, and withWrite_ prevents a retry from deleting another row.
function deleteTransaction(input) {
  if (!input || typeof input !== "object" || input.confirmed !== true)
    throw new Error("Confirm the transaction deletion first.");
  return withWorkspaceWrite_(input, () => {
    const current = checkedTransaction_(book_(), input);
    deleteCheckedTransaction_(current);
    return { ok: true, type: input.type, row: current.row };
  });
}

// Validate every selected row before deleting any, then remove bottom-up batches.
// Completed retries return their receipt; partial failures cannot delete shifted rows.
function deleteTransactions(input) {
  if (!input || input.confirmed !== true)
    throw new Error("Confirm the selected transaction deletions first.");
  return withWorkspaceWrite_(input, (journals) => {
    let count = 0;
    journals.forEach((rows, sheet) => {
      deleteCheckedRows_(sheet, rows);
      count += rows.length;
    });
    return { ok: true, count };
  }, () => {
    if (!Array.isArray(input.entries) || !input.entries.length || input.entries.length > 500)
      throw new Error("Select between 1 and 500 transactions.");
    const book = book_(), journals = new Map(), seen = new Set();
    input.entries.forEach(entry => {
      if (!entry || !Object.prototype.hasOwnProperty.call(workspaceConfig_().sheets, entry.type))
        throw new Error("Choose a valid journal.");
      const key = entry.type + ":" + Number(entry.row);
      if (seen.has(key)) throw new Error("The selection contains a repeated transaction.");
      seen.add(key);
      const current = checkedTransaction_(book, entry);
      if (!journals.has(current.sheet)) journals.set(current.sheet, []);
      journals.get(current.sheet).push(current.row);
    });
    return journals;
  });
}

// Bulk corrections validate the entire selection before recording a started receipt.
// Only explicit patch fields are written; unrelated incomplete or historical values survive.
function updateTransactions(input) {
  if (!input || input.confirmed !== true) throw new Error("Confirm the selected changes first.");
  return withWorkspaceWrite_(input, plan => {
    const c = workspaceConfig_().layout.journal;
    const journals = new Map();
    plan.forEach(({ current, patch }) => {
      if (!journals.has(current.sheet)) journals.set(current.sheet, []);
      journals.get(current.sheet).push({ row: current.row, patch, decision: reviewDecisionAfterEdit_(current.values) });
    });
    journals.forEach((entries, sheet) => {
      // Freeze/replace categories before descriptions so a later write failure cannot
      // leave a category formula recalculated from a new description.
      const fields = [...new Set(entries.flatMap(entry => Object.keys(entry.patch)))]
        .sort((a, b) => Number(b === "category") - Number(a === "category"));
      fields.forEach(field => {
        const values = new Map(entries.filter(entry => Object.prototype.hasOwnProperty.call(entry.patch, field))
          .map(entry => [entry.row, entry.patch[field]]));
        consecutiveRows_([...values.keys()]).forEach(({ start, count }) => {
          const range = sheet.getRange(start, c[field], count, 1);
          const cells = Array.from({ length: count }, (_, offset) => [values.get(start + offset)]);
          if (field === "amount" || field === "date") {
            range.setValues(cells);
            if (field === "date") range.setNumberFormat(c.dateFormat);
          } else range.setRichTextValues(cells.map(([value]) =>
            [SpreadsheetApp.newRichTextValue().setText(String(value)).build()]));
        });
      });
      ["Pending", "Okay"].forEach(decision => {
        const rows = entries.filter(entry => entry.decision === decision).map(entry => entry.row);
        if (rows.length) writeReviewDecisions_(sheet, rows, decision);
      });
    });
    const assigned = new Set(plan.filter(({ current, patch }) => patch.trip && normalized_(patch.trip) !== normalized_(current.values[c.trip - 1])).map(({ patch }) => patch.trip));
    if (assigned.size) { const book = book_(); assigned.forEach(name => activateExpenseGroup_(book, name)); }
    return { ok: true, count: plan.length };
  }, () => {
    if (!Array.isArray(input.entries) || !input.entries.length || input.entries.length > 500)
      throw new Error("Select between 1 and 500 transactions.");
    const changes = input.changes;
    const fields = ["description", "paymentMethod", "paymentDetail", "category", "trip", "notes", "amount", "date"];
    if (!changes || typeof changes !== "object" || Array.isArray(changes) ||
        !Object.keys(changes).length || Object.keys(changes).some(key => !fields.includes(key)))
      throw new Error("Choose valid fields to update.");
    const has = key => Object.prototype.hasOwnProperty.call(changes, key);
    const types = new Set(input.entries.map(entry => entry?.type));
    if (has("description") && types.size !== 1) throw new Error("Edit descriptions for one journal at a time.");
    if (has("category") && types.size !== 1) throw new Error("Edit categories for one journal at a time.");
    if (has("trip") && (types.size !== 1 || !types.has("expense"))) throw new Error("Expense groups apply only to expenses.");
    if ((has("paymentMethod") || has("paymentDetail")) && types.has("income"))
      throw new Error("Payment details do not apply to income. Select expenses or investments.");
    const book = book_(), seen = new Set(), choices = new Map();
    let description;
    if (has("description")) {
      if (typeof changes.description !== "string" || !changes.description.trim() ||
          changes.description.trim().length > workspaceConfig_().limits.descriptionLength)
        throw new Error("Enter a description within the allowed length.");
      description = changes.description.trim();
      assertDescriptionJournal_(book, input.entries[0]?.type, description);
    }
    return input.entries.map(entry => {
      if (!entry || !Object.prototype.hasOwnProperty.call(workspaceConfig_().sheets, entry.type)) throw new Error("Choose a valid journal.");
      const key = entry.type + ":" + Number(entry.row);
      if (seen.has(key)) throw new Error("The selection contains a repeated transaction.");
      seen.add(key);
      const current = checkedTransaction_(book, entry), patch = {}, c = workspaceConfig_().layout.journal;
      if (has("description")) {
        patch.description = description;
        // A native sheet formula may derive category from description. Preserve its
        // recorded value when Category was not explicitly selected for this edit.
        if (!has("category") && current.sheet.getRange(current.row, c.category).getFormula())
          patch.category = current.values[c.category - 1] ?? "";
      }
      if (has("amount")) {
        const amount = Number(changes.amount);
        if (!isFinite(amount) || amount <= 0 || amount > workspaceConfig_().limits.maximumAmount)
          throw new Error("Enter a positive amount greater than 0 and within the allowed limit.");
        patch.amount = amount;
      }
      if (has("date")) patch.date = dateSerial_(changes.date);
      if (has("notes")) {
        if (typeof changes.notes !== "string" || changes.notes.length > workspaceConfig_().limits.noteLength)
          throw new Error("Enter notes within the allowed length.");
        patch.notes = changes.notes;
      }
      if (has("category") || has("trip")) {
        if (!choices.has(entry.type)) {
          const lookup = requiredSheet_(book, workspaceConfig_().lookupSheets[entry.type]);
          const lc = workspaceConfig_().layout.lookup;
          const mappings = mappingRows_(lookup, [lc.categoryOptions, ...(entry.type === "expense" ? [lc.trips] : [])]);
          choices.set(entry.type, { categories: lookupCategories_(lookup, entry.type, mappings), groups: entry.type === "expense" ? options_(lookup, lc.trips, mappings) : [] });
        }
        const allowed = choices.get(entry.type);
        if (has("category")) {
          if (typeof changes.category !== "string" || !allowed.categories.includes(changes.category)) throw new Error("Choose a valid category.");
          patch.category = changes.category;
        }
        if (has("trip")) {
          if (typeof changes.trip !== "string" || (changes.trip && !allowed.groups.includes(changes.trip))) throw new Error("Choose an existing expense group.");
          if (changes.trip && groupStatus_(book, changes.trip) === "Completed" && normalized_(changes.trip) !== normalized_(current.values[c.trip - 1]))
            throw new Error("This expense group is completed. Reopen it in Review before adding transactions.");
          patch.trip = changes.trip;
        }
      }
      if (has("paymentMethod") || has("paymentDetail")) {
        Object.assign(patch, paymentValues_(book, { type: entry.type,
          paymentMethod: has("paymentMethod") ? changes.paymentMethod : current.values[c.paymentMethod - 1],
          paymentDetail: has("paymentDetail") ? changes.paymentDetail : has("paymentMethod") ? "" : current.values[c.paymentDetail - 1] }));
      }
      return { current, patch };
    });
  });
}

// Compress only adjacent validated rows; gaps always remain untouched.
function consecutiveRows_(rows) {
  const runs = [];
  for (const row of [...new Set(rows)].sort((a, b) => a - b)) {
    const last = runs[runs.length - 1];
    if (last && last.start + last.count === row) last.count++;
    else runs.push({ start: row, count: 1 });
  }
  return runs;
}
function columnA1_(column) {
  let name = "";
  while (column > 0) {
    column--;
    name = String.fromCharCode(65 + (column % 26)) + name;
    column = Math.floor(column / 26);
  }
  return name;
}
// Decisions are server-controlled labels; RangeList applies the same value to
// disjoint ranges without touching any intervening entries or their notes.
function writeReviewDecisions_(sheet, rows, decision) {
  const column = columnA1_(workspaceConfig_().layout.journal.decision);
  const ranges = consecutiveRows_(rows).map(
    ({ start, count }) => column + start + ":" + column + (start + count - 1),
  );
  // Bound each request even for a large, highly fragmented review queue.
  for (let offset = 0; offset < ranges.length; offset += 250)
    sheet.getRangeList(ranges.slice(offset, offset + 250)).setValue(decision);
}
// Unlike decisions, notes differ per row. Batch adjacent submitted notes only,
// retaining rich-text writes so formula-like user input stays literal text.
function writeReviewNotes_(sheet, entries) {
  const notes = new Map(entries.map((entry) => [entry.row, entry.note]));
  for (const { start, count } of consecutiveRows_([...notes.keys()])) {
    const values = Array.from({ length: count }, (_, index) => [
      SpreadsheetApp.newRichTextValue()
        .setText(String(notes.get(start + index)))
        .build(),
    ]);
    sheet
      .getRange(start, workspaceConfig_().layout.journal.reviewNote, count, 1)
      .setRichTextValues(values);
  }
}

function deleteCheckedTransaction_(current) {
  deleteCheckedRows_(current.sheet, [current.row]);
}
// Callers validate every target before entering this helper. Capture spill anchors
// once, delete bottom-up runs, and repair generated columns once per journal.
function deleteCheckedRows_(sheet, rows) {
  const runs = consecutiveRows_(rows);
  if (!runs.length) return;
  const c = workspaceConfig_().layout.journal;
  const arrayCheck = /LET\(descriptions,/i.test(
    sheet.getRange(c.firstDataRow, c.duplicateIssue).getFormula(),
  );
  const restoreDates =
    runs[0].start === c.firstDataRow
      ? Object.values(c.dateDerived || {}).filter((column) =>
          /ARRAYFORMULA/i.test(
            sheet.getRange(c.firstDataRow, column).getFormula(),
          ),
        )
      : [];
  try {
    runs
      .reverse()
      .forEach(({ start, count }) => sheet.deleteRows(start, count));
  } finally {
    // Also repair after a partially completed deletion; the started request receipt
    // continues to block replay, so retrying cannot delete shifted neighbors.
    const remaining = sheet.getMaxRows();
    if (remaining < c.firstDataRow)
      sheet.insertRowsAfter(remaining, c.firstDataRow - remaining);
    if (arrayCheck) installDuplicateArray_(sheet);
    refreshDateArrays_(sheet, restoreDates);
  }
}

// Validate the complete loaded journal snapshot before any bulk writes. The script lock
// prevents competing app writes; fingerprints also catch edits made directly in Sheets.
function bulkReview(input) {
  if (!input || !["okay", "delete"].includes(input.action))
    throw new Error("Invalid bulk review action.");
  if (input.action === "delete" && input.confirmed !== true)
    throw new Error("Confirm duplicate deletion first.");
  return withWorkspaceWrite_(input, () => {
    const book = book_(),
      c = workspaceConfig_().layout.journal,
      zone = book.getSpreadsheetTimeZone(),
      dates = new Map(),
      entries = [];
    Object.keys(workspaceConfig_().sheets).forEach((type) => {
      const sheet = sheet_(book, type),
        count = sheet.getMaxRows();
      sheet
        .getRange(
          c.firstDataRow,
          1,
          count - c.firstDataRow + 1,
          journalWidth_(),
        )
        .getValues()
        .forEach((values, index) => {
          if (
            !values[c.description - 1] &&
            values[c.amount - 1] === "" &&
            !dateString_(values[c.date - 1], zone, dates)
          )
            return;
          entries.push({
            type,
            sheet,
            row: index + c.firstDataRow,
            values,
            fingerprint: fingerprint_(values, zone, count, dates),
            decision: String(values[c.decision - 1] || "Pending"),
            reviewNote: String(values[c.reviewNote - 1] || ""),
            group: duplicateGroup_(values, type, zone, dates),
            pending:
              !!values[c.duplicateIssue - 1] &&
              values[c.decision - 1] !== "Okay",
            other: missingLabelIssues_(values).length > 0 ||
              c.otherIssues.some((column) => !!values[column - 1]),
          });
        });
    });
    const signature = (items) =>
      JSON.stringify(
        items
          .map((entry) => [
            entry.type,
            Number(entry.row),
            entry.fingerprint,
            entry.decision,
            entry.reviewNote,
            entry.group ?? entry.duplicateGroup,
          ])
          .sort((a, b) => a[0].localeCompare(b[0]) || a[1] - b[1]),
      );
    if (
      !Array.isArray(input.entries) ||
      signature(entries) !== signature(input.entries)
    )
      throw new Error(
        "Transactions changed in the sheet. Refresh before reviewing all entries.",
      );
    const groups = new Set(
      entries
        .filter((entry) => entry.pending && entry.group)
        .map((entry) => entry.group),
    );
    let affected;
    if (input.action === "okay") {
      // Okay is meaningful only for exact duplicate groups; correction-only rows
      // must retain their decisions and notes until their underlying data is fixed.
      affected = entries.filter((entry) => groups.has(entry.group));
      const notes = new Map(
        input.entries.map((entry) => [
          entry.type + ":" + entry.row,
          entry.note,
        ]),
      );
      // Validate every note before the first write; preserve notes not submitted by the UI.
      affected.forEach((entry) => {
        const note = notes.get(entry.type + ":" + entry.row);
        if (
          note !== undefined &&
          (typeof note !== "string" ||
            note.length > workspaceConfig_().limits.noteLength)
        )
          throw new Error("Review note is too long.");
      });
      const journals = new Map();
      affected.forEach((entry) => {
        if (!journals.has(entry.sheet)) journals.set(entry.sheet, []);
        journals.get(entry.sheet).push(entry);
      });
      journals.forEach((members, sheet) => {
        writeReviewDecisions_(
          sheet,
          members.map((entry) => entry.row),
          "Okay",
        );
        writeReviewNotes_(
          sheet,
          members
            .filter(
              (entry) => notes.get(entry.type + ":" + entry.row) !== undefined,
            )
            .map((entry) => ({
              row: entry.row,
              note: notes.get(entry.type + ":" + entry.row),
            })),
        );
      });
    } else {
      const kept = new Set();
      affected = entries.filter((entry) => {
        if (!groups.has(entry.group)) return false;
        if (kept.has(entry.group)) return true;
        kept.add(entry.group); // Keep the earliest sheet row in each exact duplicate group.
        return false;
      });
      const journals = new Map();
      affected.forEach((entry) => {
        if (!journals.has(entry.sheet)) journals.set(entry.sheet, []);
        journals.get(entry.sheet).push(entry.row);
      });
      journals.forEach((rows, sheet) => deleteCheckedRows_(sheet, rows));
    }
    return { ok: true, count: affected.length };
  });
}

// One status per reusable expense group. Missing records are initialized only once;
// later transaction deletion never silently resets a manually reviewed status.
function groupStatusRecords_(book) {
  const sheet = book.getSheetByName(workspaceConfig_().groupStatusesSheet);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getDisplayValues().flatMap((row, index) =>
    row[0] ? [{ name: row[0], status: workspaceConfig_().groupStatuses.includes(row[1]) ? row[1] : "Not started", row: index + 2 }] : []);
}
function groupStatus_(book, name, records = groupStatusRecords_(book)) {
  return records.find(record => normalized_(record.name) === normalized_(name))?.status || "Not started";
}
function groupStatusSheet_(book) {
  let sheet = book.getSheetByName(workspaceConfig_().groupStatusesSheet);
  if (!sheet) {
    sheet = automaticStorage_(book, workspaceConfig_().groupStatusesSheet, ["Expense group", "Status"]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, 2).setFontWeight("bold").setBackground("#d9eadf");
    sheet.setColumnWidth(1, 240);
    sheet.setColumnWidth(2, 150);
  }
  return sheet;
}
function writeGroupStatus_(book, name, status) {
  const sheet = groupStatusSheet_(book);
  const existing = groupStatusRecords_(book).find(record => normalized_(record.name) === normalized_(name));
  const row = existing?.row || Math.max(2, sheet.getLastRow() + 1);
  if (row > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), row - sheet.getMaxRows());
  sheet.getRange(row, 1, 1, 2).setRichTextValues([[name, status].map(value => SpreadsheetApp.newRichTextValue().setText(value).build())]);
}
function removeGroupStatus_(book, name) {
  const sheet = book.getSheetByName(workspaceConfig_().groupStatusesSheet);
  if (!sheet) return;
  groupStatusRecords_(book).filter(record => normalized_(record.name) === normalized_(name))
    .sort((a, b) => b.row - a.row).forEach(record => sheet.deleteRows(record.row, 1));
}
function groupStatuses_(book, groups, transactions) {
  const records = new Map(groupStatusRecords_(book).map(record => [normalized_(record.name), record.status]));
  const used = new Set(transactions.filter(entry => entry.type === "expense" && entry.trip).map(entry => normalized_(entry.trip)));
  const result = groups.map(name => ({ name, status: records.get(normalized_(name)) ||
    (used.has(normalized_(name)) ? "In progress" : "Not started") }));
  const missing = result.filter(record => !records.has(normalized_(record.name)));
  if (missing.length) {
    const sheet = groupStatusSheet_(book), first = Math.max(2, sheet.getLastRow() + 1), last = first + missing.length - 1;
    if (last > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), last - sheet.getMaxRows());
    sheet.getRange(first, 1, missing.length, 2).setRichTextValues(missing.map(record =>
      [record.name, record.status].map(value => SpreadsheetApp.newRichTextValue().setText(value).build())));
  }
  return result;
}
function activateExpenseGroup_(book, name) {
  if (name && groupStatus_(book, name) === "Not started") writeGroupStatus_(book, name, "In progress");
}
function setGroupStatus(input) {
  if (!input || typeof input !== "object") throw new Error("Choose an expense group.");
  return withWorkspaceWrite_(input, plan => {
    writeGroupStatus_(plan.book, plan.name, input.status);
    return { ok: true, name: plan.name, status: input.status };
  }, () => {
    const book = book_();
    const names = options_(requiredSheet_(book, workspaceConfig_().lookupSheets.expense), workspaceConfig_().layout.lookup.trips);
    const name = names.find(name => normalized_(name) === normalized_(input.name));
    if (!name || !workspaceConfig_().groupStatuses.includes(input.status)) throw new Error("Choose a valid expense group and status.");
    if (input.previousStatus !== groupStatus_(book, name)) throw new Error("This group status changed. Refresh before updating it.");
    return { book, name };
  });
}

// Create a reusable expense group in lookup column H. Keep existing names and tags
// intact, and return a canonical existing name for case-insensitive duplicates.
function createExpenseGroup(input) {
  if (!input || typeof input !== "object")
    throw new Error("Missing expense group.");
  return withWorkspaceWrite_(input, () => {
    const name = String(input.name || "").trim();
    if (!name || name.length > workspaceConfig_().limits.groupNameLength)
      throw new Error(
        "Enter a group name, up to " +
          workspaceConfig_().limits.groupNameLength +
          " characters.",
      );
    const book = book_(),
      lookup = requiredSheet_(book, workspaceConfig_().lookupSheets.expense);
    const column = workspaceConfig_().layout.lookup.trips,
      first = workspaceConfig_().layout.lookup.firstDataRow;
    const existing = options_(lookup, column);
    const match = existing.find(
      (value) => normalized_(value) === normalized_(name),
    );
    if (match)
      return { ok: true, created: false, name: match, groups: existing };
    const groups = [...existing, name];
    // Native pivots expand as groups/categories grow. Give the optional summary tab
    // enough room so creating more groups cannot cause a pivot spill error.
    const summary = book.getSheetByName(
      sheetName_(workspaceConfig_().groupSummarySheet),
    );
    if (summary) {
      const columns = Math.max(10, groups.length + 5);
      const rows = Math.max(
        50,
        groups.length + 6,
        options_(lookup, workspaceConfig_().layout.lookup.categoryOptions)
          .length + 10,
      );
      if (summary.getMaxColumns() < columns)
        summary.insertColumnsAfter(
          summary.getMaxColumns(),
          columns - summary.getMaxColumns(),
        );
      if (summary.getMaxRows() < rows)
        summary.insertRowsAfter(
          summary.getMaxRows(),
          rows - summary.getMaxRows(),
        );
    }
    const values = lookup
      .getRange(first, column, lookup.getMaxRows() - first + 1, 1)
      .getDisplayValues()
      .flat();
    let last = first - 1;
    values.forEach((value, i) => {
      if (value.trim()) last = first + i;
    });
    const row = last + 1;
    if (row > lookup.getMaxRows())
      lookup.insertRowsAfter(lookup.getMaxRows(), 1);
    // Rich text keeps a name beginning with = as literal text rather than a formula.
    const cell = lookup.getRange(row, column);
    literal_(cell, name);
    cell.setWrap(true);
    lookup.autoResizeRows(row, 1);
    writeGroupStatus_(book, name, "Not started");
    return { ok: true, created: true, name, groups };
  });
}

// Payment metadata lives beyond the existing formula/review columns; old entries remain blank.
function ensurePaymentStorage_(book) {
  const columns = workspaceConfig_().layout.journal;
  Object.keys(workspaceConfig_().sheets).forEach((type) => {
    const sheet = sheet_(book, type);
    const width = Math.max(columns.paymentMethod, columns.paymentDetail);
    if (sheet.getMaxColumns() < width)
      sheet.insertColumnsAfter(
        sheet.getMaxColumns(),
        width - sheet.getMaxColumns(),
      );
    const firstColumn = Math.min(columns.paymentMethod, columns.paymentDetail);
    const headers = sheet
      .getRange(1, firstColumn, 1, width - firstColumn + 1)
      .getDisplayValues()[0];
    [
      [columns.paymentMethod, "Payment method"],
      [columns.paymentDetail, "Bank / card / UPI app"],
    ].forEach(([column, title]) => {
      const cell = sheet.getRange(1, column);
      if (!headers[column - firstColumn]) {
        cell
          .setValue(title)
          .setBackground("#23614a")
          .setFontColor("#ffffff")
          .setFontWeight("bold")
          .setWrap(true);
        sheet.setColumnWidth(column, 190);
      }
    });
  });
  let sheet = book.getSheetByName(workspaceConfig_().paymentMethodsSheet);
  if (!sheet) {
    sheet = book.insertSheet(workspaceConfig_().paymentMethodsSheet);
    ["Payment method", "Name", "Available for new entries"].forEach(
      (title, i) => {
        sheet
          .getRange(1, i + 1)
          .setValue(title)
          .setBackground("#23614a")
          .setFontColor("#ffffff")
          .setFontWeight("bold")
          .setWrap(true);
        sheet.setColumnWidth(i + 1, i === 1 ? 260 : 200);
      },
    );
    sheet.setFrozenRows(1);
  }
  // Keep custom types separate from named bank/card/app choices, including types with no names.
  if (!book.getSheetByName(workspaceConfig_().paymentTypesSheet)) {
    const types = book.insertSheet(workspaceConfig_().paymentTypesSheet);
    types
      .getRange(1, 1)
      .setValue("Custom payment type")
      .setBackground("#23614a")
      .setFontColor("#ffffff")
      .setFontWeight("bold")
      .setWrap(true);
    types.setFrozenRows(1);
    types.setColumnWidth(1, 240);
  }
  // Once initialized, column A is authoritative, even when every type is removed.
  // Older workbooks stored only custom types; migrate defaults once, then allow removal.
  const types = book.getSheetByName(workspaceConfig_().paymentTypesSheet);
  if (types.getRange(1, 1).getDisplayValues()[0][0] !== "Payment type") {
    replaceChoiceColumn_(types, 1, paymentMethods_(book), 2);
    literal_(types.getRange(1, 1), "Payment type");
  }
  // Migrate explicit legacy removals and clear their account references.
  // Delete bottom-up so one deletion cannot change another row's position.
  const records = paymentRecords_(book);
  const removed = records
    .filter((record) => record.removed)
    .sort((a, b) => b.row - a.row);
  removed.forEach((record) => {
    if (!records.some(other => other.active && normalized_(other.method) === normalized_(record.method) &&
        normalized_(other.name) === normalized_(record.name)))
      clearPaymentReferences_(paymentReferencePlan_(book, record.method, record.name), false);
    sheet.deleteRow(record.row);
  });
  // A deletion shifts physical row numbers; reread only when migration changed the sheet.
  return removed.length ? paymentRecords_(book) : records;
}
const PAYMENT_ACCOUNT_HEADERS_ = ["Account kind", "Card type", "Last four digits", "Billing day"];
function paymentAccountStorage_(sheet) {
  const width = Math.max(0, Math.min(4, sheet.getMaxColumns() - 3));
  const headers = width ? sheet.getRange(1, 4, 1, width).getDisplayValues()[0] : [];
  if (headers.some((value, i) => value && value !== PAYMENT_ACCOUNT_HEADERS_[i])) {
    throw new Error("Payment Methods columns D–G contain other data. Keep them clear for optional account details.");
  }
  if (width && headers.some(value => !value) && sheet.getLastRow() > 1) {
    const range = sheet.getRange(2, 4, sheet.getLastRow() - 1, width), values = range.getDisplayValues(), formulas = range.getFormulas();
    if (values.some((row, i) => row.some((value, j) => !headers[j] && (value || formulas[i][j]))))
      throw new Error("Payment Methods columns D–G contain other data. Keep them clear for optional account details.");
  }
  return headers.length === 4 && headers.every((value, i) => value === PAYMENT_ACCOUNT_HEADERS_[i]);
}
function paymentAccountValues_(value) {
  if (!value || typeof value !== "object" || Array.isArray(value)) throw new Error("Choose valid account details.");
  const kind = String(value.kind || ""), cardType = String(value.cardType || ""),
    last4 = String(value.last4 ?? "").trim(), billingDay = String(value.billingDay ?? "").trim();
  if (!["", "bank", "card", "other"].includes(kind) || !["", "credit", "debit", "other"].includes(cardType) || (cardType && kind !== "card"))
    throw new Error("Choose a valid account kind and card type.");
  if (last4 && (!/^[0-9]{4}$/.test(last4) || !["bank", "card"].includes(kind)))
    throw new Error("Enter only the last four digits of the bank account or card.");
  if (billingDay && (kind !== "card" || cardType !== "credit" || !/^(?:[1-9]|[12][0-9]|3[01])$/.test(billingDay)))
    throw new Error("Choose a billing day from 1 to 31 for a credit card.");
  return { kind, cardType, last4, billingDay };
}
function writePaymentAccount_(sheet, row, details) {
  const initialized = paymentAccountStorage_(sheet);
  if (sheet.getMaxColumns() < 7) sheet.insertColumnsAfter(sheet.getMaxColumns(), 7 - sheet.getMaxColumns());
  const textRow = values => [values.map(value => SpreadsheetApp.newRichTextValue().setText(value).build())];
  if (!initialized) {
    sheet.getRange(1, 4, 1, 4).setRichTextValues(textRow(PAYMENT_ACCOUNT_HEADERS_))
      .setBackground("#23614a").setFontColor("#ffffff").setFontWeight("bold").setWrap(true);
    for (let column = 4; column <= 7; column++) sheet.setColumnWidth(column, 160);
  }
  // Rich text preserves leading zeroes and never interprets identifier text as formulas.
  sheet.getRange(row, 4, 1, 4).setRichTextValues(textRow([details.kind, details.cardType, details.last4, details.billingDay]));
}
function paymentRecords_(book) {
  const sheet = book.getSheetByName(workspaceConfig_().paymentMethodsSheet);
  if (!sheet || sheet.getMaxRows() < 2) return [];
  // Read headers and records together; snapshots reuse this batch for options and details.
  const rows = sheet.getRange(1, 1, sheet.getMaxRows(), Math.min(7, sheet.getMaxColumns())).getDisplayValues();
  const metadata = rows[0].length >= 7 && PAYMENT_ACCOUNT_HEADERS_.every((header, i) => rows[0][i + 3] === header);
  return rows.slice(1).map((r, i) => ({
    method: r[0], name: r[1], active: r[2] === "Yes", removed: normalized_(r[2]) === "no", row: i + 2,
    kind: metadata ? r[3] : "", cardType: metadata ? r[4] : "", last4: metadata ? r[5] : "", billingDay: metadata ? r[6] : ""
  })).filter(r => r.name);
}
function paymentAccountDetails_(records) {
  return records.filter(record => record.active).map(({ method, name, kind, cardType, last4, billingDay }) =>
    ({ method, name, kind, cardType, last4, billingDay }));
}
// Legacy custom-only lists include defaults until their one-time migration.
function paymentMethods_(book) {
  const sheet = book.getSheetByName(workspaceConfig_().paymentTypesSheet);
  const values = sheet ? sheet.getRange(1, 1, sheet.getMaxRows(), 1)
    .getDisplayValues().flat() : [];
  const custom = values.slice(1);
  const seen = new Set();
  return [...(values[0] === "Payment type" ? [] : workspaceConfig_().paymentMethods), ...custom]
    .map((value) => String(value).trim())
    .filter((value) => {
      const key = normalized_(value);
      if (
        !key ||
        ["__proto__", "constructor", "prototype"].includes(key) ||
        seen.has(key)
      )
        return false;
      seen.add(key);
      return true;
    });
}
function paymentOptions_(
  book,
  methods = paymentMethods_(book),
  records = paymentRecords_(book),
) {
  const options = Object.fromEntries(
    methods.filter((method) => method !== "Cash").map((method) => [method, []]),
  );
  records.forEach((r) => {
    if (r.active && Object.prototype.hasOwnProperty.call(options, r.method))
      options[r.method].push(r.name);
  });
  return options;
}
function addPaymentType(input) {
  const name = String(input?.name || "").trim();
  if (
    !name ||
    name.length > 60 ||
    ["__proto__", "constructor", "prototype"].includes(normalized_(name))
  )
    throw new Error("Enter a payment method name up to 60 characters.");
  return withWorkspaceWrite_(input, () => {
    const book = book_();
    const records = ensurePaymentStorage_(book);
    const existing = paymentMethods_(book).find(
      (method) => normalized_(method) === normalized_(name),
    );
    if (!existing) {
      const sheet = book.getSheetByName(workspaceConfig_().paymentTypesSheet);
      if (sheet.getMaxRows() < 2) sheet.insertRowsAfter(sheet.getMaxRows(), 1);
      const values = sheet
        .getRange(2, 1, sheet.getMaxRows() - 1, 1)
        .getDisplayValues();
      let row = 2;
      values.forEach((r, i) => {
        if (r[0].trim()) row = i + 3;
      });
      if (row > sheet.getMaxRows())
        sheet.insertRowsAfter(sheet.getMaxRows(), 1);
      literal_(sheet.getRange(row, 1), name);
      sheet.getRange(row, 1).setWrap(true);
      sheet.autoResizeRows(row, 1);
    }
    const methods = paymentMethods_(book);
    return {
      ok: true,
      name: existing || name,
      created: !existing,
      paymentMethods: methods,
      paymentOptions: paymentOptions_(book, methods, records),
    };
  });
}
function paymentValues_(book, input) {
  if (input.type === "income") return { paymentMethod: "", paymentDetail: "" };
  const paymentMethod = String(input.paymentMethod || ""),
    paymentDetail = String(input.paymentDetail || "").trim();
  // Blank metadata is supported for legacy entries and older deployed clients.
  if (input.paymentMethod === undefined && input.paymentDetail === undefined) {
    if (input.row && input.fingerprint) {
      const current = checkedTransaction_(book, input),
        c = workspaceConfig_().layout.journal;
      const r = current.sheet
        .getRange(current.row, 1, 1, journalWidth_())
        .getDisplayValues()[0];
      return {
        paymentMethod: r[c.paymentMethod - 1],
        paymentDetail: r[c.paymentDetail - 1],
      };
    }
    return { paymentMethod: "", paymentDetail: "" };
  }
  // Explicitly clearing the optional method also clears any stale detail on edits.
  if (!paymentMethod) return { paymentMethod: "", paymentDetail: "" };
  const methods = paymentMethods_(book);
  if (!methods.includes(paymentMethod))
    throw new Error("Choose a valid payment method.");
  if (paymentMethod === "Cash") return { paymentMethod, paymentDetail: "" };
  // Every payment method may be recorded without an account or app.
  if (!paymentDetail) return { paymentMethod, paymentDetail: "" };
  const active = (paymentOptions_(book, methods)[paymentMethod] || []).includes(
    paymentDetail,
  );
  // A removed name may be retained only on the same existing transaction.
  let retained = false;
  if (!active && input.row && input.fingerprint) {
    const current = checkedTransaction_(book, input);
    const c = workspaceConfig_().layout.journal;
    const r = current.sheet
      .getRange(current.row, 1, 1, journalWidth_())
      .getDisplayValues()[0];
    retained =
      r[c.paymentMethod - 1] === paymentMethod &&
      r[c.paymentDetail - 1] === paymentDetail;
  }
  if (!active && !retained)
    throw new Error("Choose an available payment account / app.");
  return { paymentMethod, paymentDetail };
}
// Read matching payment references under the write lock. A missing name means
// the whole method is being removed; otherwise clear only that account/app field.
function paymentReferencePlan_(book, method, name) {
  const c = workspaceConfig_().layout.journal;
  const firstColumn = Math.min(c.paymentMethod, c.paymentDetail);
  const lastColumn = Math.max(c.paymentMethod, c.paymentDetail);
  return Object.keys(workspaceConfig_().sheets).map(type => {
    const sheet = sheet_(book, type);
    if (sheet.getMaxColumns() < firstColumn) return { sheet, rows: [] };
    const width = Math.min(lastColumn, sheet.getMaxColumns()) - firstColumn + 1;
    const values = sheet.getRange(c.firstDataRow, firstColumn,
      sheet.getMaxRows() - c.firstDataRow + 1, width).getDisplayValues();
    const rows = values.flatMap((row, index) =>
      normalized_(row[c.paymentMethod - firstColumn]) === normalized_(method) &&
      (name === undefined || normalized_(row[c.paymentDetail - firstColumn]) === normalized_(name))
        ? [c.firstDataRow + index] : []);
    return { sheet, rows };
  });
}
function clearPaymentReferences_(plan, wholeMethod) {
  const c = workspaceConfig_().layout.journal;
  const columns = wholeMethod ? [c.paymentMethod, c.paymentDetail] : [c.paymentDetail];
  // Group adjacent columns only; custom layouts may have unrelated fields between them.
  const blocks = wholeMethod && Math.abs(c.paymentMethod - c.paymentDetail) > 1
    ? [{ start: c.paymentDetail, count: 1 }, { start: c.paymentMethod, count: 1 }]
    : consecutiveRows_(columns);
  // For separated fields, keep the method until its detail is cleared. A failed
  // second write can then still find the remaining references after refresh.
  for (const { sheet, rows } of plan)
    for (const { start, count } of consecutiveRows_(rows))
      for (const block of blocks)
        sheet.getRange(start, block.start, count, block.count).clearContent();
}
// Remove reusable payment accounts/apps and their transaction references; keep financial rows.
function managePaymentOption(input) {
  if (!input || !["add", "remove"].includes(input.action)) throw new Error("Choose add or remove.");
  const method = String(input.method || ""), name = String(input.name || "").trim();
  if (!method || !name || name.length > 100)
    throw new Error("Choose a payment method and enter an account / app name up to 100 characters.");
  return withWorkspaceWrite_(input, ({ book, existing, details }) => {
    const records = ensurePaymentStorage_(book), sheet = book.getSheetByName(workspaceConfig_().paymentMethodsSheet);
    if (input.action === "remove") {
      clearPaymentReferences_(paymentReferencePlan_(book, method, name), false);
      records.filter(record => record.method === method && normalized_(record.name) === normalized_(name))
        .sort((a, b) => b.row - a.row).forEach(record => sheet.deleteRow(record.row));
    } else {
      const current = records.find(record => record.method === method && normalized_(record.name) === normalized_(name));
      const row = current ? current.row : Math.max(1, ...records.map(record => record.row)) + 1;
      if (row > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), row - sheet.getMaxRows());
      if (details) writePaymentAccount_(sheet, row, details);
      literal_(sheet.getRange(row, 1), method);
      literal_(sheet.getRange(row, 2), existing ? existing.name : name);
      literal_(sheet.getRange(row, 3), "Yes");
    }
    const updated = paymentRecords_(book);
    return { ok: true, name: existing ? existing.name : name, paymentOptions: paymentOptions_(book, paymentMethods_(book), updated),
      accountDetails: paymentAccountDetails_(updated).find(record => record.method === method && normalized_(record.name) === normalized_(name)) || null };
  }, () => {
    const book = book_(), records = paymentRecords_(book);
    if (method === "Cash" || !paymentMethods_(book).includes(method)) throw new Error("Choose an available payment method.");
    const existing = records.find(record => record.method === method && normalized_(record.name) === normalized_(name));
    if (input.action === "remove" && !existing) throw new Error("This payment account / app is no longer available. Refresh the app.");
    // Reusing an existing name must not silently replace its saved metadata.
    const details = input.action === "add" && !existing && input.accountDetails !== undefined ? paymentAccountValues_(input.accountDetails) : null;
    const sheet = book.getSheetByName(workspaceConfig_().paymentMethodsSheet);
    if (details && sheet) paymentAccountStorage_(sheet);
    return { book, existing, details };
  });
}

// Add reusable lookup choices under the same owner authorization and write lock as journals.
// Existing names are reused, never remapped: changing a master category could alter history.
function addLookupOption(input) {
  if (!input || !["description", "category"].includes(input.kind))
    throw new Error("Choose a description or category.");
  if (
    !Object.prototype.hasOwnProperty.call(
      workspaceConfig_().lookupSheets,
      input.type,
    )
  )
    throw new Error("Choose a valid journal.");
  const name = String(input.name || "").trim();
  if (!name || name.length > workspaceConfig_().limits.descriptionLength)
    throw new Error(
      "Enter a name up to " +
        workspaceConfig_().limits.descriptionLength +
        " characters.",
    );
  return withWorkspaceWrite_(input, defaults => {
    const book = book_(),
      sheet = requiredSheet_(book, workspaceConfig_().lookupSheets[input.type]),
      c = workspaceConfig_().layout.lookup;
    const categories = lookupCategories_(sheet, input.type);
    const categoryName = String(input.newCategory || "").trim();
    if (categoryName.length > workspaceConfig_().limits.descriptionLength)
      throw new Error("The category name is too long.");
    const requestedCategory = categoryName || String(input.category || "").trim() ||
      (input.type === "investment" ? categories[0] : "");
    const category =
      categories.find(
        (value) => normalized_(value) === normalized_(requestedCategory),
      ) || requestedCategory;
    const mappings = mappingRows_(sheet);
    const existing =
      input.kind === "description" &&
      mappings.find(
        (r) => normalized_(r[c.description - 1]) === normalized_(name),
      );
    if (existing) {
      if (existing[c.category - 1].trim() !== category)
        throw new Error(
          "This description already exists with a different category. Its mapping has been kept.",
        );
      return {
        ok: true,
        created: false,
        name: existing[c.description - 1].trim(),
      };
    }
    if (input.kind === "description") {
      if (!category || (!categories.includes(category) && !categoryName))
        throw new Error("Choose a valid category or enter a new category.");
      const aliases =
        input.type === "expense" &&
        book.getSheetByName(workspaceConfig_().legacyItemAliasesSheet);
      if (
        aliases &&
        options_(aliases, 1).some(
          (value) => normalized_(value) === normalized_(name),
        )
      )
        throw new Error(
          "This is a historical description. Use its current name from the description list.",
        );
    }
    // Append only within the target columns; adjacent group lists and formulas stay in place.
    const appendText = (column, value) => {
      const values = sheet
        .getRange(
          c.firstDataRow,
          column,
          sheet.getMaxRows() - c.firstDataRow + 1,
          1,
        )
        .getDisplayValues();
      let row = c.firstDataRow;
      values.forEach((r, i) => {
        if (r[0].trim()) row = c.firstDataRow + i + 1;
      });
      if (row > sheet.getMaxRows())
        sheet.insertRowsAfter(sheet.getMaxRows(), 1);
      literal_(sheet.getRange(row, column), value);
      return row;
    };
    if (input.type === "investment") initializeInvestmentCategories_(sheet, book);
    if (input.kind === "category") {
      const existingCategory = categories.find(
        (value) => normalized_(value) === normalized_(name),
      );
      if (existingCategory)
        return { ok: true, created: false, name: existingCategory };
      const row = appendText(c.categoryOptions, name);
      sheet
        .getRange(
          c.firstDataRow,
          c.categoryOptions,
          row - c.firstDataRow + 1,
          1,
        )
        .sort([{ column: c.categoryOptions, ascending: true }]);
    } else {
      if (!categories.includes(category))
        appendText(c.categoryOptions, category);
      const row = appendText(c.description, name);
      literal_(sheet.getRange(row, c.category), category);
      const firstColumn = Math.min(c.description, c.category);
      sheet
        .getRange(
          c.firstDataRow,
          firstColumn,
          row - c.firstDataRow + 1,
          Math.abs(c.category - c.description) + 1,
        )
        .sort([
          { column: c.category, ascending: true },
          { column: c.description, ascending: true },
        ]);
    }
    if (defaults) storeDescriptionDefaults_(book, input.type, name, defaults);
    return { ok: true, created: true, name };
  }, () => {
    if (input.kind === "description") {
      const book = book_(), c = workspaceConfig_().layout.lookup;
      const exists = mappingRows_(requiredSheet_(book, workspaceConfig_().lookupSheets[input.type]))
        .some(row => normalized_(row[c.description - 1]) === normalized_(name));
      if (!exists) assertDescriptionJournal_(book, input.type, name);
      if (input.defaults !== undefined) return descriptionDefaults_(book, input.type, input.defaults);
    }
  });
}

// Replace only one independent master column. Literal writes prevent formula injection;
// neighboring descriptions, categories, groups, formatting, and validation stay in place.
function replaceChoiceColumn_(sheet, column, values, first = workspaceConfig_().layout.lookup.firstDataRow) {
  const current = sheet.getMaxRows() >= first
    ? sheet.getRange(first, column, sheet.getMaxRows() - first + 1, 1).getDisplayValues() : [];
  let used = 0;
  current.forEach((row, i) => { if (row[0]) used = i + 1; });
  const height = Math.max(used, values.length);
  if (!height) return;
  if (first + height - 1 > sheet.getMaxRows())
    sheet.insertRowsAfter(sheet.getMaxRows(), first + height - 1 - sheet.getMaxRows());
  sheet.getRange(first, column, height, 1).setRichTextValues(
    Array.from({ length: height }, (_, i) => [SpreadsheetApp.newRichTextValue()
      .setText(String(values[i] || "")).build()]),
  );
}
function lookupCategories_(sheet, type, rows) {
  const c = workspaceConfig_().layout.lookup;
  const categories = options_(sheet, c.categoryOptions, rows);
  // Older copies treated investments as fixed. The header marks an editable master,
  // so an intentionally empty list cannot silently resurrect the original default.
  if (type !== "investment" || categories.length ||
      sheet.getRange(1, c.categoryOptions).getDisplayValues()[0][0] === "Categories")
    return categories;
  const mapped = options_(sheet, c.category, rows);
  return mapped.length ? mapped : [workspaceConfig_().categories.investment];
}
function initializeInvestmentCategories_(sheet, book) {
  const c = workspaceConfig_().layout.lookup;
  if (sheet.getRange(1, c.categoryOptions).getDisplayValues()[0][0] === "Categories") return;
  replaceChoiceColumn_(sheet, c.categoryOptions, lookupCategories_(sheet, "investment"));
  // Older investment journals returned the fixed default category. Future native
  // entries now look up the chosen description; recorded results stay unchanged.
  const journal = sheet_(book, "investment"), j = workspaceConfig_().layout.journal;
  const height = journal.getMaxRows() - j.firstDataRow + 1;
  const inputs = journal.getRange(j.firstDataRow, 1, height, journalWidth_()).getValues();
  const formulas = journal.getRange(j.firstDataRow, j.category, height, 1).getFormulas();
  const lookupName = sheetName_(workspaceConfig_().lookupSheets.investment).replace(/'/g, "''");
  const descriptions = "'" + lookupName + "'!$" + columnA1_(c.description) + "$" + c.firstDataRow + ":$" + columnA1_(c.description);
  const categories = "'" + lookupName + "'!$" + columnA1_(c.category) + "$" + c.firstDataRow + ":$" + columnA1_(c.category);
  const updates = new Map();
  inputs.forEach((row, i) => {
    if (!formulas[i][0]) return;
    const index = j.firstDataRow + i;
    if (row[j.description - 1] || row[j.amount - 1] !== "" || row[j.date - 1]) {
      literal_(journal.getRange(index, j.category), row[j.category - 1]);
    } else {
      const description = columnA1_(j.description) + index;
      updates.set(index, '=IF(' + description + '="","",XLOOKUP(TRIM(' + description +
        '),ARRAYFORMULA(TRIM(' + descriptions + ')),' + categories + ',"",0))');
    }
  });
  for (const { start, count } of consecutiveRows_([...updates.keys()]))
    journal.getRange(start, j.category, count, 1).setFormulas(
      Array.from({ length: count }, (_, i) => [updates.get(start + i)]));
  literal_(sheet.getRange(1, c.categoryOptions), "Categories");
}
// Native-sheet entries may derive G from the reusable description mapping. Freeze
// those recorded results before changing that mapping; future rows keep their formulas.
function preserveRecordedCategories_(book, type, descriptions) {
  const sheet = sheet_(book, type), c = workspaceConfig_().layout.journal;
  const height = sheet.getMaxRows() - c.firstDataRow + 1;
  const inputs = sheet.getRange(c.firstDataRow, 1, height, journalWidth_()).getValues();
  const formulas = sheet.getRange(c.firstDataRow, c.category, height, 1).getFormulas();
  inputs.forEach((row, i) => {
    if (formulas[i][0] && descriptions.has(normalized_(row[c.description - 1])))
      literal_(sheet.getRange(c.firstDataRow + i, c.category), row[c.category - 1]);
  });
}
function managedChoicePlan_(input) {
  if (!input || !["edit", "remove"].includes(input.action) ||
      !["paymentType", "paymentName", "description", "category", "group"].includes(input.kind))
    throw new Error("Choose a valid Manage action.");
  if (input.action === "remove" && input.confirmed !== true)
    throw new Error("Confirm removal first.");
  const book = book_(), name = String(input.name || "").trim();
  const newName = input.action === "edit" ? String(input.newName || "").trim() : "";
  const limit = input.kind === "paymentType" ? 60 : input.kind === "paymentName" ? 100 :
    input.kind === "group" ? workspaceConfig_().limits.groupNameLength : workspaceConfig_().limits.descriptionLength;
  if (!name || (input.action === "edit" && (!newName || newName.length > limit)))
    throw new Error("Enter a name up to " + limit + " characters.");
  if (input.kind === "paymentType" &&
      ["__proto__", "constructor", "prototype"].includes(normalized_(newName)))
    throw new Error("Choose another payment method name.");
  const same = (a, b) => normalized_(a) === normalized_(b);
  const plan = { book, name, newName };
  if (input.kind === "group") {
    const sheet = requiredSheet_(book, workspaceConfig_().lookupSheets.expense);
    const column = workspaceConfig_().layout.lookup.trips;
    const groups = options_(sheet, column);
    if (!groups.includes(name)) throw new Error("This expense group changed. Refresh the app.");
    if (input.action === "edit" && groups.some(group => group !== name && same(group, newName)))
      throw new Error("That expense group already exists.");
    const journal = sheet_(book, "expense"), j = workspaceConfig_().layout.journal;
    const tags = journal.getRange(j.firstDataRow, j.trip,
      journal.getMaxRows() - j.firstDataRow + 1, 1).getDisplayValues();
    const taggedRows = tags.flatMap((row, index) =>
      same(row[0], name) ? [j.firstDataRow + index] : []);
    return { ...plan, sheet, column, groups, journal, taggedRows };
  }
  if (input.kind === "paymentType" || input.kind === "paymentName") {
    const methods = paymentMethods_(book), records = paymentRecords_(book);
    const method = input.kind === "paymentType" ? name : String(input.method || "");
    if (!methods.includes(method)) throw new Error("This payment method changed. Refresh the app.");
    const existing = input.kind === "paymentType" ? methods : records
      .filter(r => r.method === method && r.active).map(r => r.name);
    if (!existing.includes(name)) throw new Error("This choice changed. Refresh the app.");
    if (input.action === "edit" && existing.some(value => value !== name && same(value, newName)))
      throw new Error("That name already exists.");
    if (input.kind === "paymentType" && input.action === "edit" && newName === "Cash" &&
        records.some(record => record.method === method && !record.removed))
      throw new Error("Remove this method's saved accounts/apps before renaming it to Cash.");
    const details = input.kind === "paymentName" && input.action === "edit" && input.accountDetails !== undefined
      ? paymentAccountValues_(input.accountDetails) : null;
    if (details) {
      paymentAccountStorage_(book.getSheetByName(workspaceConfig_().paymentMethodsSheet));
      const previous = input.previousAccountDetails, current = records.find(record => record.method === method && record.name === name);
      if (previous !== undefined && (!previous || typeof previous !== "object" || Array.isArray(previous) ||
          ["kind", "cardType", "last4", "billingDay"].some(key => String(previous[key] || "") !== String(current[key] || ""))))
        throw new Error("This account's details changed. Refresh before saving.");
    }
    return { ...plan, methods, records, method, details,
      paymentReferences: input.action === "remove" ? paymentReferencePlan_(book, method,
        input.kind === "paymentType" ? undefined : name) : [] };
  }
  if (!Object.prototype.hasOwnProperty.call(workspaceConfig_().lookupSheets, input.type))
    throw new Error("Choose a valid journal.");
  const sheet = requiredSheet_(book, workspaceConfig_().lookupSheets[input.type]);
  const c = workspaceConfig_().layout.lookup;
  const categories = lookupCategories_(sheet, input.type);
  const mappings = mappingRows_(sheet).filter(row => row[c.description - 1].trim());
  const existing = input.kind === "category" ? categories : mappings.map(r => r[c.description - 1].trim());
  if (!existing.includes(name)) throw new Error("This choice changed. Refresh the app.");
  if (input.action === "edit" && existing.some(value => value !== name && same(value, newName)))
    throw new Error("That name already exists.");
  let category = "";
  if (input.kind === "description") {
    const matches = mappings.filter(r => same(r[c.description - 1], name));
    if (matches.some(r => r[c.category - 1].trim() !== input.previousCategory))
      throw new Error("This description changed. Refresh the app.");
    if (input.action === "edit") {
      if (!same(name, newName)) assertDescriptionJournal_(book, input.type, newName);
      category = String(input.category || "").trim();
      if (!categories.includes(category)) throw new Error("Choose a valid category.");
      const aliases = input.type === "expense" && book.getSheetByName(workspaceConfig_().legacyItemAliasesSheet);
      if (newName !== name && aliases && options_(aliases, 1).some(value => same(value, newName)))
        throw new Error("This is a historical description. Choose another name.");
    }
  }
  let lookupReferences = null;
  if (input.action === "remove" || input.kind === "category") {
    const journal = sheet_(book, input.type), j = workspaceConfig_().layout.journal;
    const target = input.kind === "description" ? j.description : j.category;
    const values = journal.getRange(j.firstDataRow, 1,
      journal.getMaxRows() - j.firstDataRow + 1, journalWidth_()).getValues();
    const rows = values.flatMap((row, index) => {
      const recorded = row[j.description - 1] || row[j.amount - 1] !== "" || row[j.date - 1];
      return recorded && same(row[target - 1], name) ? [j.firstDataRow + index] : [];
    });
    lookupReferences = { journal, target, rows };
  }
  const defaults = input.kind === "description" && input.action === "edit" && input.defaults !== undefined
    ? descriptionDefaults_(book, input.type, input.defaults) : null;
  return { ...plan, sheet, c, categories, mappings, category, lookupReferences, defaults };
}
// Removing a master choice clears its matching references; financial rows and amounts stay.
// Category and group renames update recorded references; description/payment edits retain history.
// Read-only validation runs before the retry marker; partial writes remain protected.
function manageChoice(input) {
  if (!input || typeof input !== "object") throw new Error("Choose a valid Manage action.");
  return withWorkspaceWrite_(input, plan => {
    const { book, name, newName } = plan;
    if (input.kind === "group") {
      if (input.action === "edit") writeGroupStatus_(book, newName, groupStatus_(book, name));
      // Update matching tags before the master name; interrupted changes can be
      // reconciled against the old choice. Never change entire financial rows.
      for (const { start, count } of consecutiveRows_(plan.taggedRows)) {
        const range = plan.journal.getRange(start, workspaceConfig_().layout.journal.trip, count, 1);
        if (input.action === "edit") {
          const text = SpreadsheetApp.newRichTextValue().setText(newName).build();
          range.setRichTextValues(Array.from({ length: count }, () => [text]));
        } else range.clearContent();
      }
      replaceChoiceColumn_(plan.sheet, plan.column,
        plan.groups.flatMap(group => normalized_(group) === normalized_(name)
          ? (input.action === "edit" ? [newName] : []) : [group]));
      if (input.action === "remove" || normalized_(name) !== normalized_(newName)) removeGroupStatus_(book, name);
      return { ok: true };
    }
    if (input.kind === "paymentType" || input.kind === "paymentName") {
      ensurePaymentStorage_(book);
      const records = paymentRecords_(book);
      const sheet = book.getSheetByName(workspaceConfig_().paymentMethodsSheet);
      const defaults = savedAmounts_(book);
      if (defaults.some(record => record.paymentMethod === plan.method &&
          (input.kind === "paymentType" || normalized_(record.paymentDetail) === normalized_(name)))) {
        writeSavedAmounts_(book, defaults.map(record => {
          if (record.paymentMethod !== plan.method ||
              (input.kind === "paymentName" && normalized_(record.paymentDetail) !== normalized_(name))) return record;
          return { ...record,
            paymentMethod: input.kind === "paymentType"
              ? (input.action === "edit" ? newName : "") : record.paymentMethod,
            paymentDetail: input.kind === "paymentName" && input.action === "edit" ? newName :
              (input.kind === "paymentType" && input.action === "edit" ? record.paymentDetail : "") };
        }));
      }
      const affected = records.filter(r => r.method === plan.method &&
        (input.kind === "paymentType" || normalized_(r.name) === normalized_(name)));
      if (input.action === "remove") {
        clearPaymentReferences_(plan.paymentReferences, input.kind === "paymentType");
        affected.sort((a, b) => b.row - a.row).forEach(r => sheet.deleteRow(r.row));
      } else {
        affected.forEach(r => {
          if (plan.details) writePaymentAccount_(sheet, r.row, plan.details);
          literal_(sheet.getRange(r.row, input.kind === "paymentType" ? 1 : 2), newName);
        });
      }
      if (input.kind === "paymentType") {
        replaceChoiceColumn_(book.getSheetByName(workspaceConfig_().paymentTypesSheet), 1,
          plan.methods.flatMap(value => value === name ? (input.action === "remove" ? [] : [newName]) : [value]), 2);
      }
    } else {
      const { sheet, c, mappings, categories, category } = plan;
      const affectedDescriptions = new Set(mappings.filter(row => input.kind === "description"
        ? normalized_(row[c.description - 1]) === normalized_(name)
        : normalized_(row[c.category - 1]) === normalized_(name))
        .map(row => normalized_(row[c.description - 1])));
      preserveRecordedCategories_(book, input.type, affectedDescriptions);
      if (input.type === "investment") initializeInvestmentCategories_(sheet, book);
      // Keep both names valid while the journal and saved descriptions are
      // updated. Flush the dropdown source before writing validated cells.
      const renamingCategory = input.kind === "category" && input.action === "edit";
      if (renamingCategory && newName !== name) {
        replaceChoiceColumn_(sheet, c.categoryOptions, [...categories, newName]);
        SpreadsheetApp.flush();
      }
      if (plan.lookupReferences) {
        const { journal, target, rows } = plan.lookupReferences;
        for (const { start, count } of consecutiveRows_(rows)) {
          const range = journal.getRange(start, target, count, 1);
          if (input.action === "edit") {
            const text = SpreadsheetApp.newRichTextValue().setText(newName).build();
            range.setRichTextValues(Array.from({ length: count }, () => [text]));
          } else range.clearContent();
        }
      }
      const next = mappings.flatMap(row => {
        const description = row[c.description - 1].trim(), oldCategory = row[c.category - 1].trim();
        if (input.kind === "description" && normalized_(description) === normalized_(name))
          return input.action === "remove" ? [] : [{ description: newName, category }];
        return [{ description, category: input.kind === "category" && normalized_(oldCategory) === normalized_(name)
          ? (input.action === "edit" ? newName : category) : oldCategory }];
      }).sort((a, b) => a.category.localeCompare(b.category) || a.description.localeCompare(b.description));
      if (input.kind === "description") {
        const presets = savedAmounts_(book);
        if (presets.some(record => record.type === input.type && normalized_(record.description) === normalized_(name)))
          writeSavedAmounts_(book, presets.flatMap(record =>
            record.type === input.type && normalized_(record.description) === normalized_(name)
              ? (input.action === "remove" ? [] : [{ ...record, description: newName }]) : [record]));
      }
      if (plan.defaults) storeDescriptionDefaults_(book, input.type, newName, plan.defaults);
      replaceChoiceColumn_(sheet, c.description, next.map(row => row.description));
      replaceChoiceColumn_(sheet, c.category, next.map(row => row.category));
      if (input.kind === "category") {
        replaceChoiceColumn_(sheet, c.categoryOptions, categories.flatMap(value => value === name
          ? (input.action === "remove" ? [] : [newName]) : [value]).sort());
      }
    }
    return { ok: true };
  }, () => managedChoicePlan_(input));
}


// One row per description, with an explicit journal and JSON numeric amounts.
// Reading an older workbook never creates a sheet.
function savedAmounts_(book) {
  const sheet = book.getSheetByName(workspaceConfig_().savedAmountsSheet);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, Math.min(5, sheet.getMaxColumns())).getValues().flatMap(row => {
    try {
      const amounts = JSON.parse(row[2]);
      if (!Array.isArray(amounts)) return [];
      return [{ type: String(row[0]), description: String(row[1]), paymentMethod: String(row[3] || ""), paymentDetail: String(row[4] || ""), amounts:
        amounts.filter(value => typeof value === "number" && isFinite(value) && value > 0 &&
          value <= workspaceConfig_().limits.maximumAmount) }];
    } catch (error) { return []; }
  });
}
function writeSavedAmounts_(book, records) {
  let sheet = book.getSheetByName(workspaceConfig_().savedAmountsSheet);
  if (!sheet) sheet = book.insertSheet(workspaceConfig_().savedAmountsSheet);
  const height = Math.max(sheet.getLastRow(), records.length + 1);
  if (height > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), height - sheet.getMaxRows());
  if (sheet.getMaxColumns() < 5) sheet.insertColumnsAfter(sheet.getMaxColumns(), 5 - sheet.getMaxColumns());
  const rows = [["Journal", "Description", "Amounts", "Payment method", "Account / app"], ...records.map(record =>
    [record.type, record.description, JSON.stringify(record.amounts), record.paymentMethod || "", record.paymentDetail || ""])];
  sheet.getRange(1, 1, height, 5).setRichTextValues(Array.from({ length: height }, (_, i) =>
    (rows[i] || ["", "", "", "", ""]).map(value => SpreadsheetApp.newRichTextValue().setText(value).build())));
}
function saveDescriptionAmounts(input) {
  return withWorkspaceWrite_(input, plan => {
    writeSavedAmounts_(plan.book, plan.records);
    return { ok: true };
  }, () => {
    const book = book_(), type = input.type, description = String(input.description || "").trim();
    if (!Object.prototype.hasOwnProperty.call(workspaceConfig_().lookupSheets, type))
      throw new Error("Choose a journal.");
    const c = workspaceConfig_().layout.lookup;
    if (!mappingRows_(requiredSheet_(book, workspaceConfig_().lookupSheets[type]))
        .some(row => normalized_(row[c.description - 1]) === normalized_(description)))
      throw new Error("Choose an existing description.");
    if (!Array.isArray(input.amounts) || input.amounts.length > 20 ||
        input.amounts.some(value => typeof value !== "number" || !isFinite(value) ||
          value <= 0 || value > workspaceConfig_().limits.maximumAmount ||
          Math.abs(value * 100 - Math.round(value * 100)) > 0.000001))
      throw new Error("Enter up to 20 amounts greater than zero, with at most two decimal places.");
    const records = savedAmounts_(book).filter(record =>
      record.type !== type || normalized_(record.description) !== normalized_(description));
    const existing = savedAmounts_(book).find(record => record.type === type &&
      normalized_(record.description) === normalized_(description));
    if (input.amounts.length || existing?.paymentMethod)
      records.push({ ...existing, type, description, amounts: [...new Set(input.amounts)] });
    return { book, records };
  });
}


function descriptionDefaults_(book, type, input) {
  if (!input || !Array.isArray(input.amounts) || input.amounts.length > 20 ||
      input.amounts.some(value => typeof value !== "number" || !isFinite(value) ||
        value <= 0 || value > workspaceConfig_().limits.maximumAmount ||
        Math.abs(value * 100 - Math.round(value * 100)) > 0.000001))
    throw new Error("Enter up to 20 positive amounts with at most two decimal places.");
  return { amounts: [...new Set(input.amounts)], ...paymentValues_(book, {
    type, paymentMethod: input.paymentMethod || "", paymentDetail: input.paymentDetail || ""
  }) };
}
function storeDescriptionDefaults_(book, type, description, defaults) {
  const records = savedAmounts_(book).filter(record =>
    record.type !== type || normalized_(record.description) !== normalized_(description));
  if (defaults.amounts.length || defaults.paymentMethod)
    records.push({ type, description, ...defaults });
  if (records.length || book.getSheetByName(workspaceConfig_().savedAmountsSheet))
    writeSavedAmounts_(book, records);
}


// Recurring schedules and permanent occurrence receipts belong to this workbook.
// Receipts survive transaction deletion and ordinary retry-receipt cleanup.
function automaticDate_(value, zone) {
  const date = typeof value === "string" ? value.trim() : dateString_(value, zone);
  try { dateSerial_(date); return date; }
  catch (error) { return ""; }
}
function automaticEntries_(book) {
  const sheet = book.getSheetByName(workspaceConfig_().automaticEntriesSheet);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, Math.min(15, sheet.getMaxColumns())).getValues().flatMap((row, index) => {
    if (!row[0]) return [];
    return [{ id: String(row[0]), type: String(row[1]), description: String(row[2]), amount: Number(row[3]),
      category: String(row[4]), firstDate: automaticDate_(row[5], book.getSpreadsheetTimeZone()), paymentMethod: String(row[6] || ""),
      paymentDetail: String(row[7] || ""), trip: String(row[8] || ""), notes: String(row[9] || ""),
      active: row[10] === "Yes", deleted: row[11] === "Yes",
      repeatEvery: row[12] === undefined || row[12] === "" ? 1 : Number(row[12]),
      repeatUnit: String(row[13] || "months"),
      endDate: row[14] !== undefined && row[14] !== "" && row[14] !== null ? (automaticDate_(row[14], book.getSpreadsheetTimeZone()) || "invalid") : "", storageRow: index + 2 }];
  });
}
function automaticStorage_(book, name, headers) {
  let sheet = book.getSheetByName(name);
  if (!sheet) {
    sheet = book.insertSheet(name);
    if (sheet.getMaxColumns() < headers.length)
      sheet.insertColumnsAfter(sheet.getMaxColumns(), headers.length - sheet.getMaxColumns());
    headers.forEach((header, index) => literal_(sheet.getRange(1, index + 1), header));
  }
  return sheet;
}
function saveAutomaticEntry(input) {
  return withWorkspaceWrite_(input, plan => {
    const sheet = automaticStorage_(plan.book, workspaceConfig_().automaticEntriesSheet, ["Schedule ID", "Journal", "Description", "Amount", "Category", "First due date", "Payment method", "Account / app", "Expense group", "Notes", "Active", "Removed", "Repeat every", "Repeat unit", "End date"]);
    if (sheet.getMaxColumns() < 15) sheet.insertColumnsAfter(sheet.getMaxColumns(), 15 - sheet.getMaxColumns());
    const headers = sheet.getRange(1, 13, 1, 3).getValues()[0];
    ["Repeat every", "Repeat unit", "End date"].forEach((header, index) => {
      if (!headers[index]) literal_(sheet.getRange(1, 13 + index), header);
    });
    const row = plan.existing?.storageRow || sheet.getLastRow() + 1;
    if (row > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), row - sheet.getMaxRows());
    // A partial schedule edit must never leave a mixed configuration active.
    literal_(sheet.getRange(row, 11), "No");
    SpreadsheetApp.flush();
    const record = plan.record;
    const values = [record.id, record.type, record.description, record.amount, record.category, record.firstDate,
      record.paymentMethod || "", record.paymentDetail || "", record.trip || "", record.notes || "",
      record.active ? "Yes" : "No", record.deleted ? "Yes" : "No", record.repeatEvery, record.repeatUnit, record.endDate || ""];
    values.forEach((value, index) => {
      if (index === 10) return;
      if (index === 3 || index === 12) sheet.getRange(row, index + 1).setValue(value);
      else literal_(sheet.getRange(row, index + 1), value);
    });
    SpreadsheetApp.flush();
    literal_(sheet.getRange(row, 11), record.active ? "Yes" : "No");
    return { ok: true };
  }, () => {
    const book = book_(), existing = input.id && automaticEntries_(book).find(record => record.id === input.id && !record.deleted);
    if (input.id && !existing) throw new Error("This schedule changed. Refresh before saving.");
    if (["pause", "resume", "remove"].includes(input.action)) {
      if (!existing) throw new Error("Choose a schedule.");
      return { book, existing, record: { ...existing, active: input.action === "resume", deleted: input.action === "remove" } };
    }
    if (input.action !== "save") throw new Error("Choose a schedule action.");
    if (!Object.prototype.hasOwnProperty.call(workspaceConfig_().sheets, input.type))
      throw new Error("Choose a journal.");
    const values = transactionValues_(book, { ...input, date: input.firstDate });
    if (!values.match) throw new Error("Choose an existing description.");
    const recurrence = automaticRecurrence_(input.repeatEvery ?? existing?.repeatEvery, input.repeatUnit ?? existing?.repeatUnit);
    const endDate = input.endDate === undefined ? existing?.endDate || "" : String(input.endDate).trim();
    if (endDate) { dateSerial_(endDate); if (endDate < input.firstDate) throw new Error("End date must be on or after the first due date."); }
    const record = { endDate, id: existing?.id || input.requestId, active: existing ? existing.active : true, ...recurrence,
      type: input.type, description: values.description, amount: values.amount,
      category: values.category, trip: values.trip || "", notes: values.notes,
      paymentMethod: values.paymentMethod, paymentDetail: values.paymentDetail,
      firstDate: input.firstDate };
    return { book, existing, record };
  });
}
// Legacy schedules without these two columns repeat monthly.
function automaticRecurrence_(repeatEvery = 1, repeatUnit = "months") {
  const interval = Number(repeatEvery);
  if (!["weeks", "months"].includes(repeatUnit) || !Number.isInteger(interval) || interval < 1 || interval > 120)
    throw new Error("Choose a repeat interval from 1 to 120 weeks or months.");
  return { repeatEvery: interval, repeatUnit };
}
function automaticDueDates_(firstDate, today, repeatEvery = 1, repeatUnit = "months", endDate = "") {
  const recurrence = automaticRecurrence_(repeatEvery, repeatUnit), dates = [];
  if (!/^\d{4}-\d{2}-\d{2}$/.test(firstDate)) return dates;
  const year = Number(firstDate.slice(0, 4));
  const month = Number(firstDate.slice(5, 7)) - 1, day = Number(firstDate.slice(8, 10));
  const start = new Date(Date.UTC(year, month, day));
  if (start.toISOString().slice(0, 10) !== firstDate) return dates;
  for (let occurrence = 0; ; occurrence++) {
    let due;
    if (recurrence.repeatUnit === "weeks") {
      due = new Date(start.getTime() + occurrence * recurrence.repeatEvery * 7 * 86400000);
    } else {
      const target = month + occurrence * recurrence.repeatEvery;
      const last = new Date(Date.UTC(year, target + 1, 0)).getUTCDate();
      due = new Date(Date.UTC(year, target, Math.min(day, last)));
    }
    const date = due.toISOString().slice(0, 10);
    if (due.getUTCFullYear() > 9999 || date > today || (endDate && date > endDate)) break;
    dates.push(date);
  }
  return dates;
}
function automaticToday_(book) {
  return Utilities.formatDate(new Date(), book.getSpreadsheetTimeZone(), "yyyy-MM-dd");
}
function processAutomaticEntries_(book) {
  const schedules = automaticEntries_(book).filter(record => record.active && !record.deleted);
  if (!schedules.length) return [];
  const today = automaticToday_(book);
  const sheet = automaticStorage_(book, workspaceConfig_().automaticRunsSheet, ["Occurrence", "Status", "Scheduled date"]);
  const runs = new Map(sheet.getLastRow() < 2 ? [] :
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues().map(row => {
      let key = String(row[0]);
      const date = automaticDate_(row[2], book.getSpreadsheetTimeZone());
      // Resolve old month receipts to their exact scheduled date without rewriting history.
      if (/:\d{4}-\d{2}$/.test(key) && date && key.endsWith(":" + date.slice(0, 7)))
        key = key.slice(0, -7) + date;
      return [key, String(row[1])];
    }));
  const errors = [];
  let remaining = 24;
  for (const schedule of schedules) {
    try {
      dateSerial_(schedule.firstDate);
      if (schedule.endDate) { dateSerial_(schedule.endDate); if (schedule.endDate < schedule.firstDate) throw new Error("Invalid end date"); }
    }
    catch (error) {
      errors.push(schedule.description + ": choose a valid first due date and optional end date in Manage → Automatic entries.");
      continue;
    }
    let dates;
    try { dates = automaticDueDates_(schedule.firstDate, today, schedule.repeatEvery, schedule.repeatUnit, schedule.endDate); }
    catch (error) { errors.push(schedule.description + ": " + error.message); continue; }
    for (const date of dates) {
      const key = schedule.id + ":" + date;
      const receipt = runs.get(key) || runs.get(schedule.id + ":" + date.slice(0, 7));
      if (receipt) {
        if (receipt !== "Added") errors.push(schedule.description + " · " + date + ": result uncertain. Check the journal before adding manually.");
        continue;
      }
      if (remaining-- <= 0) {
        errors.push("More automatic entries are due. Refresh again to continue.");
        return errors;
      }
      let row;
      try {
        const values = transactionValues_(book, { ...schedule, date });
        if (!values.match) throw new Error("This description was removed. Edit or pause the schedule.");
        row = sheet.getLastRow() + 1;
        if (row > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), row - sheet.getMaxRows());
        literal_(sheet.getRange(row, 1), key);
        literal_(sheet.getRange(row, 2), "Started");
        literal_(sheet.getRange(row, 3), date);
        SpreadsheetApp.flush();
        runs.set(key, "Started");
        const journal = sheet_(book, schedule.type);
        const result = appendTransaction_(book, journal, values, schedule.type);
        literal_(journal.getRange(result.row, workspaceConfig_().layout.journal.reviewNote),
          "Automatic entry: " + schedule.description + " · " + date + ". Please review.");
        SpreadsheetApp.flush();
        literal_(sheet.getRange(row, 2), "Added");
        SpreadsheetApp.flush();
        runs.set(key, "Added");
      } catch (error) {
        errors.push(schedule.description + " · " + date + ": " + error.message +
          (row ? " Check the journal before adding manually; this occurrence will not retry." : " Edit or pause this schedule in Manage."));
      }
    }
  }
  return errors;
}

// Exact occurrence matching avoids amount-only guesses and scanning every past due date.
function automaticOccursOn_(schedule, date) {
  try {
    const days = dateSerial_(date) - dateSerial_(schedule.firstDate), recurrence = automaticRecurrence_(schedule.repeatEvery, schedule.repeatUnit);
    if (days < 0 || (schedule.endDate && date > schedule.endDate)) return false;
    if (recurrence.repeatUnit === "weeks") return days % (7 * recurrence.repeatEvery) === 0;
    const [year, month, day] = date.split("-").map(Number), [firstYear, firstMonth, firstDay] = schedule.firstDate.split("-").map(Number),
      months = (year - firstYear) * 12 + month - firstMonth;
    return months >= 0 && months % recurrence.repeatEvery === 0 && day === Math.min(firstDay, new Date(Date.UTC(year, month, 0)).getUTCDate());
  } catch (_) { return false; }
}
function gmailAutomaticContext_(book) {
  const schedules = automaticEntries_(book).filter(record => record.active && !record.deleted),
    sheet = schedules.length ? book.getSheetByName(workspaceConfig_().automaticRunsSheet) : null;
  const runs = !sheet || sheet.getLastRow() < 2 ? [] : sheet.getRange(2, 1, sheet.getLastRow() - 1, Math.min(4, sheet.getMaxColumns())).getValues().map((row, index) => ({
    key: String(row[0]), status: String(row[1]), date: automaticDate_(row[2], book.getSpreadsheetTimeZone()), gmailId: String(row[3] || ""), row: index + 2
  }));
  return { schedules, sheet, runs, entries: [] };
}
function gmailAutomaticPlan_(context, parsed, match, source) {
  const schedules = context.schedules.filter(schedule => schedule.type === match.type && normalized_(schedule.description) === normalized_(match.description) &&
    schedule.amount === parsed.amount && automaticOccursOn_(schedule, parsed.date) &&
    (!schedule.paymentMethod || !source.method || normalized_(schedule.paymentMethod) === normalized_(source.method)) &&
    (!schedule.paymentDetail || !source.detail || normalized_(schedule.paymentDetail) === normalized_(source.detail)));
  if (!schedules.length) return null;
  if (schedules.length !== 1) return { issue: "More than one automatic schedule matches this alert. Check them before adding a transaction." };
  const schedule = schedules[0], key = schedule.id + ":" + parsed.date,
    receipts = context.runs.filter(run => run.key === key || (run.key === schedule.id + ":" + parsed.date.slice(0, 7) && run.date === parsed.date));
  if (receipts.length > 1) return { issue: "This automatic occurrence has multiple receipts. Check the journal before adding it." };
  const receipt = receipts[0];
  if (receipt && (receipt.status !== "Added" || receipt.gmailId)) return { issue: receipt.gmailId
    ? "This automatic occurrence already has a Gmail alert. Check the original entry before adding another."
    : "This automatic occurrence has an uncertain result. Check the journal before adding it." };
  const entries = context.entries.filter(entry => entry.type === match.type && entry.date === parsed.date &&
    normalized_(entry.values[workspaceConfig_().layout.journal.description - 1]) === normalized_(match.description) &&
    Number(entry.values[workspaceConfig_().layout.journal.amount - 1]) === parsed.amount);
  if (receipt && (entries.length !== 1 || !String(entries[0].values[workspaceConfig_().layout.journal.reviewNote - 1] || "").startsWith("Automatic entry:")))
    return { issue: "The scheduled transaction was removed or changed, or its match is ambiguous. Check it before adding this alert." };
  if (!receipt && entries.length) return { issue: "A matching transaction already exists. Check it before adding this automatic occurrence." };
  return { schedule, key, receipt, entry: entries[0] || null };
}
function gmailAutomaticStorage_(book, context) {
  const headers = ["Occurrence", "Status", "Scheduled date", "Gmail message ID"],
    sheet = context.sheet || automaticStorage_(book, workspaceConfig_().automaticRunsSheet, headers.slice(0, 3));
  if (sheet.getMaxColumns() < 4) sheet.insertColumnsAfter(sheet.getMaxColumns(), 4 - sheet.getMaxColumns());
  const actual = sheet.getRange(1, 1, 1, 4).getValues()[0];
  if (headers.slice(0, 3).some((header, i) => actual[i] !== header) || (actual[3] && actual[3] !== headers[3]) ||
      (!actual[3] && context.runs.some(run => run.gmailId))) throw new Error("Keep Automatic Entry Runs columns A–D unchanged; column D stores the linked Gmail message ID.");
  if (!actual[3]) literal_(sheet.getRange(1, 4), headers[3]);
  context.sheet = sheet;
  return sheet;
}

function gmailCommitMatch_(book, context, combined, values, record, gmailSheet, reviewed = false) {
  const c = workspaceConfig_().layout.journal, type = record.type,
    automaticSheet = combined ? gmailAutomaticStorage_(book, context) : null;
  let occurrence = combined?.receipt;
  if (combined) {
    if (!occurrence) {
      const row = automaticSheet.getLastRow() + 1;
      if (row > automaticSheet.getMaxRows()) automaticSheet.insertRowsAfter(automaticSheet.getMaxRows(), row - automaticSheet.getMaxRows());
      occurrence = { key: combined.key, status: "Started", date: record.date, gmailId: record.id, row };
      [occurrence.key, occurrence.status, occurrence.date, occurrence.gmailId].forEach((value, i) => literal_(automaticSheet.getRange(row, i + 1), value));
      context.runs.push(occurrence);
    } else literal_(automaticSheet.getRange(occurrence.row, 4), record.id);
    occurrence.gmailId = record.id;
    SpreadsheetApp.flush();
  }
  const journal = sheet_(book, type), existing = combined?.entry,
    result = existing ? { ok: true, type, row: existing.row } : appendTransaction_(book, journal, values, type);
  if (!existing && combined) literal_(journal.getRange(result.row, c.decision), "Pending");
  if (existing) {
    if (reviewed) writeTransaction_(journal, existing.row, values, type);
    else {
      literal_(journal.getRange(existing.row, c.notes), values.notes);
      if (existing.values[c.decision - 1] !== "Okay") {
        if (!existing.values[c.paymentMethod - 1]) literal_(journal.getRange(existing.row, c.paymentMethod), values.paymentMethod);
        if (!existing.values[c.paymentDetail - 1]) literal_(journal.getRange(existing.row, c.paymentDetail), values.paymentDetail);
      }
    }
  }
  gmailFinish_(book, gmailSheet, record, result, reviewed, combined ? combined.key : "");
  if (combined) {
    literal_(automaticSheet.getRange(occurrence.row, 2), "Added");
    SpreadsheetApp.flush(); occurrence.status = "Added";
  }
  return result;
}

// Gmail is opt-in and read-only. Only explicit alert sources are scanned; the
// permanent workbook ledger prevents re-import after deletion or uncertain writes.
const GMAIL_LEDGER_ = "Gmail Imports";
const GMAIL_HEADERS_ = ["Message ID", "Status", "Received", "Source ID", "Merchant", "Date", "Amount", "Currency", "Issue", "Description", "Journal"];
function gmailSettings_() { return workspaceRecord_()?.gmailImports || { enabled: false, sources: [] }; }
function gmailState_() {
  try {
    const value = JSON.parse(PropertiesService.getScriptProperties().getProperty("kashlo:gmail:scan") || "{}");
    return value.workbook === workspaceConfig_().spreadsheetId ? value : {};
  } catch (error) { return {}; }
}
function gmailSaveState_(state) {
  PropertiesService.getScriptProperties().setProperty("kashlo:gmail:scan", JSON.stringify({ ...state, workbook: workspaceConfig_().spreadsheetId }));
}
function gmailRecords_(book) {
  const sheet = book.getSheetByName(GMAIL_LEDGER_), zone = book.getSpreadsheetTimeZone();
  if (sheet && (sheet.getMaxColumns() < GMAIL_HEADERS_.length ||
      sheet.getRange(1, 1, 1, GMAIL_HEADERS_.length).getValues()[0].some((value, i) => value !== GMAIL_HEADERS_[i])))
    throw new Error("The Gmail Imports sheet has an unexpected layout. Keep its receipt columns unchanged.");
  return !sheet || sheet.getLastRow() < 2 ? [] : sheet.getRange(2, 1, sheet.getLastRow() - 1, GMAIL_HEADERS_.length).getValues().map((r, i) => ({
    id: String(r[0]), status: String(r[1]), received: automaticDate_(r[2], zone), source: String(r[3]), merchant: String(r[4]), date: automaticDate_(r[5], zone),
    amount: r[6], currency: String(r[7]), issue: String(r[8]), description: String(r[9]), type: String(r[10]), row: i + 2
  })).filter(record => record.id);
}
function gmailSnapshot_(book) {
  const settings = gmailSettings_(), state = gmailState_();
  const pending = gmailRecords_(book).filter(r => ["Issue", "Started"].includes(r.status));
  return { enabled: !!settings.enabled, sources: settings.sources || [], startDate: settings.startDate || "", version: settings.version || 0,
    scheduledTimeZone: settings.timeZone || "", lastRun: state.lastRun || "", error: state.error || "", more: !!state.until,
    manualScan: state.manual && state.manual.version === settings.version ? { startDate: state.manual.startDate, endDate: state.manual.endDate,
      more: !!state.manual.until, lastRun: state.manual.lastRun || "" } : null,
    issueCount: pending.length, issues: pending.slice(0, 100).map(r => ({ ...r, issue: r.status === "Started"
      ? "An import may have started. Check the journals before dismissing this issue; it will not be retried automatically." : r.issue })) };
}
function gmailNote_(notes) {
  const marker = "Added automatically from Gmail.", text = String(notes || "").trim();
  return text.includes(marker) ? text : (text ? text + "\n" : "") + marker;
}
function gmailImportNotes_(parsed, source, existing = "") {
  let notes = gmailNote_(existing);
  if (parsed.details) notes += "\n" + parsed.details;
  if (parsed.direction === "credit" && source) notes += "\nReceived via " + source.method + (source.detail ? " · " + source.detail : "") + " (configured label)";
  return notes;
}
function gmailPayeeKey_(value) {
  return normalized_(String(value || "").replace(/\s+/g, " "));
}
function gmailSourceDescription_(book, description, types) {
  const c = workspaceConfig_().layout.lookup;
  const matches = types.flatMap(type => {
    const lookup = requiredSheet_(book, workspaceConfig_().lookupSheets[type]), rows = mappingRows_(lookup, [c.categoryOptions]),
      categories = lookupCategories_(lookup, type, rows);
    return rows.filter(row => normalized_(row[c.description - 1]) === normalized_(description) && categories.includes(String(row[c.category - 1])))
      .map(row => String(row[c.description - 1]));
  });
  if (matches.length !== 1) throw new Error(types.length === 1 ? "Choose a saved income description with a valid category for interest receipts."
    : "Choose a saved expense or investment description with a valid category for this bank rule.");
  return matches[0];
}
function gmailResolution_(book, id) {
  const record = gmailRecords_(book).find(r => r.id === id);
  if (!record || record.status !== "Issue") throw new Error("This import is no longer awaiting correction. Refresh Review.");
  return { sheet: book.getSheetByName(GMAIL_LEDGER_), record };
}
function gmailMark_(sheet, record, status) {
  literal_(sheet.getRange(record.row, 2), status);
  SpreadsheetApp.flush();
  record.status = status;
}
function gmailFinish_(book, sheet, record, result, reviewed = false, occurrence = "") {
  literal_(sheet_(book, result.type).getRange(result.row, workspaceConfig_().layout.journal.reviewNote), "Gmail import: " + record.id + (occurrence ? "\nAutomatic entry: " + occurrence + "\nFound in Gmail and automatic schedule. One transaction." : ""));
  if (reviewed) literal_(sheet_(book, result.type).getRange(result.row, workspaceConfig_().layout.journal.decision), "Okay");
  SpreadsheetApp.flush();
  gmailMark_(sheet, record, "Imported");
}
function dismissGmailIssue(input) {
  return withWorkspaceWrite_(input, ({ sheet, record }) => {
    gmailMark_(sheet, record, "Ignored"); return { ok: true };
  }, () => {
    const book = book_(), record = gmailRecords_(book).find(r => r.id === input.messageId);
    if (!record || !["Issue", "Started"].includes(record.status)) throw new Error("Refresh Review; this issue has already changed.");
    return { sheet: book.getSheetByName(GMAIL_LEDGER_), record };
  });
}
function saveGmailImports(input) {
  return withWorkspaceWrite_(input, plan => {
    const record = workspaceRecord_(), previous = record.gmailImports;
    let trigger;
    if (plan.enabled) {
      // The API identity must match this private deployment, including manual scans.
      trigger = ScriptApp.newTrigger("scheduledGmailImport").timeBased().atHour(1).nearMinute(0).everyDays(1).inTimezone(record.timeZone).create();
    }
    const settings = { ...plan, version: (previous?.version || 0) + 1, triggerId: trigger ? trigger.getUniqueId() : "", timeZone: record.timeZone };
    try {
      PropertiesService.getScriptProperties().setProperty(WORKSPACE_SETTINGS_KEY_, JSON.stringify({ ...record, gmailImports: settings }));
    } catch (error) {
      if (trigger) ScriptApp.deleteTrigger(trigger);
      throw error;
    }
    // Only our own obsolete triggers are removed; other project schedules stay intact.
    if (plan.enabled || previous?.triggerId) {
      try {
        ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "scheduledGmailImport" && t.getUniqueId() !== settings.triggerId)
          .forEach(t => ScriptApp.deleteTrigger(t));
      } catch (error) {
        // Saved disabled settings stop old handlers even if consent was revoked.
        // The next authorized enable cleans up any remaining obsolete triggers.
        if (plan.enabled) throw error;
      }
    }
    return { ok: true };
  }, () => {
    const old = gmailSettings_(), sources = input.sources;
    if (input.version !== (old.version || 0)) throw new Error("Gmail settings changed. Refresh before saving.");
    if (typeof input.enabled !== "boolean" || !Array.isArray(sources) || sources.length > 10) throw new Error("Choose up to 10 alert sources.");
    const book = book_(), options = paymentOptions_(book), seen = new Set(), seenIds = new Set();
    const checked = sources.map(source => {
      if (!source || typeof source !== "object" || Array.isArray(source)) throw new Error("Choose a valid alert source.");
      const sender = String(source.sender || "").trim().toLowerCase(), last4 = String(source.last4 || ""),
        method = String(source.method || ""), detail = String(source.detail || ""), channel = source.channel,
        payee = channel === "bank" ? String(source.payee || "").trim() : "",
        mandate = channel === "bank" ? String(source.mandate || "").trim().toUpperCase() : "";
      if (!/^[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}$/.test(sender) || sender.length > 160 || !(channel === "interest" ? last4 === "" : /^\d{4}$/.test(last4)) ||
          !["card", "upi", "bank", "interest"].includes(channel) || !Object.prototype.hasOwnProperty.call(options, method) ||
          (detail && !options[method].includes(detail)))
        throw new Error("Choose a payment method, a valid alert sender and alert type. Card, UPI and Bank alerts require the last four digits; interest receipts use no suffix. Select a saved account/app or leave it blank.");
      if (payee && (payee.length < 3 || payee.length > 150)) throw new Error("Enter payee text between 3 and 150 characters.");
      if (mandate && !/^[A-Z0-9-]{4,80}$/.test(mandate)) throw new Error("Enter the complete mandate ID from the email: 4–80 letters, numbers or hyphens.");
      if (channel === "bank" && source.description && !payee && !mandate) throw new Error("Add a payee or mandate filter before choosing a default description for bank debits.");
      const key = sender + ":" + last4 + ":" + channel + (channel === "bank" ? ":" + gmailPayeeKey_(payee) + ":" + mandate : "");
      if (seen.has(key)) throw new Error("Use one alert source for each sender, last four digits, alert type and bank payee/mandate filters. Edit the existing source instead.");
      seen.add(key);
      const existing = source.id ? (old.sources || []).find(s => s.id === source.id) :
        (old.sources || []).find(s => s.sender === sender && s.last4 === last4 && s.channel === channel && (channel !== "bank" ||
          (gmailPayeeKey_(s.payee) === gmailPayeeKey_(payee) && (s.mandate || "").toUpperCase() === mandate)));
      if (source.id && !existing) throw new Error("This alert source changed. Refresh before editing it.");
      const id = existing?.id || Utilities.getUuid();
      if (seenIds.has(id)) throw new Error("An alert source cannot appear twice. Refresh before saving.");
      seenIds.add(id);
      if (channel === "interest") return { id, sender, last4, channel, method, detail,
        description: gmailSourceDescription_(book, String(source.description || "").trim(), ["income"]) };
      if (payee || mandate) return { id, sender, last4, channel, method, detail, ...(payee ? { payee } : {}), ...(mandate ? { mandate } : {}),
        description: gmailSourceDescription_(book, String(source.description || "").trim(), ["expense", "investment"]) };
      return { id, sender, last4, channel, method, detail };
    });
    dateSerial_(input.startDate);
    if (input.enabled && !checked.length) throw new Error("Add an alert source first.");
    if (input.enabled) {
      requireGmailAuthorization_();
      gmailIdentity_();
      // Verify the same scheduling scope newTrigger requires before writing a
      // Started receipt, so a denied permission does not poison a retry.
      try { ScriptApp.getProjectTriggers(); }
      catch (error) { throw new Error("Allow scheduled-task permission for Gmail imports, then retry. Open Manage → Gmail imports → Authorize Gmail imports. Nothing was saved."); }
    }
    return { enabled: input.enabled, sources: checked, startDate: input.startDate };
  });
}
// Read-only permission discovery also works when the scheduling scope was denied.
function getGmailAuthorization() {
  authorize_();
  const info = ScriptApp.getAuthorizationInfo(ScriptApp.AuthMode.FULL, [
    "https://www.googleapis.com/auth/gmail.readonly", "https://www.googleapis.com/auth/script.scriptapp"
  ]);
  const required = info.getAuthorizationStatus() === ScriptApp.AuthorizationStatus.REQUIRED;
  return { required, url: required ? info.getAuthorizationUrl() : "" };
}
function requireGmailAuthorization_() {
  if (getGmailAuthorization().required)
    throw new Error("Gmail imports need Gmail and scheduled-task permissions. Open Manage → Gmail imports → Authorize Gmail imports, grant both permissions, then retry. Nothing was saved.");
}
// Run from the editor when Google needs renewed consent; no imports or triggers are created.
function authorizeGmailImports() {
  authorize_(); gmailIdentity_(); ScriptApp.getProjectTriggers();
  return { ok: true };
}
function gmailIdentity_() {
  if (normalized_(Gmail.Users.getProfile("me").emailAddress) !== normalized_(Session.getEffectiveUser().getEmail()))
    throw new Error("Authorize Gmail using the Google account that owns this deployment.");
}
// Apps Script runs this approximately at 1 AM (within roughly 15 minutes).
function scheduledGmailImport(event) {
  authorize_();
  const settings = gmailSettings_();
  if (!settings.enabled || !event || String(event.triggerUid) !== settings.triggerId) return;
  try { gmailScan_(undefined, "Scheduled"); }
  catch (error) { gmailSaveState_({ ...gmailState_(), lastRun: new Date().toISOString(), error: "Gmail import stopped. Check permissions and alert sources, then run Scan now." }); }
}
function scanGmailImports(input) {
  authorize_();
  if (!input || typeof input !== "object" || input.workspaceRevision === undefined) throw new Error("Refresh before scanning Gmail.");
  if (input.messageId !== undefined && (typeof input.messageId !== "string" || !/^[a-zA-Z0-9_-]{1,200}$/.test(input.messageId)))
    throw new Error("Choose a failed alert from Review.");
  const range = input.startDate !== undefined || input.endDate !== undefined;
  if (range) {
    dateSerial_(input.startDate); dateSerial_(input.endDate);
    if (input.endDate < input.startDate) throw new Error("The end date must be on or after the start date.");
  }
  if (range && input.messageId) throw new Error("Retry one alert or scan a date range, not both.");
  return gmailScan_(input.workspaceRevision, input.messageId ? "Retry alert" : range ? "Manual date range" : "Manual", input);
}
function gmailScan_(revision, trigger = "Manual", input = {}) {
  const lock = LockService.getScriptLock();
  lock.waitLock(FINANCE.limits.writeLockTimeoutMs);
  let run = null, currentEmail = null, reviewIds = null;
  try {
    workspaceConfigCache_ = null;
    const settings = gmailSettings_();
    if (revision !== undefined && workspaceRecord_()?.revision !== revision) throw new Error("Workspace settings changed. Refresh before scanning Gmail.");
    if (!settings.enabled) throw new Error("Enable Gmail imports in Manage first.");
    const book = book_();
    run = startGmailLog_(book, trigger);
    gmailIdentity_();
    const state = gmailState_(), retry = input.messageId || "", range = !!input.startDate;
    const retryRecord = retry ? gmailRecords_(book).find(record => record.id === retry) : null;
    if (retry && retryRecord?.status !== "Issue") throw new Error("Only failed alerts awaiting details can be retried. Refresh Review.");
    const progress = range ? state.manual || {} : state, now = Date.now(),
      startDate = range ? input.startDate : settings.startDate,
      start = Date.parse(startDate + "T00:00:00Z") - 86400000,
      same = progress.version === settings.version && (!range || (progress.startDate === input.startDate && progress.endDate === input.endDate)),
      since = range ? start : Math.max(start, Number(same && progress.since || start) - 2 * 86400000),
      until = same && progress.until || (range ? Date.parse(input.endDate + "T00:00:00Z") + 2 * 86400000 : now);
    // Broad UTC query bounds, followed by exact inclusive dates in the workbook time zone.
    const q = "in:anywhere -in:spam -in:trash {" + settings.sources.map(s => "from:" + s.sender).filter((s,i,a) => a.indexOf(s) === i).join(" ") +
      "} after:" + Math.floor((same && progress.until ? progress.windowSince : since) / 1000) + " before:" + Math.ceil(until / 1000);
    const page = retry ? { messages: [{ id: retry }] } : Gmail.Users.Messages.list("me", { q, maxResults: 20,
      ...(same && progress.pageToken ? { pageToken: progress.pageToken } : {}) });
    const sheet = automaticStorage_(book, GMAIL_LEDGER_, GMAIL_HEADERS_), records = gmailRecords_(book), known = new Set(records.map(r => r.id)),
      options = paymentOptions_(book), mappings = Object.keys(workspaceConfig_().lookupSheets).flatMap(type => {
        const c = workspaceConfig_().layout.lookup;
        return mappingRows_(requiredSheet_(book, workspaceConfig_().lookupSheets[type])).filter(r => r[c.description - 1]).map(r => ({ type, description: String(r[c.description - 1]), category: String(r[c.category - 1]) }));
      });
    const receipts = new Map(records.map(record => [record.id, record]));
    reviewIds = new Set(records.filter(record => ["Issue", "Started"].includes(record.status)).map(record => record.id));
    const transactionKeys = new Set(), importedIds = new Set(), c = workspaceConfig_().layout.journal, dates = new Map(), automatic = gmailAutomaticContext_(book);
    const transactionKey = (type, description, amount, date) => JSON.stringify([type, normalized_(description), Number(amount), date]);
    Object.keys(workspaceConfig_().sheets).forEach(type => {
      const journal = sheet_(book, type);
      journal.getRange(c.firstDataRow, 1, journal.getMaxRows() - c.firstDataRow + 1, journalWidth_()).getValues().forEach((r, index) => {
        if (automatic.schedules.length && r[c.description - 1]) automatic.entries.push({ type, row: c.firstDataRow + index, values: r, date: dateString_(r[c.date - 1], book.getSpreadsheetTimeZone(), dates) });
        if (r[c.description - 1]) transactionKeys.add(transactionKey(type, r[c.description - 1], r[c.amount - 1], dateString_(r[c.date - 1], book.getSpreadsheetTimeZone(), dates)));
        const note = String(r[c.reviewNote - 1] || "");
        if (note.startsWith("Gmail import:")) {
          const messageId = note.slice("Gmail import:".length).split("\n")[0].trim();
          importedIds.add(messageId);
          if (r[c.decision - 1] !== "Okay") reviewIds.add(messageId);
        }
      });
    });
    if (retry && importedIds.has(retry)) throw new Error("This alert already has a journal entry. Check Review; it cannot be imported again.");
    run.more = !!page.nextPageToken;
    for (const message of page.messages || []) {
      run.checked++;
      currentEmail = { id: message.id, stage: "Retrieve" };
      const skip = reason => {
        run.skipped++; currentEmail.status = "Skipped"; currentEmail.reason = reason;
        run.emails.push(currentEmail); currentEmail = null;
      };
      if (known.has(message.id) && message.id !== retry) {
        const receipt = receipts.get(message.id);
        currentEmail.receivedAt = receipt?.received || ""; currentEmail.merchant = receipt?.merchant || "";
        skip("Already processed. Its permanent receipt prevents re-import."); continue;
      }
      const email = Gmail.Users.Messages.get("me", message.id, { format: "full" });
      currentEmail.stage = "Process";
      currentEmail.receivedAt = new Date(Number(email.internalDate)).toISOString();
      const received = Utilities.formatDate(new Date(Number(email.internalDate)), book.getSpreadsheetTimeZone(), "yyyy-MM-dd");
      if (!retry && (received < startDate || (range && received > input.endDate))) {
        skip(range ? "Received outside the selected date range." : "Received before the chosen import start date."); continue;
      }
      const parsed = gmailParse_(email);
      if (parsed.ignore) { skip("Upcoming instalment reminder, not a completed transaction."); continue; }
      let candidates = settings.sources.filter(s => s.sender === parsed.sender &&
        (!parsed.last4 || s.last4 === parsed.last4) && (!parsed.channel || s.channel === parsed.channel) &&
        (!s.payee || !parsed.merchant || gmailPayeeKey_(parsed.merchant).includes(gmailPayeeKey_(s.payee))) &&
        (!s.mandate || (parsed.mandate ? s.mandate.toUpperCase() === parsed.mandate : !!parsed.issue)));
      // Exact mandate rules take precedence over payee rules, then generic sources.
      // Multiple matches at the same level require Review instead of amount-based guesses.
      if (parsed.channel === "bank") {
        if (candidates.some(source => source.mandate)) candidates = candidates.filter(source => source.mandate);
        else if (parsed.merchant && candidates.some(source => source.payee)) candidates = candidates.filter(source => source.payee);
      }
      currentEmail.merchant = parsed.merchant || "";
      if (!candidates.length && !retry) { skip("Does not match an enabled sender, account suffix and alert type."); continue; }
      const source = candidates.length === 1 ? candidates[0] : null;
      let issue = parsed.issue || (!candidates.length ? "Does not match an enabled alert source. Edit the source or correct this alert manually." : "");
      if (!source && !issue) issue = "This alert matches more than one source. Correct it manually.";
      if (source && (!Object.prototype.hasOwnProperty.call(options, source.method) ||
          (source.detail && !options[source.method].includes(source.detail)))) issue = "The selected payment method or account/app was removed. Edit the alert source or choose another one.";
      if (parsed.date && parsed.date > Utilities.formatDate(new Date(Number(email.internalDate) + 86400000), book.getSpreadsheetTimeZone(), "yyyy-MM-dd")) issue = "The transaction date is in the future. Check the original alert.";
      if (parsed.currency && parsed.currency !== workspaceConfig_().display.currency) issue = "The alert uses a different currency. Enter the amount in your workbook currency.";
      const matches = mappings.filter(m => source?.channel === "interest"
        ? m.type === "income" && normalized_(m.description) === normalized_(source.description)
        : source?.channel === "bank" && (source.payee || source.mandate)
          ? m.type !== "income" && normalized_(m.description) === normalized_(source.description)
          : normalized_(m.description) === normalized_(parsed.merchant));
      const match = matches.length === 1 ? matches[0] : null;
      const combined = !issue && match && source ? gmailAutomaticPlan_(automatic, parsed, match, source) : null;
      if (combined?.issue) issue = combined.issue;
      if (!match && !issue) issue = "Choose a saved description and category for this merchant.";
      if (match?.type === "income" && parsed.direction !== "credit") issue = "This debit needs an expense or investment description. Check the transaction.";
      if (parsed.direction === "credit" && match && match.type !== "income") issue = "Choose an income description for this interest receipt.";
      const record = { id: message.id, status: "Issue", received, source: source?.id || "", merchant: parsed.merchant || "", date: parsed.date || "",
        amount: parsed.amount || "", currency: parsed.currency || "", issue, description: match?.description || "", type: match?.type || "", row: retryRecord?.row || sheet.getLastRow() + 1 };
      let values;
      if (!issue) {
        try {
          if (combined) {
            const existing = combined.entry?.values, schedule = combined.schedule;
            const paymentMethod = existing?.[c.paymentMethod - 1] || schedule.paymentMethod || source.method,
              paymentDetail = existing?.[c.paymentDetail - 1] || schedule.paymentDetail || source.detail;
            if (existing && ((existing[c.paymentMethod - 1] && normalized_(existing[c.paymentMethod - 1]) !== normalized_(source.method)) ||
                (existing[c.paymentDetail - 1] && source.detail && normalized_(existing[c.paymentDetail - 1]) !== normalized_(source.detail))))
              throw new Error("Conflicting payment details");
            const notes = gmailImportNotes_(parsed, source, existing ? existing[c.notes - 1] : schedule.notes);
            values = transactionValues_(book, { ...schedule, amount: parsed.amount, date: parsed.date,
              ...(existing ? { description: existing[c.description - 1], category: existing[c.category - 1], trip: existing[c.trip - 1] } : {}),
              paymentMethod: match.type === "income" ? "" : paymentMethod, paymentDetail: match.type === "income" ? "" : paymentDetail, notes }, null, existing?.[c.trip - 1] || "", true);
            gmailAutomaticStorage_(book, automatic);
          } else {
            values = transactionValues_(book, { type: match.type, description: match.description, category: match.category,
              amount: parsed.amount, date: parsed.date, paymentMethod: match.type === "income" ? "" : source.method,
              paymentDetail: match.type === "income" ? "" : source.detail, notes: gmailImportNotes_(parsed, source) }, null, "", true);
            const duplicate = transactionKeys.has(transactionKey(match.type, match.description, parsed.amount, parsed.date));
            if (duplicate) record.issue = "A transaction with this date, description and amount already exists. Check before adding another.";
          }
        } catch (error) { record.issue = "Check the saved description, category and payment details before adding this alert."; }
      }
      if (record.row > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), record.row - sheet.getMaxRows());
      [record.id, record.status, record.received, record.source, record.merchant, record.date, record.amount, record.currency, record.issue, record.description, record.type]
        .forEach((value, i) => typeof value === "number" ? sheet.getRange(record.row, i + 1).setValue(value) : literal_(sheet.getRange(record.row, i + 1), value));
      SpreadsheetApp.flush();
      known.add(record.id);
      reviewIds.add(record.id);
      if (!record.issue && values) {
        currentEmail.stage = "Import";
        gmailMark_(sheet, record, "Started");
        const existing = combined?.entry;
        gmailCommitMatch_(book, automatic, combined, values, record, sheet);
        transactionKeys.add(transactionKey(match.type, match.description, parsed.amount, parsed.date));
        if (!existing) run.added++;
        if (existing?.values[c.decision - 1] === "Okay") reviewIds.delete(record.id);
        currentEmail.status = combined ? "Matched Gmail and automatic schedule" : "Added — awaiting review";
        currentEmail.reason = combined ? "One transaction records both the Gmail alert and automatic schedule. No second transaction was added for the match."
          : "Added to cash flow and Review. Choose Okay, edit, or delete in Review.";
      } else {
        run.issues++; currentEmail.status = "Needs details"; currentEmail.reason = record.issue;
      }
      run.emails.push(currentEmail); currentEmail = null;
    }
    if (!retry) {
      const completed = { version: settings.version, since: page.nextPageToken ? progress.since || start : until,
        windowSince: same && progress.until ? progress.windowSince : since, until: page.nextPageToken ? until : null,
        pageToken: page.nextPageToken || "", lastRun: new Date().toISOString(), error: "" };
      gmailSaveState_(range ? { ...state, manual: { ...completed, startDate: input.startDate, endDate: input.endDate } }
        : { ...state, ...completed });
    }
    run.status = "Completed";
    return { ok: true };
  } catch (error) {
    if (run) {
      run.failures++;
      run.message = gmailLogError_(error, currentEmail);
      run.status = run.added || run.issues ? "Partial" : "Failed";
      if (currentEmail) {
        currentEmail.status = currentEmail.stage === "Import" ? "Uncertain — check Review" : "Failed";
        currentEmail.reason = run.message; run.emails.push(currentEmail);
      }
    }
    throw error;
  } finally {
    if (run) {
      run.finishedAt = new Date().toISOString(); run.pendingReview = reviewIds ? reviewIds.size : null;
      try { finishGmailLog_(run); }
      catch (error) {
        // Log failures must not mask the original result or weaken import receipts.
        try { gmailSaveState_({ ...gmailState_(), error: "The last scan log could not be completed. Check Review and the Apps Script execution history." }); } catch (_) {}
      }
    }
    lock.releaseLock();
  }
}
function gmailHeader_(email, name) {
  return (email.payload?.headers || []).filter(h => h.name.toLowerCase() === name.toLowerCase()).map(h => h.value).join("\n");
}
// Advanced Gmail can return decoded bytes; REST responses use base64url MIME bodies.
function gmailDecodeBody_(data) {
  const unreadable = () => Object.assign(new Error("Email body could not be decoded."), { gmailBodyUnreadable: true });
  if (Array.isArray(data)) {
    if (!data.every(byte => Number.isInteger(byte) && byte >= -128 && byte <= 255)) throw unreadable();
    return Utilities.newBlob(data.map(byte => byte > 127 ? byte - 256 : byte)).getDataAsString("UTF-8");
  }
  if (typeof data !== "string") throw unreadable();
  const encoded = data.replace(/[ \t\r\n]/g, ""), raw = encoded.replace(/=+$/, ""),
    padded = raw + "=".repeat((4 - raw.length % 4) % 4);
  if (!/^[A-Za-z0-9_-]*={0,2}$/.test(encoded) || raw.length % 4 === 1 || (encoded.includes("=") && encoded !== padded))
    throw unreadable();
  let bytes;
  try { bytes = Utilities.base64DecodeWebSafe(padded); }
  catch (error) {
    const message = String(error?.message || error);
    if (/quota|rate.?limit|too many|service invoked|permission|authoriz|unavailable|timed out/i.test(message) ||
        !/decode|base.?64|encoding/i.test(message)) throw error;
    throw unreadable();
  }
  return Utilities.newBlob(bytes).getDataAsString("UTF-8");
}
function gmailText_(payload) {
  const parts = [];
  const visit = p => {
    if (p.filename) return;
    if (p.body?.data && ["text/plain", "text/html"].includes(p.mimeType))
      parts.push({ type: p.mimeType, text: gmailDecodeBody_(p.body.data) });
    (p.parts || []).forEach(visit);
  };
  visit(payload || {});
  const plain = parts.filter(p => p.type === "text/plain"), chosen = plain.length ? plain : parts;
  return chosen.map(p => p.type === "text/plain" ? p.text : p.text.replace(/<(script|style)\b[^>]*>[\s\S]*?<\/\1>/gi, " ")
    .replace(/<(?:br|\/p|\/div|\/tr|\/td)\b[^>]*>/gi, "\n").replace(/<[^>]*>/g, " ")
    .replace(/&nbsp;|&#160;/gi, " ").replace(/&amp;/gi, "&")).join("\n").slice(0, 100000).replace(/\r/g, "");
}
function gmailAlertDate_(text) {
  const named = String(text).trim().match(/^(\d{1,2})-([A-Za-z]{3})-(\d{4})$/);
  if (named) {
    const month = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"].indexOf(named[2].toLowerCase()) + 1,
      date = named[3] + "-" + String(month).padStart(2, "0") + "-" + named[1].padStart(2, "0");
    try { dateSerial_(date); return date; } catch (_) { return ""; }
  }
  const match = String(text).match(/\b(\d{4})-(\d{2})-(\d{2})\b|\b(\d{1,2})[- /](\d{1,2})[- /](\d{4}|\d{2})\b/);
  if (!match) return "";
  const year = match[1] || (match[6].length === 2 ? "20" + match[6] : match[6]),
    date = year + "-" + (match[2] || match[5]).padStart(2, "0") + "-" + (match[3] || match[4]).padStart(2, "0");
  try { dateSerial_(date); return date; } catch (error) { return ""; }
}
// Recognize confirmed bond-interest receipts by field labels, not a provider or account name.
function gmailInterestReceipt_(text) {
  const amountText = "([0-9,]+(?:\\.[0-9]{1,2})?)";
  const one = pattern => { const matches = [...text.matchAll(pattern)]; return matches.length === 1 ? matches[0] : null; };
  const net = one(new RegExp("(?:₹|INR|Rs\\.?)\\s*" + amountText + "\\s+Interest credited to your (?:Demat[- ]linked )?bank account\\.", "gi")),
    gross = one(new RegExp("Interest amount\\s*\\(\\s*Pre[- ]TDS\\s*\\)\\s*(?:₹|INR|Rs\\.?)\\s*" + amountText + "(?=\\s|$)", "gi")),
    tax = one(new RegExp("TDS deducted\\s*(?:₹|INR|Rs\\.?)\\s*" + amountText + "(?=\\s|$)", "gi")),
    bond = one(/(?:^|\n)\s*Bond:\s*([^\n]+)/gi), payout = one(/(?:^|\n)\s*Payout Date:\s*(\d{1,2})-([A-Za-z]{3})-(\d{4})\b/gi);
  if (!net || !gross || !tax || !bond || !payout) return null;
  const number = value => /^(?:\d+|\d{1,3}(?:,\d{3})+|\d{1,2}(?:,\d{2})*,\d{3})(?:\.\d{1,2})?$/.test(value) ? Number(value.replace(/,/g, "")) : NaN;
  const amount = number(net[1]), beforeTax = number(gross[1]), deducted = number(tax[1]), issuer = bond[1].trim(),
    month = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"].indexOf(payout[2].toLowerCase()) + 1,
    date = payout[3] + "-" + String(month).padStart(2, "0") + "-" + payout[1].padStart(2, "0");
  try { dateSerial_(date); } catch (_) { return null; }
  if (![amount, beforeTax, deducted].every(Number.isFinite) || amount <= 0 || beforeTax <= 0 || deducted < 0 ||
      amount > workspaceConfig_().limits.maximumAmount || !issuer || issuer.length > 150 || /^(?:Interest|Payout Date|Next payout date|ISIN)\s*:/i.test(issuer) ||
      Math.round(beforeTax * 100) - Math.round(deducted * 100) !== Math.round(amount * 100)) return null;
  return { amount, date, currency: "INR", merchant: "Bond interest — " + issuer, channel: "interest", direction: "credit",
    details: "Bond: " + issuer + "\nInterest before TDS: INR " + beforeTax.toFixed(2) + "\nTDS deducted: INR " + deducted.toFixed(2) };
}

// Conservative format families: labelled card, UPI, bank-mandate debits and interest receipts.
// Balances, statements, reminders and unknown formats never supply transaction amounts.
function gmailParse_(email) {
  const from = gmailHeader_(email, "From"), address = from.match(/<([^<>]+)>/)?.[1] || from.trim(), sender = address.toLowerCase(),
    auth = (email.payload?.headers || []).filter(h => h.name.toLowerCase() === "authentication-results")
      .map(h => String(h.value).replace(/\r?\n[ \t]+/g, " ")), domain = sender.split("@")[1];
  const result = { sender, issue: "Unrecognized transaction alert. Check the email and enter its details." };
  if (!domain || !auth.some(line => /^mx\.google\.com\s*;/i.test(line.trim()) &&
      /\bdmarc=pass\b/i.test(line) && new RegExp("header\\.from=" + domain.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") + "(?:[;\\s]|$)", "i").test(line))) {
    result.issue = "The sender could not be authenticated. Check the original email carefully."; return result;
  }
  let text;
  try { text = gmailText_(email.payload); }
  catch (error) {
    if (!error.gmailBodyUnreadable) throw error;
    result.issue = "The email body could not be decoded. Open the original alert and enter its details manually.";
    return result;
  }
  if (/\b(?:reminder|upcoming)\b/i.test(gmailHeader_(email, "Subject")) && /\b(?:will be|scheduled to be)\s+auto[- ]deducted\b/i.test(text))
    return { ...result, ignore: true };
  if (/\b(failed|declined|unsuccessful|reversed|refund|statement|payment due|otp|one.time password)\b/i.test(text)) return result;
  if (/Interest credited to your (?:Demat[- ]linked )?bank account\./i.test(text)) {
    const interest = gmailInterestReceipt_(text);
    return interest ? { sender, ...interest, issue: "" } : { ...result, channel: "interest", issue: "The interest receipt has missing, conflicting or invalid payout details. Check the original email." };
  }
  let amount, merchant, date, last4, currency, channel, mandate;
  const card = text.match(/Transaction\s+Amount\s*:\s*(INR|USD|EUR|GBP|VND|Rs\.?|₹)\s*([\d,]+(?:\.\d{1,2})?)/i);
  const upi = text.match(/(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d{1,2})?)\s+is\s+debited\s+from\s+your\s+account\s+ending\s+(\d{4})\s+towards\s+VPA\s+[^\n]+?\(([^)]+)\)\s+on\s+([^\n.]+)/i);
  const bank = text.match(/(INR|USD|EUR|GBP|Rs\.?|₹)\s*([\d,]+(?:\.\d{1,2})?)\s+has\s+been\s+debited\s+from\s+[^\n]{1,120}?\s+Account\s+(?:Number|No\.?)\s+[*xX]+(\d{4})\s+towards\s+([^\n]+?)\s+with\s+UMRN\s+([A-Z0-9-]{4,80})\s+on\s+(\d{1,2}-[A-Za-z]{3}-\d{4}|\d{4}-\d{2}-\d{2}|\d{1,2}[-/]\d{1,2}[-/](?:\d{4}|\d{2}))\b/i);
  if (card) {
    amount = card[2]; currency = /^(rs\.?|₹)$/i.test(card[1]) ? "INR" : card[1].toUpperCase();
    merchant = text.match(/Merchant\s+Name\s*:\s*([^\n]+)/i)?.[1]?.trim();
    last4 = text.match(/(?:Credit|Debit)\s+Card\s+(?:No\.?|number)\s*[:.]?\s*[*xX]*(\d{4})\b/i)?.[1];
    date = gmailAlertDate_(text.match(/Date\s*(?:&|and)\s*Time\s*:\s*([^\n]+)/i)?.[1] || ""); channel = "card";
  } else if (upi) {
    amount = upi[1]; currency = "INR"; last4 = upi[2]; merchant = upi[3].trim(); date = gmailAlertDate_(upi[4]); channel = "upi";
  } else if (bank) {
    currency = /^(rs\.?|₹)$/i.test(bank[1]) ? "INR" : bank[1].toUpperCase();
    amount = bank[2]; last4 = bank[3]; merchant = bank[4].trim(); mandate = bank[5].toUpperCase(); date = gmailAlertDate_(bank[6]); channel = "bank";
  }
  if (last4) Object.assign(result, { last4, channel });
  if (!amount || !merchant || !date || !last4) return result;
  if ((text.match(/Transaction\s+Amount\s*:/gi) || []).length > 1 ||
      (text.match(/is\s+debited\s+from\s+your\s+account/gi) || []).length > 1 ||
      (text.match(/has\s+been\s+debited\s+from/gi) || []).length > 1 || [card, upi, bank].filter(Boolean).length > 1 ||
      !/^(?:\d+|\d{1,3}(?:,\d{3})+|\d{1,2}(?:,\d{2})*,\d{3})(?:\.\d{1,2})?$/.test(amount)) return result;
  const value = Number(amount.replace(/,/g, ""));
  if (!Number.isFinite(value) || value <= 0 || value > workspaceConfig_().limits.maximumAmount || merchant.length > 180) return result;
  return { sender, amount: value, currency, merchant, date, last4, channel, issue: "", ...(channel === "bank" ? { mandate, details: "Bank mandate debit to: " + merchant } : {}) };
}

// A single bounded audit table complements permanent import receipts. Only this
// table is trimmed; deleting old run logs must never make an email importable again.
const AUTOMATION_LOG_SHEET_ = "Automation Logs";
const AUTOMATION_LOG_HEADERS_ = ["Run ID", "Record kind", "Started at", "Finished at", "Trigger", "Outcome", "Email ID", "Email received at", "Merchant", "Emails checked", "Added to cash flow", "Review issues", "Skipped", "Failures", "Pending review at run end", "More available", "Details"];
function automationLogSheet_(book, create = false) {
  let sheet = book.getSheetByName(AUTOMATION_LOG_SHEET_);
  if (!sheet && create) sheet = automaticStorage_(book, AUTOMATION_LOG_SHEET_, AUTOMATION_LOG_HEADERS_);
  if (sheet && (sheet.getMaxColumns() < AUTOMATION_LOG_HEADERS_.length ||
      sheet.getRange(1, 1, 1, AUTOMATION_LOG_HEADERS_.length).getValues()[0].some((value, i) => value !== AUTOMATION_LOG_HEADERS_[i])))
    throw new Error("The Automation Logs sheet has an unexpected layout. Keep its log columns unchanged.");
  return sheet;
}
function automationLogWrite_(sheet, row, rows) {
  const last = row + rows.length - 1;
  if (last > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), last - sheet.getMaxRows());
  sheet.getRange(row, 1, rows.length, AUTOMATION_LOG_HEADERS_.length).setRichTextValues(rows.map(values =>
    values.map(value => SpreadsheetApp.newRichTextValue().setText(String(value ?? "")).build())));
}
function automationRunValues_(run) {
  return [run.id, "Run", run.startedAt, run.finishedAt || "", run.trigger, run.status, "", "", "",
    run.checked, run.added, run.issues, run.skipped, run.failures, run.pendingReview ?? "", run.more ? "Yes" : "No", run.message || ""];
}
function startGmailLog_(book, trigger) {
  const sheet = automationLogSheet_(book, true);
  // Remove expired run groups, including unfinished runs, without touching receipts.
  const height = sheet.getLastRow(), cutoff = Date.now() - 60 * 86400000, groups = [];
  if (height > 1) sheet.getRange(2, 1, height - 1, 3).getValues().forEach((row, i) => {
    if (row[1] === "Run") groups.push({ row: i + 2, started: Date.parse(String(row[2])) });
  });
  for (let i = groups.length - 1; i >= 0; i--) {
    const group = groups[i], end = groups[i + 1]?.row || height + 1;
    if (group.started < cutoff) sheet.deleteRows(group.row, end - group.row);
  }
  const run = { id: Utilities.getUuid(), sheet, row: sheet.getLastRow() + 1,
    startedAt: new Date().toISOString(), trigger, status: "Started", checked: 0, added: 0, issues: 0, skipped: 0, failures: 0,
    pendingReview: null, more: false, emails: [] };
  automationLogWrite_(sheet, run.row, [automationRunValues_(run)]);
  SpreadsheetApp.flush();
  return run;
}
function finishGmailLog_(run) {
  // Details are batched and flushed before the summary can say Completed.
  if (run.emails.length) {
    automationLogWrite_(run.sheet, run.row + 1, run.emails.map(email =>
      [run.id, "Email", run.startedAt, "", run.trigger, email.status, email.id, email.receivedAt || "", email.merchant || "",
        "", "", "", "", "", "", "", email.reason || ""]));
    SpreadsheetApp.flush();
  }
  automationLogWrite_(run.sheet, run.row, [automationRunValues_(run)]);
  SpreadsheetApp.flush();
}
function gmailLogError_(error, email) {
  if (email?.stage === "Import") return "An import may have started. Check Review and the journal. Its receipt prevents automatic replay.";
  if (email?.stage === "Retrieve") return "Could not retrieve this email. It was not added; a later scan can retry retrieval.";
  const text = String(error?.message || "");
  if (/permission|authoriz|scope|credential|access/i.test(text)) return "Google access is missing or expired. Check Gmail and scheduled-task permissions in Manage.";
  if (/quota|rate.?limit|too many|service invoked/i.test(text)) return "A Google service limit stopped the scan. Try again later.";
  return "The scan stopped before completion. Check Review and scan again; processed emails will not be imported twice.";
}
function getAutomationLogs(input = {}) {
  authorize_();
  if (!input || typeof input !== "object" || Array.isArray(input)) throw new Error("Choose a valid log page.");
  const page = input.page ?? 0;
  if (!Number.isSafeInteger(page) || page < 0 || page > Math.floor(Number.MAX_SAFE_INTEGER / 20)) throw new Error("Choose a valid log page.");
  if (input.workspaceRevision !== undefined && input.workspaceRevision !== workspaceRecord_()?.revision)
    throw new Error("Workspace settings changed. Refresh before reading logs.");
  const book = book_(), sheet = automationLogSheet_(book), runs = [], byId = new Map(), cutoff = Date.now() - 60 * 86400000;
  if (sheet && sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, AUTOMATION_LOG_HEADERS_.length).getValues().forEach(r => {
      const id = String(r[0] || "");
      if (!id) return;
      if (r[1] === "Run") {
        if (!(Date.parse(String(r[2])) >= cutoff)) return;
        const run = { id, startedAt: String(r[2]), finishedAt: String(r[3] || ""), trigger: String(r[4]), status: String(r[5]),
          checked: Number(r[9]) || 0, added: Number(r[10]) || 0, issues: Number(r[11]) || 0, skipped: Number(r[12]) || 0,
          failures: Number(r[13]) || 0, pendingReview: r[14] === "" ? null : Number(r[14]), more: r[15] === "Yes", message: String(r[16] || ""), emails: [] };
        runs.push(run); byId.set(id, run);
      } else if (r[1] === "Email" && byId.has(id)) byId.get(id).emails.push({ id: String(r[6]), receivedAt: String(r[7] || ""),
        merchant: String(r[8] || ""), status: String(r[5]), reason: String(r[16] || "") });
    });
  }
  runs.reverse();
  const settings = gmailSettings_(), currentPage = Math.min(page, Math.max(0, Math.ceil(runs.length / 20) - 1));
  return { page: currentPage, total: runs.length, runs: runs.slice(currentPage * 20, (currentPage + 1) * 20), hasMore: (currentPage + 1) * 20 < runs.length,
    enabled: !!settings.enabled, timeZone: book.getSpreadsheetTimeZone(), lastScheduledAt: runs.find(run => run.trigger === "Scheduled")?.startedAt || "",
    warning: gmailState_().error || "" };
}
