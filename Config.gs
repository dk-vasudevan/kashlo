/**
 * Shared workbook schema and product defaults. Personal settings are collected in the app
 * and stored in Script Properties, separately from source code.
 * Keep the internal journal keys expense/income/investment: they define app behavior.
 * Legacy {year} names are resolved and migrated once to shared, year-free tabs.
 * Changes take effect after uploading the project and updating its deployment.
 */
const FINANCE = Object.freeze({
  sheets: {
    // Match legacy prepared names, including the expense journal's two spaces.
    expense: "{year}  Expense Journal",
    income: "{year} Income Journal",
    investment: "{year} Investment Journal",
  },
  lookupSheets: {
    expense: "Item & Category",
    income: "Source of Income",
    investment: "Investment Items",
  },
  // Hidden compatibility mappings keep old journal descriptions correctly categorized.
  legacyItemAliasesSheet: "Item Aliases",
  automaticEntriesSheet: "Automatic Entries",
  automaticRunsSheet: "Automatic Entry Runs",
  savedAmountsSheet: "Saved Amounts",
  paymentMethodsSheet: "Payment Methods",
  paymentTypesSheet: "Payment Types",
  paymentMethods: ["Bank transfer", "Card", "UPI", "Cash"],
  dashboardSheet: "{year} Dashboard",
  reviewSheet: "{year} Review",
  groupStatusesSheet: "Expense Group Status",
  monthReviewSheet: "Month Review",
  groupStatuses: ["Not started", "In progress", "Completed"],
  groupSummarySheet: "{year} Group Summary",
  // Only these generated cells participate in capacity-bound formula maintenance.
  formulaRanges: {
    dashboard: ["B12:D23", "H12:I12"],
    review: ["A5"],
  },
  // Legacy template marker; the upgrade changes its value to Multi-year.
  workbookYear: { sheet: "Start here", row: 16, labelColumn: 1, yearColumn: 2 },

  // Shared branding. Personal display preferences are collected in Profile & settings.
  display: {
    appTitle: "Kashlo — Your money. Your flow.",
    workspaceLabel: "Personal workspace",
  },
  categories: { investment: "Investments", travel: "Travel" },
  // These describe checks implemented in the workbook's formulas, not in this script.
  reviewHelp:
    "Possible duplicates are grouped by matching journal, date, description, amount, and recorded payment details. “Okay” keeps the whole duplicate group. “Delete duplicate” removes the chosen entry after confirmation. Missing or invalid details appear under Needs correction; use “Correct transaction” to fix them.",
  monthStatuses: ["Not reviewed", "In progress", "Complete", "Not started"],

  // Worksheet coordinates are one-based: A = 1, B = 2, etc.
  // Leave these unchanged when copying the existing workbook layout.
  layout: {
    journal: {
      firstDataRow: 2,
      description: 2,
      amount: 3,
      date: 6,
      category: 7,
      notes: 8,
      // Legacy key retained for compatibility; column I now stores any expense group.
      trip: 9,
      duplicateIssue: 17,
      otherIssues: [18, 19],
      decision: 20,
      reviewNote: 21,
      paymentMethod: 22,
      paymentDetail: 23,
      fingerprintColumns: [1, 2, 3, 4, 5, 6, 7, 8, 9, 22, 23],
      dateFormat: "d-mmm-yyyy",
      dateDerived: { year: 1, day: 4, month: 5 },
    },
    lookup: {
      firstDataRow: 2,
      description: 1,
      category: 2,
      categoryOptions: 4,
      // Master list of expense groups (formerly trips).
      trips: 8,
    },
    dashboard: { firstMonthRow: 12, statusColumn: 6 },
  },
  limits: {
    journalGrowthRows: 250,
    descriptionLength: 180,
    noteLength: 1000,
    groupNameLength: 100,
    maximumAmount: 100000000,
    writeLockTimeoutMs: 20000,
    retryRetentionDays: 7,
  },
});
