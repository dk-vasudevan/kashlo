const { test, expect } = require('@playwright/test');
const fs = require('node:fs');
const vm = require('node:vm');
const html = fs.readFileSync('Index.html', 'utf8');
const schema = vm.runInNewContext(fs.readFileSync('Config.gs', 'utf8') + '; FINANCE');
const year = new Date().getUTCFullYear();
const date = day => `${year}-01-${String(day).padStart(2, '0')}`;
// Fictional records only. Every RPC is intercepted; no Google account or sheet is used.
const snapshot = {
  workspaceRevision: 'browser-test-workspace', sheetUrl: 'https://example.invalid/workbook',
  updatedAt: new Date().toISOString(),
  config: { ...JSON.parse(JSON.stringify(schema)), year, locale: 'en-US', currency: 'USD',
    timeZone: 'UTC', defaultDate: date(15), ownerName: 'Sample User', ownerInitials: 'SU',
    workspaceLabel: 'Sample workspace', appTitle: 'Kashlo' },
  categories: { expense: ['Food', 'Home'], income: ['Salary'], investment: ['Investments'] },
  mappings: { expense: [{ description: 'Sample meal', category: 'Food' }],
    income: [{ description: 'Sample salary', category: 'Salary' }],
    investment: [{ description: 'Sample fund', category: 'Investments' }] },
  trips: ['Sample project'], groupStatuses: [{ name: 'Sample project', status: 'Not started' }], paymentOptions: { Card: ['Sample card'], UPI: [], 'Bank transfer': [] },
  monthStatus: Array(12).fill('Not reviewed'),
  transactions: Array.from({ length: 30 }, (_, i) => ({
    type: 'expense', row: i + 2, fingerprint: 'fictional-' + i,
    description: i ? 'Sample purchase ' + i : 'Sample meal',
    amount: i ? i + 1 : 12, date: date(i % 28 + 1), category: 'Food',
    trip: '', paymentMethod: 'Card', paymentDetail: 'Sample card', notes: 'Sample note',
    issues: [], decision: 'Pending', reviewNote: '', duplicateGroup: '',
  })),
};
const pageErrors = new WeakMap();

async function openApp(page) {
  await page.addInitScript(({ snapshot }) => {
    // Simulate server preference persistence across reloads with fictional booleans only.
    // The sandboxed iframe test has an opaque origin and cannot access storage.
    try { snapshot.transactionFormOptions = JSON.parse(sessionStorage.getItem("fictional-form-options") || "null") || snapshot.transactionFormOptions; } catch (_) {}
    window.__snapshot = snapshot;
    window.__calls = [];
    window.__saveMode = 'success';
    window.__receipts = {};
    window.__receiptState = 'notStarted';
    window.__automationLogs = { page: 0, total: 0, runs: [], hasMore: false, enabled: true, lastScheduledAt: '', warning: '' };
    window.__gmailAuthorization = { required: false, url: '' };
    const runner = (success, failure) => new Proxy({}, {
      get(_, method) {
        if (method === 'withSuccessHandler') return handler => runner(handler, failure);
        if (method === 'withFailureHandler') return handler => runner(success, handler);
        return args => {
          window.__calls.push({ method, args });
          if (method === 'getAutomationLogs') return queueMicrotask(() => window.__logError ? failure({ message: window.__logError }) : success(structuredClone(window.__automationLogs)));
          if (method === 'getGmailAuthorization') return queueMicrotask(() => success(structuredClone(window.__gmailAuthorization)));
          if (method === 'getWorkspaceSettings') return queueMicrotask(() => success(structuredClone(window.__snapshot.profile || {
            setupRequired: false, revision: 1, ownerName: 'Sample User', ownerEmail: 'sample@example.test',
            workspaceLabel: 'Sample workspace', workbook: 'sample-workbook-for-tests', currency: 'USD', locale: 'en-US', timeZone: 'UTC',
          })));
          if (method === 'getData') return queueMicrotask(() => {
            const data = structuredClone(window.__snapshot), configured = data.profile?.reportingYears;
            const preferred = args?.year || data.config.year;
            const selectedYear = configured && !configured.includes(preferred) ? configured[configured.length - 1] : preferred;
            data.years = configured || [...new Set([data.config.year, selectedYear, ...data.transactions.filter(entry => entry.date).map(entry => Number(entry.date.slice(0, 4)))])];
            data.config.year = selectedYear;
            data.config.defaultDate = selectedYear + '-01-15';
            data.transactions = data.transactions.filter(entry => !entry.date || Number(entry.date.slice(0, 4)) === selectedYear);
            data.monthStatus = data.monthStatusByYear?.[selectedYear] || (selectedYear === window.__snapshot.config.year ? data.monthStatus : Array(12).fill('Not started'));
            success(data);
          });
          if (method === 'getSubmissionStatus') return queueMicrotask(() => window.__receiptState === 'offline'
            ? failure({ message: 'Sample connection unavailable' })
            : success(window.__receipts[args.requestId] || { status: window.__receiptState }));
          const confirmed = result => {
            if (method === 'saveWorkspaceSettings') {
              window.__snapshot.profile = { ...args, setupRequired: false, revision: args.revision + 1, ownerEmail: 'sample@example.test' };
              result = { ok: true, profile: structuredClone(window.__snapshot.profile) };
            }
            if (method === 'saveGmailImports') {
              window.__snapshot.gmailImports = { ...window.__snapshot.gmailImports, enabled: args.enabled, startDate: args.startDate,
                version: args.version + 1, sources: args.sources.map((source, i) => ({ ...source, id: source.id || 'fictional-source-' + i })),
                issues: window.__snapshot.gmailImports?.issues || [], issueCount: window.__snapshot.gmailImports?.issueCount || 0 };
            }
            if (method === 'saveAutomaticEntry' && args.action === 'save') {
              window.__snapshot.automaticEntries = [{ ...args, id: args.id || 'sample-created-schedule', active: true }];
            }
            if (method === 'saveTransactionFormOptions') { window.__snapshot.transactionFormOptions = structuredClone(args.options); try { sessionStorage.setItem('fictional-form-options', JSON.stringify(args.options)); } catch (_) {} result = { ok: true, options: args.options }; }
            if (method === 'setMonthStatus') {
              window.__snapshot.monthStatusByYear ||= {};
              const selectedYear = args.year || window.__snapshot.config.year;
              window.__snapshot.monthStatusByYear[selectedYear] ||= selectedYear === window.__snapshot.config.year ? [...window.__snapshot.monthStatus] : Array(12).fill('Not started');
              window.__snapshot.monthStatusByYear[selectedYear][args.month - 1] = args.status;
            }
            if (method === 'setGroupStatus') {
              window.__snapshot.groupStatuses = window.__snapshot.groupStatuses.filter(record => record.name !== args.name);
              window.__snapshot.groupStatuses.push({ name: args.name, status: args.status });
              result = { name: args.name, status: args.status, ok: true };
            }
            if (method === 'createExpenseGroup') {
              window.__snapshot.trips.push(args.name);
              window.__snapshot.groupStatuses.push({ name: args.name, status: 'Not started' });
              result = { name: args.name, groups: window.__snapshot.trips, created: true };
            }
            if (method === 'addPaymentType') {
              window.__snapshot.config.paymentMethods.push(args.name);
              window.__snapshot.paymentOptions[args.name] = [];
              result = { name: args.name, paymentMethods: window.__snapshot.config.paymentMethods,
                paymentOptions: window.__snapshot.paymentOptions, created: true };
            }
            if (method === 'managePaymentOption') {
              window.__snapshot.paymentOptions[args.method] ||= [];
              window.__snapshot.paymentAccountDetails ||= [];
              if (!window.__snapshot.paymentOptions[args.method].includes(args.name)) {
                window.__snapshot.paymentOptions[args.method].push(args.name);
                window.__snapshot.paymentAccountDetails.push({ method: args.method, name: args.name, ...args.accountDetails });
              }
              result = { name: args.name, paymentOptions: window.__snapshot.paymentOptions, created: true,
                accountDetails: window.__snapshot.paymentAccountDetails.find(record => record.method === args.method && record.name === args.name) };
            }
            if (method === 'manageChoice' && args.kind === 'paymentName' && args.action === 'edit') {
              window.__snapshot.paymentAccountDetails ||= [];
              window.__snapshot.paymentOptions[args.method] = window.__snapshot.paymentOptions[args.method].map(name => name === args.name ? args.newName : name);
              const previous = window.__snapshot.paymentAccountDetails.find(record => record.method === args.method && record.name === args.name);
              window.__snapshot.paymentAccountDetails = window.__snapshot.paymentAccountDetails.filter(record => record !== previous);
              window.__snapshot.paymentAccountDetails.push({ ...previous, ...args.accountDetails, method: args.method, name: args.newName });
            }
            if (method === 'addLookupOption') {
              const category = args.newCategory || args.category || args.name;
              if (!window.__snapshot.categories[args.type].includes(category)) window.__snapshot.categories[args.type].push(category);
              if (args.kind === 'description') window.__snapshot.mappings[args.type].push({ description: args.name, category });
            }
            if (method === 'addTransaction') {
              const group = window.__snapshot.groupStatuses.find(record => record.name === args.trip);
              if (group?.status === 'Not started') group.status = 'In progress';
              window.__snapshot.transactions.push({ ...args, row: window.__snapshot.transactions.length + 2,
                amount: Number(args.amount), fingerprint: 'sample-new-' + args.requestId,
                issues: [], decision: 'Pending', reviewNote: '', duplicateGroup: '' });
              window.__receipts[args.requestId] = { status: 'saved', result: { ok: true } };
            }
            success(result);
          };
          if (window.__saveMode === 'pending') {
            window.__pendingSave = { success: confirmed, failure };
            return;
          }
          queueMicrotask(() => window.__saveMode === 'error'
            ? failure({ message: 'Sample server validation failed.' }) : confirmed({ count: 1 }));
        };
      },
    });
    window.google = { script: { run: runner() } };
  }, { snapshot });
  await page.route('http://kashlo.test/', route => route.fulfill({ contentType: 'text/html', body: html }));
  await page.goto('http://kashlo.test/');
  await expect(page.locator('#connectionLabel')).toHaveText('Connected to Google Sheets');
}
async function navigate(page, view) {
  if (await page.locator('#mobileMenuButton').isVisible()) await page.locator('#mobileMenuButton').click();
  await page.locator(`[data-view="${view}"]`).click();
}
async function selectEntryDescription(page, description) {
  // Set up saved fictional choices for tests about unrelated form behavior.
  await page.evaluate(name => {
    const normalize = text => text.trim().toLowerCase();
    if (!Object.values(state.data.mappings).flat().some(item => normalize(item.description) === normalize(name))) {
      const type = document.querySelector('#entryType').value;
      const choice = { description: name, category: state.data.categories[type][0] };
      state.data.mappings[type].push(choice);
      window.__snapshot.mappings[type].push(structuredClone(choice));
    }
  }, description);
  await page.locator('#entryDescriptionTrigger').click();
  await page.locator('#choiceSearch').fill(description);
  await page.locator('input[name="singleChoice"]').filter({ visible: true }).first().check();
  await page.locator('#choiceApply').click();
}
async function fillEntry(page, description, amount) {
  await page.locator('#newButton').click();
  await page.locator('#entryDate').fill(date(15));
  await selectEntryDescription(page, description);
  await page.locator('#entryCategory').selectOption('Food');
  await page.locator('#entryAmount').fill(String(amount));
  await page.locator('#entryTrip').selectOption('Sample project');
  await page.locator('#entryPaymentMethod').selectOption('Card');
  await page.locator('#entryPaymentDetail').selectOption('Sample card');
  await page.locator('#entryNotes').fill('Sample notes for ' + description);
}

test.beforeEach(async ({ page }) => {
  const errors = [];
  pageErrors.set(page, errors);
  page.on('pageerror', error => errors.push(error.message));
  await page.emulateMedia({ reducedMotion: 'reduce' });
  await openApp(page);
});
test.afterEach(async ({ page }) => expect(pageErrors.get(page)).toEqual([]));

test('entry dialog contains keyboard focus, closes natively, and returns focus', async ({ page }) => {
  await page.locator('#newButton').click();
  const dialog = page.locator('dialog:modal');
  await expect(dialog).toHaveCount(1);
  await expect(page.locator('#entryDescriptionTrigger')).toBeFocused();
  await expect(page.locator('#entryDate')).toHaveValue('');
  // Even a script cannot focus a background button while showModal is active.
  await page.locator('#refreshButton').evaluate(node => node.focus());
  expect(await page.evaluate(() => !!document.activeElement.closest('dialog'))).toBe(true);
  for (let i = 0; i < 30; i++) {
    await page.keyboard.press('Tab');
    expect(await page.evaluate(() => document.activeElement === document.body || !!document.activeElement.closest('dialog'))).toBe(true);
  }
  await page.keyboard.press('Escape');
  await expect(dialog).toHaveCount(0);
  await expect(page.locator('#newButton')).toBeFocused();
});

test('positive amounts are required and accessible errors clear after correction', async ({ page }) => {
  await page.locator('#newButton').click();
  await page.locator('#entryDate').fill(date(15));
  await selectEntryDescription(page, 'Sample meal');
  await page.locator('#entryCategory').selectOption('Food');
  await page.locator('#entryAmount').fill('0');
  await page.locator('#saveEntry').click();
  await expect(page.locator('#entryAmount')).toHaveAttribute('aria-invalid', 'true');
  await expect(page.locator('#entryAmount')).toHaveAttribute('aria-describedby', 'validation-entryAmount');
  await expect(page.locator('#validation-entryAmount')).toBeVisible();
  await expect(page.locator('#entryAmount')).toHaveCSS('border-top-color', 'rgb(241, 131, 128)');
  expect(await page.evaluate(() => __calls.filter(c => c.method === 'addTransaction').length)).toBe(0);
  await page.locator('#entryAmount').fill('10');
  await expect(page.locator('#entryAmount')).toHaveAttribute('aria-invalid', 'false');
  await expect(page.locator('#validation-entryAmount')).toBeHidden();
  await page.evaluate(() => { __saveMode = 'error'; });
  await page.locator('#saveEntry').click();
  await page.getByRole('button', { name: 'Review save', exact: true }).click();
  await expect(page.locator('#formError')).toHaveText(/Sample server validation failed/);
  await expect(page.locator('#formError')).toHaveAttribute('role', 'alert');
  await expect(page.locator('dialog:modal')).toHaveCount(1);
});

test('an edit saves in the background without blocking the next draft or closing it later', async ({ page }) => {
  await navigate(page, 'transactions');
  const details = page.locator('[data-details-row="29"]');
  if (await details.isVisible()) await details.click();
  await page.locator('[data-edit-row="29"]').click();
  await page.locator('#entryAmount').fill('10');
  await page.evaluate(() => { __saveMode = 'pending'; });
  await page.locator('#saveEntry').click();
  await expect(page.locator('dialog:modal')).toHaveCount(0);
  await fillEntry(page, 'Sample next draft', 15);
  await page.evaluate(() => __pendingSave.success({ ok: true }));
  await expect(page.locator('#saveQueueContainer')).toContainText('0 pending');
  await expect(page.locator('#entryDescription')).toHaveValue('Sample next draft');
  await expect(page.locator('#entryAmount')).toHaveValue('15');
});

test('custom calendar commits only on checkmark and retains its native dialog', async ({ page }) => {
  await navigate(page, 'transactions');
  await page.locator('#transactionFilter-period').selectOption('custom');
  await page.locator('#transactionFilter-from').click();
  await page.locator('dialog').evaluate(node => { node.dataset.originalDialog = 'yes'; });
  await page.locator('#calendarMonth').selectOption('0');
  await page.locator('#calendarDay-15').click();
  await expect(page.locator('dialog')).toHaveAttribute('data-original-dialog', 'yes');
  await page.locator('#cancelCalendar').click();
  await expect(page.locator('#transactionFilter-from')).toHaveText(/Choose/);
  await page.locator('#transactionFilter-from').click();
  await page.locator('#calendarDay-15').click();
  await page.locator('#confirmCalendar').click();
  await expect(page.locator('#transactionFilter-from')).toBeFocused();
  await page.locator('#transactionFilter-to').click();
  await expect(page.locator('#calendarDay-14')).toBeDisabled();
  await page.locator('#calendarDay-21').click();
  await page.locator('#confirmCalendar').click();
  await expect(page.locator('#filteredTransactionCount')).toHaveText('7');
});

test('filters preserve search focus and announce a short total across all pages', async ({ page }) => {
  await navigate(page, 'transactions');
  await expect(page.locator('#content')).not.toHaveAttribute('aria-live');
  await page.locator('#search').fill('Sample purchase');
  await expect(page.locator('#search')).toBeFocused();
  await expect(page.locator('#filteredTransactionCount')).toHaveText('29');
  await expect(page.locator('#viewStatus')).toContainText('29 matching transactions');
  await page.locator('#typeFilter').click();
  await page.locator('#applyTransactionMulti').click();
  await expect(page.locator('#typeFilter')).toBeFocused();
  await expect(page.locator('#filteredTransactionCount')).toHaveText('29');
  await page.getByRole('button', { name: 'Next transaction page', exact: true }).click();
  await expect(page.locator('#filteredTransactionCount')).toHaveText('29');
});

test('delete confirmation focuses Cancel and does not delete before confirmation', async ({ page }) => {
  await navigate(page, 'transactions');
  const details = page.locator('[data-details-row="29"]');
  if (await details.isVisible()) await details.click();
  const remove = page.locator('[data-delete-row="29"]');
  await remove.click();
  await expect(page.locator('#cancelDelete')).toBeFocused();
  expect(await page.evaluate(() => __calls.some(c => c.method === 'deleteTransaction'))).toBe(false);
  await page.locator('#cancelDelete').click();
  await expect(remove).toBeFocused();
  await remove.click();
  await page.locator('#confirmDelete').click();
  await expect(page.locator('dialog:modal')).toHaveCount(0);
  expect(await page.evaluate(() => __calls.filter(c => c.method === 'deleteTransaction').length)).toBe(1);
});

test('mobile navigation enters the top layer and desktop sidebar recovers after resize', async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 700 });
  await page.locator('#mobileMenuButton').click();
  await expect(page.locator('#navigationPanel')).toHaveAttribute('popover', 'manual');
  expect(await page.locator('#navigationPanel').evaluate(node => node.matches(':popover-open'))).toBe(true);
  await expect(page.locator('#mainWorkspace')).toHaveJSProperty('inert', true);
  await page.keyboard.press('Escape');
  await expect(page.locator('#mobileMenuButton')).toBeFocused();
  await page.locator('#mobileMenuButton').click();
  await page.setViewportSize({ width: 1280, height: 800 });
  await expect(page.locator('#navigationPanel')).not.toHaveAttribute('popover');
  await expect(page.locator('[data-view="transactions"]')).toBeVisible();
  await expect(page.locator('#mainWorkspace')).toHaveJSProperty('inert', false);
});

test('dialog fits a narrow and reduced-height viewport, with reachable touch controls', async ({ page }) => {
  await page.setViewportSize({ width: 320, height: 568 });
  await page.locator('#newButton').click();
  await page.setViewportSize({ width: 320, height: 340 });
  const box = await page.locator('dialog:modal').boundingBox();
  expect(box.x).toBeGreaterThanOrEqual(0);
  expect(box.x + box.width).toBeLessThanOrEqual(320);
  expect(box.y).toBeGreaterThanOrEqual(0);
  expect(box.y + box.height).toBeLessThanOrEqual(340);
  const close = await page.locator('dialog .close').boundingBox();
  expect(close.width).toBeGreaterThanOrEqual(44);
  expect(close.height).toBeGreaterThanOrEqual(44);
  const journal = await page.locator('#entryType').boundingBox();
  const entryDate = await page.locator('#entryDate').boundingBox();
  expect(journal.height).toBeGreaterThanOrEqual(44);
  expect(Math.abs(journal.height - entryDate.height)).toBeLessThanOrEqual(2);
  if (test.info().project.name === 'iphone-webkit')
    await page.screenshot({ path: test.info().outputPath('small-dialog.png') });
  await page.locator('#cancelEntry').scrollIntoViewIfNeeded();
  await page.locator('#cancelEntry').click();
  await expect(page.locator('dialog:modal')).toHaveCount(0);
  expect(await page.locator('#content').evaluate(node => node.getAnimations().length)).toBe(0);
});

test('blank and selected dates stay aligned and contained on narrow phones', async ({ page }) => {
  await page.locator('#newButton').click();
  for (const width of [320, 393, 430]) {
    await page.setViewportSize({ width, height: 740 });
    for (const value of ['', date(15)]) {
      await page.locator('#entryDate').fill(value);
      const geometry = await page.evaluate(() => {
        const date = document.querySelector('#entryDate');
        const style = getComputedStyle(date);
        const box = node => {
          const { x, y, width, height, right } = node.getBoundingClientRect();
          return { x, y, width, height, right };
        };
        return { date: box(date), field: box(date.closest('.field')),
          journal: box(document.querySelector('#entryType')),
          appearance: style.appearance, paddingTop: style.paddingTop, paddingBottom: style.paddingBottom,
          overflow: document.querySelector('dialog').scrollWidth - document.querySelector('dialog').clientWidth };
      });
      expect(Math.abs(geometry.date.y - geometry.journal.y)).toBeLessThanOrEqual(1);
      expect(Math.abs(geometry.date.height - geometry.journal.height)).toBeLessThanOrEqual(2);
      expect(geometry.date.right).toBeLessThanOrEqual(geometry.field.right + 1);
      expect(Math.abs(geometry.date.width - geometry.journal.width)).toBeLessThanOrEqual(1);
      expect(geometry.overflow).toBeLessThanOrEqual(1);
      expect(geometry.appearance).toBe('none');
      expect(geometry.paddingTop).toBe('0px');
      expect(geometry.paddingBottom).toBe('0px');
    }
  }
  await expect(page.locator('#entryDate')).toHaveValue(date(15));
  expect(await page.locator('#entryDate').evaluate(node => node.checkValidity())).toBe(true);
});

test('Manage and bulk-action dialogs retain their safe actions and confirmation flow', async ({ page }) => {
  await navigate(page, 'payments');
  await page.getByRole('button', { name: 'Edit Sample meal', exact: true }).click();
  await expect(page.locator('#manageChoiceName')).toHaveValue('Sample meal');
  await page.keyboard.press('Escape');
  await expect(page.getByRole('button', { name: 'Edit Sample meal', exact: true })).toBeFocused();
  await page.locator('[data-manage="groups"]').click();
  await page.getByRole('button', { name: 'Remove Sample project', exact: true }).click();
  await expect(page.locator('#cancelManageChoice')).toBeFocused();
  await page.locator('#cancelManageChoice').click();
  await navigate(page, 'transactions');
  await page.locator('#selectPageTransactions').check();
  await page.locator('#editSelectedTransactions').click();
  await expect(page.locator('#cancelBulkEdit')).toBeFocused();
  await page.locator('#bulkUse-amount').check();
  await page.locator('#bulkAmount').fill('20');
  await page.locator('#saveBulkEdit').click();
  await expect(page.locator('#bulkEditPreview')).toContainText('Amount');
  await page.locator('#cancelBulkEdit').click();
  await page.locator('#deleteSelectedTransactions').click();
  await expect(page.locator('#cancelSelectedDeletion')).toBeFocused();
  await page.keyboard.press('Escape');
  expect(await page.evaluate(() => __calls.some(c => ['updateTransactions', 'deleteTransactions', 'manageChoice'].includes(c.method)))).toBe(false);
  await page.evaluate(() => {
    state.data.transactions.slice(0, 2).forEach(entry => {
      entry.issues = ['Possible duplicate']; entry.duplicateGroup = 'fictional-match';
    });
  });
  await navigate(page, 'review');
  await page.locator('#deleteAllDuplicates').click();
  await expect(page.locator('#cancelBulk')).toBeFocused();
  await page.locator('#cancelBulk').click();
  expect(await page.evaluate(() => __calls.some(c => c.method === 'bulkReview'))).toBe(false);
});

test('native dialogs work inside an Apps Script-style sandboxed iframe', async ({ page }) => {
  // Navigate away first so old app timers cannot run in the outer test shell.
  await page.goto('about:blank');
  await page.setContent('<!doctype html><meta name="viewport" content="width=device-width,initial-scale=1"><style>body{margin:0}iframe{display:block;width:100vw;height:100dvh;border:0}</style><iframe title="Kashlo test app" sandbox="allow-scripts allow-same-origin allow-forms allow-modals allow-popups" src="http://kashlo.test/"></iframe>');
  const app = page.frameLocator('iframe');
  await expect(app.locator('#connectionLabel')).toHaveText('Connected to Google Sheets');
  await app.locator('#newButton').click();
  await expect(app.locator('dialog:modal')).toHaveCount(1);
  await app.locator('#refreshButton').evaluate(node => node.focus());
  expect(await app.locator('dialog').evaluate(node => node.contains(document.activeElement))).toBe(true);
  await app.locator('#cancelEntry').click();
  await expect(app.locator('dialog:modal')).toHaveCount(0);
  await expect(app.locator('#newButton')).toBeFocused();
});

test('dashboard and Manage controls stay interactive through repeated iframe renders without panel motion', async ({ page }) => {
  await page.emulateMedia({ reducedMotion: 'no-preference' });
  await page.goto('about:blank');
  await page.setContent('<!doctype html><meta name="viewport" content="width=device-width,initial-scale=1"><style>body{margin:0}iframe{display:block;width:100vw;height:100dvh;border:0}</style><iframe title="Kashlo test app" sandbox="allow-scripts allow-same-origin allow-forms allow-modals allow-popups" src="http://kashlo.test/"></iframe>');
  const app = page.frameLocator('iframe');
  await expect(app.locator('#connectionLabel')).toHaveText('Connected to Google Sheets');
  const navigateFrame = async view => {
    if (await app.locator('#mobileMenuButton').isVisible()) await app.locator('#mobileMenuButton').click();
    await app.locator('[data-view="' + view + '"]').click();
  };
  for (let cycle = 0; cycle < 3; cycle++) {
    await navigateFrame('dashboards');
    for (const view of ['spending', 'cashflow', 'groups']) {
      const button = app.locator('[data-dashboard="' + view + '"]');
      await button.click();
      await expect(button).toHaveAttribute('aria-pressed', 'true');
      await button.focus();
      await expect(button).toBeFocused();
      await page.keyboard.press('Enter');
      await expect(button).toHaveAttribute('aria-pressed', 'true');
      expect(await app.locator('#content').evaluate(node => ({ transform: getComputedStyle(node).transform,
        opacity: getComputedStyle(node).opacity, animations: node.getAnimations().length, inert: node.inert })))
        .toEqual({ transform: 'none', opacity: '1', animations: 0, inert: false });
    }
    await app.locator('#newButton').click();
    await app.locator('#cancelEntry').click();
    await navigateFrame('payments');
    await app.locator('#lookupSearch').click();
    await expect(app.locator('#lookupSearch')).toBeFocused();
    await app.locator('#lookupSearch').fill('meal');
    await app.getByRole('button', { name: 'Edit Sample meal', exact: true }).click();
    await app.locator('#cancelManageChoice').click();
    await expect(app.locator('dialog:modal')).toHaveCount(0);
  }
});

test('multiple new transactions save in order while the next draft stays editable', async ({ page }) => {
  await page.evaluate(() => { __saveMode = 'pending'; });
  await fillEntry(page, 'First sample purchase', 10);
  await page.locator('#saveEntry').click();
  await expect(page.locator('dialog:modal')).toHaveCount(0);
  await expect(page.locator('#saveQueueContainer')).toContainText('Saving');
  await fillEntry(page, 'Second sample purchase', 20);
  await page.evaluate(() => __pendingSave.success({ ok: true }));
  await expect.poll(() => page.evaluate(() => __calls.filter(c => c.method === 'getData').length)).toBe(2);
  await expect(page.locator('#entryDescription')).toHaveValue('Second sample purchase');
  await expect(page.locator('#entryAmount')).toHaveValue('20');
  await expect(page.locator('#entryTrip')).toHaveValue('Sample project');
  await expect(page.locator('#entryPaymentDetail')).toHaveValue('Sample card');
  await expect(page.locator('#entryNotes')).toHaveValue('Sample notes for Second sample purchase');
  await page.locator('#saveEntry').click();
  await fillEntry(page, 'Third sample purchase', 30);
  await page.locator('#saveEntry').click();
  expect(await page.evaluate(() => __calls.filter(c => c.method === 'addTransaction').length)).toBe(2);
  await expect(page.locator('#saveQueueContainer')).toContainText('Waiting to save');
  await page.evaluate(() => __pendingSave.success({ ok: true }));
  await expect.poll(() => page.evaluate(() => __calls.filter(c => c.method === 'addTransaction').length)).toBe(3);
  await page.evaluate(() => __pendingSave.success({ ok: true }));
  await expect(page.locator('#saveQueueContainer')).toContainText('0 pending');
  const calls = await page.evaluate(() => __calls.filter(c => c.method === 'addTransaction').map(c => c.args));
  expect(calls.map(c => c.amount)).toEqual(['10', '20', '30']);
  expect(new Set(calls.map(c => c.requestId)).size).toBe(3);
  expect(calls.every(c => c.workspaceRevision === 'browser-test-workspace')).toBe(true);
});

test('rejected background entries restore every field and retry with the same submission ID', async ({ page }) => {
  await page.evaluate(() => { __saveMode = 'error'; });
  await fillEntry(page, 'Correctable sample', 10);
  await page.locator('#saveEntry').click();
  await page.getByRole('button', { name: 'Review save', exact: true }).click();
  await expect(page.locator('#entryDescription')).toHaveValue('Correctable sample');
  await expect(page.locator('#entryDate')).toHaveValue(date(15));
  await expect(page.locator('#entryAmount')).toHaveValue('10');
  await expect(page.locator('#entryCategory')).toHaveValue('Food');
  await expect(page.locator('#entryTrip')).toHaveValue('Sample project');
  await expect(page.locator('#entryPaymentMethod')).toHaveValue('Card');
  await expect(page.locator('#entryPaymentDetail')).toHaveValue('Sample card');
  await expect(page.locator('#entryNotes')).toHaveValue('Sample notes for Correctable sample');
  await page.locator('#entryAmount').fill('11');
  await page.evaluate(() => { __saveMode = 'success'; });
  await page.locator('#saveEntry').click();
  await expect(page.locator('#saveQueueContainer')).toContainText('0 pending · 0 need attention');
  const calls = await page.evaluate(() => __calls.filter(c => c.method === 'addTransaction').map(c => c.args));
  expect(calls).toHaveLength(2);
  expect(calls[0].requestId).toBe(calls[1].requestId);
  expect(calls[1].amount).toBe('11');
});

test('uncertain writes are retained without automatic replay and do not block unrelated entries', async ({ page }) => {
  await page.evaluate(() => { __saveMode = 'pending'; __receiptState = 'uncertain'; });
  await fillEntry(page, 'Uncertain sample', 10);
  await page.locator('#saveEntry').click();
  await page.evaluate(() => __pendingSave.failure({ message: 'Sample write may have started' }));
  await page.getByRole('button', { name: 'Review save', exact: true }).click();
  await expect(page.locator('dialog')).toContainText('The result is uncertain');
  await expect(page.locator('#entryForm')).toHaveCount(0);
  await expect(page.locator('#retryUnconfirmedSave')).toHaveCount(0);
  await page.locator('#closeSaveReview').click();
  expect(await page.evaluate(() => {
    const event = new Event('beforeunload', { cancelable: true });
    window.dispatchEvent(event); return event.defaultPrevented;
  })).toBe(true);
  await page.evaluate(() => { __saveMode = 'success'; });
  await fillEntry(page, 'Independent sample', 20);
  await page.locator('#saveEntry').click();
  await expect(page.locator('#saveQueueContainer')).toContainText('1 need attention');
  await expect.poll(() => page.evaluate(() => __calls.filter(c => c.method === 'addTransaction').length)).toBe(2);
  expect(await page.evaluate(() => __calls.filter(c => c.method === 'addTransaction' && c.args.description === 'Uncertain sample').length)).toBe(1);
});

test('a lost response is resolved from its receipt without appending again', async ({ page }) => {
  await page.evaluate(() => { __saveMode = 'pending'; });
  await fillEntry(page, 'Confirmed sample', 10);
  await page.locator('#saveEntry').click();
  await page.evaluate(() => {
    const submitted = __calls.find(c => c.method === 'addTransaction').args;
    __receipts[submitted.requestId] = { status: 'saved', result: { ok: true, row: 32 } };
    __pendingSave.failure({ message: 'Sample lost response' });
  });
  await expect(page.locator('#saveQueueContainer')).toContainText('Saved to Google Sheet');
  expect(await page.evaluate(() => __calls.filter(c => c.method === 'addTransaction').length)).toBe(1);
  await expect(page.getByRole('button', { name: 'Review save', exact: true })).toHaveCount(0);
});

test('when receipt lookup is unavailable only an identical explicit retry is offered', async ({ page }) => {
  await page.evaluate(() => { __saveMode = 'pending'; __receiptState = 'offline'; });
  await fillEntry(page, 'Offline sample', 10);
  await page.locator('#saveEntry').click();
  await page.evaluate(() => __pendingSave.failure({ message: 'Sample connection lost' }));
  await page.getByRole('button', { name: 'Review save', exact: true }).click();
  await expect(page.locator('#entryForm')).toHaveCount(0);
  await expect(page.locator('#retryUnconfirmedSave')).toBeVisible();
  await page.locator('#retryUnconfirmedSave').click();
  await expect.poll(() => page.evaluate(() => __calls.filter(c => c.method === 'addTransaction').length)).toBe(2);
  const calls = await page.evaluate(() => __calls.filter(c => c.method === 'addTransaction').map(c => c.args));
  expect(calls[0]).toEqual(calls[1]);
  await page.evaluate(() => __pendingSave.success({ ok: true }));
  await expect(page.locator('#saveQueueContainer')).toContainText('0 pending · 0 need attention');
});

test('double submission is ignored and workspace settings wait for pending entries', async ({ page }) => {
  await page.evaluate(() => { __saveMode = 'pending'; });
  await fillEntry(page, 'Single sample', 10);
  await page.locator('#entryForm').evaluate(form => {
    form.dispatchEvent(new Event('submit', { cancelable: true }));
    form.dispatchEvent(new Event('submit', { cancelable: true }));
  });
  await expect(page.locator('dialog:modal')).toHaveCount(0);
  expect(await page.evaluate(() => __calls.filter(c => c.method === 'addTransaction').length)).toBe(1);
  await page.evaluate(() => {
    state.profile = { setupRequired: false };
    const form = document.createElement('form'); form.id = 'profileForm';
    const error = document.createElement('p'); error.id = 'profileError';
    document.querySelector('#content').append(form, error);
    bindProfile();
    form.dispatchEvent(new Event('submit', { cancelable: true }));
  });
  await expect(page.locator('#profileError')).toContainText('Finish or review pending saves');
  expect(await page.evaluate(() => __calls.some(c => c.method === 'saveWorkspaceSettings'))).toBe(false);
  await page.evaluate(() => __pendingSave.success({ ok: true }));
});

test('saved amounts fill new entries, offer multiple choices and preserve manual and edited amounts', async ({ page }) => {
  await page.evaluate(() => {
    state.data.savedAmounts = [
      { type: 'expense', description: 'Sample meal', amounts: [12, 25] },
      { type: 'investment', description: 'Sample fund', amounts: [100] },
    ];
  });
  await page.locator('#newButton').click();
  await selectEntryDescription(page, 'Sample meal');
  await expect(page.locator('#entryAmount')).toHaveValue('');
  await page.locator('#entryAmount').click();
  await expect(page.locator('#amountSuggestions')).toBeVisible();
  await page.keyboard.press('ArrowDown');
  await expect(page.locator('[data-suggested-amount="12"]')).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(page.locator('dialog:modal')).toHaveCount(1);
  await expect(page.locator('#amountSuggestions')).toBeHidden();
  await page.locator('#entryAmount').click();
  await page.locator('[data-suggested-amount="25"]').click();
  await expect(page.locator('#amountSuggestions')).toBeHidden();
  await expect(page.locator('#entryAmount')).toHaveValue('25');
  await page.locator('#entryAmount').fill('30');
  await selectEntryDescription(page, 'Sample fund');
  await expect(page.locator('#entryType')).toHaveValue('investment');
  await expect(page.locator('#entryAmount')).toHaveValue('30');
  await page.locator('#entryAmount').fill('');
  await selectEntryDescription(page, 'Sample fund');
  await expect(page.locator('#entryAmount')).toHaveValue('100');
  await selectEntryDescription(page, 'Something else');
  await expect(page.locator('#entryAmount')).toHaveValue('');
  await page.locator('#cancelEntry').click();
  await navigate(page, 'payments');
  await expect(page.locator('[data-manage="amounts"]')).toHaveCount(0);
  await page.locator('#lookupSearch').fill('meal');
  await expect(page.locator('#lookupSearch')).toBeFocused();
  await page.getByRole('button', { name: 'Edit Sample meal', exact: true }).click();
  await expect(page.locator('#manageDefaultAmounts')).toHaveValue('12, 25');
  await page.locator('#manageDefaultMethod').selectOption('Card');
  await page.locator('#manageDefaultDetail').selectOption('Sample card');
  await page.locator('#saveManageChoice').click();
  const call = await page.evaluate(() => __calls.find(call => call.method === 'manageChoice'));
  expect(call.args.defaults).toEqual({ amounts: [12, 25], paymentMethod: 'Card', paymentDetail: 'Sample card' });
});

test('description defaults fill payments but preserve manually chosen payments', async ({ page }) => {
  await page.evaluate(() => {
    state.data.savedAmounts = [{ type: 'expense', description: 'Sample meal', amounts: [12],
      paymentMethod: 'Card', paymentDetail: 'Sample card' }];
  });
  await page.locator('#newButton').click();
  await selectEntryDescription(page, 'Sample meal');
  await expect(page.locator('#entryAmount')).toHaveValue('12');
  await expect(page.locator('#entryPaymentMethod')).toHaveValue('Card');
  await expect(page.locator('#entryPaymentDetail')).toHaveValue('Sample card');
  await page.locator('#entryPaymentMethod').selectOption('Cash');
  await selectEntryDescription(page, 'Other sample');
  await selectEntryDescription(page, 'Sample meal');
  await expect(page.locator('#entryPaymentMethod')).toHaveValue('Cash');
});

test('monthly schedules have an editable form and automatic Review entries offer appropriate actions', async ({ page }) => {
  await navigate(page, 'payments');
  await page.locator('[data-manage="automatic"]').click();
  await expect(page.locator('#automaticForm')).toHaveCount(0);
  await page.locator('#addAutomaticEntry').click();
  await expect(page.locator('dialog:modal')).toHaveCount(1);
  await page.locator('#automaticCancel').click();
  await expect(page.locator('#addAutomaticEntry')).toBeFocused();
  await page.locator('#addAutomaticEntry').click();
  await page.locator('#automaticNotes').fill('Draft remains');
  await page.locator('#automaticDescriptionTrigger').click();
  await page.locator('#choiceSearch').fill('unmatched sample');
  await expect(page.locator('#choiceEmpty')).toBeVisible();
  await page.locator('#choiceSearch').fill('meal');
  await page.getByRole('radio', { name: 'Sample meal', exact: true }).check();
  await page.locator('#choiceApply').click();
  await expect(page.locator('dialog:modal')).toHaveCount(1);
  await expect(page.locator('#automaticDescriptionTrigger')).toContainText('Sample meal');
  await expect(page.locator('#automaticDescriptionTrigger')).toBeFocused();
  await expect(page.locator('#automaticNotes')).toHaveValue('Draft remains');
  await page.locator('#automaticCategoryTrigger').click();
  await page.locator('#choiceSearch').fill('Home');
  await page.getByRole('radio', { name: 'Home', exact: true }).check();
  await page.locator('#choiceCancel').click();
  await expect(page.locator('#automaticCategoryTrigger')).toContainText('Food');
  await page.locator('#automaticAmount').fill('19');
  await page.locator('#automaticFirstDate').fill(date(23));
  await page.locator('#automaticNotes').fill('Sample recurring notes');
  await page.locator('#automaticMethod').selectOption('Card');
  await page.locator('#automaticDetail').selectOption('Sample card');
  await page.evaluate(() => { __saveMode = 'pending'; });
  await page.locator('#automaticSave').click();
  await expect(page.locator('dialog:modal')).toHaveCount(0);
  await page.evaluate(() => { __saveMode = 'success'; __pendingSave.success({ ok: true }); });
  await expect(page.locator('dialog:modal')).toHaveCount(0);
  await expect(page.getByText('Sample meal · $19.00', { exact: true })).toBeVisible();
  const call = await page.evaluate(() => __calls.find(call => call.method === 'saveAutomaticEntry'));
  expect(call.args).toMatchObject({ action: 'save', type: 'expense', description: 'Sample meal',
    amount: '19', firstDate: date(23), paymentMethod: 'Card', paymentDetail: 'Sample card', notes: 'Sample recurring notes' });
  await page.evaluate(() => {
    state.data.transactions[0].issues = ['Automatic entry awaiting review'];
    state.data.transactions[0].reviewNote = 'Automatic entry: Sample monthly entry';
  });
  await navigate(page, 'review');
  await expect(page.getByRole('region', { name: 'Automatic entries to review' })).toBeVisible();
  await expect(page.locator('[data-auto-okay]')).toBeVisible();
  await expect(page.locator('#deleteAllDuplicates')).toHaveCount(0);
  await page.locator('[data-auto-okay]').click();
  const review = await page.evaluate(() => __calls.find(call => call.method === 'setReview'));
  expect(review.args).toMatchObject({ decision: 'Okay', acceptAutomatic: true });
});

test('Automatic entries opens with existing schedules and missing dates', async ({ page }) => {
  await page.evaluate(() => {
    state.data.automaticEntries = [
      { id: 'sample-schedule-valid', type: 'expense', description: 'Sample monthly item', amount: 19,
        category: 'Food', firstDate: String(state.data.config.year) + '-01-23', active: true },
      { id: 'sample-schedule-invalid', type: 'expense', description: 'Sample schedule needing a date', amount: 25,
        category: 'Food', firstDate: '', active: true },
    ];
    state.data.automaticErrors = ['Sample schedule needing a date: choose a valid first due date.'];
  });
  await navigate(page, 'payments');
  await page.locator('[data-manage="automatic"]').click();
  await expect(page.locator('#automaticForm')).toHaveCount(0);
  await expect(page.getByText('Sample monthly item · $19.00', { exact: true })).toBeVisible();
  await expect(page.locator('.automatic-entry-card')).toHaveCount(2);
  expect(await page.locator('#addAutomaticEntry').evaluate(button => button.closest('.card'))).toBeNull();
  for (const card of await page.locator('.automatic-entry-card').all()) {
    await expect(card.locator('h3')).toHaveCount(1);
    await expect(card.locator('footer button')).toHaveCount(3);
  }
  const header = await page.locator('.automatic-heading').boundingBox();
  const firstCard = await page.locator('.automatic-entry-card').first().boundingBox();
  expect(firstCard.y).toBeGreaterThanOrEqual(header.y + header.height);
  await page.screenshot({ path: test.info().outputPath('monthly-entry-cards.png'), fullPage: true });
  await expect(page.getByText(/choose a valid first due date/)).toBeVisible();
  await page.locator('[data-auto-edit="0"]').click();
  await expect(page.locator('#automaticDescriptionTrigger')).toContainText('Sample monthly item');
  await expect(page.locator('#automaticFirstDate')).toHaveValue(date(23));
});

test('automatic schedules offer repeat presets and preserve custom intervals when edited', async ({ page }) => {
  await navigate(page, 'payments');
  await page.locator('[data-manage="automatic"]').click();
  await page.getByRole('button', { name: 'Add automatic entry' }).click();
  await expect(page.locator('#automaticFrequency')).toHaveValue('months:1');
  for (const preset of ['weeks:1', 'weeks:2', 'weeks:4', 'months:1', 'months:2', 'months:3', 'months:12']) {
    await page.locator('#automaticFrequency').selectOption(preset);
    await expect(page.locator('#automaticRepeatEvery')).toBeDisabled();
    await expect(page.locator('#automaticIntervalField')).toBeHidden();
  }
  await page.locator('#automaticDescriptionTrigger').click();
  await page.getByRole('radio', { name: 'Sample meal', exact: true }).check();
  await page.locator('#choiceApply').click();
  await page.locator('#automaticAmount').fill('25');
  await page.locator('#automaticFirstDate').fill(date(1));
  await page.locator('#automaticFrequency').selectOption('custom');
  await page.locator('#automaticRepeatEvery').fill('0');
  await page.locator('#automaticSave').click();
  expect(await page.evaluate(() => __calls.some(call => call.method === 'saveAutomaticEntry'))).toBe(false);
  await page.locator('#automaticRepeatEvery').fill('5');
  await page.locator('#automaticRepeatUnit').selectOption('weeks');
  await page.locator('#automaticNotes').fill('Sample five-week schedule');
  await page.locator('#automaticDescriptionTrigger').click();
  await page.locator('#choiceCancel').click();
  await expect(page.locator('#automaticRepeatEvery')).toHaveValue('5');
  await page.locator('#automaticSave').click();
  await expect(page.locator('dialog:modal')).toHaveCount(0);
  await expect(page.locator('.automatic-entry-card')).toContainText('Every 5 weeks');
  const call = await page.evaluate(() => __calls.find(call => call.method === 'saveAutomaticEntry'));
  expect(call.args).toMatchObject({ repeatEvery: 5, repeatUnit: 'weeks', firstDate: date(1), amount: '25' });
  await page.locator('[data-auto-edit]').click();
  await expect(page.locator('#automaticFrequency')).toHaveValue('custom');
  await expect(page.locator('#automaticRepeatEvery')).toHaveValue('5');
  await expect(page.locator('#automaticRepeatUnit')).toHaveValue('weeks');
  await expect(page.locator('#automaticNotes')).toHaveValue('Sample five-week schedule');
  await page.screenshot({ path: test.info().outputPath('automatic-repeat.png'), style: '#activityContainer { visibility: hidden; }' });
  await page.locator('#automaticFrequency').selectOption('months:3');
  await page.locator('#automaticSave').click();
  await expect(page.locator('.automatic-entry-card')).toContainText('Quarterly');
  const calls = await page.evaluate(() => __calls.filter(call => call.method === 'saveAutomaticEntry'));
  expect(calls[1].args).toMatchObject({ repeatEvery: 3, repeatUnit: 'months' });
});

test('Manage search and Edit remain interactive after repeated dialog dismissal and refresh', async ({ page }) => {
  await page.emulateMedia({ reducedMotion: 'no-preference' });
  await navigate(page, 'payments');
  const search = page.locator('#lookupSearch');
  const edit = page.getByRole('button', { name: 'Edit Sample meal', exact: true });
  for (const dismissal of ['cancel', 'close', 'escape', 'save', 'cancel']) {
    await search.click();
    await expect(search).toBeFocused();
    await search.fill('meal');
    await edit.click();
    await expect(page.locator('#manageChoiceName')).toBeFocused();
    if (dismissal === 'escape') await page.keyboard.press('Escape');
    else if (dismissal === 'close') await page.locator('dialog .close').click();
    else if (dismissal === 'save') await page.locator('#saveManageChoice').click();
    else await page.locator('#cancelManageChoice').click();
    await expect(page.locator('dialog:modal')).toHaveCount(0);
    await search.click();
    await expect(search).toBeFocused();
    await search.fill('meal');
  }
  await page.locator('#refreshButton').click();
  await expect(page.locator('#refreshButton')).toBeEnabled();
  await search.click();
  await expect(search).toBeFocused();
  await edit.click();
  await expect(page.locator('#manageChoiceName')).toBeFocused();
});


test('Descriptions starts with the searchable list and opens creation only on request', async ({ page }) => {
  await navigate(page, 'payments');
  await expect(page.locator('#lookupForm')).toHaveCount(0);
  await expect(page.locator('#lookupSearch')).toBeVisible();
  await page.locator('#lookupSearch').fill('meal');
  const add = page.locator('#addDescription');
  await add.click();
  await expect(page.locator('#lookupName')).toBeFocused();
  await expect(page.locator('#descriptionJournal')).toHaveValue('expense');
  await page.locator('#lookupName').fill('Sample draft');
  await page.locator('#lookupDefaultAmounts').fill('12, 25');
  await page.locator('#descriptionJournal').selectOption('income');
  await expect(page.locator('#lookupName')).toHaveValue('Sample draft');
  await expect(page.locator('#lookupDefaultAmounts')).toHaveValue('12, 25');
  await expect(page.locator('#lookupDefaultMethod')).toHaveCount(0);
  await page.locator('#cancelLookup').click();
  await expect(add).toBeFocused();
  await expect(page.locator('#lookupSearch')).toHaveValue('meal');
  await expect(page.locator('#lookupType')).toHaveValue('expense');
  await expect(page.locator('#lookupForm')).toHaveCount(0);
  expect(await page.evaluate(() => __calls.filter(call => call.method === 'addLookupOption').length)).toBe(0);
  await add.click();
  await expect(page.locator('#lookupName')).toHaveValue('');
  await page.keyboard.press('Escape');
  await expect(add).toBeFocused();
});

test('Description popup saves each journal with defaults and supports creating a category', async ({ page }) => {
  await navigate(page, 'payments');
  for (const type of ['expense', 'income', 'investment']) {
    await page.locator('#addDescription').click();
    await page.locator('#descriptionJournal').selectOption(type);
    await page.locator('#lookupName').fill('Sample new ' + type);
    await page.locator('#lookupDefaultAmounts').fill('12, 25');
    if (type === 'expense') {
      await page.locator('#addLookupCategory').click();
      await page.locator('#newLookupCategory').fill('Sample new category');
      await page.locator('#lookupDefaultMethod').selectOption('Card');
      await page.locator('#lookupDefaultDetail').selectOption('Sample card');
    } else await page.locator('#lookupCategory').selectOption(type === 'income' ? 'Salary' : 'Investments');
    await page.locator('#saveLookup').click();
    await expect(page.locator('dialog:modal')).toHaveCount(0);
    await expect(page.locator('#lookupType')).toHaveValue(type);
    await expect(page.locator('.lookup-description').filter({ hasText: 'Sample new ' + type })).toBeVisible();
    const call = await page.evaluate(() => __calls.filter(call => call.method === 'addLookupOption').at(-1));
    expect(call.args.type).toBe(type);
    expect(call.args.defaults.amounts).toEqual([12, 25]);
    expect(call.args.defaults.paymentMethod).toBe(type === 'expense' ? 'Card' : '');
  }
  await page.locator('[data-manage="categories"]').click();
  await expect(page.locator('#lookupForm')).toHaveCount(0);
  await page.locator('#addCategory').click();
  await page.locator('#lookupName').fill('Sample standalone category');
  await page.locator('#saveLookup').click();
  await expect(page.getByRole('button', { name: 'Edit Sample standalone category', exact: true })).toBeVisible();
});

test('Description creation queues immutable input and leaves the next form usable after failure', async ({ page }) => {
  await navigate(page, 'payments');
  await page.locator('#addDescription').click();
  await page.locator('#lookupName').fill('Sample pending description');
  await page.locator('#lookupCategory').selectOption('Food');
  await page.evaluate(() => { __saveMode = 'pending'; });
  await page.locator('#saveLookup').click();
  await expect(page.locator('dialog:modal')).toHaveCount(0);
  await page.locator('#addDescription').click();
  await page.locator('#lookupName').fill('Sample next description');
  await page.evaluate(() => __pendingSave.failure({ message: 'Sample save failure' }));
  await expect(page.locator('#saveQueueContainer')).toContainText('1 need attention');
  await expect(page.locator('#lookupName')).toHaveValue('Sample next description');
  await page.locator('#cancelLookup').click();
  await page.getByRole('button', { name: 'Review save', exact: true }).click();
  await expect(page.locator('dialog:modal')).toContainText('Sample save failure');
  await expect(page.locator('dialog:modal')).toContainText('Sample pending description');
});

test('Manage categories, groups, and payment choices open creation only from Add buttons', async ({ page }) => {
  await navigate(page, 'payments');
  for (const [section, trigger, input, cancel] of [
    ['categories', '#addCategory', '#lookupName', '#cancelLookup'],
    ['groups', '#addExpenseGroup', '#groupName', '#cancelGroup'],
    ['payments', '#addManagePaymentMethod', '#managePaymentTypeName', '#cancelPaymentMethod'],
    ['payments', '#addManagePaymentAccount', '#paymentOptionName', '#cancelPaymentAccount'],
  ]) {
    await page.locator('[data-manage="' + section + '"]').click();
    await expect(page.locator(input)).toHaveCount(0);
    await page.locator(trigger).click();
    await expect(page.locator(input)).toBeFocused();
    await page.locator(input).fill('Sample draft');
    await page.locator(cancel).click();
    await expect(page.locator('dialog:modal')).toHaveCount(0);
    await expect(page.locator(trigger)).toBeFocused();
    await page.locator(trigger).click();
    await expect(page.locator(input)).toHaveValue('');
    await page.keyboard.press('Escape');
    await expect(page.locator(trigger)).toBeFocused();
  }
  expect(await page.evaluate(() => __calls.filter(call => ['addLookupOption', 'createExpenseGroup', 'addPaymentType', 'managePaymentOption'].includes(call.method)).length)).toBe(0);
});

test('Manage creation popups add categories, expense groups, methods, and accounts to their lists', async ({ page }) => {
  await navigate(page, 'payments');
  await page.locator('[data-manage="categories"]').click();
  await page.locator('#addCategory').click();
  await page.locator('#categoryJournal').selectOption('income');
  await page.locator('#lookupName').fill('Sample added category');
  await page.locator('#saveLookup').click();
  await expect(page.locator('#lookupType')).toHaveValue('income');
  await expect(page.getByRole('button', { name: 'Edit Sample added category', exact: true })).toBeVisible();
  await page.locator('[data-manage="groups"]').click();
  await page.locator('#addExpenseGroup').click();
  await page.locator('#groupName').fill('Sample new project');
  await page.locator('#saveGroup').click();
  await expect(page.getByRole('button', { name: 'Edit Sample new project', exact: true })).toBeVisible();
  await page.locator('[data-manage="payments"]').click();
  await page.locator('#addManagePaymentMethod').click();
  await page.locator('#managePaymentTypeName').fill('Sample wallet');
  await page.locator('#manageSavePaymentType').click();
  await expect(page.getByRole('button', { name: 'Edit Sample wallet', exact: true })).toBeVisible();
  await page.locator('#addManagePaymentAccount').click();
  await expect(page.locator('#paymentOptionType')).toHaveValue('Sample wallet');
  await page.locator('#paymentOptionName').fill('Sample account');
  await page.locator('#addPaymentOption').click();
  await expect(page.getByRole('button', { name: 'Edit Sample account', exact: true })).toBeVisible();
  await expect(page.locator('dialog:modal')).toHaveCount(0);
  await page.locator('#addManagePaymentAccount').click();
  await expect(page.locator('#paymentOptionType')).toHaveValue('Sample wallet');
  await page.locator('#cancelPaymentAccount').click();
});

test('Manage creation queues each kind without blocking navigation or the next form', async ({ page }) => {
  await navigate(page, 'payments');
  await page.evaluate(() => { __saveMode = 'pending'; });
  for (const [section, trigger, input, save] of [
    ['categories', '#addCategory', '#lookupName', '#saveLookup'],
    ['groups', '#addExpenseGroup', '#groupName', '#saveGroup'],
    ['payments', '#addManagePaymentMethod', '#managePaymentTypeName', '#manageSavePaymentType'],
    ['payments', '#addManagePaymentAccount', '#paymentOptionName', '#addPaymentOption'],
  ]) {
    await page.locator('[data-manage="' + section + '"]').click();
    await page.locator(trigger).click();
    await page.locator(input).fill('Sample pending ' + section);
    await page.locator(save).click();
    await expect(page.locator('dialog:modal')).toHaveCount(0);
  }
  expect(await page.evaluate(() => __calls.filter(call => ['addLookupOption','createExpenseGroup','addPaymentType','managePaymentOption'].includes(call.method)).length)).toBe(1);
  for (let i = 0; i < 4; i++) {
    await expect.poll(() => page.evaluate(() => __calls.filter(call => ['addLookupOption','createExpenseGroup','addPaymentType','managePaymentOption'].includes(call.method)).length)).toBe(i + 1);
    await page.evaluate(() => __pendingSave.success({ ok: true }));
  }
  await expect(page.locator('#saveQueueContainer')).toContainText('0 pending');
});

test('Review edits group status and new-entry choices exclude completed groups while historical edits keep tags', async ({ page }) => {
  await page.evaluate(() => {
    state.data.trips = ['Sample active group', 'Sample new group', 'Sample completed group'];
    state.data.groupStatuses = [
      { name: 'Sample active group', status: 'In progress' },
      { name: 'Sample new group', status: 'Not started' },
      { name: 'Sample completed group', status: 'Completed' },
    ];
    state.data.transactions[0].trip = 'Sample completed group';
    __snapshot = structuredClone(state.data);
  });
  await navigate(page, 'review');
  await expect(page.getByRole('heading', { name: 'Monthly completeness' })).toBeVisible();
  await expect(page.getByRole('heading', { name: 'Expense group review' })).toBeVisible();
  const monthly = await page.locator('[aria-labelledby="monthlyReviewTitle"]').boundingBox();
  const groups = await page.locator('[aria-labelledby="groupReviewTitle"]').boundingBox();
  if (page.viewportSize().width >= 1000) {
    expect(Math.abs(monthly.y - groups.y)).toBeLessThan(2);
    expect(groups.x).toBeGreaterThanOrEqual(monthly.x + monthly.width);
  } else {
    expect(Math.abs(monthly.x - groups.x)).toBeLessThan(2);
    expect(groups.y).toBeGreaterThanOrEqual(monthly.y + monthly.height);
  }

  const status = page.getByLabel('Status for expense group Sample active group', { exact: true });
  await status.selectOption('Completed');
  await expect(status).toBeEnabled();
  const call = await page.evaluate(() => __calls.filter(call => call.method === 'setGroupStatus').at(-1));
  expect(call.args).toMatchObject({ name: 'Sample active group', status: 'Completed', previousStatus: 'In progress' });
  await page.locator('#newButton').click();
  await expect(page.locator('#entryTrip option')).toHaveText(['No expense group', 'Sample new group']);
  await page.locator('#cancelEntry').click();
  await page.evaluate(() => openEntry(state.data.transactions[0]));
  await expect(page.locator('#entryTrip')).toHaveValue('Sample completed group');
  await expect(page.locator('#entryTrip option')).toHaveText(['No expense group', 'Sample new group', 'Sample completed group']);
  await page.locator('#cancelEntry').click();
  await status.selectOption('In progress');
  await expect(status).toBeEnabled();
  await page.locator('#newButton').click();
  await expect(page.locator('#entryTrip option')).toHaveText(['No expense group', 'Sample active group', 'Sample new group']);
  await page.locator('#cancelEntry').click();
  await navigate(page, 'payments');
  await page.locator('[data-manage="groups"]').click();
  await expect(page.locator('.reviewitem').filter({ hasText: 'Sample completed group' })).toContainText('Completed');
});

test('group review preserves the previous status on failure and updates status after a saved new transaction', async ({ page }) => {
  await navigate(page, 'review');
  const status = page.getByLabel('Status for expense group Sample project', { exact: true });
  await page.evaluate(() => { __saveMode = 'pending'; });
  await status.selectOption('Completed');
  await expect(status).toBeEnabled();
  await page.evaluate(() => __pendingSave.failure({ message: 'Sample status failure' }));
  await expect(status).toHaveValue('Not started');
  await expect(status).toBeEnabled();
  await page.evaluate(() => { __saveMode = 'success'; });
  await fillEntry(page, 'Sample group payment', 25);
  await page.locator('#saveEntry').click();
  await expect(page.locator('#saveQueueContainer')).toContainText('Saved');
  await expect(status).toHaveValue('In progress');
});


test('group and month status changes share an ordered queue while the next draft stays usable', async ({ page }) => {
  await page.evaluate(() => {
    __snapshot.trips.push('Sample second project');
    __snapshot.groupStatuses.push({ name: 'Sample second project', status: 'Not started' });
    state.data = structuredClone(__snapshot);
    __saveMode = 'pending';
  });
  await navigate(page, 'review');
  const first = page.getByLabel('Status for expense group Sample project', { exact: true });
  const second = page.getByLabel('Status for expense group Sample second project', { exact: true });
  await first.selectOption('Completed');
  await second.selectOption('Completed');
  await page.getByLabel('Record status for January', { exact: true }).selectOption('In progress');
  await first.selectOption('In progress');
  await expect(first).toBeEnabled(); await expect(second).toBeEnabled();
  expect(await page.evaluate(() => state.saveBusy)).toBe(false);
  expect(await page.evaluate(() => __calls.filter(call => ['setGroupStatus', 'setMonthStatus'].includes(call.method)).length)).toBe(1);
  await fillEntry(page, 'Sample draft during status saves', 42);
  for (let i = 0; i < 4; i++) {
    await expect.poll(() => page.evaluate(() => __calls.filter(call => ['setGroupStatus', 'setMonthStatus'].includes(call.method)).length)).toBe(i + 1);
    await page.evaluate(() => __pendingSave.success({ ok: true }));
    await expect(page.locator('#entryDescription')).toHaveValue('Sample draft during status saves');
  }
  await expect(page.locator('#saveQueueContainer')).toContainText('0 pending');
  await expect(page.locator('#entryAmount')).toHaveValue('42');
  const calls = await page.evaluate(() => __calls.filter(call => ['setGroupStatus', 'setMonthStatus'].includes(call.method)));
  expect(calls.map(call => call.method)).toEqual(['setGroupStatus', 'setGroupStatus', 'setMonthStatus', 'setGroupStatus']);
  expect(calls[3].args.previousStatus).toBe('Completed');
  await page.locator('#cancelEntry').click();
  await expect(first).toHaveValue('In progress');
  await expect(second).toHaveValue('Completed');
});

test('mixed edit, confirmed deletion, and new transaction writes run one at a time', async ({ page }) => {
  await page.evaluate(() => { __saveMode = 'pending'; openEntry(state.data.transactions[0]); });
  await page.locator('#entryAmount').fill('51');
  await page.locator('#saveEntry').click();
  await page.evaluate(() => openDelete(state.data.transactions[1]));
  expect(await page.evaluate(() => __calls.some(call => call.method === 'deleteTransaction'))).toBe(false);
  await page.locator('#confirmDelete').click();
  await fillEntry(page, 'Sample new queued purchase', 72);
  await page.locator('#saveEntry').click();
  const methods = ['updateTransaction', 'deleteTransaction', 'addTransaction'];
  expect(await page.evaluate(methods => __calls.filter(call => methods.includes(call.method)).length, methods)).toBe(1);
  for (let i = 0; i < 3; i++) {
    await expect.poll(() => page.evaluate(methods => __calls.filter(call => methods.includes(call.method)).length, methods)).toBe(i + 1);
    await page.evaluate(() => __pendingSave.success({ ok: true }));
  }
  await expect(page.locator('#saveQueueContainer')).toContainText('0 pending');
  const calls = await page.evaluate(methods => __calls.filter(call => methods.includes(call.method)), methods);
  expect(calls.map(call => call.method)).toEqual(methods);
  expect(calls[0].args.amount).toBe('51');
  expect(calls[1].args).toMatchObject({ row: 3, confirmed: true, fingerprint: 'fictional-1' });
  expect(calls[2].args.amount).toBe('72');
});

test('queued bulk payloads are immutable and unconfirmed writes never replay automatically', async ({ page }) => {
  await page.evaluate(() => {
    __saveMode = 'pending'; __receiptState = 'uncertain';
    queueChange('setMonthStatus', { month: 1, status: 'Complete', requestId: 'sample-first-queued-request' }, 'Sample first status', { close: false });
    const payload = { entries: [{ type: 'expense', row: 2, fingerprint: 'fictional-0' }], changes: { amount: 17, notes: 'Sample original note' }, confirmed: true, requestId: 'sample-bulk-queued-request' };
    queueChange('updateTransactions', payload, 'Sample bulk edit', { close: false });
    payload.entries[0].row = 99; payload.changes.amount = 999; payload.changes.notes = 'Later draft';
  });
  await page.evaluate(() => __pendingSave.failure({ message: 'Sample uncertain status write' }));
  await expect.poll(() => page.evaluate(() => __calls.filter(call => call.method === 'updateTransactions').length)).toBe(1);
  const bulk = await page.evaluate(() => __calls.find(call => call.method === 'updateTransactions').args);
  expect(bulk.entries[0].row).toBe(2);
  expect(bulk.changes).toEqual({ amount: 17, notes: 'Sample original note' });
  await page.evaluate(() => __pendingSave.success({ ok: true }));
  await expect(page.locator('#saveQueueContainer')).toContainText('1 need attention');
  expect(await page.evaluate(() => __calls.filter(call => call.method === 'setMonthStatus').length)).toBe(1);
  await page.getByRole('button', { name: 'Review save', exact: true }).click();
  await expect(page.locator('dialog:modal')).toContainText('Sample uncertain status write');
  await expect(page.locator('#retryUnconfirmedSave')).toHaveCount(0);
});

test('transaction form selects saved payment choices and creates them only in Manage', async ({ page }) => {
  await page.locator('#newButton').click();
  await expect(page.locator('#newEntryPaymentType, #newPaymentName, #inlinePayment')).toHaveCount(0);
  await page.locator('#entryPaymentMethod').selectOption('Card');
  await page.locator('#entryPaymentDetail').selectOption('Sample card');
  await expect(page.locator('#entryPaymentDetail')).toHaveValue('Sample card');
  await page.locator('#cancelEntry').click();
  await navigate(page, 'payments');
  await page.locator('[data-manage="payments"]').click();
  await page.locator('#addManagePaymentMethod').click();
  await expect(page.locator('#managePaymentTypeName')).toBeVisible();
  await page.locator('#cancelPaymentMethod').click();
  await page.locator('#addManagePaymentAccount').click();
  await expect(page.locator('#paymentOptionName')).toBeVisible();
});

test('queued master saves do not reset a newer journal filter or draft', async ({ page }) => {
  await navigate(page, 'payments');
  await page.locator('[data-manage="categories"]').click();
  await page.locator('#addCategory').click();
  await page.locator('#lookupName').fill('Sample queued expense category');
  await page.evaluate(() => { __saveMode = 'pending'; });
  await page.locator('#saveLookup').click();
  await page.locator('#lookupType').selectOption('income');
  await page.locator('#addCategory').click();
  await page.locator('#lookupName').fill('Sample newer income draft');
  await page.evaluate(() => __pendingSave.success({ ok: true }));
  await expect(page.locator('#saveQueueContainer')).toContainText('0 pending');
  await expect(page.locator('#lookupType')).toHaveValue('income');
  await expect(page.locator('#categoryJournal')).toHaveValue('income');
  await expect(page.locator('#lookupName')).toHaveValue('Sample newer income draft');
});

test('duplicate Manage submission is ignored without locking the replacement form', async ({ page }) => {
  await navigate(page, 'payments');
  await page.locator('[data-manage="groups"]').click();
  await page.locator('#addExpenseGroup').click();
  await page.locator('#groupName').fill('Sample single group');
  await page.evaluate(() => { __saveMode = 'pending'; });
  await page.locator('#groupForm').evaluate(form => {
    form.dispatchEvent(new Event('submit', { cancelable: true }));
    form.dispatchEvent(new Event('submit', { cancelable: true }));
  });
  expect(await page.evaluate(() => __calls.filter(call => call.method === 'createExpenseGroup').length)).toBe(1);
  await page.locator('#addExpenseGroup').click();
  await page.locator('#groupName').fill('Sample next group draft');
  await page.evaluate(() => __pendingSave.success({ ok: true }));
  await expect(page.locator('#saveQueueContainer')).toContainText('0 pending');
  await expect(page.locator('#groupName')).toHaveValue('Sample next group draft');
  expect(await page.evaluate(() => state.saveBusy)).toBe(false);
});

test('header actions remain visible and usable after scrolling', async ({ page }) => {
  await openApp(page);
  await navigate(page, 'transactions');
  await page.evaluate(() => window.scrollTo(0, document.documentElement.scrollHeight));
  await expect.poll(() => page.locator('.topbar').evaluate(header => Math.round(header.getBoundingClientRect().top))).toBe(0);
  const add = page.getByRole('button', { name: 'Add transaction', exact: true });
  const refresh = page.getByRole('button', { name: 'Refresh from Google Sheet', exact: true });
  await expect(add.locator('svg')).toBeVisible();
  await expect(refresh.locator('svg')).toBeVisible();
  for (const button of [add, refresh]) {
    const box = await button.boundingBox();
    expect(box.width).toBeGreaterThanOrEqual(44);
    expect(box.height).toBeGreaterThanOrEqual(44);
  }
  await refresh.click();
  await expect(refresh).toBeEnabled();
  await expect(refresh.locator('svg')).toBeVisible();
  await add.click();
  await expect(page.locator('#entryForm')).toBeVisible();
});

test('transaction form options hide optional new-entry fields and calculator respects Notes', async ({ page }) => {
  await openApp(page);
  await navigate(page, 'payments');
  await page.locator('[data-manage="form"]').click();
  for (const key of ['payments', 'groups', 'notes']) await page.locator('#formOption_' + key).uncheck();
  await page.locator('#saveTransactionFormOptions').click();
  await expect.poll(() => page.evaluate(() => __snapshot.transactionFormOptions?.notes)).toBe(false);
  await page.reload();
  await expect(page.locator('#connectionLabel')).toHaveText('Connected to Google Sheets');
  await page.evaluate(() => {
    state.data.savedAmounts = [{ type: 'expense', description: 'Sample meal', amounts: [12], paymentMethod: 'Card', paymentDetail: 'Sample card' }];
  });
  await page.locator('#newButton').click();
  for (const id of ['tripField', 'paymentMethodField', 'paymentDetailField', 'notesField']) await expect(page.locator('#' + id)).toBeHidden();
  for (const id of ['entryType', 'entryDate', 'entryDescriptionTrigger', 'entryCategory', 'entryAmount']) await expect(page.locator('#' + id)).toBeVisible();
  await page.locator('#entryDate').fill(date(15));
  await selectEntryDescription(page, 'Sample meal');
  await expect(page.locator('#entryPaymentMethod')).toHaveValue('');
  await page.locator('#entryAmount').fill('12');
  await page.locator('#openAmountCalculator').click();
  await expect(page.locator('#useCalculatedAmount')).toBeEnabled();
  await expect(page.locator('#useCalculatedAmountWithNotes')).toBeDisabled();
  await expect(page.locator('#calculatorNotesHelp')).toBeVisible();
  await page.locator('#useCalculatedAmount').click();
  await page.locator('#saveEntry').click();
  const payload = await page.evaluate(() => __calls.find(call => call.method === 'addTransaction').args);
  expect(payload).toMatchObject({ paymentMethod: '', paymentDetail: '', trip: '', notes: '' });
  // Editing exposes the original recorded details even when optional new-entry fields are hidden.
  await page.evaluate(() => openEntry({ ...state.data.transactions[0], trip: 'Sample project', notes: 'Sample preserved note' }));
  await expect(page.locator('#notesField')).toBeVisible();
  await expect(page.locator('#entryNotes')).toHaveValue('Sample preserved note');
  await expect(page.locator('#entryTrip')).toHaveValue('Sample project');
  await expect(page.locator('#entryPaymentDetail')).toHaveValue('Sample card');
  await page.locator('#entryAmount').fill('25');
  await page.locator('#saveEntry').click();
  const edit = await page.evaluate(() => __calls.find(call => call.method === 'updateTransaction').args);
  expect(edit).toMatchObject({ paymentMethod: 'Card', paymentDetail: 'Sample card', trip: 'Sample project', notes: 'Sample preserved note' });
});

test('pending form settings apply to the next new transaction and can be re-enabled', async ({ page }) => {
  await openApp(page);
  await navigate(page, 'payments');
  await page.locator('[data-manage="form"]').click();
  await page.evaluate(() => { __saveMode = 'pending'; });
  await page.locator('#formOption_notes').uncheck();
  await page.locator('#saveTransactionFormOptions').click();
  await page.locator('#newButton').click();
  await expect(page.locator('#notesField')).toBeHidden();
  await page.evaluate(() => __pendingSave.success({ ok: true }));
  await expect(page.locator('#entryForm')).toBeVisible();
  await page.locator('#cancelEntry').click();
  await page.reload();
  await expect(page.locator('#connectionLabel')).toHaveText('Connected to Google Sheets');
  await navigate(page, 'payments');
  await page.locator('[data-manage="form"]').click();
  await expect(page.locator('#formOption_notes')).not.toBeChecked();
  await page.locator('#formOption_notes').check();
  await page.locator('#saveTransactionFormOptions').click();
  await expect.poll(() => page.evaluate(() => __snapshot.transactionFormOptions.notes)).toBe(true);
  await page.locator('#newButton').click();
  await expect(page.locator('#notesField')).toBeVisible();
  await page.locator('#entryAmount').fill('10');
  await page.locator('#openAmountCalculator').click();
  await expect(page.locator('#useCalculatedAmountWithNotes')).toBeEnabled();
});

test('investments are available through Transactions without a separate navigation page', async ({ page }) => {
  await page.evaluate(() => {
    state.data.transactions[0] = { ...state.data.transactions[0], type: 'investment', description: 'Sample fund', category: 'Investments' };
    render();
  });
  await expect(page.locator('[data-view="investments"]')).toHaveCount(0);
  await navigate(page, 'transactions');
  await page.locator('[data-transaction-multi="type"]').click();
  await page.locator('#transactionMultiAll').uncheck();
  await page.locator('[data-multi-choice="investment"]').check();
  await page.locator('#applyTransactionMulti').click();
  await expect(page.locator('#filteredTransactionCount')).toHaveText('1');
  await expect(page.locator('#filteredTransactionTotal')).toHaveText('$12.00');
  await expect(page.locator('#content')).toContainText('Sample fund');
  const details = page.locator('[data-details-type="investment"]');
  if (await details.isVisible()) await details.click();
  await page.locator('[data-edit-type="investment"]').click();
  await expect(page.locator('#entryType')).toHaveValue('investment');
});

test('description picker retains full-word matches and requires applying a saved choice', async ({ page }) => {
  await page.evaluate(() => state.data.mappings.expense.push({ description: 'Bus', category: 'Home' }));
  await page.locator('#newButton').click();
  await page.locator('#entryDate').fill(date(15));
  await page.locator('#entryAmount').fill('81');
  await page.locator('#entryCategory').selectOption('Home');
  await page.locator('#saveEntry').click();
  await expect(page.locator('#entryDescriptionTrigger')).toHaveAttribute('aria-invalid', 'true');
  expect(await page.evaluate(() => __calls.some(call => call.method === 'addTransaction'))).toBe(false);
  await page.locator('#entryDescriptionTrigger').click();
  await page.locator('#choiceSearch').fill('bus');
  await expect(page.getByRole('radio', { name: 'Bus', exact: true })).toBeVisible();
  await page.locator('#choiceSearch').fill('No saved match');
  await expect(page.locator('#choiceEmpty')).toBeVisible();
  await expect(page.locator('#choiceApply')).toBeDisabled();
  await page.locator('#choiceSearch').fill('bus');
  await page.getByRole('radio', { name: 'Bus', exact: true }).check();
  await page.locator('#choiceCancel').click();
  await expect(page.locator('#entryDescription')).toHaveValue('');
  await expect(page.locator('#entryAmount')).toHaveValue('81');
  await expect(page.locator('#entryDescriptionTrigger')).toBeFocused();
  await page.locator('#entryDescriptionTrigger').click();
  await page.locator('#choiceSearch').fill('bus');
  await page.getByRole('radio', { name: 'Bus', exact: true }).check();
  await page.locator('#choiceApply').click();
  await expect(page.locator('#entryDescription')).toHaveValue('Bus');
  await expect(page.locator('#entryCategory')).toHaveValue('Home');
  await page.locator('#saveEntry').click();
  const call = await page.evaluate(() => __calls.find(call => call.method === 'addTransaction'));
  expect(call.args.description).toBe('Bus');
});

test('Overview shows five recent records and three per payment method without editing controls', async ({ page }) => {
  await page.evaluate(() => {
    const methods = ['Bank transfer', 'Card', 'UPI', 'Cash', 'Wallet', ''];
    state.data.config.paymentMethods = methods.filter(Boolean);
    state.data.paymentOptions.Wallet = ['Sample wallet'];
    state.data.transactions = Array.from({ length: 24 }, (_, i) => ({
      ...state.data.transactions[0], row: i + 2, fingerprint: 'overview-fictional-' + i,
      description: 'Sample activity ' + (i + 1), amount: i + 1,
      date: state.data.config.year + '-01-' + String(i + 1).padStart(2, '0'),
      paymentMethod: methods[i % methods.length],
      paymentDetail: methods[i % methods.length] === 'Card' ? 'Sample card' : '',
      trip: i % 2 ? 'Sample project' : '',
    }));
    state.data.transactions.push({ ...state.data.transactions[0], row: 99,
      description: 'Sample outside month', date: state.data.config.year + '-02-01' });
    state.month = 0; state.view = 'overview'; render();
    window.__snapshot = structuredClone(state.data);
  });
  await expect(page.getByRole('region', { name: 'Monthly checkpoints' })).toHaveCount(0);
  await expect(page.locator('.dashboard-hero > .overview-metrics .metric')).toHaveCount(3);
  const recent = page.locator('#recentActivity');
  await expect(recent.locator('.recent-summary li')).toHaveCount(5);
  const descriptions = await recent.locator('.recent-description').allTextContents();
  expect(descriptions.map(text => text.replace('Expense', '').trim())).toEqual([24, 23, 22, 21, 20].map(n => 'Sample activity ' + n));
  await expect(recent.locator('time')).toHaveCount(5);
  await expect(recent.locator('.recent-summary .amount')).toHaveCount(5);
  await expect(recent.locator('.recent-summary-meta > span')).toHaveCount(5);
  await expect(recent.locator('[data-details-row], table')).toHaveCount(0);
  await expect(page.locator('[data-recent-method]')).toHaveCount(6);
  for (const method of ['Bank transfer', 'Card', 'UPI', 'Cash', 'Wallet', '']) {
    const section = page.locator('[data-recent-method]').filter({ has: page.getByRole('heading', { name: method || 'Not recorded', exact: true }) });
    await expect(section.locator('.transaction-record')).toHaveCount(3);
    await expect(section.locator('th').filter({ hasText: /^Payment method$/ })).toHaveCount(0);
    await expect(section.locator('[id$="-method"]')).toHaveCount(0);
    await expect(section.locator('th').filter({ hasText: /^Payment account \/ app$/ })).toHaveCount(method === 'Cash' || !method ? 0 : 1);
    const methodIndex = ['Bank transfer', 'Card', 'UPI', 'Cash', 'Wallet', ''].indexOf(method);
    const expected = Array.from({ length: 24 }, (_, i) => i).filter(i => i % 6 === methodIndex).reverse().slice(0, 3).map(i => 'Sample activity ' + (i + 1));
    expect((await section.locator('.desc').allTextContents()).map(text => text.replace('Expense', '').trim())).toEqual(expected);
  }
  await expect(page.locator('#content [data-edit-row], #content [data-delete-row], #content [data-select-row], #selectPageTransactions, #editSelectedTransactions, #deleteSelectedTransactions')).toHaveCount(0);
  await expect(page.locator('#content')).not.toContainText('Sample outside month');
  const structure = await page.locator('#content').evaluate(content => {
    const ids = [...content.querySelectorAll('[id]')].map(node => node.id);
    return { unique: ids.length === new Set(ids).size,
      controlsResolve: [...content.querySelectorAll('[data-details-row]')].every(button =>
        button.getAttribute('aria-controls').split(' ').every(id => button.closest('tr').contains(document.getElementById(id)))) };
  });
  expect(structure).toEqual({ unique: true, controlsResolve: true });
  const flow = await page.locator('.flow-vault').boundingBox();
  const metrics = await page.locator('.dashboard-hero > .overview-metrics').boundingBox();
  const activity = await recent.boundingBox();
  if (page.viewportSize().width > 1150) {
    expect(Math.abs(flow.y - activity.y)).toBeLessThan(2);
    expect(flow.x + flow.width).toBeLessThan(metrics.x);
    expect(metrics.x + metrics.width).toBeLessThan(activity.x);
  } else if (page.viewportSize().width <= 760) {
    expect(metrics.y).toBeGreaterThanOrEqual(flow.y + flow.height);
    expect(activity.y).toBeGreaterThanOrEqual(metrics.y + metrics.height);
  }
  expect(await recent.evaluate(node => node.scrollWidth <= node.clientWidth)).toBe(true);
  await page.evaluate(() => window.scrollTo(0, 0));
  await page.screenshot({ path: test.info().outputPath('overview-activity.png'), fullPage: true, style: '#activityContainer { visibility: hidden; }' });
});


test('desktop sidebar collapses to named icons, persists, and leaves the mobile drawer usable', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 800 });
  const toggle = page.locator('#sidebarToggle');
  const initialMain = await page.locator('#mainWorkspace').boundingBox();
  await expect(toggle).toHaveAccessibleName('Collapse sidebar');
  await toggle.focus();
  await page.keyboard.press('Enter');
  await expect(toggle).toBeFocused();
  await expect(toggle).toHaveAttribute('aria-expanded', 'false');
  await expect(toggle).toHaveAccessibleName('Expand sidebar');
  expect((await page.locator('#mainWorkspace').boundingBox()).x).toBeLessThan(initialMain.x);
  await expect(page.locator('.nav-text').first()).toBeHidden();
  for (const [view, name] of [['overview', 'Overview'], ['transactions', 'Transactions'], ['dashboards', 'Dashboards'], ['review', 'Review'], ['payments', 'Manage']]) {
    const link = page.locator(`[data-view="${view}"]`);
    await expect(link).toHaveAccessibleName(name);
    await expect(link).toHaveAttribute('title', name);
    await expect(link).toBeVisible();
  }
  await expect(page.locator('#sheetLink')).toHaveAccessibleName('Open Google Sheet');
  await expect(page.locator('#sheetLink .sheet-icon')).toBeVisible();
  await expect(page.locator('#profileButton')).toBeVisible();
  await page.locator('[data-view="transactions"]').click();
  await expect(page.locator('[data-view="transactions"]')).toHaveAttribute('aria-current', 'page');
  await page.reload();
  await expect(toggle).toHaveAttribute('aria-expanded', 'false');
  await expect(page.locator('.app')).toHaveClass('app sidebar-collapsed');
  await page.screenshot({ path: test.info().outputPath('collapsed-sidebar.png'), style: '#activityContainer { visibility: hidden; }' });
  await page.setViewportSize({ width: 390, height: 700 });
  await expect(toggle).toBeHidden();
  await page.locator('#mobileMenuButton').click();
  await expect(page.locator('.nav-text').first()).toBeVisible();
  await page.locator('[data-view="payments"]').click();
  await expect(page.locator('#mobileMenuButton')).toHaveAttribute('aria-expanded', 'false');
  await page.setViewportSize({ width: 1000, height: 800 });
  await expect(toggle).toHaveAttribute('aria-expanded', 'false');
  expect((await page.locator('.sidebar').boundingBox()).width).toBe(80);
  await toggle.click();
  await expect(toggle).toHaveAttribute('aria-expanded', 'true');
  await expect(page.locator('.nav-text').first()).toBeVisible();
  await expect(page.locator('#sheetLink .sheet-icon')).toBeHidden();
  await page.reload();
  await expect(toggle).toHaveAttribute('aria-expanded', 'true');
});

async function selectReportYear(page, selectedYear) {
  await page.locator('#reportYearTrigger').click();
  await page.locator('#choiceSearch').fill(String(selectedYear));
  await page.getByRole('radio', { name: String(selectedYear), exact: true }).check();
  await page.locator('#choiceApply').click();
  await expect(page.locator('#reportYearTrigger')).toContainText(String(selectedYear));
  await expect(page.locator('#reportYearTrigger')).toBeEnabled();
}

test('year picker scopes journals and totals while lifetime group amounts remain shared', async ({ page }) => {
  await page.evaluate(() => {
    const next = state.data.config.year + 1;
    __snapshot.transactions.push({ ...__snapshot.transactions[0], row: 99, fingerprint: 'sample-next-year',
      date: next + '-01-04', description: 'Sample future expense', amount: 75, trip: 'Sample project' });
    __snapshot.lifetimeGroups = { 'Sample project': { count: 2, amount: 125 } };
    return refresh();
  });
  await navigate(page, 'transactions');
  await page.locator('#reportYearTrigger').click();
  await page.locator('#choiceCancel').click();
  await expect(page.locator('#reportYearTrigger')).toBeFocused();
  await selectReportYear(page, year + 1);
  await expect(page.locator('#content')).toContainText('Sample future expense');
  await expect(page.locator('#content')).not.toContainText('Sample purchase 1');
  expect(await page.evaluate(() => state.data.config.year)).toBe(year + 1);
  await navigate(page, 'dashboards');
  await expect(page.locator('#content')).toContainText('$125.00');
  await expect(page.locator('#content')).toContainText('all years');
  await selectReportYear(page, year);
  await navigate(page, 'transactions');
  await expect(page.locator('#content')).not.toContainText('Sample future expense');
  const bounds = await page.locator('#periodControls').boundingBox();
  expect(bounds.x + bounds.width).toBeLessThanOrEqual(page.viewportSize().width);
  await page.screenshot({ path: test.info().outputPath('multi-year.png'), style: '#activityContainer { visibility: hidden; }' });
});

test('queued month review remains assigned to its original year when the report year changes', async ({ page }) => {
  await page.evaluate(() => { __snapshot.profile = { reportingYears: [state.data.config.year, state.data.config.year + 1] }; return refresh(); });
  await navigate(page, 'review');
  await page.evaluate(() => { __saveMode = 'pending'; });
  await page.locator('.month-status').first().selectOption('Complete');
  await expect(page.locator('.month-status').first()).toHaveValue('Complete');
  await selectReportYear(page, year + 1);
  await expect(page.locator('.month-status').first()).toHaveValue('Not started');
  await page.evaluate(() => { __saveMode = 'success'; __pendingSave.success({ ok: true }); });
  await expect(page.locator('.month-status').first()).toHaveValue('Not started');
  await selectReportYear(page, year);
  await expect(page.locator('.month-status').first()).toHaveValue('Complete');
  const call = await page.evaluate(() => __calls.find(call => call.method === 'setMonthStatus'));
  expect(call.args.year).toBe(year);
});

test('transaction dates and automatic end dates can cross the selected report year', async ({ page }) => {
  await fillEntry(page, 'Sample future payment', 25);
  await page.locator('#entryDate').fill((year + 1) + '-01-04');
  await expect(page.locator('#entryDate')).toHaveAttribute('max', '9999-12-31');
  await page.locator('#saveEntry').click();
  const entry = await page.evaluate(() => __calls.find(call => call.method === 'addTransaction'));
  expect(entry.args.date).toBe((year + 1) + '-01-04');
  await navigate(page, 'payments');
  await page.locator('[data-manage="automatic"]').click();
  await page.locator('#addAutomaticEntry').click();
  await page.locator('#automaticDescriptionTrigger').click();
  await page.getByRole('radio', { name: 'Sample meal', exact: true }).check();
  await page.locator('#choiceApply').click();
  await page.locator('#automaticAmount').fill('19');
  await page.locator('#automaticFirstDate').fill(year + '-12-31');
  await page.locator('#automaticEndDate').fill(year + '-12-01');
  await page.locator('#automaticSave').click();
  expect(await page.evaluate(() => __calls.some(call => call.method === 'saveAutomaticEntry'))).toBe(false);
  await page.locator('#automaticEndDate').fill((year + 1) + '-02-28');
  await page.locator('#automaticSave').click();
  await expect(page.locator('dialog:modal')).toHaveCount(0);
  const schedule = await page.evaluate(() => __calls.find(call => call.method === 'saveAutomaticEntry'));
  expect(schedule.args).toMatchObject({ firstDate: year + '-12-31', endDate: (year + 1) + '-02-28' });
});


test('Profile saves reporting years and the year picker contains only those choices', async ({ page }) => {
  await page.evaluate(() => openProfile());
  const years = page.getByLabel('Reporting years', { exact: true });
  await expect(years).toHaveValue(String(year));
  await years.fill('bad year');
  await page.locator('#saveProfile').click();
  expect(await page.evaluate(() => __calls.some(call => call.method === 'saveWorkspaceSettings'))).toBe(false);
  await years.fill(`${year}, ${year + 1}`);
  await page.locator('#saveProfile').click();
  await expect(page.locator('#saveProfile')).toBeEnabled();
  const saved = await page.evaluate(() => __calls.find(call => call.method === 'saveWorkspaceSettings'));
  expect(saved.args.reportingYears).toEqual([year, year + 1]);
  await navigate(page, 'overview');
  await page.locator('#reportYearTrigger').click();
  expect(await page.locator('input[name="singleChoice"]').count()).toBe(2);
  await expect(page.getByRole('radio', { name: String(year + 5), exact: true })).toHaveCount(0);
  await page.locator('#choiceCancel').click();
  await selectReportYear(page, year + 1);
  await expect(page.locator('#content')).toContainText('No recent activity');
  await page.evaluate(() => openProfile());
  await expect(years).toHaveValue(`${year}, ${year + 1}`);
  await years.fill(String(year));
  await page.locator('#saveProfile').click();
  await expect(page.locator('#saveProfile')).toBeEnabled();
  await navigate(page, 'overview');
  await expect(page.locator('#reportYearTrigger')).toContainText(String(year));
  await page.locator('#reportYearTrigger').click();
  await expect(page.getByRole('radio')).toHaveCount(1);
  await page.locator('#choiceCancel').click();
  await expect(page.locator('#content')).toContainText('Sample purchase');
});

test('Gmail imports starts disabled and saves an explicit account mapping', async ({ page }) => {
  await navigate(page, 'payments');
  await page.locator('[data-manage="gmail"]').click();
  await expect(page.locator('#gmailEnabled')).not.toBeChecked();
  await expect(page.locator('#scanGmail')).toBeDisabled();
  await page.locator('#addGmailSource').click();
  await expect(page.getByRole('dialog', { name: 'Add alert source' })).toBeVisible();
  await page.locator('#gmailMethod').selectOption('Card');
  await page.locator('#gmailDetail').selectOption('Sample card');
  await page.locator('#gmailSender').fill('alerts@example.test');
  await page.locator('#gmailLast4').fill('4321');
  await page.getByRole('button', { name: 'Add source', exact: true }).click();
  await expect.poll(() => page.evaluate(() => __calls.filter(c => c.method === 'saveGmailImports').length)).toBe(1);
  const call = await page.evaluate(() => __calls.find(c => c.method === 'saveGmailImports'));
  expect(call.args).toMatchObject({ enabled: false, sources: [{ method: 'Card', detail: 'Sample card', sender: 'alerts@example.test', last4: '4321', channel: 'card' }] });
});

test('Gmail Review issues use the existing editor and preserve email identity on submission', async ({ page }) => {
  await page.evaluate(({ date }) => {
    state.data.gmailImports = { sources: [{ id: 'fictional-source', method: 'Card', detail: 'Sample card' }], issueCount: 1, issues: [
      { id: 'fictionalmail01', status: 'Issue', source: 'fictional-source', merchant: 'Unknown shop', date, amount: 12, currency: 'USD', issue: 'Choose a saved description and category.' }
    ] };
  }, { date: date(16) });
  await navigate(page, 'review');
  await expect(page.getByRole('region', { name: 'Gmail import issues' })).toBeVisible();
  await expect(page.locator('#reviewBadge')).toHaveText('1');
  await page.getByRole('button', { name: 'Edit & add' }).click();
  await expect(page.getByRole('dialog', { name: 'Correct Gmail import' })).toBeVisible();
  await expect(page.locator('#entryDate')).toHaveValue(date(16));
  await expect(page.locator('#entryAmount')).toHaveValue('12');
  await expect(page.locator('#entryNotes')).toHaveValue('Added automatically from Gmail.');
  await page.locator('#entryDescriptionTrigger').click();
  await page.getByRole('radio', { name: 'Sample meal', exact: true }).check();
  await page.locator('#choiceApply').click();
  await page.getByRole('button', { name: 'Add to journal & Review' }).click();
  await expect.poll(() => page.evaluate(() => __calls.filter(c => c.method === 'addTransaction').length)).toBe(1);
  const call = await page.evaluate(() => __calls.find(c => c.method === 'addTransaction'));
  expect(call.args).toMatchObject({ gmailMessageId: 'fictionalmail01', description: 'Sample meal', amount: '12', date: date(16) });
});

test('Gmail foreign-currency issues leave amount blank and uncertain writes cannot be re-added', async ({ page }) => {
  await page.evaluate(({ date }) => {
    state.data.gmailImports = { sources: [], issueCount: 2, issues: [
      { id: 'fictionalmail01', status: 'Issue', date, amount: 999, currency: 'EUR', issue: 'Different currency' },
      { id: 'fictionalmail02', status: 'Started', issue: 'Check journals; an import may have started.' }
    ] };
  }, { date: date(16) });
  await navigate(page, 'review');
  await expect(page.locator('[data-correct-gmail]')).toHaveCount(1);
  await page.getByRole('button', { name: 'Edit & add' }).click();
  await expect(page.locator('#entryAmount')).toHaveValue('');
  await page.locator('#cancelEntry').click();
  await page.locator('[data-dismiss-gmail="1"]').click();
  await expect.poll(() => page.evaluate(() => __calls.filter(c => c.method === 'dismissGmailIssue').length)).toBe(1);
  const call = await page.evaluate(() => __calls.find(c => c.method === 'dismissGmailIssue'));
  expect(call.args.messageId).toBe('fictionalmail02');
});

test('Removing the last Gmail source disables future scheduled imports', async ({ page }) => {
  await page.evaluate(({ date }) => {
    state.data.gmailImports = { enabled: true, version: 2, startDate: date, sources: [
      { id: 'fictional-source', method: 'Card', detail: 'Sample card', sender: 'alerts@example.test', last4: '4321', channel: 'card' }
    ] };
  }, { date: date(1) });
  await navigate(page, 'payments');
  await page.locator('[data-manage="gmail"]').click();
  await expect(page.locator('#gmailEnabled')).toBeChecked();
  await page.locator('[data-remove-gmail]').click();
  await expect.poll(() => page.evaluate(() => __calls.filter(c => c.method === 'saveGmailImports').length)).toBe(1);
  const call = await page.evaluate(() => __calls.find(c => c.method === 'saveGmailImports'));
  expect(call.args).toMatchObject({ enabled: false, sources: [], version: 2 });
});


test('Gmail denied scheduling permission preserves the source draft and offers explicit authorization', async ({ page }) => {
  await page.evaluate(() => { __gmailAuthorization = { required: true, url: 'https://script.google.com/oauth/fictional' }; });
  await navigate(page, 'payments');
  await page.locator('[data-manage="gmail"]').click();
  await expect(page.locator('#gmailAuthorize')).toBeVisible();
  await expect(page.locator('#gmailAuthorize')).toHaveAttribute('href', 'https://script.google.com/oauth/fictional');
  await page.locator('#gmailEnabled').check();
  await page.locator('#addGmailSource').click();
  await page.locator('#gmailSender').fill('alerts@example.test');
  await page.locator('#gmailLast4').fill('4321');
  await page.locator('#saveGmailSource').click();
  await expect(page.locator('#gmailSourceAuthorize')).toBeVisible();
  await expect(page.locator('#gmailSender')).toHaveValue('alerts@example.test');
  await expect(page.locator('#gmailLast4')).toHaveValue('4321');
  await expect(page.locator('#saveGmailSource')).toBeEnabled();
  expect(await page.evaluate(() => __calls.filter(c => c.method === 'saveGmailImports').length)).toBe(0);
  await page.evaluate(() => { __gmailAuthorization = { required: false, url: '' }; });
  await page.locator('#gmailSourceCheckPermissions').click();
  await expect(page.locator('#gmailSourcePermissionStatus')).toContainText('permissions are ready');
  await page.locator('#saveGmailSource').click();
  await expect.poll(() => page.evaluate(() => __calls.filter(c => c.method === 'saveGmailImports').length)).toBe(1);
});

test('Gmail authorization accepts only Google URLs and never opens a consent flow automatically', async ({ page }) => {
  await page.evaluate(() => { __gmailAuthorization = { required: true, url: 'javascript:alert(1)' }; });
  await navigate(page, 'payments');
  await page.locator('[data-manage="gmail"]').click();
  await expect(page.locator('#gmailPermissionStatus')).toContainText('authorizeGmailImports');
  await expect(page.locator('#gmailAuthorize')).toBeHidden();
  expect(await page.locator('#gmailAuthorize').getAttribute('href')).toBeNull();
  expect(page.context().pages().length).toBe(1);
});


test('Gmail source can use a payment method with no saved accounts and leaves account/app blank', async ({ page }) => {
  await navigate(page, 'payments');
  await page.locator('[data-manage="gmail"]').click();
  await page.locator('#addGmailSource').click();
  await page.locator('#gmailMethod').selectOption('UPI');
  await expect(page.locator('#gmailDetail')).not.toHaveAttribute('required', '');
  await expect(page.locator('#gmailDetail')).toHaveValue('');
  await page.locator('#gmailSender').fill('alerts@example.test');
  await page.locator('#gmailLast4').fill('4321');
  await page.locator('#gmailChannel').selectOption('upi');
  await page.locator('#saveGmailSource').click();
  await expect.poll(() => page.evaluate(() => __calls.filter(c => c.method === 'saveGmailImports').length)).toBe(1);
  const call = await page.evaluate(() => __calls.find(c => c.method === 'saveGmailImports'));
  expect(call.args.sources[0]).toMatchObject({ method: 'UPI', detail: '', channel: 'upi' });
  await expect(page.locator('[data-edit-gmail]')).toBeVisible();
  await expect(page.getByRole('heading', { name: 'UPI · ending 4321' })).toBeVisible();
});

test('Editing a Gmail source prefills fields, preserves its ID and can clear the account/app', async ({ page }) => {
  await page.evaluate(({ date }) => {
    state.data.gmailImports = { enabled: false, version: 2, startDate: date, sources: [
      { id: 'fictional-source', method: 'Card', detail: 'Sample card', sender: 'alerts@example.test', last4: '4321', channel: 'card' }
    ] };
  }, { date: date(1) });
  await navigate(page, 'payments'); await page.locator('[data-manage="gmail"]').click();
  await page.getByRole('button', { name: 'Edit source', exact: true }).click();
  await expect(page.getByRole('dialog', { name: 'Edit alert source' })).toBeVisible();
  await expect(page.locator('#gmailMethod')).toHaveValue('Card');
  await expect(page.locator('#gmailDetail')).toHaveValue('Sample card');
  await expect(page.locator('#gmailSender')).toHaveValue('alerts@example.test');
  await expect(page.locator('#gmailLast4')).toHaveValue('4321');
  await expect(page.locator('#gmailChannel')).toHaveValue('card');
  await page.locator('#gmailDetail').selectOption('');
  await page.locator('#gmailSender').fill('updated@example.test');
  await page.getByRole('button', { name: 'Save changes', exact: true }).click();
  await expect.poll(() => page.evaluate(() => __calls.filter(c => c.method === 'saveGmailImports').length)).toBe(1);
  const call = await page.evaluate(() => __calls.find(c => c.method === 'saveGmailImports'));
  expect(call.args.sources).toEqual([{ id: 'fictional-source', method: 'Card', detail: '', sender: 'updated@example.test', last4: '4321', channel: 'card' }]);
  await expect(page.getByText('updated@example.test · ending 4321 · card', { exact: true })).toBeVisible();
});

test('Cancelling a Gmail source edit retains the saved mapping and does not enqueue a save', async ({ page }) => {
  await page.evaluate(({ date }) => {
    state.data.gmailImports = { enabled: false, version: 2, startDate: date, sources: [
      { id: 'fictional-source', method: 'Card', detail: '', sender: 'alerts@example.test', last4: '4321', channel: 'card' }
    ] };
  }, { date: date(1) });
  await navigate(page, 'payments'); await page.locator('[data-manage="gmail"]').click();
  await page.locator('[data-edit-gmail]').click();
  await page.locator('#gmailSender').fill('changed@example.test');
  await page.locator('#cancelGmailSource').click();
  expect(await page.evaluate(() => __calls.filter(c => c.method === 'saveGmailImports').length)).toBe(0);
  await page.locator('[data-edit-gmail]').click();
  await expect(page.locator('#gmailSender')).toHaveValue('alerts@example.test');
});

test('Automation logs use a readable table with outcomes, reasons and safe email links', async ({ page }) => {
  await page.evaluate(() => {
    __automationLogs = { page: 0, total: 1, hasMore: false, enabled: true, lastScheduledAt: '2026-11-18T19:30:00Z', warning: '', runs: [{
      id: 'fictional-run', startedAt: '2026-11-18T19:30:00Z', finishedAt: '2026-11-18T19:31:00Z', trigger: 'Scheduled', status: 'Completed',
      checked: 3, added: 1, issues: 1, skipped: 1, failures: 0, pendingReview: 2, more: false, message: '',
      emails: [{ id: 'fictionalmail01', receivedAt: '2026-11-18T12:00:00Z', merchant: '<img src=x onerror=alert(1)>', status: 'Needs details', reason: 'Choose a saved description.' }]
    }] };
  });
  await navigate(page, 'logs');
  await expect(page.locator('#pageTitle')).toHaveText('Automation logs');
  await expect(page.locator('#breadcrumb')).toHaveText('Automation logs');
  await expect(page.locator('#periodControls')).toBeHidden();
  await expect(page.locator('[data-view="logs"]')).toHaveAttribute('aria-current', 'page');
  expect(await page.locator('[data-view="payments"]').evaluate(node => node.nextElementSibling.dataset.view)).toBe('logs');
  await expect(page.locator('[data-manage="logs"]')).toHaveCount(0);
  await expect(page.locator('#automationLogsStatus')).toHaveText('1 scan runs recorded.');
  const table = page.locator('.automation-log-table');
  await expect(table.getByRole('columnheader')).toHaveText(['Date', 'What happened', 'Reason / details']);
  await expect(table).toContainText('Gmail alerts pending Review at run end: 2');
  await expect(table).toContainText('Choose a saved description.');
  await expect(table).toContainText('<img src=x onerror=alert(1)>');
  await expect(table.locator('img')).toHaveCount(0);
  await expect(table.getByRole('link', { name: 'Open email' })).toHaveAttribute('href', /#all\/fictionalmail01$/);
  await expect(table.locator('button')).toHaveCount(0);
  await expect(table.getByRole('row')).toHaveCount(3);
  expect(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth)).toBe(true);
  expect(await page.evaluate(() => __calls.filter(call => call.method === 'scanGmailImports').length)).toBe(0);
  await page.locator('#refreshButton').click();
  await expect.poll(() => page.evaluate(() => __calls.filter(call => call.method === 'getAutomationLogs').length)).toBe(2);
  await navigate(page, 'payments');
  await expect(page.locator('[data-manage="logs"]')).toHaveCount(0);
});
test('Automation logs recover from read errors and label unfinished scans honestly', async ({ page }) => {
  await page.evaluate(() => { __logError = 'Sample read failure'; });
  await navigate(page, 'logs');
  await expect(page.locator('#automationLogsStatus')).toHaveText('Sample read failure');
  await page.evaluate(() => { __logError = ''; __automationLogs.runs = [{ id: 'fictional-run', startedAt: '2026-11-18T12:00:00Z', trigger: 'Manual', status: 'Started', pendingReview: null, emails: [] }]; __automationLogs.total = 1; });
  await page.locator('#reloadAutomationLogs').click();
  await expect(page.locator('.automation-log-table')).toContainText('Started — no completion recorded');
  await expect(page.locator('.automation-log-table')).toContainText('Some transactions could already be recorded');
  await expect(page.locator('.automation-log-table')).not.toContainText('undefined emails');
});

test('Manage saves optional credit card details, prefills editing and clears billing day for debit cards', async ({ page }) => {
  await navigate(page, 'payments'); await page.locator('[data-manage="payments"]').click();
  await page.locator('#addManagePaymentAccount').click();
  await page.locator('#paymentOptionType').selectOption('Card');
  await page.locator('#paymentOptionName').fill('Sample credit card');
  await expect(page.locator('#paymentAccountKind')).toHaveValue('card');
  await expect(page.locator('#paymentAccountBillingField')).toBeHidden();
  await page.locator('#paymentAccountCardType').selectOption('credit');
  await expect(page.locator('#paymentAccountBillingField')).toBeVisible();
  await page.locator('#paymentAccountLast4').fill('0012');
  await expect(page.locator('#paymentAccountLast4')).toHaveAttribute('type', 'text');
  await expect(page.locator('#paymentAccountLast4')).toHaveAttribute('inputmode', 'numeric');
  await page.locator('#paymentAccountBillingDay').fill('23');
  expect(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth)).toBe(true);
  await page.locator('#addPaymentOption').click();
  await page.getByRole('button', { name: 'Edit Sample credit card', exact: true }).click();
  await expect(page.locator('#manageAccountLast4')).toHaveValue('0012');
  await expect(page.locator('#manageAccountBillingDay')).toHaveValue('23');
  await expect(page.locator('#manageAccountCardType')).toHaveValue('credit');
  // A background snapshot must not replace the metadata version captured when this editor opened.
  await page.evaluate(() => { state.data.paymentAccountDetails.find(record => record.name === 'Sample credit card').last4 = '1111'; });
  await page.locator('#manageAccountCardType').selectOption('debit');
  await expect(page.locator('#manageAccountBillingField')).toBeHidden();
  await expect(page.locator('#manageAccountBillingDay')).toBeDisabled();
  await page.locator('#saveManageChoice').click();
  const call = await page.evaluate(() => __calls.find(call => call.method === 'manageChoice'));
  expect(call.args.accountDetails).toEqual({ kind: 'card', cardType: 'debit', last4: '0012', billingDay: '' });
  expect(call.args.previousAccountDetails.last4).toBe('0012');
});
test('Saved bank and card suffixes prefill Gmail setup and editing an existing source retains its configured suffix', async ({ page }) => {
  await page.evaluate(() => {
    state.data.paymentOptions['Bank transfer'] = ['Sample savings'];
    state.data.paymentAccountDetails = [{ method: 'Bank transfer', name: 'Sample savings', kind: 'bank', cardType: '', last4: '0001', billingDay: '' },
      { method: 'Card', name: 'Sample card', kind: 'card', cardType: 'credit', last4: '0012', billingDay: '23' }];
  });
  await navigate(page, 'payments'); await page.locator('[data-manage="gmail"]').click();
  await page.locator('#addGmailSource').click();
  await page.locator('#gmailMethod').selectOption('Card');
  await page.locator('#gmailDetail').selectOption('Sample card');
  await expect(page.locator('#gmailLast4')).toHaveValue('0012');
  await expect(page.locator('#gmailChannel')).toHaveValue('card');
  await page.locator('#gmailMethod').selectOption('Bank transfer');
  await page.locator('#gmailDetail').selectOption('Sample savings');
  await expect(page.locator('#gmailLast4')).toHaveValue('0001');
  await expect(page.locator('#gmailChannel')).toHaveValue('bank');
  await expect(page.locator('#gmailSender')).toHaveValue('');
  await page.locator('#gmailLast4').fill('9999');
  await page.locator('#gmailDetail').selectOption('');
  await expect(page.locator('#gmailLast4')).toHaveValue('9999');
  await page.locator('#cancelGmailSource').click();
  await page.evaluate(() => openGmailSource({ id: 'fictional-source', method: 'Bank transfer', detail: 'Sample savings', sender: 'alerts@example.test', last4: '4321', channel: 'upi' }));
  await expect(page.locator('#gmailLast4')).toHaveValue('4321');
  await expect(page.locator('#gmailChannel')).toHaveValue('upi');
  await page.locator('#cancelGmailSource').click();
  expect(await page.evaluate(() => __calls.some(call => call.method === 'saveGmailImports'))).toBe(false);
});
test('All account details stay optional and changing payment method clears the previous card draft', async ({ page }) => {
  await navigate(page, 'payments'); await page.locator('[data-manage="payments"]').click();
  await page.locator('#addManagePaymentAccount').click();
  await page.locator('#paymentOptionType').selectOption('Card');
  await page.locator('#paymentAccountCardType').selectOption('credit');
  await page.locator('#paymentAccountLast4').fill('0012');
  await page.locator('#paymentAccountBillingDay').fill('23');
  await page.locator('#paymentOptionType').selectOption('Bank transfer');
  await expect(page.locator('#paymentAccountKind')).toHaveValue('bank');
  await expect(page.locator('#paymentAccountLast4')).toHaveValue('');
  await expect(page.locator('#paymentAccountCardField')).toBeHidden();
  await expect(page.locator('#paymentAccountBillingField')).toBeHidden();
  await page.locator('#paymentOptionName').fill('Sample bank account');
  await page.locator('#addPaymentOption').click();
  const call = await page.evaluate(() => __calls.find(call => call.method === 'managePaymentOption'));
  expect(call.args.accountDetails).toEqual({ kind: 'bank', cardType: '', last4: '', billingDay: '' });
});

test('Failed Gmail scans warn about partial results and continue without transaction receipt claims', async ({ page }) => {
  await page.evaluate(({ start }) => {
    __snapshot.gmailImports = { enabled: true, version: 1, startDate: start, sources: [], issues: [], issueCount: 0 };
    state.data.gmailImports = structuredClone(__snapshot.gmailImports);
    __saveMode = 'error';
  }, { start: date(1) });
  await navigate(page, 'payments'); await page.locator('[data-manage="gmail"]').click();
  await page.locator('#scanGmail').click();
  await page.locator('[data-save-review]').click();
  await expect(page.locator('#saveReviewTitle')).toHaveText('Check this scan');
  await expect(page.locator('dialog')).toContainText('Some alerts may already have been processed');
  await expect(page.locator('dialog')).toContainText('Automation logs and Review');
  await expect(page.locator('dialog')).not.toContainText('This change was not written');
  expect(await page.evaluate(() => __calls.filter(call => call.method === 'getSubmissionStatus').length)).toBe(0);
  await expect(page.locator('#retryUnconfirmedSave')).toHaveText('Continue scan');
  await page.evaluate(() => { __saveMode = 'success'; });
  await page.locator('#retryUnconfirmedSave').click();
  await expect(page.locator('dialog:modal')).toHaveCount(0);
  await expect.poll(() => page.evaluate(() => __calls.filter(call => call.method === 'scanGmailImports').length)).toBe(2);
  const scans = await page.evaluate(() => __calls.filter(call => call.method === 'scanGmailImports'));
  expect(scans[0].args).toEqual(scans[1].args);
});

test('Manual Gmail date scan validates dates and submits an inclusive range', async ({ page }) => {
  await page.evaluate(({ start }) => {
    __snapshot.gmailImports = { enabled: true, version: 1, startDate: start, sources: [], issues: [], issueCount: 0 };
    state.data.gmailImports = structuredClone(__snapshot.gmailImports);
  }, { start: date(1) });
  await navigate(page, 'payments'); await page.locator('[data-manage="gmail"]').click();
  await page.locator('#scanGmailDates').click();
  await expect(page.getByRole('dialog', { name: 'Scan Gmail dates' })).toBeVisible();
  await page.locator('#gmailScanFrom').fill(date(15));
  await page.locator('#gmailScanTo').fill(date(14));
  await page.getByRole('button', { name: 'Scan selected dates' }).click();
  expect(await page.evaluate(() => __calls.filter(c => c.method === 'scanGmailImports').length)).toBe(0);
  await page.locator('#gmailScanTo').fill(date(21));
  await page.getByRole('button', { name: 'Scan selected dates' }).click();
  await expect.poll(() => page.evaluate(() => __calls.filter(c => c.method === 'scanGmailImports').length)).toBe(1);
  const call = await page.evaluate(() => __calls.find(c => c.method === 'scanGmailImports'));
  expect(call.args).toMatchObject({ startDate: date(15), endDate: date(21) });
  await expect(page.locator('dialog:modal')).toHaveCount(0);
});
test('Review retries failed Gmail alerts but never offers retry for uncertain writes', async ({ page }) => {
  await page.evaluate(() => {
    __snapshot.gmailImports = { enabled: true, sources: [], issueCount: 2, issues: [
      { id: 'fictionalmail01', status: 'Issue', issue: 'The email body could not be decoded.' },
      { id: 'fictionalmail02', status: 'Started', issue: 'An import may have started.' }
    ] };
    state.data.gmailImports = structuredClone(__snapshot.gmailImports);
  });
  await navigate(page, 'review');
  await expect(page.getByRole('button', { name: 'Retry email', exact: true })).toHaveCount(1);
  await page.getByRole('button', { name: 'Retry email', exact: true }).click();
  await expect.poll(() => page.evaluate(() => __calls.filter(c => c.method === 'scanGmailImports').length)).toBe(1);
  const call = await page.evaluate(() => __calls.find(c => c.method === 'scanGmailImports'));
  expect(call.args.messageId).toBe('fictionalmail01');
  expect(call.args.startDate).toBeUndefined();
});
test('Date-range scan continuation retains its range and cancellation makes no request', async ({ page }) => {
  await page.evaluate(({ start, end }) => {
    state.data.gmailImports = { enabled: true, sources: [], issueCount: 0, issues: [], manualScan: { startDate: start, endDate: end, more: true } };
  }, { start: date(2), end: date(20) });
  await navigate(page, 'payments'); await page.locator('[data-manage="gmail"]').click();
  await expect(page.locator('#content')).toContainText('Date-range scan has more results');
  await page.locator('#scanGmailDates').click();
  await expect(page.locator('#gmailScanFrom')).toHaveValue(date(2));
  await expect(page.locator('#gmailScanTo')).toHaveValue(date(20));
  await page.locator('#cancelGmailDateScan').click();
  await expect(page.locator('dialog:modal')).toHaveCount(0);
  expect(await page.evaluate(() => __calls.filter(c => c.method === 'scanGmailImports').length)).toBe(0);
});

test('Interest alert setup uses an income picker without requiring bank digits', async ({ page }) => {
  await navigate(page, 'payments'); await page.locator('[data-manage="gmail"]').click();
  await page.locator('#addGmailSource').click();
  await page.locator('#gmailMethod').selectOption('Bank transfer');
  await page.locator('#gmailSender').fill('receipts@example.test');
  await page.locator('#gmailChannel').selectOption('interest');
  await expect(page.locator('#gmailLast4')).toBeHidden();
  await expect(page.locator('#gmailLast4')).toBeDisabled();
  await page.locator('#saveGmailSource').click();
  await expect(page.locator('#gmailSourceError')).toContainText('Choose a saved income description');
  await expect(page.locator('#gmailIncomeDescriptionTrigger')).toBeFocused();
  await page.locator('#gmailIncomeDescriptionTrigger').click();
  await page.getByRole('radio', { name: 'Sample salary', exact: true }).check();
  await page.locator('#choiceApply').click();
  await expect(page.locator('#gmailSourceForm')).toBeVisible();
  await page.locator('#saveGmailSource').click();
  await expect.poll(() => page.evaluate(() => __calls.filter(c => c.method === 'saveGmailImports').length)).toBe(1);
  const call = await page.evaluate(() => __calls.find(c => c.method === 'saveGmailImports'));
  expect(call.args.sources[0]).toMatchObject({ channel: 'interest', last4: '', description: 'Sample salary', sender: 'receipts@example.test' });
});
test('Editing an interest source preserves its description and alert type when the account changes', async ({ page }) => {
  await page.evaluate(() => {
    state.data.paymentOptions['Bank transfer'] = ['Sample bank'];
    state.data.gmailImports = { sources: [{ id: 'sample-interest-source', method: 'Bank transfer', detail: '', sender: 'receipts@example.test',
      last4: '', channel: 'interest', description: 'Sample salary' }], enabled: false, version: 1 };
  });
  await navigate(page, 'payments'); await page.locator('[data-manage="gmail"]').click();
  await page.locator('[data-edit-gmail="0"]').click();
  await expect(page.locator('#gmailIncomeDescriptionTrigger')).toContainText('Sample salary');
  await expect(page.locator('#gmailLast4')).toBeHidden();
  await page.locator('#gmailDetail').selectOption('Sample bank');
  await expect(page.locator('#gmailChannel')).toHaveValue('interest');
  await page.locator('#gmailIncomeDescriptionTrigger').click(); await page.locator('#choiceCancel').click();
  await expect(page.locator('#gmailIncomeDescription')).toHaveValue('Sample salary');
  await page.locator('#gmailChannel').selectOption('bank');
  await expect(page.locator('#gmailLast4')).toBeVisible(); await expect(page.locator('#gmailLast4')).toBeEnabled();
  await expect(page.locator('#gmailIncomeField')).toBeHidden();
});

test('Bank payee rules use a searchable debit description and preserve the form when cancelled', async ({ page }) => {
  await navigate(page, 'payments'); await page.locator('[data-manage="gmail"]').click();
  await page.locator('#addGmailSource').click();
  await page.locator('#gmailMethod').selectOption('Bank transfer');
  await page.locator('#gmailSender').fill('alerts@example.test');
  await page.locator('#gmailLast4').fill('4321');
  await page.locator('#gmailChannel').selectOption('bank');
  await expect(page.locator('#gmailBankDescriptionField')).toBeHidden();
  await page.locator('#gmailBankPayee').fill('Example Settlement');
  await page.locator('#saveGmailSource').click();
  await expect(page.locator('#gmailBankDescriptionTrigger')).toBeFocused();
  await expect(page.locator('#gmailSourceError')).toContainText('Choose a saved expense or investment description');
  await page.locator('#gmailBankDescriptionTrigger').click();
  await expect(page.getByRole('radio', { name: 'Sample salary', exact: true })).toHaveCount(0);
  await page.getByRole('radio', { name: 'Sample fund', exact: true }).check();
  await page.locator('#choiceCancel').click();
  await expect(page.locator('#gmailBankDescription')).toHaveValue('');
  await expect(page.locator('#gmailBankPayee')).toHaveValue('Example Settlement');
  await page.locator('#gmailBankDescriptionTrigger').click();
  await page.getByRole('radio', { name: 'Sample fund', exact: true }).check();
  await page.locator('#choiceApply').click();
  await page.locator('#saveGmailSource').click();
  await expect.poll(() => page.evaluate(() => __calls.filter(c => c.method === 'saveGmailImports').length)).toBe(1);
  const call = await page.evaluate(() => __calls.find(c => c.method === 'saveGmailImports'));
  expect(call.args.sources[0]).toMatchObject({ channel: 'bank', last4: '4321', payee: 'Example Settlement', description: 'Sample fund' });
});
test('Editing a bank rule prefills its mapping and clearing the payee removes the override', async ({ page }) => {
  await page.evaluate(() => {
    state.data.gmailImports = { sources: [{ id: 'sample-bank-rule', method: 'Bank transfer', detail: '', sender: 'alerts@example.test',
      last4: '4321', channel: 'bank', payee: 'Example Settlement', description: 'Sample fund' }], enabled: false, version: 1 };
  });
  await navigate(page, 'payments'); await page.locator('[data-manage="gmail"]').click();
  await page.locator('[data-edit-gmail="0"]').click();
  await expect(page.locator('#gmailBankDescriptionTrigger')).toContainText('Sample fund');
  await expect(page.locator('#gmailBankPayee')).toHaveValue('Example Settlement');
  await page.locator('#gmailChannel').selectOption('interest');
  await expect(page.locator('#gmailBankPayee')).toBeDisabled();
  await expect(page.locator('#gmailBankRuleField')).toBeHidden();
  await page.locator('#gmailChannel').selectOption('bank');
  await page.locator('#gmailBankPayee').fill('');
  await expect(page.locator('#gmailBankDescriptionField')).toBeHidden();
  await page.locator('#saveGmailSource').click();
  await expect.poll(() => page.evaluate(() => __calls.filter(c => c.method === 'saveGmailImports').length)).toBe(1);
  const call = await page.evaluate(() => __calls.find(c => c.method === 'saveGmailImports'));
  expect(call.args.sources[0].id).toBe('sample-bank-rule');
  expect(call.args.sources[0].payee).toBeUndefined(); expect(call.args.sources[0].description).toBeUndefined();
});

test('A mandate-only source requires a saved description and submits its full normalized ID', async ({ page }) => {
  await navigate(page, 'payments'); await page.locator('[data-manage="gmail"]').click();
  await page.locator('#addGmailSource').click();
  await page.locator('#gmailMethod').selectOption('Bank transfer');
  await page.locator('#gmailSender').fill('alerts@example.test');
  await page.locator('#gmailLast4').fill('4321');
  await page.locator('#gmailChannel').selectOption('bank');
  await expect(page.locator('#gmailBankMandate')).toBeVisible();
  await expect(page.locator('#gmailBankDescriptionField')).toBeHidden();
  await page.locator('#gmailBankMandate').fill('abc');
  await page.locator('#saveGmailSource').click();
  await expect(page.locator('#gmailBankMandate')).toBeFocused();
  await expect(page.locator('#gmailBankMandate')).toHaveAttribute('aria-invalid', 'true');
  await expect(page.locator('#gmailSourceError')).toContainText('Enter the complete mandate ID');
  expect(await page.evaluate(() => __calls.some(c => c.method === 'saveGmailImports'))).toBe(false);
  await page.locator('#gmailBankMandate').fill('example-mandate-0001');
  await expect(page.locator('#gmailBankMandate')).toHaveAttribute('aria-invalid', 'false');
  await page.locator('#saveGmailSource').click();
  await expect(page.locator('#gmailBankDescriptionTrigger')).toBeFocused();
  await page.locator('#gmailBankDescriptionTrigger').click();
  await page.getByRole('radio', { name: 'Sample fund', exact: true }).check();
  await page.locator('#choiceCancel').click();
  await expect(page.locator('#gmailBankMandate')).toHaveValue('example-mandate-0001');
  await page.locator('#gmailBankDescriptionTrigger').click();
  await page.getByRole('radio', { name: 'Sample fund', exact: true }).check();
  await page.locator('#choiceApply').click();
  await page.locator('#saveGmailSource').click();
  await expect.poll(() => page.evaluate(() => __calls.filter(c => c.method === 'saveGmailImports').length)).toBe(1);
  const call = await page.evaluate(() => __calls.find(c => c.method === 'saveGmailImports'));
  expect(call.args.sources[0]).toMatchObject({ channel: 'bank', mandate: 'EXAMPLE-MANDATE-0001', description: 'Sample fund' });
  expect(call.args.sources[0].payee).toBeUndefined();
});
test('Editing a mandate preserves its form across alert types and clearing it removes the override', async ({ page }) => {
  await page.evaluate(() => {
    state.data.gmailImports = { sources: [{ id: 'sample-mandate-rule', method: 'Bank transfer', detail: '', sender: 'alerts@example.test',
      last4: '4321', channel: 'bank', mandate: 'EXAMPLEMANDATE0001', description: 'Sample fund' }], enabled: false, version: 1 };
  });
  await navigate(page, 'payments'); await page.locator('[data-manage="gmail"]').click();
  await expect(page.locator('#content')).toContainText('mandate ending TE0001');
  await page.locator('[data-edit-gmail="0"]').click();
  await expect(page.locator('#gmailBankMandate')).toHaveValue('EXAMPLEMANDATE0001');
  await expect(page.locator('#gmailBankDescriptionTrigger')).toContainText('Sample fund');
  await page.locator('#gmailChannel').selectOption('upi');
  await expect(page.locator('#gmailBankMandate')).toBeHidden();
  await expect(page.locator('#gmailBankMandate')).toBeDisabled();
  await page.locator('#gmailChannel').selectOption('bank');
  await expect(page.locator('#gmailBankMandate')).toHaveValue('EXAMPLEMANDATE0001');
  await page.locator('#gmailBankMandate').fill('');
  await expect(page.locator('#gmailBankDescriptionField')).toBeHidden();
  await page.locator('#saveGmailSource').click();
  await expect.poll(() => page.evaluate(() => __calls.filter(c => c.method === 'saveGmailImports').length)).toBe(1);
  const call = await page.evaluate(() => __calls.find(c => c.method === 'saveGmailImports'));
  expect(call.args.sources[0].mandate).toBeUndefined(); expect(call.args.sources[0].description).toBeUndefined();
});

for (const issue of ['Automatic entry awaiting review', 'Gmail import awaiting review']) {
  test(`Review deletion opens confirmation for ${issue} without a duplicate flag`, async ({ page }) => {
    await page.evaluate(({ issue }) => {
      const entry = __snapshot.transactions[5];
      entry.issues = [issue]; entry.duplicateGroup = ''; entry.decision = 'Pending';
      entry.description = 'Sample scheduled fuel'; entry.amount = 110;
      entry.reviewNote = issue.startsWith('Gmail') ? 'Gmail import: fictional-message' : 'Automatic entry: Sample scheduled fuel';
      state.data.transactions = structuredClone(__snapshot.transactions);
    }, { issue });
    await navigate(page, 'review');
    const remove = page.getByRole('button', { name: 'Delete transaction', exact: true });
    await remove.click();
    await expect(page.getByRole('dialog', { name: 'Delete this transaction?' })).toBeVisible();
    await expect(page.locator('#cancelDelete')).toBeFocused();
    await expect(page.locator('dialog:modal')).toContainText('Sample scheduled fuel');
    await expect(page.locator('dialog:modal')).toContainText('row 7');
    expect(await page.evaluate(() => __calls.some(call => call.method === 'deleteTransaction'))).toBe(false);
    await page.locator('#cancelDelete').click();
    await expect(remove).toBeFocused();
    await remove.press('Enter');
    await page.locator('#confirmDelete').click();
    await expect.poll(() => page.evaluate(() => __calls.filter(call => call.method === 'deleteTransaction').length)).toBe(1);
    const call = await page.evaluate(() => __calls.find(call => call.method === 'deleteTransaction'));
    expect(call.args).toMatchObject({ type: 'expense', row: 7, fingerprint: 'fictional-5', confirmed: true });
    await expect(page.locator('dialog:modal')).toHaveCount(0);
  });
}
