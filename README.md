# Kashlo

**Your money. Your flow.**

Track your expenses, income, and investment contributions in a private app backed by your own Google Sheet. Use expense groups for a trip, wedding, home project, or another shared purpose.

## Start here

You need a Google account and a computer browser for setup. After setup, you can use Kashlo on your phone or computer.

1. Copy the [Kashlo — Personal Finances workbook](https://docs.google.com/spreadsheets/d/1DUx9pc11orQe0zhirA-l80z3VWRYEyGoILiw7znh77s/edit) into **your own Google Drive**.
2. Open **Extensions → Apps Script** in your copy. The app code is already included.
3. Deploy it as a private web app: **Execute as Me → Only myself**.
4. Open the app, paste **your copied sheet’s URL**, and complete the welcome screen.
5. Bookmark your app and add your first transaction.

**[Follow the step-by-step setup guide →](SETUP.md)**

No programming, code copying, or software installation is needed for first-time setup. The guide explains deployment, Google’s authorization screen, and which URL goes where. Each person sets up their own workbook and private app. Share this repository and the empty template with friends.

## What you can do

| Page                   | Use it to                                                                                                |
| ---------------------- | -------------------------------------------------------------------------------------------------------- |
| **Overview**           | See totals, the latest five transactions, and the latest three per payment method.                               |
| **Transactions**       | Find expenses, income, and investments using search, dates, category, payment method, and expense group. |
| **Dashboards**         | Explore expense groups, spending insights, and cash flow.                                                |
| **Review**             | Check possible duplicates and mark each month complete.                                                  |
| **Manage**             | Manage descriptions, categories, payment choices, and saved expense groups.                         |
| **Profile & settings** | Update your name, workspace label, and display preferences.                                              |

Add, edit, and delete transactions from the app. Review shows matching duplicates in groups and explains missing or invalid details separately. The Amount calculator can add up costs and fill the calculated amount. Select several entries and use **Edit selected** to update chosen fields together, with a preview before saving. Payment tracking is optional for expenses and investments; income has no payment fields. Kashlo asks only for account, card, or app names, never card numbers or CVVs.

Choose a saved description when adding a transaction; search and apply the selection. New descriptions must first be added in **Manage → Descriptions**. Kashlo keeps the saved spelling, so typing a different capitalization cannot create a separate transaction label.

In **Manage → Descriptions**, add or edit a description to save its common amounts and optional payment method and account/app. Payment defaults fill when you choose that description for a new expense or investment. One saved amount fills automatically for new transactions. Multiple amounts appear as suggestions when you focus Amount, and you can still enter any positive amount. Edit the description to change or clear its defaults.

In **Manage → Automatic entries**, create a schedule with its first due date, repeat interval, journal, amount, category, payment details, and notes. Choose weekly, every two or four weeks, monthly, every two months, quarterly, yearly, or a custom interval in weeks or months. Kashlo records due entries when opened or refreshed and catches up on missed due dates across years. An optional end date stops future occurrences. Four weeks means 28 days, rather than a calendar month. Dates past a month's end use its last day. Generated transactions appear in **Review → Automatic entries** for acceptance, editing, or deletion. Pause, resume, edit, or remove schedules in Manage. Removing a schedule keeps its recorded transactions, and deleting a generated transaction does not recreate it for that scheduled date.

Group totals span all years; their transaction details follow the selected year. Expense groups have their own status in **Review → Expense group review**. New groups start as Not started, their first saved payment makes them In progress, and you mark Completed when settled. Completed groups remain in reports and are hidden from new transaction choices until reopened.

Transaction changes, Review decisions and statuses, saved choices, and automatic schedules save through one background queue. Submit a change and keep working while writes run one by one. **Background saves** shows progress and keeps unconfirmed changes for review; its details can be collapsed. Keep the app tab open until saves finish; queued details are kept only in that tab.

In **Manage → Transaction form**, choose whether new transactions show payment details, expense groups, and notes. Required fields always stay visible. Hidden payment details do not use saved defaults, and hiding Notes disables adding calculator workings to notes. Editing existing transactions keeps all fields visible.

On a phone, open the menu beside the logo to change pages. Tap **Details** on a transaction card for more information and available actions. Pull down from the top to refresh sheet data.

**[Read the everyday-use guide →](SETUP.md#use-kashlo)** — includes custom-calendar checkmarks, payment choices, expense groups, bulk duplicate review, and month completeness.

Optional bank/card details are available in **Manage → Payment methods**: last four digits, card type, and a credit card bill generation day. Saved details can prefill Gmail alert setup. Names alone still work.

## Optional Gmail imports

Choose your alert sources in **Manage → Gmail imports** to scan your own Gmail around 1 AM. Recognized card/UPI debits, completed bank-mandate debits, and supported bond-interest receipts are added with an automatic note and sent to Review. Bank payee or exact mandate (UMRN) rules can use a chosen Expense or Investment description, distinguishing investments that share a clearing company. Interest sources use a chosen Income description and record the net credit after TDS. Unknown formats or descriptions stay out of totals until corrected. Use **Scan date range** for an inclusive received-date range, or **Retry email** in Review to re-read a failed alert. A uniquely matching automatic schedule and Gmail alert share one transaction, identified in Review. Already imported alerts remain protected against repeat imports. Gmail access is read-only and requires authorization. [Setup and supported formats →](SETUP.md#optional-gmail-transaction-imports)

Open **Automation logs (below Manage)** to check scheduled and manual scans, counts, failures and source-email links. Logs are read-only and retain the last 60 days; Review is where you correct or accept entries.

## Before you start

- **One workbook and private app across years.** Set **Reporting years** in **Profile & settings**, then use the year selector to view those years. Descriptions, defaults, payment choices, groups, and automatic schedules stay available.
- **Your data stays in your own workbook.** Keep the workbook private and the app set to **Only myself**.
- **Updates are manual.** Existing copies do not update when GitHub changes. Follow [Update your app](SETUP.md#update-your-app).
- **Journals grow automatically** when you add transactions through Kashlo. The prepared template is required; an empty Google Sheet alone will not work.
- **Surplus is recorded income minus expenses and investment contributions.** It is not your bank balance. Investment totals are contributions, not portfolio value or returns.

## Updating an older workbook

After updating the app, its first refresh upgrades the existing workbook in place. A populated workbook gets a private backup first. Year-prefixed journal/report tabs become shared tabs, and one **Month Review** table preserves review decisions by year and month. No yearly journals or duplicate transaction copies are created.

## For developers

See [DEVELOPMENT.md](DEVELOPMENT.md) for workbook layout, formula maintenance, configuration, deployment tools, and validation details.

Run the regression checks with Node.js:

```sh
node --test tests/config.test.cjs
```

## License

Kashlo is available under the [MIT License](LICENSE).
