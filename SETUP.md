# Set up and use Kashlo

Use a computer browser for the first setup. You only need a Google account; you do not need to install software or know how to program. After setup, open your app on your phone or computer.

[Set up](#set-up-your-private-app) · [Daily use](#use-kashlo) · [Update](#update-your-app) · [Another year](#start-another-year) · [Help](#if-something-goes-wrong)

## Set up your private app

### 1. Make your own copy of the sheet

1. Sign in to the Google account you want to use for Kashlo.
2. Open the [Kashlo — Personal Finances workbook](https://docs.google.com/spreadsheets/d/1DUx9pc11orQe0zhirA-l80z3VWRYEyGoILiw7znh77s/edit).
3. Choose **File → Make a copy**. Give it a name and save it to your Google Drive.
4. Keep **your copy** open. Do the remaining steps in your copy, not the shared template.

The template includes the sheets and formulas Kashlo needs, with no personal transactions. If Google asks you to request access, contact the template owner.

### 2. Open the attached app project

In **your copied sheet**, choose **Extensions → Apps Script**. This opens the project attached to your copy. **The app code and settings files are already included. You do not need to copy files from GitHub or edit code.** You do not need a second project.

### 3. Publish your private app

1. Click **Deploy → New deployment**.
2. Click the gear beside **Select type** and choose **Web app**.
3. Enter a description, such as `My Kashlo app`.
4. Set **Execute as → Me**.
5. Set **Who has access → Only myself**.
6. Click **Deploy**.

Keep **Only myself** selected. Your friend should create their own private app rather than use yours.

### 4. Authorize and open the app

1. Click **Authorize access** and choose the same Google account used for your sheet copy.
2. If Google shows **Google hasn’t verified this app**, open **Advanced → Go to [your project name] (unsafe)** for the Kashlo copy you just created. This is a normal warning for personal Google Apps Script projects that have not gone through Google’s verification process. Continue only for your own Kashlo copy. Review the requested permissions and grant all permissions Kashlo requests, then click **Allow**. This authorization is required to complete setup and let Kashlo read and update your workbook. [Learn about Google’s verification warning](https://developers.google.com/apps-script/guides/client-verification).
3. If Google says the app is blocked or offers no way to continue, see [Help](#if-something-goes-wrong).
4. After deployment, copy the **Web app URL** ending in `/exec`. Open it in a new tab and bookmark it. This is the app you will use every day.

### 5. Connect your sheet on the welcome screen

1. Return to **your copied Google Sheet**. Copy the full URL from the browser address bar.
2. Return to the Kashlo app’s **Welcome to Kashlo** screen.
3. Paste the copied sheet URL into **Google Sheet URL or ID**.
4. Fill in your preferences:

| Setting            | What to enter                                                                                           |
| ------------------ | ------------------------------------------------------------------------------------------------------- |
| **Your name**      | Your name, as you want it shown in the app.                                                             |
| **Workspace name** | A label for your finances, such as `My finances`.                                                       |
| **Currency code**  | Your currency code, such as `INR`, `USD`, or `EUR`.                                                     |
| **Locale**         | How dates and numbers are displayed. For example, `en-IN` for Indian English or `en-US` for US English. |
| **Time zone**      | The time zone for your records, such as `Asia/Kolkata`.                                                 |
| **Reporting years** | Years to show in reports, separated by commas. Add another year here when needed. |

Your Google account is detected automatically. You cannot change it in the profile.

Choose **Validate & connect workbook**. Kashlo prepares shared journal tabs that work across years. The app opens the current year, based on your workbook time zone, when it is in Reporting years; otherwise it opens your latest listed year. When the empty dashboard appears, your connection is ready.

**Keep these two URLs separate:**

| URL                                                                  | What it is for                                                     |
| -------------------------------------------------------------------- | ------------------------------------------------------------------ |
| **Your Google Sheet URL** — contains `docs.google.com/spreadsheets/` | Paste this into the welcome screen. This sheet holds your records. |
| **Your web app URL** — ends in `/exec`                               | Bookmark and open this to use Kashlo.                              |

### 6. Add your first transaction

1. Click **Add transaction**.
2. Choose **expense**, **income**, or **investment**.
3. Choose the transaction’s date. It starts blank so you can enter the correct day.
4. Click **Choose a description**, search your saved descriptions, select one, then click **Apply selection**. Full-word searches still show matching choices. To use a new description, add it first in **Manage → Descriptions**. Kashlo uses the saved spelling and fills its journal and category for new entries. Then enter an amount greater than zero and check the category. Editing an existing entry keeps journal changes manual.
   To add several costs together, choose **Calculator** below Amount. Enter a calculation such as `1 + 3 + 5`, tap **=**, then choose **Use amount only**, or **Use amount + calculation in notes** to also append the calculation and result to Notes. Existing notes are kept. You can also use subtraction, multiplication, division, and brackets. Results round to two decimal places and must be greater than zero. **Close** keeps the original amount. When editing a transaction, the calculator starts with the current Amount value.
5. For an expense, optionally choose an **expense group**. For an expense or investment, optionally record how you paid.
6. Click **Save to Google Sheet**. The form closes and **Background saves** shows its progress. You can click **Add transaction** straight away to enter another one. Confirmed entries appear under their recorded month.

Keep this tab open until all saves are confirmed. Pending and unconfirmed details are kept only in the current tab; closing the browser or a phone terminating it can lose them. If a save needs attention, choose **Review save**. A rejected entry can be corrected and retried with its details restored. If the result is uncertain, check the sheet before entering it again; retry protection prevents an uncertain write from being automatically repeated. **Dismiss notice** only hides the notice and never deletes or cancels a sheet entry. Edits, confirmed deletions, Manage changes, automatic schedules, and Review decisions and statuses use the same queue. Confirmation is still required for deletion. You can start another task while a previous change saves. Failed or conflicting changes stay under **Review save** instead of being automatically repeated. Changing the connected workbook waits until unconfirmed saves are reviewed or dismissed.

You are ready to use Kashlo. Open your bookmarked app for daily use; you do not need to open Apps Script again unless updating the app.

## Use Kashlo

To view investment contributions, open **Transactions → Transaction type**, select **Investment**, and apply the selection. All transaction filters, totals, edit, and delete actions remain available.

### Find and filter transactions

Open **Transactions**. Search can find descriptions, categories, expense groups, payment methods such as UPI or Bank transfer, available bank/card/app names, dates, amounts, and notes. Amount searches accept plain numbers or formatted amounts, such as `1000`, `1000.00`, or `1,000.00`.

Below the filters, **Total transactions** and **Total amount** summarize all matching entries across every page. They stay the same when you change pages and update when you change filters or search. Total amount adds matching amounts together; it is not income minus expenses. Transaction notes appear in the journal and directly on mobile cards.

Combine search with these filters. Tap a type, month, quarter, category, payment method, or expense-group selector, tick one or more choices, then choose **Apply selection**. Choices within one filter are combined; different filters narrow the results together. **All** checks every option and removes that filter. Uncheck individual items to narrow the selection. The **Date range** preset and custom **From/To** dates remain single selections. Selected months or quarters can be separated (for example, January and March); entries from the gap are excluded.

- **Journal type:** choose any combination of expense, income, and investment, or **All types**. Category choices include the selected types; **All categories** is always available.
- **Date range:** selected month, quarter, entire year, or custom dates. Month and quarter selection appear beside the date-range preset.
- **Category, Payment method, Expense group:** choose one or more values, or keep all values.

For **Custom dates**:

1. Tap **From** to open its calendar.
2. Tap a day, then tap the **✓ at the bottom of that calendar** to confirm it. Opening the calendar does not select today automatically.
3. Repeat for **To**. It must be on or after From.
4. Results filter automatically when both dates are confirmed. Both endpoints are included. There is no separate Apply button.

Closing the calendar with **×** cancels an unconfirmed choice. **Reset**, followed by the calendar checkmark, clears that date. If you move From past the existing To, choose To again.

**Clear filters** returns to the selected month with all journal types. Search and filters use the selected year. Lists show 25 records per page; search covers all matching records, including other pages. These extra filters are only on Transactions.

### Edit or delete an entry

Use **Edit** or **Delete** beside an entry in **Transactions**. On a phone, tap **Details** first.

To edit several entries, tick their checkboxes and choose **Edit selected**. Check only the fields you want to change, enter their new values, then choose **Review changes → Confirm changes**. Selections on other pages are included. Payment changes replace both the method and account/app; an account/app is optional. Use **Clear payment details**, **Clear expense group**, or **Clear notes** to remove those values explicitly. Unchecked fields stay unchanged.

Description and category edits require a selection from one journal. **Update Description** applies the same name to every selected entry. It starts with the existing description when all selected entries share it. Type to find a saved description from that journal, or clear the field to see all saved choices. It keeps each recorded category unless you also check **Update Category**; saved description lists are not renamed by this action. Names already saved in another journal are rejected. Expense groups apply to expenses only, and payment fields apply to expenses and investments. An amount or date change applies the same new value to every selected transaction; the preview shows the selected total before and after an amount change. Individual **Edit** buttons still edit only that transaction.

To delete several entries, tick their checkboxes in **Transactions**, then choose **Delete selected**. **Select this page** selects only the visible page. Selections stay when moving between pages (up to 500 entries) and reset when changing views or filters, or refreshing. Review the confirmation list before deleting; all selected entries are permanently removed from the sheet.

**Edit** opens the saved entry. Change it and save, or cancel to keep it as it is. To move an expense to Investments (or an investment to Expenses), change **Journal**, choose a category for that journal, and click **Move transaction**. Moving to Investments clears the expense group. Income entries stay in Income. **Delete** asks for confirmation; confirming removes that entry from your Google Sheet and totals.

### Track payment methods

**Payment method** is how you paid, such as Bank transfer, Card, UPI, Cash, or Wallet. **Payment account / app** is the specific account, card, or app you used. For example: **Card → Example credit card** or **UPI → Example UPI app**.

For expenses and investments, payment tracking is optional. Leave **Not recorded**, or choose a payment method. Income has no payment fields.

- **Bank transfer, Card, UPI:** optionally choose the bank, card, or app name after selecting the method. Leave **Not recorded** to save just the payment method.
- **Cash:** no extra name is needed.
- **Custom methods:** add a method such as Wallet or Cheque. A payment account / app is optional for custom methods.

To add a payment method or account / app, open **Manage → Payment methods**. Select saved choices when adding a transaction. A name is enough. Optionally choose **Account details → Bank account or Card**. Banks can save the last four account digits. Cards can save their last four digits and **Credit card, Debit card, or Other** type. Credit cards can also save a **Bill generation day** from 1–31. These details do not create payments or calculate a bill. Never enter full account/card numbers, CVVs, PINs, passwords, or account credentials.

Removing a payment account / app deletes it from the reusable list and clears its name from matching transactions in your sheet. The payment method stays. Removing an entire payment method clears both the method and its account/app details from matching transactions. The transactions, amounts, and all other details stay unchanged.

### Organize descriptions, categories, and expense groups

**Manage → Descriptions:** click **Add description** to open the form, choose the journal, enter a description, and choose its category. Save to return to the searchable list. Each saved description name can belong to only one journal; capitalisation and surrounding spaces do not make it a different name. Kashlo checks this when adding or renaming descriptions and when new transactions create a saved description. Saved descriptions appear A–Z. Use the search box above the saved list to find a description or category. For any journal, **+ Add new category** lets you create the category without leaving this section.

**Manage → Categories:** click **Add category**, choose the journal, enter a name, and save. The saved list stays on the page for browsing and editing. Use **Edit** or **Remove** beside any saved description or category, including the initial choices. Editing a description lets you change its name and category. Renaming a category updates its saved description mappings and all matching existing transactions in that journal, for expenses, income, and investments. Removing a description or category clears that field from matching transactions in the selected journal. Those transactions appear in **Review** as **Missing description** or **Missing category**. Removing a category also clears it from saved description mappings, which remain available to edit. Confirm removals in the pop-up.

**Manage → Payment methods:** click **Add payment method** or **Add account / app** to open its form. Saved methods and accounts appear on the page. Use **Edit** or **Remove** on a payment method or saved payment account / app. You can remove initial methods such as UPI, Card, Bank transfer, or Cash. Removing a method also removes all names saved under it. Add it again later if needed.

Editing descriptions updates reusable choices for future entries. Renaming a category also updates matching recorded categories in the selected journal. Deleting them clears matching recorded fields and sends the affected transactions to Review for correction. Deleting payment choices also clears the corresponding payment fields in the sheet. Re-adding a deleted method or account/app does not restore cleared fields. Renaming payment choices still changes reusable labels for future entries; original labels remain in the transaction history.

**Manage → Expense groups:** click **Add expense group** to open the form for an event, project, or trip. All saved groups appear on the page. Use **Edit** to rename a group; its tags on existing transactions and its dashboard name update together. Click **Remove**, then confirm, to remove a group from saved choices and dashboard group cards. The group’s tag is also cleared from all matching transactions in your sheet. The transactions, amounts, and other details are kept.

Select a saved group when adding an expense. **Dashboards → Expense groups → Manage groups** takes you to the same Manage section. Creating a group does not add an expense. Income and investments do not use expense groups.

### Collapse the desktop menu

Click **Collapse sidebar** in the left sidebar to show navigation icons and give the page more room. Hover over an icon to see its name. The link icon opens your Google Sheet, and your initials open Profile & settings. Click the arrow again to expand the menu. Your browser remembers this preference when storage is available. On a phone, use the existing menu button.

### Read your dashboards

**Overview** shows the selected month’s recorded income, expenses, investment contributions, and surplus/shortfall. A shortfall appears red; a surplus appears green. It shows the latest five transactions for the selected month, followed by up to three latest transactions for each payment method used that month. Custom methods and payments with no recorded method are included. The compact Recent activity list shows description, date, amount, and category. Each payment-method list omits the repeated method column; Cash and Not recorded also omit account / app. On wide screens, cash flow, the three financial summaries, and Recent activity share one row. They stack on phones. To edit, delete, or select entries, open **Transactions**. Annual totals remain below the charts.

**Dashboards** contains **Expense groups**, **Spending insights**, and **Cash flow**. Expense-group totals cover all months. Spending insights and Cash flow use their month selector.

Investment totals show money contributed, not current portfolio value or returns. Surplus/shortfall is recorded income minus expenses and investment contributions, not your bank balance. Avoid counting an aggregate group payment and its itemized expenses twice.

### Review issues and possible duplicates

Open **Review**. **Needs correction** lists missing or invalid details with an explanation and a **Correct transaction** button. It does not show Okay or Delete duplicate actions. **Possible duplicate groups** shows matching entries together in separate boxes, including accepted entries for comparison when needed. A possible duplicate means the same journal has matching date, description, amount, and recorded payment details. Repeating a description on another day or for a different amount is allowed. Each duplicate group has one optional review note, saved for its members when accepted.

| Action                    | What happens                                                                                                                                    |
| ------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------- |
| **Okay**                  | Accepts the matching duplicate group. All entries and amounts stay.                                                                             |
| **Correct transaction**   | Opens the chosen entry for editing.                                                                                                             |
| **Delete duplicate**      | Asks for confirmation before removing that chosen entry.                                                                                        |
| **Okay all duplicate groups** | Asks for confirmation, then accepts pending duplicate groups without changing correction-only entries or amounts.                                                        |
| **Delete all duplicates** | Asks for confirmation, then removes extra copies in each pending duplicate group, keeping the earliest sheet row. Already accepted groups stay. |

Other problems, such as a missing category, still need correction even after Okay. Kashlo does not automatically delete entries. If a save or deletion has an uncertain result, refresh and check the sheet before starting another attempt.

### Mark a month complete

Select the year, open **Review**, scroll below the flagged entries to **Monthly completeness**, and choose the status beside each month. Mark a month **Complete** after checking that all its transactions have been entered.

### Use Kashlo on your phone and refresh data

Open your bookmarked web app URL while signed in to your Google account. Tap the menu beside the logo to change pages. Transaction cards show description, amount, and date; **Details** reveals the other fields and available actions.

Tap **Refresh**, or scroll to the top and pull down until **Release to refresh** appears, then release. This reads the latest sheet data; it does not install new app code. If you change the sheet directly, refresh the app afterward.

**In progress…** means Kashlo is working. Wait for **Completed** before repeating an action. Failed refreshes keep the previous data and mark it potentially stale.

### Change your profile

On a computer, click your avatar/name at the bottom of the sidebar. On a phone, use the profile icon beside the logo. Open **Profile & settings** to update your name, workspace label, and preferences.

Currency changes how amounts look in the app; it does not convert money or change sheet number formats. Time zone changes apply to the workbook. Set **Reporting years** here using a comma-separated list. Only those years appear in report year selectors. Removing a year hides it without deleting its transactions. Your profile and saved choices are shared across years. Refresh other open app tabs after changing settings.

## Update your app

Your copied app is a snapshot. It does not automatically receive later updates. **New users do not need these steps:** the shared template already includes the app. Use this section only to update an existing copy while keeping its records.

1. Open **your sheet → Extensions → Apps Script**.
2. Replace the four app files using the instructions below, then save them.
3. Choose **Deploy → Manage deployments**.
4. Select your existing web app and click the **pencil** to edit it.
5. Under **Version**, choose **New version**. Add a description and click **Deploy**.
6. Reload your bookmarked app URL. Keep the same workbook to retain your records and saved choices.

You do not need to copy a new workbook for an ordinary app update. If the welcome screen appears after an older-version upgrade, connect your existing Kashlo sheet. Profile preference changes do not require deployment.

### Replace files for an existing app update

Use this only when updating an app you already use. It is not part of first-time setup.

For each file below, open its GitHub link and choose **Copy raw file**. If that button is unavailable, choose **Raw**, select all the text, and copy it. In Apps Script, open the matching file, select all its contents, paste the copied text, and save. Use all four files from the same repository version.

| File on GitHub                     | Matching file in Apps Script |
| ---------------------------------- | ---------------------------- |
| [Code.gs](Code.gs)                 | **Code.gs**                  |
| [Config.gs](Config.gs)             | **Config.gs**                |
| [Index.html](Index.html)           | **Index.html**               |
| [appsscript.json](appsscript.json) | **appsscript.json**          |

If the manifest is hidden, open **Project settings** using the gear in the left sidebar, enable **Show "appsscript.json" manifest file in editor**, and return to the **Editor**. Do not paste personal settings into the files; keep those in Profile & settings.

After replacing the files, continue with **Deploy → Manage deployments → pencil → New version → Deploy**, then reload your app.

## Start another year

Keep using the **same workbook and app**. New transactions can have dates in the new year, and automatic schedules continue unless paused or ended. Add the new year in **Profile & settings → Reporting years**. The app opens the current year when listed, or your latest listed year otherwise. Click the year beside the heading to switch between your saved years. Descriptions, saved amounts, payment accounts/apps, and expense groups remain available. Each year has separate monthly review statuses, starting as **Not started**. Group totals cover all years; choose a year to view its group transactions.

When upgrading an older version, the first refresh creates a private backup named **Kashlo backup before multi-year upgrade** if the workbook contains transactions. It renames the existing journal/report tabs without copying their rows, imports the old monthly review decisions into one shared **Month Review** sheet, and updates generated date/formula settings. The upgrade is recorded once and resumes safely after an interruption. In the native Google Sheet, change **Dashboard → Selected month** to view another month/year; edit monthly statuses in **Month Review**. If multiple old yearly journals exist, the app stops rather than merging them automatically.

## If something goes wrong

| Problem                                            | What to try                                                                                                                                                              |
| -------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| Cannot copy the template                           | Sign in to Google. If access is restricted, ask the template owner.                                                                                                      |
| Apps Script or Extensions is missing on your phone | Use a computer browser for setup.                                                                                                                                        |
| Google blocks authorization                        | Check that you are using your own copied project and the same Google account. For a work/school account, ask your administrator; do not bypass an administrator’s block. |
| The welcome screen rejects the URL                 | Paste your copied **Google Sheet URL**, not the shared template URL or web app URL. A blank sheet alone is not compatible.                                               |
| App is blank or missing new features               | Reload your `/exec` URL first. For an older copy, follow [Update your app](#update-your-app), including deployment of a **New version**.                                 |
| Saved entry seems missing                          | Check its recorded date, journal type, active filters, and page. Then Refresh.                                                                                           |
| Sheet changed while saving                         | Refresh before retrying. Another open tab or direct sheet edit may have changed the record.                                                                              |
| Save/delete result is uncertain                    | Refresh and check whether the action already happened before starting a new attempt.                                                                                     |
| App opens an access error                          | Use the Google account that owns that copy. Keep the deployment set to **Me / Only myself**.                                                                             |

Keep your own workbook private. To invite someone else to use Kashlo, share the [GitHub repository](https://github.com/deepukv97/kashlo) and the empty template—not your financial workbook or private app.

For developers and custom workbook layouts, see [DEVELOPMENT.md](DEVELOPMENT.md). Google’s references: [web app deployment](https://developers.google.com/apps-script/guides/web), [copied bound scripts](https://developers.google.com/apps-script/guides/bound), and [updating deployments](https://developers.google.com/apps-script/concepts/deployments).


## Automatic entries

Open **Manage → Automatic entries**, click **Add automatic entry**, and choose a journal and description. Enter the amount, category, first due date, and **Repeat** frequency. Payment details, expense group, and notes are optional. Choose **Save automatic entry**.

Choose **Weekly**, **Every two weeks**, **Every four weeks**, **Monthly**, **Every two months**, **Quarterly**, or **Yearly**. For another interval, choose **Custom interval**, enter a whole number from 1 to 120, and choose **Weeks** or **Months**. Four weeks means exactly 28 days, so it can fall on different calendar dates. Month-based schedules keep the original day: a monthly schedule starting on the 31st uses the last day of shorter months and returns to the 31st afterward. Choosing a past first due date adds missed due dates through today, including across year boundaries. Existing schedules remain monthly unless you edit their frequency. Schedules keep running in the same workbook across years. Leave **End date** blank to continue, or choose a final date (inclusive). A yearly schedule starting on 29 February uses 28 February in non-leap years and returns to 29 February in leap years. Kashlo checks schedules when opened or refreshed. It records transactions in your workbook and asks you to review them.

Open **Review → Automatic entries** to accept with **Okay**, edit with **Correct transaction**, or delete a recorded transaction after confirmation. Saving a manual correction also accepts that entry; you do not need to click Okay afterwards. Any remaining missing or invalid details still appear in Review. Deleting an entry keeps it from being added again for the same scheduled date. Pause or remove a schedule in Manage to stop future entries. Removing a schedule keeps entries already recorded. Editing a schedule keeps recorded transactions. Due dates without a previous occurrence receipt follow the updated schedule; choosing a past first due date can add missed entries.

If an automatic write is interrupted, Kashlo keeps its occurrence receipt and displays a warning in Review and Manage. Check the journal before entering that occurrence manually. Refresh again if the app says more entries remain due.


## Review expense groups

Open **Review → Expense group review** to change a group's status: **Not started**, **In progress**, or **Completed**. A new group starts as Not started. Saving its first transaction changes it to In progress. Mark it Completed manually once all payments are settled.

Completed groups stay in reports and keep their existing transaction tags. They are hidden from new transaction and bulk group choices. You can still edit a transaction already in a completed group. Change the group back to In progress in Review to add more payments. Removing transactions does not reset its status. Existing groups with transactions begin as In progress; empty groups begin as Not started.

Automatic schedules cannot add new transactions to completed groups. Reopen the group, change the schedule's group, or pause the schedule in Manage if it reports this warning.


## Choose fields for new transactions

Open **Manage → Transaction form**. Turn **Payment details**, **Expense groups**, or **Notes** on or off, then click **Save options**. All are on initially. Date, journal, description, amount, and category always remain required.

Turning off Payment details hides both the method and account / app, and stops saved payment defaults from filling new transactions. Turning off Expense groups also prevents a dashboard group from being preselected. With Notes off, the calculator still fills the amount, but **Use amount + calculation in notes** is disabled. Turn Notes back on to use it.

These preferences are saved for your private app installation. Existing records, automatic schedules, and bulk editing stay unchanged. Editing an existing transaction or reviewing a rejected save shows all fields so its recorded details can be corrected without losing anything.

## Optional Gmail transaction imports

This feature is off initially. It reads alerts from **the Gmail account that owns your private deployment**, not a shared mailbox or someone else's account. Update all four app files, including `appsscript.json`, before enabling it.

1. Add your payment method in **Manage → Payment methods**. Adding an account/app name is optional.
2. Open **Manage → Gmail imports → Add alert source**. Select the payment method and optionally an account/app, enter the actual sender address from a genuine bank alert, and enter only the **last four digits** shown in the alert. Choose Card, UPI, or Bank account debit as the alert type. Selecting a saved bank account or card prefills its last four digits and alert type when available. Check these against the email; the sender still needs to be entered. Editing account details does not silently change existing alert sources. Never enter a full account/card number or CVV.
3. Choose the earliest **received date** to scan. Enable daily imports and click **Save import settings**. Click **Authorize Gmail imports** if permissions are missing. On Google’s permission screen, allow both Gmail read-only access and permission to run scheduled tasks. Return to Manage, click **Check permissions**, then save again. Your form stays filled while you authorize. Sources can also be saved with daily imports off, without granting Gmail access. If the authorization link is unavailable, open your Apps Script editor, select **authorizeGmailImports**, click **Run**, and complete Google’s authorization screens using the same account. This check does not import anything or enable a schedule.
4. Click **Scan now** to test. Subsequent scans run around **1 AM in your profile time zone**, approximately within 15 minutes. The app does not need to be open. If you change your profile time zone, save Gmail settings again to update the schedule.
5. Open **Review**. Automatically recorded entries include **Added automatically from Gmail.** in Notes. Choose **Okay**, **Correct transaction**, or **Delete transaction**. Unrecognized alerts appear under **Gmail alerts needing attention** and do not affect totals. Choose **Retry email** to read a failed alert again after fixing an import problem or its saved settings. If it still needs details, choose **Edit & add** to supply a saved description, category and other details, or **Dismiss alert** to leave it out. Saving **Edit & add**, or saving a correction to an imported entry, also accepts it without asking for another Okay. Retry alone re-reads the email and does not approve it. Retry is unavailable for imports with an uncertain save result. Check the original email before correcting it.

**Gmail and automatic schedules can share one transaction.** Kashlo combines them only when one active schedule has the same saved description, journal, amount and exact due/transaction date, with no conflicting recorded payment details. It uses the schedule’s category, expense group and notes when creating the entry. Review notes say **Found in Gmail and automatic schedule**. It works whether the schedule or Gmail scan runs first. Previously accepted entries stay accepted. If Gmail does not recognize the merchant, selecting the matching saved description through **Edit & add** can join the existing scheduled entry and accept it. Ambiguous matches, different dates or amounts, and interrupted saves require checking; Kashlo does not guess or delete existing duplicates.

Alerts match the sender, alert type, and last four digits. **Account/app is an optional label, not a filter for a particular UPI app.** Leave it as **Not recorded** when the email does not identify the app; imported transactions keep the selected payment method with a blank account/app. Kashlo prevents duplicate alert sources for the same sender, last four digits, alert type and bank payee/mandate filters.

Under **Saved alert sources**, use **Edit source** to change the sender, last four digits, alert type, payment method, or optional account/app. The form starts with the saved values. Changes apply to future imports; existing transactions and email receipts stay unchanged. Editing a source does not re-import previously processed emails. **Remove source** remains available to stop future imports from it.

Automatic recognition currently covers English labelled card-debit alerts, explicit UPI-debit alerts and completed bank-mandate debits with a transaction amount, merchant, account/card suffix, and date. It requires an authenticated sender and an exact match to one saved description and its category. Other bank formats, ordinary transfer formats, unsupported income alerts, unfamiliar merchants, conflicting values, foreign currency, and possible existing transactions need manual correction in Review. There is no currency conversion or universal bank-format support.

Unreadable email bodies appear in Review for manual correction without changing totals; other alerts can still be processed. If a scan stops with an error, check Automation logs and Review because some emails may already have been processed. **Continue scan** resumes safely using permanent per-email receipts.

**Scan date range** lets you choose From and To dates for a manual scan. Both dates are included and refer to when emails were received, in your profile time zone. The range can start before the daily import start date. If more than 20 emails match, open **Scan date range** again and keep the same dates to continue. This has separate progress from daily imports and **Scan now**; it does not change their checkpoint. Processed or dismissed emails are skipped, and failed alerts must be retried individually from Review.

Each scan handles up to 20 email messages. If more remain, **Scan now** continues the next batch; otherwise the next daily scan continues. Large historical backfills can take several batches. Inbox and archived alerts are included; Spam, Trash and attachments are excluded. Previously processed emails are not added again, even if their transactions are deleted. Do not delete the **Gmail Imports** receipt sheet: it prevents repeat imports. If a write was interrupted, check the journal before dismissing its issue; Kashlo will not retry an uncertain import automatically.

Turn off daily imports and save to stop the schedule. Removing a source stops future imports from it; recorded transactions and permanent receipts stay. Switching workbooks disables the old import configuration. Gmail reads are read-only: the app does not send, delete, archive, or mark messages as read. It stores minimal extracted fields and message IDs in one receipt sheet, not full email bodies, attachments or full account numbers. Gmail permissions apply to the mailbox, even though Kashlo's searches are limited to configured senders and dates. You can revoke access in your Google account, which will stop scans until reauthorized.

If an older version showed **ScriptApp.newTrigger permission denied**, dismiss that failed-save notice and refresh after updating. Authorize both permissions, then save a new request. The app now checks scheduling access before starting a write, so missing permission does not block corrected retries.

Google creates an authorization app name from the Apps Script project details. Give your copied project a clear name such as **Kashlo — Personal Finance** by clicking its title in the Apps Script editor. Previously sent Google security emails are unchanged by a rename.

### Bank mandate debits

For a bank alert that says an amount **has been debited** towards a payee, with a masked account, UMRN and explicit transaction date, choose **Bank account debit**. Kashlo reads the debit amount, payee, last four digits and date from that completed transaction sentence. It does not treat future debit notices or sweep-in notices as completed payments. Unfamiliar or incomplete formats need correction in Review.

To recognize an investment contribution or another recurring bank debit:

1. Save its description and category in **Manage → Descriptions**, under **Investment** or **Expense**.
2. Add or edit a Gmail alert source with the genuine sender, last four account digits and **Bank account debit** type.
3. Enter a distinctive part of the recipient name in **Payee contains**, such as **Example Settlement Services**, or copy the complete **Mandate ID (UMRN)** from the email. Then choose the saved description. That description supplies the journal and category. Payee matching ignores case and repeated spaces and uses literal text. Mandate matching uses the complete ID, ignoring case; a prefix or suffix alone will not match. If both filters are filled, both must match.
4. Save the source. For an alert already shown as an issue in Review, use **Retry email**. Use **Scan now** or **Scan date range** for alerts not previously processed.

The filters do not make every debit from that account an investment. Create separate rules for different payees or mandates. A matching mandate rule takes precedence over payee-only rules, which take precedence over an unfiltered bank source. Multiple matches at the same level require manual correction. Leave both filters blank to use ordinary exact merchant-to-description matching. A clearing or settlement company may process payments for multiple investments: if you know which investment a mandate belongs to, map that complete UMRN to its saved description. This still works when the amount changes. The amount itself is never used to infer the investment. If a new mandate replaces the old one, update the rule after checking the email. Use a general contribution description or manual Review when you cannot identify it reliably. Imported entries still need Review; possible existing transactions are held for checking rather than added twice. Notes retain the payee, not the full account or mandate number. A configured mandate ID is saved only with your private alert-source settings; the source list shows its ending characters, and Edit source shows the complete configured value.

### Bond interest received

Create an **Income** description and category in Manage first. Then choose **Manage → Gmail imports → Add alert source**, select **Bond interest received** as the alert type, enter the genuine sender, and choose that income description. The category comes from its saved mapping. Select the receiving payment method and optionally an account as a label; these receipts need no account suffix and the app cannot verify the receiving bank from them.

Supported receipts must explicitly say interest was credited and contain the net credit, Bond, Payout Date (`DD-MMM-YYYY`), Interest amount (Pre-TDS), and TDS deducted. Kashlo checks gross minus TDS against the net credit. The income transaction uses the net amount and labelled payout date; notes preserve the issuer, gross interest, deducted tax and configured destination label. Upcoming instalment reminders are not payments. Missing or inconsistent fields need correction in Review. Repeat emails for a matching saved description, amount and date are held for checking instead of adding another transaction. This is cash-flow recording, not a tax calculation.

### Check Gmail scan history

Open **Automation logs (below Manage)**. This read-only tab shows when each daily or manual scan started and finished, how many transactions were added, how many alerts need details in Review, skipped emails, and failures. The table lists each scan and its email outcomes, with reasons for skipped or failed emails and links to the original emails. The pending Review count is a snapshot of Gmail alerts at the end of that run, not a live total.

Logs begin after this update and keep the last **60 days**, across all years, in one **Automation Logs** sheet. Older logs are hidden immediately and removed from storage when the next scan starts. Older processed emails may have only their received date recorded, without a time. Logs do not store full email bodies or attachments. An unfinished run is marked **Started — no completion recorded**; check Review before entering anything manually. If Google cannot start or authorize the script, a log cannot be written: check **Apps Script → Executions**. Opening or reloading logs does not scan Gmail. Permanent import receipts remain even when older logs are removed.
