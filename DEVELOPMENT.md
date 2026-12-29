# Kashlo — Developer and workbook reference

For ordinary installation and daily use, follow [SETUP.md](SETUP.md). This reference is for people changing the code or adapting the workbook layout.

## Modern web guidance and browser checks

UI changes follow [Google's Modern Web Guidance](https://github.com/GoogleChrome/modern-web-guidance-src), using its [published skill](https://github.com/GoogleChrome/modern-web-guidance/tree/main/skills/modern-web-guidance). The skill is a development aid, not a dependency downloaded by Kashlo users. Repository instructions require consulting relevant guides for future browser UI work.

In Codex, ask: **“Use Modern Web Guidance to improve this screen, keeping Kashlo's existing behaviour and Apps Script compatibility.”** When the skill is installed locally, it is available starting with the next turn. On another computer, install it using the repository's skill installer, or run `npx modern-web-guidance@latest install` and select your coding agent. The guidance CLI requires Node.js 22 or newer; the app itself still runs in the browser and Apps Script.

To look up a pattern yourself:

```sh
npx -y modern-web-guidance@latest search "modal dialog focus"
npx -y modern-web-guidance@latest retrieve "dialog"
```

For local verification, use Node.js 20 or newer and run:

```sh
npm ci
npx playwright install chromium webkit
npm test
npm run test:browser
```

The browser suite runs Chromium on desktop and an Android-sized viewport, plus WebKit with an iPhone viewport. It tests native dialog focus and dismissal, save guards, positive-amount validation, calendar confirmation, filters and pagination, deletion confirmation, navigation resizing, reduced motion, and small viewports. It also exercises Manage and bulk actions and runs the UI inside a sandboxed test iframe. RPCs use fictional records; the suite does not access Google or a real workbook. Screenshots, traces, and reports stay ignored by Git.

Dialogs use `showModal()` and the native backdrop; calendar redraws retain the same dialog element so native focus return survives. Routine submissions capture immutable commands, close their submitting dialog, and save through the shared queue. Workspace settings remain guarded by `closedby="none"` and a `cancel` handler where applicable. Dialog scroll containment is progressive enhancement: Safari may still scroll the background over a non-scrolling backdrop. Root overflow is not changed for dialogs. The mobile navigation uses a manual popover with the existing focus and inert handling because it becomes a normal sidebar on desktop. Unsupported Popover APIs retain the fixed-position menu behaviour. Viewport sizing responds to the visual viewport as mobile browser chrome or the keyboard changes.

Before release, also check a real iPhone and Android phone inside the deployed Apps Script app: open the keyboard, scroll to Save/Cancel, use the calendar checkmark, exercise pull-to-refresh, and verify pinch zoom. Check VoiceOver/Safari and TalkBack/Chrome announcements and keyboard navigation. Browser emulation cannot establish physical keyboard, assistive-technology, or Google iframe behaviour.

## Shared schema in Config.gs

Keep journal keys `expense`, `income`, and `investment`. Customize worksheet names and coordinates only when adapting the workbook layout:

| Setting                                         | Purpose                                                                                                                           |
| ----------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------- |
| `sheets`                                        | Shared journal names; legacy `{year}` patterns resolve once to year-free names. No per-year journals are created.      |
| `lookupSheets`                                  | Expense, income, and investment master-list tabs.                                                                                 |
| `workbookYear`                                  | Legacy template marker; migration changes it to Workbook format / Multi-year.                                               |
| `dashboardSheet`                                | Shared dashboard; B3 selects a month/year. Status formulas read the shared Month Review table.                                                                           |
| `formulaRanges`                                 | Generated Dashboard/Review formula cells whose journal bounds follow capacity growth; adjust these addresses for a custom layout. |
| `groupSummarySheet`                             | Optional native expense-group summary.                                                                                            |
| `paymentMethodsSheet`, `paymentTypesSheet`      | Reusable payment-name and custom-type storage.                                                                                    |
| `legacyItemAliasesSheet`                        | Historical description compatibility mappings.                                                                                    |
| `display`                                       | Product title and default workspace label; personal display settings come from the profile.                                       |
| `categories`, `paymentMethods`, `monthStatuses` | Shared investment category, initial payment methods, and review status labels.                                                      |
| `reviewHelp`, `layout`, `limits`                | General policy guidance, column coordinates, and validation/write limits.                                                         |

New transactions always start with a blank required date. Corrections keep their recorded date. Dates from 1900–9999 are valid in the same journals; changing the report year does not change transaction dates.

## Saved profile settings

Owner and workbook settings live under `kashlo:workspace:v1` in Script Properties, not in tracked source. Workspace revisions reject saves from older open tabs after settings change. The private deployment determines the owner account. Currency changes app formatting without converting amounts; the saved time zone is applied to the workbook. The legacy saved year only supports older-client compatibility and importing historical month decisions; it never limits transaction dates. Failed validation retains the previous connection and time zone.

## Share or deploy the project

Make your own copy of the Kashlo workbook. Open its attached Apps Script project and deploy it using your Google account. Under **Who has access**, select **Only myself** so only the Google account you use to deploy the app can open your finance app. Do not publish one owner-executed deployment for multiple people's finances. If using clasp, copy **.clasp.example.json** to **.clasp.json** and replace the placeholder with **your own Apps Script project ID** from Apps Script → Project settings before uploading. The workbook URL is selected later during first-time setup. The real `.clasp.json` is local deployment configuration and must not be committed.

```sh
cp .clasp.example.json .clasp.json
# Edit .clasp.json and set your own scriptId before continuing.
clasp login
clasp status
clasp push
clasp deployments
clasp deploy --deploymentId YOUR_EXISTING_DEPLOYMENT_ID --description "Update Kashlo"
```

A new installation uses `clasp deploy --description "Kashlo"` for its first deployment. Updating an existing deployment retains its URL. The included **.claspignore** uploads only Config.gs, Code.gs, Index.html, and appsscript.json. Changes to local code require upload and redeployment; editing profile settings requires neither.

The repository's `.gitignore` excludes clasp login files, local deployment targets, environment files, credential keys, workbook exports, and private-data/backup folders. Keep credentials and financial data outside tracked source files; ignore rules do not remove anything already committed. The shared `appsscript.json` manifest and `.clasp.example.json` contain public configuration and remain versioned.

## Maintain the shared template’s bundled app

First-time setup relies on the Apps Script source attached to the public template. Copying the workbook copies that source; a new owner only needs to create a private deployment and complete setup.

When releasing app changes, update the shared template’s attached project with **Code.gs**, **Config.gs**, **Index.html**, and **appsscript.json** from the tested release. Back up the remote project first, use a separate local deployment target, and pull the updated source back to verify all four files. Do not reuse the personal app’s target or copy Script Properties, profile settings, or transaction data. Updating this source does not update deployments or workbook copies that users already created.

Leave the shared workbook’s financial journals empty. Do not deploy a shared owner-executed app for other people; each copied workbook’s owner deploys their own instance.

## Expense-group setup and compatibility

The browser and worksheet both use the visible label **Expense group**. In a fresh workbook, label Expense Journal cell **I1** `Expense group`, Item & Category cell **H1** `Expense groups`, and name the optional summary tab **Group Summary** (legacy year-prefixed names are migrated). Keep its existing expense/category pivot tables; their source is still the expense journal.

For compatibility, the internal `trip` transaction field, `trips` dropdown array, and `layout.journal.trip` / `layout.lookup.trips` configuration keys retain their original names. They now carry any expense group, not just travel. No existing financial records need migration.

Creating a group adds a name to the master list; it does not create a payment or alter financial totals. Group names are trimmed, limited by `limits.groupNameLength`, and reused case-insensitively to avoid duplicate dropdown choices. One expense belongs to at most one group. Income and investment entries do not use this field. Categories continue to describe what was bought; groups describe its shared purpose. Group creation, renaming, and removal live in **Manage → Expense groups**. Renaming validates the group-name limit and rejects case-insensitive conflicts, then updates matching expense tags as literal text before changing the master name. Transaction rows, amounts, dates, and unrelated fields stay unchanged. Dashboard group cards retain their reporting behavior and link to Manage; the transaction form only selects existing groups. Removal clears matching expense-journal group cells in consecutive batches, then removes the reusable name from the independent master column. Transaction rows, amounts, other groups, and all other fields are preserved. Matching ignores surrounding spaces and case. Source fingerprints include the group column, so older corrections or deletions are rejected after tags change. The master entry stays available until tag clearing succeeds; uncertain partial writes remain protected from receipt replay. All mutations retain workspace, authorization, locking, confirmation, and receipt checks. Groups may also be entered directly in the master list and then loaded with Refresh.

## Technical notes and limits

- The report year is selected beside the page heading; tab names and column positions are configured in **Config.gs**. The default journal columns are: Description B, Amount C, Date F, Category G, Notes H; Expense group I; Review decision T; Review note U.
- Adding entries uses the row after the last recorded description, amount, or date, preserving incomplete entries. When more space is needed, Kashlo extends the journal, copies formatting and dropdowns, and extends the date and review checks automatically. The optional native Review sheet grows too.
- Formula maintenance runs when journal capacity grows, not on ordinary refreshes or transaction edits. The configured generated Dashboard/Review cells use journal-capacity bounds; later growth updates only open-ended ranges or ranges ending at the previous capacity. Manual values, quoted text, deliberately smaller ranges, and formulas outside `formulaRanges` are preserved. Already-current duplicate/date anchors are not rewritten. Existing installations adopt the summary bounds on their next capacity expansion after updating the app; deletion still repairs affected generated anchors. The duplicate spill reuses amount/date inputs and numeric checks through [LET](https://support.google.com/docs/answer/13190535?hl=en). Lookup lists and native pivots retain their existing behavior.
- Transaction add/edit validation runs under the write lock before marking the submission as started. Invalid fields can be corrected and retried with the same submission ID; successful replays return the original result, and failures after writing starts remain blocked. Amounts must be finite, greater than zero, and within the configured maximum for expenses, income, and investments.
- Submission IDs and a lock protect against duplicate clicks. If a save starts but its completion is uncertain, it will not automatically replay the submission. Refresh and check the source before trying again.
- Review decisions use batched writes per journal, and adjacent submitted notes are written together as literal rich text. Bulk duplicate cleanup deletes consecutive row groups from bottom to top and repairs generated checks once per affected journal, including after a partial deletion failure. Confirmation, snapshot validation, and retry protection remain in place; intervening rows and unsubmitted notes are preserved. These operations use built-in Apps Script [RangeList](https://developers.google.com/apps-script/reference/spreadsheet/range-list), [rich-text range writes](https://developers.google.com/apps-script/reference/spreadsheet/range#setrichtextvaluesvalues), and [grouped row deletion](https://developers.google.com/apps-script/reference/spreadsheet/sheet#deleterowsrowposition,-howmany).
- A manual category saved through the app is stored as a value for that entry. New transactions require a saved description in their journal and store its canonical spelling. New choices are created in Manage.
- Flagged transactions can be corrected or deleted from Review. Corrections keep the entry in its original journal. Deletion removes the entire sheet row and shifts the rows below upward. Google Sheets adjusts remaining formula references. The changed row count invalidates older app snapshots so identical shifted duplicates cannot be changed using stale row references. Other duplicate transactions remain. Keep standalone summary tables on summary tabs instead of beside transaction rows. Unflagged entries can be edited or deleted from Transactions. Overview activity is read-only. The app cannot trade, transfer money, or make payments.
- Run `node --test tests/config.test.cjs` to check configuration changes against in-memory server and browser adapters. The tests exercise multi-year migration, per-year filtering and month decisions, leap dates, owner authorization, writes, retries, review fingerprints, column changes, browser settings, correction validation, deletion confirmation, safe retries, formula preservation, and unchanged neighboring duplicates without accessing Google Sheets. Verify live reads and writes after deploying.

Official references: [Deploying web apps](https://developers.google.com/apps-script/guides/web) and [copying container-bound scripts](https://developers.google.com/apps-script/guides/bound).

## Payment methods

User-facing terminology is **Payment method** for Bank transfer, Card, UPI, Cash, or Wallet, and **Payment account / app** for the specific account, card, or app. Manage includes examples explaining both. Internal API names, field IDs, and existing workbook sheet/header labels retain their legacy names for compatibility; the `Payment type` header is a migration marker and must not be renamed as a label-only change.

Payment tracking is optional: leave **Not recorded** selected, or choose **Bank transfer**, **Card**, **UPI**, or **Cash** in the transaction form. The first three reveal an optional bank/card/app selector; Cash hides and clears that detail. This applies to expenses and investments. Income entry and editing hide payment fields and save blank payment metadata. Use **Manage → Payment methods** to add, edit, or remove methods and accounts/apps. The transaction form selects saved choices only. Only a name is collected.

On the first successful load, the app adds formatted **Payment method** and **Bank / card / UPI app** headers in columns **V:W** on all three journals, expanding their column count where needed. Existing inputs and formulas remain in place. The new **Payment Methods** worksheet stores **Payment method**, **Name**, and **Available for new entries** in A:C, with a frozen header. There are no initial sample bank/card/app names. Rows marked **Yes** are available. Removing an account/app clears its matching payment-detail cells across journals before deleting its master-list row. Existing rows marked **No** are cleaned up the same way on the next successful load or payment update, except references shared with an active matching choice are preserved. Re-adding a removed name creates a new master-list row. You may edit the master list directly and Refresh the app.

Older entries retain blank payment fields and display **Not recorded**. Editing them can keep payment tracking blank; selecting Not recorded also clears existing payment metadata. Removed names display as blank on all transaction tables and in the edit form. The payment method remains visible. Every payment method can be saved without an account/app. If a name is supplied, it must be an available choice. Deleted account/app names are cleared in the source sheet too; re-adding the name does not restore those fields. Payment fields are included in fingerprints, so a direct sheet change rejects a stale correction or deletion. Older clients that omit payment fields remain compatible and preserve existing metadata when editing.

## Organized description lists

- **Item & Category A:B:** expense item/category mappings, sorted by category then item. Sort only the mapping pair; the category and expense-group lists beside it are independent.
- **Item & Category D:** editable allowed expense categories. Its dropdown validates B. The former derived category formula was replaced with the existing category values so a category typo does not become a new allowed choice automatically.
- **Investment Items A:B:** investment descriptions and their categories. Column D supplies the editable category list; Item & Category E links to it to preserve existing native journal dropdown references. Configure the investment lookup in `lookupSheets.investment`.
- **Item & Category H:** existing expense groups, unchanged.
- **Item Aliases:** hidden original-name/current-name/category mappings used by native expense-journal formulas. Keep this compatibility sheet when copying the workbook. The migrated formulas check aliases first, then current expense mappings, preserving old category results without renaming historical transactions. Configure `legacyItemAliasesSheet` if renaming this tab.

Both description lists have category dropdowns, duplicate-name and missing-category highlighting, frozen headers, and filters limited to A:B. Manage adds descriptions to the correct journal lookup and sorts only that mapping block. Transaction forms use the shared searchable single-selection dialog; full-word matches remain visible. New transactions reject unsaved descriptions under the write lock before recording a receipt. Existing historical labels may be retained on edits or journal moves; they are not offered for unrelated new transactions. Existing journal amounts, descriptions, and manual categories are not changed by the master-list cleanup.

## Manage descriptions and categories

The **Manage** sidebar tab contains **Descriptions**, **Categories**, **Payment methods**, and **Expense groups**. Select a journal to maintain its reusable choices. All three journals support new categories, including inline category creation while adding a description. Saved descriptions and categories have Edit and Remove controls. Description editing updates its name and mapping; category renaming updates dependent description mappings and matching recorded categories in the selected expense, income, or investment journal. Removing a description or category clears the matching journal field, preserving transaction rows, amounts, dates, and other details. Category removal also clears dependent description mappings; descriptions with no category remain visible and editable in Manage. Master-column writes preserve neighboring lists, formatting, and validation. Description renames preserve recorded labels; affected native formula-derived categories are saved as their current literal values before changing a mapping. Category renames update only matching recorded category cells as literal text in consecutive batches before changing the reusable lists. Deletions clear only their matching recorded field. Snapshot reads derive **Missing description** and **Missing category** issues from actual recorded values, even without native check formulas; these issues remain in Review after an Okay decision until corrected. Existing missing-category/incomplete-entry sheet checks remain intact.

Investment categories in older copies fall back to the existing mapping or configured default until the first category-management write. That write initializes Investment Items column D and labels its header **Categories**, marking the list as authoritative even when intentionally empty. The original Investments choice can be edited or removed like any other category. During initialization, prepared investment category formulas for unused rows switch from a fixed label to the description lookup; recorded category results are preserved.

Manage mutations use the workspace revision, owner authorization, write lock, and request receipts. Read-only validation rejects stale choices and conflicting names before a write starts, allowing corrected retries. Started or partially completed writes cannot replay.

The category columns in **Item & Category D2:D**, **Source of Income D2:D**, and **Investment Items D2:D** must contain editable category names, not a spilling UNIQUE/FILTER formula. For an older workbook, replace the derived list with its current displayed values before using the add-category controls; retain the existing category spellings, formatting, and dropdown references. New descriptions are written only to their journal's A:B mapping block, which is sorted without moving the adjacent category or expense-group lists.

### Custom payment methods

Create methods such as Wallet or Cheque in **Manage → Payment methods → Add payment method**. They remain available in transaction choices after saving. All methods, including Bank transfer, Card, and UPI, may be saved without a payment account / app. Payment tracking itself remains optional, and income continues to hide payment fields.

Payment method names are stored as literal text in **Payment Types column A**, configured by `paymentTypesSheet`. Kashlo creates this sheet with a header and frozen first row when needed. Older custom-only lists are seeded once with `paymentMethods` defaults and their existing custom values; the **Payment type** header marks the resulting list as authoritative. Deleting a default or every method does not restore defaults on refresh. Names under any non-Cash method remain in the existing **Payment Methods A:C** master. Editing a method updates the method stored for its saved accounts/apps. Removing a method clears both payment columns in matching journal rows before deleting its associated account/app rows bottom-up and removing the method. Account/app deletion clears only the detail field for that method/name pair. Matching ignores surrounding whitespace and case; clearing batches adjacent rows and adjacent payment columns, preserving fields between nonadjacent configured payment columns. Transaction rows and all other fields remain unchanged. Fingerprints reject stale edits after payment fields change. Partial mutations remain blocked from replay by request receipts. Removed fields display blank in the app. Method names are trimmed and deduplicated without regard to case. Removing a payment account / app leaves its method available. Keep the Payment Types sheet when copying the workbook.

## General duplicate policy

Journal column Q flags possible duplicates only when the description, numeric amount, calendar date, recorded payment method, and recorded payment account / app all match another row in the same journal. No description has an exemption or a monthly frequency rule. Text comparisons ignore case and extra whitespace, including repeated spaces. Matching uses literal equality, so description characters such as `*` and `?` are not wildcards.

The shared workbook uses one generated duplicate-check formula at the top of column Q. It compares normalized text, exact numeric amounts, calendar dates, and recorded payment details in bulk. Kashlo extends its range when the journal grows and restores generated formula anchors after deleting the first entry. Leave generated check cells for Kashlo to maintain; transaction values, review decisions, and notes remain separate. Existing installations adopt this check when a journal first needs more space.

For older workbooks, a duplicate-policy migration updates only Q formulas and the Q1 explanation notes; copying app files alone does not migrate legacy worksheet checks. Existing review decisions and notes, amounts, payment history, and other validation checks remain unchanged. Previously accepted entries retain their decisions. An Okay action accepts the exact matching group; correction or deletion still requires the user's action, and other issues remain until corrected.


## Moving expenses and investments

Edit requests carry `sourceType` separately from the destination `type`. Older clients that omit `sourceType` keep same-journal corrections. Only Expense ↔ Investment moves are supported; Income stays in its journal. Preflight validates the source fingerprint and destination fields under the existing write lock before creating a request receipt. Moves use the shared append/capacity/mapping path, retain transaction notes, payment details, and review notes, reset the review decision, flush the complete destination, then recheck and delete the source with formula-anchor repair. Investment destinations have no expense group. Destination categories and accounts must be valid current choices; source historical-label exceptions do not cross journals.

Google Sheets does not provide an atomic operation across journals. If destination writing fails, the source remains. If source deletion fails, a destination copy may remain alongside the source. The started request receipt blocks replay; the error tells users to refresh and inspect the sheet before a new submission. Completed retries return the original destination without appending again.


## Bulk transaction corrections

`updateTransactions` accepts up to 500 fingerprinted entries and an explicit field patch. It validates workspace revision, every selected row, journal restrictions, and all changed values before recording the started write receipt. Unchecked fields, mappings, and review notes are preserved. Description patches require one journal and enforce cross-journal naming checks. When Category is unchecked, a formula-derived category is frozen to its recorded value before the description changes; explicitly selected categories replace it. Other formulas remain intact. Compatible consecutive cells are written together; changed transactions return to Pending review. Text uses rich-text writes to prevent formula execution. Completed requests replay their saved result. If a write fails partway through, earlier writes may remain and the started receipt blocks replay; users must refresh and inspect the results before starting a new edit.

## Background transaction saves

Transaction creation/correction/deletion, Manage mutations, automatic schedules, Review decisions, and group/month status changes capture deeply immutable payloads and workspace revisions in the same FIFO queue. Dialog submissions close only their own form without setting the global busy flag. Browser mutations are serialized; reads remain independent. Each submission has its own request ID and status. Successful saves refresh the snapshot incrementally, consolidating reads when more entries are waiting. Background completion never closes or clears a newer entry form. Confirmed records alone appear in journal totals; the queue is not optimistic transaction data.

On failure, `getSubmissionStatus` authorizes the owner and checks the workspace and receipt under the script lock without writing. A completed receipt confirms a lost response. An absent receipt permits correction of a rejected new-entry draft with the same request ID; other failed actions retain submitted details and permit explicit identical retries or correction through a fresh app action. A started receipt remains uncertain and cannot replay. If status cannot be checked, the UI permits only an explicit retry of the identical payload, keeping its request ID; it never retries automatically. Workspace settings cannot be changed through the UI until unconfirmed queue entries are resolved or dismissed. Existing server authorization, validation, locks, and receipts still enforce every write.

Queue details live in memory only, not local/session storage. A `beforeunload` warning covers pending or failed entries where supported, but mobile termination and browser crashes cannot be intercepted reliably. The visible panel asks users to keep the tab open. Saved notices expire; unconfirmed entries stay for review until corrected, confirmed, or explicitly dismissed. Dismissing a notice has no effect on the workbook.


## Unique saved descriptions

New reusable descriptions and description renames are checked across the other journal lookup lists under the write lock, using trimmed, case-insensitive names. Category names can still be reused. Existing mappings are not migrated automatically. Corrections and journal moves may retain their recorded description; a move does not create a second saved mapping when another journal already owns that name. Client payloads cannot opt out of this check.


## Review presentation

Review uses server-provided `duplicateGroup` identifiers to draw separate matching groups, including accepted members as comparison context. Visual grouping preserves the flagged snapshot's action indexes and note IDs. Only pending duplicate candidates offer deletion, and a lone loaded member offers no duplicate deletion. Missing/invalid details show correction guidance instead of Okay or duplicate deletion. Bulk Okay changes only exact pending duplicate groups; standalone correction decisions and notes remain untouched. Monthly completeness and expense group review sit side by side when space allows, and stack on narrow screens.


## Expense group review status

The additive **Expense Group Status** sheet stores literal **Expense group** and **Status** columns. The initial snapshot uses existing journal tags to initialize missing group records once. New groups start Not started; successful transaction appends, moves, or changed group assignments activate them. Status does not reset after deletion. Only an explicit Review action completes or reopens a group. Renames retain status and removals clear it.

`setGroupStatus` uses workspace authorization, a write lock, request receipts, and an expected previous status. Completed destinations are rejected in transaction, bulk, and schedule validation; an existing transaction may retain its own completed group when corrected. Reports and transaction filters continue to include all groups.


Queued commands never guess a replacement row or rewrite fingerprints after earlier edits/deletions. A later command whose source changed is rejected by existing server validation and remains in the queue for review. Pending group/month statuses project the latest queued intent, while journal totals use confirmed snapshots. Background refresh preserves open dialogs, current view/search/scroll, and still-valid transaction selections. The queue is session memory only; it is not an offline or durable job service.


## New transaction form preferences

The owner-only workspace record stores three boolean `transactionFormOptions`: `payments`, `groups`, and `notes`, defaulting to true for existing installations. `saveTransactionFormOptions` uses workspace authorization, validation before writing, the shared lock, and request receipts. It changes no workbook cells or workspace revision; Profile saves retain it. The client projects queued preferences for the next new form, captures the options when opening a draft, and sends updates through the background queue.

Hidden new-entry fields stay blank: payment defaults and group-dashboard preselection are skipped. Notes visibility also gates the calculator notes action after every calculation and at activation. Historical edits and rejected queued drafts expose all original fields. Automatic entries, bulk updates, reports, and journal records do not change when a preference is disabled.


### Saved description selection

New-entry description selection searches saved mappings across journals, retaining the current journal when legacy copies have ambiguous names. Applying a choice fills journal, category, saved amounts, and optional payment defaults. Cancel retains the draft and returns native dialog focus to its trigger. Required description validation focuses the visible picker trigger. The server independently requires a saved match for `addTransaction`, using case-insensitive, trimmed matching and writing the saved description text. Existing rows are not rewritten by deployment. Other validation, fingerprints, locks, and request receipt protections still apply.


## Overview activity lists

Overview uses the selected month and descending transaction date/row order to show five recent transactions, then three per visible recorded payment method. Only methods with matching records are shown, including custom methods and the Not recorded group. The same record may appear in both summaries. Activity tables disable selection and edit/delete controls. Per-method tables omit the method column; Cash and Not recorded omit account/app too, including the associated disclosure targets. Overview summary cards replace the former monthly checkpoints. Scoped cell IDs, disclosure state, and row keys keep repeated records independent during incremental refreshes; scoped expansion keys retain fingerprint validation.


## Desktop sidebar

The desktop sidebar can collapse to an 80px icon rail using the same navigation buttons, current-page state, sheet link, and profile control. Button labels and titles remain available when visible text is hidden. The toggle is keyboard accessible and exposes its expanded state. A non-sensitive localStorage boolean remembers the preference; unavailable or blocked storage falls back to an expanded sidebar. Collapse styles apply only above the mobile breakpoint, so the existing mobile drawer retains its text, focus handling, and popover behavior.


## Automatic entry recurrence

Schedules use `repeatEvery` (integer 1–120) and `repeatUnit` (`weeks` or `months`). The Automatic Entries sheet appends **Repeat every** and **Repeat unit** in columns M:N, followed by optional **End date** in O, when a schedule is saved; older 12-column sheets and blank recurrence cells retain monthly behavior. Weekly dates advance by exact multiples of seven UTC calendar days; month-based dates clamp the original day independently in each target month, avoiding drift after February. Generation continues across years up to today or the optional inclusive end date, retaining the 24-occurrence catch-up limit per refresh. Annual leap-day schedules clamp independently and return to 29 February in leap years.

Occurrence receipts now use schedule ID plus full scheduled date, allowing multiple payments in a month. Legacy month receipts are matched by their stored scheduled date, including native Sheet dates, without rewriting or deleting receipts. A legacy receipt with an unreadable date conservatively blocks that month. Existing Started receipts still block replay. Schedule writes keep Active set to No until all fields, including recurrence, are written and flushed. Removing a generated transaction never resets its receipt. No time trigger or actual payment transfer is introduced.


## Multi-year workbook upgrade

`ensureMultiYearWorkbook_` runs under the existing script lock and uses a per-workbook private Script Properties marker. It validates the prepared layout and rejects ambiguous duplicate journals/reports before mutation. Populated workbooks get one `Spreadsheet.copy` backup under the existing spreadsheets scope before schema writes. Partial upgrades keep their backup reference and original month decisions so retries resume without duplicating data. Blank templates do not need a backup. There is one Month Review table keyed by Year/Month, rather than twelve cells reused each year. Existing financial rows, payment fields, review decisions/notes, mappings, groups, schedules, and occurrence receipts are preserved.

Known legacy tabs are renamed to shared names. Dashboard B3 remains a native month/year selector, A12:A23 derive its year, and F12:F23 use bounded lookups into Month Review. Journal date validation accepts 1900–9999; generated date/duplicate arrays cover prepared capacity. Report formulas retain date-based SUMIFS criteria and replace fixed DATE year arguments, preserving quoted user text. Ordinary refreshes do not rerun this formula migration. No additional permissions or runtime dependencies are introduced.

`getData({year})` validates the requested year before processing schedules. Optional `reportingYears` in private workspace settings is a nonempty, deduplicated list of 1–100 years from 1900–9999. Report pickers show only this list after it is saved. The initial report uses the workbook-time-zone current year when listed, or the latest listed year; stale requests for removed years use that same fallback. Older settings without this preference discover the current year and years containing transactions, without adding speculative future years. Profile pre-fills those discovered years for the owner to save. Hiding a year never deletes records or changes schedules. One batched read per journal supplies year discovery, lifetime group aggregates and December comparison totals; only selected-year records receive fingerprints/review payloads and reach the browser. Undated records remain visible for correction. The source journals and row identities are shared, so edits can move a date to another year without moving sheet rows. The UI resets year-specific filters and selection on a year change. Month-status mutations capture their year in immutable queued payloads, and completion callbacks cannot overwrite another year's visible status. Saved settings and Manage data remain global.

## Gmail import implementation

The manifest enables Gmail API v1 as an Apps Script Advanced Service and requests `gmail.readonly` plus `script.scriptapp` for the daily trigger. For a default Apps Script Cloud project, declaring the Advanced Service enables its API automatically. If using a standard Cloud project, [enable the Gmail API in that project](https://developers.google.com/apps-script/guides/services/advanced). No external parsing service, Gmail modification scope, attachment download or additional npm runtime dependency is used. Publishing a central Gmail-enabled app is a different deployment model and may require Google's verification of restricted scopes; this feature retains private user deployments.

Owner-scoped Script Properties store explicit alert sources and bounded scan cursors. One workbook-level **Gmail Imports** table stores permanent message receipts and minimal extracted fields. A Started receipt is flushed before journal writes; an uncertain receipt is never automatically replayed. Imported and dismissed messages also remain suppressed. The existing transaction request receipts and workspace revisions protect issue correction. Existing journal matches are conservatively sent to Review. Only supported authenticated, unambiguous, same-currency debit formats matching a saved description are automatically written. Review issues from all years are returned in batches of 100; normal imported journal entries follow the selected reporting year.

The scheduled trigger checks its saved trigger ID and current owner configuration. Scans are serialized with other workbook writes, bounded to 20 messages, and use a fixed timestamp window with pagination and a two-day overlap for completed scans. A failed page does not advance its cursor. A changed source configuration restarts from its configured received date; permanent receipts prevent repeats. Journal matching is indexed once per scan rather than rereading all journals for every email.

Tests use synthetic MIME messages, fictional sender/account values and intercepted Gmail/trigger calls. Never paste actual email bodies into fixtures or logs. To verify real authorization and scheduling, use a private deployment and explicitly enable a source; the automated suites never connect to Gmail or a workbook. See [Gmail scopes](https://developers.google.com/workspace/gmail/api/auth/scopes), [message listing](https://developers.google.com/workspace/gmail/api/reference/rest/v1/users.messages/list), and [clock trigger timing](https://developers.google.com/apps-script/reference/script/clock-trigger-builder).

Gmail activation checks both requested scopes using `ScriptApp.getAuthorizationInfo` and verifies scheduling API access during read-only preparation, before the retry receipt becomes Started. `getGmailAuthorization` is an owner-only, read-only RPC that provides Google’s authorization URL. The browser only accepts HTTPS authorization links on accounts.google.com or script.google.com and never opens consent automatically. Missing consent retains the form and announces the next step. Disabled source configuration needs neither Gmail nor trigger access; disabling a previously enabled schedule remains effective even when revoked consent prevents obsolete trigger cleanup. Google may retain an old authorization display name independently of already delivered security emails.

Gmail source account/app labels are optional. Validate the payment method against saved methods; validate an account/app only when nonempty. The scanner accepts blank labels and writes a blank payment detail without guessing a UPI app. Sources match email sender, suffix and channel regardless of their display mapping. Source editing preserves its server-validated ID so receipt references survive; version checks reject stale edits and duplicate IDs or matching keys. Editing changes future imports without rewriting recorded transactions or permanent message receipts.

Gmail scans write a Started summary to a single **Automation Logs** table before Gmail API access. Completion batches email outcomes before updating the summary. Failures preserve partial counts and use fixed explanations rather than raw API errors. Retention trims complete run groups before starting a run, removing runs older than 60 days, including interrupted executions; it never trims permanent Gmail Imports receipts. Logs contain message IDs, received timestamps, extracted merchant labels and outcomes, not bodies or attachments. Text is written as rich text to prevent formula interpretation. `getAutomationLogs` is an owner-only read RPC, paginated at 20 runs, loaded only on demand; it never initializes a missing sheet or starts an import. Automation logs is a separate navigation page below Manage. The UI guards responses against changed workspaces and shows unknown counts for unfinished runs.

Optional account metadata uses columns D–G of the existing Payment Methods sheet (account kind, card type, suffix, billing day), initialized only when saving details. Header and unrelated-data checks prevent overwriting custom columns. Snapshot reads batch headers and records once and reuse the result for options and metadata. Suffixes are exactly four digits and written as literal text; credit billing days accept 1–31. Validation runs before request receipts start, legacy payloads preserve metadata, and account editing checks the previously loaded metadata for stale writes. Removing the account removes its metadata row. Gmail source selection can prefill suffix/channel but never changes sender, enables imports, or silently rewrites an existing source.

Interactive content stays static across view renders; the former whole-panel Web Animations transform/opacity entrance and unused view class were removed. On a live embedded Comet page, the content was visible but absent from keyboard/accessibility interaction; collapsing the sidebar restored it without a reload or sheet write. This isolates a rendering/layout symptom, not a proven underlying browser trigger. Removing optional panel motion is a minimal mitigation, not a claim that emulation reproduces the hardware/browser failure. Browser coverage cycles dashboard tabs, keyboard activation, Manage search, and native dialog dismissal inside the Apps Script-style iframe without a recovery resize.

Gmail MIME bodies normalize optional base64url padding and folded whitespace before Apps Script decoding. Malformed encoding and decoder-format exceptions become issue-only receipts with no extracted amount; other alerts in the batch continue. Sender authentication runs first. Service/quota failures still stop the page without advancing its cursor. Scan failures bypass transaction request-receipt lookup because scan writes use per-email receipts; the failure dialog warns about partial results and offers an explicit Continue scan action. Tests use a strict mock decoder rather than Node’s permissive base64url conversion and exercise malformed MIME, continuation, and repeated imports without real Gmail access.

Manual Gmail ranges use validated ISO calendar dates with a broad UTC query and exact received-date filtering in the workbook time zone. Their fixed window and page token live under `manual` in the existing private scan state; daily progress is preserved. Both paths reuse permanent message receipts. Explicit Review retries fetch one Issue message, update its receipt in place, and preserve scan checkpoints. Started/Imported/Ignored receipts cannot retry; an existing Gmail journal marker also blocks a second append even if a receipt is inconsistent. Each retry is logged. Advanced Service signed/unsigned byte arrays are validated and converted directly to UTF-8; REST base64url strings retain padding normalization and strict validation. Tests use only fictional messages.

Gmail/schedule reconciliation uses exact canonical description, journal, amount, anchored occurrence date and compatible payment labels. Unknown merchant labels require an explicit saved-description choice before manual reconciliation. The existing Automatic Entry Runs table adds an optional fourth column, Gmail message ID, after checking existing headers/data. Gmail and occurrence receipts are persisted before a combined journal write; interrupted combinations cannot replay either source. Existing scheduled rows retain recorded values and acceptance, while new combined rows use schedule defaults and Gmail provenance. The same commit path handles automatic scans and manual Gmail issue completion. The first line of the review marker remains the Gmail ID; subsequent lines identify the occurrence and both sources. No historical duplicate rows are deleted or retroactively merged.

Bond-interest receipts use a field-labelled parser after sender authentication, independent of provider addresses and account labels. It validates one net-credit clause, issuer, payout date, gross amount and tax, with exact cent arithmetic. Interest sources have channel `interest`, an empty suffix and an explicitly validated Income mapping. A removed mapping is never inferred from a merchant name. Income payment columns stay empty; dynamic issuer/tax/destination notes retain context. Repeated messages use the existing receipt and transaction checks. Fixtures are fictional and UI tests intercept every RPC.
