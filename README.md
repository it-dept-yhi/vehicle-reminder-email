# Microsoft List expiry reminders

This Google Apps Script reads a Microsoft List and sends Gmail reminders to each
person in `Person-in-Charge` exactly 30, 21, 14 and 7 calendar days before the
configured due-date field (`DueDate` for the supplied flow), using Singapore
time. It checks all pages of the list and skips rows whose status is `Removed`.
Email labels are `FIRST` at 30 days, `SECOND` at 21 days, and `FINAL` at 14 and
7 days. Each row generates one email: `PersonInCharge`, `AdditionalPIC1`, and
`AdditionalPIC2` are To recipients; `AdditionalPIC3` through `AdditionalPIC6`
are Cc recipients. The message includes the primary assignee's display name,
category, vehicle title and number, formatted due date, and a link to the
configured list view.
The first reminder uses a polite prompt; later reminders ask for immediate action.
For testing, actual deliveries are temporarily redirected to the configured test
recipient; list To/Cc routing is commented out in `EmailAdapter.gs`.

## Set up

1. Create a project at [Google Apps Script](https://script.google.com/) and add
   each `.gs` file and both HTML templates in this folder to the project,
   preserving the file names. Apps Script loads the script files into the same
   project, so no imports are needed. The HTML file is rendered as the email
   body; the sender also includes a plain-text fallback.
   Under **Libraries**, add the
   [OAuth2 for Apps Script](https://github.com/googleworkspace/apps-script-oauth2)
   library with script ID
   `1B7FSrk5Zi6L1rSxxTDgDEUsPzlukDsi4KGuTMorsTQHhGBzBkMun4iDF`.
   Select the latest version and identifier `OAuth2`.

### File layout

- `Config.gs` — `AppConfig`
- `SharePointClient.gs` — `SharePointClient`
- `ExpiryListItem.gs` — `ExpiryListItem`
- `EmailAdapter.gs` — `EmailAdapter`
- `ReminderStateStore.gs` — `ReminderStateStore`
- `ReminderService.gs` — `ReminderService`
- `Main.gs` — Apps Script entry points and dependency wiring
- `FirstReminderEmail.html` — FIRST reminder email body
- `SubsequentReminderEmail.html` — SECOND and FINAL reminder email body

Each class lives in its own script file. Apps Script combines the `.gs` files
within the project, so the classes can refer to each other without imports.
2. Register a single-tenant app in Microsoft Entra ID. Add a **Web** redirect URI
   `https://script.google.com/macros/d/SCRIPT_ID/usercallback`, replacing
   `SCRIPT_ID` with the Apps Script project's ID from Project Settings. Create
   a client secret. Under API permissions, add **SharePoint > Delegated
   permissions > AllSites.Read** and grant consent as required by your tenant.
   The Microsoft account used to sign in must also have read access to the list.
   This delegated permission permits reading all SharePoint site collections
   accessible to that account, not just this list.
3. Configure values at the top of `Config.gs` in `HARDCODED_CONFIG`, or add
   them as Apps Script **Project Settings > Script properties**. A non-empty
   hardcoded value takes precedence over its Script Property; leave it blank to
   use the property. Keep `CLIENT_SECRET` only in Script Properties, never in
   source code.

   | Property | Value |
   | --- | --- |
   | `TENANT_ID` | Microsoft Entra tenant/directory ID |
   | `CLIENT_ID` | Application/client ID |
   | `CLIENT_SECRET` | Required Script Property: client secret **value**, not its ID |
   | `SITE_URL` | SharePoint site URL, e.g. `https://yourtenant.sharepoint.com/sites/vehicles` |
   | `LIST_ID` | List GUID, without braces |
   | `EXPIRY_FIELD` | Internal name of the date column; use `DueDate` for the supplied flow |
   | `PERSON_FIELD` | Internal name of the multiple-person column; use `PersonInCharge` if applicable |
   | `VEHICLE_FIELD` | Internal name of the vehicle number column |
   | `CATEGORY_FIELD` | Internal name of the category column; use `Category` if applicable |
   | `STATUS_FIELD` | Internal name of the status column; use `Status` if applicable |
   | `LIST_URL` | HTTPS URL of the Microsoft List view used in the reminder email |
   | `TEST_RECIPIENT` | Temporary destination for all reminder messages |

   These are internal field names, not necessarily the displayed column names.
   Find them in List settings by opening each relevant column and checking the
   `Field` parameter in the URL (URL-decode it), or using the SharePoint fields
   API. Set `LIST_URL` to the Microsoft List URL you provided.
   Find the list GUID in List settings, in the `List` URL parameter; URL-decode
   it and remove braces. Do not guess the internal names.
4. Run `authorizeMicrosoft` in the Apps Script editor. Grant Google permissions,
   open the Microsoft authorization URL in the execution log, and sign in.
   Use the same Google account for authorization, testing, and the trigger.
5. Run `previewReminders` and inspect **Executions** for the intended
   recipients and expiry dates. This sends no emails. Create test list items
   for each of the four dates, including one with multiple people.
6. Once the preview is correct, run `sendReminders` manually to test. Under
   **Triggers**, create one time-driven trigger for `sendReminders`, daily at
   a suitable morning hour with time zone `Asia/Singapore`. Apps Script picks
   a time within the selected hour; it is not exact.

## Operational notes

- The expiry column should be a SharePoint Date or Date and Time column. Dates
  are interpreted in Singapore time; check the preview, especially if the
  SharePoint site's time zone differs. Blank expiry dates are skipped.
- Only items exactly on a reminder day are sent. A failed or missed daily run
  is not automatically caught up on a later day. Monitor Apps Script
  **Executions** and trigger failure notifications; expired/revoked Microsoft
  access, an expired client secret, missing recipient emails, quota limits,
  or SharePoint errors require attention.
- Re-running on the same day skips recipients already recorded as sent for an
  item and expiry date. The record is saved immediately after Gmail accepts the
  send; a failure between sending and saving can still cause a duplicate.
  Changing the expiry date or recipient creates a new reminder. Old daily
  records are removed on the next non-preview run. Script Properties and Apps
  Script execution and Gmail sending quotas limit the size of a run.
- Each list row sends one message to its To recipients and Cc recipients. The
  signed-in Google account is the sender. Review recipients before enabling the
  trigger.
- Restrict project editor access: editors can access the client secret and
  change the automation. Do not commit credentials to source control. The
  Microsoft OAuth token is stored in the trigger owner's user properties.
  Rotate the secret before it expires and reauthorize when needed.
