# Excel Data Connector Pack — Install Guide
**Version 1.0.0** | BabTech | Support: babtech.io

---

## What You're Installing

5 VBA modules that let Excel talk directly to:
- **Airtable** (read records, create records)
- **Any REST API** (GET, POST, custom headers)
- **JSON files & URLs** (import, parse, display)
- **Webhooks** (Zapier, Make, n8n, Slack)
- **Auto-refresh scheduler** (keep data live on a timer)

No plugins. No add-ins. Pure VBA that runs in any Excel 2016+.

---

## System Requirements

| Requirement | Minimum |
|-------------|---------|
| Excel version | 2016 or later (Windows) |
| OS | Windows 7+ (macOS has limited XMLHTTP support) |
| Internet | Required for API calls |
| Skills needed | Basic Excel — no VBA experience needed |

---

## Step 1: Open the VBA Editor

1. Open Excel
2. Press **Alt + F11** to open the VBA Editor
3. You'll see a window with a "Project" panel on the left

---

## Step 2: Enable the MSXML Reference

This is required for all internet calls.

1. In the VBA Editor, go to **Tools → References**
2. Scroll down and check **"Microsoft XML, v6.0"**
3. Click **OK**

> If you don't see "Microsoft XML, v6.0", try "Microsoft XML, v3.0" instead.

---

## Step 3: Import the Macro Files

For each `.bas` file in the `macros/` folder:

1. In the VBA Editor, go to **File → Import File**
2. Browse to the `macros/` folder
3. Select `01_AirtableConnector.bas` → click **Open**
4. Repeat for all 5 files:
   - `01_AirtableConnector.bas`
   - `02_RestApiConnector.bas`
   - `03_JsonImporter.bas`
   - `04_WebhookSender.bas`
   - `05_AutoRefreshScheduler.bas`

After importing, you should see all 5 modules in the Project panel.

---

## Step 4: Save as Macro-Enabled Workbook

1. Press **Ctrl + S** (or File → Save As)
2. In "Save as type", choose **Excel Macro-Enabled Workbook (*.xlsm)**
3. Save

> ⚠️ If you save as .xlsx, macros will be stripped. Always use .xlsm.

---

## Step 5: Run Your First Macro

### Option A — Quick Test (no config needed)
1. Press **Alt + F8** to open the Macro dialog
2. Select `FetchRestApi` → click **Run**
3. Enter this test URL: `https://jsonplaceholder.typicode.com/todos?_limit=10`
4. Leave auth blank, use sheet name `Test_Output`
5. You'll see 10 rows of sample data appear in a new sheet

### Option B — Airtable Connection
See the **Airtable Quick Start** section below.

### Option C — Import a local JSON file
1. Press **Alt + F8**
2. Select `ImportJsonFromFile` → click **Run**
3. Pick one of the sample files from the `examples/` folder

---

## Airtable Quick Start

### Get Your API Key
1. Go to [airtable.com/create/tokens](https://airtable.com/create/tokens)
2. Create a Personal Access Token
3. Grant `data.records:read` and `data.records:write` scopes
4. Copy the token (starts with `pat...`)

### Get Your Base ID
1. Open your Airtable base in the browser
2. Look at the URL: `https://airtable.com/appXXXXXXXXXXXXXX/...`
3. The `appXXXXXXXXXXXXXX` part is your Base ID

### Option A — Config Sheet (recommended)
1. Press **Alt + F8** → Run `CreateWebhookConfigSheet` (creates a config template)
2. Or manually create a sheet named **"Config"** with:

| Row | Column A | Column B |
|-----|----------|----------|
| 1 | Setting | Value |
| 2 | API Key | `pat...your token...` |
| 3 | Base ID | `appXXXXXXXXXXXXXX` |
| 4 | Table Name | `Contacts` (your table name) |

3. Press **Alt + F8** → Run `FetchAirtableRecords`
4. Data loads into a sheet called **"Airtable_Data"**

### Option B — Direct code
Open the VBA Editor, go to the Immediate Window (**Ctrl+G**), and type:
```
Call SetAirtableConfig("pat...", "appXXX", "Contacts")
Call FetchAirtableRecords
```

---

## Webhook Quick Start (Zapier / Make / n8n)

1. Press **Alt + F8** → Run `CreateWebhookConfigSheet`
2. The macro creates a **"Webhook_Config"** sheet
3. Fill in your webhook URL from Zapier/Make/n8n
4. Put your data in a sheet (e.g., Sheet1)
5. Press **Alt + F8** → Run `SendTableToWebhook`
6. All rows get sent to your webhook as JSON

### Test First
Always run `TestWebhook` before sending real data — it sends a test ping so you can verify your Zap/scenario is live.

---

## Auto-Refresh Setup

1. Press **Alt + F8** → Run `CreateSchedulerSheet`
2. Fill in the **"Refresh_Sources"** sheet:
   - Source Name: any label (e.g., "CRM Data")
   - URL: your API endpoint
   - Auth Token: bearer token if needed
   - Output Sheet: where to write data (e.g., "CRM_Data")
   - Interval (min): how often to refresh (e.g., 15 = every 15 minutes)
3. Press **Alt + F8** → Run `StartAutoRefresh`
4. Excel will refresh each source on schedule, logging to **"Refresh_Log"**

> ⚠️ Excel must stay open for auto-refresh to work. The scheduler pauses when the workbook is closed and resumes on next run of `StartAutoRefresh`.

---

## All Available Macros

| Module | Macro | What It Does |
|--------|-------|-------------|
| AirtableConnector | `FetchAirtableRecords` | Pull all records from your Airtable table |
| AirtableConnector | `PushRowToAirtable` | Create a new Airtable record from selected row |
| AirtableConnector | `SetAirtableConfig` | Set API key/base/table at runtime |
| RestApiConnector | `FetchRestApi` | GET any REST endpoint → sheet |
| RestApiConnector | `PostToRestApi` | POST JSON to any endpoint |
| RestApiConnector | `BuildQueryUrl` | Build URL with params from a sheet |
| JsonImporter | `ImportJsonFromFile` | Import a local .json file |
| JsonImporter | `ImportJsonFromUrl` | Import JSON from a URL |
| JsonImporter | `ImportJsonFromClipboard` | Paste JSON from clipboard |
| JsonImporter | `RefreshJsonFromUrl` | Re-fetch all sources from JSON_Sources sheet |
| WebhookSender | `CreateWebhookConfigSheet` | Create config template |
| WebhookSender | `SendSelectedRowToWebhook` | Send one row as JSON |
| WebhookSender | `SendTableToWebhook` | Send entire table |
| WebhookSender | `TestWebhook` | Send a test ping |
| AutoRefreshScheduler | `CreateSchedulerSheet` | Create scheduler config sheet |
| AutoRefreshScheduler | `StartAutoRefresh` | Begin scheduled refresh |
| AutoRefreshScheduler | `StopAutoRefresh` | Stop scheduled refresh |
| AutoRefreshScheduler | `RefreshAllNow` | Force refresh all sources now |
| AutoRefreshScheduler | `RefreshStatus` | Check if scheduler is running |

---

## Troubleshooting

**"Automation error" or "Object required"**
→ Check that you enabled the Microsoft XML reference (Step 2).

**Empty response from API**
→ Test the URL in your browser first. Check your API key is valid.

**"Macro not found"**
→ Make sure you imported all 5 .bas files and saved as .xlsm.

**Airtable says "INVALID_PERMISSIONS"**
→ Your Personal Access Token needs `data.records:read` scope. Recreate it.

**Webhook not receiving data**
→ Run `TestWebhook` first. Check your Zap/scenario is turned on.

**Scheduler stops after Excel restart**
→ This is expected. Run `StartAutoRefresh` again, or add it to the workbook's `Workbook_Open` event:
```vba
Private Sub Workbook_Open()
    Call StartAutoRefresh
End Sub
```

---

## Support

Questions? Issues? Email: support@babtech.io

---

*Built by BabTech. No code needed to get started.*
