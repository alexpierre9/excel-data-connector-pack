# 🔌 Excel Data Connector Pack
**Connect Excel to Airtable, REST APIs, JSON, and Webhooks — in minutes.**

> No plugins. No subscriptions. 5 pure VBA macros that work in any Excel 2016+.

---

## What's Inside

| File | What It Does |
|------|-------------|
| `macros/01_AirtableConnector.bas` | Fetch & push data to/from Airtable |
| `macros/02_RestApiConnector.bas` | GET/POST any REST API |
| `macros/03_JsonImporter.bas` | Import JSON from file, URL, or clipboard |
| `macros/04_WebhookSender.bas` | Send sheet data to Zapier, Make, n8n, Slack |
| `macros/05_AutoRefreshScheduler.bas` | Schedule automatic data refreshes |
| `INSTALL-GUIDE.md` | Step-by-step setup (no VBA experience needed) |
| `examples/` | Sample JSON files to test with |

---

## Quick Start

1. Open Excel → Press **Alt+F11**
2. **Tools → References** → Check "Microsoft XML, v6.0"
3. **File → Import File** → import all 5 `.bas` files
4. Save as `.xlsm`
5. Press **Alt+F8** → pick a macro → run it

**Test in 30 seconds:**
Run `FetchRestApi` with URL `https://jsonplaceholder.typicode.com/todos?_limit=5`

---

## Macro Reference

### Airtable
- `FetchAirtableRecords` — pull all records into Excel
- `PushRowToAirtable` — create new record from selected row

### REST API  
- `FetchRestApi` — GET endpoint → sheet (prompts for URL if not passed)
- `PostToRestApi` — POST JSON to an endpoint

### JSON Import
- `ImportJsonFromFile` — pick a local .json file
- `ImportJsonFromUrl` — import from any URL
- `ImportJsonFromClipboard` — paste JSON directly

### Webhooks
- `CreateWebhookConfigSheet` — set up config (URL, auth, batch size)
- `SendTableToWebhook` — send entire table as JSON
- `TestWebhook` — send a test ping

### Auto-Refresh
- `CreateSchedulerSheet` — set up sources + intervals
- `StartAutoRefresh` — begin scheduled refresh loop
- `StopAutoRefresh` — pause the scheduler

---

## Compatibility

- ✅ Excel 2016, 2019, 2021, Microsoft 365 (Windows)
- ✅ No internet-blocked environments (uses MSXML2, built into Windows)
- ⚠️ macOS: limited support (MSXML2 not available on Mac Excel)

---

## License

Personal & commercial use allowed. Do not redistribute or resell the source files.

---

*Built by BabTech — babtech.io*
