# Outlook Mail Table → Excel Logger (Power Automate + Office Script)

A reusable low-code pattern: when emails with a **table in the body** arrive in Outlook, log every row
into an Excel workbook automatically, with **one sheet per sender** and new rows appended below with the
received date.

Works for any recurring, table-based email: status updates, stock reports, order lists, timesheets,
survey replies and so on. You only choose the **subject keyword** to watch for.

> Personal learning project. All names and data below are made-up samples.

## The problem

- The same kind of email arrives again and again, each with a small table.
- Finding them means searching the inbox and filtering by date by hand.
- There is no single place to see the history per sender.

## How it works

```
New email in Outlook ──► Subject contains <keyword>? ──► Run Office Script on MailLog.xlsx
                                                            │
                                                            ├─ read the <table> rows from the mail body
                                                            ├─ find (or create) the sender's sheet
                                                            └─ append rows with the received date
```

## Flow steps (Power Automate)

| # | Action | Settings |
|---|--------|----------|
| 1 | **When a new email arrives (V3)** – Office 365 Outlook | Folder: Inbox · Subject filter: your keyword (e.g. `Stock Update`) · Include attachments: No |
| 2 | **Run script** – Excel Online (Business) | File: `MailLog.xlsx` (OneDrive/SharePoint) · Script: `LogMailTable` |
| | ↳ `sender` | `From` |
| | ↳ `receivedOn` | `formatDateTime(triggerOutputs()?['body/receivedDateTime'], 'yyyy-MM-dd')` |
| | ↳ `htmlBody` | `Body` |
| 3 | *(optional)* **Condition** | If the script returns `0` rows, send yourself a notification to check that mail manually |

## Office Script – `LogMailTable`

Save this in Excel (Automate tab → New Script) and pick it in the **Run script** action.

```typescript
function main(
  workbook: ExcelScript.Workbook,
  sender: string,
  receivedOn: string,
  htmlBody: string
): number {
  // 1. Read table rows (<td> cells only, so header <th> rows are skipped)
  const rows: string[][] = [];
  const trs = htmlBody.match(/<tr[\s\S]*?<\/tr>/gi) || [];
  for (const tr of trs) {
    const cells = (tr.match(/<td[\s\S]*?<\/td>/gi) || []).map(td =>
      td.replace(/<[^>]+>/g, "").replace(/&nbsp;/g, " ").trim()
    );
    if (cells.length > 0) rows.push(cells);
  }
  if (rows.length === 0) return 0;

  // 2. One sheet per sender (Excel sheet names: max 31 chars, no \ / ? * [ ] :)
  const sheetName = sender.replace(/[\\\/\?\*\[\]:]/g, "").substring(0, 31);
  let sheet = workbook.getWorksheet(sheetName);
  if (!sheet) {
    sheet = workbook.addWorksheet(sheetName);
  }

  // 3. Append below the last used row, with the received date in column A
  const used = sheet.getUsedRange();
  const startRow = used ? used.getRowIndex() + used.getRowCount() : 0;
  const width = Math.max(...rows.map(r => r.length));
  const data: string[][] = rows.map(r => {
    const padded: string[] = [...r];
    while (padded.length < width) padded.push("");
    return [receivedOn, ...padded];
  });
  sheet.getRangeByIndexes(startRow, 0, data.length, width + 1).setValues(data);
  return data.length;
}
```

## Sample

**Incoming email** – Subject: `Stock Update – Store 12`

| Item | Category | Qty | Location |
|------|----------|-----|----------|
| Notebook A5 | Stationery | 120 | Shelf B2 |
| Water bottle 1L | Kitchen | 45 | Shelf D1 |

**Result in `MailLog.xlsx`** → sheet `store12@example.com`

| Received On | Item | Category | Qty | Location |
|-------------|------|----------|-----|----------|
| 2026-11-28 | Notebook A5 | Stationery | 120 | Shelf B2 |
| 2026-11-28 | Water bottle 1L | Kitchen | 45 | Shelf D1 |

## Why this pattern

- **No manual filtering** – each sender's history is already in its own sheet.
- **Easy to report on** – the workbook can feed a Power BI report (append all sheets in Power Query).
- **Low-code** – one trigger, one action, one script.

## Ideas to extend

- Add an approval step (Approvals connector) before logging.
- Write to one Excel table or a SharePoint list instead of separate sheets, for easier reporting.
- Build a Power BI dashboard on top: totals by sender, category and month.

---

Built by [Jayaprakash Trivedi](https://github.com/jayaprakashrtrivedi-bot) · Power BI & Power Automate
