# Writing to the password-protected rota (Power Automate + Office Script)

The portal cannot set a sheet password through Microsoft Graph, so the unlock → write → lock cycle runs inside Excel, in an Office Script that holds the password.
**Never put the password in this repo or in chat.** It lives only in the script, in your own OneDrive.

## 1. Office Script (Excel → Automate → New script, save as `PortalRotaWrite`)

```ts
function main(workbook: ExcelScript.Workbook, sheet: string, address: string, value: string, mark: boolean) {
  const PASSWORD = "TYPE-THE-SHEET-PASSWORD-HERE"; // only you ever see this
  const ws = workbook.getWorksheet(sheet);
  if (!ws) throw new Error("Tab not found: " + sheet);
  const prot = ws.getProtection();
  const wasProtected = prot.getProtected();
  const options = prot.getOptions(); // keep the same lock options as today
  if (wasProtected) prot.unprotect(PASSWORD);
  try {
    const cell = ws.getRange(address);
    cell.setValue(value);
    if (mark) cell.getFormat().getFill().setColor("#FFF2CC");
  } finally {
    if (wasProtected) prot.protect(options, PASSWORD);
  }
}
```

## 2. Power Automate flow (needs the premium "When an HTTP request is received" trigger)
1. Trigger: **When an HTTP request is received**, body schema:
   `{"type":"object","properties":{"sheet":{"type":"string"},"address":{"type":"string"},"value":{"type":"string"},"mark":{"type":"boolean"}}}`
2. (Optional) Condition: header `x-api-key` equals the key you also put in Vercel as `ROTA_FLOW_KEY`.
3. Action: **Excel Online (Business) → Run script**. Location/Document library/File = the rota workbook, Script = `PortalRotaWrite`, parameters from the trigger body (`sheet`, `address`, `value`, `mark`).
4. Action: **Response**, status 200.
5. Save, copy the trigger URL.

## 3. Vercel environment variables (Project → Settings → Environment Variables)
- `ROTA_FLOW_URL` = the trigger URL
- `ROTA_FLOW_KEY` = the key from step 2 (optional)

Redeploy. From then on approved swaps and schedule edits go through the flow; if it fails, the swap still shows on the portal and "Retry" is available as before.
