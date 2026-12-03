# Marble Cutting List Prep

Designed & Developed by Thady Juinio © 2026

| Page | Who uses it |
|---|---|
| `index.html` — **Marble Cutting List Prep** | Office: cutting lists, slab layouts, PDF, Production Monitor |
| `report.html` — **Cutting Report** | Cutting team, on their phone: submit balance / completed pieces |
| `Code.gs` — online store | Paste into Google Apps Script once (see below) |

## One-time setup of the online store (about 5 minutes)

1. Open <https://sheets.new> with the office Google account. Name the sheet **Marble Cutting Monitor**.
2. **Extensions ▸ Apps Script.** Delete what is there, paste the whole of `Code.gs`, change `PIN` on line 11, press 💾 Save.
3. **Deploy ▸ New deployment ▸** ⚙ **Web app**. Execute as: **Me**. Who has access: **Anyone**. Press **Deploy**, allow access, copy the **Web app URL** (ends with `/exec`).
4. Open Marble Cutting List Prep ▸ **📊 Monitor** ▸ **🌐 Online monitor**. Paste the URL and the PIN, press **Save & test connection** (🟢 online).
5. Press **📲 Copy link for cutting team** and send that link to the cutting team once.

The Google Sheet shows every project (total, cut, balance) and a **Log** tab with every report.
Changing `Code.gs` later: **Deploy ▸ Manage deployments ▸ ✏ ▸ Version: New version**, so the URL stays the same.
