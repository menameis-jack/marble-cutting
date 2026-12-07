# RMF Marble Cutting Tools

Designed & Developed by Thady Juinio © 2026. All rights reserved. Licensed software: copying, resale or
distribution without written permission is not permitted.

| Page | Who uses it |
|---|---|
| `index.html` — **Marble Cutting List Prep** | Office (PIN): cutting lists, slab layouts, PDF, Production Monitor, **Users & keys** |
| `maker.html` — **Marble TXT Maker** | Staff with a key: make the list, the PDF, and send it to the cutter monitor |
| `list.html` — **Marble Cutting List** | TXT makers / office: import Excel, CSV, Word, PDF or notes, elevation drawings PDF, slab estimate, send to the cutter monitor |
| `report.html` — **Cutting Report** | Cutting team with a key, on their phone: submit balance / completed pieces |
| `Code.gs` — online store | Google Apps Script behind the Google Sheet (template: PIN and secret are placeholders) |

## How access works

* Every page opens with a lock screen. Each person types a **personal key** (`RMF-XXXX`), which the office
  makes in Marble Cutting List Prep ▸ 📊 Monitor ▸ **👥 Users & keys**.
* A key works on **one device only**. A copied key on another phone is refused; the office can **Reset device**,
  switch a key **Off**, or delete it.
* The apps are stored encrypted and only open after a key check. They keep working offline for 7 days, then
  need the internet once to check the key again.
* Everything sent (lists, cut reports) is logged in the Google Sheet under the person's own name.

## Install on a phone or computer

* **Android (Chrome):** open the page ▸ ⋮ menu ▸ **Install app** (or *Add to Home screen*).
* **iPhone (Safari):** open the page ▸ Share ▸ **Add to Home Screen**.
* **Windows / Mac (Chrome or Edge):** open the page ▸ the **Install** icon in the address bar.

## Changing the online store

Edit the script in the Google Sheet (Extensions ▸ Apps Script), then **Deploy ▸ Manage deployments ▸ ✏ ▸
Version: New version ▸ Deploy**. The web app address stays the same.
