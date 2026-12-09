# Publishing SheetSpeed on the Google Workspace Marketplace

This guide takes SheetSpeed from this repository to a public listing on the
[Google Workspace Marketplace](https://workspace.google.com/marketplace). Steps 1 to 3 are done once
per Google account; the rest once per add-on. Google's reference:
[Publish an add-on](https://developers.google.com/workspace/add-ons/how-tos/publish-add-on-overview),
[Configure the Marketplace SDK](https://developers.google.com/workspace/marketplace/enable-configure-sdk),
[Create a store listing](https://developers.google.com/workspace/marketplace/create-listing).

**OAuth verification needed:** yes, sensitive-scope verification (free; Google asks for a demo video and it typically takes up to about 10 days).
Check the classification Google shows for each scope on the consent screen's Data Access page; it is authoritative.

## 1. Prepare your computer (once)

1. Install [Node.js](https://nodejs.org) 22 or later and [Git](https://git-scm.com).
2. Turn on the Apps Script API for your Google account: <https://script.google.com/home/usersettings>.
3. In this folder: `npm install`, then `npm run deploy -- login` (opens a browser to sign in).

## 2. Website and domain (once for all add-ons)

The listing needs a homepage, privacy policy, terms of service and support URL. They are already
written for SheetSpeed and served by GitHub Pages:

| Page | URL |
|---|---|
| Homepage | https://primus-izzy.github.io/SheetSpeed/ |
| Privacy policy | https://primus-izzy.github.io/SheetSpeed/privacy.html |
| Terms of service | https://primus-izzy.github.io/SheetSpeed/terms.html |
| Support | https://github.com/Primus-Izzy/SheetSpeed/issues |

They are published from the `Primus-Izzy.github.io` repository (Settings > Pages > Deploy from
branch `main`, folder `/`). For the OAuth consent screen, Google must see that you own the domain:
in [Google Search Console](https://search.google.com/search-console) add the URL-prefix property
`https://primus-izzy.github.io/`, choose *HTML file* verification, and put the downloaded file in `publish/site-extra/` of
the GSheet-Addons repository (the website is rebuilt from that repository each time it is published,
so a file committed straight to `Primus-Izzy.github.io` would be removed). Once the website has been
published again with the file, press Verify. One verification covers all add-ons.

## 3. Create the Apps Script project

```bash
npm run deploy -- setup
npm run deploy -- push
```

`setup` creates a standalone Apps Script project called "SheetSpeed" and writes `.clasp.json`
(keep it; it is ignored by git). To try the add-on before publishing: `npm run deploy -- open`, then
in the Apps Script editor **Deploy > Test deployments > Install**, open any spreadsheet and use
**Extensions > SheetSpeed**.

## 4. Google Cloud project

1. In the [Google Cloud console](https://console.cloud.google.com/projectcreate) create a project
   named `sheetspeed`. Note its **project number** (Dashboard).
   Publishing needs this *standard* project; the default one Apps Script creates cannot be used.
2. In the Apps Script editor: **Project Settings > Google Cloud Platform (GCP) Project > Change
   project**, paste the project number, and confirm.

## 5. OAuth consent screen (Google Auth Platform)

In the Cloud console open **Google Auth Platform** (formerly *OAuth consent screen*):

- **Branding**: App name `SheetSpeed` (50 characters max, must not contain "Google"); user support
  email; app logo `docs/assets/logo-120.png`; app homepage, privacy policy and terms links from the
  table above; authorized domain `primus-izzy.github.io`; developer contact email.
- **Audience**: User type **External**, then **Publish app** so the status is *In production* (an app
  left in *Testing* or set to *Internal* is a common rejection reason).
- **Data access**: add exactly these scopes (the same list as `src/appsscript.json`):

| Scope | What users see | Justification to paste |
|---|---|---|
| `https://www.googleapis.com/auth/script.container.ui` | Display and run third-party web content in prompts and sidebars inside Google applications | Shows the Extensions > SheetSpeed menu, the sidebar and the result dialogs. |
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | View and manage the spreadsheet you use the add-on in | Reads the structure, formulas, formatting rules and sizes of the spreadsheet being audited, writes the report sheet and applies the fixes the user confirms, only in that spreadsheet. |

- **Verification**: submit the app for verification. Record a short screen video (unlisted YouTube
  link) that shows installing SheetSpeed, the consent screen with the scopes above, and each feature
  that uses them.
  You can configure the Marketplace listing while verification is pending, but cannot publish until
  it is approved.

## 6. Google Workspace Marketplace SDK

1. **APIs & Services > Library**: enable **Google Workspace Marketplace SDK**.
2. Create a version to publish:
   ```bash
   npm run deploy -- release "SheetSpeed 1.1.0"
   ```
   It prints the **Script ID** and **version number**.
3. Marketplace SDK > **App Configuration**:
   - App visibility: **Public**. This choice is permanent.
   - Installation settings: Individual + Admin install.
   - App integration: **Google Workspace add-on > Editor add-on > Sheets add-on**: enter the Script
     ID and the version number.
   - OAuth scopes: the same scopes as in step 5.
   - Developer information: name, website `https://primus-izzy.github.io/SheetSpeed/`, email.
4. Marketplace SDK > **Store Listing**:

| Field | Value |
|---|---|
| App name | SheetSpeed |
| Short description (200 characters max) | Audit a spreadsheet for slow formulas, circular references, empty rows and columns and the 10 million cell limit, get a score and steps to fix, and trim empty grid automatically. |
| Detailed description | the `description` text in `marketplace.json` (copy below) |
| Category | Utilities |
| Application icon 128x128 | `docs/assets/icon-128.png` |
| Application icon 32x32 | `docs/assets/icon-32.png` |
| Card banner 220x140 | `docs/assets/banner-220x140.png` |
| Screenshots (1280x800) | `docs/assets/screenshot-1.png`; add real screenshots from your own spreadsheets too |
| Terms of service URL | https://primus-izzy.github.io/SheetSpeed/terms.html |
| Privacy policy URL | https://primus-izzy.github.io/SheetSpeed/privacy.html |
| Support URL | https://github.com/Primus-Izzy/SheetSpeed/issues |

Detailed description to paste:

```text
SheetSpeed audits the spreadsheet you are working in and tells you what is likely to make it slow. You get a performance score, a list of issues sorted by severity, and recommendations with concrete steps.

The audit looks at size (large data areas, empty rows and columns beyond your data, and how close the file is to Google's 10 million cell limit), formulas (volatile functions such as NOW, TODAY and INDIRECT, IMPORTRANGE and other external imports, exact-match lookups, ARRAYFORMULA repeated in many cells, very large numbers of formulas, and formulas that refer to their own cell) and structure (conditional formatting rules, protected ranges, data validation, sheet and named-range counts).

Quick Scan gives an instant size check of the spreadsheet plus the formula counts and issues of the sheet you are on, and the Formula Analyzer summarizes every formula in the file, including the exact cells that create circular references.

The Fixes tab can delete the empty rows and columns around the data of a sheet and clear formatting outside the data, after a confirmation that states exactly what will change. A report sheet with the score, issues, recommendations and sheet sizes can be generated at any time.

SheetSpeed works only on the current spreadsheet, stores nothing but the report you ask for, and sends no data outside Google.

Features:
- Performance score with issues sorted by severity
- Checks for the 10 million cell limit and empty rows and columns beyond the data
- Volatile functions, external imports, exact-match lookups and repeated ARRAYFORMULAs
- Accurate detection of formulas that refer to their own cell, with the cells listed
- Conditional formatting, protected ranges, data validation, sheet and named-range checks
- Quick Scan: spreadsheet size check plus formula counts and issues of the active sheet
- Formula Analyzer for the whole spreadsheet
- Recommendations with step-by-step instructions, merged per problem
- Automatic fixes: trim empty rows and columns, clear formatting outside the data
- Performance report sheet with issues, recommendations and sheet sizes
- Apps Script Tips: general advice (SheetSpeed cannot read your script)
- Never clears a sheet of yours: a report is only replaced when SheetSpeed wrote it

How to use:
1. Open Extensions > SheetSpeed > Open SheetSpeed.
2. Click Run Complete Audit to see the score and the number of issues.
3. Read each issue on the Issues tab and the recommended steps on the Fixes tab.
4. On the Fixes tab, pick a sheet and click Apply Selected Fixes to trim empty rows and columns.
5. Use Quick Scan for a size check and the active sheet's formula counts, or Analyze Formulas Only for the formula details.
6. Click Generate Report to write the SheetSpeed Report sheet (it never replaces a sheet of yours with the same name).
7. From the menu, Quick Performance Audit and Formula Analyzer show the results in a dialog.

SheetSpeed is free and open source: https://github.com/Primus-Izzy/SheetSpeed
```

5. Press **Publish**. Google reviews the listing (and the OAuth verification if needed) and emails
   you the result.

## 7. Releasing updates

```bash
npm test && npm run test:ui
npm run deploy -- release "What changed"
```

Then change the version number on the Marketplace SDK **App Configuration** page and save. Do not
create a new *deployment* for updates; editor add-ons are published by version number.
