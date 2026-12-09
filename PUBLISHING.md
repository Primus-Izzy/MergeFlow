# Publishing MergeFlow on the Google Workspace Marketplace

This guide takes MergeFlow from this repository to a public listing on the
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
written for MergeFlow and served by GitHub Pages:

| Page | URL |
|---|---|
| Homepage | https://primus-izzy.github.io/MergeFlow/ |
| Privacy policy | https://primus-izzy.github.io/MergeFlow/privacy.html |
| Terms of service | https://primus-izzy.github.io/MergeFlow/terms.html |
| Support | https://github.com/Primus-Izzy/MergeFlow/issues |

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

`setup` creates a standalone Apps Script project called "MergeFlow" and writes `.clasp.json`
(keep it; it is ignored by git). To try the add-on before publishing: `npm run deploy -- open`, then
in the Apps Script editor **Deploy > Test deployments > Install**, open any spreadsheet and use
**Extensions > MergeFlow**.

## 4. Google Cloud project

1. In the [Google Cloud console](https://console.cloud.google.com/projectcreate) create a project
   named `mergeflow`. Note its **project number** (Dashboard).
   Publishing needs this *standard* project; the default one Apps Script creates cannot be used.
2. In the Apps Script editor: **Project Settings > Google Cloud Platform (GCP) Project > Change
   project**, paste the project number, and confirm.

## 5. OAuth consent screen (Google Auth Platform)

In the Cloud console open **Google Auth Platform** (formerly *OAuth consent screen*):

- **Branding**: App name `MergeFlow` (50 characters max, must not contain "Google"); user support
  email; app logo `docs/assets/logo-120.png`; app homepage, privacy policy and terms links from the
  table above; authorized domain `primus-izzy.github.io`; developer contact email.
- **Audience**: User type **External**, then **Publish app** so the status is *In production* (an app
  left in *Testing* or set to *Internal* is a common rejection reason).
- **Data access**: add exactly these scopes (the same list as `src/appsscript.json`):

| Scope | What users see | Justification to paste |
|---|---|---|
| `https://www.googleapis.com/auth/spreadsheets` | View and manage your spreadsheets in Google Drive | Reads the sheets you choose and writes the result sheet (and a hidden undo sheet) in the spreadsheet where you use MergeFlow, and reads the other spreadsheet whose link you paste in Import. MergeFlow opens another spreadsheet only when you use Import, only reads it, and needs this scope because a narrower one cannot open a spreadsheet by its link. |
| `https://www.googleapis.com/auth/script.container.ui` | Display and run third-party web content in prompts and sidebars inside Google applications | Shows the MergeFlow menu, the Merge Center sidebar and the Settings and Help dialogs inside Google Sheets. |
| `https://www.googleapis.com/auth/userinfo.email` | See your primary Google Account email address | Records the email address of the person who ran each merge in the spreadsheet's merge history. |

- **Verification**: submit the app for verification. Record a short screen video (unlisted YouTube
  link) that shows installing MergeFlow, the consent screen with the scopes above, and each feature
  that uses them.
  You can configure the Marketplace listing while verification is pending, but cannot publish until
  it is approved.

## 6. Google Workspace Marketplace SDK

1. **APIs & Services > Library**: enable **Google Workspace Marketplace SDK**.
2. Create a version to publish:
   ```bash
   npm run deploy -- release "MergeFlow 1.1.0"
   ```
   It prints the **Script ID** and **version number**.
3. Marketplace SDK > **App Configuration**:
   - App visibility: **Public**. This choice is permanent.
   - Installation settings: Individual + Admin install.
   - App integration: **Google Workspace add-on > Editor add-on > Sheets add-on**: enter the Script
     ID and the version number.
   - OAuth scopes: the same scopes as in step 5.
   - Developer information: name, website `https://primus-izzy.github.io/MergeFlow/`, email.
4. Marketplace SDK > **Store Listing**:

| Field | Value |
|---|---|
| App name | MergeFlow |
| Short description (200 characters max) | Combine data in Google Sheets: stack sheets with columns matched by name, join two sheets on a key, summarize groups or copy a sheet from another spreadsheet. Preview and undo. |
| Detailed description | the `description` text in `marketplace.json` (copy below) |
| Category | Utilities |
| Application icon 128x128 | `docs/assets/icon-128.png` |
| Application icon 32x32 | `docs/assets/icon-32.png` |
| Card banner 220x140 | `docs/assets/banner-220x140.png` |
| Screenshots (1280x800) | `docs/assets/screenshot-1.png`; add real screenshots from your own spreadsheets too |
| Terms of service URL | https://primus-izzy.github.io/MergeFlow/terms.html |
| Privacy policy URL | https://primus-izzy.github.io/MergeFlow/privacy.html |
| Support URL | https://github.com/Primus-Izzy/MergeFlow/issues |

Detailed description to paste:

```text
MergeFlow combines data from several sheets, or from another spreadsheet, into one result sheet. Everything happens in a sidebar under Extensions, and every operation has a preview of the first rows before anything is written.

Append stacks any number of sheets in the order you pick them. When row 1 holds column names, columns are matched by name, so the sheets may have their columns in a different order or extra columns. You can add a Source Sheet column, skip empty rows, and replace the result sheet or add the rows below the ones already there.

Join matches the rows of two sheets on a key column, like VLOOKUP or a database join: left, right, inner or full. Choose the columns to bring from the right sheet, whether a key that appears more than once uses its first match or gets a row for every match, whether keys must match exactly or may differ in case and spaces, and what happens when both sheets hold a different value in a column with the same name: keep the left value, the right value, whichever is filled in, both joined by a separator, or both in two columns.

Consolidate groups the rows of one or more sheets by the columns you choose and calculates the sum, average, count, minimum and maximum of value columns, with a row count per group. Values that are not numbers are left out and reported. Import copies the values of a sheet from another spreadsheet you can open, from its link.

Results are written as values to the sheet you name, never to a source sheet. Replacing a sheet that has data asks you to confirm, and every merge stores an undo point that gives the sheet its earlier contents back. Text such as 00123 or =A1 stays text, zeros are kept, and the merge history shows who did what and when. MergeFlow has no server: your data stays in your Google account.

Features:
- Append any number of sheets, with columns matched by name and an optional Source Sheet column
- Add appended or imported rows below an existing result sheet, or replace its contents
- Left, right, inner and full joins on a key column, like VLOOKUP
- Conflict rules for columns both sheets have: keep left, keep right, whichever is filled in, join both with a separator, or two columns
- Choose the columns to bring from the right sheet; first match or every match for duplicate keys
- Key matching that ignores case and extra spaces, or exact matching
- Consolidate with sum, average, count, minimum and maximum per group, across several sheets
- Import the values of a sheet from another spreadsheet by pasting its link
- Preview of the first rows, the row count and warnings for every operation before anything is written
- Confirmation before replacing a sheet that has data; source sheets are never changed
- Undo of the last merges (values and formulas of the result sheet), from the sidebar or the menu
- Text that looks like a number or formula stays text, zeros and FALSE are kept
- Merge history with who ran each merge, and settings for previews, history size and defaults
- Help with step-by-step instructions

How to use:
1. Open a spreadsheet and choose Extensions > MergeFlow > Open Merge Center.
2. Append: click the sheets to stack in order, enter the name of the result sheet, choose the options and click Preview Merge.
3. Join: choose the left sheet and its key column, the right sheet and its key column, the join type, the columns to bring and the conflict rule, then click Preview Join.
4. Consolidate: click the sheets, the columns to group by and the columns to summarize, tick the calculations and click Preview Consolidation.
5. Import: paste the link of another spreadsheet, click Load sheets, choose a sheet and click Preview Import.
6. Check the preview, then click Execute Append, Execute Join, Execute Consolidation or Import Data. If the result sheet already has data you are asked to confirm that it is replaced.
7. Click Undo this merge in the result box, use the History tab, or choose Extensions > MergeFlow > Undo Last Merge to give the result sheet its earlier contents back.
8. See past merges in the History tab, and change the preview size, history size and defaults in Extensions > MergeFlow > Settings.

MergeFlow is free and open source: https://github.com/Primus-Izzy/MergeFlow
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
