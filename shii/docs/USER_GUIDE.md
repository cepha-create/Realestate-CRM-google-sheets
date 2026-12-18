# Real Estate AI Document Analyzer - User Guide

This template reads a home inspection PDF from your Google Drive and uses AI to
fill in a summary, defects + maintenance, a low/high repair estimate, and a draft
email. This guide is for non-technical users.

## 1. Copy the sheet into your Google Drive

Duplicate the template into your own Drive (File > Make a copy). Only docs you
link are sent to the AI provider you choose.

## 2. Get an AI key

- **Gemini (recommended)**: aistudio.google.com > Get an API key (free tier).
- **OpenAI (optional)**: platform.openai.com > add credits > create an API key.

## 3. Authorize the script

The first time you use a menu item Google shows an "app isn't verified" screen.
That is normal for custom scripts. Click **Advanced -> Go to [name] (unsafe) ->
Allow**. It only reads the Drive file you link and sends it to the provider you
choose.

## 4. Set up (one time)

1. Open the sheet and open the **Real Estate AI** menu.
2. Choose **Repair Setup** to create the `AI Document Hub` and `Settings` tabs,
   add sample rows, and apply formatting/dropdowns.
3. Choose **Setup Wizard**: pick GEMINI or OPENAI, enter your **User Name**,
   your **region** (e.g. Ottawa, ON, Canada) and **currency** (e.g. CAD), then
   paste your API key. These control the estimate currency and the email sign-off.
4. Choose **Run Self Check** any time to verify everything is in place.

## 5. Prepare your PDF

1. Make sure the report is a PDF. For a Google Doc or Word file, export it to PDF
   (File > Download > PDF) and upload that.
2. Upload the PDF to Google Drive (the same Google account as this sheet).
3. Share so the sheet can read it ("Anyone with the link" or share with your
   account), then copy the share link.

## 6. Analyze a document

1. Go to the **AI Document Hub** tab and select a row (or several rows).
2. Paste the full Drive link into the **PDF Link (Google Drive)** cell as plain
   text (Ctrl+Shift+V).
   - If Sheets turns it into a smart chip, delete it and paste the full link as
     plain text, ignoring the chip offer.
3. Menu > Real Estate AI > **Analyze Selected Row**. Status does NOT need a
   value - Analyze works for any row with a readable link (blank, Ready, Done or
   Error). If the row already has results, you are asked whether to re-run.
   - **Analyze All Ready Rows** processes only blank/Ready rows with a link.
4. Results appear in two stages with live progress (Reading PDF... / Writing
   summary... / Drafting email... / Done). Stage-1 results (defects, maintenance,
   repair range, limitations) appear first; the email follows.

## 7. What to do when Status says "Error"

The Status cell only shows a short state. The **full explanation and the next
step** are in the **Error Details** column (e.g. "Can't open this file...", "No
API key saved..."). Technical details (HTTP status + provider message) are on a
second line there. Fix the cause (share the file, add the key, paste a plain-text
link, etc.) and run Analyze Selected Row again.

If a row shows **Done (email failed, see Error Details)**, stage 1 succeeded but
stage 2 (the email) did not. Use **Real Estate AI > Draft email for this row** to
retry just the email - your stage-1 results are kept.

## Troubleshooting FAQ

- **"Couldn't read the link in this cell"** - the cell is a smart chip or has no
  readable URL. Delete the chip / the cell, paste the full link as plain text
  with Ctrl+Shift+V, ignore the chip offer, then analyze again.
  [Screenshot placeholder: paste a screenshot of the chip cell and this message]
- **"This link isn't a PDF"** - export the file to PDF first, then re-link.
- **"Can't open this file"** - the PDF is not in your Drive, is in a different
  account, or is not shared with this sheet.
- **"No API key saved"** - run Setup Wizard.
- **"Rate limit"** - wait a minute, or enable billing in Google AI Studio
  (Gemini) / add credits (OpenAI).
- **Rows too tall?** Long cells are clipped; click a cell to read it all.
- **Renamed/deleted a tab or column?** Run Repair Setup / Restore Default Columns.

## Privacy

Documents are sent to the selected AI provider. Free tiers may use your data to
improve products, so a paid key is recommended for confidential documents. AI
output is an estimate, not a professional inspection or repair quote.