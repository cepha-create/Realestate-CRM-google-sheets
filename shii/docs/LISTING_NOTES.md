# Listing Notes - Honest claims and limitations

Short list of claims the product can honestly make (and things we must NOT claim).

## What we CAN say
- Reads a home inspection PDF from Google Drive and uses AI to produce a
  structured summary, major defects with severity, a low/high repair cost range,
  recommended next steps, and a draft client email.
- Works on Google Sheets with Gemini (free tier available from Google AI Studio;
  limits and pricing change) and optionally OpenAI (paid key).
- Costs are roughly cents per report on paid keys; free-tier Gemini has limits
  and may vary.
- Runs entirely inside the buyer's own copy of the sheet - no external server we
  control, no private data sent to us.
- Repair estimates are labeled as estimates, never as professional repair quotes.

## What we must NOT claim
- No "free OpenAI key."
- No guarantee that AI output is accurate; it can be wrong and should be verified.
- Not a professional inspection, engineering conclusion, or repair estimate.
- Does not guarantee diagnosis of every issue in the document.
- Free tiers may use input data to improve provider products; confidential
  documents need a paid key.

## Security / privacy positioning
- API key is stored privately via Google script properties, never in a cell.
- Documents are sent to the selected AI provider (Gemini or OpenAI) for analysis.