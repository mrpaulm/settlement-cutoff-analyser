---
name: settlement-cutoff-analyser
description: Analyse a customer's securities trade data (a CSV, tab-delimited, XML or Excel file, or text pasted into the chat) against the Settlement Cut Off Times workbook and return an exact copy of the file with extra columns giving (1) the settlement cut-off time converted to the customer's local time zone and (2) the hours difference between the customer's local cut-off and the market's own cut-off. Use whenever the user mentions settlement cut-offs, cut-off times, DVP/FOP deadlines, CSD or depository deadlines (CREST, T2S, DTC, Euroclear, CHESS, JASDEC and so on), converting settlement deadlines to a client's time zone, or uploads or pastes trade data and wants cut-off information added, even if they do not say "skill" or name the workbook.
---

# Settlement cut-off analyser

Takes a customer's trade data and returns the same data, unchanged, with cut-off columns added on the right. The calculation is done by a script, not by hand, because the result must be repeatable, must match the workbook exactly, and must be callable from outside Claude (see `references/external_integration.md`).

## What the customer must provide

**Trade data is mandatory**: a file, or text pasted into the chat. If neither has been supplied, ask for it before doing anything else.

- **Accepted formats:** CSV, tab-delimited (TSV/TXT), XML, Excel (`.xlsx` or `.xlsm`), or pasted text. Old Excel formats (`.xls`, `.xlsb`) and anything else (PDF, images, Word) are not accepted: ask the customer to re-save as `.xlsx` or CSV. The data comes back in the form it arrived in (Excel in, Excel out; XML in, XML out; pasted text in, pasted text out).
- **Clearly labelled data:** a header row (CSV/TSV/Excel/pasted text) or named elements/attributes (XML). In Excel the header can sit below a title block (the script looks in the first 30 rows, and uses the first sheet that has one; `--sheet` picks a sheet). Unlabelled data gets misread, so if the labels are missing or cryptic, ask the customer what each column is rather than guessing.
- **Required fields:** the securities market (e.g. `Market`: CREST, DTC, T2S...) and the customer's time zone (e.g. `Time Zone`: "London", "Tokyo", "America/New_York", "UTC+1").
- **Strongly recommended:** settlement type (`DVP`/`FOP`, also RVP, DFOP, RFOP) and settlement currency. Several markets have different cut-offs by type or currency (Euroclear Bank, SIX SIS, SGX CDP), so without these some rows cannot be resolved.

Column names do not have to match exactly; `scripts/add_cutoff_columns.py` recognises common synonyms (see `references/matching_rules.md`).

## The reference workbook

`assets/Settlement_Cut_Off_Times.xlsx` is the single source of truth: cut-off times per market and event, market UTC offsets, customer time-zone UTC offsets, and a Sources sheet with a confidence rating. The script reads it at run time and never hard-codes a time, so the owner can edit it freely.

- If the user uploads a newer or edited workbook, use it with `--reference <path>` and say so. Otherwise use the bundled copy.
- The script needs these sheets and headings: `Cut Off Times` (Securities Market, Market Event, Cut-Off (Market Local)), `Time Zones` (Time Zone Definition, Example Locations, UTC Offset), `Markets` (Securities Market, Market UTC Offset, Operator), and optionally `Sources` (Securities Market, Market Event, Confidence). New markets need a row on `Markets`; new zones need a row on `Time Zones`.
- Offsets are **standard (winter) time**, as the workbook's Notes sheet states. Clock changes fall on different dates in different regions, so during daylight-saving periods some results can be an hour out. Say this to the user when the trade dates fall in such a period, and offer `--offset-override` (below).

## Workflow

1. **Confirm the trade data** has arrived in an accepted form (see above). Note the path. If the data was pasted, follow "Pasted text" below first.
2. **Run the script** (work in a scratch folder, write the result to `/mnt/user-data/outputs/`):
   ```bash
   python scripts/add_cutoff_columns.py --input /mnt/user-data/uploads/<file> \
       --output /mnt/user-data/outputs/<name>_with_cutoffs.<same extension>
   ```
   Requires Python 3.8+ and `openpyxl`. It prints a JSON summary and exits 0 (file produced) or 2 (could not process; the JSON `error` says why).
3. **Read the JSON summary.** On exit 2, relay the error plainly and ask for what is missing (labels, a different format). If it could not identify a column, ask which column is which and re-run with `--market-col`, `--tz-col`, `--type-col`, `--currency-col`.
4. **Deal with flagged rows.** Rows that could not be calculated keep their original data, leave the new columns blank, and explain why in `Cutoff_Status`. Never fill them with a guess; a wrong deadline in a settlements context is worse than a blank. Ask the user how to resolve them, then re-run:
   - ambiguous event (e.g. KSD exchange trades vs OTC bonds): `--event-choice "KSD:DVP=DVP Cutoff (OTC bonds)"`
   - missing settlement type on every row: `--default-type DVP` (only if the user confirms)
   - ambiguous time zone such as `CST` or `IST`: ask for a city or UTC offset
5. **Present the file**, then give a short summary (see below).

## Pasted text

When the user pastes rows into the chat instead of attaching a file:

1. Save exactly what they pasted into a scratch file (for example `/home/claude/pasted_trades.txt`), changing nothing. Text copied from Excel is tab-delimited, which the script detects automatically; comma, semicolon and pipe-delimited text also work. The pasted text must include the header row.
2. If it is a Markdown table or columns aligned with spaces, convert it to tab-delimited without altering any value, and tell the user you did so.
3. Run the script on the scratch file as usual.
4. Reply with the result as text in a code block so it can be pasted straight back into Excel (tab-delimited stays tab-delimited), and also save the output file. If there are more than about 30 rows, show only the first few in the chat and rely on the file.

## Output

The returned data has the same format, row order, encoding, line endings, delimiter and original values as the input. For CSV/TSV/TXT the original text of each line is kept byte-for-byte and the new values are appended; for XML each record gets new child elements and comments are kept; for Excel the original cells, formulas, number formats and styling are untouched, the new columns sit to the right of the last labelled column (header styled to match), and the hours difference is a real number. The original file is never modified, and Excel features the script cannot carry over (charts, pivot tables, some images) may be lost from the copy, so say so if the workbook appears to contain them. Six columns are added (names are made unique if the file already uses them):

| Column | Meaning |
|---|---|
| `Cutoff_Time_Customer_Local` | The market's cut-off converted to the customer's time zone, 24h `HH:MM`. **(requested column 1)** |
| `Cutoff_Hours_Difference` | Signed hours: customer's UTC offset minus the market's UTC offset. +9 means the customer's clock is 9 hours ahead of the market's, so the cut-off reads 9 hours later on their clock. **(requested column 2)** |
| `Cutoff_Day_vs_Market` | `Same`, `Next` or `Previous`: which calendar day the local time falls on relative to the market's date. Needed because e.g. CREST 15:45 is 00:45 *the next day* in Tokyo. |
| `Cutoff_Market_Event_Used` | Which workbook event was applied and its market-local time, so the customer can check it. |
| `Cutoff_Confidence` | High / Medium / Low from the Sources sheet. |
| `Cutoff_Status` | `OK`, `OK - WARNING: ...`, or `NOT CALCULATED: <reason>`. |

The local time is calculated exactly as the workbook's own "Your Time" and "Day" formulas do (checked against all 735 rows).

## Summary to give the user

Keep it short: how many rows were calculated, how many were not and why (group identical reasons), how many rows rest on Low-confidence sources (the workbook says these are undated BIS figures to verify with the depository), any warnings, which workbook was used, and the standard-time caveat if relevant. Also remind them that these are depository-level times and the customer's own custodian or broker will have earlier internal deadlines (stated on the workbook's Notes sheet).

## Daylight saving

If the user wants live daylight-time results, pass offsets for both sides, because changing only one produces a wrong difference. Example for a summer trade between Sydney and CREST: `--offset-override "Sydney=11" --offset-override "CHESS=11" --offset-override "London=1" --offset-override "CREST=1"`. Names are matched against the workbook's market names and time-zone names or example locations. The alternative is to edit the offsets in the workbook itself. A customer time zone given as a daylight label (BST, CEST, EDT...) produces a warning rather than a silent adjustment, because the workbook offsets would otherwise be mixed with real-world ones.

## Calling this from other applications (e.g. Excel)

The skill itself is instructions for Claude, so an external application cannot invoke it directly. The script that does the work can be called by anything that can run a command, and `references/external_integration.md` explains the options and includes a VBA example. If the user asks whether it can be called from Excel, read that file and answer from it, including what has not been verified.
