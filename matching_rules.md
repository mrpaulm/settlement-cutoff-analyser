# Matching rules used by add_cutoff_columns.py

Read this when a row is flagged and you need to explain why, or when the user asks what the script will recognise.

## Column recognition (header names, case/punctuation ignored)

| Role | Recognised names (first match wins) |
|---|---|
| Market (required) | Market, Securities Market, Settlement Market, CSD, Depository, Settlement Location, Place of Settlement, PSET, Settlement System, Settlement Venue |
| Time zone (required) | Time Zone, Timezone, Customer Time Zone, Client Time Zone, Local Time Zone, TZ, Customer Location, Location, UTC Offset |
| Settlement type (recommended) | Settlement Type, Settlement Method, DVP/FOP, Delivery Type, Instruction Type, Payment Type, Settlement Event, Market Event, Event |
| Currency (recommended) | Currency, Settlement Currency, CCY |

For Excel, the header row is the first row (within the top 30) of a sheet that contains a recognisable market and time-zone column; cells above it are left alone and blank rows are skipped. Formulas in the customer's cells are read using their saved values, so a workbook that was never opened and saved in Excel (no stored results) can read as blank cells.

For XML, the repeating element that holds the trade fields is found automatically (override with `--xml-record-tag`); fields may be child elements or attributes.

## Markets

Matched on the workbook's market name, the operator name on the `Markets` sheet, and a short alias list in the script (DTCC, Euroclear UK, ASX, HKSCC, CDP...). Anything else is flagged with the closest known names. Country alone is not enough, because several countries have more than one depository (e.g. Japan: JASDEC and BOJ-NET).

## Settlement type and event

- Text containing FOP or "free" is FOP. DVP, RVP, "against payment", "versus payment" is DVP.
- The workbook event is chosen by type: DVP finds events starting "DVP", FOP finds those starting "FOP".
- Markets that publish only a "Same-Day Close" (Fedwire, Indeval, B3, SELIC, STRATE, EDAA...) use it for either type.
- Where several events remain, currency narrows them using the currency codes in the event name, e.g. `DVP Cutoff (USD/CAD/MXN)`. A currency with no matching event (e.g. JPY on Euroclear Bank) is flagged, not approximated.
- Events qualified by something other than currency (KSD "exchange trades" vs "OTC bonds") cannot be chosen from the file; ask the user and use `--event-choice`.
- With no settlement type, a market with exactly one event is used; otherwise the row is flagged as ambiguous.

## Time zones (customer)

Resolved in this order:
1. A workbook zone name or example location (`London`, `Tokyo Seoul`, `New York`, `Paris`).
2. A UTC offset: `UTC+1`, `GMT-5`, `+05:30`. Used as given, even if it matches no workbook zone.
3. Ambiguous abbreviations are flagged: CST, IST, AST, and bare PT/ET/CT.
4. Common abbreviations: UTC, GMT, CET, EET, EST, PST, JST, HKT, SGT, AEST, NZST... Daylight labels (BST, CEST, EDT, PDT, AEDT, NZDT) resolve to the same place but add a warning that the workbook offset is standard time.
5. IANA names (`America/New_York`) and other cities, via the city part of the name and a small alias list (Kolkata, Shanghai, Zurich, Toronto...).

## Calculation

```
local minutes = cut-off minutes + (customer UTC offset - market UTC offset) x 60
Day  = Next if >= 1440, Previous if < 0, else Same
Time = local minutes mod 1440
Hours difference = customer UTC offset - market UTC offset
```
This reproduces the workbook's Your Time and Day formulas exactly.
