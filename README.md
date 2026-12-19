Settlement cut-off analyser

Takes a customer's trade data and returns the same data, unchanged, with cut-off columns added on the right. 
The calculation is done by a script, not by hand, because the result must be repeatable, must match the workbook 
exactly, and must be callable from outside Claude (see references/external_integration.md).

What the customer must provide

Trade data is mandatory: a file, or text pasted into the chat. If neither has been supplied, ask for it before 
doing anything else.

Accepted formats: CSV, tab-delimited (TSV/TXT), XML, Excel (.xlsx or .xlsm), or pasted text. Old Excel formats 
(.xls, .xlsb) and anything else (PDF, images, Word) are not accepted: ask the customer to re-save as .xlsx or CSV. 
The data comes back in the form it arrived in (Excel in, Excel out; XML in, XML out; pasted text in, pasted text out).
Clearly labelled data: a header row (CSV/TSV/Excel/pasted text) or named elements/attributes (XML). In Excel the 
header can sit below a title block (the script looks in the first 30 rows, and uses the first sheet that 
has one; --sheet picks a sheet). Unlabelled data gets misread, so if the labels are missing or 
cryptic, ask the customer what each column is rather than guessing.

Required fields: the securities market (e.g. Market: CREST, DTC, T2S...) and the customer's time zone (e.g. Time 
Zone: "London", "Tokyo", "America/New_York", "UTC+1").

Strongly recommended: settlement type (DVP/FOP, also RVP, DFOP, RFOP) and settlement currency. Several 
markets have different cut-offs by type or currency (Euroclear Bank, SIX SIS, SGX CDP), so without these some 
rows cannot be resolved.

Column names do not have to match exactly; scripts/add_cutoff_columns.py recognises common synonyms (see 
references/matching_rules.md).
