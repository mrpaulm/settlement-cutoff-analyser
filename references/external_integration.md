# Calling the cut-off analysis from outside Claude (e.g. Excel)

## Short answer

A skill is a set of instructions that Claude follows, so Excel cannot "call the skill" itself. What can be called from anywhere is the script `scripts/add_cutoff_columns.py`, which does the whole calculation with no AI involved. Claude adds value around it (asking for missing labels, explaining flagged rows, summarising), but the numbers come from the script.

## What has and has not been verified

- Verified here: the script runs from a command line, reads CSV, TSV, XML, Excel (.xlsx/.xlsm) and pasted text saved as .txt, writes the same format back, prints a JSON summary, and returns exit code 0 (file produced) or 2 (could not process). Its calculation matches all 735 rows of the workbook formulas.
- Not verified: the VBA below has not been run in Excel. Whether Anthropic's Excel add-in or the Claude API can load this skill directly was not checked; confirm in Anthropic's documentation (docs.claude.com) before promising it.

## Options

1. **VBA macro (simplest, desktop Excel on Windows).** Needs Python 3.8+ and `openpyxl` on the machine, and the skill folder copied somewhere stable. The macro saves a copy of the workbook, runs the script on it, and opens the result. Example below.
2. **Power Automate Desktop, a scheduled task or a shell script.** Same command, no VBA. Good for a folder that trade files are dropped into.
3. **A small internal web service** (for Power Query `Web.Contents`, Office Scripts or other systems). Wrap the script's functions (`Reference`, `process_record`) in an HTTP endpoint and post the file to it. Best when many users or non-Windows clients need it and keeping one copy of the workbook matters.
4. **Claude itself.** Anthropic's Claude for Excel add-in, or the Claude API, can drive a workflow like this, but whether this skill can be attached there depends on the product version, so check first.

Whichever option is used, point `--reference` at the one shared copy of the workbook so everyone gets the same cut-off times when it is updated.

## Command line

```
python add_cutoff_columns.py --input trades.csv --output trades_with_cutoffs.csv ^
    --reference "\\server\share\Settlement_Cut_Off_Times.xlsx"
```
Other options: `--market-col`, `--tz-col`, `--type-col`, `--currency-col`, `--default-type`, `--offset-override NAME=HOURS`, `--event-choice "MARKET:TYPE=Event"`, `--xml-record-tag`. Parse stdout as JSON (`ok`, `rows`, `calculated`, `not_calculated`, `flagged`, `warnings`).

## VBA example (untested)

```vba
Sub AddSettlementCutoffs()
    Const PY As String = "python"
    Const SCRIPT As String = "C:\Tools\settlement-cutoff-analyser\scripts\add_cutoff_columns.py"
    Dim tmp As String, inFile As String, outFile As String, logFile As String
    tmp = Environ("TEMP") & "\"
    inFile = tmp & "trades_in.xlsx"
    outFile = tmp & "trades_with_cutoffs.xlsx"
    logFile = tmp & "cutoff_log.json"

    ' 1. Save a copy of the whole workbook (the script finds the header row on its own;
    '    add --sheet "Name" to the command below if the trades are not on the first usable sheet)
    ActiveWorkbook.SaveCopyAs inFile

    ' 2. Run the script (window hidden, wait for it to finish)
    Dim cmd As String, rc As Long
    cmd = "cmd /c """"" & PY & """ """ & SCRIPT & """ --input """ & inFile & _
          """ --output """ & outFile & """ > """ & logFile & """ 2>&1"""
    rc = CreateObject("WScript.Shell").Run(cmd, 0, True)

    ' 3. Show the result, or the reason it failed
    If rc = 0 Then
        Workbooks.Open outFile
    Else
        MsgBox "Cut-off analysis failed. See " & logFile, vbExclamation
    End If
End Sub
```
Because the script reads the .xlsx directly, nothing is re-exported through CSV, so dates and leading zeros are not altered. Save the workbook as .xlsx or .xlsm first (the macro above copies whatever format is open, so name the copy accordingly if the source is .xlsm).
