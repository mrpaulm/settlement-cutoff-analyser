# Settlement Cut-Off Analyser

A Claude skill that takes a customer's securities trade data, checks it against a Settlement Cut Off Times masterfile, and returns the same data, unchanged, with two columns added on the right:

1. **Local cut-off time**: the settlement cut-off converted to the customer's local time zone.
2. **Hours difference**: the difference in hours between the customer's local cut-off and the market's own cut-off.

The calculation is done by a script, not by hand, because the result must be repeatable, must match the workbook exactly, and must be callable from outside Claude (see [external_integration.md](references/external_integration.md)).

It is useful for DVP/FOP deadlines and for CSD or depository deadlines (CREST, T2S, DTC, Euroclear, CHESS, JASDEC and others) whenever you need to tell a client what a market deadline means in their own time zone.

## Install (Claude Code)

```
/plugin marketplace add mrpaulm/settlement-cutoff-analyser
/plugin install settlement-cutoff-analyser@settlement-cutoff-analyser
```

Check it installed with `/plugin list`.

## Install (Claude desktop app)

1. Go to the [Releases](../../releases) page.
2. Download `settlement-cutoff-analyser.skill` from the latest release.
3. Open it in the Claude desktop app and click **Save skill**.

## Usage

Upload your trade data (CSV, tab-delimited, XML or Excel) or paste it into the chat, then ask, for example:

> Add settlement cut-off times in each customer's local time zone to this trade file.

Claude returns a copy of your file with the two new columns added.

## What's in this repo

| Path | Purpose |
|------|---------|
| `SKILL.md` | The skill instructions Claude follows |
| `Settlement_Cut_Off_Times.xlsx` | The Settlement Cut Off Times masterfile |
| `add_cutoff_columns.py` | The script that adds the two columns |
| `matching_rules.md` | How trade rows are matched to masterfile entries |
| `external_integration.md` | Calling the script from outside Claude |
| `examples/` | Sample input and output files |
| `references/` | Supporting reference material |
| `scripts/` | Supporting scripts |
| `assets/` | Supporting assets |

## Notes

- Cut-off times change. Confirm them against the official CSD or depository sources before relying on the output.
- Replace `Settlement_Cut_Off_Times.xlsx` with your own up-to-date masterfile if you need different or newer times.

## Feedback

Found a bug or a wrong cut-off time? Please [open an issue](../../issues).
