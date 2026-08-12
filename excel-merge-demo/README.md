# Project-sheet merge — proof of concept

A small demo of using a script to consolidate a project's Excel sheets into one
**master** — and to catch mistakes automatically while doing it.

**All data in here is fake.** The device tags, panels, and numbers are made up
to show the idea without any real project on them.

## The problem it targets

Right now an IO list, a load calc, and a heat calc live in separate Excel files
that get maintained by hand. Keeping any kind of "master" in sync means
copy-pasting every time one of them changes — the kind of thing that ends up as
a recurring task nobody enjoys.

## The approach

The separate sheets stay the **source of truth** — you keep editing those. The
master is **regenerated** from them by running one script, the same way EPLAN
regenerates a report: you don't hand-edit the report, you fix the source and
re-run. If someone edits the master directly, the next run overwrites it — by
design. That's the one rule that keeps the whole thing trustworthy.

## What's in the folder

```
project_sheets/        <- the "source of truth" sheets (edit these)
   io_list.xlsx
   load_calc.xlsx
   heat_calc.xlsx
merge_project.py       <- the tool
make_sample_data.py    <- how the fake sheets were generated (fyi)
generated/             <- output; rebuilt every run, never hand-edited
   master.xlsx         <- example output, so you can see it without running anything
   master.csv          <- same data as flat CSV (see "Why not just Excel" below)
```

Open `generated/master.xlsx` first — it shows what you get:

- **Master** — one row per device, attributes merged from all three sheets.
- **IO Points** — the consolidated IO list.
- **Panel Summary** — total current, total heat, and IO count per panel, as
  **live Excel formulas** (SUMIF/COUNTIF), so you can click any total and trace
  what fed it. The math isn't hidden inside the script.
- **Validation** — problems the script found (see below).

## What it catches

Running it on the sample data flags, on its own:

- a **duplicate IO address** — `%Q0.0` on PANEL-B assigned to two devices, and
- three devices that appear in the IO list but have **no load-calc entry**.

It also flags a device listed under two different panels. This is the real
payoff: a person merging by eye would have to hunt for these; the script finds
them every run.

## Running it yourself

```
python3 -m venv .venv
.venv\Scripts\activate            # Windows   (Mac/Linux: source .venv/bin/activate)
pip install pandas openpyxl
python merge_project.py project_sheets generated/master.xlsx
```

It reads **every** `.xlsx` in `project_sheets/`, so adding another discipline
later (a cable schedule, a BOM) is just dropping its file in — no code change,
as long as it has a `Device Tag` column to join on.

## Why not just make a master in Excel?

Because the same run also writes `master.csv`. Anything that ingests CSV or XML
— EPLAN, a label printer, a database — can be fed **directly** from this
pipeline instead of a person exporting by hand. The Excel master is for people;
the CSV/XML is for tools. Swapping the CSV writer for an XML writer is a small
change, and then the pipeline feeds EPLAN with no manual step in between.

## What this is not (yet)

This is a proof of concept, not a finished tool. For real use it would need the
actual column names and units from our templates, agreed validation rules, and
a home in version control so the team owns it rather than one person. The point
here is just to show the pattern is real and the payoff is concrete.
