#!/usr/bin/env python3
# =============================================================================
# merge_project.py  —  consolidate a folder of project Excel sheets into ONE
#                      master workbook, and catch mistakes along the way.
# =============================================================================
#
# THE IDEA (for anyone reading, no Python needed):
#
#   Today, an IO list, a load calc, and a heat calc live in separate Excel
#   files that people maintain by hand. Keeping a "master" in sync means
#   copy-pasting whenever any of them changes.
#
#   This script flips that around. The separate sheets stay the SOURCE OF
#   TRUTH — you edit those. The master is REGENERATED from them on demand,
#   the same way EPLAN regenerates a report: you don't hand-edit the report,
#   you fix the source and re-run. If someone edits the master directly, the
#   next run overwrites it — that's on purpose.
#
#   Because a script reads every sheet at once, it can also do things a person
#   doing it by eye would miss or dread: flag two devices sharing one IO
#   address, flag a device that has IO but no load-calc entry, and roll up
#   total current and heat per panel automatically.
#
#   The sources here happen to be Excel, but the same script can just as easily
#   spit out CSV or XML for EPLAN to import — see write_csv() near the bottom.
#
# HOW TO RUN IT:
#
#   1) one-time setup:
#        python3 -m venv .venv
#        .venv\Scripts\activate        (Windows)   OR   source .venv/bin/activate  (Mac/Linux)
#        pip install pandas openpyxl
#
#   2) run it (points at the folder of source sheets, names the output):
#        python merge_project.py project_sheets generated/master.xlsx
#
#   It reads EVERY .xlsx in the folder, so adding a new discipline later
#   (say a cable schedule) just means dropping its sheet in — no code change,
#   as long as it has a "Device Tag" column to join on.
# =============================================================================

import sys, os, glob
import pandas as pd                       # "Excel engine": a DataFrame ≈ a worksheet in memory

KEY = "Device Tag"                         # the column every sheet shares; the join key
PANEL = "Panel"

# -----------------------------------------------------------------------------
# read_all_sheets(folder): load every .xlsx in the folder into a dict of tables.
# -----------------------------------------------------------------------------
def read_all_sheets(folder):
    tables = {}
    for path in sorted(glob.glob(os.path.join(folder, "*.xlsx"))):
        if os.path.basename(path).startswith("~"):     # skip Excel's temp lock files
            continue
        name = os.path.splitext(os.path.basename(path))[0]     # e.g. "io_list"
        df = pd.read_excel(path)                               # read the first tab
        if KEY not in df.columns:
            print(f"  ! skipping {name}: no '{KEY}' column to join on")
            continue
        tables[name] = df
        print(f"  loaded {name}: {len(df)} rows")
    return tables


# -----------------------------------------------------------------------------
# validate(tables): look for the mistakes we actually care about, and return a
# list of findings. This is the part that makes the tool worth running.
# -----------------------------------------------------------------------------
def validate(tables):
    findings = []   # each finding is (severity, type, detail)

    # -- 1. Duplicate IO addresses within the same panel = a wiring conflict. --
    io = tables.get("io_list")
    if io is not None and "IO Address" in io.columns:
        # group rows by (panel, address); any group with >1 row is a collision
        for (panel, addr), grp in io.groupby([PANEL, "IO Address"]):
            if len(grp) > 1:
                tags = ", ".join(grp[KEY].astype(str))
                findings.append(("ERROR", "Duplicate IO address",
                                 f"{addr} on {panel} is assigned to: {tags}"))

    # -- 2. Devices that have IO but NO load-calc entry (easy thing to forget). --
    load = tables.get("load_calc")
    if io is not None and load is not None:
        io_tags   = set(io[KEY].astype(str))
        load_tags = set(load[KEY].astype(str))
        for tag in sorted(io_tags - load_tags):
            findings.append(("WARN", "Missing load data",
                             f"{tag} appears in io_list but has no load_calc row"))

    # -- 3. Same device tag placed in different panels across sheets (mismatch). --
    #    Build tag -> set(panels) across every sheet that has a Panel column.
    panels = {}
    for df in tables.values():
        if PANEL in df.columns:
            for _, r in df.iterrows():
                panels.setdefault(str(r[KEY]), set()).add(str(r[PANEL]))
    for tag, pset in sorted(panels.items()):
        if len(pset) > 1:
            findings.append(("ERROR", "Panel mismatch",
                             f"{tag} is listed under multiple panels: {', '.join(sorted(pset))}"))

    return findings


# -----------------------------------------------------------------------------
# build_master(tables): one row per device, attributes merged from every sheet.
# -----------------------------------------------------------------------------
def build_master(tables):
    io   = tables.get("io_list")
    load = tables.get("load_calc")
    heat = tables.get("heat_calc")

    # Every device tag we saw anywhere becomes a master row.
    all_tags = set()
    for df in tables.values():
        all_tags |= set(df[KEY].astype(str))

    rows = []
    for tag in sorted(all_tags):
        # panel: take it from whichever sheet has it (they should agree; if they
        # don't, validate() already flagged it above).
        panel = ""
        for df in tables.values():
            if PANEL in df.columns:
                hit = df[df[KEY].astype(str) == tag]
                if len(hit): panel = str(hit.iloc[0][PANEL]); break

        # IO: a device can have several IO points, so collect + count them.
        io_addrs, n_io, desc = "", 0, ""
        if io is not None:
            hit = io[io[KEY].astype(str) == tag]
            n_io = len(hit)
            io_addrs = ", ".join(hit["IO Address"].astype(str)) if n_io else ""
            if n_io and "Description" in hit.columns:
                desc = str(hit.iloc[0]["Description"])

        # load: pull voltage + current if this device is in the load calc
        volts = curr = None
        if load is not None:
            hit = load[load[KEY].astype(str) == tag]
            if len(hit):
                volts = hit.iloc[0].get("Voltage (V)")
                curr  = hit.iloc[0].get("Current (A)")

        # heat: pull dissipation if present
        watts = None
        if heat is not None:
            hit = heat[heat[KEY].astype(str) == tag]
            if len(hit):
                watts = hit.iloc[0].get("Heat Dissipation (W)")

        # "In Sheets" makes it obvious which disciplines have covered this device.
        in_sheets = ", ".join(n for n, df in tables.items()
                              if tag in set(df[KEY].astype(str)))

        rows.append({KEY: tag, PANEL: panel, "In Sheets": in_sheets,
                     "IO Addresses": io_addrs, "# IO": n_io,
                     "Voltage (V)": volts, "Current (A)": curr,
                     "Heat (W)": watts, "Description": desc})
    return pd.DataFrame(rows), (io if io is not None else pd.DataFrame())


# -----------------------------------------------------------------------------
# write_workbook(): master sheet + raw IO points + a formula-driven panel rollup
# + a validation report. Panel totals use Excel SUMIF/COUNTIF ON PURPOSE, so an
# engineer opening the file can click a total and trace exactly what fed it —
# the calc isn't hidden inside Python.
# -----------------------------------------------------------------------------
def write_workbook(master, io_points, findings, outp):
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    os.makedirs(os.path.dirname(outp) or ".", exist_ok=True)

    with pd.ExcelWriter(outp, engine="openpyxl") as w:
        master.to_excel(w, index=False, sheet_name="Master")
        if len(io_points):
            io_points.to_excel(w, index=False, sheet_name="IO Points")

        # ---- Panel Summary tab, built from live formulas ----
        book = w.book
        ps = book.create_sheet("Panel Summary")
        ps.append(["Panel", "Total Current (A)", "Total Heat (W)", "IO Points"])
        panels = sorted(p for p in master[PANEL].unique() if str(p).strip())
        n = len(master) + 1                    # last data row on the Master sheet
        m = len(io_points) + 1                 # last data row on the IO Points sheet
        for i, panel in enumerate(panels, start=2):
            ps.cell(row=i, column=1, value=panel)
            # SUMIF(Master panel column, this panel, Master current column)
            ps.cell(row=i, column=2,
                    value=f'=SUMIF(Master!$B$2:$B${n},$A{i},Master!$G$2:$G${n})')
            ps.cell(row=i, column=3,
                    value=f'=SUMIF(Master!$B$2:$B${n},$A{i},Master!$H$2:$H${n})')
            # COUNTIF over the raw IO points = number of IO addresses on that panel
            ps.cell(row=i, column=4,
                    value=f'=COUNTIF(\'IO Points\'!$E$2:$E${m},$A{i})')

        # ---- Validation tab ----
        vs = book.create_sheet("Validation")
        vs.append(["Severity", "Type", "Detail"])
        if findings:
            for sev, typ, detail in findings:
                vs.append([sev, typ, detail])
        else:
            vs.append(["OK", "—", "No issues found"])

        # ---- light styling so it reads like a deliverable ----
        navy = "1F3B57"
        for name in ["Master", "IO Points", "Panel Summary", "Validation"]:
            if name not in book.sheetnames: continue
            ws = book[name]
            for c in ws[1]:
                c.fill = PatternFill("solid", fgColor=navy); c.font = Font(bold=True, color="FFFFFF")
            ws.freeze_panes = "A2"
            for col in range(1, ws.max_column + 1):
                ws.column_dimensions[get_column_letter(col)].width = 20
        # flag ERROR/WARN rows red on the Validation sheet
        for row in book["Validation"].iter_rows(min_row=2):
            if row[0].value in ("ERROR", "WARN"):
                for c in row: c.font = Font(color="C0392B", bold=(row[0].value == "ERROR"))
    print(f"  wrote {outp}")


# -----------------------------------------------------------------------------
# write_csv(): the "why not just Excel" payoff — the same master exported flat,
# ready to feed a tool that ingests CSV (EPLAN, a label printer, a database...).
# Swap this for an XML writer and the pipeline feeds EPLAN directly.
# -----------------------------------------------------------------------------
def write_csv(master, outp_csv):
    master.to_csv(outp_csv, index=False)
    print(f"  wrote {outp_csv}")


def main(folder, outp):
    print(f"Reading source sheets from: {folder}")
    tables = read_all_sheets(folder)
    if not tables:
        raise SystemExit("No usable sheets found (need at least one with a 'Device Tag' column).")
    findings = validate(tables)
    master, io_points = build_master(tables)
    write_workbook(master, io_points, findings, outp)
    write_csv(master, os.path.splitext(outp)[0] + ".csv")

    # print the findings to the terminal too, so problems are seen immediately
    errs = sum(1 for f in findings if f[0] == "ERROR")
    warns = sum(1 for f in findings if f[0] == "WARN")
    print(f"\nDone. {len(master)} devices. Validation: {errs} error(s), {warns} warning(s).")
    for sev, typ, detail in findings:
        print(f"  [{sev}] {typ}: {detail}")


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print(__doc__)
    else:
        main(sys.argv[1], sys.argv[2])
