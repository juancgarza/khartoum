#!/usr/bin/env python3
"""Package the offline agent, example files and matching workbook for a local test."""
import argparse
import base64
import hashlib
from pathlib import Path
import zlib

from release_files import ROOT, prepare_guides, contents, manifest, web_archive

AGENT = "Khartoum-Agent"
STARTER = AGENT + "-Starter.zip"
AGENT_SAMPLES = [
    f"{name}.{kind}" for name in ("Projector", "Matinee", "Continuity", "Turnstile", "Penny", "Encore", "Intermission", "Nightfall")
    for kind in ("khplan.json", "khrecipe.json", "xlsx", "khartoum")
] + ["Matinee-Analysis.khrecipe.json", "Matinee-Check.khrecipe.json", "Matinee-Links.khrecipe.json", "Matinee-Net.khplan.json", "Matinee-Net.khrecipe.json",
     "Matinee-Revised.xlsx", "Matinee-Revised.khartoum", "Matinee-Changes.xlsx", "Matinee-Changes.khrecipe.json",
     "Matinee-Record.khplan.json", "Matinee-Record.khrecipe.json", "Continuity-Rules.khrecipe.json",
     "Continuity-Reviewed.xlsx", "Continuity-Report.xlsx", "Excel-Review.khrecipe.json",
     "Premiere.xlsx", "Premiere-Reviewed.xlsx", "Premiere-Report.xlsx",
     "Turnstile-Reviewed.xlsx", "Turnstile-Report.xlsx", "Turnstile-Checks.xlsx",
     "Marquee.xlsx", "Marquee.khrecipe.json", "Marquee-Reviewed.xlsx",
     "Nightfall-Earlier.khartoum", "Nightfall-Earlier.xlsx", "Nightfall-Evidence.xlsx",
     "Nightfall-Checks.khrecipe.json", "Nightfall-Reviewed.xlsx",
     "Intermission-Investigate.khrecipe.json", "Intermission-Reviewed.xlsx", "Intermission-Trace.khrecipe.json",
     "Standby.khartoum", "Standby.xlsx", "Standby-Reviewed.xlsx", "Standby.khrecipe.json", "Standby-Checks.khrecipe.json",
     "Encore-Archive.xlsx", "Encore-Archive.khrecipe.json", "Encore-Target.xlsx",
     "Encore-Range.xlsx", "Encore-Range.khrecipe.json",
     "Encore-Minimum.xlsx", "Encore-Minimum.khrecipe.json", "Encore-Minimum-Evidence.xlsx",
     "Encore-Earlier.xlsx", "Encore-Earlier.khartoum", "Encore-Changes.khrecipe.json", "Encore-Evidence.xlsx", "Encore-Reviewed.xlsx",
     "Penny-Reviewed.xlsx", "Penny-Check.khrecipe.json", "Penny-Checks.xlsx",
     "House-Close-Stale.xlsx", "House-Close-Reviewed.xlsx", "House-Close.khrecipe.json"]
AGENT_BUILD = ["khartoum/agent/dist/khartoum.cjs", "khartoum/agent/dist/Third-party notices.txt"]
NOTICES = [
    "khartoum/web/lucide-license.txt", "khartoum/web/fonts/Anton-OFL.txt",
    "khartoum/web/fonts/OpenMono-OFL.txt", "vault/blood-license.txt",
    *("licenses/" + name for name in [
        "blood-unicode.txt", "blood-dependencies.md", "ironcalc-mit.txt",
        "ironcalc-dependencies.md", "fflate.txt", "ssf.txt", "frac.txt", "sheetjs-apache.txt", "xmldom.txt"
    ]),
]


def portable_example(html, workbook, tour="ask"):
    """Use the same offline envelope as a worksheet export, with an opt-in start screen."""
    if tour not in ("ask", "changes", "rounding", "precision", "sources", "encore", "range", "target", "history", "issues", "spills", "nightfall", "investigate"):
        raise ValueError("Unknown portable example")
    start = b'<script id="kh-snapshot" type="application/octet-stream">'
    marker = start + b'</script>\n<script id="kh-program">'
    if html.count(marker) != 1:
        raise ValueError("Expected an empty portable workbook slot")
    document_id = hashlib.sha256(f"kh-{tour}-tour-1\0".encode("ascii") + workbook).hexdigest()[:32]
    header = f"{document_id}.{len(workbook)}.{zlib.crc32(workbook)}.".encode("ascii")
    payload = header + base64.b64encode(zlib.compress(workbook, 9))
    intro = f'</script>\n<script id="kh-program" data-{tour}-tour>'.encode("ascii")
    return html.replace(marker, start + payload + intro)


STARTER_GUIDE = b"""Khartoum  /  Local agent

Extract this whole folder. Open Khartoum.html in your browser. Choose
the workbook name, Open workbook, then examples/Intermission.xlsx.
Select Statement!E5 and choose Review > Investigate workbook.
Allow formula access and investigate. Follow the shared input behind
13 errors. Choose Test possible values and enter 17 18 19. Use 4380
as the expected result for Statement!E5. Test candidates and review
the proposed edit. Run the checks before applying it. Undo restores
the original.

To reproduce the checks in a terminal, install Node.js 20.19 or later
and open the extracted Khartoum-Agent folder. Run each line separately.
The included examples work offline without a model or npm install.

node khartoum.cjs --formulas --verify examples/Intermission.xlsx run examples/Intermission-Investigate.khrecipe.json

Look for the input Shows!D4 feeding four formulas. Then try the proposed
rate of 18 on a copy and verify the result twice.

node khartoum.cjs --formulas --verify --require-pass examples/Intermission.xlsx review examples/Intermission.khplan.json examples/Intermission.khrecipe.json

The original fails 14 checks. All checks pass on the copy. Both commands
leave the file alone. Use the worksheet to review changes before saving.

Read docs/agent.md for data access, local models, recipes and MCP.
The individual HTML walkthroughs mentioned there are in the full agent
archive. You can open those examples from the Guide in the online app.

https://khartoum.jcgarzar.workers.dev/?try=investigate
https://github.com/juancgarza/khartoum
"""


def agent_archive(path, *, starter=False):
    entries = {"Start here.txt": b"""Khartoum  /  Workbook agent

Open Khartoum-Investigate.html to follow a failed settlement. Allow
formula access and investigate. Choose Test possible values and Test
candidates. Each of three rates clears all 13 errors. Only 18 agrees with
the receipt. Review the proposal, allow formula access for checks and run
them. Only Apply changes the worksheet. Undo restores the original rate.

node khartoum.cjs --formulas --verify examples/Intermission.xlsx investigate Statement!E5
node khartoum.cjs --formulas --verify examples/Intermission-Reviewed.xlsx run examples/Intermission-Investigate.khrecipe.json

Open Khartoum-Nightfall.html to bring pickup forward by three hours.
Allow formula access, choose Explain change, Reach a target, then Find
fewest edits. Review the courier hour, run checks and apply. The deadline
and five-day lab booking stay fixed. Undo returns to the late pickup.

node khartoum.cjs --against examples/Nightfall-Earlier.xlsx --formulas --verify examples/Nightfall.xlsx run examples/Nightfall.khrecipe.json
node khartoum.cjs --verify --require-pass examples/Nightfall.xlsx review examples/Nightfall.khplan.json examples/Nightfall-Checks.khrecipe.json

Open Khartoum-Spills.html to fix a blocked seating list. Choose Move
formula and preview F7. Check I3 against the counter total of 432, then
move the formula. The old stubs stay put. Undo restores all four errors.

node khartoum.cjs --formulas --verify examples/Standby.xlsx run examples/Standby.khrecipe.json
node khartoum.cjs --formulas --verify --require-pass examples/Standby-Reviewed.xlsx run examples/Standby-Checks.khrecipe.json

Open Khartoum-Issues.html to trace 13 errors to four formulas that read
one shared rate. Check the cashier's quote of 18 pesos per dollar and the
expected net receipts of 4380. A rate of 17 also clears every error but
fails the receipts check. Apply only after both checks pass.

node khartoum.cjs --formulas --verify examples/Intermission.xlsx run examples/Intermission-Trace.khrecipe.json
node khartoum.cjs --formulas --verify --require-pass examples/Intermission.xlsx review examples/Intermission.khplan.json examples/Intermission.khrecipe.json

Open Khartoum-History.html to see how the theater left with $1,200
after a price cut, extra seats and a minimum fee. Click Explain interval,
allow formula access and check the $240 drop. The five sample versions
stay separate from your local history. Use Change range to inspect A5:E8.

Open Khartoum-Range.html to find the six changed results in the settlement.
Select E5, click Explain E5 and allow formula access for this comparison.
Open examples/Encore-Range.xlsx for a copy of the map as a list, without values.
To check the proposed price against 45 conditions on a local copy, run

node khartoum.cjs --formulas --against examples/Encore-Earlier.xlsx --verify --require-pass examples/Encore.xlsx review examples/Encore.khplan.json examples/Encore-Range.khrecipe.json

For a historical replay, open examples/Encore-Archive.xlsx in Khartoum.html.
Choose Agent > Inspect > Check a reporting date. Try 2021-03-01 at midnight
and again at noon UTC. The supplied example has six synthetic results.
You can check the same file twice at noon with

node khartoum.cjs --as-of 2021-03-01T12:00:00Z --verify --require-pass --tools check_excel examples/Encore-Archive.xlsx run examples/Encore-Archive.khrecipe.json

Open Khartoum-Encore.html to see why the theater kept $120 less after
selling 20 more seats. See all eight combinations or select Ticket price
to preview restoring it. Run checks before applying and use Undo to go back.
The Excel evidence workbook recomputes every order of the changes.

node khartoum.cjs --formulas --tools explain_change --verify --against examples/Encore-Earlier.xlsx examples/Encore.xlsx run examples/Encore-Changes.khrecipe.json

Open Khartoum-Target.html to meet a $1,200 minimum with the fewest edits.
One earlier price takes the theater share to $1,350. Choose Review 1 edit,
then Run checks. You can apply the change and undo it. To keep the new
ticket price, clear its checkbox and choose Find fewest edits again.
Open examples/Encore-Target.xlsx to see the worksheet formulas rank the
eight combinations. To generate both the proposal and its checks, run

node khartoum.cjs --formulas --tools preview_restore --verify --against examples/Encore-Earlier.xlsx --plan-out Price.json --recipe-out Checks.json examples/Encore.xlsx preview_restore '{"address":"Settlement!E5","relation":"at_least","goal":1200,"requireSaved":true}'
node khartoum.cjs --verify --require-pass examples/Encore.xlsx review Price.json Checks.json

For a change in the agreement itself, open examples/Encore-Minimum.xlsx.
Select Settlement!E5, choose Review > Explain a change and use earlier Encore.
Allow formula access and include the revised formula. Select Distributor fee.
The two expressions are visible locally. Only ordinary inputs can be restored.

Open Khartoum-Marquee.html to settle a night at the movies. Two source
files are missing. Preview saved inputs, inspect the proposed changes and
Run checks to compare the $2,924 payout with the signed total. Confirm
before reconnecting the formulas to static copies. Undo restores the links.
File > Open original snapshot reopens the demo with its saved inputs.
The two files are fictional. Nothing is fetched. For a read-only preview

node khartoum.cjs --saved-links --tools preview_links examples/Marquee.xlsx preview_links

Open Khartoum-Precision.html to see how changing one workbook setting
moves a cent. Check Tickets!D5. Apply, then undo. Save a Khartoum copy
before exporting to Excel with precision as displayed.

Open Khartoum-Penny.html to find a one-cent difference. The fees look like
0.83 each. The sheet stores 0.825. Compare 2.49 by line with 2.48 at the end.
Preview the rounded column, run both checks, then apply and undo. To repeat
the verified preview without editing any files, use

node khartoum.cjs --formulas --verify --require-pass examples/Penny.xlsx review examples/Penny.khplan.json examples/Penny.khrecipe.json

Try Khartoum-Ask.html next. Click Ask for each of the three questions.
The first looks up receipt VS-1002. The second previews a seat change.
The third checks the current total. Choose Review with checks > Run checks.
You can apply one input and undo it. Ctrl+Z restores the original order.
To start over in Matinee, select Orders!E3, open Review > Ask Khartoum
and choose Try the receipt walkthrough.

Open Khartoum-Changes.html and click Compare records. All 22 orders moved.
One receipt now has five seats instead of two. Use Edit comparison, tick
Compare relative formulas too and compare again to see why even a $54
receipt needs a second look. Select VS-1002 and Review restoring Seats.
Run checks before applying. Ctrl+Z undoes the change. To repeat the
comparison, choose Review > Compare records > Use original Matinee.
For a four-sheet Excel report open examples/Matinee-Changes.xlsx.

From a terminal compare the two Excel files locally with Node.
node khartoum.cjs --against examples/Matinee.xlsx --tools compare_records --verify --formulas examples/Matinee-Revised.xlsx run examples/Matinee-Changes.khrecipe.json

Open Khartoum.html and choose Projector from the Example gallery.
Choose Review > Agent workbench > Recipes > Open recipe.
Pick examples/Projector.khrecipe.json and click Run recipe.
To check an edit instead, choose Review proposal and open
examples/Projector.khplan.json. Nothing changes until you click Apply.

To inspect one calculation, open Matinee, select Orders!E3 and choose
Audit > Explain formula. To preview a new column open Agent > Review
proposal and choose examples/Matinee-Net.khplan.json. Check the proposal
with examples/Matinee-Net.khrecipe.json. Review the six checks and the
net amounts before applying the column. Undo removes the insertion.

To follow a receipt after sorting, open Matinee and select Orders!E3.
Choose Data > Find record > Look up. Try What if > Goal Seek with
Seats as the input, Gross as the result and 120 as the goal.
The saved Matinee-Record.khplan.json expects the original row.
Matinee-Record.khrecipe.json follows VS-1002 even if the row moves.

For commands inside the worksheet, open Matinee and select Orders!C3.
Choose Review > Tool session > Start local session. Run /overview and
/read_range Orders!C3:E3. Select Replay to verify both responses.
On WebMCP browsers, optional browser access asks before each response.
A browser agent may send approved results to its provider.

For the optional CLI, extract the folder and use Node 20.19 or newer.
Run this command from the extracted folder.

node khartoum.cjs examples/Matinee.xlsx run examples/Matinee.khrecipe.json

For a sales breakdown, open Matinee and choose Data > Analyze data.
Try "Which Section had the highest Gross?" and select a bar for source rows.

Read docs/agent.md for Goal Seek, MCP, local models and data access.
In Matinee, choose Audit > Worksheet relationships. Select the link from
Daily to Matinee. Follow the formula cell to see which dates supply the
total. You can repeat this with examples/Matinee-Links.khrecipe.json.

For a formula check, open Continuity. Select D9:G20 on Shows and choose
Review > Check formula patterns. Inspect the three exceptions, preview
repairs and watch the register gap close. Press Ctrl+Z to undo the batch.
The three checks in examples/Continuity.khrecipe.json should fail on the
original file and pass after you apply all three repairs.

For a batch, open Recipes, choose examples/Continuity-Rules.khrecipe.json
and click Check files. Pick examples/Continuity.xlsx and
examples/Continuity-Reviewed.xlsx, then click Run on files. Both should
replay identically. The first passes two of six checks. The second
passes all six. See the example report in examples/Continuity-Report.xlsx.

For reconciliation, open Turnstile from the Example gallery. Choose Review >
Reconcile tables. Add Venue to Receipt and compare Gross with Paid.
Group repeated keys. A $200 and a $184 deposit settle a single $384 sale.
The net gap is zero, but two receipts are off by $96 in opposite directions.
Use the signed stubs to check examples/Turnstile.khplan.json. The original
and reviewed copies pass 8 and 10 of the 10 groups in the recipe.

To test the proposal before applying, choose Agent > Review proposal.
Open the plan and choose Check proposal. Use Check with recipe to select
examples/Turnstile.khrecipe.json and Run checks. Only Apply changes the
workbook. You can also compare both calculations from a terminal.

node khartoum.cjs --verify --require-pass examples/Turnstile.xlsx review examples/Turnstile.khplan.json examples/Turnstile.khrecipe.json

For a refresh preview, open examples/House-Close-Stale.xlsx. Go to
Data > Preview refresh > Preview changes. A correction to the ticket
count moves gross sales from $1,514 to $1,550. Choose Check with recipe,
open examples/House-Close.khrecipe.json and run the checks. They move
from 64 to 67 passes. Apply refresh and then Undo to restore the stale copy.
The command line can check both files without changing either one.

node khartoum.cjs --verify --tools check_refresh,check_cells batch examples/House-Close.khrecipe.json examples/House-Close-Stale.xlsx examples/House-Close-Reviewed.xlsx

For a date check, open examples/Premiere.xlsx and choose Agent > Inspect >
Check date settings. Review day-first dates and Spanish month names. The
signed tour schedule in columns F and G lets you verify both. Choose
Recalculate to check the workbook. Try examples/Excel-Review.khrecipe.json
on the original file and examples/Premiere-Reviewed.xlsx. Expect 2 of 28
matches in the first and 28 of 28 in the second.

No model, server or npm install is required for the example recipes.
"""}
    if starter:
        entries["Start here.txt"] = STARTER_GUIDE
    paths = [*AGENT_BUILD, "khartoum/docs/agent.md", "khartoum/investigation.blood", "khartoum/Khartoum.html",
             *("khartoum/examples/" + f for f in AGENT_SAMPLES),
             *NOTICES]
    for name, data in contents(paths).items():
        if name in AGENT_BUILD:
            dest = Path(name).name
        elif name.startswith(("vault/", "khartoum/web/")):
            dest = "licenses/" + Path(name).name
        else:
            dest = name.removeprefix("khartoum/")
        if dest.startswith("docs/"):
            data = data.split(b"<!-- source checkout -->", 1)[0].rstrip() + b"\n"
            # Only the agent guide is in this ZIP. The broader Excel guides live in the repo.
            for guide in (b"excel.md", b"compatibility.md"):
                data = data.replace(b"](" + guide, b"](https://github.com/juancgarza/khartoum/blob/main/khartoum/docs/" + guide)
        if dest in entries:
            raise ValueError(dest)
        entries[dest] = data
    if starter:
        write_agent(path, entries)
        if path.stat().st_size >= 25 * 1024**2:
            raise ValueError("The starter ZIP exceeds the Cloudflare asset limit")
        return
    entries["Khartoum-Nightfall.html"] = portable_example(
        entries["Khartoum.html"], entries["examples/Nightfall.khartoum"], "nightfall")
    entries["Khartoum-Spills.html"] = portable_example(
        entries["Khartoum.html"], entries["examples/Standby.khartoum"], "spills")
    entries["Khartoum-Investigate.html"] = portable_example(
        entries["Khartoum.html"], entries["examples/Intermission.khartoum"], "investigate")
    entries["Khartoum-Issues.html"] = portable_example(
        entries["Khartoum.html"], entries["examples/Intermission.khartoum"], "issues")
    entries["Khartoum-History.html"] = portable_example(
        entries["Khartoum.html"], entries["examples/Encore-Earlier.khartoum"], "history")
    entries["Khartoum-Target.html"] = portable_example(
        entries["Khartoum.html"], entries["examples/Encore.khartoum"], "target")
    entries["Khartoum-Range.html"] = portable_example(
        entries["Khartoum.html"], entries["examples/Encore.khartoum"], "range")
    entries["Khartoum-Encore.html"] = portable_example(
        entries["Khartoum.html"], entries["examples/Encore.khartoum"], "encore")
    entries["Khartoum-Marquee.html"] = portable_example(
        entries["Khartoum.html"], entries["examples/Marquee.xlsx"], "sources")
    entries["Khartoum-Precision.html"] = portable_example(
        entries["Khartoum.html"], entries["examples/Penny.khartoum"], "precision")
    entries["Khartoum-Penny.html"] = portable_example(
        entries["Khartoum.html"], entries["examples/Penny.khartoum"], "rounding")
    entries["Khartoum-Ask.html"] = portable_example(entries["Khartoum.html"], entries["examples/Matinee.khartoum"])
    entries["Khartoum-Changes.html"] = portable_example(
        entries["Khartoum.html"], entries["examples/Matinee-Revised.khartoum"], "changes")
    write_agent(path, entries)


def write_agent(path, entries):
    prepare_guides(entries)
    entries["SHA256SUMS"] = manifest(entries)
    web_archive(path, {f"{AGENT}/{name}": data for name, data in entries.items()})


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, default=ROOT / "release", help="Destination directory")
    parser.add_argument("--starter", action="store_true", help="Omit the 13 individual walkthrough files.")
    args = parser.parse_args()
    args.out.mkdir(parents=True, exist_ok=True)
    agent_archive(args.out / (STARTER if args.starter else AGENT + ".zip"), starter=args.starter)
