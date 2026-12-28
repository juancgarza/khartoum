#!/usr/bin/env python3
"""Test the extracted agent with Node only, then in the offline worksheet."""
import argparse
from hashlib import sha256
import json
import os
from pathlib import Path, PurePosixPath
import subprocess
from tempfile import TemporaryDirectory
from zipfile import ZipFile

SOURCE = Path(__file__).resolve().parents[1]


def unpack(path, base, starter=False):
    with ZipFile(path) as archive:
        assert archive.testzip() is None
        files = {}
        for item in archive.infolist():
            name = PurePosixPath(item.filename)
            assert name.as_posix() == item.filename and name.parts[0] == "Khartoum-Agent"
            assert ".." not in name.parts and "\\" not in item.filename
            assert (item.external_attr >> 16) == 0o100644
            local = name.relative_to("Khartoum-Agent").as_posix()
            assert local not in files and "node_modules" not in name.parts
            files[local] = archive.read(item)
    sums = {}
    for line in files["SHA256SUMS"].decode().splitlines():
        checksum, name = line.split("  ", 1)
        assert name not in sums
        sums[name] = checksum
    assert {k: sha256(v).hexdigest() for k, v in files.items() if k != "SHA256SUMS"} == sums
    for name, data in files.items():
        path = base / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(data)
    assert (base / "Khartoum.html").read_bytes() == (SOURCE / "khartoum/Khartoum.html").read_bytes()
    if starter:
        assert path.stat().st_size < 25 * 1024**2
        assert [k for k in files if k.endswith(".html")] == ["Khartoum.html"]
        assert b"Intermission-Investigate.khrecipe.json" in files["Start here.txt"]
    else:
        assert files["Khartoum-Ask.html"].count(b'<script id="kh-program" data-ask-tour>') == 1
        assert files["Khartoum-Marquee.html"].count(b'<script id="kh-program" data-sources-tour>') == 1
        assert files["Khartoum-Nightfall.html"].count(b'<script id="kh-program" data-nightfall-tour>') == 1
        assert files["Khartoum-Spills.html"].count(b'<script id="kh-program" data-spills-tour>') == 1
        assert files["Khartoum-Investigate.html"].count(b'<script id="kh-program" data-investigate-tour>') == 1
        assert files["Khartoum-Issues.html"].count(b'<script id="kh-program" data-issues-tour>') == 1
        assert files["Khartoum-History.html"].count(b'<script id="kh-program" data-history-tour>') == 1
        assert files["Khartoum-Target.html"].count(b'<script id="kh-program" data-target-tour>') == 1
        assert files["Khartoum-Range.html"].count(b'<script id="kh-program" data-range-tour>') == 1
        assert files["Khartoum-Encore.html"].count(b'<script id="kh-program" data-encore-tour>') == 1
        assert files["Khartoum-Precision.html"].count(b'<script id="kh-program" data-precision-tour>') == 1
        assert files["Khartoum-Penny.html"].count(b'<script id="kh-program" data-rounding-tour>') == 1
        assert files["Khartoum-Changes.html"].count(b'<script id="kh-program" data-changes-tour>') == 1
    assert b"@modelcontextprotocol/server" in files["Third-party notices.txt"]
    assert b"<!-- source checkout -->" not in files["docs/agent.md"]
    assert files["investigation.blood"] == (SOURCE / "khartoum/investigation.blood").read_bytes()


def check(root, browser, starter=False):
    env = {k: v for k, v in os.environ.items() if not k.startswith(("KH_", "BLOOD_", "NODE_"))}

    def cli(*args, ok=True, code=0):
        child = subprocess.run(["node", "khartoum.cjs", *args], cwd=root, env=env,
                               text=True, capture_output=True, timeout=45)
        if ok:
            assert child.returncode == code, child.stderr
            return json.loads(child.stdout)
        assert child.returncode == 1 and not child.stdout
        return json.loads(child.stderr)["error"]

    before = {f: sha256(f.read_bytes()).digest() for f in (root / "examples").iterdir()}
    for ext in ("xlsx", "khartoum"):
        current = "examples/Nightfall." + ext
        earlier = ("--formulas", "--verify", "--against", "examples/Nightfall-Earlier." + ext)
        delay = cli(*earlier, "--tools", "explain_change", current, "run", "examples/Nightfall.khrecipe.json")
        audit = delay["steps"][0]["result"]
        assert delay["verification"]["identical"] and audit["difference"] == 3.125 and audit["unit"] == "days"
        assert audit["revisedFormula"] == "Dispatch!C9" and audit["replacement"] == "removed"
        assert {item["address"]: item["effect"] for item in audit["items"]} == {
            "Dispatch!C8": 1, "Dispatch!C9": 2, "Dispatch!C10": 0.125}
        assert "=C8*2" not in json.dumps(delay)
        result = cli(*earlier, "--tools", "preview_restore", current, "preview_restore",
                     json.dumps(dict(address="Dispatch!E5", includeReplacement=True, includeCalendar=True,
                                     relation="at_most", goalCell="Dispatch!C5", requireSaved=ext == "xlsx")))
        assert result["verification"]["identical"] and result["search"]["result"] == 46389.25
        proposal, checks = "examples/Nightfall.khplan.json", "examples/Nightfall-Checks.khrecipe.json"
        assert result["proposal"] == json.loads((root / proposal).read_text())
        assert result["checks"] == json.loads((root / checks).read_text())
        proof = cli("--verify", "--require-pass", current, "review", proposal, checks)
        assert proof["verification"]["identical"] and proof["before"]["failed"] == 2 and proof["after"]["passed"] == 4
        seats = cli("--formulas", "--tools", "trace_issues,inspect_spill", "--verify", "examples/Standby." + ext,
                    "run", "examples/Standby.khrecipe.json")
        assert seats["verification"]["identical"]
        path, obstructions = [item["result"] for item in seats["steps"]]
        assert path["items"][0]["address"] == "Standby!A7"
        assert obstructions["space"] == "Standby!F7:I12"
        assert [item["kind"] for item in obstructions["items"]] == ["value", "formula", "merge"]
        assert "Already printed" not in json.dumps(seats)
        demo = "examples/Intermission." + ext
        diagnosis = cli("--formulas", "--verify", demo, "run", "examples/Intermission-Investigate.khrecipe.json")
        report = diagnosis["steps"][0]["result"]
        assert diagnosis["verification"]["identical"] and report["lead"] == "input"
        assert report["steps"] == (4 if ext == "xlsx" else 3)
        assert report["trail"][0]["result"]["inputs"] == [{"address": "Shows!D4", "starts": 4}]
        assert all(word not in json.dumps(report) for word in ("4380", "=ROUND", "USD"))
        suggestion = cli("--formulas", "--verify", demo, "preview_recovery", json.dumps(dict(
            input="Shows!D4", values=[17, 18, 19], checks=[dict(address="Statement!E5", expected=4380)])))
        assert suggestion["verification"]["identical"] and suggestion["search"]["matches"] == 1
        assert suggestion["proposal"] == json.loads((root / "examples/Intermission.khplan.json").read_text())
        assert suggestion["checks"] == json.loads((root / "examples/Intermission.khrecipe.json").read_text())
        trace = cli("--formulas", "--tools", "trace_issues", "--verify", demo, "run", "examples/Intermission-Trace.khrecipe.json")
        assert trace["verification"]["identical"]
        groups, paths = [item["result"] for item in trace["steps"]]
        assert [groups[k] for k in ("issues", "starts", "groups", "shared")] == [13, 4, 2, 5]
        assert groups["inputs"] == [{"address": "Shows!D4", "starts": 4}]
        assert paths["total"] == 4 and all(item["path"][-1] == "Statement!E5" for item in paths["items"])
        planned = cli("--formulas", "--tools", "trace_issues,preview_inputs,check_cells", "--verify", "--require-pass",
                      demo, "review", "examples/Intermission.khplan.json", "examples/Intermission.khrecipe.json")
        assert planned["verification"]["identical"] and planned["after"]["ok"] and planned["before"]["failed"] == 14
        assert all(word not in json.dumps(planned) for word in ("4380", "Shows", "Statement", "D4"))
        original = "examples/Matinee." + ext
        revised = "examples/Matinee-Revised." + ext
        compare = ("--against", original, "--tools", "compare_records", "--sheet", "Orders")
        job = (revised, "run", "examples/Matinee-Changes.khrecipe.json")
        changes = cli(*compare, "--formulas", "--require-pass", *job, code=2)["steps"][0]["result"]
        assert [changes[k] for k in ("checked", "passed", "moved", "valueChanges", "formulaChanges")] == [22, 20, 22, 2, 1]
        assert "VS-100" not in json.dumps(changes) and "=[@" not in json.dumps(changes)
        assert cli(*compare, *job, ok=False)
        assert cli("--formulas", *job, ok=False)
        same = cli(*compare, "--formulas", "--require-pass", original, *job[1:])
        assert same["steps"][0]["result"]["passed"] == 22
    receipts = cli("--verify", "--tools", "check_refresh,check_cells", "batch", "examples/House-Close.khrecipe.json",
                   "examples/House-Close-Stale.xlsx", "examples/House-Close-Reviewed.xlsx")
    assert receipts["totals"] == dict(files=2, passed=1, review=1, observed=0, errors=0, verified=2, checked=134, failed=3)
    assert [row["steps"][0]["affected"] for row in receipts["files"]] == [1, 0]
    assert all(word not in json.dumps(receipts) for word in ("TicketInput", "Close!", "Receipts", "1514", "1550"))
    for ext in ("xlsx", "khartoum"):
        encore = cli("--formulas", "--tools", "explain_change", "--verify", "--against", f"examples/Encore-Earlier.{ext}",
                     f"examples/Encore.{ext}", "run", "examples/Encore-Changes.khrecipe.json")
        evidence = encore["steps"][0]["result"]
        assert encore["verification"]["identical"] and evidence["difference"] == -120 and evidence["orders"] == 6
        assert [item["effect"] for item in evidence["items"]] == [209.5, -255.5, -74]
        candidate = cli("--formulas", "--tools", "preview_restore", "--verify", "--against", f"examples/Encore-Earlier.{ext}",
                        f"examples/Encore.{ext}", "preview_restore", '{"address":"Settlement!E5","relation":"at_least","goal":1200}')
        assert candidate["verification"]["identical"] and candidate["search"]["result"] == 1350
        assert candidate["proposal"] == json.loads((root / "examples/Encore.khplan.json").read_text())
        assert candidate["checks"] == json.loads((root / "examples/Encore.khrecipe.json").read_text())
        price = cli("--verify", "--require-pass", f"examples/Encore.{ext}", "review",
                    "examples/Encore.khplan.json", "examples/Encore.khrecipe.json")
        assert price["verification"]["identical"] and price["before"]["failed"] == 2 and price["after"]["passed"] == 4
        ranges = cli("--formulas", "--verify", "--require-pass", "--tools", "compare_range,check_cells,preview_inputs",
                     "--against", f"examples/Encore-Earlier.{ext}", f"examples/Encore.{ext}", "review",
                     "examples/Encore.khplan.json", "examples/Encore-Range.khrecipe.json")
        assert ranges["verification"]["identical"] and ranges["before"]["passed"] == 42 and ranges["after"]["passed"] == 45
        assert ranges["steps"][1]["before"]["rangeChanges"]["inputs"] == 1
        assert ranges["steps"][1]["after"]["rangeChanges"]["inputs"] == 0
        assert all(word not in json.dumps(ranges) for word in ("Encore", "Settlement", "1350", "Inputs!"))
        cents = cli("--formulas", "--verify", "--require-pass", "--tools", "preview_column,check_rounding",
                    f"examples/Penny.{ext}", "review", "examples/Penny.khplan.json", "examples/Penny.khrecipe.json")
        assert cents["verification"]["identical"] and cents["before"]["failed"] == 2 and cents["after"]["passed"] == 2
        assert all(word not in json.dumps(cents) for word in ("Tickets!", "2.49", "0.825", "Billed"))
    with TemporaryDirectory() as tmp:
        recipe = str(Path(tmp) / "booked.khrecipe.json")
        checks = [dict(address="Dispatch!" + key, expected=value)
                  for key, value in (("C9", 5), ("E14", 0), ("C5", 46389.25), ("E5", 46389.25))]
        args = {"checks": checks}
        booked = cli("--require-pass", "examples/Nightfall-Reviewed.xlsx", "check_cells", json.dumps(args))
        assert booked["passed"] == 4
        Path(recipe).write_text(json.dumps({"format": "khartoum.recipe/v1",
                                           "steps": [{"tool": "check_cells", "args": args}]}))
        replay = cli("--verify", "--require-pass", "examples/Nightfall-Reviewed.xlsx", "run", recipe)
        assert replay["verification"]["identical"] and replay["checks"]["passed"] == 4
    checked = cli("--formulas", "--verify", "--require-pass", "examples/Standby-Reviewed.xlsx", "run",
                  "examples/Standby-Checks.khrecipe.json")
    assert checked["verification"]["identical"] and checked["checks"]["ok"]
    assert [step["result"]["passed"] for step in checked["steps"][:2]] == [10, 24]
    assert cli("--formulas", "--require-pass", "examples/Intermission.xlsx", "trace_issues", code=2)["failed"] == 13
    assert cli("--formulas", "--require-pass", "examples/Intermission-Reviewed.xlsx", "trace_issues")["ok"]
    target = cli("--require-pass", "examples/Encore-Target.xlsx", "check_excel")
    assert target["checked"] == target["passed"] == 102
    for instant, passes in [("2024-02-29", 1), ("2021-03-01", 5), ("2021-03-01T12:00:00Z", 6)]:
        clock = cli("--as-of", instant, "--verify", "--require-pass", "--tools", "check_excel",
                    "examples/Encore-Archive.xlsx", "run", "examples/Encore-Archive.khrecipe.json",
                    code=0 if passes == 6 else 2)
        assert clock["verification"]["identical"] and clock["checks"]["passed"] == passes
        assert clock["asOf"] == (instant if "T" in instant else instant+"T00:00:00Z")
    revised = cli("--formulas", "--tools", "explain_change", "--verify", "--against", "examples/Encore-Earlier.xlsx",
                  "examples/Encore-Minimum.xlsx", "run", "examples/Encore-Minimum.khrecipe.json")
    evidence = revised["steps"][0]["result"]
    assert revised["verification"]["identical"] and evidence["difference"] == -160
    assert (evidence["orders"], evidence["combinations"], evidence["calculations"]) == (24, 16, 32)
    assert evidence["revisedFormula"] == "Settlement!C5"
    formula, = [it for it in evidence["items"] if it["currentType"] == "formula"]
    assert abs(formula["effect"] + 857 / 12) < 1e-10 and formula["earlier"] is formula["current"] is None
    assert "ROUND(" not in str(revised) and "MAX(" not in str(revised)
    preview = cli("--saved-links", "--tools", "preview_links", "examples/Marquee.xlsx", "preview_links")
    assert [preview[k] for k in ("linked", "sources", "values", "rewritten", "unresolved")] == [9, 2, 13, 9, 0]
    assert preview["comparison"]["after"] == 29 and preview["effects"]["downstream"] == 20
    assert all(word not in json.dumps(preview) for word in ("Counts", "Rates", "Marquee", "Settlement", "2924"))
    assert cli("--formulas", "examples/Marquee.xlsx", "preview_links", ok=False)
    for name, expected in [("Marquee", 0), ("Marquee-Reviewed", 35)]:
        checks = cli("--verify", "--tools", "check_links,check_cells,check_excel", "--require-pass",
                     f"examples/{name}.xlsx", "run", "examples/Marquee.khrecipe.json", code=0 if expected else 2)
        assert checks["verification"]["identical"] and checks["checks"]["passed"] == expected
    posted = cli("--verify", "--require-pass", "--tools", "check_rounding",
                 "examples/Penny-Reviewed.xlsx", "run", "examples/Penny.khrecipe.json")
    assert posted["checks"]["passed"] == 2
    ledgers = cli("--verify", "--tools", "reconcile_tables", "batch", "examples/Turnstile.khrecipe.json",
                  "examples/Turnstile.xlsx", "examples/Turnstile-Reviewed.xlsx")
    assert ledgers["totals"] == dict(files=2, passed=1, review=1, observed=0, errors=0, verified=2, checked=20, failed=2)
    assert ledgers["files"][0]["steps"][0]["groups"]["difference"] == 2
    assert "Turnstile" not in json.dumps(ledgers) and "Box!" not in json.dumps(ledgers)
    trial = cli("--verify", "--require-pass", "--tools", "preview_inputs,reconcile_tables",
                "--sheet", "Box", "--sheet", "Bank", "examples/Turnstile.xlsx", "review",
                "examples/Turnstile.khplan.json", "examples/Turnstile.khrecipe.json")
    assert trial["before"]["passed"] == 8 and trial["after"]["passed"] == 10
    assert trial["verification"]["identical"] and trial["newErrors"] == 0
    assert "Turnstile" not in json.dumps(trial) and "Box!" not in json.dumps(trial)
    repair_check = cli("--verify", "--require-pass", "--formulas", "--sheet", "Shows",
                       "--tools", "preview_repairs,check_table,audit_formulas", "examples/Continuity.xlsx", "review",
                       "examples/Continuity.khplan.json", "examples/Continuity-Rules.khrecipe.json")
    assert repair_check["before"]["passed"] == 2 and repair_check["after"]["passed"] == 6
    assert repair_check["verification"]["identical"] and repair_check["newErrors"] == 0
    dates = cli("--verify", "--tools", "check_excel", "batch",
                "examples/Excel-Review.khrecipe.json", "examples/Premiere.xlsx", "examples/Premiere-Reviewed.xlsx")
    assert dates["totals"] == dict(files=2, passed=1, review=1, observed=0, errors=0, verified=2, checked=56, failed=26)
    assert dates["files"][0]["steps"][0]["excel"]["suggestion"]["matched"] == 28
    assert "Premiere" not in json.dumps(dates) and "Gira!" not in json.dumps(dates)
    job = cli("--verify", "--tools", "check_table,audit_formulas", "batch",
              "examples/Continuity-Rules.khrecipe.json", "examples/Continuity.xlsx", "examples/Continuity-Reviewed.xlsx")
    assert job["totals"] == dict(files=2, passed=1, review=1, observed=0, errors=0, verified=2, checked=12, failed=4)
    assert "Continuity" not in json.dumps(job) and "Shows!" not in json.dumps(job)
    hints = cli("--tools", "suggest_checks", "examples/Continuity.xlsx", "suggest_checks", "Shows!B8:H20")
    assert [row["matched"] for row in hints["items"]] == [10, 11, 12, 12]
    for ext in ("xlsx", "khartoum"):
        continuity = "examples/Continuity." + ext
        checks = cli("--sheet", "Shows", "--tools", "audit_formulas,check_cells", continuity,
                     "run", "examples/Continuity.khrecipe.json")
        assert checks["checks"] == dict(checked=3, passed=0, failed=3, ok=False)
        audit = checks["steps"][0]["result"]
        assert audit["total"] == 3 and all("suggested" not in row for row in audit["items"])
        request = dict(range=audit["range"], addresses=[item["address"] for item in audit["items"]],
                       watch=["Shows!D5", "Shows!F5", "Shows!J5"])
        output = "continuity-" + ext + ".khplan.json"
        repair = cli("--sheet", "Shows", "--tools", "preview_repairs", "--formulas",
                     "--plan-out", output, continuity, "preview_repairs", json.dumps(request))
        assert repair["newErrors"] == 0
        assert repair["proposal"] == json.loads((root / "examples/Continuity.khplan.json").read_text())
        assert repair["proposal"] == json.loads((root / output).read_text())
        matinee = "examples/Matinee." + ext
        projector = "examples/Projector." + ext
        plan_file, recipe_file = "seat-preview-" + ext + ".json", "seat-check-" + ext + ".json"
        result = cli("--sheet", "Orders", "--tools", "column_profile,read_record", matinee, "question",
                     "BoxOffice", "What is Gross for Receipt VS-1002?")
        assert result["command"]["tool"] == "read_record" and result["cells"][0]["value"] == 48
        result = cli("--sheet", "Orders", "--tools", "column_profile,preview_record", "--plan-out", plan_file,
                     matinee, "question", "BoxOffice", "What if Seats were 5 for Receipt VS-1002?")
        assert result["command"]["tool"] == "preview_record" and result["outputs"][0]["after"]["value"] == 120
        result = cli("--sheet", "Orders", "--tools", "column_profile,check_record", "--recipe-out", recipe_file,
                     "--verify", "--require-pass", matinee, "question", "BoxOffice",
                     "Check Gross is 120 for Receipt VS-1002", code=2)
        assert result["verification"]["identical"] and result["failed"] == 1
        result = cli("--sheet", "Orders", "--tools", "preview_record,check_record", "--verify", "--require-pass",
                     matinee, "review", plan_file, recipe_file)
        assert result["after"]["passed"] == 1 and result["verification"]["identical"]
        result = cli("--sheet", "Orders", "--formulas", "--tools", "explain_formula",
                     matinee, "explain_formula", "Orders!E3")
        assert result["result"]["value"] == 48 and result["items"][-1]["operator"] == "*"
        record = json.loads((root / "examples/Matinee-Record.khplan.json").read_text())
        result = cli("--sheet", "Orders", "--tools", "preview_record", matinee, "preview_record",
                     json.dumps(record["request"]))
        assert result["proposal"] == record and result["outputs"][0]["after"]["value"] == 120
        result = cli("--verify", "--require-pass", "--tools", "preview_record,check_record", matinee,
                     "review", "examples/Matinee-Record.khplan.json", "examples/Matinee-Record.khrecipe.json")
        assert result["after"]["passed"] == 4 and result["steps"][0]["fixed"] == [2, 4]
        plan = json.loads((root / "examples/Matinee-Net.khplan.json").read_text())
        request = {**plan["request"], "watch": [item["address"] for item in plan["watch"]]}
        result = cli("--formulas", "--tools", "preview_column", matinee, "preview_column", json.dumps(request))
        assert result["proposal"] == plan and result["rows"] == 22 and result["newErrors"] == 0
        checked = cli("--verify", "--require-pass", "--formulas",
                      "--tools", "preview_column,check_table,check_cells,audit_formulas",
                      matinee, "review", "examples/Matinee-Net.khplan.json", "examples/Matinee-Net.khrecipe.json")
        assert checked["verification"]["identical"] and checked["after"]["passed"] == 6
        assert checked["before"]["passed"] == 2 and checked["edits"] == 23
        job = cli("--tools", "column_profile", "--sheet", "Orders", matinee,
                  "run", "examples/Matinee.khrecipe.json")
        columns = job["steps"][0]["result"]["columns"]
        assert (columns[2]["total"], columns[4]["total"]) == (95, 2358)
        job = cli("--tools", "check_cells", "--sheet", "Orders", "--require-pass", matinee,
                  "run", "examples/Matinee-Check.khrecipe.json")
        assert job["checks"] == {"checked": 3, "passed": 3, "failed": 0, "ok": True}
        job = cli("--tools", "worksheet_links,trace,check_cells", "--require-pass", matinee,
                  "run", "examples/Matinee-Links.khrecipe.json")
        links = job["steps"][0]["result"]
        assert links["total"] == 2 and links["formulas"] == 41
        assert links["items"][1]["example"] == dict(formula="Matinee!C5", reads="Daily!D2:D8")
        assert job["steps"][1]["result"]["items"][0]["reads"] == "Daily!D2:D8"
        job = cli("--tools", "summarize", "--sheet", "Orders", matinee,
                  "run", "examples/Matinee-Analysis.khrecipe.json")
        by_section = [step["result"]["items"][0] for step in job["steps"]]
        assert [(row["label"], row["value"]) for row in by_section] == [("Circle", 38), ("Stalls", 1050)]
        job = cli("--tools", "sweep", "--sheet", "Plan", projector,
                  "run", "examples/Projector.khrecipe.json")
        dates, amounts = job["steps"][0]["result"]["comparisons"]
        assert dates["minimum"]["inputs"] == [500]
        assert dates["minimum"]["result"]["display"] == "Jun 30, 2029"
        assert amounts["maximum"]["result"]["display"] == "$2,910.85"
        assert cli("--tools", "overview", projector, "run", "examples/Projector.khrecipe.json", ok=False)
        assert cli("--sheet", "Orders", matinee, "read_range", "Matinee!C5", ok=False)
        output = "test-" + ext + ".json"
        args = ("--plan-out", output, matinee, "goal_seek",
                json.dumps(dict(input="Orders!C3", output="Orders!E3", goal=120)))
        proposal = cli(*args)["proposal"]
        assert proposal == json.loads((root / "examples/Matinee.khplan.json").read_text())
        assert proposal == json.loads((root / output).read_text())
        assert "already exists" in cli(*args, ok=False)
    if browser:
        env.update(KH_TEST_HTML=str(root / "Khartoum.html"), KH_TEST_CLI=str(root / "khartoum.cjs"),
                   KH_EXAMPLES=str(root / "examples"), KH_GUIDE=str(root / "Khartoum-Ask.html"),
                   KH_PRECISION=str(root / "Khartoum-Precision.html"),
                   KH_INVESTIGATE=str(root / "Khartoum-Investigate.html"),
                   KH_NIGHTFALL=str(root / "Khartoum-Nightfall.html"),
                   KH_SPILLS=str(root / "Khartoum-Spills.html"),
                   KH_ISSUES=str(root / "Khartoum-Issues.html"), KH_HISTORY=str(root / "Khartoum-History.html"),
                   KH_RANGE=str(root / "Khartoum-Range.html"), KH_TARGET=str(root / "Khartoum-Target.html"),
                   KH_MARQUEE=str(root / "Khartoum-Marquee.html"), KH_ENCORE=str(root / "Khartoum-Encore.html"),
                   KH_CHANGES=str(root / "Khartoum-Changes.html"), KH_PENNY=str(root / "Khartoum-Penny.html"))
        if not starter:
            subprocess.run(["node", SOURCE / "khartoum/web/precision-guide.cjs"], env=env,
                           cwd=root, timeout=120, check=True)
            subprocess.run(["node", SOURCE / "khartoum/web/investigation-guide.cjs"], env=env,
                           cwd=root, timeout=120, check=True)
            subprocess.run(["node", SOURCE / "khartoum/web/nightfall-guide.cjs"], env=env,
                           cwd=root, timeout=120, check=True)
            subprocess.run(["node", SOURCE / "khartoum/web/spills-guide.cjs"], env=env,
                           cwd=root, timeout=120, check=True)
            subprocess.run(["node", SOURCE / "khartoum/web/issues-guide.cjs"], env=env,
                           cwd=root, timeout=120, check=True)
            subprocess.run(["node", SOURCE / "khartoum/web/history-guide.cjs"], env=env,
                           cwd=root, timeout=120, check=True)
            subprocess.run(["node", SOURCE / "khartoum/web/target-guide.cjs"], env=env,
                           cwd=root, timeout=120, check=True)
            subprocess.run(["node", SOURCE / "khartoum/web/range-guide.cjs"], env=env,
                           cwd=root, timeout=120, check=True)
            subprocess.run(["node", SOURCE / "khartoum/web/encore-guide.cjs"], env=env,
                           cwd=root, timeout=120, check=True)
            subprocess.run(["node", SOURCE / "khartoum/web/marquee-guide.cjs"], env=env,
                           cwd=root, timeout=120, check=True)
            subprocess.run(["node", SOURCE / "khartoum/web/penny-guide.cjs"], env=env,
                           cwd=root, timeout=120, check=True)
            subprocess.run(["node", SOURCE / "khartoum/web/agent-guide.cjs"], env=env,
                           cwd=root, timeout=120, check=True)
            subprocess.run(["node", SOURCE / "khartoum/web/versions-guide.cjs"], env=env,
                           cwd=root, timeout=120, check=True)
        subprocess.run(["node", SOURCE / "khartoum/agent/check-review.cjs"], env=env,
                       cwd=root, timeout=240, check=True)
    assert before == {f: sha256(f.read_bytes()).digest() for f in (root / "examples").iterdir()}
    print("Verified agent archive, offline reads, recipe results, access limits and proposal files.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("archive", nargs="?", type=Path)
    parser.add_argument("--starter", action="store_true", help="Verify the compact agent archive")
    parser.add_argument("--cli-only", action="store_true", help="Skip the Playwright review test")
    args = parser.parse_args()
    with TemporaryDirectory(prefix="Khartoum Agent ") as folder:
        dest = Path(folder)
        name = "Khartoum-Agent-Starter.zip" if args.starter else "Khartoum-Agent.zip"
        unpack(args.archive or SOURCE / "release" / name, dest, args.starter)
        check(dest, not args.cli_only, args.starter)
