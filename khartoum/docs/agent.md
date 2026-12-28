# Workbook agents

Open [Khartoum.html](../Khartoum.html) and choose **Review → Agent workbench…**. You can check a workbook, trace a formula, compare inputs and review a proposed change entirely offline. To start with a sample, click the workbook name and open the **Example gallery**.

## Try an example in your browser

Choose **Guided examples…** from the workbook menu or press **F1** and type `Guided examples`. The examples use fictional records. Each hosted link opens a separate local library for that guide. A reload resumes your saved copy. Select **Guide → Restart** to begin a new copy, or **Guide → Main worksheet** to return to your normal library. A shared link carries just the example name. People who open it see their own copies.

| Try it | What to check |
|---|---|
| [Investigate](https://khartoum.jcgarzar.workers.dev/?try=investigate) | Investigate 13 errors and compare three possible exchange rates with a receipt. |
| [Trace issues](https://khartoum.jcgarzar.workers.dev/?try=issues) | Trace each formula back to the same input. |
| [Ask](https://khartoum.jcgarzar.workers.dev/?try=ask) | Check a ticket sale and ask a follow-up. |
| [Missing files](https://khartoum.jcgarzar.workers.dev/?try=sources) | Inspect saved values from two unavailable workbooks. |
| [Precision](https://khartoum.jcgarzar.workers.dev/?try=precision) and [rounding](https://khartoum.jcgarzar.workers.dev/?try=rounding) | Find the missing penny and test how fees are rounded. |
| [Spilled arrays](https://khartoum.jcgarzar.workers.dev/?try=spills) | Seat 18 guests while keeping the ticket stubs. |
| [Delivery](https://khartoum.jcgarzar.workers.dev/?try=nightfall) | Work back from a deadline. |
| [Changed result](https://khartoum.jcgarzar.workers.dev/?try=encore), [range](https://khartoum.jcgarzar.workers.dev/?try=range) and [history](https://khartoum.jcgarzar.workers.dev/?try=history) | Investigate a theater settlement at three levels of detail. |
| [Target](https://khartoum.jcgarzar.workers.dev/?try=target) | Check how many inputs must change to reach a target. |
| [Orders](https://khartoum.jcgarzar.workers.dev/?try=changes) | Match receipts across two versions after the rows moved. |

The link cannot grant access or run a command. You choose when to inspect formulas and approve a change. In the offline app, the same menu opens each example as a new workbook. Use **Undo** immediately to return or reopen the previous file from **Local workbooks…**.

## Ask Khartoum

Open **Khartoum-Ask.html** from the agent ZIP. In a regular worksheet open [Matinee](../examples/Matinee.xlsx), select `Orders!E3` and choose **Review → Ask Khartoum… → Try the receipt walkthrough**. Use **Ask** for each of the three prepared questions.

| Question | What to look for |
|---|---|
| `What is Gross for Receipt VS-1002?` | $48 in `Orders!E3`. The receipt stays above the question box for follow-ups. |
| `What if Seats were 5?` | Two seats would become five and $48 would become $120. The original stays at $48. |
| `Check Gross is 120` | The live workbook fails the check. Choose **Review with checks → Run checks** to compare the current and proposed results. Only the copy should pass. |

**Apply 1 input** changes `Orders!C3`. Undo restores the sale. The walkthrough opens automatically on first use of the example file. To repeat it, return to the original sale and start the walkthrough again.

### Ask your own question

Select a table, a headed range or a cell. Ask in English or Spanish using the actual column names. Put headings with spaces in brackets, like `[Unit Price]`. For a text ID, use quotes to preserve leading zeros. Click a cell address in an answer to inspect the source.

- Try `¿Qué Section tuvo el mayor Gross?` to see a breakdown. **Open in Analyze data** lets you inspect the underlying rows and insert a PivotTable.
- Try `What is Gross for Receipt "VS-1002"?`, then `¿Qué pasa si Seats son 5?` or `How many Seats to reach Gross of 120?`. Choose **Clear record** before changing subjects.
- Turn on **Allow formula text and formula previews** to ask `Explain Gross` for that receipt or `Explain E3`. Open **See formula and calculation steps** for the Blood evaluator’s steps.
- Try `Find errors` for error values or `Check formulas` for inconsistent formulas. **Command and full result** shows the structured operation behind an answer.

Questions use the selected sheet and visible data. A record lookup needs a named table with all rows visible. Each answer uses the current workbook, including checks after a preview. **Replay** recalculates a fresh copy and compares all answer fields. **Save recipe** keeps the structured observations, including keys and expected values. A recipe omits edit previews. Changing the source clears the conversation. Use **Start over** after 16 questions.

The regular **Ask** button uses local question patterns. When your browser exposes the [Prompt API](https://developer.chrome.com/docs/ai/prompt-api), **Rephrase…** lets you try another wording with an installed on-device model. Choose a language and confirm **Rephrase on this device**. The browser model receives the question you typed and instructions with example patterns. Anything you put in the question is included. Khartoum adds no cell contents, headings or previous answers, and skips the request if a model needs downloading. A suggested sentence must parse into a supported command. Inspect the wording and command for mistakes. **Use suggestion** fills the question box. You decide whether to click **Ask**.

### Run the same checks from a terminal

The `question` command uses the same local parser. Each call starts fresh, so include the receipt every time. Run these in the extracted agent directory. Use new filenames for the proposal and recipe.

```sh
node khartoum.cjs --sheet Orders --tools column_profile,read_record examples/Matinee.xlsx \
  question BoxOffice 'What is Gross for Receipt VS-1002?'
node khartoum.cjs --sheet Orders --tools column_profile,preview_record --plan-out seats.khplan.json \
  examples/Matinee.xlsx question BoxOffice 'What if Seats were 5 for Receipt VS-1002?'
node khartoum.cjs --sheet Orders --tools column_profile,check_record --recipe-out gross.khrecipe.json \
  --verify examples/Matinee.xlsx question BoxOffice 'Check Gross is 120 for Receipt VS-1002'
node khartoum.cjs --sheet Orders --tools preview_record,check_record --verify --require-pass \
  examples/Matinee.xlsx review seats.khplan.json gross.khrecipe.json
```

The third command reports the failed check on the original. The last command checks the preview. All four leave the input file intact. To require a match on the original too, add `--require-pass` to the third command and expect exit status 2 for Matinee. With a tool list, include `column_profile` to inspect the headings and the specific tool that will answer the question. The [local model command](#ask-a-local-model) is a separate opt-in path.

## Run commands in the open worksheet

Open [Matinee](../examples/Matinee.xlsx). Select `Orders!C3` and choose **Review → Tool session… → Start local session**. The active sheet is selected by default. Try these commands one at a time with **Run command** or **Ctrl+Enter** (**Cmd+Enter** on macOS).

```text
/overview
/read_range Orders!C3:E3
/summarize {"table":"BoxOffice","question":"Which Section had the highest Gross?"}
/goal_seek {"input":"Orders!C3","output":"Orders!E3","goal":120}
```

The order is two seats at $24 each. Stalls leads the section breakdown with $1,050. Five seats would give this order a gross of $120. **Replay** recalculates at the same time and compares each field of all four responses. **Save recipe** saves the first three observations. **Review changes** on the fourth response closes the session and opens a separate preview. Nothing in the command history applies the change.

- Choose a command to insert an editable example. **Input schema** lists its arguments. **Edit command** brings a previous request back into the editor.
- `/trace Orders!E3`, `/column_profile BoxOffice` and `/find_cells Balcony` take short arguments. Any command accepts its full JSON argument object. To access formula text, explanations or repair previews, enable formula access before starting.
- Each session holds up to 16 successful results. End it to clear the log. Only observation arguments go into a saved recipe. They can include sensitive values. Permissions are chosen again on the next run. For example, use `--sheet Orders` when replaying this recipe in a terminal. The worksheet recipe editor uses all visible sheets.
- The local editor works without a model, server or browser extension. It accepts worksheet commands and never evaluates pasted JavaScript or shell commands.

### Request an answer across files

Open [Encore.xlsx](../examples/Encore.xlsx) and select **Settlement**. In **Tool session…**, grant **Settlement** and **Inputs**. Expand **Compare with an earlier workbook** and choose [Encore-Earlier.xlsx](../examples/Encore-Earlier.xlsx). Allow formula access **after** choosing the file. Start a local session and try these one at a time.

```text
/compare_range Settlement!A5:E8
/explain_change {"address":"Settlement!E5","includeValues":true}
/preview_restore {"address":"Settlement!E5","goal":1200,"relation":"at_least"}
```

The same sheet grant applies to both files. The session holds the earlier file for replay. **Save recipe** keeps the range and explanation requests. A recipe contains no file handle or permission to access the earlier file. The preview includes amounts and proposed edits. Open it for [separate review](#reach-a-target). With **Browser access…** enable just the comparison tools needed and review each response before sharing.

### Let a browser agent request an answer

This optional path uses the experimental [WebMCP API](https://developer.chrome.com/docs/ai/webmcp). It requires a browser exposing [`document.modelContext.registerTool`](https://developer.chrome.com/docs/modern-web-guidance/guides/webmcp/agentic-javascript-tools) at the top level and a compatible agent. **Browser access…** only appears where the API is available. You can always use the local session or [MCP over standard input and output](#connect-an-mcp-client).

1. Open **Review → Tool session…** on the Orders sheet. Select **Browser access…**. Only `overview` is preselected. Enable `read_range` and `goal_seek`, then choose **Allow requests**.
2. Ask a trusted browser agent to use `khartoum_read_range` on `Orders!E3`. Check the requested arguments and the full proposed response. **Share this result** returns that response. **Decline** withholds it.
3. Ask the agent to call `khartoum_goal_seek` with `Orders!C3` as the input, `Orders!E3` as the output and `120` as the goal. You can inspect or decline the proposed answer. A shared proposal still requires **Review changes** and a separate **Apply** in the worksheet.
4. Choose **End session**, leave the tool view or close the dialog to withdraw the registrations and cancel any pending request. A changed workbook invalidates the session. A response already shared cannot be recalled.

Any client that can reach the registered tools may ask. Khartoum does not identify or authenticate the caller. The browser agent may transmit an approved result to its provider. Check formula text, constants, references, workbook names and derived totals before sharing. The sheet and tool controls cover these calls. A browser extension or agent that can already inspect the page, automate clicks or read the screen has its own permissions. Use a sanitized copy where appropriate.

## Investigate a workbook

Open **Khartoum-Investigate.html** in the agent kit. The example runs offline, with a preselected settlement and a note from the cashier. You can also open [Intermission.xlsx](../examples/Intermission.xlsx), select `Statement!E5` and choose **Review → Investigate workbook…**.

1. Pick the sheets, an optional result and a limit from one to eight steps. Choose **Allow formula access and investigate**. Four formulas in Shows read the same exchange rate. Thirteen results show errors.
2. Expand **Follow errors to a result** to inspect the four routes to the settlement. **Save investigation** records the question, scope and step limit. [Replay that question](../examples/Intermission-Investigate.khrecipe.json) on [the reviewed file](../examples/Intermission-Reviewed.xlsx) and compare which steps were needed.
3. Choose **Test possible values…**. The three exchange slips say `17 18 19` pesos per dollar. A separate receipt says `4380` dollars for `Statement!E5`. Enter both if you opened the workbook directly. Leave the tolerance blank for exact equality.
4. Choose **Test candidates**. All three rates clear the errors. Only 18 yields $4,380. The agent repeats that calculation on a fresh copy and offers one edit. Changing any field discards that proposal.
5. Choose **Review 1 edit**, read the input and the watched result, allow formula access for the checks and choose **Run checks**. Compare the current and proposed results. **Apply 1 input** records one undoable change. Use **Ctrl+Z** to restore the original.

### What chooses the next step?

[The Blood policy](../investigation.blood) consumes counts and flags. For example, a spill error can trigger an inspection of the blocked rectangle. A disagreement with saved Excel answers can trigger a second trace, scoped to those differences. The agent recognizes `DATEVALUE`, `TIMEVALUE` and literal date or time formats inside `TEXT`. These hints can trigger trials on copies only if requested. The agent skips a format supplied by a cell reference. Use **Check date settings** to try those cases directly. After a complete whole-workbook investigation, **Review suggestion…** opens the proposed settings. A single-sheet investigation offers **Compare date settings…** first because changing a setting affects every sheet. A workbook with matching results needs fewer steps. Each step has a reason, a named tool and a status. The policy cannot run instructions found in cells.

An investigation requests no edits, formulas to execute, network calls or model credentials. A report contains addresses, counts, categories and sample paths. `complete` means the allowed sequence finished. It cannot certify a workbook. `limited` means at least one check was unavailable, incomplete or outside the grant. `budget` reports the next check it would request. The scope, permissions and cap remain under your control.

### Find a plausible wrong number

Open the original Excel file so Khartoum can compare its recalculation with saved formula answers. When the problem affects numbers without producing error codes, inspect **Group saved differences**. An old cached answer can itself be wrong. Compare against a receipt or another independently known result before testing an input.

A shared input must be a visible editable number read directly by two different affected formulas, including at least one starting cell. For example, each row in a running balance may read the same rate while also referring to the preceding balance. The report distinguishes those reads from independent starts. Repeated uses inside a single formula, skipped branches, whole ranges and downstream totals alone do not qualify. Up to eight leads appear in order of starting cells, then direct reads, then position. Values are omitted.

For `preview_recovery`, give two to eight distinct candidates and one to eight numeric checkpoints. At least one checkpoint must currently fail on an affected formula. Each tolerance is absolute and defaults to zero. Every trial starts at the same calculation time. Exactly one candidate must meet all checkpoints and clear **all** visible errors in the granted sheets. With `"basis":"saved"`, every comparable visible formula also has to agree with its saved Excel answer. An unrelated disagreement can therefore prevent a proposal. The agent returns no edit when alternatives tie, none match or a trial is unavailable. A proposal establishes a unique match only within the list you supplied.

When a shared input reports `calendar`, copy that object into the request. The worksheet accepts dates such as `2026-04-01` or `2026-04-01T08:30` and elapsed times such as `27:30`. The tool uses Excel serial days in the reported date system for both candidates and numeric date or time checkpoints. A proposal for a 1904-system date cannot be replayed in a 1900-system workbook. Keep this separate from testing whether imported text used a different day and month order.

### Replay the investigation and review

Run these commands in the extracted agent kit. Choose unused filenames for the two outputs. The final command reports the effect of applying the proposal to a copy.

```sh
node khartoum.cjs --formulas --verify \
  --tools investigate,trace_issues,inspect_spill,check_links,check_excel \
  examples/Intermission.xlsx investigate '{"address":"Statement!E5","budget":8}'

node khartoum.cjs --formulas --verify \
  --tools preview_recovery,trace_issues,check_cells,preview_inputs \
  --plan-out rate.khplan.json --recipe-out receipt.khrecipe.json \
  examples/Intermission.xlsx preview_recovery \
  '{"input":"Shows!D4","values":[17,18,19],"checks":[{"address":"Statement!E5","expected":4380}],"includeResults":true}'

node khartoum.cjs --formulas --verify --require-pass \
  --tools preview_inputs,trace_issues,check_cells \
  examples/Intermission.xlsx review rate.khplan.json receipt.khrecipe.json
```

The investigation can be a step in a read recipe or a batch. Candidate trials need a separate request. The output recipe contains checks for review, including the numbers you supplied. `includeResults` additionally exposes each candidate's numeric checkpoint results. The winning proposal itself includes the existing and proposed input and watched results. Treat these files as workbook data. See [the recovery experiment](compatibility.md#can-an-agent-find-one-wrong-input) for a reproducible test including cases with the correct value withheld.

## Inspect a spill

Open **Khartoum-Spills.html** from the agent ZIP or select `Standby!A7` in [Standby](../examples/Standby.xlsx). A single `SORT(FILTER(…))` should print six paid parties in seat order. Four formulas show `#SPILL!`. The box office recorded 18 seats and $432.

1. In the worksheet choose **Audit → Inspect spill…**. The dashed outline marks `A7:D12`. Follow the three links. `B9` holds a printed stub, `D10` contains `=""`, and `C11:D11` is an empty merged range.
2. **Move formula…** suggests `F7`. Expand **Check a result before moving**. Enter `I3` and the expected number `432`. **Preview move** recalculates on a copy. Try `430` to see the check keep the move disabled.
3. Check the proposed list and expand any updated formula. Three formulas on two sheets will follow the move. **Move formula** updates the live worksheet. The old cells stay in place. One Undo restores the original state. [Inspect the completed worksheet](../examples/Standby-Reviewed.xlsx).
4. Start again at `Orders!H7`. Choose **Review → Trace issues…**, allow formula access and trace that cell. **Inspect spill…** at the start of the path opens the same inspector.

**Grid edge** means the formula requests more rows or columns than remain on the sheet. Try `=F:H*2` in `B3` on a blank sheet. The result needs 1,048,576 rows, two more than will fit at B3. The inspector reports two excess rows and the 250,000-cell limit. Returning a smaller range, such as `=F3:H10*2`, avoids both problems. The `inspect_spill` tool returns `overflowRows` and `overflowColumns` for edge cases, without enumerating the off-sheet cells.

To investigate from the selected sheet, allow formula access in **Ask Khartoum**. Try `What is blocking A7?`, `¿Qué bloquea A7?` or `Where can A7 spill?`. **Replay** verifies the observations. Choosing **Inspect spill…** returns you to the worksheet. Only a person in that worksheet can preview and apply a move.

From the extracted agent folder you can [trace and locate the obstruction](../examples/Standby.khrecipe.json) and [check the resulting list](../examples/Standby-Checks.khrecipe.json).

```sh
node khartoum.cjs --formulas --tools inspect_spill examples/Standby.xlsx inspect_spill '{"address":"Standby!A7","suggestSpace":true}'
node khartoum.cjs --formulas --tools trace_issues,inspect_spill --verify examples/Standby.xlsx run examples/Standby.khrecipe.json
node khartoum.cjs --formulas --verify --require-pass examples/Standby-Reviewed.xlsx run examples/Standby-Checks.khrecipe.json
```

`inspect_spill` takes a single sheet-qualified address. A result cell points back to its formula. `state` can be `spilling`, `fixed`, `blocked`, `edge`, `capacity` or `unknown`. A downstream error without an extent has no confirmed obstruction. `limit` and `offset` page through obstructing cells and ranges. `suggestSpace:true` looks nearby on this sheet and may return `space:null`. The limited search tests whether a rectangle is vacant. Only the worksheet preview tests the actual calculation and the reference changes. [Read the move limits](excel.md#inspect-a-blocked-array).

## Trace issues

Open **Khartoum-Issues.html** from the agent ZIP, or open [Intermission](../examples/Intermission.xlsx) from the gallery, select `Statement!E5` and choose **Review → Trace issues…**. The cashier’s slip says 18 pesos per dollar. Net receipts should be $4,380. One missing rate left 13 cells showing `#DIV/0!`.

1. Leave **Current errors** and **All visible sheets** selected. Choose **Allow formula access and trace**. Blood finds four starting formulas. The three ticket conversions share a pattern. The concession calculation has its own. **Open group** shows every assigned cell and a path to it.
2. Choose **Trace Statement!E5**. Each row follows a different start to the same total. Use **Back** to see the shared numeric input `Shows!D4`. All four starts read it. A shared input is a place to investigate. The cashier’s slip tells us what value to use.
3. Under **Test a shared input**, try `17` with `4380` as the expected result. Choose **Preview input**, enable **Allow formula access for these checks** and **Run checks**. The errors disappear on the copy, but the receipt is wrong. Apply stays disabled.
4. Go back and repeat the trace with `18` and `4380`. All 72 checks pass on the copy. **Apply 1 input** changes the live workbook. Undo restores the missing rate. [Open the reviewed result](../examples/Intermission-Reviewed.xlsx) to check the formulas independently.

**Add trace to recipe** saves the question for later. **Add zero-issue check** makes a clean result a condition for a review. Supply a known expected amount as well when the result matters. You can [run the two observations](../examples/Intermission-Trace.khrecipe.json) or [review the proposed edit](../examples/Intermission.khplan.json) against [both checks](../examples/Intermission.khrecipe.json).

In **Ask Khartoum**, allow formula access and try `Where do these errors start?`, `¿De dónde viene el error en E5?` or `Why does E5 differ from Excel?`. Questions use the selected worksheet. Use **Trace issues** with **All visible sheets** to follow the money back to Shows. In a local tool session, `/trace_issues Statement!E5` lists paths within the granted sheets.

Run these commands from the extracted agent folder.

```sh
node khartoum.cjs --formulas --tools trace_issues examples/Intermission.xlsx trace_issues '{"includeInputs":true}'
node khartoum.cjs --formulas --tools trace_issues --verify examples/Intermission.xlsx run examples/Intermission-Trace.khrecipe.json
node khartoum.cjs --formulas --tools trace_issues,preview_inputs,check_cells --verify --require-pass examples/Intermission.xlsx review examples/Intermission.khplan.json examples/Intermission.khrecipe.json
```

Use `{"start":"Shows!D6"}` for the members of one group or `{"address":"Statement!E5"}` for every starting point that reaches a result. `{"basis":"saved"}` compares current results with the original Excel formula answers. An error matching its saved answer appears in the error view alone. A different number can appear in the saved view even if there are no errors. `--require-pass` on a direct overview adds `requireClean` and exits with status 2 for outstanding issues. Batch reports omit addresses by default. Use `--details` to include names and a page of issue locations.

## When did the result change?

Two copies of the settlement both show $1,200. Did anything happen between them? Open **Khartoum-History.html** to see five fictional versions beside the open workbook. The price cut lowered the share from $1,200 to $960. Select **Explain interval…**, allow formula access and choose **Explain change**. The calculation isolates the $240 drop at `Inputs!C6`. Select **Revised split** and include the revised formula to check the $40 effect of a new minimum fee.

### Review your own history

1. Use the **workbook name → Save a version…** before an edit. Name it so you can find it later. Make a change, save another version and continue working.
2. Select a result cell or range and choose **Review → Show changes…**. You can also use **Ask Khartoum** with `When did E5 change?` or `¿Cuándo cambió E5?`. This opens a local worksheet control. It gives no tool, recipe or model access to your history.
3. **Start from** selects the latest copy to examine. Choose up to ten earlier versions and select **Compare versions**. Turn on **Named versions only** to compare the named copies in sequence. For a longer history, start the next review from the earliest copy you just checked.
4. Click a point in the chart or choose a version. The highlighted interval leads from that version to the next one. Filter the changes by inputs, formula edits, new results or errors. Click an address to go there in the open workbook.
5. **Explain interval…** reopens just that pair in memory. It requires separate formula permission. These explanations are read-only. To test an edit in the open workbook, choose **Compare with current…**. The earlier copy of the selected interval becomes a baseline. Review the range, select the result and [inspect the possible edits](#reach-a-target).

Each saved copy recalculates at the same time. An inaccessible or missing range leaves a gap on both sides of the affected copy. A chart for a numeric cell shows the available observations in order with equal spacing. Dates refer to snapshots. The browser keeps up to ten automatic versions and any named versions you saved. It does not record every keystroke or identify an editor. Changes inside a single interval may cancel out.

Text and formula excerpts require a separate selection in this window. The history **Excel report** includes positions and change types for every compared interval, even when a filter is active. It omits file names, version names, formulas and text values. Check **Include numbers and logical values in Excel** before downloading if you need those values. A separate report from an explanation contains the numeric input evidence.

To use one earlier copy, choose **Saved versions…** wherever a comparison asks for a baseline. You can also use the compare button in **Version history…** or **Compare with file…** in the workbook menu. From **Compare cells**, choose **Compare a range…** or select a formula before opening the dialog to see **Explain a change…**. A selected Excel file retains its original saved results for the strict check. Local versions are native snapshots.

## Why did the theater keep less?

The theater sold 20 more seats, yet kept $120 less. Open **Khartoum-Encore.html** in the agent ZIP for the worked example. To start from the Excel files, open [Encore.xlsx](../examples/Encore.xlsx), select `Settlement!E5` and choose **Review → Explain a change…**. Use **Choose baseline…** to select [Encore-Earlier.xlsx](../examples/Encore-Earlier.xlsx). Allow formula access, require matching saved results and choose **Explain change**.

| Input | Earlier | Current | Share of the change |
|---|---:|---:|---:|
| Paid seats | 100 | 120 | +$209.50 |
| Ticket price | $15 | $12 | −$255.50 |
| Distributor rate | 20% | 25% | −$74.00 |
| **Theater share** | **$1,200** | **$1,080** | **−$120.00** |

Click **Ticket price** to follow `Inputs!C6` to the result. Restoring just the price today would add **$270**. The table attributes **$255.50** to the price cut because the value of a ticket depends on how many seats were sold and which rate applied. Blood tests all eight combinations in **both** workbooks. For each input it averages the effects of changing it in all six possible orders, a Shapley value. This splits interactions across the inputs. It describes the arithmetic of this worksheet. It cannot tell you how demand would respond to a price increase.

Inspect **All combinations (8)** or open the [Excel evidence](../examples/Encore-Evidence.xlsx). The evidence workbook calculates contributions from the recorded trials. It leaves the settlement files intact. An export contains amounts and addresses. Review it before sharing.

### Compare a block first

Open **Khartoum-Range.html** or select `Settlement!A5:E8` in Encore and choose **Review → Compare a range…**. Select the earlier file, grant access to the rectangle and run the comparison. The six changes among 20 cells are **results** of unchanged formulas. Select `E5` and choose **Explain E5**. Following the references into Inputs needs your separate permission.

- Compare by address when the layout is stable. If the rows moved, [match records by key](#compare-records-after-a-sort).
- Choose **No changes**, **Same values**, **No formula edits** or **No new errors**. Each position is a check. A revised formula can pass **Same values** even when it fails **No formula edits**. A display filter only changes which rows you see. Numeric tolerance is absolute and leaves changes in type, formula source, dates and times visible.
- The [range report](../examples/Encore-Range.xlsx) shows locations and classifications. **Add to recipe** saves the test. Supply the earlier workbook again when replaying it. The [combined checks](../examples/Encore-Range.khrecipe.json) test the price, the resulting share, formula edits and new errors when reviewing the [price proposal](../examples/Encore.khplan.json).

With a cell selected in Settlement, try **Review → Ask Khartoum…** and enter `What changed in A5:E8?`, `¿Qué fórmulas cambiaron en A5:E8?` or `Why did E5 change?`. A question opens the relevant comparison so you can select the earlier file and confirm access.

### Follow a result back through an array

Suppose `B1` contains `=SEQUENCE(2,2,A1)`. With `A1` set to 2, `C2` shows 5. Save a copy, change `A1` to 6 and compare `B1:C2` with the earlier copy. Four results changed. The expression in `B1` stayed the same. Select **Explain C2** to follow the path `A1 → B1 → C2`. Restoring 5 means proposing 2 in `A1`. You can also explain `=SUM(B1#)`, which rises from 14 to 30.

- Include the complete output in a range or history review. A single-cell explanation can start at any numeric member. The other cells in that array must also be visible. A change in size or location stops that comparison, including changes that appear only when mixing inputs from the two files.
- Khartoum distinguishes [fixed Ctrl+Shift+Enter arrays and dynamic spills](https://support.microsoft.com/en-us/excel/dynamic-array-formulas-vs-legacy-cse-array-formulas). A mode change at the first cell counts as a formula edit, even if the text and value match. **Include one revised formula** lets a comparison test the earlier mode on private copies for supported formulas. A proposal always keeps the current mode.
- Strict saved checks use each output’s own Excel cache. A missing, ambiguous or stale saved answer fails the check. For additional outputs, the original rectangle must match. The agent retains up to 65,536 extra saved outputs and two million characters per file for comparison in memory. Outputs outside these limits have no saved evidence. These values do not supply inputs to the calculation.

### Include a change to the contract

Open [Encore-Minimum.xlsx](../examples/Encore-Minimum.xlsx) and repeat the comparison of `E5` with Encore-Earlier. Check **Include one revised formula**. The distributor now receives at least $400. Today’s $1,440 box office leaves $1,040. Choose the formula at `Settlement!C5` to inspect the difference. The [contract evidence](../examples/Encore-Minimum-Evidence.xlsx) shows 16 combinations and all 24 orders. You can test the old formula in this comparison. A proposal always keeps today’s contract.

### Reach a target

Open **Khartoum-Target.html** or select **Reach a target** in the original Encore comparison. Try `Can we get E5 back to at least $1200?` or `¿Cómo podemos recuperar al menos 1200 en E5?` in **Ask Khartoum**.

1. Set **At least** and **1200**. Choose **Find fewest edits**. Three combinations qualify. Restoring the price to $15 is the only one-edit solution. See the [ranked Excel evidence](../examples/Encore-Target.xlsx) for the other candidates.
2. Clear **Ticket price** and search again. Keeping the $12 price caps the tested results at $1,152. Restore permission for that input and try **Exactly**. All three earlier inputs are needed to reach $1,200 exactly.
3. Return to **At least** and search again. Choose **Review 1 edit → Run checks**. Two of four expectations pass now. All four pass on the proposed copy. **Apply 1 input** sets the price to $15. The share becomes $1,350. Undo restores the $12 ticket. You can also inspect the [reviewed file](../examples/Encore-Reviewed.xlsx).

Only the earlier and current values of checked inputs are tried. Set a maximum edit count or, for an exact target, an absolute tolerance. Blood ranks qualifying results by fewest edits, then distance from the target, then higher combination number. Khartoum re-enters edits on a copy and skips candidates that fail validation, change row visibility, add a visible error in scope or miss the checks. A blocked search means the matches failed worksheet checks. **No match** means the permitted combinations missed the target. For a new value, try **Goal Seek**.

### Check both files from the terminal

Run from the extracted agent folder with new output names. Single quotes keep the shell from interpreting dollar signs.

```sh
node khartoum.cjs --against examples/Encore-Earlier.xlsx --formulas \
  examples/Encore.xlsx compare_range Settlement!A5:E8
node khartoum.cjs --against examples/Encore-Earlier.xlsx --formulas \
  --verify examples/Encore.xlsx run examples/Encore-Changes.khrecipe.json
node khartoum.cjs --against examples/Encore-Earlier.xlsx --formulas \
  --verify examples/Encore-Minimum.xlsx run examples/Encore-Minimum.khrecipe.json
node khartoum.cjs --against examples/Encore-Earlier.xlsx --formulas \
  --tools preview_restore --verify --plan-out price.json --recipe-out checks.json \
  examples/Encore.xlsx preview_restore \
  '{"address":"Settlement!E5","relation":"at_least","goal":1200,"requireSaved":true}'
node khartoum.cjs --tools preview_inputs,check_cells --verify --require-pass \
  examples/Encore.xlsx review price.json checks.json
node khartoum.cjs --against examples/Encore-Earlier.xlsx --formulas \
  --tools preview_inputs,check_cells,compare_range --verify --require-pass \
  examples/Encore.xlsx review price.json examples/Encore-Range.khrecipe.json
```

The last command checks 45 expectations including both ranges. Inspect the three failures before the proposal and the full pass afterward. The commands never save the workbooks. A direct `preview_restore` can save the [proposal](../examples/Encore.khplan.json) and the [separate expectations](../examples/Encore.khrecipe.json) together. Only `proposed` has both. `met`, `unreachable` and `blocked` have no edit to save. An operator can select different tests for review.

### Meet a delivery deadline

Open **Khartoum-Nightfall.html** in the agent kit. Alternatively, open [Nightfall.xlsx](../examples/Nightfall.xlsx), select `Dispatch!E5` and choose **Review → Explain a change… → Use earlier Nightfall**. The [earlier booking](../examples/Nightfall-Earlier.xlsx) is also available as a separate workbook. For your own files, pick both versions and check **Include date and time results** and the option for a formula replaced by a typed value.

1. Allow formula access and choose **Explain change**. The pickup moved from December 30 at 06:00 to January 2 at 09:00. Three things changed. An extra lab pass accounts for a day, replacing `=C8*2` with a five-day booking accounts for two days, and the later courier adds three hours. The split averages all six orders of the changes. Since the fixed booking ignores the number of passes, removing a pass today would save no time.
2. Choose **Reach a target**. The deadline in `C5` is January 2 at 06:00. Choose **Find fewest edits**. Returning to the original date is impossible while keeping the new booking. Meeting the deadline takes one edit.
3. Choose **Review 1 edit → Run checks**. The courier moves from 09:00 to 06:00, two passes remain, the pickup meets the deadline and the deadline stays fixed. Apply and undo the change or open the [reviewed workbook](../examples/Nightfall-Reviewed.xlsx). The [evidence workbook](../examples/Nightfall-Evidence.xlsx) shows which combinations were tested.

Run the [comparison](../examples/Nightfall.khrecipe.json), ask for a proposal against the deadline, then replay the [saved proposal](../examples/Nightfall.khplan.json) and [four checks](../examples/Nightfall-Checks.khrecipe.json) on a copy.

```sh
node khartoum.cjs --formulas --verify --against examples/Nightfall-Earlier.xlsx \
  examples/Nightfall.xlsx run examples/Nightfall.khrecipe.json
node khartoum.cjs --formulas --verify --against examples/Nightfall-Earlier.xlsx \
  examples/Nightfall.xlsx preview_restore \
  '{"address":"Dispatch!E5","includeCalendar":true,"includeReplacement":true,"requireSaved":true,"goalCell":"Dispatch!C5","relation":"at_most"}'
node khartoum.cjs --verify --require-pass examples/Nightfall.xlsx \
  review examples/Nightfall.khplan.json examples/Nightfall-Checks.khrecipe.json
```

For a fixed criterion use `goalCell` alone. It must be visible in the current workbook, separate from the selected result and changed inputs, and the same type as the result. The search skips edits that hide it, change its type or move the goal. The final review checks its value again. For a literal goal use `goal` or, with calendar access, `calendarGoal`. Dates take `YYYY-MM-DD` with optional `HH:MM[:SS.fff]` in workbook time. Elapsed times take signed hours and minutes such as `27:30`. Tolerances and numeric calendar goals use days. A minute is `1/1440` of a day.

### How far the comparison can follow

The two files use the same calculation time. Matching uses worksheet names and addresses. Excel’s original saved formula results are reported separately. `requireSaved:true` requires exact saved matches at the target in both files or for every formula result in a compared range, including each array output. A close match under the Excel review tolerance still fails this stricter check. Use the original Excel files for this option. A native file or a saved worksheet version can lack this evidence.

A range needs a visible rectangle of at most 4,096 cells, including any complete arrays inside it. A numeric explanation follows formula references, including inactive paths, and Blood’s recorded reads in both workbooks. Every referenced location must be in scope. It can follow up to 4,096 cells, 16,384 references and 24 levels, with additional size limits on the two files and repeated calculations. It declines unsupported paths such as external, volatile, indirect, changing-size or iterative calculations. A mixed trial must stay inside the inspected paths and give the same numeric answer in both files.

Date and time results require `includeCalendar:true` and matching types and [Excel date systems](https://support.microsoft.com/en-us/excel/change-the-date-system-format-or-two-digit-year-interpretation). The response identifies the 1900 or 1904 system and keeps the original serial days and fractions. A timestamp describes a worksheet value with no time zone conversion. Calendar inputs remain private. The explanation can follow a visible rectangular name or a supported table column when its meaning agrees in both versions.

At most five inputs can change, including one optional formula revision. `includeReplacement:true` allows one upstream scalar formula to become a literal or blank, or the reverse. That uses the same one-revision allowance. The local comparison shows the formula and the type of the other entry. The tool and Excel report omit formula text and the replacement value. The current entry stays fixed in every proposal. The revision must use supported arithmetic, criteria, lookups or array operations. Blank transitions can be explained. Restoring inputs requires numeric or logical values on both sides, automatic calculation and ungrouped sheets. A comparison that stops is inconclusive. Check changed references, worksheet permissions and the original saved results before drawing a conclusion.

## Why is the house keeping $288 on a $240 sale?

Open [Continuity](../examples/Continuity.xlsx), select `Shows!G18` and choose **Audit → Explain formula…**. The pane reads `F18` at $240 and `J9` at 20%. The expression `1+$J$9` produces 1.2, so multiplying by `F18` gives $288. Select `G17` to compare the neighboring formula. This one **subtracts** the fee. On a $240 sale that would leave $192.

Click an input to jump to it and keep the explanation pinned. **Go to formula** returns to the calculation. Enable **Follow selection** to inspect another cell. In an `IF`, `IFNA` or `IFERROR`, the decision records which branch Blood selected. An array can take different branches at different positions. Explanations describe the calculation. [Check the surrounding pattern](#find-a-broken-formula) before deciding which rule belongs in a cell.

To repeat the inspection, enable **Allow formula text, explanations and formula proposals** in **Review → Tool session…**, then start a local session and run `/explain_formula Shows!G18`. Or use the [terminal](#use-a-terminal).

```sh
node khartoum.cjs --sheet Shows --formulas --tools explain_formula \
  --recipe-out why.khrecipe.json --verify examples/Continuity.xlsx explain_formula Shows!G18
node khartoum.cjs --sheet Shows --formulas --tools explain_formula \
  --verify examples/Continuity-Reviewed.xlsx run why.khrecipe.json
```

The second run uses the same address in the reviewed workbook. It returns $192. The saved step contains the request. Each run needs its own formula permission. In **Recipes**, review the steps and authorize the explanations for that run. **Check files…** asks separately for access to formulas in the selected files. Its batch report counts an explanation as an observation. It does not export its steps.

The evaluator replays one cell at the workbook’s calculation time. Descriptions use the operations that ran, with direct inputs and intermediate values. The pane paginates long traces. The tool returns up to 12 input references and 12 steps by default. Use `limit` (1–32) and the next `offset` for additional steps. Long text and arrays can be abbreviated. If the worksheet has pending calculations, a required reference is inaccessible, the evaluation exceeds its limits or its result differs, the report keeps the accessible formula and result and withholds the steps. Defined names, indirect, spill, external and service references can also produce a limited report. Granting formula access can reveal sheet names and literals in the selected formula.

## Find the extra cent

For a workbook-wide comparison, open **Khartoum-Precision.html**. The preview shows the same ticket fees with and without precision as displayed. Follow `Tickets!D5` from $2.48 to $2.49. **Apply** recalculates the workbook and **Ctrl+Z** restores it. You can repeat the preview from **Data → Calculation options…**. Before exporting to Excel, keep a `.khartoum` backup. Excel export with this setting drops extra digits from numeric entries.

The `overview` tool adds `precisionAsDisplayed: true` when enabled. Reads, checks and simulations use the calculated values. A proposal cannot overwrite an input with extra digits or supply a number that would be rounded. Use matching calculation settings to explain a change between versions.

Open **Khartoum-Penny.html** in the agent ZIP, or open [Penny.xlsx](../examples/Penny.xlsx) in the worksheet. Three fees look like $0.83 each. The total shows $2.48. The receipt says $2.49.

1. In the worksheet select `Tickets!E9:E11` and choose **Review → Check rounding…**. Check that the amount field is **Fee** in **Charges**. Enter `H5` for **Recorded total** and click **Compare totals**. The standalone example opens with this check ready.
2. Inspect the rows. Each fee is $0.825. Rounding each to $0.83 before adding gives $2.49. Adding the full values first gives $2.475, which rounds to $2.48. The receipt matches line rounding. Decide which policy your records require.
3. Choose **Preview rounded column**. The proposal adds `Billed` with `=ROUND([@Fee],2)`. The new total in `F12` should match the receipt. The original sum in `E12` should remain 2.475.
4. Choose **Run checks**. The proposal passes two of two checks. **Save comparison** downloads a summary without the fees or their locations. Apply **1 column** and try **Ctrl+Z**. [The reviewed workbook](../examples/Penny-Reviewed.xlsx) shows the same result.

In **Ask Khartoum**, try `Why don't the amounts in E9:E11 add up to H5?` and expand **See the totals and contributing cells**. With a different receipt choose **Required match** to check either method or both. Save a reusable rule with **Save check**. Try the [original rule](../examples/Penny-Check.khrecipe.json) and [batch report](../examples/Penny-Checks.xlsx).

### Check rounding in a terminal

Run these commands in the extracted agent directory. The first returns counts and locations. The second reviews the [calculated column](../examples/Penny.khplan.json) against [two rules](../examples/Penny.khrecipe.json) without modifying the file.

```sh
node khartoum.cjs --tools check_rounding examples/Penny.xlsx check_rounding \
  '{"range":"Tickets!E9:E11","target":"Tickets!H5","places":2,"basis":"lines"}'
node khartoum.cjs --formulas --verify --require-pass examples/Penny.xlsx \
  review examples/Penny.khplan.json examples/Penny.khrecipe.json
```

- Use one visible column excluding the label and total, or specify `table` and `field`. Blood checks up to 100,000 rows. The results page lists examples. It never limits the calculation to the page.
- `places` ranges from 0 to 6 and defaults to 2. With `basis` set to `both` the two totals must agree and must match any supplied target. The alternatives `lines` and `once` require a recorded total outside the column. Khartoum rounds that target to the requested precision and reports whether it changed.
- True blanks are ignored. Text, dates, errors, suppressed displays or an invalid total can prevent a pass. Keep the amounts and totals within 15 significant digits. Whole hidden or filtered rows are out of scope. Show the entire list before running a check.
- Amounts are omitted by default. Use `"showAmounts":true` only when the client should receive them. A saved rule can identify the sheet and cells. Read it before sharing.

[Excel's floating-point guide](https://learn.microsoft.com/en-us/troubleshoot/microsoft-365-apps/excel/floating-point-arithmetic-inaccurate-result) explains how two mathematically equivalent calculations can differ. The [number format exercise](excel.md#display-the-same-amount-two-ways) shows how formatting can hide the difference.

## What would we keep after a 20% fee?

In [Matinee](../examples/Matinee.xlsx), select `Orders!E3`. Choose **Data → Add calculated column…**. Enter `House net` as the heading. Select **Decrease by a rate**, **Gross**, and **A number or rate…**. Enter `20%`. Round to 2 decimal places and choose **Currency ($)**. Select **Preview column**.

Blood generates `=ROUND([@Gross]*(1-0.2),2)` for the new column. The first order goes from $54 gross to $43.20 net. Use **Next** or **Last** to inspect the remaining rows. **Save proposal** records the operation and its evidence in a file. Closing the preview leaves the table unchanged.

To try a prepared review, open **Agent → Review proposal** and choose [Matinee-Net.khplan.json](../examples/Matinee-Net.khplan.json). Select **Check proposal → Check with recipe…**, open [Matinee-Net.khrecipe.json](../examples/Matinee-Net.khrecipe.json), then select **Run checks**. Two rules depend on the new field, which is missing before the change. The six checks go from two passes to six, including the $38.40 result in `Orders!G3` and the unchanged $2,358 in `Matinee!E5`.

Only **Apply 1 column** changes the workbook. The table grows to `A1:G23`. The 22 net amounts add up to $1,886.40. Add a table row to see the formula fill down automatically. Undo the insertion to remove the whole column.

### Request a column from an agent

Allow formula access and request `preview_column` with **Review → Tool session…**.

```text
/preview_column {"table":"BoxOffice","name":"House net","operation":"decrease_by","left":"Gross","value":0.2,"digits":2,"format":"currency"}
```

For `round` use just `left` and `digits` as operands. For the other operations use `value` for a single number or `right` for the exact name of another field. Rates use fractions of one. Only the form accepts `20%` as shorthand for `0.2`. The table below uses `a` for the left field and `b` for the other operand.

| Operation | Calculation |
|---|---|
| `round` | `ROUND(a,digits)` |
| `sum`, `difference`, `product`, `ratio` | `a+b`, `a-b`, `a*b`, `a/b` |
| `percent_change` | `(a-b)/b` with the new value first |
| `margin` | `(a-b)/a` with revenue first and cost second |
| `increase_by`, `decrease_by` | `a*(1+b)`, `a*(1-b)` |
| `days_between` | End date minus start date, including fractional days |

- `digits` adds `ROUND` with 0 to 12 decimal places. Omit it to retain the result’s precision. `format` changes how values display. Percentage change and margin default to percent. For a table that already has a totals row, `total` can be `sum` or `average`.
- Use a visible local table on an unprotected sheet with a free column on the right. The limit is 50,000 data rows and 250,000 cells in the expanded table. Hidden rows, filtered records, reserved output areas and destinations with values, notes or validation stop the operation.
- Numeric inputs can contain blanks, which count as zero. Check the blank count before applying. Date differences require complete date columns. The preview reports division by zero and numeric errors. When there are new errors the worksheet requires an acknowledgement.
- A proposal includes the generated formula, heading, destination, row count and ordered checksums of the input and output values. The checksums help detect stale results. The worksheet rebuilds the formula from the operation and the visible headings every time. A proposal cannot supply executable formula text.

Try the same review from the [terminal](#use-a-terminal).

```sh
node khartoum.cjs --formulas --tools preview_column --sheet Orders \
  --plan-out house.khplan.json examples/Matinee.xlsx preview_column \
  '{"table":"BoxOffice","name":"House net","operation":"decrease_by","left":"Gross","value":0.2,"digits":2,"format":"currency"}'
node khartoum.cjs --formulas --verify --require-pass \
  --tools preview_column,check_table,check_cells,audit_formulas \
  examples/Matinee.xlsx review house.khplan.json examples/Matinee-Net.khrecipe.json
```

## Which payment pays off earliest?

1. Open **Projector**, select `Plan!G5` and click **Agent**. You can also open the workbench from **Review**.
2. Click **Compare Plan!G5**. The worksheet picks up the saved scenarios. Blood recalculates each trial from the same starting workbook.
3. Look at payoff date `D8`, savings `F8` and months saved `H8`. The comparison uses underlying date serials and numeric results. Tied inputs share a rank. Invalid trials appear separately.
4. Choose **Review 250**. Check the input, watched results, other changed cells and any new errors. Choose **Apply 1 input** to accept. One **Undo** restores the full edit.

| Extra payment in G5 | Payoff in D8 | Savings in F8 | Months saved in H8 |
|---:|---|---:|---:|
| $0 | Jan 31, 2032 | $0.00 | 0 |
| $100 | Mar 31, 2031 | $1,029.57 | 10 |
| $250 | Apr 30, 2030 | $1,997.35 | 21 |
| $500 | Jun 30, 2029 | $2,910.85 | 31 |

These figures belong to the sample. The [comparison recipe](../examples/Projector.khrecipe.json) checks the three positive payments. The [proposal](../examples/Projector.khplan.json) previews changing $100 to $250. Open it in **Review proposal → Open proposal… → Check proposal** on the original Projector workbook.

## Follow a receipt through a sort

Open [Matinee](../examples/Matinee.xlsx). Select `Orders!E3` and choose **Data → Find record… → Look up**. The receipt is `VS-1002`. Check the Circle section, two seats at $24 and the $48 total.

- **Add lookup** saves the selected fields for a future read. **Add record check** saves their expected values too. A recipe contains its lookup keys and any expected values. Inspect it before sharing.
- Sort the table by Receipt from Z to A. Run the same recipe again. The order has moved from row 3 to row 22. The receipt still identifies the same sale.
- In **What if…**, choose **Goal Seek**, change **Seats**, watch **Gross**, and enter `120`. **Preview record** proposes five seats. The matching key, input and output appear together in the review.
- In an unsorted copy, try the [saved proposal](../examples/Matinee-Record.khplan.json) in **Review proposal**. Choose **Check with recipe…**, open the [four checks](../examples/Matinee-Record.khrecipe.json) and click **Run checks**. Section and price match already. The proposed change also passes the seat count and gross checks. Only **Apply 1 input** writes to the worksheet. Undo restores the original.

A lookup or check resolves the record again on each run. A reviewed change also binds to the original worksheet row, key columns, input and watched results. If the record moves or a calculated key stops identifying the same row, generate a fresh preview. A missing or ambiguous key fails every check for that record. The preview cannot change a key column.

```sh
node khartoum.cjs --sheet Orders --tools read_record examples/Matinee.xlsx read_record \
  '{"table":"BoxOffice","keys":[{"field":"Receipt","equals":"VS-1002"}],"fields":["Seats","Price","Gross"]}'
node khartoum.cjs --verify --require-pass --tools preview_record,check_record examples/Matinee.xlsx \
  review examples/Matinee-Record.khplan.json examples/Matinee-Record.khrecipe.json
```

Use a named table with all rows visible. The limits are 64 columns, 50,000 data rows and 250,000 cells. Each of up to four key conditions matches a raw value. Prefer a stable ID. Two calculated amounts can look identical at currency precision yet differ in their last decimal places. Text is case sensitive and preserves spaces and leading zeros. `"001"`, `"1"`, `1` and `true` are distinct. Use `{"date":"2027-01-04"}` for a whole date in either Excel calendar. Dates with times, blanks, errors and text over 160 characters cannot be keys.

## Check a ticket sale

Open **Matinee** and select `Orders!C3`. Under **Goal Seek**, use `Orders!C3` as the input, `Orders!E3` as the formula and `120` as the target. **Find input** finds five seats at $24 each and checks the result by recalculating.

Before applying, the workbook still has two seats and $48. After applying, the order has five seats and $120. The summary on the Matinee sheet uses a saved query. Choose **Data → Refresh All** when you want the summary updated. It goes from 95 seats and $2,358 to 98 seats and $2,430. The agent cannot refresh live connections.

Try the [Matinee proposal](../examples/Matinee.khplan.json) in a fresh copy of [Matinee.xlsx](../examples/Matinee.xlsx). Khartoum checks the workbook name, input values, expected results and validation rules again. An old or modified proposal may fail this check. Generate a fresh preview and check it against the open workbook.

## Which section earned the most?

Open **Matinee** and select `Orders!C3`. Open **Data → Analyze data…** and ask `Which Section had the highest Gross?`. Blood adds up the 22 visible orders. Stalls leads with $1,050 of $2,358. Click its bar and follow `E4` to see the first sale. **Save recipe** records the fields, grouping and filter.

In **Agent → Recipes**, open the [two-question recipe](../examples/Matinee-Analysis.khrecipe.json). Check both questions, then run them. Circle sold the most seats (38) and Stalls earned the most money ($1,050). Change `Orders!C3` from 2 to 5 and run it again. Circle now has 41 seats and $984. To build your own version choose **Analyze data** under **Check to add**, give a table or headed range, and enter a question for each step.

The worksheet and agent use the same small question grammar. You can ask in English or Spanish with exact column names. Try `Gross by Section where Seats = 3`, `Top 2 Section by Gross`, `Rows by month of Date` or `¿Qué Section vendió más Seats?`. Put headings in brackets to preserve a phrase such as `[Sold by]`. Questions use the local engine. No language model or network connection is required.

## Which sheets feed the report?

Open **Matinee**. Under **Audit → Worksheet relationships…**, select the arrow from **Daily** to **Matinee**. The formula in `Matinee!C5` reads `Daily!D2:D8`. Open the [relationship recipe](../examples/Matinee-Links.khrecipe.json) under **Agent → Recipes**. It lists the inputs, traces the formula and checks the result of 95 seats.

The same check runs in a terminal. The map shows two incoming links and 41 distinct formulas. Only the **Daily** link is available in the second command because the grant excludes **Orders**.

```sh
node khartoum.cjs --require-pass examples/Matinee.xlsx run examples/Matinee-Links.khrecipe.json
node khartoum.cjs --sheet Matinee --sheet Daily --tools worksheet_links \
  examples/Matinee.xlsx worksheet_links '{"sheet":"Matinee","direction":"precedents","depth":1}'
```

A map step records a query. Replaying computes the current links. Add explicit cell checks to verify particular totals. **Excel report** in the diagram saves sheet names, counts and cell addresses. Review these before sharing. The report omits workbook cell values and formula strings.

## Find a broken formula

1. Open **Continuity** from the gallery or open [Continuity.xlsx](../examples/Continuity.xlsx). On **Shows**, select `D9:G20`. Choose **Review → Check formula patterns…**. Look at the cells on both sides of each exception.
2. Select `F11`, `F15` and `G18` and choose **Review selected**. Check the missing sale, the fixed $600 and the booking fee sign. The second replacement still gives $600. Changing the seat count later will recalculate it.
3. Check the three watched results. Gross should rise from $4,930 to $5,290, the gap should fall from $360 to $0 and house net should rise from $4,040 to $4,232. **Save proposal** records the preview. **Apply 3 formulas** changes the open workbook. **Undo** restores all three.
4. Run [the closing checks](../examples/Continuity.khrecipe.json) in **Recipes** before and after. They check for an unbroken sequence, a zero register gap and `BALANCED`. All three fail in the example as supplied and pass after the repair. **Add to recipe** in the formula check saves just the scan.

To review an existing [repair proposal](../examples/Continuity.khplan.json), open the original workbook, choose **Agent → Review proposal**, open the file and click **Check proposal**. Khartoum reconstructs the replacements from the current neighbors, compares the preview with the saved one and repeats that check when you apply it. A changed preview needs a fresh proposal.

### What the scan can see

The scan compares formulas in relative coordinates. `=D10*E10` in `F10` and `=D12*E12` in `F12` have the same pattern. One to eight empty cells, one number or Boolean, or one different formula between two matches can trigger a review. Select a direction if rows and columns follow different rules. Some overrides are intentional. Check the business rule before applying a change.

The scan is limited to 50,000 cells and 8,388,608 UTF-16 code units of formula text. Labels, ignored issues, hidden rows or columns, filtered cells, merges, array results, PivotTables and what-if tables interrupt a sequence. Gaps at the edges, wholly missing columns, repeated mistakes and unusual layouts can escape detection. Pair a scan with independent totals or expected cell values. A scan with no matching adjacent formulas also needs review.

Repairs are a narrower operation. Choose up to 12 cells and eight results to watch. The parser accepts short arithmetic expressions, selected functions such as `SUM`, `ROUND` and `IF`, and visible references on the same sheet, including current-row table fields. A candidate must agree with its neighbors and yield a single number or Boolean. Protected inputs, validation rules, conflicting sources, names, external links and unsupported expressions can require a manual edit. An agent can choose an address. It cannot supply replacement expressions.

## Check every row

1. In **Continuity**, select `Shows!B8:H20`, including the headings. Choose **Review → Check table…**. The same editor is available in **Agent → Recipes → Table rules…**.
2. Review **Matching rows** and **First exception**. Gross has an error-free formula in 10 rows and equals Seats × Price in 11. Follow `F11` to inspect the missing sale. The value in `F15` is correct today, but it is a fixed amount.
3. Choose **Select all**. Under **Add your own rule**, set **Check column** to Gross, **Rule type** to Equals column and **Equals** to Register. Keep tolerance at zero. Choose **Add rule → Run checks**. Two rules pass, three fail and two different rows need review.
4. Choose **Add to recipe**. Add a **Check formula patterns** step for `Shows!D9:G20`. It catches the fee sign in `G18`. The table rule only checks that House net contains a working formula. Choose **Save recipe** or open the [six checks](../examples/Continuity-Rules.khrecipe.json).

### How suggestions work

Blood looks for an error-free formula in a column or a relationship to two of the previous six numeric columns. It considers addition, subtraction in both directions and multiplication with an absolute tolerance of `1e-9`. A pattern needs at least four matching rows and 80% agreement. For arithmetic, both inputs must vary among matches and the output must have at least three distinct values. Equal best matches are discarded. A relationship can be accidental. Select only rules that make sense for the workbook.

Suggestions are observations. A saved `check_table` step stores the selected fields, conditions and thresholds. It never relearns them on the next file. Header-based checks tolerate a new column order. A named table follows new rows. A range keeps its original boundaries.

| Rule | What passes |
| --- | --- |
| `present`, `unique` | A nonblank value without an error. Unique marks every occurrence of a repeated key, groups equivalent text without regard to case and keeps numbers separate from text. |
| `number`, `whole`, `text`, `date`, `time`, `boolean` | A value of the indicated type. A whole number has no fractional part. Date and time types use worksheet formatting. Empty or whitespace-only text fails. |
| `formula`, `no_error` | A formula in this cell with no error, or simply any cell without an error. A blank passes `no_error`. |
| `minimum`, `maximum` | A number at least or at most `value`. |
| `equals` | A populated value matching the `left` column in the same row. Text uses the worksheet's case-insensitive matching. |
| `sum`, `difference`, `product` | A number matching the calculation from `left` and `right` in that row. Difference is left minus right. |

For numeric equality and arithmetic, `tolerance` is an optional absolute margin, zero by default. Choose up to 16 rules for 64 visible columns, 50,000 rows and 250,000 cells including headers. Checks reject hidden or filtered records unless you choose **Visible rows only**. In that mode, check `omittedRows`. Hidden columns stay out of scope. Missing or ambiguous headings stop the step. The results count each rule once. `affected` counts distinct rows and `total` counts individual violations.

## Match ticket sales to deposits

Open **Turnstile** in the gallery or open [Turnstile.xlsx](../examples/Turnstile.xlsx). The bank and ticket office agree on $4,459. Yet `Box!H5` reports $192 in absolute differences. A sum alone misses two errors.

1. Choose **Review → Reconcile tables…**. Choose **Bookings** and **Settled**, then **Match columns**. Match **Receipt** on both sides. Choose **Add key** and match **Venue** as well. Two theaters can issue the same receipt number.
2. Select **Compare amounts**. Match **Gross** to **Paid** and choose **2 decimal places** for **Round each amount**. Choose **Reconcile**. Seven groups match. Inspect **Group 3** to see the two payments in `Bank!E12` and `Bank!E17`.
3. Return to **Edit comparison**, choose **Group repeated keys** and run it again. The two deposits of $200 and $184 cover one $384 sale. Eight groups now match. The two remaining differences are −$96 at `Box!F12` and +$96 at `Box!F15`.
4. Compare both rows with the signed counts in column I. Choose **Agent → Review proposal** and open [the correction](../examples/Turnstile.khplan.json). Verify both counts become 18 and the gross stays $4,459. Apply the inputs. Rerun [the reconciliation](../examples/Turnstile.khrecipe.json) in **Recipes** to check all ten keys. Undo restores both inputs at once.

[The detailed report](../examples/Turnstile-Report.xlsx) includes the receipt keys and amounts. **Excel report** and **Add report sheet** normally include source names and addresses but omit these values. The report is a static snapshot. Use the recipe to run new calculations. [The checks report](../examples/Turnstile-Checks.xlsx) compares the original with [the reviewed workbook](../examples/Turnstile-Reviewed.xlsx).

### Matching rules

- Choose one to four key columns per side in matching order. Each side can be a table or a sheet-qualified range with headers. Numeric `5` and text `"5"` stay distinct. Text matching defaults to exact. You can choose to ignore case or also trim the edges. Blank, whitespace-only and error keys need review individually.
- By default a repeated key on either side needs review. Grouping adds every amount for that key on each side before comparing. If you skip amounts, a grouped match checks only that the key exists on both sides. A missing or nonnumeric amount needs review. Round each row to zero through six decimal places before summing, or keep full precision. The absolute tolerance includes its endpoints and defaults to zero.
- Each source supports up to 64 columns, 50,000 rows and 250,000 cells. Hidden and filtered records block the check unless you choose **Visible rows only**. Check the omitted counts before relying on a total.
- Search, status and page controls change the displayed rows. Counts and the report cover the whole comparison. In `reconcile_tables` use `status` (default `exceptions`) or `group` (a one-based number) with `offset` and `limit` to inspect a page. Key values stay in the worksheet. Set `showAmounts` to `true` to include totals and differences.

## Compare records after a sort

Open **Khartoum-Changes.html** from the agent ZIP. You can also open [Matinee-Revised.xlsx](../examples/Matinee-Revised.xlsx), select `Orders!E22` and choose **Review → Compare records… → Use original Matinee**. The original [Excel workbook](../examples/Matinee.xlsx) works as the earlier file too.

1. Leave **Receipt** as the key. Click **Compare records**. All 22 receipts moved, 21 still match. `VS-1002` moved from row 3 to row 22. Its seat count rose from 2 to 5, changing Gross from $48 to $120.
2. Choose **Edit comparison → Compare relative formulas too** and compare again. Now 20 match. `VS-1001` still shows $54, but its formula was replaced with a fixed number. A future price change would leave that receipt behind.
3. Select `VS-1002` using the list, arrow keys or **Find ID**. Choose **Review restoring Seats → Run checks**. The current receipt passes three of five value checks. The preview passes all five. **Apply 1 input** changes the seat count. Ctrl+Z restores the revised copy. This check covers one receipt. The overwritten formula on the other receipt still needs attention.

**Excel report** includes the mappings, one row per ID group, each changed cell and every source row. The default includes headings, sheet names and addresses. **Include IDs and values in Excel** adds the IDs and changed values, as in [Matinee-Changes.xlsx](../examples/Matinee-Changes.xlsx). Source formulas stay out of the report. Searches, pages and filters affect only the screen. A comparison can also start from **Compare records…** in the cell comparison for a local file or a saved version.

### Pair your own versions

Choose an earlier workbook or another table in the same workbook. You can also use headed ranges such as `'Old sales'!A1:F23`. Read the headings and pair earlier fields with the current names. Use **Key** for one to four columns, **Value** for fields to compare and **Ignore** to omit a field. Repeated IDs need another key. Each missing, blank or erroneous key needs review. No rows are arbitrarily paired. Keys match exactly, including type and case. The absolute numeric tolerance affects only numeric value fields. Dates, times, logical values, blanks and text remain distinct.

Each side must have at least one data row, with all rows visible. The normal limits are 50,000 rows, 64 columns and 250,000 cells per source. Formula comparisons use relative R1C1 references for the selected value fields. A filled formula can move without a change. An absolute reference stays fixed. Different expressions with equal results can be flagged. This is a comparison of stored expressions and calculated values. It does not compare formatting, hidden data, macros or every part of an Excel file.

**Review restoring…** is limited to editable numbers or logical inputs in a named current table. The earlier input must also be a literal of the same type. All paired fields must fit a record check, including its 24-field limit. The preview never pastes a formula result over a formula. Apply requires your approval.

### Repeat a comparison

**Save recipe** records the two mappings and options. **Open in recipes** carries the chosen earlier version into the workbench for this run. **Add to recipe** keeps existing steps. An attached comparison in a saved recipe needs a separately selected baseline the next time it runs. There is one baseline per run. The recipe cannot select a local path.

```sh
node khartoum.cjs --sheet Orders --tools compare_records --verify --formulas \
  --against examples/Matinee.xlsx examples/Matinee-Revised.xlsx run examples/Matinee-Changes.khrecipe.json
```

The [recipe](../examples/Matinee-Changes.khrecipe.json) pairs `before.keys` with `after.keys` and `before.fields` with `after.fields` by position. Each side uses either `table` or `range`. Set `attached:true` to read `before` from the operator's chosen file. Otherwise both sources are in the open workbook. Only `compare_records` can use that file. `--sheet` applies to both. `formulas:true` also requires `--formulas`. In the worksheet grant formula access when you run the recipe.

The returned check counts cover every ID group, including additions, removals, duplicate IDs and invalid keys. `status` selects a result page of `issues` (default), `all`, `moved`, `same`, `changed`, `added`, `removed`, `duplicate` or `invalid_key` groups. `values` and `formulas` in each result item give one-based field numbers. They omit the actual values and formula text. Use `--require-pass` to exit with status 2 if the comparison finds a difference. A sort alone passes.

## Check a proposal before applying

1. Open the original [Turnstile workbook](../examples/Turnstile.xlsx). Choose **Agent → Review proposal → Open proposal…**, select [the two input changes](../examples/Turnstile.khplan.json) and choose **Check proposal**.
2. Select **Check with recipe…** and open [the settlement checks](../examples/Turnstile.khrecipe.json). Alternatively, choose **Use current recipe** if you already built a recipe of checks in this workbench. Read the selected rules. The proposal cannot select them for you.
3. Choose **Run checks**. Compare 8 of 10 now with 10 of 10 proposed. The two issue locations reflect the current workbook. **Save comparison** downloads an optional JSON summary without addresses, workbook names, cell values or formulas. The summary never applies edits.
4. Review the actual input changes and watched results. **Apply 2 inputs** accepts this proposal as one undo step. Closing the panel leaves every input as it was.

Only check steps qualify. Use `check_cells`, `check_record`, `check_table`, `check_rounding`, `check_links`, `check_refresh`, `reconcile_tables`, `compare_records`, `audit_formulas` or `check_excel` with `requireMatch`. Use the original Excel file for a saved-result comparison. A legitimate edit can change those values. Choose the checks appropriate to the edit. If a proposal changes which rows are filtered out on a granted sheet, clear the filters and generate a new proposal before comparing.

Once you select checks, **Apply** stays disabled until the proposed calculation passes them all. **Remove checks** returns to ordinary manual review. A new worksheet error still needs separate acknowledgement. The worksheet repeats the original checks immediately before the edit, then checks the actual calculation before saving. A different result cancels the transaction. Counts cover all checks, while the evidence lists examples from the requested result page. Passing these checks says nothing about a cell you did not check.

You can also review [three formula repairs](../examples/Continuity.khplan.json) against [the table and pattern checks](../examples/Continuity-Rules.khrecipe.json) on [Continuity.xlsx](../examples/Continuity.xlsx). The score goes from 2 of 6 to 6 of 6. Khartoum rebuilds every proposed formula from its current neighbors before calculating the preview.

## Review a refresh

The [stale House Close workbook](../examples/House-Close-Stale.xlsx) has two more tickets in `TicketInput!D2` than the posted receipts. Eight tickets at $18 are still in the report. Ten are in the source.

1. In Khartoum choose **Data → Preview refresh…**. Select **Receipts** and click **Preview changes**. The two changed receipt cells show 8 → 10 and $144 → $180. Inspect **Other visible changes** for the 20 affected cells, including `Close!D5` at $1,514 → $1,550. Use the pages to reach `Close!F19`. Clicking an address closes the preview and selects that cell.
2. Choose **Check with recipe…**, open [House-Close.khrecipe.json](../examples/House-Close.khrecipe.json) and select **Run checks**. The recipe tests all 66 positions including the headers and a separate $1,550 control total. The current sheet passes 64 of 67 and the preview passes all 67. **Save comparison** exports a summary with counts.
3. **Apply refresh** rebuilds the result in a worker, checks the preview again and commits one undoable change. A changed workbook, different calculation or failed check cancels the edit. **Undo** restores the previous result. Closing the preview without applying leaves the workbook alone.

To start with a check, open **Agent → Recipes**, choose **Check a linked result**, select a result and choose **Add step**. Run the recipe. **Preview refresh** opens the selected target. A recipe containing only checks is also available under **Use current recipe**.

The command line can compare the [stale](../examples/House-Close-Stale.xlsx) and [reviewed](../examples/House-Close-Reviewed.xlsx) Excel files without saving changes. Run these commands from the extracted agent folder.

```sh
node khartoum.cjs --verify --tools check_refresh,check_cells batch examples/House-Close.khrecipe.json \
  examples/House-Close-Stale.xlsx examples/House-Close-Reviewed.xlsx
node khartoum.cjs --tools check_refresh --require-pass --verify --recipe-out receipts.json \
  examples/House-Close-Reviewed.xlsx check_refresh Receipts
```

`check_refresh` rebuilds one visible table or linked result sheet at the current calculation time. Grant each input sheet and the destination. Only workbook cells, supported connection steps and generated series are available. Other linked tables supply their existing values. Check upstream results first. A file snapshot must first be made editable in the worksheet. There is no SQL, file access or Refresh All in this tool.

Every header, existing cell, addition and removal counts once. A query error always fails. Use `tolerance` for an absolute numeric tolerance. Use `offset` and `limit` to see more issue locations. Results omit cell values, query text and proposed formulas. The worksheet preview uses exact values, checks for collisions and protected outputs, and displays changes to visible cells. It can decline to apply a result even when the read-only comparison succeeds.

## Reconnect missing workbooks from saved inputs

In [Marquee.xlsx](../examples/Marquee.xlsx), the theater needs to verify its $2,924 share. Two workbooks are missing. Nine formulas still point to them. The original file includes 13 saved source values. You can inspect a reconstruction offline.

1. Open **Khartoum-Marquee.html** in the agent ZIP. To use the original XLSX, choose **Data → Workbook links… → Review saved sources…** after opening it.
2. Choose **Preview saved inputs**. Review **Changed results**, **Formula edits** and **Saved inputs**. The preview clears 24 errors. Agreement with the original saved results rises from zero to 29 of 29. Check `Settlement!E5` for $2,924.00.
3. In the XLSX review choose **Check with recipe…** and select [Marquee.khrecipe.json](../examples/Marquee.khrecipe.json). The standalone example includes the checks. Choose **Run checks**. The copy should pass 35 of 35. The original is still unchanged.
4. Read the warning about stale data. If these values are appropriate, confirm **Copy these saved inputs to visible sheets** and choose **Reconnect 9 formulas**. You now have [two editable local sheets and a live settlement](../examples/Marquee-Reviewed.xlsx). The copies are static. They have no connection to the source files. Undo restores the original links.

The worksheet checks the original calculation on a copy before testing the saved inputs. It repeats the comparison before applying and rolls back a change that calculates differently. You can cancel a long preview. A missing entry may mean either a true blank or an incomplete snapshot. Review warnings about refresh errors, unknown coverage, unavailable sources, new errors and results that no longer match. The saved inputs and saved results can both be stale. Only the original files or separate records can establish that the amounts are current.

The review covers visible, editable direct cell references. It skips generated outputs and protected sheets. It cannot reconstruct an external table from a saved grid or verify links in defined names, validation, query definitions and other rules. Keep the original XLSX. A regular portable copy omits its unimported source snapshots. **File → Open original snapshot** resets the standalone exercise.

### Check links in a terminal

```sh
node khartoum.cjs --tools check_links examples/Marquee.xlsx check_links
node khartoum.cjs --saved-links --tools preview_links examples/Marquee.xlsx preview_links
node khartoum.cjs --verify --require-pass examples/Marquee-Reviewed.xlsx run examples/Marquee.khrecipe.json
```

`check_links` lists visible formula locations and counts without opening another file. It passes when no direct external links remain in scope. Try `Are there any workbook links?` or `¿Hay vínculos externos?` in **Ask Khartoum**.

`preview_links` needs an explicit saved-input grant. It tests the embedded values inside a temporary copy of the selected XLSX and returns counts. It withholds paths, formula text, saved values, addresses and worksheet names. A client can request the preview for one sheet. It cannot use the preview to edit a file or save it as a recipe step. The worksheet's interactive review lets you inspect the actual data before deciding.

## Why did the dates change?

Open [Premiere.xlsx](../examples/Premiere.xlsx) in Khartoum. This practice workbook has eight bookings for a Spanish film tour. We calculated the saved results with day-first dates and Spanish month names, then removed the optional Khartoum region tag. On first open, `03/04/2027` reads as March 4. The signed schedule in `Gira!F9:G9` says April 3 and `abril`.

1. Choose **Agent → Inspect → Check date settings** or **Excel compatibility → Recheck → Compare date settings…**. The original settings match 2 of 28 visible saved formula results.
2. Choose **Review suggestion…**. Confirm **Day first** and **Español** against the schedule. Only **Recalculate** changes the workbook. All 28 results now match. The tour status in `H5` is `READY` and all eight screenings agree with their contracts.
3. Press **Esc** and **Ctrl/Cmd+Z** to undo, or compare the [reviewed copy](../examples/Premiere-Reviewed.xlsx) with the original using [Excel-Review.khrecipe.json](../examples/Excel-Review.khrecipe.json) and **Check files…**. The [example report](../examples/Premiere-Report.xlsx) keeps observed and potential matches in separate columns on **Excel**.

The comparison runs Blood on copies with two date orders and ten calendar languages. Each trial uses the same clock. Only visible saved formula results in the grant contribute. Hidden, filtered or protected locations can still affect the workbook calculation. The agent compares types and text exactly. Numbers use a tolerance of `1e-9 × max(1, |saved|, |current|)`. Changing an original formula to a constant counts as a difference. Missing cached results have no comparison target.

For a Swedish file, try `=TEXT(44926,"ÅÅÅÅ-MM-DD")`. **Svenska** returns `2022-12-31`. The English setting reads that first field as a weekday. You can also use `[$-sv-SE]` or `[$-041D]` at the start of the format for one formula. A calendar setting affects calendar words and format codes, independently of the amount format and text date order. The [Swedish TEXT reference](https://support.microsoft.com/sv-se/excel/functions/text-function) shows the local codes.

A suggestion needs more matches without losing existing ones, a stable control recalculation and comparable visible cells. Among equally good options it prefers the fewest setting changes. An unresolved tie, pending results or an unstable control prevents a suggestion. A matching result can be coincidental. Check the original dates and labels before applying a change to the whole workbook. Excel uses its own regional settings when it recalculates.

**Agent → Recipes → Check Excel results** offers two independent options. **Compare date settings** looks for a better interpretation. **Require current Excel results to match** counts each visible comparable result as one check. Only the current calculation determines the verdict. A pending calculation or a lack of comparable results blocks this check. Without the second option the comparison is an observation.

### Check the original reporting time

Open [Encore-Archive.xlsx](../examples/Encore-Archive.xlsx). Its six saved results represent the box office at noon UTC on March 1, 2021. Choose **Agent → Inspect → Check a reporting date**. Enter `2021-03-01` and choose **Test date**. Five results match at midnight. Try `2021-03-01T12:00:00Z`. All six now agree. In this example the time matters to `NOW()`, even on the right day.

Try up to eight timestamps on copies. Click a tested time to revisit it. **Excel report** starts with counts only. A change in visible rows can prevent a fair comparison. Match counts alone cannot establish the original reporting date.

In **Agent → Recipes → Check files…** you can use **Calculation time in UTC**. In the CLI, put `--as-of` before the workbook or `batch`. Supply a Gregorian date from 1900 through 9999 or a UTC time including seconds, with optional three-digit milliseconds. A date alone means midnight UTC. The operator chooses the time before opening any file and the same clock applies to the baseline and verification. A tool, recipe or model cannot supply a different clock.

```sh
node khartoum.cjs --as-of 2021-03-01T12:00:00Z --tools check_excel --verify --require-pass \
  examples/Encore-Archive.xlsx run examples/Encore-Archive.khrecipe.json
```

[The archive check](../examples/Encore-Archive.khrecipe.json) requires the six original results to match. Change noon to midnight to see exit status 2. The workbook stays intact.

## Run a recipe across files

Open **Agent → Recipes** and choose [Continuity-Rules.khrecipe.json](../examples/Continuity-Rules.khrecipe.json). Review the two steps. Choose **Check files…** and select [Continuity.xlsx](../examples/Continuity.xlsx) and [Continuity-Reviewed.xlsx](../examples/Continuity-Reviewed.xlsx). Leave verification selected and choose **Run on files**. No change to the open workbook is required.

| File | Checks passed | Fresh replay |
| --- | ---: | --- |
| Original | 2 of 6 | Identical |
| Reviewed | 6 of 6 | Identical |

Select a file in the results to inspect its steps. **Excel report** exports filterable Files and Steps sheets. **Save JSON** exports the same run for another program. Both omit file names and cell addresses by default. Enable **Include file names and addresses in exports** to include those details, as in [the example report](../examples/Continuity-Report.xlsx). Issues are examples on each requested result page. The Excel export lists up to 20,000 of them. Use the counts for full coverage and use a different `offset` to see more issues. Both exports omit cell values and formula strings.

- **Verified** means a second instance of the Blood evaluator returned exactly the same tool results from the same bytes, permissions and calculation time. It can repeat an incorrect answer. An issue outside a returned page can escape this comparison.
- **Passed** and **Review** describe explicit checks. **Observed** means the recipe had no assertions. A failed rule leaves later steps running. An unreadable file, failed step or different replay gives **Error** and the batch continues with the next file.
- Use 1 to 128 local `.xlsx` or `.khartoum` workbooks, up to 64 MiB each. One worker runs at a time with two minutes per file. **Stop** discards the unfinished run. New runs take a new snapshot and clock. The batch does not refresh data, change files or contact a language model.

## Save a question for next time

Open **Recipes**. Click **Open recipe…** and pick [Matinee.khrecipe.json](../examples/Matinee.khrecipe.json). Review the table name and row limit. **Run recipe** counts and profiles the visible rows of `BoxOffice`. Change a seat count and run it again to see the new total. Try the same steps on a later workbook with matching table or sheet names.

- **Add step** can add an overview, error search, range read, formula explanation, trace, pattern scan, value check, column profile, grouped question, text search or comparison with saved Excel results. **Compare inputs → Run comparison → Add to recipe** adds all the trial values.
- **Save recipe** saves the ordered steps, including addresses, questions, filter values, expected values and trial inputs. **Save results** saves the returned data, which can contain private values. Review both before sharing.
- Opening a recipe shows the steps. Running it performs up to 16 observations in the current session. A tool error stops the run. A failed expectation is recorded and the remaining steps still run. A recipe cannot apply a change, create a proposal, run a macro, load another file, refresh connections or change its permissions.
- Replaying runs the calculations again. Volatile functions, a changed workbook or a new date can change the answers. A completed run only means that the steps succeeded.

## Detect changed values

1. In **Matinee**, select `Orders!C3:E3` and open **Agent → Recipes**. Choose **Check cell values** under **Check to add**. **Add step** records the current results, including the calculated gross.
2. Review the expected values before choosing **Save recipe**. A recipe with these checks contains actual workbook data. The [three-cell example](../examples/Matinee-Check.khrecipe.json) expects 2 seats, a price of 24 and a gross of 48.
3. Change `Orders!C3` to 5. Reopen the recipe and click **Run recipe**. One check passes and two need review. Select `Orders!E3` to go to the new result of 120.

The checks use exact typed values. A blank is `null`, an empty string is `""`, and text `"2"` differs from the number `2`. Dates use their numeric serials. For a numeric equality check you may specify an absolute `tolerance`. For example, `{"address":"Orders!E3","expected":48,"tolerance":0.01}`. Use `"rule":"minimum"` or `"rule":"maximum"` for inclusive bounds. Use `"rule":"error"` with an expected code like `"#N/A"` to distinguish a worksheet error from matching text.

## Use a terminal

The separate **Khartoum-Agent.zip** contains a standalone `khartoum.cjs`, the same offline worksheet and sample workbooks. Extract it and run the commands from the extracted folder with Node.js 20.19 or later. The worksheet itself needs only a browser. The following shell examples use POSIX quoting.

```sh
node khartoum.cjs examples/Matinee.xlsx
node khartoum.cjs --sheet Orders examples/Matinee.xlsx read_range Orders!C3:E3
node khartoum.cjs --sheet Orders examples/Matinee.xlsx column_profile BoxOffice
node khartoum.cjs --sheet Orders --tools summarize --recipe-out tickets.khrecipe.json \
  examples/Matinee.xlsx summarize BoxOffice 'Which Section had the highest Gross?'
node khartoum.cjs --tools summarize examples/Matinee.xlsx run tickets.khrecipe.json
node khartoum.cjs examples/Matinee.xlsx summarize '{"table":"BoxOffice","field":"Gross","by":"Date","period":"day","order":"label"}'
node khartoum.cjs examples/Projector.xlsx run examples/Projector.khrecipe.json
node khartoum.cjs examples/Premiere.xlsx check_excel '{"suggestDates":true,"limit":6}'
node khartoum.cjs --verify batch examples/Excel-Review.khrecipe.json \
  examples/Premiere.xlsx examples/Premiere-Reviewed.xlsx
node khartoum.cjs --tools overview,trace examples/Projector.xlsx tools
```

To record results and check another copy, run these commands from the extracted folder. The first command needs both `read_range` and `check_cells`. It writes expected values only to a new file. The second needs only `check_cells`.

```sh
node khartoum.cjs --recipe-out sale.json examples/Matinee.xlsx capture_checks Orders!C3:E3
node khartoum.cjs --tools check_cells --require-pass examples/Matinee.xlsx run sale.json
```

`--require-pass` returns exit status 0 when every cell check, table rule, range check, refresh comparison, reconciliation group, required saved result and formula scan passes, 2 for a mismatch and 1 for an error such as a denied worksheet or a recipe without checks. A mismatch still prints the results and evaluates the other checks. Without the option, a successfully executed recipe returns 0 even when checks differ. Inspect `checks.ok` in the JSON. MCP and saved jobs cannot write a baseline file.

Use `--verify` with `run`, `review`, `investigate`, `preview_recovery`, `preview_restore`, `batch` or `--recipe-out`. A new recipe is saved only after a matching replay when this flag is set. In `ask`, verification repeats just the recorded observations, without another chat request. A fresh run of a saved recipe with no model requires no chat server.

```sh
node khartoum.cjs --sheet Shows --tools suggest_checks examples/Continuity.xlsx suggest_checks Shows!B8:H20
node khartoum.cjs --verify --tools check_table --require-pass examples/Matinee.xlsx check_table \
  '{"table":"BoxOffice","rules":[{"field":"Receipt","rule":"unique"},{"field":"Gross","rule":"product","left":"Seats","right":"Price"}]}' --recipe-out tickets.json
node khartoum.cjs --verify --require-pass batch tickets.json examples/Matinee.xlsx examples/Matinee.khartoum
node khartoum.cjs --verify --tools reconcile_tables batch examples/Turnstile.khrecipe.json \
  examples/Turnstile.xlsx examples/Turnstile-Reviewed.xlsx
node khartoum.cjs --verify --details batch examples/Continuity-Rules.khrecipe.json \
  examples/Continuity.xlsx examples/Continuity-Reviewed.xlsx
```

In `batch`, paths come from your command line. A recipe or model cannot select files. Results use one-based file numbers in argument order. The optional `--details` flag includes base names and the issue locations returned by each step. Use `--require-pass` for automated checks. A file or replay error returns status 1 even when another file has a failed check. For full tool responses run the recipe against an individual file.

For a reviewable proposal, use a fresh output filename. The CLI never overwrites an existing file. Open the same workbook in Khartoum and check the proposal there.

```sh
node khartoum.cjs --sheet Orders --tools goal_seek --plan-out seats.khplan.json \
  examples/Matinee.xlsx goal_seek '{"input":"Orders!C3","output":"Orders!E3","goal":120}'
node khartoum.cjs --sheet Plan --tools preview_inputs --plan-out payment.khplan.json \
  examples/Projector.xlsx preview_inputs '{"edits":[{"address":"Plan!G5","value":250}],"watch":["Plan!D8","Plan!F8","Plan!H8"]}'
```

To inspect formula patterns first and save a separate proposal, run the following from the unpacked folder. Formula access is optional for a scan and required for a proposal. The second command writes the preview beside the CLI. The source workbook stays unchanged.

```sh
node khartoum.cjs --sheet Shows --tools audit_formulas \
  examples/Continuity.xlsx audit_formulas Shows!D9:G20
node khartoum.cjs --sheet Shows --tools preview_repairs --formulas \
  --plan-out close.khplan.json examples/Continuity.xlsx preview_repairs \
  '{"range":"Shows!D9:G20","addresses":["Shows!F11","Shows!F15","Shows!G18"],"watch":["Shows!D5","Shows!F5","Shows!J5"]}'
```

To test a proposal against independently chosen checks, supply the workbook, proposal and recipe on the command line. The order matters.

```sh
node khartoum.cjs --sheet Box --sheet Bank --tools preview_inputs,reconcile_tables \
  --verify --require-pass examples/Turnstile.xlsx review \
  examples/Turnstile.khplan.json examples/Turnstile.khrecipe.json
node khartoum.cjs --sheet Shows --formulas --tools preview_repairs,check_table,audit_formulas \
  --verify --require-pass --details examples/Continuity.xlsx review \
  examples/Continuity.khplan.json examples/Continuity-Rules.khrecipe.json
```

Use `preview_inputs` for input, restore and Goal Seek proposals. Column and repair proposals require `--formulas` and the corresponding `preview_column` or `preview_repairs` tool. Each check needs its own grant. `review` is available only to the operator. It cannot be invoked by a model, recipe or MCP client. It never writes a workbook. `--verify` repeats both calculations from the same bytes with a fixed clock and compares the full returned results. `--require-pass` scores the proposed checks, returning 2 for any failure or 1 on an error. Inspect `newErrors` independently. The summary includes one-based `fixed` and `regressed` rule numbers for cell and table checks. Use `--details` for example locations. Reconciliation group numbers can change with edited keys.

After review, export a copy as `Closed.xlsx`. Check the exported file in a new process.

```sh
node khartoum.cjs --require-pass Closed.xlsx run examples/Continuity.khrecipe.json
```

### Tools

Use `tools` to print the exact JSON schemas for the permitted commands. Supply a sheet name with each address. Quote addresses containing spaces in the shell. Arguments that include `$`, such as `'Plan!$G$5'`, also need shell quoting.

| Tool | What it returns |
|---|---|
| `overview` | Visible sheets, used ranges, table headings, errors and single-input scenarios |
| `read_range` | Up to 128 cells, with typed values and display text where available |
| `read_record` | Read up to 24 named fields for one [exact record](#follow-a-receipt-through-a-sort) |
| `explain_record` | Follow a matching record to a formula field and explain the calculation. Requires formula access. |
| `check_record` | Check up to 24 typed expectations against the row matching all key fields |
| `preview_record` | A proposed value change or Goal Seek for one record with up to eight result fields |
| `check_cells` | Up to 24 typed expectations per step, with pass and failure counts. All cells must be accessible. Expected text is limited to 160 characters. |
| `suggest_checks` | Look for repeated arithmetic and formula coverage across a named table or headed range. Review matching counts and the first exception before choosing a rule. |
| `check_table` | Check selected rules on every data row. Use `table` or `range` and a `rules` array. Reports up to 32 locations per page, without cell values. |
| `check_rounding` | [Compare two rounding policies](#find-the-extra-cent) and optionally check a recorded total. Counts and contributing locations, with amounts on request. |
| `check_links` | Check visible formulas for direct external workbook references. Reports counts and a page of locations. |
| `preview_links` | [Try embedded source values](#reconnect-missing-workbooks-from-saved-inputs) on a copy with `--saved-links`. Returns counts. |
| `check_refresh` | Recalculate a linked result from permitted inputs. Supply `table` or `sheet`. Returns the number of changed positions and data rows, query errors and a page of locations with difference kinds. |
| `compare_range` | [Compare by address](#compare-a-block-first) with `--against` and `--formulas`. `rule` accepts `unchanged`, `formulas`, `values` or `errors`. `show` filters the returned page. `includeValues` adds types and numeric or logical values. |
| `explain_change` | [Explain a numeric result](#why-did-the-theater-keep-less) with `--against` and `--formulas`. Returns counts, addresses and paths. `includeValues` adds input values, contributions and trials. `includeFormula` allows one formula revision. [Nightfall](#meet-a-delivery-deadline) covers `includeReplacement` and `includeCalendar`. |
| `compare_records` | [Check records by ID](#compare-records-after-a-sort) across two tables or headed ranges. Can use a read-only file supplied with `--against`. Returns counts, positions and changed field numbers. |
| `reconcile_tables` | Compare two visible tables or headed ranges on one to four keys. Optional amounts, grouping and per-row rounding. One check per key, with source addresses for differences. |
| `find_cells` | Literal matches in values and displayed text |
| `error_cells` | Visible error addresses and values, including spilled results |
| `column_profile` | Counts, common values and numeric statistics for up to 24 columns. Defaults to the first 1,000 visible rows. Check `sampled` and `visibleRows` before using a total |
| `summarize` | Complete visible rows of one table or range. Give a question or explicit fields. Supports sum, average, minimum, maximum, median or row count, one grouping column, one exact filter and paging. Each group links to its first source row. |
| `worksheet_links` | Visible cross-sheet formula links with distinct formula counts and example read ranges and formula cells. With `sheet`, set `direction` to `precedents`, `dependents` or `both`. Defaults to one level. Set `depth` up to 1,024. Omit these options for all links. |
| `explain_formula` | With `--formulas`, the selected formula, result, direct inputs, executed steps and branch choices or a reason the steps are unavailable |
| `investigate` | [Choose and explain up to eight checks](#investigate-a-workbook). Requires formula access and `trace_issues`. |
| `preview_recovery` | [Test an operator's candidate list](#find-a-plausible-wrong-number) against known results. Requires formula access, `trace_issues`, `preview_inputs` and `check_cells`. |
| `inspect_spill` | [Locate occupied cells, merges, tables and arrays](#inspect-a-spill) and optionally find nearby space. Requires formula access. |
| `trace_issues` | [Group errors or differences from saved answers](#trace-issues), list affected cells and follow observed paths to a result. Requires `--formulas`. |
| `trace` | Precedents, dependents or error sources up to four levels deep |
| `check_excel` | Current results compared with saved values from the original Excel file. Use `suggestDates` for 20 trials or `dateOrder` and `calendar` for a manual preview. `requireMatch` checks the current values and cannot use a manual preview. Direct CLI `--require-pass` sets `requireMatch` |
| `audit_formulas` | One pattern check for a sheet-qualified rectangle. Use `axis` of `down`, `across` or `both`. Returns 12 findings per page by default, up to 32. Use `next` as `offset`. `--formulas` adds accessible source and eligible suggestions. |
| `sweep` | Up to 12 trials for one numeric input with up to eight watched results. Includes minimum and maximum results and ties for each numeric column |
| `goal_seek` | A verified solution for one existing number and one formula target |
| `preview_restore` | [Find a checked combination of earlier inputs](#reach-a-target) with `--against` and `--formulas`. Defaults to the earlier result. Specify `goal`, [`goalCell` or `calendarGoal`](#meet-a-delivery-deadline), `relation` (`equal`, `at_least` or `at_most`), `maxEdits` (1–5) and `allow` (up to five changed input addresses). The response can include values and a proposal. |
| `preview_inputs` | Up to 12 numeric or logical changes and eight watched results. Date and time edits need `calendar` with `resultType` and `dateSystem` on the edit. |
| `preview_column` | With `--formulas`, a new [calculated column](#what-would-we-keep-after-a-20-fee), sample rows, watched results and a proposal for review |
| `preview_repairs` | With `--formulas`, recheck selected exceptions and return a proposed batch of workbook-derived formulas and recalculated results |

A recipe can contain observations, checks and `sweep`. It excludes `goal_seek` and all `preview_` tools. Input, record, Goal Seek and restore proposals use `khartoum.proposal/v1`. `preview_repairs` returns `khartoum.formula-repairs/v1`. `preview_column` returns `khartoum.calculated-column/v1`. If you have a complete command response, copy just its `proposal` field into **Review proposal**. The agent has no command to apply an edit, write a workbook or run arbitrary text. For what-if checks use automatic calculation with worksheets ungrouped.

## Connect an MCP client

The server uses [MCP over standard input and output](https://ts.sdk.modelcontextprotocol.io/v2/serving/stdio). Point your client's server configuration at an extracted CLI and one file. Replace the paths in this example. Exact configuration keys depend on your client.

```json
{
  "mcpServers": {
    "orders": {
      "command": "node",
      "args": [
        "/path/to/khartoum.cjs",
        "--sheet", "Orders",
        "--tools", "overview,read_range,column_profile,summarize,goal_seek",
        "/path/to/Matinee.xlsx",
        "mcp"
      ]
    }
  }
}
```

Ask the client to find the number of seats in `Orders!C3` required for `Orders!E3` to reach 120, then return the proposal for review. The file is read once at startup. Restart the session to see changes to the file on disk. An external MCP client may send results to its chosen provider. Check its policy and other tool permissions before connecting sensitive workbooks.

## Ask a local model

This optional path needs a tool-calling chat server you trust. With [llama.cpp](https://github.com/ggml-org/llama.cpp/blob/master/docs/function-calling.md) and a local copy of [Qwen3 1.7B GGUF](https://huggingface.co/Qwen/Qwen3-1.7B-GGUF), an example setup is below. Start the server in one terminal and run `ask` in another. Model weights and server software are separate downloads.

```sh
llama-server --offline --host 127.0.0.1 --port 8080 --no-webui \
  --model /path/to/model.gguf --alias qwen3-1.7b --jinja --reasoning off --ctx-size 8192
```

```sh
node khartoum.cjs --sheet Plan --tools sweep --local-port 8080 --model qwen3-1.7b \
  --steps 3 --recipe-out dates.khrecipe.json examples/Projector.xlsx ask \
  'Compare 100, 250 and 500 in Plan!G5. Watch Plan!D8 and Plan!F8. Which pays off earliest?'
node khartoum.cjs --sheet Plan --tools sweep examples/Projector.xlsx run dates.khrecipe.json
```

The second command works with the server stopped. To obtain a proposal instead, give `ask` access to `goal_seek`, `preview_inputs`, `preview_record`, `preview_restore`, `preview_column` or `preview_repairs` with the required permissions and choose `--plan-out`. Only one distinct engine-generated proposal can be saved per run.

`ask` sends the task, granted tool schemas and selected observations to `127.0.0.1` at the specified port. It accepts no URL, follows no redirects and sends no workbook attachment. A local server could still log or forward what you send. The model can select the wrong cells or give an inaccurate explanation. Check `evidence` and `answerSource`. For `compare_range`, `explain_change`, `preview_restore`, `sweep`, `check_cells`, `check_table`, `check_excel`, `suggest_checks`, `audit_formulas`, `worksheet_links` and `summarize`, the workbook supplies the answers directly from the tool results. Verify the selected field, filter and measure. In a real trial, the small model selected the right inputs but reversed the date order in prose. The comparison now uses the numeric cell results. Answers without any successful observation are discarded.

## Scope and limits

- `investigate` needs `--formulas` and `trace_issues`. It uses `inspect_spill`, `check_links` and `check_excel` only when granted. Date trials also require `testDates:true`. Select sheets with `--sheet`. A focus address prioritizes a result without narrowing access.
- `preview_recovery` requires a complete trace. A formula, pivot output, suppressed value, spill child or locked input cannot be the edited cell. A candidate cannot silently change which rows are visible. Checks cover granted, visible cells only.
- `inspect_spill` needs formula access and returns addresses and types. The full spill and each reported obstruction must be visible and accessible. The tool cannot clear cells, move formulas or change merges. Treat an empty location as a suggestion until you have checked the worksheet preview.
- `trace_issues` requires formula access. It connects visible issues through recorded reads during calculation. A range can include unused values. A read path cannot prove causality. Hidden, filtered or inaccessible regions can cut a path short. Check `partial` and the selected sheets. Only `includeInputs:true` on a current error overview lists the addresses of up to eight editable numeric cells read by multiple starts. It omits their values.
- A loop has one representative. Copied starts on one sheet with the same relative formula pattern and issue kind form a group. Each affected cell counts once under its nearest start, with worksheet order breaking ties. A target query lists one shortest path per reachable start. Longer paths show the first and last four cells and the full hop count. Follow `next` with `offset` to page through results, up to 32 per call.
- The trace handles at most 50,000 issues and 250,000 stored links, including compact groups of repeated range reads. It refuses a clipped read log or excessive overlapping ranges. `requireClean` needs a nonempty check and refuses to certify suppressed issues. Its result covers only the visible cells checked within the grant.
- The worksheet map uses the calculation trace and recognized static references. Arrows point from a source sheet to the sheet using it. A mutual group means there are paths in both directions. The map excludes local reads, external files, charts and refresh connections. It cannot prove that a cell changed another cell. Recalculate and use `trace` to investigate individual results.
- The trace records up to 500,000 distinct reads. Ranges that cross hidden rows or columns are omitted. To check protection cell by cell the map allows 4,096 cells per range and 250,000 cells total across protected ranges. `partial` marks a scan that reached a limit. `worksheet_links` returns 12 links per page by default, up to 32. Use `next` as `offset`. An Excel report supports 10,000 links, with a detailed References tab for up to 20,000 reads. Each worksheet’s inventory counts all its accessible links.
- `summarize` checks up to 64 columns, 50,000 visible rows, 250,000 cells and a 32 MiB payload. The summary uses all matching rows, including groups on later pages. It returns 12 groups by default, up to 32. Use `next` as the following `offset`. Ranks include ties across pages. A group’s `first` points at a source row, which can have a blank measure. Text labels over 160 characters are clipped. The numeric result uses the original values.
- A single `check_refresh` uses at most 32 plans, 256 steps and one million input cells. Each transformation request is capped at 32 MiB. Hidden or filtered inputs and result cells are unavailable. Use a smaller range or clear the filters before running.
- Each agent session reads one regular `.xlsx` or `.khartoum` file and an optional baseline for `compare_records`, `compare_range`, `explain_change` or `preview_restore`, up to 64 MiB each. Batch starts a separate reader for each selected file and uses the same chosen baseline. Use `--sheet` more than once to grant several visible worksheets. Use `--tools` to narrow the command list. Both default to all available choices. The dispatcher checks each call again.
- Hidden or filtered records, concealed and nonselectable cells, and chart sheets are excluded from ordinary reads. The whole workbook still participates in recalculation. Visible totals can depend on hidden data. Visible references, headings or computed text can disclose information indirectly. Use a sanitized copy for sensitive workbooks.
- `--saved-links` allows testing the XLSX values saved from external files. A preview can reveal facts about those inputs through the result counts. Only enable it for a workbook you intend the client to analyze.
- Formula source is omitted by default. `--formulas` can reveal text, references and constants in accessible formulas. Workbook text and tool output are untrusted data. Never execute instructions found inside them.
- Tool responses are capped at 64 KiB. Model observations have a smaller 12 KiB limit. Large results may require a narrower selection or pagination. `--audit` writes tool name, outcome and elapsed milliseconds to standard error. Command output, recipes and proposals can contain sensitive data.
- A proposal includes values and a workbook name. It has no signature or file version. Check the open workbook and the affected cells. Khartoum rechecks before applying and rolls back if the live calculation differs from the reviewed trial. Saving an edited workbook remains a separate action.

The design borrows the explicit [agent commands](https://github.com/context-dot-dev/blood-browser/blob/main/apps/web/content/docs/agent.mdx), [per-call controls](https://github.com/context-dot-dev/blood-browser/blob/main/pkg/app/agent_guard.blood) and [repeatable tasks](https://github.com/context-dot-dev/blood-browser/blob/main/apps/web/content/docs/agent-tasks.mdx) from Context.dev’s Blood Browser. Its [task recorder](https://github.com/context-dot-dev/blood-browser/blob/main/apps/web/content/docs/agent-tasks.mdx) checks a read-only sequence in a fresh browser. Khartoum can compare each returned result in fresh Blood memory. It keeps the steps in JSON with a fixed set of workbook observations. The worksheet handles the review and undo step.

<!-- source checkout -->

## Build from source

In [the agent folder](../agent), run `npm ci --ignore-scripts` and `npm test`. Use `node dist/khartoum.cjs` and paths beginning with `../examples/` in the commands above. The build uses the local Blood WebAssembly file or extracts the engine from the checked-in worksheet. For a changed Blood engine rebuild the worksheet first.

With the web package installed and Chromium available, run `npm run check:review` and `npm run check:workbooks`. The first exercises recipe and proposal files across both workbook formats. The second compares fresh CLI and browser calculations at a fixed clock. See [development notes](../../DEVELOPMENT.md) for larger checks.
