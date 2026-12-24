# Iterating on the Blood interface

Open the [local sandbox](review/play.html). It uses the same self-contained HTML as frame 01.

## Working together

- In **01**, edit `Expenses!D2`, open **Compare**, run **SQL → Live vs saved**, then return to Sheet and choose **Save to bucket**. Try the **Redis → Consumer groups** workflow with the resulting event. The guide is the small red book. **Reset demo** or reloading restores the sample data.
- Use **F6** and **Shift+F6** to move between worksheet controls, the grid and the sheet tabs. The grid announces the active address and displayed value. **F2** edits a sample amount.
- Click the horse mark to try **Appearance** from any workspace. Choose **Preview**, then toggle **Original** and **Preview**. Copy the line under **Share settings**. If clipboard access is unavailable, use the operating system's Copy action on the selected text.
- Paste the line into a note beside the screen you want to change. Add a cell or control, what you were trying to do and what you expected. Example — `Blood / Touch / OpenMono / Strong`, phone, “I need to see the March total while adjusting Boarding.”
- Paste the same line into **Appearance** in the full app. Review and choose **Apply** to keep it in that browser. Cancel restores the prior look. Fonts or colors set explicitly on cells take priority.
- The identity strip, color and type samples, desktop designs **02–05** and phone designs **06a–06c** are editable layers. Select individual labels, cells and controls. Charts and the horse mark are vector layers. Duplicate a screen to try another layout without losing the baseline.

**01 is an in-memory design sandbox.** It has a small formula evaluator, a limited SELECT grammar, a sample join, version copies, simulated key operations and consumer groups. It never contacts the filesystem, Vault, a cloud bucket or a production database. Actions such as **Copy to sheet** copy a result once. The full app supplies the actual calculation engine, protocols, persistent objects and refresh links.

Board edits and source files are independent. A change to an editable layer is design feedback. Change the corresponding source, rebuild, test, and update just the affected frame or layers. When publishing a new prototype, first compare the board’s current HTML with the last uploaded version to preserve anyone else's changes.

## Building the frames

In the source tree, build the app once as described in [Development](../../DEVELOPMENT.md). Run these commands from this directory with `CHROME` set if Chromium is outside Playwright's cache.

```sh
python3 build.py
node test.cjs
node capture.cjs
MOBILE=1 node capture.cjs
```

`build.py` combines the shared navigation, theme, appearance controls, charts, comparison tools, SQL editor and stream dialogs with the in-memory models in `prototype.js`, `workers.js` and `calc.js`. It produces `review/play.html`, `review/identity.html` and `review/tokens.html`. The HTML frame must stay under 200,000 characters. Font and icon licenses travel with it.

`test.cjs` uses a scripts-only sandbox. It checks formula edits, row totals, keyboard navigation, theme transfer, versions, database queries and event acknowledgement. It also checks chart fit after resizing.

`capture.cjs` uses a fresh, disposable Vault. `layers.cjs` converts rendered controls to editable HTML fragments, keeping text separate. The capture writes under `review/` and puts diagnostic PNGs in the system temporary directory. These scripts have no board credentials and never change the remote board.
