# Khartoum · 400 workbooks

[Watch and inspect the results](https://khartoum.jcgarzar.workers.dev/benchmarks/) · [36-second short film](../output/Benchmarks/Khartoum-Benchmarks-Short.mp4) · [Short captions](../output/Benchmarks/Khartoum-Benchmarks-Short.vtt) · [Soundtrack](../output/Benchmarks/Khartoum-Nocturne.mp3)

A 48-second film built around real Excel forum workbooks. A school timetable changes 121 results when one input changes. A show organizer calculates aggregate awards across multiple classes in an actual horse show. The [wide cut](../output/Benchmarks/Khartoum-Benchmarks.mp4) and [portrait cut](../output/Benchmarks/Khartoum-Benchmarks-Vertical.mp4) each run at 30 fps with the same [English captions](../output/Benchmarks/Khartoum-Benchmarks.vtt). The [wide cover](../output/Benchmarks/Khartoum-Benchmarks-cover.png) and [portrait cover](../output/Benchmarks/Khartoum-Benchmarks-Vertical-cover.png) are made from the closing shot.

[Kit Langton’s launch](https://x.com/kitlangton/status/2135472599459320165) inspired the shift from a miniature scene to luminous type and animated benchmarks. The instrument, mechanical key, knight, water, charts, application captures and instrumental score were made for Khartoum.

## Reading the film

The [X draft](../output/Benchmarks/Launch-post.txt) highlights one load test. Its [optional first reply](../output/Benchmarks/Launch-reply.txt) links to the [horse show](https://khartoum.jcgarzar.workers.dev/benchmarks/#case-35742) and a [school timetable edit](https://khartoum.jcgarzar.workers.dev/benchmarks/#case-50916) where Calc was faster. Share any case with `#case-` followed by the case ID. For files excluded from timing, the link opens the import and save record.

The [SRT file](../output/Benchmarks/Khartoum-Benchmarks.srt) is ready for video editors and caption uploads. Both aspect ratios share the same timing. The offline player embeds the WebVTT version.

| Time | On screen |
|---|---|
| 0:00 | A geared dial ticks forward. A chess knight presses Enter. |
| 0:04 | The title rises over a reflection. |
| 0:08 | The offline worksheet and the names its Blood engine exports. |
| 0:12 | 400 completed SpreadsheetBench Verified files open in Khartoum. Each paper icon represents one file. |
| 0:14 | The structural screen retains 126 files with 11,729 formulas. |
| 0:16 | Count entire workbooks whose formulas match every saved result. Higher is better. |
| 0:20 | Measure loading cells and calculating 85 shared workbooks, with 27 trials per workbook. |
| 0:24 | Change one input in each of 45 workbooks. |
| 0:28 | A seven-day school timetable. Add one to B2 and 121 results change. |
| 0:32 | All three engines recalculate that edit in case 50916. |
| 0:36 | Load 2,155 formulas from the horse show scoring workbook, case 35742. |
| 0:40 | The camera pulls back from the switch. The film closes with the app address. |

The [benchmark protocol](../../benchmarks/real/README.md) describes the selection, interfaces and timing boundaries. SpreadsheetBench is a task benchmark. These are our own engine measurements on its completed workbooks, separate from the official task score. The recorded answers can be stale. Opening a file does not establish that all its formulas are correct.

The agreement chart uses a 0–126 scale. The timing charts start at zero and use the largest time on that chart as the upper bound. Their numbers give median milliseconds, lower is faster. For groups we first take each file's median, then the median across files. LibreOffice Calc includes the cost of local UNO calls. The other two APIs run in Node. Read the full [per-case results](../../benchmarks/results/verified.json) to see every observation and exclusion. The [offline charts](../../benchmarks/report.html) also include the separate synthetic controls.

The [SpreadsheetBench](https://github.com/RUCKBReasoning/SpreadsheetBench) case data comes from Zeyao Ma et al. and the Verified team with Shortcut.ai. Counts and case labels are adapted under [CC BY-SA 4.0](https://creativecommons.org/licenses/by-sa/4.0/). Only the application's built-in demo appears in captures. The calendar, counters and moving bar textures are illustrations drawn from the public IDs and aggregate counts.

## Rebuild

Use Linux, Python 3.12, Cairo, Node 22, Chromium from Playwright, FFmpeg 6.1 with libx264, AAC, libvpx-vp9 and libopus, and the official Blender 4.0.2 Linux build with Cycles and OpenImageDenoise. Install Blood 0.0.19 or set BLOOD_BIN to its executable. Run from this folder.

```sh
npm --prefix ../../khartoum/web ci
(cd ../../khartoum/web && npx --no-install playwright-core install chromium)
npm --prefix ../../benchmarks ci
python3 -m venv ../.cache/benchmark-env
. ../.cache/benchmark-env/bin/activate
python3 -m pip install -r requirements.txt
BLENDER=/absolute/path/to/blender sh render.sh
```

The 480 full-size ray-traced frames take most of the time. Each lands in the cache only after its render completes. Re-running `stage.sh wide` or `stage.sh portrait` skips finished frames. If the camera, timing or set changes, move the corresponding `../.cache/benchmark/render` or `../.cache/benchmark/portrait` folder aside first. The edit stores intermediate H.264 reels in that same cache. To revise just the wide charts after a complete build, run these commands.

```sh
node ../../benchmarks/report.cjs
node capture.cjs
python3 cut.py wide numbers ident assemble
python3 cover.py wide
sh viewer.sh
```

The film files land in `../output/Benchmarks/`. The viewer script also creates `../../release/Khartoum-Benchmarks.html`, a self-contained film with chapter links, descriptive captions and interactive charts. Selecting a chapter sets the workbook, chart and statistic to match the film. Changing a dropdown pauses playback so you can inspect a different result. The standalone [interactive report](../../benchmarks/report.html) works without the film.

The final step, `python3 kit.py`, packages both full-resolution films, cover images, captions, the independent charts, native and XLSX reports, and anonymized results into `release/Khartoum-Benchmark-Kit.zip`. The ZIP has a SHA-256 manifest. Regenerate both workbooks with `npm --prefix ../../benchmarks run workbook` after replacing any measurements.

## Publish to Cloudflare

Use Node.js 22, Python 3, Playwright Chromium and FFmpeg. From this folder, run `npm --prefix ../../khartoum/web ci`, `npm --prefix ../../khartoum/agent ci` and `npm --prefix ../../benchmarks ci`. The committed film files are sufficient for deployment. The Blender render is needed only to revise the 3D scenes.

`sh release.sh short` builds a Worker with the worksheet at the root and the 36-second cut at `/benchmarks/`. Replace `short` with `wide` for the 48-second film, or `both` to include the portrait download. The script rebuilds the local agent, verifies the benchmark reports and checks playback, chapter navigation, captions, agent previews, function search, downloads and the main app through local Wrangler on two screen sizes. To deploy to the configured Khartoum Worker, append `publish` to the command. The check must pass before upload. The script uses an empty staging directory and copies only the files explicitly named in [site.cjs](site.cjs).

### Changelog and One Horsepower

The [changelog](https://khartoum.jcgarzar.workers.dev/changelog/) renders [CHANGELOG.md](../../CHANGELOG.md) at build time. Dates use `## YYYY-MM-DD · Heading` with the newest first. Use `###` subheadings, paragraphs, flat lists or simple tables with links, bold text and inline code. Separate blocks with blank lines. The page links to the [short film](https://khartoum.jcgarzar.workers.dev/changelog/#one-horsepower). Download the notes as [Markdown](https://khartoum.jcgarzar.workers.dev/changelog/CHANGELOG.md) or a [printable PDF](https://khartoum.jcgarzar.workers.dev/changelog/Khartoum-Changelog.pdf). Both use absolute links.

During assembly, `changelog-pdf.cjs` uses the web project’s Chromium installation to print the staged page. It serves the fonts, mark and poster from the same build with all other requests blocked. The site test checks each link in the PDF against the Markdown and downloads both copies through Wrangler.

`python3 -B changelog-media.py` prepares two browser encodes from the clean master, a cover and an offline ZIP. The full-resolution originals, caption files and playable worksheet are in [Horsepower](../output/Horsepower/). The player uses the film’s version of the app. Publishing checks the media, notes and downloads through local Wrangler.

[Workers static assets](https://developers.cloudflare.com/workers/static-assets/billing-and-limitations/#range-requests) return the entire file for byte ranges. [film-stream.cjs](film-stream.cjs) prepares a [native HLS playlist](https://developer.apple.com/documentation/http-live-streaming/deploying-a-basic-http-live-streaming-hls-stream) for each player. FFmpeg copies the MP4 tracks into separate short files so a compatible browser can seek by fetching one segment. Other browsers can play MP4 or WebM. Both pages still use static assets. Local publication tests check playlist lengths, fragment types, response bytes, and the number of video and audio packets against the original MP4.

### Current compatibility

[The compatibility report](https://khartoum.jcgarzar.workers.dev/compatibility/) belongs to the installed build. The film uses the earlier timed build. To publish a different app, first refresh its [compatibility checks](../../benchmarks/real/README.md#regenerate-the-evidence). On an unchanged checkout the published files are sufficient.

The site builder checks the report against the offline app digest. It rewrites the two workbook links for the Worker and hashes the inline script for the report’s content security policy. The public folder serves just the report, [Excel workbook](https://khartoum.jcgarzar.workers.dev/compatibility/Compatibility.xlsx) and [Khartoum workbook](https://khartoum.jcgarzar.workers.dev/compatibility/Compatibility.khartoum). A [function link](https://khartoum.jcgarzar.workers.dev/compatibility/#formulas/function/XLOOKUP) uses a fragment. Searching needs no server requests.

[The live sheet](https://khartoum.jcgarzar.workers.dev/scorecard/) opens the **Lookup** tab in a separate browser library. The site rebuilds the workbook from the public counts and requires an exact match with the downloadable native file, including all top-level fields. Only the opening tab changes. An embedded copy occupies the empty portable data slot of a second Vite page. It uses the same offline setting and script hashes as the main worksheet. The release test checks for any other changes, edits `B2`, reloads, opens the original as a copy and checks that the main worksheet kept its library.

[The offline kit](https://khartoum.jcgarzar.workers.dev/compatibility/Khartoum-Compatibility.zip) contains the chart page, live worksheet, native and Excel files, Markdown changelog, notices and seven data files. The packager redirects worksheet and data links to local files. The test compares each file with the public results, verifies the [download checksums](https://khartoum.jcgarzar.workers.dev/compatibility/SHA256SUMS.txt) and the internal manifest, disables network access and follows the report link into the working sheet. To try the ZIP, extract the whole folder before opening `Report.html`.

### Local agent and starter

[The agent page](https://khartoum.jcgarzar.workers.dev/agent/) shows three recorded calculations. At build time [agent-page.cjs](agent-page.cjs) reads the bundled Intermission example, checks the candidate results against a receipt and reruns the proposal. The page uses CSS to switch between those results. **Try it in Khartoum** opens a fresh investigation in the real worksheet.

To build and test the same starter separately, run the following from the repository root after installing the dependencies above.

```sh
npm --prefix khartoum/agent run build
python3 scripts/package_agent.py --starter
python3 scripts/verify-agent.py --starter
```

The starter includes one offline worksheet, a Node CLI, examples, recipes, notices and checksums. Omit `--starter` from both Python commands to include 13 individual walkthroughs. The Cloudflare build recreates the smaller archive from its file list and publishes a [checksum](https://khartoum.jcgarzar.workers.dev/agent/SHA256SUMS.txt). Files added to a user's examples folder stay local.

## Where to edit

- [motion/film.blood](motion/film.blood) uses pinned Blood motion and timeline packages to direct the cuts, spring, gear positions, chart entrances and camera travel. Its 1,440 rows drive both cuts.
- [stage.py](stage.py) builds and lights the miniature with independent camera framing for each orientation. [cover.py](cover.py) sets the key art using the same geometry.
- [capture.cjs](capture.cjs) opens clean offline Chromium contexts. It checks the engine’s binary fingerprint against the recorded measurements and reads the exact exported function list. The portrait cut uses a phone viewport.
- [graphics.py](graphics.py) reads the raw observations, checks medians, draws each chart and projects the worksheet captures. [optics.py](optics.py) handles type, light spread, grain and color.
- [mix.py](mix.py) edits two original recordings generated with Sound. The acoustic waltz in `score.flac` features a solo cornet, mandolin and chamber strings. `mechanism.flac` supplies the three clicks, keypress and final chess piece. The mix brings up the quieter section under the charts and places each impact on a picture frame. Both sources are lossless 48 kHz stereo. The finished [Khartoum Nocturne](../output/Benchmarks/Khartoum-Nocturne.wav) measures −17.2 LUFS integrated and −2.3 dBTP.
- [cut.py](cut.py) encodes the picture, writes the chapter markers and captions, and combines the reels with the final soundtrack.
- Bodoni Moda and IBM Plex Mono are distributed under the OFL. Their notices are in [fonts](fonts). The horse mark comes from [Khartoum](../../khartoum/web/mark.svg).
