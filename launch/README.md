# Khartoum / The recount

Watch [One Horsepower](output/Horsepower/One-Horsepower-X.mp4) or the [phone edit](output/Horsepower/One-Horsepower-Vertical.mp4). Change the speed in the [playable worksheet](output/Horsepower/One-Horsepower.html) after downloading it, or inspect [the Bloodshot source](horsepower/README.md).

See [400 workbooks](benchmark/README.md) for the 48-second benchmark film, its Blood timeline and the public measurements.

A 24.8-second launch walkthrough, composed for 16:9 and 9:16 at 30 fps. The on-screen edits and results come from an isolated browser session on [Khartoum](https://khartoum.jcgarzar.workers.dev/). The film features sample data. The keys are a 3D title sequence.

## Rebuild

Use Linux, [Blood 0.0.19](https://github.com/anomalyco/blood/releases/tag/v0.0.19), Python 3.12, Cairo, a C++17 compiler with OpenMP, and FFmpeg with libx264 and AAC. Run from this folder. The first build fetches two pinned Blood libraries.

```sh
python3 -m venv .venv
. .venv/bin/activate
python3 -m pip install -r requirements.txt
sh render.sh
```

Outputs land in `output/`. Rendering resumes from intermediate frames and video segments in `.cache/`. After changing an input, move that cache aside before rebuilding.

## Edit

- The cut points, timing, easing, and spring response are in `motion/film.blood`. It writes one row per frame using Anomaly's [motion](https://github.com/anomalyco/blood/tree/v0.0.19/pkg/motion) and [timeline](https://github.com/anomalyco/blood/tree/v0.0.19/pkg/timeline) packages.
- `keyboard.cpp` renders the curved switch caps, lighting, and focus. `art.py` supplies the legends, font masks and optical effects. The red emblem and wordmark come from the Khartoum project.
- `composite.py` projects the captured screens, overlays the annotations, reframes shots and writes the SRT. Both videos have visible English captions. The SRT is optional for players or translation.
- `soundtrack.wav` is the final mix of original synthetic narration and instrumental music made with Sound. `encode.py` combines the mix with the frames. Keep the track and picture at 24.8 seconds for this edit.
- `poster.py` renders the widescreen and vertical covers. The included OpenMono and Anton fonts are distributed under their respective OFL notices. See the Lucide notice for icons in the UI.

## Replay the demo

In Expenses, change March boarding in D2 from 1800 to 2500. D10 uses `=SUM(D2:D9)` and changes from $4,280 to $4,980. Open SQL, choose Workbook sheets and run the following query to total the underlying rows again.

```sql
SELECT SUM(Mar) AS March
FROM Expenses
WHERE Category NOT IN (
  'Total expenses', 'Budget', 'Remaining'
)
```

The query returns 4980. It excludes the subtotal, budget, and remaining rows.
