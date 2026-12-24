# Khartoum After Hours

An ASMR walkthrough of [Khartoum](https://khartoum.jcgarzar.workers.dev/) in 36.8 seconds. The horse is fast asleep, his rent just went up $700, and the spreadsheet still needs balancing.

## Watch

The widescreen and vertical cuts share the same stereo mix. The camera framing and interface crops change with the format. Each film runs for 1,104 frames at 30 fps with visible English captions. The SRT transcribes the voice. The WebVTT file also describes the rain and keystrokes for the audio-only edition.

The app shots use sample data. Changing March boarding to $2,500 in Expenses!D2 brings the total in D10 to $4,980. The formula is `=SUM(D2:D9)`. A SQL query double-checks the total using the same rows and leaves the subtotal, budget and remaining balance out of the sum.

## Rebuild from source

Use Linux, Blood 0.0.19, Python 3.12, Cairo, FFmpeg with libx264 and AAC, and a C++17 compiler with OpenMP. From the folder containing `keyboard.cpp`, run

```sh
python3 -m venv .venv
. .venv/bin/activate
python3 -m pip install -r requirements.txt
sh night/render.sh
```

The first build fetches the pinned [motion](https://github.com/anomalyco/blood/tree/v0.0.19/pkg/motion) and [timeline](https://github.com/anomalyco/blood/tree/v0.0.19/pkg/timeline) packages. Rendering resumes from frames and segments in `.cache/night`. Move that directory aside before rebuilding after any input change. Finished movies, covers and captions are written to `output/ASMR`.

## Edit

- `night/motion/film.blood` controls the shot lengths, camera motion, chart and switch travel. The S, Q and L keys bottom out at frames 738, 768 and 801.
- `night/after_hours.py` maps the captured interface to the new timing and handles color and dissolves. `composite.py`, `art.py` and `keyboard.cpp` supply the shared renderer.
- `night/window.py` builds the rainy glass. `night/titles.py` lays out the titles and captions. `night/poster.py` measures the first three seconds of the mix for the cover waveform.
- Sound generated the original whispered narration, keyboard recording and rain. The mix uses gain adjustments, EQ and stereo placement. The source archive includes the finished stereo WAV. You can replace it with another 36.8-second mix and update the cue times.
- OpenMono and Anton are distributed with their OFL notices. The Lucide notice covers the icons in the app captures.
