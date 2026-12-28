# One Horsepower

A 36-second Khartoum short, drawn in [Bloodshot](https://github.com/anomalyco/bloodshot). The wide film is 1920 × 1080. The phone edit is 1080 × 1920. Both have 1,080 frames at 30 fps. The title came from the very first line of the narration.

**Play the worksheet** by opening `One-Horsepower.html` from the publishing kit in a desktop browser. Set B2 to 0, −1 or 8. Pause the preview and press the arrow keys with the slider focused to step through the values. Open the native or Excel workbook to inspect the same formulas without the player.

## What the spreadsheet does

One row represents one exposure. On the Gallop sheet, A7 starts at frame 0. B7 calculates travel in metres with `=$B$5+A7*$B$2/$B$3`. B2 is speed, B3 is frames per second, B4 is stride length and B5 is the starting position. C–F take the remainder of travel divided by stride, subtracting a different delay for each hoof inside `MOD`. For example, E7 is `=MOD(B7/$B$4-0.395,1)`. A hoof lands at phase zero.

The standalone workbook runs Khartoum’s Blood WebAssembly engine. The player chooses the closest of 66 Bloodshot poses using the four circular phases. Each speed button edits B2 and rebases B5 in a single operation to keep the current pose. Hand edits to B2 leave B5 alone. The player cycles through the rows under the current settings. It does not play back the film’s edits, soundtrack or breaking glass.

`workbook.cjs` performs five takes using the same engine. It checks all 4,320 phases, then writes one row per frame in `gallop.tsv`. There is no header. Columns are frame number, travel, left hind, right hind, left fore, right fore and speed.

| First frame | B2 in m/s | Action |
| ---: | ---: | --- |
| 0 | 2 | The clock, the sheet and four travelling pointers |
| 486 | 0 | The camera circles the frozen gallop |
| 551 | −1 | The horse runs backwards |
| 722 | 8 | He breaks out of a cell |
| 1001 | −1 | Undo cuts to the wordmark |

For the film, Bloodshot evaluates 3D poses at shutter open and close. Each foot follows its own path. Thigh, shin and fetlock transforms solve from those targets. The rotating dial, reflections, sparks, coat, tack, mane, tail and individual flying cell fragments are procedural. The worksheet captures come from the offline app. Magnified tables and formula edits are typeset for the camera. The horse breaks a worksheet into 178 moving fragments and emerges onto a second grid at sunset. `#SPILL!` is a visual joke.

The phone edit uses the same exposure numbers. Bloodshot tracks the horse’s head, frames the hooves in a separate strip and cuts to a recording of the player in a phone-sized browser. It redraws the formula bar, values and end card for portrait. The finishing step in `grade.cjs` grades the chase in linear light. It rolls off bright reflections on the moving grid and door while keeping the red enamel distinct. A light spatial filter evens out noise in the gallop and chase without mixing adjacent frames. The captions are added after the grade.

## Render from the source ZIP

Extract the whole ZIP including `launch/.cache/bloodshot` into a new directory. Run these commands there on Linux x86-64 with Docker. Building the image and fetching the compiler and studio require network access. No account or token is needed. Mount just the extracted project directory.

```sh
docker build -t khartoum-horsepower - < launch/horsepower/Containerfile
docker run --rm --user "$(id -u):$(id -g)" -v "$PWD:/project" khartoum-horsepower sample
```

This checks the entire timeline and renders seven small, ungraded stills under `launch/output/Horsepower/Sample`. To pick frames, add `-e STILLS=f114,f338,f865` before the image name. To draw the complete film, replace `sample` with `all`. Allow roughly a day for CPU path tracing on a two-thread machine. Allow 20 GB for the image, compiler, intermediates and movies. The rendering scripts resume complete PNGs, so use an empty frame directory when changing the scene or its inputs.

| Task | Result |
| --- | --- |
| `verify` | Assemble and compile the film, then check the wide film, projection and both covers |
| `sample` | Verify, then render small stills |
| `draw` | Render the wide PNG sequence to `launch/.cache/bloodshot/final` |
| `cover` | Draw both cover images using a separate lens on frame 114 |
| `vertical` | Build a lossless RGB reel from the wide PNGs, check the portrait timeline and render it |
| `finish` | Encode all three MP4s from both frame sequences and the finished FLAC |
| `all` | Verify, draw, make covers, reframe and encode |
| `audit` | Decode and inspect the finished cuts for flashes, flicker, cue timing and audio levels |

`One-Horsepower-X.mp4` and `One-Horsepower-Vertical.mp4` have visible dialogue. `One-Horsepower.mp4` has an optional English subtitle track. The SRT and WebVTT files include sound descriptions. The captions printed on the video cover speech alone. `finish.sh` decodes each movie to the end, checks its audio and video lengths, frame count, colour tags and tracks, then renames it. The optional `audit` step puts the Bloodshot reports in `launch/.cache/bloodshot`. Its flash limit is two per second. Read the reports for advisory small-area motion warnings and deliberate holds. The script cleans up each full-frame decode after a successful scan. To retain them, set `KEEP_DECODE=1` and allow several more gigabytes per movie.

The FLAC is the finished stereo mix. Sound generated the original synthetic voice, score and effects. `sound.cjs` documents the edit, including footfalls triggered by cell values. Remaking the mix from scratch would require the separate recording sessions, which are omitted.

## Edit the film

The numbered Blood files concatenate in filename order to form one program in `src/examples/flagship/horsepower.blood` in a dedicated Bloodshot checkout. The source ZIP includes the Gallop data, the final mix, the logo, the screen textures, 60 desktop inserts and 60 lossless mobile frames. The build fetches Bloodshot at [813049a](https://github.com/anomalyco/bloodshot/tree/813049a7564e07e7aff98d71305625f06a2da430), which pins its own Blood 0.0.23 compiler. No changes to that engine are required.

- `01-track` reads the cells and interpolates the wrap from 1 to 0.
- `02-sculpture` to `04-horse` build and articulate the enamel horse.
- `05-jib` to `07-run` set the lights, track the horse and fracture the worksheet.
- `08a` through `08e` draw the sheet, callouts, typography, covers and phone edit.
- `09-film` cuts between the shots and declares the projection, poster and vertical switches.

For an existing native Bloodshot build, install its Linux media and rendering dependencies, run its `./scripts/bloodshot setup`, export `STUDIO` as its absolute checkout path and run `bash launch/horsepower/render.sh sample`. Use a scratch checkout. The command stages the film and assets inside it. The encoder needs Node.js 22 and FFmpeg with libx264, libx264rgb, AAC and libass. The font files come from the pinned checkout.

To rebuild the interactive companion, overlay the `launch/` tree on [the original Khartoum checkout](https://github.com/juancgarza/khartoum/tree/7aea6c6b9a28065c30db5201238ccd687d69b0e8). The checked-in app includes Wasm. Use Node.js 22 and Chromium. You can set `CHROME` to the absolute path of an installed binary. The capture pass uses FFmpeg with WebP and SVG decoding.

```sh
(cd khartoum/web && npm ci && npx --no-install playwright-core install chromium)
bash launch/horsepower/render.sh sheet
docker run --rm --user "$(id -u):$(id -g)" -v "$PWD:/project" khartoum-horsepower poses
bash launch/horsepower/render.sh capture
```

Re-run the film render with fresh frame directories after changing the data. `FRAMES` and `VERTICAL_FRAMES` accept absolute paths. With a finished checkout, `node launch/horsepower/package.cjs source kit` writes the two archives with SHA-256 manifests. Check an extracted archive with `sha256sum -c SHA256SUMS` from its root.

[Kit Langton’s Bloodshot launch](https://x.com/kitlangton/status/2136585468942893119) inspired the shift from explanation to action. The gallop drew on [Muybridge’s equine motion studies](https://www.nga.gov/artworks/136536-plate-number-626-gallop-thoroughbred-bay-mare-annie-g). The film uses its own character, geometry, shots and sound.
