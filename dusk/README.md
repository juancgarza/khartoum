# Dusk

A deterministic sunset generator in Blood 0.0.19. Each seed changes the mountain silhouettes, stars, sun position and lake reflections.

![Seed 57](dusk.png)

From this directory, run `./dusk` in an 80-column true-color terminal. Try `./dusk 29` or any integer from 0 through 65520. The default seed is 57.

Export a 160 × 96 PPM and enlarge it without blurring the pixels.

```sh
./dusk 29 --ppm > scene.ppm
ffmpeg -i scene.ppm -vf scale=800:480:flags=neighbor scene.png
```

The workspace includes a local compiler wrapper that puts LLVM's linker on PATH for Blood's development builds on Linux. From this directory run the following commands.

```sh
../blood check
../blood test
../blood lint
../blood build --release
```

With Blood 0.0.19 installed separately, use `blood` in place of `../blood`.

## More scenes

Open [the offline gallery](gallery.html) to browse twenty renders. To make your own in the terminal, put the scene name after the seed.

```sh
./dusk 57 aurora
./dusk 29 city
./dusk 1337 orbit
./dusk 0 dusk
./dusk 42 orbit --ppm > planet.ppm
```

The original sunset remains the default. All four scenes support the same seed range and image export.
