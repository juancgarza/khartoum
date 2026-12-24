#!/bin/sh
# Build a portable offline player. WebM covers browsers without an H.264 decoder.
set -eu
cd "$(dirname "$0")"
cache=../.cache/benchmark
movie=../output/Benchmarks/Khartoum-Benchmarks
output=../../release/Khartoum-Benchmarks.html
mkdir -p "$cache" ../../release
ffmpeg -nostdin -loglevel error -y -i "$movie-cover.png" -frames:v 1 -vf scale=1280:720 -q:v 2 "$cache/cover.jpg"
ffmpeg -nostdin -loglevel error -y -i "$movie.mp4" -map 0:v:0 -map 0:a:0 -map_chapters -1 \
  -vf scale=960:540:flags=lanczos -c:v libvpx-vp9 -b:v 0 -crf 29 -row-mt 1 -g 60 \
  -threads 2 -cpu-used 4 -c:a libopus -b:a 112k "$cache/film.webm"
ffmpeg -nostdin -loglevel error -y -i "$movie.mp4" -map 0:v:0 -map 0:a:0 -map_chapters -1 \
  -vf scale=1280:720:flags=lanczos -c:v libx264 -preset fast -crf 20 -threads 2 -g 60 \
  -c:a copy -movflags +faststart "$cache/film.mp4"
node ../../benchmarks/report.cjs "$cache/film.webm" "$cache/cover.jpg" "$output" "$movie.vtt" "$cache/film.mp4"
node verify-viewer.cjs "$output"
