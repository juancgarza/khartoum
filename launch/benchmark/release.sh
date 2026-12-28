#!/bin/sh
# Assemble a clean production site and run both mobile and desktop checks.
# Publishing is opt-in. The benchmark page reads only the public reports.
set -eu
cd "$(dirname "$0")"
stage=${1:-both}
action=${2:-test}
case "$stage" in short|wide|both) ;; *) echo "Choose short, wide or both" >&2;exit 2;; esac
case "$action" in test|publish) ;; *) echo "Choose test or publish" >&2;exit 2;; esac
export WRANGLER_SEND_METRICS=false
npm --prefix ../../khartoum/agent run build
npm --prefix ../../benchmarks test
npm --prefix ../../khartoum/web run build:cloudflare
cache=../.cache/benchmark
movie=../output/Benchmarks/Khartoum-Benchmarks
mkdir -p "$cache"
ffmpeg -nostdin -v error -y -i "$movie-cover.png" -frames:v 1 -vf scale=1280:720 -q:v 2 "$cache/cover.jpg"
if test "$stage" = short; then
  cp "$movie-Short.mp4" "$cache/preview.mp4"
  ffmpeg -nostdin -v error -y -ss 4 -i "$movie.vtt" -t 36 "$cache/preview.vtt"
  ffmpeg -nostdin -v error -y -i "$cache/preview.mp4" -map 0:v:0 -map 0:a:0 \
    -vf scale=960:540:flags=lanczos -c:v libvpx-vp9 -b:v 0 -crf 28 -row-mt 1 -g 60 \
    -threads 2 -deadline realtime -cpu-used 5 -c:a libopus -b:a 128k "$cache/preview.webm"
else
  sh viewer.sh
  if test "$stage" = both; then
    ffmpeg -nostdin -v error -y -i "$movie-Vertical.mp4" -map 0:v:0 -map 0:a:0 -map_chapters -1 \
      -vf scale=720:1280:flags=lanczos -c:v libx264 -preset fast -threads 2 -crf 20 \
      -maxrate 3500k -bufsize 4500k -g 60 -c:a copy -movflags +faststart "$cache/portrait.mp4"
  fi
fi
python3 -B changelog-media.py
out=$(node site.cjs "$stage")
echo "Static site in $out"
npx --yes --package=wrangler@4.177.0 -- node check-site.mjs "$out"
if test "$action" = publish; then
  npx --yes wrangler@4.177.0 deploy --config "$out/wrangler.workers.jsonc"
fi
