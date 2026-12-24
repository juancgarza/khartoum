#!/bin/sh
set -eu
cd "$(dirname "$0")"
python3 cut.py wide excerpt
python3 audit.py wide --excerpt
python3 -c 'import cut; cut.captions()'
out=../output/Benchmarks/Khartoum-Benchmarks
ffmpeg -nostdin -v error -y -ss 4 -i "$out.vtt" -t 36 "$out-Short.vtt"
ffmpeg -nostdin -v error -y -i ../.cache/benchmark/Khartoum-Benchmarks-excerpt.mp4 -map 0:v:0 -map 0:a:0 \
  -map_chapters -1 -vf scale=1280:720:flags=lanczos -c:v libx264 -crf 19 -maxrate 4400k -bufsize 5500k \
  -preset veryfast -threads 2 -g 60 -c:a copy -movflags +faststart "$out-Short.mp4"
