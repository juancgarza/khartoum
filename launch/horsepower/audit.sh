#!/usr/bin/env bash
# Decode one finished movie into an empty directory. No shots are skipped.
set -euo pipefail
here=$(cd "$(dirname "$0")" && pwd)
work=$(cd "$here/.." && pwd)/.cache/bloodshot
studio=${STUDIO:-"$work/studio"}
out="$here/../output/Horsepower"
if [[ $# == 0 ]];then set -- "$out"/One-Horsepower{,-X,-Vertical}.mp4;fi
for movie in "$@";do
    clip=$(realpath "$movie")
    id=$(basename "$clip" .mp4)
    temp=$(mktemp -d "$work/inspect-XXXXXX")
    report=$work/$id-qa.json
    printf 'Checking %s in %s\n' "$id" "$temp"
    ffmpeg -v error -xerror -nostdin -threads 2 -i "$clip" -map 0:v:0 \
        -fps_mode passthrough -compression_level 1 -threads:v 2 -start_number 0 "$temp/%06d.png"
    ffmpeg -v error -xerror -nostdin -threads 2 -i "$clip" -map 0:a:0 \
        -t 36 -c:a pcm_s16le "$temp/mix.wav"
    test "$(find "$temp" -type f -name '*.png' | wc -l)" = 1080
    (
        cd "$studio"
        ./scripts/bloodshot qa --frames "$temp" --fps 30 --max-flashes 2 --flicker \
            --audio "$temp/mix.wav" --cues 'stop:16.2,shatter:28.5,spill:31.3,undo:33.366667' \
            --sections 'lesson:0:24.3,chase:24.3:31.3,exit:31.3:36' --json > "$report"
    )
    node -e '
      const report=require(process.argv[1]);
      if(!report.passed||report.picture.frames!==1080)throw Error("Review "+process.argv[1]);
      console.log(process.argv[1],report.picture.frames,"frames passed,",
                  report.audio.integrated_lufs,"LUFS,",report.audio.true_peak_dbtp,"dBTP");
    ' "$report"
    if [[ ${KEEP_DECODE:-0} != 1 ]];then
        rm -- "$temp"/*.png "$temp/mix.wav"
        rmdir "$temp"
    fi
done
