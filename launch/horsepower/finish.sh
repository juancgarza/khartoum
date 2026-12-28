#!/usr/bin/env bash
# One generation of H.264 per cut, directly from Bloodshot's PNGs.
set -euo pipefail
here=$(cd "$(dirname "$0")" && pwd)
work=$(cd "$here/.." && pwd)/.cache/bloodshot
out="$here/../output/Horsepower"
studio=${STUDIO:-"$work/studio"}
mkdir -p "$out"
cd "$work"
node "$here/captions.cjs"
fontpath=studio/assets/fonts
if [[ "$studio" != "$work/studio" ]];then
    mkdir -p delivery-fonts
    cp "$studio/assets/fonts/openmono-brand-700.ttf" delivery-fonts/
    fontpath=delivery-fonts
fi
if [[ $# == 0 ]];then set -- wide master vertical;fi
for mode in "$@";do
    base=One-Horsepower
    src=${FRAMES:-"$work/final"}
    width=1920 height=1080
    filters='scale=out_color_matrix=bt709:in_range=pc:out_range=tv:flags=lanczos+accurate_rnd,setsar=1,format=yuv420p'
    # Take the edge off subpixel noise in the fastest moving exposures.
    # Run before subtitles. No temporal averaging across frames or cuts.
    filters+=",gblur=sigma=0.62:steps=2:planes=1:enable='between(n,82,173)+between(n,486,671)'"
    filters+=",gblur=sigma=0.95:steps=3:planes=1:enable='between(n,729,938)'"
    filters+=",gblur=sigma=0.51:steps=2:planes=6:enable='between(n,729,938)'"
    captions=()
    maps=(-map 0:v:0 -map 1:a:0)
    case "$mode" in
        master)
            suffix=''
            captions=(-i "$out/$base.srt")
            maps+=(-map 2:s:0 -c:s mov_text -metadata:s:s:0 language=eng -disposition:s:0 0)
            ;;
        wide)
            suffix=-X
            filters+=",ass=voice.ass:fontsdir=$fontpath"
            ;;
        vertical)
            suffix=-Vertical
            width=1080 height=1920
            src=${VERTICAL_FRAMES:-"$work/vertical"}
            filters+=",ass=vertical.ass:fontsdir=$fontpath"
            ;;
        *) echo 'Use wide, master or vertical.' >&2;exit 2;;
    esac
    node "$here/check.cjs" frames "$src" "$mode"
    file="$out/$base$suffix"
    ffmpeg -v error -xerror -nostdin -threads 2 -filter_threads 1 \
        -framerate 30 -start_number 0 -i "$src/f%d.png" -frames:v 1080 -an \
        -pix_fmt rgb24 -c:v rawvideo -threads:v 1 -f rawvideo pipe:1 | \
      node "$here/grade.cjs" "$width" "$height" | \
      ffmpeg -v error -xerror -nostdin -y -threads 2 -filter_threads 1 \
        -thread_queue_size 12 -f rawvideo -video_size "${width}x${height}" -pix_fmt rgb24 \
        -framerate 30 -i pipe:0 -i "$work/$base.flac" \
        "${captions[@]}" "${maps[@]}" -map_metadata -1 \
        -t 36 -vf "$filters" -c:v libx264 -threads:v 2 -preset slow -pix_fmt yuv420p \
        -profile:v high -level:v 4.1 -crf 14 -maxrate 24M -bufsize 36M -g 60 -bf 3 \
        -colorspace bt709 -color_range tv -color_primaries bt709 -color_trc bt709 \
        -metadata title='Khartoum · One Horsepower' -metadata artist='Khartoum' \
        -metadata:s:a:0 language=eng -c:a aac -ar 48000 -ac 2 -b:a 224k \
        -movflags +faststart -video_track_timescale 90000 "$file.partial.mp4"
    if [[ $mode == master ]];then node "$here/check.cjs" opt-in "$file.partial.mp4";fi
    node "$here/check.cjs" movie "$file.partial.mp4" "$mode"
    mv -- "$file.partial.mp4" "$file.mp4"
done
