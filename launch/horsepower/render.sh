#!/usr/bin/env bash
# Run from anywhere. The Bloodshot checkout is an ordinary, separate checkout.
# With the source bundle, render.sh verify and draw need no browser or Wasm.
set -euo pipefail
export LC_ALL=C
here=$(cd "$(dirname "$0")" && pwd)
work=$(cd "$here/.." && pwd)/.cache/bloodshot
studio=${STUDIO:-"$work/studio"}
delivery="$here/../output/Horsepower"
task=${1:-verify}
master=${FRAMES:-"$work/final"}
pin=813049a7564e07e7aff98d71305625f06a2da430
mkdir -p "$work" "$delivery"

function prepareStudio(){
    if ! test -x "$studio/scripts/bloodshot"; then
        echo "Need an Anomaly Bloodshot checkout at $studio (set STUDIO to change it)." >&2
        exit 2
    fi
    cd "$studio"
    if test "$(git rev-parse HEAD)" != "$pin"; then
        echo "This film was made with Bloodshot $pin. Other revisions may have different APIs." >&2
    fi
    # Stage the ordered parts as a single flagship film.
    cat "$here"/[0-9]*.blood > src/examples/flagship/horsepower.blood
    cp "$work/gallop.tsv" .
    if test "$task" != poses;then
        mkdir -p screens
        cp "$work"/{desktop,door,numbers,table,mark}.png .
        for ((f=174;f<234;f++));do
            # A relative symlink may cross a container mount. Copy actual pixels.
            src="$work/screens/f$f.png"
            if ! test "screens/f$f.png" -ef "$src"; then
                cp --remove-destination "$src" "screens/f$f.png"
            fi
        done
    fi
}

function verifyHorsepower(){
    ./scripts/bloodshot verify horsepower
    ./target/horsepower --lint --set projection=true
    ./target/horsepower --lint --set poster=true
    ./target/horsepower --lint --set poster=true --set vertical=true
}

function sampleFilm(){
    export BLOODSHOT_TRACE=${BLOODSHOT_TRACE:-cpu}
    export BLOODSHOT_SPP=${BLOODSHOT_SPP:-3} BLOODSHOT_BOUNCES=2 BLOODSHOT_FILTER_GLOSSY=0.7
    ./target/horsepower --stills "$delivery/Sample" --at "${STILLS:-f114,f196,f338,f435,f759,f863,f1056}" \
        --size 960x540 --scale 1
}

function drawFilm(){
    export BATCH=${BATCH:-12}
    # Inclusive start, exclusive end. PNGs are resumed within this revision.
    local render="$here/plates.sh"
    bash "$render" "$master"   0  33 18 1920x1080 3 0.135
    bash "$render" "$master"  33  52 16 1920x1080 3 0.14
    bash "$render" "$master"  52  82 14 1920x1080 3 0.14
    bash "$render" "$master"  82 174 14 1920x1080 3 0.125
    bash "$render" "$master" 174 288  1
    bash "$render" "$master" 288 398 15 1920x1080 3 0.13
    bash "$render" "$master" 398 486  1
    bash "$render" "$master" 486 672 12 1920x1080 3 0.13
    bash "$render" "$master" 672 729  1
    bash "$render" "$master" 729 939 12 1920x1080 3 0.15
    bash "$render" "$master" 939 1080 1
}

function drawVertical(){
    # Keep frame numbers and full RGB detail through the editorial pass.
    node "$here/check.cjs" frames "$master" wide
    if ! test "$studio/mobile.mov" -ef "$work/mobile.mov"; then
        cp "$work/mobile.mov" "$studio/mobile.mov"
    fi
    ffmpeg -v error -xerror -nostdin -y -threads 2 -framerate 30 -start_number 0 -i "$master/f%d.png" \
        -frames:v 1080 -an -c:v libx264rgb -threads:v 2 -crf 0 -g 12 -preset ultrafast \
        -video_track_timescale 90000 rushes.partial.mov
    mv rushes.partial.mov rushes.mov
    ./target/horsepower --set vertical=true --lint
    VERTICAL=1 BATCH=36 bash "$here/plates.sh" "${VERTICAL_FRAMES:-$work/vertical}" 0 1080 1 1080x1920
}

function drawPoster(){
    export BLOODSHOT_TRACE=${BLOODSHOT_TRACE:-cpu}
    export BLOODSHOT_SPP=48 BLOODSHOT_BOUNCES=4 BLOODSHOT_ADAPTIVE_ERROR=0.072 BLOODSHOT_FILTER_GLOSSY=0.7
    ./target/horsepower --set poster=true --stills "$work/cover" --size 1920x1080 --at f114
    cp "$work/cover/f114.png" "$delivery/One-Horsepower.png"
    ./target/horsepower --set poster=true --set vertical=true --stills "$work/cover-vertical" --size 1080x1920 --at f114
    cp "$work/cover-vertical/f114.png" "$delivery/One-Horsepower-Vertical.png"
}

case "$task" in
  sheet) node "$here/workbook.cjs" ;;
  poses)
    prepareStudio
    ./scripts/bloodshot build horsepower
    PROJECTION=1 BATCH=11 bash "$here/plates.sh" "$work/poses" 174 240 9 960x540 3 0.18
    ;;
  capture)
    node "$here/play.cjs"
    node "$here/phone.cjs"
    ffmpeg -v error -xerror -nostdin -y -threads 2 -framerate 30 -start_number 174 -i "$work/phone/f%d.png" \
        -frames:v 60 -an -c:v libx264rgb -threads:v 2 -crf 0 -g 12 -preset ultrafast \
        -video_track_timescale 90000 "$work/mobile.mov"
    ffmpeg -v error -nostdin -y -width 360 -height 440 -i "$here/../../khartoum/web/mark.svg" \
        -frames:v 1 -update 1 "$work/mark.png"
    ;;
  verify|sample|draw|cover|vertical|all)
    prepareStudio
    verifyHorsepower
    if [[ $task == sample ]]; then sampleFilm;fi
    if [[ $task == draw || $task == all ]]; then drawFilm;fi
    if [[ $task == cover || $task == all ]]; then drawPoster;fi
    if [[ $task == vertical || $task == all ]]; then drawVertical;fi
    if [[ $task == all ]]; then bash "$here/finish.sh";fi
    ;;
  finish) bash "$here/finish.sh" ;;
  audit) shift; bash "$here/audit.sh" "$@" ;;
  *) echo 'Use sheet, poses, capture, verify, sample, draw, cover, vertical, finish, audit or all.' >&2;exit 2;;
esac
