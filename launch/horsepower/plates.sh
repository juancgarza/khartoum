#!/usr/bin/env bash
# Render a half-open range. Keep a separate directory for each revision.
# Run inside the Bloodshot checkout after assembling and compiling the film.
set -euo pipefail
out=$1
start=$2
end=$3
spp=$4
size=${5:-1920x1080}
bounces=${6:-3}
error=${7:-0.12}
binary=${BINARY:-./target/horsepower}
export BLOODSHOT_TRACE=${BLOODSHOT_TRACE:-cpu}
export BLOODSHOT_SPP="$spp" BLOODSHOT_BOUNCES="$bounces" BLOODSHOT_ADAPTIVE_ERROR="$error"
export BLOODSHOT_FILTER_GLOSSY=0.7
export LC_ALL=C
mkdir -p "$out"
[ "$start" -ge 0 ] && [ "$end" -gt "$start" ] && [ "$end" -le 1080 ] || exit 2
printf 'Render %s frames [%s, %s) at %s with %s spp, %s bounces and adaptive error %s\n' \
       "$out" "$start" "$end" "$size" "$spp" "$bounces" "$error"
options=()
if [[ ${PROJECTION:-0} == 1 ]];then options+=(--set projection=true);fi
if [[ ${VERTICAL:-0} == 1 ]];then options+=(--set vertical=true);fi
if [[ -n ${FILM_SCALE:-} ]];then options+=(--scale "$FILM_SCALE");fi
"$binary" --lint "${options[@]}"
batch=${BATCH:-24}
[[ $batch =~ ^[1-9][0-9]*$ ]] || exit 2
for ((base=start;base<end;base+=batch));do
    picks=()
    for ((i=base;i<base+batch && i<end;i++)); do
        frame="$out/f$i.png"
        if test -s "$frame" && test "$(tail -c8 "$frame" | head -c4)" = IEND; then continue; fi
        picks+=("f$i")
    done
    if test "${#picks[@]}" -eq 0; then continue; fi
    date -u
    picklist=$(IFS=,; printf '%s' "${picks[*]}")
    time "$binary" --stills "$out" --at "$picklist" --size "$size" "${options[@]}"
done
date -u
