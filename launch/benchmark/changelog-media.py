"""Prepare the 36-second player and a small, self-contained worksheet kit."""
from pathlib import Path
from subprocess import run
import sys

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from release_files import contents, web_archive, manifest

folder = ROOT / "launch/output/Horsepower"
cache = ROOT / "launch/.cache/benchmark"


def kit():
    # Keep the launch workbook pinned to its original engine and artwork.
    files = contents(["launch/output/Horsepower/One-Horsepower." + ext
                     for ext in ["html", "xlsx", "khartoum"]])
    entries = {Path(k).name: v for k, v in files.items()}
    notices = contents([
        "licenses/blood-dependencies.md", "licenses/blood-unicode.txt", "licenses/bloodshot-mit.txt",
        "licenses/fflate.txt", "licenses/frac.txt", "licenses/ssf.txt", "khartoum/web/lucide-license.txt",
        "khartoum/web/fonts/Anton-OFL.txt", "khartoum/web/fonts/OpenMono-OFL.txt",
    ])
    for name, data in notices.items():
        dest = {"blood-unicode.txt": "UNICODE-LICENSE.txt", "bloodshot-mit.txt": "LICENSE"}.get(
            Path(name).name, Path(name).name)
        entries["Notices/" + dest] = data
    entries["Readme.txt"] = """ONE HORSEPOWER   /   KHARTOUM

Open One-Horsepower.html on a desktop computer to play the worksheet offline.
Try 0, -1, 2 and 8 metres per second. You can also edit Gallop!B2 or pause
the player to inspect one frame. The four phase columns select the closest
of 66 poses rendered in Bloodshot.

The Excel and Khartoum files contain the formulas without the animation.
This example uses the worksheet build from the film. Use the current app
for your own files.

Watch the film at https://khartoum.jcgarzar.workers.dev/changelog/#one-horsepower
Source and notices at https://github.com/juancgarza/khartoum/tree/main/launch/horsepower
""".encode()
    entries["SHA256SUMS"] = manifest(entries)
    web_archive(cache / "One-Horsepower.zip", entries)


def encode(extension, source, *args):
    file = cache / ("horse." + extension)
    run(["ffmpeg", "-nostdin", "-v", "error", "-y", "-i", str(source),
         "-map_metadata", "-1", "-map_chapters", "-1", *args, str(file)], check=True)
    assert 0 < file.stat().st_size < 25 * 1024**2
    print(file.name, file.stat().st_size, flush=True)


if __name__ == "__main__":
    cache.mkdir(exist_ok=True, parents=True)
    kit()
    encode("jpg", folder / "One-Horsepower.png", "-frames:v", "1", "-vf", "scale=1280:720", "-q:v", "2")
    # The clean master uses optional WebVTT captions. Supply both codecs so
    # the film plays on browsers that have only one of the two decoders.
    movie = folder / "One-Horsepower.mp4"
    video = ["-map", "0:v:0", "-map", "0:a:0", "-threads", "2", "-g", "60"]
    encode("mp4", movie, *video, "-vf", "scale=1280:720:flags=lanczos",
           "-c:v", "libx264", "-preset", "fast", "-crf", "19", "-maxrate", "3500k",
           "-bufsize", "7000k", "-c:a", "copy", "-movflags", "+faststart")
    encode("webm", movie, *video, "-vf", "scale=960:540:flags=lanczos",
           "-c:v", "libvpx-vp9", "-b:v", "0", "-crf", "28", "-row-mt", "1",
           "-cpu-used", "4", "-c:a", "libopus", "-b:a", "112k")
