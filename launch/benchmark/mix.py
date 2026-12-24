#!/usr/bin/env python3
"""Edit two existing Sound recordings against the 30 fps picture."""
from pathlib import Path
from subprocess import check_output,run
import wave

HERE=Path(__file__).resolve().parent
TRACK=HERE.parent/'output'/'Benchmarks'/'Khartoum-Nocturne.wav'
RATE=48000
# In and out are seconds in the Sound Foley recording. Place the actual
# contact transient on the corresponding film frame, down to a sample.
#                   in    out    contact      frame  trim dB
CUTS=[
    (0.00, 0.52, 0.021958,   15, 7.6),
    (0.58, 1.21, 0.743188,   30, 5.3),
    (1.41, 2.19, 1.764250,   46, 3.8),
    (2.56, 3.90, 2.852250,  118, 0.6),
    (4.85, 7.12, 5.134792, 1380, 0.2),
]
FF=['ffmpeg','-v','error','-nostdin']


def make():
    TRACK.parent.mkdir(parents=True,exist_ok=True)
    temp=TRACK.with_suffix('.partial.wav')
    # A small lift for the quiet middle of the waltz, back to unity trim
    # before the strings swell. Preserve the acoustic performance and room.
    db='3.55+2.9*min(clip((t-9)/4,0,1),clip((33-t)/3,0,1))'
    edits=[
        f"[0:a]volume='pow(10,({db})/20)':eval=frame[trim]",
        '[1:a]asplit=5[a0][a1][a2][a3][a4]'
    ]
    for i,(start,stop,peak,frame,gain) in enumerate(CUTS):
        offset=frame*(RATE//30)-round((peak-start)*RATE)
        edits.append(f'[a{i}]atrim={start}:{stop},asetpts=PTS-STARTPTS,'
                     f'afade=in:st=0:d=0.003,afade=out:st={stop-start-.07:.4f}:d=0.07,'
                     f'volume={gain}dB,adelay={offset}S:all=1,apad=whole_len={49*RATE}[b{i}]')
    edits.append(f'[trim][b0][b1][b2][b3][b4]amix=inputs=6:duration=longest:normalize=0,atrim=end_sample={48*RATE}[mix]')
    run(FF+['-y','-i',str(HERE/'score.flac'),'-i',str(HERE/'mechanism.flac'),
            '-filter_complex',';'.join(edits),'-map','[mix]','-map_metadata','-1',
            '-ar',str(RATE),'-ac','2','-c:a','pcm_s16le',str(temp)],check=True)
    with wave.open(str(temp)) as wav:
        assert (wav.getnframes(),wav.getframerate(),wav.getnchannels())==(48*RATE,RATE,2)
    temp.replace(TRACK)
    mp3=TRACK.with_suffix('.mp3')
    preview=TRACK.with_suffix('.partial.mp3')
    run(FF+['-y','-i',str(TRACK),'-map_metadata','-1','-metadata','title=Khartoum Nocturne',
            '-codec:a','libmp3lame','-q:a','2',str(preview)],check=True)
    raw=check_output(FF+['-i',str(preview),'-ar',str(RATE),'-ac','2','-f','s16le','-'])
    assert abs(len(raw)//4-48*RATE)<=1152
    preview.replace(mp3)
    print(TRACK,'and',mp3.name,'verified at 48 seconds')


if __name__=='__main__':
    make()
