import os, sys, subprocess, time
from pathlib import Path
from composite import Movie,cv,cache
os.environ['OMP_NUM_THREADS']='2'
vertical='p' in sys.argv
movie=Movie(vertical)
w,h=movie.w,movie.h
prefix='Khartoum-'+('Vertical' if vertical else 'Launch')
temp=cache/prefix
temp.mkdir(exist_ok=True)
start=time.monotonic()
segments=[]
for i,lo in enumerate(range(0,744,124)):
    hi=min(lo+124,744)
    seg=temp/('%02d.mp4'%i)
    segments.append(seg)
    if seg.is_file():continue
    tmp=temp/'partial.mp4'
    cmd=['ffmpeg','-y','-loglevel','error','-f','rawvideo','-pixel_format','bgr24','-video_size',f'{w}x{h}','-framerate','30','-i','-','-vf','scale=in_range=full:out_range=tv:out_color_matrix=bt709,format=yuv420p','-color_primaries','bt709','-color_trc','bt709','-colorspace','bt709','-threads','2','-c:v','libx264','-profile:v','high','-crf','18','-maxrate','7500k','-bufsize','10500k','-preset','veryfast','-g','60','-an',str(tmp)]
    child=subprocess.Popen(cmd,stdin=subprocess.PIPE)
    try:
        for f in range(lo,hi):
            frame=movie.frame(f)
            if f in [0,18,58,74,120,164,210,268,326,351,393,444,514,553,601,648,730]:
                cv.imwrite(str(temp/f'still-{f}.png'),frame)
            child.stdin.write(memoryview(frame))
    finally:
        child.stdin.close()
        if child.wait():raise RuntimeError('Failed encoding')
    tmp.replace(seg)
    print(prefix,hi,round(time.monotonic()-start,2),flush=True)
seq=temp/'cut.txt'
seq.write_text(''.join("file '"+seg.name+"'\n" for seg in segments))
out=Path('output')/(prefix+'.mp4')
subprocess.run(['ffmpeg','-loglevel','error','-y','-f','concat','-safe','0','-i',str(seq),'-i','soundtrack.wav','-map','0:v:0','-map','1:a:0','-c:v','copy','-c:a','aac','-b:a','192k','-ar','48000','-ac','2','-movflags','+faststart','-metadata','title=Khartoum | Horse Sheets in Blood','-metadata','comment=https://khartoum.jcgarzar.workers.dev/',str(out)],check=True)
print(out,out.stat().st_size,flush=True)
