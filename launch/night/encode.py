"""Encode the edit in resumable shots and mux the finished Sound mix once."""
import os,sys,subprocess,time
from pathlib import Path
from after_hours import AfterHours, moves, cache, output
portrait='p' in sys.argv
movie=AfterHours(portrait)
w,h=movie.w,movie.h
name='Khartoum-ASMR'+('-Vertical' if portrait else '')
root=cache/name
root.mkdir(exist_ok=True)
audio=output/'Khartoum-ASMR.wav'
assert audio.is_file()
start=time.monotonic()
fps=30
n=len(moves)
chapters=[]
for i,lo in enumerate(range(0,n,69)):
    hi=min(lo+69,n)
    part=root/f'{i:02d}.mp4'
    chapters.append(part)
    if part.is_file():continue
    temp=part.with_suffix('.partial.mp4')
    args=['ffmpeg','-nostdin','-loglevel','error','-y','-f','rawvideo','-pixel_format','bgr24',
          '-video_size',f'{w}x{h}','-framerate',str(fps),'-i','-',
          '-vf','scale=in_range=full:out_range=tv:out_color_matrix=bt709,format=yuv420p',
          '-color_primaries','bt709','-color_trc','bt709','-colorspace','bt709',
          '-threads','2','-c:v','libx264','-profile:v','high','-crf','18','-maxrate','6900k',
          '-bufsize','10100k','-preset','veryfast','-g','69','-an',str(temp)]
    with subprocess.Popen(args,stdin=subprocess.PIPE) as child:
        for f in range(lo,hi):
            im=movie.frame(f)
            assert im.shape==(h,w,3) and im.dtype=='uint8'
            child.stdin.write(memoryview(im))
        child.stdin.close()
        if child.wait():raise RuntimeError('Encoding interrupted')
    temp.replace(part)
    print(name,hi,round(time.monotonic()-start,2),flush=True)
index=root/'chapters.txt'
index.write_text(''.join("file '"+part.name+"'\n" for part in chapters))
out=output/(name+'.mp4')
pending=out.with_suffix('.partial.mp4')
subprocess.run(['ffmpeg','-loglevel','error','-y','-f','concat','-safe','0','-i',str(index),
                '-i',str(audio),'-map','0:v:0','-map','1:a:0','-c:v','copy','-c:a','aac',
                '-b:a','224k','-ar','48000','-ac','2','-movflags','+faststart',
                '-metadata','title=Khartoum | After Hours (ASMR)',
                '-metadata','comment=https://khartoum.jcgarzar.workers.dev/',str(pending)],check=True)
pending.replace(out)
print(out,out.stat().st_size,flush=True)
