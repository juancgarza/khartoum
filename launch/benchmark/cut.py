#!/usr/bin/env python3
"""Render independent 30 fps picture reels, then mux once with the score."""
import argparse
import json
from subprocess import PIPE,Popen,run,check_output
from time import monotonic
from graphics import PRESETS,image,values,FUNCTIONS,TRIES,TOTALS,SHOW,TIMETABLE,number_text
from optics import HERE,CACHE
from mix import TRACK as SCORE,make as master

SECTIONS={
    'prologue':(0,120), 'numbers':(120,1200),
    'knight':(1200,1320), 'ident':(1320,1440)
}
DELIVERY=HERE.parent/'output'/'Benchmarks'
FFMPEG=['ffmpeg','-nostdin','-v','error','-y']
BASE_NAME='Khartoum-Benchmarks'

def file_for(aspect):
    return DELIVERY/(BASE_NAME+('-Vertical' if aspect=='portrait' else '')+'.mp4')

def reel_for(aspect,tag):
    return CACHE/f'{aspect}-{tag}.mp4'

def probe(name):
    data=json.loads(check_output(['ffprobe','-v','error','-of','json',
                                  '-show_streams','-show_format','-show_chapters',str(name)]))
    return data

def verify(name,aspect,frames=1440,sound=True):
    data=probe(name)
    v,a=([s for s in data['streams'] if s['codec_type']==k] for k in ['video','audio'])
    assert len(v)==1 and len(a)==int(sound),name
    video=v[0]
    assert (video['width'],video['height'])==PRESETS[aspect],video
    assert video['pix_fmt']=='yuv420p' and video['codec_name']=='h264',video
    assert video['color_space']=='bt709'
    assert int(video['nb_frames'])==frames and video['avg_frame_rate']=='30/1',video
    assert abs(float(video['duration'])-frames/30)<.003,video
    if sound:
        audio=a[0]
        assert audio['codec_name']=='aac' and audio['channels']==2 and audio['sample_rate']=='48000',audio
        assert abs(float(audio['duration'])-frames/30)<.025,audio
        assert abs(float(audio['start_time'])-float(video['start_time']))<.024,(video,audio)
    return data

def render(aspect,tag):
    start,end=SECTIONS[tag]
    w,h=PRESETS[aspect]
    out=reel_for(aspect,tag)
    temp=out.with_suffix('.partial.mp4')
    args=FFMPEG+['-f','rawvideo','-pix_fmt','bgr24','-video_size',f'{w}x{h}',
        '-framerate','30','-i','pipe:0','-an','-vf',
        'scale=in_range=full:out_range=tv:out_color_matrix=bt709:flags=lanczos+accurate_rnd,format=yuv420p',
        '-c:v','libx264','-threads','2','-preset','medium','-crf','16',
        '-color_primaries','bt709','-color_trc','bt709','-colorspace','bt709',
        '-g','60','-keyint_min','12','-video_track_timescale','90000','-movflags','+faststart',str(temp)]
    elapsed=monotonic()
    print('Rendering',aspect,tag,start,end,flush=True)
    with Popen(args,stdin=PIPE) as enc:
        try:
            for f in range(start,end):
                a=image(f,aspect)
                enc.stdin.write(memoryview(a))
                if (f+1-start)%60==0:
                    print(aspect,tag,f+1-start,'/',end-start,round(monotonic()-elapsed,1),'s',flush=True)
        finally:
            enc.stdin.close()
        assert enc.wait()==0
    verify(temp,aspect,end-start,False)
    temp.replace(out)
    print(out.name,out.stat().st_size,'bytes',flush=True)

def score_excerpt(aspect):
    # A time-aligned proof for reviewing the graphics before the 3D shots finish.
    parts=reel_for(aspect,'numbers')
    out=CACHE/(BASE_NAME+('-Vertical' if aspect=='portrait' else '')+'-excerpt.mp4')
    start,end=SECTIONS['numbers']
    run(FFMPEG+['-i',str(parts),'-ss',str(start/30),'-t',str((end-start)/30),'-i',str(SCORE),
        '-map','0:v:0','-map','1:a:0','-map_metadata','-1','-c:v','copy',
        '-af','afade=t=in:d=0.3,afade=t=out:st=34.6:d=1.4','-c:a','aac','-b:a','192k','-movflags','+faststart',str(out)],check=True)
    verify(out,aspect,end-start)
    print(out,flush=True)

CHAPTERS=[
    (0,'The clock'),(4,'Horse Sheets in Blood'),(8,'The worksheet'),(12,'SpreadsheetBench Verified'),
    (16,'Saved results'),(20,'Load and calculate'),(24,'One input change'),(28,'The school timetable'),
    (32,'Timetable edit'),(36,'Horse show scoring'),(40,'Enter'),(44,'Khartoum')
]

def assembly(aspect):
    DELIVERY.mkdir(parents=True,exist_ok=True)
    dest=file_for(aspect)
    temp=dest.with_suffix('.partial.mp4')
    for name,(a,b) in SECTIONS.items():verify(reel_for(aspect,name),aspect,b-a,False)
    cue=CACHE/f'{aspect}-cut.txt'
    cue.write_text(''.join(f"file '{reel_for(aspect,name).name}'\n" for name in SECTIONS))
    meta=CACHE/f'{aspect}-sections.txt'
    txt=';FFMETADATA1\ntitle=Khartoum | Horse Sheets in Blood\n'
    for (t,label),(until,_) in zip(CHAPTERS,CHAPTERS[1:]+[(48,'')]):
        txt+=f'[CHAPTER]\nTIMEBASE=1/1000\nSTART={t*1000}\nEND={until*1000}\ntitle={label}\n'
    meta.write_text(txt)
    run(FFMPEG+['-f','concat','-safe','1','-i',str(cue),'-i',str(SCORE),
        '-f','ffmetadata','-i',str(meta),'-map','0:v:0','-map','1:a:0','-map_metadata','2',
        '-map_chapters','2','-c:v','copy','-video_track_timescale','90000',
        '-c:a','aac','-b:a','192k','-movflags','+faststart',str(temp)],check=True)
    data=verify(temp,aspect)
    assert len(data['chapters'])==len(CHAPTERS)
    assert temp.stat().st_size<99_000_000
    run(FFMPEG+['-xerror','-i',str(temp),'-map','0:v','-map','0:a','-f','null','-'],check=True)
    temp.replace(dest)
    print(dest,round(dest.stat().st_size/1e6,1),'MB with verified audio, picture and chapters',flush=True)

def captions():
    # Independent, descriptive captions. No speech in this cut.
    DELIVERY.mkdir(parents=True,exist_ok=True)
    def chart(s):
        x,y,z=[number_text(v,s) for v in values(s)]
        unit='' if s==7 else ' ms'
        return f'Khartoum {x}{unit}, Calc {y}{unit},\nHyperFormula {z}{unit}.'
    lines=[
        (0,4,'[Three clicks. A lone brass call.]\nA red knight presses Enter.'),
        (4,8,'[Strings rise] Khartoum. Horse Sheets in Blood.'),
        (8,12,f'A Blood spreadsheet in WebAssembly.\n{len(FUNCTIONS)} built-in function names.'),
        (12,14,f'SpreadsheetBench Verified.\n{TOTALS["opened"]["files"]} files opened. {TOTALS["corpus"]["formulas"]:,} formulas.'),
        (14,16,f'{TOTALS["screened"]["files"]} comparable workbooks.\n{TOTALS["screened"]["formulas"]:,} formula cells.'),
        (16,20,'Files matching every saved result.\n'+chart(7)),
        (20,24,f'Load, {TOTALS["load"]["files"]} files. Median of medians.\n'+chart(8)),
        (24,28,f'Edit, {TOTALS["edit"]["files"]} files. Median of medians.\n'+chart(9)),
        (28,30,'A seven-day school timetable. Add 1 to B2.'),
        (30,32,f'{TIMETABLE["checks"]["changed"]} results change. INDEX and MATCH.'),
        (32,36,f'Timetable edit, median of {TRIES} runs.\n'+chart(12)),
        (36,40,f'Horse show, {SHOW["formulas"]:,} formulas. Median load.\n'+chart(13)),
        (40,44,'[A red chess knight on the Enter key.]'),
        (44,48,'khartoum.jcgarzar.workers.dev\n[Music fades. A chess piece lands.]')
    ]
    content='WEBVTT\n\n'
    srt=''
    for i,(start,end,text) in enumerate(lines,1):
        timing=f'00:00:{start:02}.000 --> 00:00:{end:02}.000'
        content+=f'{timing}\n{text}\n\n'
        # Change the time separator only. Keep decimal points in the results.
        srt+=str(i)+'\n'+timing.replace('.',',')+'\n'+text+'\n\n'
    (DELIVERY/(BASE_NAME+'.vtt')).write_text(content.rstrip()+'\n')
    (DELIVERY/(BASE_NAME+'.srt')).write_text(srt.rstrip()+'\n')

if __name__=='__main__':
    cmd=argparse.ArgumentParser(description=__doc__)
    cmd.add_argument('aspect',choices=[*PRESETS,'both'])
    cmd.add_argument('tasks',nargs='+',choices=[*SECTIONS,'assemble','excerpt','all'])
    args=cmd.parse_args()
    if set(args.tasks)&{'assemble','excerpt','all'}:master()
    for aspect in (PRESETS if args.aspect=='both' else [args.aspect]):
        for task in ([*SECTIONS,'assemble'] if 'all' in args.tasks else args.tasks):
            if task=='assemble':
                assembly(aspect)
                captions()
            elif task=='excerpt':score_excerpt(aspect)
            else:render(aspect,task)
