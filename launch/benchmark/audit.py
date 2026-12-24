#!/usr/bin/env python3
"""Check timing, shot alignment and sound in the delivered MP4 files."""
import sys
from subprocess import check_output
from pathlib import Path
import cv2
import numpy as np
from graphics import image
from optics import CACHE,resize
from cut import file_for,verify,SCORE,CHAPTERS
from mix import CUTS,RATE

def samples(path):
    data=check_output(['ffmpeg','-nostdin','-v','error','-i',str(path),'-map','0:a:0',
                       '-ar','48000','-ac','2','-f','f32le','pipe:1'])
    return np.frombuffer(data,'<f4').reshape(-1,2)

def sound(path,excerpt):
    raw=samples(SCORE)
    reference=raw[4*48000:40*48000] if excerpt else raw
    actual=samples(path)
    assert abs(len(reference)-len(actual))<=1024
    # The excerpt fades in and out. Check the shared section.
    start=24000 if excerpt else 0
    size=min(len(actual),len(reference))-(72000 if excerpt else 0)
    score=[]
    for ch in [0,1]:
        a=actual[start:size,ch].astype(np.float64)
        b=reference[start:size,ch].astype(np.float64)
        score.append(round(float(a@b/(np.linalg.norm(a)*np.linalg.norm(b))),6))
    assert min(score)>.96 and abs(actual).max()<1,(score,abs(actual).max())
    if not excerpt:
        # Detect codec drift on the three dial stops, Enter and the final impact.
        offsets=[]
        for _,_,_,frame,_ in CUTS:
            sample=frame*RATE//30
            region=abs(actual[sample-800:sample+800]).max(axis=1)
            offsets.append(round(float((region.argmax()-800)*1000/RATE),3))
        assert max(map(abs,offsets))<5,offsets
        print('Contact timing offsets in ms',offsets)
    print('Decoded stereo aligned to the score',score,'peak',round(20*np.log10(abs(actual).max()),2),'dBFS')

def subtitles():
    # Compare decoded text and timecodes for the player and upload formats.
    records=[]
    for suffix in ['.vtt','.srt']:
        path=file_for('wide').with_suffix(suffix)
        data=check_output(['ffmpeg','-v','error','-i',str(path),'-map','0:s:0','-f','srt','pipe:1'])
        entries=data.decode().strip().split('\n\n')
        assert len(entries)==14
        stop='00:00:00,000'
        for i,entry in enumerate(entries,1):
            index,timing,words=entry.split('\n',2)
            assert index==str(i) and words.strip()
            a,b=timing.split(' --> ')
            assert a==stop and b>a
            stop=b
        assert stop=='00:00:48,000'
        records.append(entries)
    assert records[0]==records[1]
    print('WebVTT and SRT both contain the same 14 cues over 48 seconds')

def audit(aspect,excerpt=False):
    path=file_for(aspect)
    if excerpt:path=CACHE/(path.stem+'-excerpt.mp4')
    n=1080 if excerpt else 1440
    data=verify(path,aspect,n)
    if not excerpt:
        assert [(float(c['start_time']),c['tags']['title']) for c in data['chapters']]==CHAPTERS
        subtitles()
    sound(path,excerpt)
    pts=check_output(['ffprobe','-v','error','-select_streams','v:0','-show_entries',
        'packet=pts_time','-of','csv=p=0',str(path)]).decode()
    pts=np.sort(np.array([float(row.strip().split(',')[0]) for row in pts.splitlines() if row.strip()]))
    assert len(pts)==n and np.max(abs(pts-np.arange(n)/30))<.0001
    sampleset=[18,47,69,113,137,210,279,332,407,459,534,665,786,871,948,1012,1158,1210,1276,1358]
    if excerpt:sampleset=[f for f in sampleset if 120<=f<1200]
    stamps=[]
    worst=0.
    capture=cv2.VideoCapture(str(path))
    v=aspect=='portrait'
    w,h=(180,320) if v else (400,225)
    try:
        assert capture.isOpened()
        for frame in sampleset:
            capture.set(cv2.CAP_PROP_POS_FRAMES,frame-(120 if excerpt else 0))
            ok,actual=capture.read()
            assert ok,frame
            # Compare luminance and shape after codec conversion and resampling.
            actual=resize(actual,w,h)
            expect=resize(image(frame,aspect),w,h)
            delta=float(cv2.absdiff(actual,expect).mean())
            worst=max(worst,delta)
            assert delta<11,(frame,delta)
            stamps.append(actual)
    finally:capture.release()
    cols=4
    while len(stamps)%cols:stamps.append(np.zeros_like(stamps[0]))
    sheet=np.vstack([np.hstack(stamps[i:i+cols]) for i in range(0,len(stamps),cols)])
    assert cv2.imwrite(str(CACHE/(path.stem+'-contact.jpg')),sheet,[cv2.IMWRITE_JPEG_QUALITY,94])
    print(path.name,n,'consecutive frames,',len(sampleset),'shot matches, worst mean pixel difference',round(worst,2))

if __name__=='__main__':
    assert sys.argv[1] in ('wide','portrait','both')
    for shape in (['wide','portrait'] if sys.argv[1]=='both' else [sys.argv[1]]):
        audit(shape,'--excerpt' in sys.argv)
