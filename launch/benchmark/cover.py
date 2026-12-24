#!/usr/bin/env python3
"""Key art made from the same virtual set as the film's closing shot."""
from argparse import ArgumentParser
import cv2
import numpy as np
from cut import DELIVERY,file_for
from graphics import CACHE,PRESETS,TOTALS
from optics import canvas,write,mono,HEAVY,resize,grade,optical,spot

def poster(aspect='wide',proof=False):
    v=aspect=='portrait'
    w,h=PRESETS[aspect]
    folder=('portrait-test' if v else 'trial') if proof else ('portrait' if v else 'render')
    name=('1200' if v else '1264') if proof else '1276'
    src=cv2.imread(str(CACHE/folder/(name+'.png')))
    if src is None:raise FileNotFoundError(folder+'/'+name)
    src=resize(src,w,h)
    art=canvas(w,h)
    count=f'{TOTALS["opened"]["files"]} REAL WORKBOOKS'
    if v:
        # Move the miniature low to give the wordmark clean negative space.
        panel=cv2.warpAffine(src,np.float32([[.83,0,90],[0,.83,244]]),(w,h))
        mono(art,'BLOOD  /  WEBASSEMBLY',w/2,157,32,181,align=.5,width=620)
        write(art,'KHARTOUM',w/2,254,177,193,HEAVY,width=945,align=.5)
        mono(art,count,w/2,1683,36,193,width=725,align=.5)
        yy,xx=np.mgrid[0:h,0:w]
        gain=np.minimum(np.clip((1775-yy)/218,0,1),np.clip((yy-303)/196,0,1))
        gain*=np.clip(np.minimum(xx-92,w-xx-98)/136,0,1)
        spot(art,w/2,327,1519,1024,16)
    else:
        panel=cv2.warpAffine(src,np.float32([[1,0,473],[0,1,-5]]),(w,h))
        mono(art,'BLOOD  /  WEBASSEMBLY',109,318,32,148,width=558)
        write(art,'KHARTOUM',102,404,179,189,HEAVY,width=1004)
        mono(art,count,109,663,34,185,width=583)
        spot(art,658,489,1660,1200,18)
        yy,xx=np.mgrid[0:h,0:w]
        gain=np.clip((xx-654)/517,0,1)
    tone=(panel*gain[:,:,None]).astype(np.uint8)
    base=grade(tone,1276)
    text=optical(art,1419,'ruby',1.29)
    return cv2.addWeighted(base,1,text,1,-1)

if __name__=='__main__':
    cmd=ArgumentParser(description=__doc__)
    cmd.add_argument('aspect',choices=['both',*PRESETS])
    cmd.add_argument('--proof',action='store_true')
    args=cmd.parse_args()
    for aspect in (PRESETS if args.aspect=='both' else [args.aspect]):
        art=poster(aspect,args.proof)
        DELIVERY.mkdir(parents=True,exist_ok=True)
        path=DELIVERY/(file_for(aspect).stem+'-cover.png')
        if args.proof:
            path=CACHE/(aspect+'-test.png')
            art=resize(art,art.shape[1]*.44,art.shape[0]*.44)
        if not cv2.imwrite(str(path),art):raise OSError(path)
        print(path)
