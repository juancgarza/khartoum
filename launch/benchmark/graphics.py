"""Motion graphics for Khartoum. Values and formulas are read from checked runs."""
from dataclasses import dataclass
from functools import lru_cache
from math import sin, cos, pi
import json
import statistics
import random
import cairosvg
import cv2
import numpy as np
from optics import (BASE,CACHE,AA,HEAVY,MONO,clamp,ramp,out,smooth,canvas,resize,rect,
                    line,paste,letters,write,mono,spot,optical,camera,grade)

@dataclass(frozen=True)
class Cue:
    frame:int
    shot:int
    f:int
    n:int
    time:float
    drift:float
    enter:float
    leave:float
    step:float
    press:float
    flash:float
    bar_a:float
    bar_b:float
    bar_c:float
    beat:float

def cues():
    for line_text in (CACHE/'clock').read_text().splitlines():
        values=line_text.split()
        yield Cue(*map(int,values[:4]),*map(float,values[4:]))

CLOCK=list(cues())
assert len(CLOCK)==1440 and all(r.frame==i for i,r in enumerate(CLOCK))
DATA=BASE/'benchmarks'/'results'
REPLAY=json.loads((DATA/'verified.json').read_text())
TOTALS=REPLAY['summary']
CAPTURE=json.loads((CACHE/'frames'/'capture.json').read_text())
ORDER=['khartoum','calc','hyperformula']
NAMES=['KHARTOUM','LIBREOFFICE CALC','HYPERFORMULA']
FUNCTIONS=CAPTURE['functions']
assert CAPTURE['wasmSha256']==REPLAY['engines']['khartoum']['version']==REPLAY['browser']['wasmSha256']
assert len(FUNCTIONS)==492
CASES=REPLAY['cases']
MATCHED=[r for r in CASES if 'times' in r]
SELECTION={r['id']:r for r in MATCHED}
TIMETABLE=SELECTION['50916']
SHOW=SELECTION['35742']
TRIES=REPLAY['protocol']['repeats']
assert len(CASES)==TOTALS['corpus']['files']
assert sum(c['formulas'] for c in CASES)==TOTALS['corpus']['formulas']

def values(shot):
    if shot==7:
        return [sum(1 for r in CASES if r.get('checks') and r['checks']['engines'][k]['live']
                    and r['checks']['engines'][k]['matched']==r['formulas']) for k in ORDER]
    if shot in [8,9]:
        metric={8:'load',9:'edit'}[shot]
        out=[]
        for k in ORDER:
            rows=[r['times'][k][metric] for r in MATCHED if metric in r['times'][k]]
            assert all(len(a)==TRIES for a in rows)
            assert len(rows)==TOTALS[metric]['files']
            ms=statistics.median(statistics.median(a) for a in rows)
            assert ms==TOTALS['times'][metric][k]['median']
            out.append(ms)
        return out
    case,op={12:(TIMETABLE,'edit'),13:(SHOW,'load')}[shot]
    return [statistics.median(case['times'][k][op]) for k in ORDER]

def number_text(value,shot):
    if shot==7:return str(int(value))
    return f'{value:.3f}' if value<1 else f'{value:.2f}'

@lru_cache(2)
def horse(height):
    buf=cairosvg.svg2png(url=str(BASE/'khartoum'/'web'/'mark.svg'),output_height=height)
    return cv2.imdecode(np.frombuffer(buf,dtype=np.uint8),cv2.IMREAD_UNCHANGED)[:,:,3].copy()

def emblem(im,x,y,h,gain=1):
    a=horse(420)
    b=resize(a,h*a.shape[1]/a.shape[0],h)
    paste(im,b,x-b.shape[1]/2,y,gain)

@lru_cache(3)
def pool(w,h):
    # Perspective ground plane in camera space. Store a half-resolution mesh.
    x=(np.arange(w//2,dtype=np.float32)-w/4)[None,:]/(w/4)
    y=(np.arange(h//2,dtype=np.float32)+.5)[:,None]/(h/2)
    z=1/(y+.32)
    r=np.sqrt((x*z*.96)**2+(z-2.37)**2)
    return x,y,z,r

def water(im,top,t):
    h,w=im.shape
    height=h-top
    x,y,z,r=pool(w,height)
    # Ripples propagate radially from a strike at the foot of the title.
    phase=r*29-t*12.6+.45*np.sin(r*7+t)
    ripple=np.cos(phase)*np.clip((4.6*t-r)*1.45,0,1)
    swell=np.sin(z*43+2*x+1.3*np.cos(x*8+t)+t*4.5)
    scatter=.5*np.sin(z*138-t*9+3.4*np.cos(x*10+z*17))
    radial=x*z/np.maximum(r,.1)
    m=clamp(.12+t*.85,.12,.96)
    dist=(.05+y)**.77
    dx=(w/2)*(x*(1-.095*y)+1+.083*dist*m*radial*(ripple+.36*swell+scatter))
    dy=top-1-y*(280 if w>h else 438)+(ripple*(z-2.37)*-77+swell*29+scatter*21)*m*dist
    # A small reflection of the horizon under the lowest serifs.
    light=np.clip((swell*.36-ripple+.22*scatter-.65)*68,0,90)*dist
    reflected=cv2.remap(im,dx.astype(np.float32),dy.astype(np.float32),cv2.INTER_LINEAR,borderMode=cv2.BORDER_CONSTANT)
    intensity=(1-.93*y)*.86
    reflected=np.minimum(245,(reflected+light)*intensity).astype(np.uint8)
    im[top:]=resize(reflected,w,height)

def sparks(im,x,y,count,t,seed,radius,speed=1):
    rnd=random.Random(seed)
    for _ in range(count):
        a=rnd.random()*2*pi
        dt=(t-rnd.random()*.3)*speed
        if dt<=0:continue
        velocity=(.25+rnd.random()*.8)*radius
        u=cos(a)*velocity
        v=-abs(sin(a))*velocity*1.41
        sy=y+dt*(v+1.18*radius*dt)
        if sy>y+25:continue
        x1=x+dt*u
        strength=(.5+.5*rnd.random())*(1-smooth(dt,.32,.83))
        cv2.circle(im,(round(x1),round(sy)),round(1+3.6*rnd.random()*strength),round(174*strength),-1,AA)
        if rnd.random()<.16:line(im,x1,sy,x1+u/57,sy+(v+2*1.18*radius*dt)/57,128*strength,1)

def title(im,c):
    h,w=im.shape
    portrait=w<h
    f,p=c.f,c.drift
    horizon=round(h*(.544 if portrait else .605))
    tw=w*((.79 if portrait else .746)+.085*p+.20*(1-out(f,0,12)))
    th=tw*(.193 if portrait else .176)
    # Letterforms grow out of the same plane as their reflection.
    spot(im,w*.5,horizon-th*.37,w*1.34,th*4.9,22+12*c.beat)
    write(im,'KHARTOUM',w*.5,horizon-th,th,174+14*c.beat,HEAVY,width=tw,align=.5)
    for i in range(11):
        xx=w*(.12+.076*i)
        sparks(im,xx,horizon,22,f/36,300+i,125+i%4*55)
    spot(im,w*.5,horizon,w*1.54,57,74*c.flash+21)
    water(im,horizon,f/30)
    if f>=17:
        a=out(f,18,20)
        y=horizon-th-(113 if portrait else 92)+20*(1-a)
        mono(im,'HORSE SHEETS IN BLOOD',w/2,y,26 if portrait else 24,162*a,width=w*(.598 if portrait else .327),align=.5)
    if c.flash>0:
        spot(im,w*.5,horizon,w*1.72,350,c.flash**2*128)
    return camera(im,1+.38*c.leave**2,dy=-h*.017*c.leave,anchor=(w*.49,horizon))

def end(im,c):
    h,w=im.shape
    v=w<h
    w0=w*(.79 if v else .71)
    th=w0*(.194 if v else .17)
    y=h*(.464 if v else .418)
    logo=264 if v else 195
    cy=y-(126 if v else 78)-logo
    tick=out(c.f,5,16)
    url='khartoum.jcgarzar.workers.dev'
    spot(im,w/2,y,w*1.21,980,12+16*c.beat)
    emblem(im,w/2,cy+42*(1-c.enter),logo,.77+.13*c.beat)
    write(im,'KHARTOUM',w*.5,y,th,186,HEAVY,width=w0,align=.5)
    mono(im,url,w*.5,y+th+(119 if v else 94)+26*(1-tick),40 if v else 38,
         175*tick,width=w*(.794 if v else .454),align=.5,space=.055)
    return camera(im,1.02+.105*(1-c.enter)-.05*c.drift)


@lru_cache(5)
def field(shot):
    # The texture is made of public case IDs and measured counts. No cell
    # contents or original user data are rendered into the film.
    a=canvas(2000,105)
    src=[r for r in MATCHED if shot!=9 or r['checks'].get('changed')]
    for j in range(6):
        for i in range(6):
            case=src[(j*7+i)%len(src)]
            if shot==12:
                text='INDEX  MATCH  '+TIMETABLE['id']
            elif shot==13:
                text='SUM  IF  '+SHOW['id']
            else:
                text=f'{case["id"]}  /  {case["formulas"]} FX'
            mono(a,text,i*331+6,1+j*17,12,220,width=302)
    return a

def race(im,c,x,y,bw,bh,idx,v,maxv,win):
    grow=[c.bar_a,c.bar_b,c.bar_c][idx]
    # Keep the true differences at linear scale even when a bar is very short.
    extent=round((v/maxv)*bw*grow)
    light=154 if win else 119
    rect(im,x,y,bw,bh,11)
    for i in range(61):
        xx=x+i*bw/60
        a=21 if i%10 else 33
        line(im,xx,y,xx,y+(bh if i%10==0 else 8),a)
        if i%10:line(im,xx,y+bh-8,xx,y+bh,a)
    if extent<=0:return
    rect(im,x,y,extent,bh,light*.62)
    tex=field(c.shot)
    start=int((c.f*.63+idx*137+224*c.leave+120*(1-grow))%(tex.shape[1]-bw))
    area=resize(tex[:,start:start+extent],extent,bh-8)
    paste(im,area,x,y+4,light/505,'add')
    line(im,x,y,x+extent-1,y,light+9,2)
    line(im,x,y+bh,x+extent-1,y+bh,light+9,2)
    # The hot moving edge terminates at the measured time.
    cap=round(6+4*(1-grow))
    rect(im,x+extent-min(cap,extent),y,min(cap,extent),bh,
         232 if win else 194)
    spot(im,x+extent-3,y+bh/2,115,3*bh,37*(1-grow)+20+9*c.beat)
    if grow<.996:
        sparks(im,x+extent,y+bh*.5,16,c.f/34,idx+100,110)
    elif win and 58<=c.f<91:
        # On the second downbeat, light the strongest result once.
        a=smooth(c.f,58,6)*(1-smooth(c.f,66,22))
        spot(im,x+extent*.54,y+bh/2,max(91,extent*1.25),bh*1.88,74*a)
        line(im,x,y+bh,x+extent-1,y+bh,light+9+72*a,2)

def chart(im,c):
    h,w=im.shape
    v=w<h
    s=c.shot
    vals=values(s)
    agreement=s==7
    limit=TOTALS['screened']['files']
    labels={7:'MATCHES',8:'LOAD',9:'EDIT',12:'TIMETABLE',13:'HORSE SHOW'}
    tags={7:'SAVED RESULTS',
          8:f'MEDIAN FILE  /  {TOTALS["load"]["medianFormulas"]} FORMULAS',
          9:f'MEDIAN FILE  /  {TOTALS["edit"]["medianFormulas"]} FORMULAS',
          12:'EDIT  /  CASE '+TIMETABLE['id'],13:'LOAD  /  CASE '+SHOW['id']}
    details={7:f'ALL FORMULAS  /  {limit} FILES',
             8:f'{TOTALS["load"]["files"]} FILES  /  {TRIES} LOADS EACH',
             9:f'{TOTALS["edit"]["files"]} FILES  /  {TRIES} EDITS EACH',
             12:f'{TIMETABLE["checks"]["changed"]} RESULTS CHANGE  /  {TRIES} RUNS',
             13:f'{SHOW["formulas"]:,} FORMULAS  /  {TRIES} RUNS'}
    metric='FILES' if agreement else ('MEDIAN OF MEDIANS (MS)' if s in (8,9) else 'MEDIAN MS')
    vmax=limit if agreement else max(vals)
    x0=85 if v else 108
    b=1-out(c.f,0,14)
    align=.5 if v else 0
    lx=540 if v else x0
    xx=94 if v else 883
    bw=w-xx-(94 if v else x0)
    bh=80 if v else 104
    yy=864 if v else 260
    gap=209 if v else 217
    hero=number_text(vals[0],s)
    label=labels[s]
    spot(im,lx+(.0 if v else 308),515,w*1.1 if v else 1322,1210,8+c.beat*4.3)
    y0=160 if v else 133
    mono(im,tags[s],lx,y0,32 if v else 29,178,limit=710,align=align,space=.09)
    # The left number is always Khartoum. Same order for the three engines.
    if v:
        write(im,label,lx,255+27*b,119,176,HEAVY,width=832 if s>=12 else 683 if agreement else 485,align=.5)
        mono(im,'KHARTOUM',lx,665,33,174,width=307,align=.5)
        length=576 if len(hero)>4 else 429
        ax=lx-(length+(213 if agreement else 124))/2
        ny=413
        nheight=196
    else:
        write(im,label,lx,270+40*b,110,166,HEAVY,width=665 if s>=12 or agreement else 467)
        mono(im,'KHARTOUM',lx,789,32,173,width=300,space=.16)
        length=530 if len(hero)>4 else 419
        ax=lx
        ny=446
        nheight=255
    gain=out(c.f,1,15)
    write(im,hero,ax,ny+54*(1-gain),nheight,199*gain,HEAVY,width=length)
    write(im,'/'+str(limit) if agreement else 'ms',ax+length+20,ny+nheight-74+54*(1-gain),74,
          180*gain,HEAVY,width=193 if agreement else 114)
    mono(im,metric,xx,776 if v else y0,29 if v else 28,158,limit=bw*.55,space=.065)
    mono(im,'HIGHER IS BETTER' if agreement else 'LOWER IS FASTER',xx+bw,
         776 if v else y0,29 if v else 28,155,align=1,space=.055)
    for i,value in enumerate(vals):
        xx0=xx
        y=yy+i*gap
        peak=value==(max(vals) if agreement else min(vals))
        bright=191 if peak else 161
        enter=out(c.f,1+3*i,16)
        mono(im,NAMES[i],xx0+38*(1-enter),y+9,36 if v else 35,bright,limit=bw-262,space=.045)
        mono(im,number_text(value,s),xx+bw,y,45,bright*enter,align=1,space=.012)
        race(im,c,xx,y+71,bw,bh,i,value,vmax,peak)
    note='SPREADSHEETBENCH VERIFIED' if agreement else 'CALC INCLUDES LOCAL UNO CALLS'
    if v:
        mono(im,details[s],w/2,1547,30,155,align=.5,limit=908,space=.06)
        mono(im,note,w/2,1620,23,135,align=.5,limit=912,space=.06)
    else:
        mono(im,details[s],x0,928,27,152,limit=732,space=.056)
        mono(im,note,w-x0,928,25,135,align=1,limit=886,space=.078)
    # A slow dolly between successive downbeats preserves a stable scale.
    return camera(im,1+.019*c.drift+.017*b+.012*c.leave,dx=-6*c.leave)


@lru_cache(5)
def plate(which):
    src=cv2.imread(str(CACHE/'frames'/(which+'.png')))
    if src is None:raise FileNotFoundError(which+' needs node capture.cjs')
    # Light a monochrome copy of the offline capture with the projected red.
    blue,green,red=cv2.split(src)
    return cv2.addWeighted(red,.64,green,.24,-7)

def project(im,src,corners,opacity=1,outline=False):
    h,w=im.shape
    v,u=src.shape
    start=np.float32([(0,0),(u-1,0),(u-1,v-1),(0,v-1)])
    corners=np.float32(corners)
    tr=cv2.getPerspectiveTransform(start,corners)
    mapped=cv2.warpPerspective(src,tr,(w,h),flags=cv2.INTER_LINEAR)
    if outline:cv2.polylines(mapped,[corners.astype(np.int32)],True,153,2,AA)
    if opacity!=1:mapped=cv2.convertScaleAbs(mapped,alpha=opacity)
    cv2.max(im,mapped,im)

def gallery(im,c):
    h,w=im.shape
    v=w<h
    s=c.f
    # Pull back past the formula bar into the live offline demo.
    p=out(s,0,38)
    tilt=1.0-.92*c.drift
    if v:
        wid=758+796*(1-p)
        x=w/2-wid*.5
        y=328-339*(1-p)
        y1=y-56*tilt
    else:
        wid=1500+1490*(1-p)-105*c.drift
        x=w/2-wid*.5
        y=115-129*(1-p)
        y1=y-67*tilt
    hi=wid*(781/436 if v else 850/1280)
    spot(im,w*.52,y+hi*.48,w*1.26,h*1.6,23)
    project(im,plate('phone' if v else 'stable'),[(x,y1),(x+wid,y+tilt*39),
            (x+wid-95*tilt,y+hi+67*tilt),(x+40*tilt,y+hi-50*tilt)],1,True)
    return camera(im,1+c.leave*.27,dy=-45*c.drift-.08*h*c.leave)

@lru_cache(3)
def appendix(w,cols):
    # 492 names taken from the shipping Blood export in the browser.
    n=(len(FUNCTIONS)+cols-1)//cols
    pitch=43
    card=canvas(w,pitch*n)
    for k,text in enumerate(FUNCTIONS):
        y=(k//cols)*pitch
        x=(k%cols)*w//cols
        mono(card,text,x+11,y+6,25,161,limit=w//cols-34,space=0)
    return card

def functions(im,c):
    h,w=im.shape
    v=w<h
    if v:
        x=84
        y=921
        rw=w-2*x
        rh=736
    else:
        x=928
        y=125
        rw=w-x-91
        rh=838
    # The light band sweeps through the function table as it feeds upward.
    a=appendix(rw,3)
    adv=out(c.f,0,56)
    top=round((a.shape[0]-rh-90)*(.3+.665*adv))
    card=a[top:top+rh].copy()
    density=np.sin(np.linspace(0,pi,rh,dtype=np.float32)).clip(0,1)**.48
    bright=round((top+rh*.435)/43)*43-top
    rect(card,0,bright-3,rw,41,222)
    paste(card,a[top+bright-3:top+bright+38],0,bright-3,1.4,'sub')
    mask=np.repeat(density[:,None],rw,axis=1)
    ink=cv2.multiply(card,mask,dtype=cv2.CV_8U)
    paste(im,ink,x,y)
    spot(im,x+rw*.46,y+bright,rw*1.2,670,11)
    tx=w/2 if v else 111
    al=.5 if v else 0
    yy=258 if v else 199
    mono(im,'BLOOD  /  WEBASSEMBLY',tx,yy,30,156,limit=770,align=al,space=.077)
    write(im,str(len(FUNCTIONS)),tx,yy+103+45*(1-c.enter),342,192,HEAVY,width=687,align=al)
    write(im,'FUNCTIONS',tx,yy+515,101,169,HEAVY,width=678,align=al)
    return camera(im,1.045-.044*c.drift+.08*c.leave,dx=-7*c.drift)

@lru_cache(2)
def archive_grid():
    """A folded sheet for each public file, in the test's digest order."""
    grid=canvas(800,840)
    for i,row in enumerate(CASES):
        x=40*(i%20)+7
        y=42*(i//20)+4
        points=[(x,y),(x+17,y),(x+25,y+8),(x+25,y+32),(x,y+32)]
        cv2.fillConvexPoly(grid,np.int32(points),216,AA)
        line(grid,x+16,y,x+16,y+9,49,2)
        line(grid,x+16,y+9,x+25,y+9,49,2)
        # A blank file icon indicates there are no formulas in the sheet.
        if row['formulas']:
            for j in range(3):
                line(grid,x+4,y+14+j*6,x+20-j*2,y+14+j*6,48,2)
    selected=np.array([int(not r['excluded']) for r in CASES],np.float32).reshape((20,20))
    assert selected.sum()==TOTALS['screened']['files']
    return grid,selected

def archive(im,c):
    h,w=im.shape
    v=w<h
    filter_on=c.shot==6
    grid,selected=archive_grid()
    i,j=np.mgrid[:20,:20]
    if filter_on:
        sweep=np.clip(c.f*.115-(i+.3*j)*.055,0,1)
        light=.75*(1-sweep)+(.11+.80*selected)*sweep
    else:
        sweep=np.clip((c.f+2)*.154-(i+.3*j)*.127,0,1)
        light=.75*sweep
    light+=.29*np.sin(sweep*pi)
    picture=cv2.multiply(grid,cv2.resize(light,(800,840),interpolation=cv2.INTER_NEAREST),dtype=cv2.CV_8U)
    x=140 if v else 987
    y=845 if v else 118
    paste(im,picture,x,y)
    offset=840*clamp(c.f/26)
    if c.f<26:
        line(im,x-15,y+offset,x+815,y+offset,197,2)
        spot(im,x+400,y+offset,1500,132,55)
    x=w/2 if v else 100
    al=.5 if v else 0
    subject=TOTALS['screened'] if filter_on else TOTALS['corpus']
    y=189 if v else 152
    assert TOTALS['opened']['files']==TOTALS['corpus']['files']
    name='COMPARABLE FILES' if filter_on else 'FILES OPENED'
    tag='SAVED FORMULA RESULTS' if filter_on else 'SPREADSHEETBENCH VERIFIED'
    mono(im,tag,x,y,30 if v else 31,173,limit=796,align=al,space=.05)
    write(im,str(subject['files']),x,y+82+33*(1-c.enter),300 if v else 328,188,HEAVY,
          width=672 if v else 717,align=al)
    write(im,name,x,y+(439 if v else 504),72 if v else 80,179,HEAVY,
          width=836 if v else 773,align=al)
    mono(im,f'{subject["formulas"]:,} FORMULAS',x,y+(569 if v else 690),34,159,align=al,space=.08)
    return camera(im,.986+.027*c.drift+.026*(1-c.enter)+.034*c.leave)

def school(im,c):
    """One school-cycle day value changes in a seven-day timetable."""
    h,w=im.shape
    v=w<h
    x=w/2
    y=507 if v else 139
    mono(im,'SCHOOL TIMETABLE',x,y,36 if v else 40,167,align=.5,space=.125)
    write(im,'ONE EDIT',x,y+118+39*(1-c.enter),164 if v else 226,190,HEAVY,
          width=912 if v else 1327,align=.5)
    pitch=123 if v else 193
    cy=y+(451 if v else 480)
    # Sweep across the cycle without reproducing the source values.
    p=6*out(c.f,2,47)
    for i in range(7):
        bx=x+(i-3)*pitch
        k=abs(i-p)
        amount=max(0,1-k)
        col=104+72*amount
        mono(im,str(i+1).zfill(2),bx,cy+23,56 if v else 73,col,align=.5)
        line(im,bx-pitch/2,cy-9,bx-pitch/2,cy+117,63,2)
    line(im,x+pitch*3.5,cy-9,x+pitch*3.5,cy+117,63,2)
    cx=x+pitch*(p-3)
    line(im,cx-pitch*.5,cy+121,cx+pitch*.5,cy+121,218,5)
    spot(im,cx,cy+69,pitch*1.98,309,47+22*c.beat)
    assert TIMETABLE['editPosition']=={'tab':1,'row':2,'col':2}
    mono(im,'7-DAY CYCLE   /   B2 + 1',x,cy+220,30,159,align=.5,space=.09)
    return camera(im,.951+.064*c.drift+.38*c.leave**2)

def cascade(im,c):
    h,w=im.shape
    v=w<h
    y=469 if v else 146
    changed=TIMETABLE['checks']['changed']
    # One luminous dash per changed result. The array is a counter,
    # not a screenshot of the private class calendar.
    for j in range(changed):
        a=(j+1)/changed
        x=(w*.5)+(j-(changed-1)/2)*(7 if v else 12)
        yy=y+(690 if v else 661)
        m=out(c.f,16*a,5)
        power=sin(a*4*pi-c.f*.18)
        line(im,x,yy,x,yy+8+(67+43*power)*m,33+150*m,3 if v else 5)
    mono(im,'INDEX  +  MATCH',w/2,y,33,165,align=.5,space=.18)
    write(im,str(changed),w*.5,y+103+41*(1-c.enter),309 if v else 328,193,HEAVY,
          width=617 if v else 749,align=.5)
    write(im,'RESULTS CHANGE',w*.5,y+(495 if v else 509),87 if v else 95,173,HEAVY,
          width=899 if v else 1196,align=.5)
    return camera(im,.947+.093*c.drift+.242*c.leave)

DRAW={2:title,3:gallery,4:functions,5:archive,6:archive,7:chart,8:chart,9:chart,
      10:school,11:cascade,12:chart,13:chart,15:end}
PRESETS={'wide':(1920,1080),'portrait':(1080,1920)}

def image(frame,aspect='wide'):
    c=CLOCK[frame]
    w,h=PRESETS[aspect]
    if c.shot in DRAW:
        src=DRAW[c.shot](canvas(w,h),c)
        result=optical(src,c.frame,'ruby' if c.shot in (2,15) else 'fire',
                       power=1.12 if c.shot in (2,10,15) else 1)
        if c.shot==15:
            result=cv2.convertScaleAbs(result,alpha=1-smooth(c.f,96,23))
    else:
        folder=CACHE/('render' if aspect=='wide' else 'portrait')
        path=folder/f'{frame:04}.png'
        if not path.is_file():raise FileNotFoundError(path)
        src=cv2.imread(str(path))
        assert src.shape[1]*h==src.shape[0]*w,frame
        if src.shape[:2]!=(h,w):src=resize(src,w,h)
        result=grade(src,frame,c.flash*.63)
        if c.shot==0 and c.f<12:
            result=cv2.convertScaleAbs(result,alpha=.035+.965*smooth(c.f,0,12))
    assert result.shape==(h,w,3) and result.dtype==np.uint8
    return result
