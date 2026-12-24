"""Titles and spoken captions for After Hours."""
from composite import *
from window import window

cues=[
    (.44,1.3,'Shhh…',None),
    (1.58,3.02,'The horse is asleep.',None),
    (3.83,5.67,'His rent just went up',None),
    (5.67,7.58,'seven hundred dollars.',None),
    (8.60,10.47,'Let’s open Khartoum.',None),
    (11.32,13.41,'Change one little cell.',None),
    (15.28,17.16,'And there’s our new total.',None),
    (17.58,20.68,'Four thousand, nine hundred and eighty.','Four thousand,\nnine hundred and eighty.'),
    (21.02,22.73,'Up goes March.',None),
    (23.13,24.32,'Let’s check with',None),
    (24.32,27.05,'S… Q… L.',None),
    (30.46,31.96,'Same number.',None),
    (32.8,34.89,'We’ll tell him in the morning.','We’ll tell him\nin the morning.')
]
output=Path('output/ASMR')
output.mkdir(parents=True,exist_ok=True)
subtitles(output/'Khartoum-ASMR.srt',cues)
# Optional closed captions for the stereo recording, including the sound design.
def sound_captions():
    def timecode(t):
        return stamp(t).replace(',', '.')
    cc = [(a,b,s) for a,b,s,_ in cues]
    cc[0]=(0,1.45,'[Soft rain against the window]\n[Whispering] Shhh…')
    cc[10]=(24.32,27.05,'[Keys tap from left to right]\nS… Q… L.')
    cc.extend([
        (13.45,15.24,'[Four light taps, then Enter]'),
        (27.2,30.39,'[Two bursts of typing, then a click]'),
        (34.96,36.8,'[Rain fades away]'),
    ])
    text='WEBVTT\n\n'+''.join(f'{timecode(a)} --> {timecode(b)}\n{s}\n\n' for a,b,s in sorted(cc))
    (output/'Khartoum-ASMR.vtt').write_text(text)
sound_captions()
pearl=(221,234,245)
rose=(123,90,248)
def moon(size):
    m=np.zeros((300,300),'uint8')
    cv.circle(m,(150,150),138,255,-1,cv.LINE_AA)
    cv.circle(m,(205,91),132,0,-1,cv.LINE_AA)
    return fit(m,size)
def after_hours(im,x,y,sz=34):
    tag=textmask('A F T E R   H O U R S','bold',sz)
    width=tag.shape[1]+round(sz*2)
    draw(im,moon(round(sz*1.25)),x-width/2+sz*.55,y,rose)
    draw(im,tag,x+sz,y,pearl,.94)
def words(im,t):
    h,w=im.shape[:2]
    p=h>w
    sz=52 if p else 47
    for a,b,script,v in cues:
        if not a<=t<b: continue
        alpha=step((t-a)/.136)*step((b-t)/.16)
        active=v if v and p else script
        if script.startswith('S…'):
            active='S…' if t<25.27 else 'S… Q…' if t<26.34 else script
        items=active.splitlines()
        for i,string in enumerate(items):
            mask=textmask(string,'reg',sz)
            if mask.shape[1]>.88*w:mask=fit(mask,round(.88*w))
            y=(.788 if p else .875)*h+(i-(len(items)-1)/2)*sz*1.26
            draw(im,mask,w/2+2,y+3,(2,1,4),.92*alpha)
            draw(im,mask,w/2,y,pearl,.95*alpha)
@lru_cache(maxsize=2)
def glass(w,h):
    path=cache/f'glass-{w}.png'
    if path.exists():return cv.imread(str(path))
    fog=window(w,h)
    assert cv.imwrite(str(path),fog)
    return fog

def title(im,u,end):
    h,w=im.shape[:2]
    p=h>w
    xp=64+(u-.5)*36;yp=78-(u-.5)*21
    cv.getRectSubPix(glass(w,h),(w,h),(xp+(w-1)/2,yp+(h-1)/2),im)
    cx=w/2
    cy=h*(.45 if not end else .47)
    span=round(w*(.82 if p else .65))
    if p:
        draw(im,svg('mark',250),cx,cy-189,rose)
        draw(im,svg('wordmark',span),cx,cy+115,pearl)
        baseline=cy+318
    else:
        icon=round(span*.183)
        draw(im,svg('mark',icon),cx-span/2+icon/2,cy,rose)
        draw(im,svg('wordmark',round(span*.783)),cx+span*.1085,cy,pearl)
        baseline=cy+208
    if end:
        url=textmask('khartoum.jcgarzar.workers.dev','reg',49)
        if url.shape[1]>.87*w:url=fit(url,int(.87*w))
        draw(im,url,cx,baseline,pearl,.97)
    else:
        after_hours(im,cx,baseline,40 if p else 35)
