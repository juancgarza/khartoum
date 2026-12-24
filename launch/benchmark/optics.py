"""Draw the light-emitting type, reflections and practical lens effects."""
from functools import lru_cache
from io import BytesIO
from pathlib import Path
import cv2
import numpy as np
from fontTools.ttLib import TTFont
from PIL import Image, ImageDraw, ImageFont

HERE=Path(__file__).resolve().parent
BASE=HERE.parent.parent
CACHE=HERE.parent/'.cache'/'benchmark'
CACHE.mkdir(parents=True,exist_ok=True)
cv2.setNumThreads(1)
DIDONE='bodoni-moda-latin-500-normal'
HEAVY='bodoni-moda-latin-700-normal'
MONO='ibm-plex-mono-latin-600-normal'
AA=cv2.LINE_AA

def clamp(a,lo=0,hi=1):
    return min(hi,max(lo,a))

def ramp(f,start,duration):
    return clamp((f-start)/duration)

def smooth(f,start,duration):
    t=ramp(f,start,duration)
    return t*t*(3-2*t)

def out(f,start,duration):
    return 1-(1-ramp(f,start,duration))**3

def canvas(w,h):
    return np.zeros((h,w),np.uint8)

def resize(im,w,h):
    w,h=max(1,round(w)),max(1,round(h))
    return cv2.resize(im,(w,h),interpolation=cv2.INTER_AREA if im.shape[1]>w*1.3 else cv2.INTER_LINEAR)

def rect(im,x,y,w,h,level):
    x0,y0=max(0,round(x)),max(0,round(y))
    x1,y1=min(im.shape[1],round(x+w)),min(im.shape[0],round(y+h))
    if x1>x0 and y1>y0:
        im[y0:y1,x0:x1]=int(clamp(level,0,255))

def line(im,x,y,x2,y2,level=100,thickness=1):
    cv2.line(im,(round(x),round(y)),(round(x2),round(y2)),int(level),thickness,AA)

def paste(im,a,x,y,gain=1,blend='max'):
    x,y=round(x),round(y)
    if gain<=0 or not a.size or y>=im.shape[0] or x>=im.shape[1]:return
    w=min(a.shape[1],im.shape[1]-x)
    h=min(a.shape[0],im.shape[0]-y)
    if x+w<=0 or y+h<=0:return
    src=a[max(-y,0):h,max(-x,0):w]
    dest=im[max(y,0):y+h,max(x,0):x+w]
    if gain!=1:src=cv2.convertScaleAbs(src,alpha=gain)
    if blend=='max':cv2.max(dest,src,dest)
    elif blend=='add':cv2.add(dest,src,dest)
    elif blend=='sub':cv2.subtract(dest,src,dest)
    else:dest[:]=src

@lru_cache(None)
def face(font):
    f=TTFont(HERE/'fonts'/(font+'.woff2'))
    b=BytesIO()
    f.flavor=None
    f.save(b)
    return b.getvalue()

@lru_cache(60)
def fonts(font,size):
    return ImageFont.truetype(BytesIO(face(font)),size)

@lru_cache(450)
def type_mask(message,font,nominal,spacing):
    # Work at a larger optical size. Kern and trim the ink, including descenders.
    f=fonts(font,nominal)
    box=f.getbbox(message)
    pad=nominal//2
    tracking=spacing*nominal
    w=int(box[2]-box[0]+pad*2+max(0,tracking)*len(message)+3)
    a=Image.new('L',(w,box[3]-box[1]+pad*2))
    d=ImageDraw.Draw(a)
    if spacing==0:d.text((pad-box[0],pad-box[1]),message,font=f,fill=255)
    else:
        x=pad-box[0]
        for ch in message:
            d.text((round(x),pad-box[1]),ch,font=f,fill=255)
            x+=f.getlength(ch)+tracking
    return np.ascontiguousarray(np.asarray(a.crop(a.getbbox())))

def letters(msg,h,font=DIDONE,width=None,limit=None,space=0):
    # Use a small number of optical masters for zooms and letter sequences.
    size=52 if h<27 else 88 if h<51 else 160 if h<102 else 272 if h<195 else 432 if h<337 else 618
    a=type_mask(str(msg),font,size,space)
    w=width if width is not None else h*a.shape[1]/a.shape[0]
    if limit is not None:w=min(w,limit)
    return resize(a,w,h)

def write(im,msg,x,y,h,level=170,font=DIDONE,width=None,limit=None,align=0,space=0,blend='max'):
    if level<=0:return 0
    a=letters(msg,h,font,width,limit,space)
    paste(im,a,x-a.shape[1]*align,y,level/255,blend)
    return a.shape[1]

def mono(im,msg,x,y,h,level=145,width=None,limit=None,align=0,space=.035,blend='max'):
    return write(im,msg,x,y,h,level,MONO,width,limit,align,space,blend)

@lru_cache(8)
def radial(w,h):
    x=np.linspace(-1,1,w,dtype=np.float32)[None,:]
    y=np.linspace(-1,1,h,dtype=np.float32)[:,None]
    r=x*x+y*y
    return (255*(1-np.clip(r,0,1))**3).astype(np.uint8)

def spot(im,x,y,w,h,strength):
    if strength<1:return
    paste(im,resize(radial(256,192),w,h),x-w/2,y-h/2,strength/255,'add')

@lru_cache(4)
def vignette(w,h):
    x=np.linspace(-1,1,w,dtype=np.float32)[None,:]
    y=np.linspace(-1,1,h,dtype=np.float32)[:,None]
    return ((np.minimum(x*x+y*y,2.0)**2)*2.75).astype(np.uint8)

@lru_cache(8)
def palette(tone):
    # A deep red emulsion with a second, orange response in bright edges.
    keys=[0,4,12,34,66,105,146,186,211,242,255]
    rgb=([(1,0,1),(9,2,4),(22,3,4),(61,6,11),(112,8,16),(177,13,19),
          (229,21,26),(255,32,39),(255,49,45),(255,106,91),(255,184,151)]
          if tone=='ruby' else
         [(1,0,1),(9,2,3),(23,4,3),(59,8,6),(117,17,11),(180,29,15),
          (231,43,26),(255,61,37),(255,75,45),(255,123,80),(255,203,169)])
    a=np.empty((256,1,3),np.uint8)
    for ch in range(3):
        a[:,0,2-ch]=np.interp(np.arange(256),keys,[c[ch] for c in rgb])
    return a

def optical(im,frame,tone='fire',power=1,grain=1):
    h,w=im.shape
    light=canvas(w,h)
    # Small hot edge, then diffused red light expanding into the black.
    for div,sigma,mix in ((3,1.29,.22),(10,2,.32),(26,3.8,.27),(60,4.9,.16)):
        blur=cv2.GaussianBlur(resize(im,w//div,h//div),(0,0),sigma)
        cv2.addWeighted(light,1,resize(blur,w,h),mix*power,0,light)
    # Expose the dark film around the type, preserving the red in solid strokes.
    light=cv2.multiply(light,cv2.bitwise_not(im),scale=1/255)
    result=cv2.add(im,light)
    cv2.subtract(result,vignette(w,h),result)
    if grain:
        noise=np.empty((h,w),np.uint8)
        cv2.setRNGSeed(frame*4367+8734)
        cv2.randn(noise,6,1.31*grain)
        cv2.addWeighted(result,1,noise,1,-5.42,result)
    return cv2.applyColorMap(result,palette(tone))

def camera(im,scale=1,dx=0,dy=0,angle=0,anchor=None):
    h,w=im.shape[:2]
    if scale==1 and dx==dy==angle==0:return im
    m=cv2.getRotationMatrix2D(anchor or (w*.5,h*.5),angle,scale)
    m[:,2]+=[dx,dy]
    return cv2.warpAffine(im,m,(w,h),flags=cv2.INTER_LINEAR)

def grade(im,frame,flare=0):
    h,w=im.shape[:2]
    red=cv2.extractChannel(im,2)
    for div,sigma,amount in ((4,2.7,.115),(16,3.5,.135),(40,4,.14)):
        a=cv2.GaussianBlur(resize(red,w//div,h//div),(0,0),sigma)
        a=cv2.subtract(a,21)
        cv2.addWeighted(red,1,resize(a,w,h),amount,0,red)
    cv2.insertChannel(red,im,2)
    if flare>0:
        pin=canvas(w,h)
        spot(pin,w*.5,h*.59,w*1.4,h*1.3,180*flare)
        spot(pin,w*.5,h*.57,w*1.82,h*.13,90*flare)
        cv2.add(im,cv2.applyColorMap(pin,palette('fire')),im)
    grain=np.empty((h,w),np.uint8)
    cv2.setRNGSeed(frame*1229+186)
    cv2.randn(grain,8,1.64)
    return cv2.addWeighted(im,1,cv2.cvtColor(grain,cv2.COLOR_GRAY2BGR),1,-8,im)
