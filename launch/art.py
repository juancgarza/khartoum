from pathlib import Path
import numpy as np, cv2 as cv, math, ctypes as ct, io, os
from PIL import Image, ImageFont, ImageDraw
from functools import lru_cache
import cairosvg
from fontTools.ttLib import TTFont
cv.setNumThreads(1)
web=Path('brand') if Path('brand').is_dir() else Path('../khartoum/web')
night_edit=os.getenv('KHARTOUM_EDIT')=='night'
cache=Path('.cache/night' if night_edit else '.cache')
moves=np.loadtxt(cache/'moves',np.float32)
assert moves.shape==(1104 if night_edit else 744,13)
for target,source in [('anton','anton'),('bold','openmono-bold-latin'),('reg','openmono-regular-latin')]:
    dst=cache/(target+'.ttf')
    if not dst.exists():
        f=TTFont(str(web/'fonts'/(source+'.woff2')))
        f.flavor=None
        f.save(str(dst))
@lru_cache(150)
def font(face,size):return ImageFont.truetype(str(cache/(face+'.ttf')),size)
@lru_cache(100)
def textmask(s,face,sz):
    f=font(face,sz)
    l,t,r,b=f.getbbox(s)
    im=Image.new('L',(r-l+8,b-t+8))
    ImageDraw.Draw(im).text((4-l,4-t),s,255,font=f)
    return np.array(im.crop(im.getbbox()))
@lru_cache(8)
def svg(name,w):
    data=cairosvg.svg2png(url=str(web/(name+'.svg')),output_width=w)
    return np.array(Image.open(io.BytesIO(data)).getchannel('A'))
def fit(mask,w,h=0):
    return cv.resize(mask,(w,h or round(w*len(mask)/mask.shape[1])),interpolation=cv.INTER_AREA if w<mask.shape[1] else cv.INTER_CUBIC)
def centerpaste(a,m,x,y):
    h,w=m.shape
    x=round(x-w*.5);y=round(y-h*.5)
    a[y:y+h,x:x+w]=m
bank=np.zeros((27,512,512),np.uint8)
centerpaste(bank[0],fit(svg('mark',500),242),256,256)
centerpaste(bank[1],fit(textmask('+$700','bold',154),300,202),256,257)
for i,s in enumerate(['S','Q','L','A','B','C','D','E','F','G','%','7','8','9','+','/','4','5','6','*','=', '1','2','3','0']):
    m=textmask(s,'bold',252 if i<3 else 163)
    centerpaste(bank[i+2],m,256,257)
lib=ct.CDLL(str(cache.resolve()/'keys.so'))
ptr=ct.c_void_p
lib.keys.argtypes=[ptr,ct.c_int,ct.c_int,ptr,ct.c_int,ptr]
lib.keys.restype=None
lib.focusmix.argtypes=[ptr,ptr,ptr,ptr,ct.c_int]
lib.focusmix.restype=None
def blur(im,sigma):
    if sigma<.3:return im
    h,w=im.shape[:2]
    small=cv.resize(im,(max(1,int(w/max(1,sigma*.55))),max(1,int(h/max(1,sigma*.55)))),interpolation=cv.INTER_LINEAR)
    sm=cv.GaussianBlur(small,(0,0),min(sigma,1.8))
    return cv.resize(sm,(w,h),interpolation=cv.INTER_LINEAR)
def keys(frame,w,h):
    src=np.empty((h,w,4),np.uint8)
    lib.keys(src.ctypes.data,w,h,bank.ctypes.data,int(moves[frame,1]),moves[frame,2:].ctypes.data)
    im=cv.cvtColor(src,cv.COLOR_BGRA2BGR)
    mid=blur(im,4.6*max(w,h)/1920)
    far=blur(im,18*max(w,h)/1920)
    lib.focusmix(src.ctypes.data,im.ctypes.data,mid.ctypes.data,far.ctypes.data,w*h)
    hot=cv.subtract(im,(125,125,125,0))
    return cv.addWeighted(im,1,blur(hot,15*max(w,h)/1920),.28,0)
if __name__=='__main__':
    for frame in (0,18,54,435):
        im=keys(frame,832,468)
        cv.imwrite('.cache/key%d.jpg'%frame,im)
