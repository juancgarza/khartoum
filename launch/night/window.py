"""City lights defocused behind a dark, rain-spattered pane for the night titles."""
import numpy as np
import cv2 as cv

def window(w,h):
    rng=np.random.default_rng(648)
    H,W=h+150,w+150
    # Start with broad pools of light. Points outside the focal plane produce soft irises.
    vignette=np.zeros((H,W,3),dtype='f')
    vignette[:]=(18,10,12)
    def bulb(x,y,r,color,softness):
        l=max(0,int(x-2*r)); right=min(W,int(x+2*r)+1)
        t=max(0,int(y-2*r)); b=min(H,int(y+2*r)+1)
        if right<=l or b<=t:return
        yy,xx=np.ogrid[t:b,l:right]
        d=np.sqrt((xx-x)**2+(yy-y)**2)/r
        alpha=np.exp(-1.21*d**2) if softness>0.8 else (1+np.exp(-((d-.89)/.12)**2)*.27)/(1+np.exp((d-1)/softness))
        vignette[t:b,l:right]+=alpha[:,:,None]*np.array(color)
    for x,y,light in [(.05,.15,(84,44,21)),(.0,.82,(49,23,99)),(.91,.18,(50,14,110)),(1.,.8,(78,49,33))]:
        bulb(x*W,y*H,min(w,h)*.41,light,1)
        for _ in range(19):
            p=x*W+rng.normal(0,W*.104); q=y*H+rng.normal(0,H*.126)
            bulb(p,q,rng.uniform(21,98),np.array(light)*rng.uniform(.2,1.04),rng.uniform(.056,.19))
    # Refract the distant lights through thousands of convex beads on the glass.
    y,x=np.indices((H,W),dtype='f')
    normal_x=np.zeros_like(x)
    normal_y=np.zeros_like(x)
    glint=np.zeros_like(x)
    for _ in range(4400):
        cx=rng.uniform(0,W);cy=rng.uniform(0,H)
        radius=1.15+16.0*rng.power(.25)
        if radius>7 and .25<cx/W<.75:continue
        stretch=rng.uniform(.93,1.6)
        r=radius*stretch
        crop=np.s_[max(0,int(cy-r)):int(cy+r+1),max(0,int(cx-radius)):int(cx+radius+1)]
        a=(x[crop]-cx)/radius;b=(y[crop]-cy)/r
        a*=1-.13*b
        q=1-a*a-b*b
        inside=q>0
        normal_x[crop][inside]=a[inside]
        normal_y[crop][inside]=b[inside]
        glint[crop][inside]=(.4*np.exp(-((a[inside]-.24)**2+(b[inside]-.66)**2)*17)+.13*np.exp(-q[inside]*7))
    image=cv.remap(vignette,x-normal_x*195,y-normal_y*250,cv.INTER_LINEAR,borderMode=cv.BORDER_REFLECT)
    image+=glint[:,:,None]*(vignette+44)
    dist=((x/W-.5)**2*3+(y/H-.49)**2*2.4)
    image*=np.clip(.16+dist*.76,.15,.95)[:,:,None]
    image+=(9,4,6)
    return cv.GaussianBlur(np.uint8(np.clip(image,0,255)),(0,0),1.26)
