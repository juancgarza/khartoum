"""Title key visual and waveform extracted from the master recording."""
from after_hours import *

def contour():
    pcm=subprocess.check_output(['ffmpeg','-loglevel','error','-i',str(output/'Khartoum-ASMR.wav'),
                                 '-ac','1','-ar','16000','-f','f32le','-'])
    # Use the opening "Shhh... the horse is asleep" as the cover's sound print.
    a=np.frombuffer(pcm,dtype='<f4')[:16000*3].reshape(50,-1)
    amp=np.sqrt(np.mean(a**2,axis=1))
    return (amp/amp.max())**.63

def audio_mark(im,x,y,signal):
    m=textmask('ASMR','bold',44)
    draw(im,m,x,y,rose,.99,anchor='lc')
    x+=m.shape[1]+34
    for i,volume in enumerate(signal):
        length=1+round(volume*31)
        line(im,(x+i*11,y-length),(x+i*11,y+length),rose,5)

def make(p,signal):
    w,h=(1080,1920) if p else (1920,1080)
    rainy=glass(w,h)[75:h+75,75:w+75].copy()
    key=cv.LUT(cv.imread(str(cache/f'keys-{w}-{31 if p else 64}.jpg')),colour_curve())
    if p:
        shift=232
        a=np.clip((np.arange(h)-780)/545,0,1)
        a=(1-a*a*(3-2*a))[:,None,None]
        key=np.roll(key,-shift,axis=0)
        dx=105;dy=1327;size=870
    else:
        shift=576
        a=np.clip((np.arange(w)-shift)/698,0,1)
        a=(a*a*(3-2*a))[None,:,None]
        key=np.roll(key,shift,axis=1)
        dx=133;dy=536;size=817
    a=a.astype('f')
    im=np.uint8(np.clip(key*a+rainy*(1-.88*a),0,255))
    mk=fit(svg('wordmark',1500),size)
    draw(im,mk,dx,dy,pearl,anchor='lc')
    label=textmask('A F T E R   H O U R S','bold',39)
    if p:
        after_hours(im,w/2,dy-168,39)
        audio_mark(im,round(w/2-342),dy+174,signal)
    else:
        draw(im,moon(51),dx+23,dy-177,rose)
        draw(im,label,dx+77,dy-177,pearl,anchor='lc')
        audio_mark(im,dx,dy+175,signal)
    file=output/('Khartoum-ASMR-cover'+('-vertical' if p else '')+'.png')
    assert cv.imwrite(str(file),im)
    small=cv.resize(im,(468,832) if p else (864,486),interpolation=cv.INTER_AREA)
    assert cv.imwrite(str(cache/f'poster{w}.jpg'),small,[cv.IMWRITE_JPEG_QUALITY,93])

if __name__=='__main__':
    signal=contour()
    for p in [False,True]:make(p,signal)
