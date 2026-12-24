"""Compose actual Khartoum captures and procedural key footage on the Blood edit."""
from art import *
import argparse,sys,subprocess,time
RED=(68,38,246)
HOT=(88,63,255)
IVORY=(228,240,249)
INK=(12,10,10)
FPS=30
white=(255,255,255)
# On-screen words follow the spoken performance. The optical titles stand in for captions on shots 3 and 4.
lines=[
 (.09,1.12,"Our horse just got a",None),
 (1.12,2.97,"$700 rent increase.",None),
 (3.06,4.84,"So we built a spreadsheet.",None),
 (4.94,5.9,"In Blood.",None),
 (6.15,7.60,"This is Khartoum.",None),
 (7.78,9.14,"Change one cell.",None),
 (9.19,10.94,"March goes from $4,280",None),
 (10.94,12.24,"to $4,980.",None),
 (12.42,13.89,"The chart updates.",None),
 (14.0,15.42,"Don’t trust the math?",None),
 (15.48,17.39,"Run SQL on the sheet.",None),
 (17.62,18.99,"Right in your browser.",None),
 (19.44,20.67,"Same number.",None),
 (20.98,23.37,"The horse has requested a recount.","The horse has requested\na recount."),
]
def stamp(t):
    ms=round(t*1000)
    return f'00:00:{ms//1000:02d},{ms%1000:03d}'
def subtitles(path, cues):
    Path(path).write_text(''.join(f'{i+1}\n{stamp(a)} --> {stamp(b)}\n{s}\n\n' for i,(a,b,s,_) in enumerate(cues)))
if not night_edit:
    subtitles('output/Khartoum.srt', lines)
def mix(a,b,u):return a+(b-a)*u
def clamp(x):return max(0.,min(1.,x))
def step(x):x=clamp(x);return x*x*(3-2*x)
def box(im,x1,y1,x2,y2,c):
    cv.rectangle(im,(round(x1),round(y1)),(round(x2),round(y2)),c,-1)
def draw(im,m,x,y,color,alpha=1,anchor='cc'):
    h,w=m.shape
    x=round(x-{'l':0,'r':w,'c':w/2}[anchor[0]])
    y=round(y-{'t':0,'b':h,'c':h/2}[anchor[1]])
    xl=max(0,x);xr=min(x+w,im.shape[1]);yt=max(0,y);yb=min(y+h,len(im))
    if xl>=xr or yt>=yb:return
    a=m[yt-y:yb-y,xl-x:xr-x]
    if alpha<1:a=cv.convertScaleAbs(a,alpha=max(0,alpha))
    roi=im[yt:yb,xl:xr]
    a=cv.cvtColor(a,cv.COLOR_GRAY2BGR)
    cv.add(cv.multiply(roi,cv.bitwise_not(a),scale=1/255),cv.multiply(a,tuple(float(v) for v in color)+(0,),scale=1/255),dst=roi)
def line(im,p,q,c,t=2):
    cv.line(im,tuple(round(a) for a in p),tuple(round(a) for a in q),c,t,cv.LINE_AA)
def dash(im,p,q,c,space=21,width=2):
    x,y=p;dx,dy=q[0]-x,q[1]-y
    n=max(1,int(math.hypot(dx,dy)/space))
    for i in range(n):
        line(im,(x+dx*i/n,y+dy*i/n),(x+dx*(i+.52)/n,y+dy*(i+.52)/n),c,width)
def pointer(im,x,y,scale=1.,down=0):
    pp=np.array([[0,0],[4,54],[17,42],[31,66],[42,59],[28,37],[46,35]],float)
    p=np.rint(pp*(scale*(1-.17*down))+(x,y)).astype(np.int32)
    cv.polylines(im,[p],True,(3,3,3),8,cv.LINE_AA)
    cv.fillPoly(im,[p],IVORY,cv.LINE_AA)
def label(im,s,x,y,sz=28,c=RED):
    m=textmask(s,"bold",sz)
    w,h=m.shape[1]+32,round(sz*1.65)
    box(im,x-w/2,y-h/2,x+w/2,y+h/2,c)
    draw(im,m,x,y,INK if c!=RED else white)
def corners(im,x,y,w,h,c,n=18):
    for a in [-1,1]:
        for b in [-1,1]:
            p=(x+a*w/2,y+b*h/2)
            for q in [(p[0]-n*a,p[1]),(p[0],p[1]-n*b)]:
                line(im,p,q,c,3)
@lru_cache(16)
def shot(name):
    im=cv.imread('shots/'+name+'.png')
    assert im is not None and im.shape==(1600,2560,3)
    return im
def project(im,src,cx,cy,view,tilt=0,yaw=0,roll=0,tx=.5,ty=.5,border=False):
    # Screen in a pinhole camera. Input positions are in the native capture's pixel units.
    h,w=im.shape[:2];f=max(w,h)*1.65
    a,b,r=map(math.radians,(tilt,yaw,roll))
    ca,sa,cb,sb,cr,sr=math.cos(a),math.sin(a),math.cos(b),math.sin(b),math.cos(r),math.sin(r)
    z=w/view
    u=np.array([[cr,-sr,0],[sr,cr,0],[0,0,1.]]) @ np.array([[cb,sb*sa,0],[0,ca,0],[sb,-sa,1.]])
    M=np.array([[z,0,w*tx*z/f],[0,z,h*ty*z/f],[0,0,z/f]]) @ u
    M[:,2]=[w*tx,h*ty,1.]
    M=M@np.array([[1,0,-cx],[0,1,-cy],[0,0,1.]])
    cv.warpPerspective(src,M,(w,h),im,flags=cv.INTER_LINEAR,borderMode=cv.BORDER_TRANSPARENT if border else cv.BORDER_CONSTANT,borderValue=INK)
    def pt(x,y):
        v=M@[x,y,1]
        return (v[0]/v[2],v[1]/v[2])
    return pt
def circle(im,p,r,col,thick):
    cv.circle(im,tuple(round(a) for a in p),round(r),col,thick,cv.LINE_AA)

class Movie:
 def __init__(self,vert):
    self.p=vert;self.w,self.h=(1080,1920) if vert else (1920,1080)
    w,h=self.w,self.h
    X,Y=np.meshgrid(np.linspace(-1,1,w,dtype='f'),np.linspace(-1,1,h,dtype='f'))
    r=X**2+Y**2
    self.vig=cv.cvtColor((255*np.clip(1-.21*r**1.6,.24,1)).astype('uint8'),cv.COLOR_GRAY2BGR)
    self.grade=np.full((h,w,3),INK,dtype=np.uint8)
    self.grade[:,:,2]+=(22*np.exp(-r*2)).astype('uint8')
    self.grade[:,:,1]+=(5*np.exp(-r*2)).astype('uint8')
    self.red=np.zeros_like(self.grade)
    self.red[:,:,0]=(56+17*(1-Y)/2).astype('uint8')
    self.red[:,:,1]=(26+17*(1-Y)/2).astype('uint8')
    self.red[:,:,2]=(232+21*(1-X)/2).astype('uint8')
    self.std=np.zeros_like(self.grade);self.std[:]=INK
    self.noise=cv.cvtColor(np.random.default_rng(87).normal(128.5,1.62,(h+50,w+50)).astype('uint8'),cv.COLOR_GRAY2BGR)
    self.dots=self.grade.copy()
    self.dots[::42,::42]=(45,40,90)
    self.dots[1::42,::42]=(40,35,80)
    self.dots[::42,1::42]=(40,35,80)
    self.fade=np.zeros_like(self.std)
    alpha=np.clip((Y-(.148 if vert else .345))*2.42,0,1)
    self.fade[:]=np.uint8(255*(1-.91*alpha[:,:,None]))
    self.band=cv.cvtColor(np.uint8(255*(.18+.82*np.exp(-((Y+.048)/(.103 if vert else .156))**4))),cv.COLOR_GRAY2BGR)
    self.cursor=0
 def caption(self,im,t):
    p=self.p;w=self.w;h=self.h
    for a,b,s,v in lines:
        if a<=t<b:
            txt=v if p and v else s
            sz=52 if p else 46
            yy=(.804 if p else .895)*h
            items=txt.splitlines()
            for i,item in enumerate(items):
                m=textmask(item,'reg',sz)
                if m.shape[1]>.90*w:m=fit(m,round(.90*w))
                y=yy+(i-(len(items)-1)/2)*(sz*1.28)
                draw(im,m,w/2+2,y+3,(0,0,0),.82)
                draw(im,m,w/2,y,IVORY)
 def plate(self,im,f,idx,press):
    w,h,p=self.w,self.h,self.p
    im[:]=self.red if idx==3 else self.std
    if idx==3:
        # Red ink register, quickly resolved into type.
        letters=['IN','BLOOD.'] if p else ['IN BLOOD.']
        for i,s in enumerate(letters):
            m=textmask(s,'anton',494)
            size=round((.86 if s!='IN' else .215)*w*(1.015-.015*press))
            y=(.5 if not p else [.379,.567][i])*h
            draw(im,fit(m,size),w*.5,y+(.98-press)*130,INK)
        return
    end=idx==13
    y=(.430 if end else .48)*h
    span=w*(.86 if p else .71)
    wm=svg('wordmark',1900)
    mark=svg('mark',570)
    if p:
        draw(im,fit(mark,round(span*.285)),w*.5,y-235+(1-press)*62,RED)
        draw(im,fit(wm,round(span)),w*.5,y+58+(1-press)*90,IVORY if end else RED)
        yy=y+246
    else:
        am=round(span*.174);aw=round(span*.789)
        draw(im,fit(mark,am),w*.5-span*.5+am/2,y+(1-press)*75,RED)
        draw(im,fit(wm,aw),w*.5+span*.5-aw/2,y+(1-press)*88,IVORY if end else RED)
        yy=y+span*.147
    tag='khartoum.jcgarzar.workers.dev' if end else 'HORSE SHEETS IN BLOOD'
    m=textmask(tag,'reg' if end else 'bold',54 if end else 39)
    if p and m.shape[1]>w*.906:m=fit(m,int(w*.906))
    draw(im,m,w*.5,yy+(1-press)*110,IVORY,.96)
 def frame(self,frame,cue=None):
    w,h,p=self.w,self.h,self.p
    _,idx,u,d,s,wh,out,bounce,k1,k2,k3,roll,chart=map(float,moves[frame])
    # A new cut may retime recorded UI events independently of the camera.
    f=frame if cue is None else cue
    t=frame/30;idx=int(idx)
    im=self.std.copy()
    if idx in (0,1,8):
        path=cache/f'keys-{w}-{frame}.jpg'
        im=cv.imread(str(path)) if path.exists() else keys(frame,w,h)
    elif idx in (3,4,13):
        self.plate(im,frame,idx,bounce)
    elif idx==2:
        im[:]=self.dots
        # Track along the sheet from its top edge toward the total row.
        if p: args=(1025+138*d,620+140*d,920+242*d,23-13*d,-10+5*d,-8+5*d,.50,.455)
        else: args=(1080+164*d,648+113*d,1760+1160*d,29-14*d,-18+11*d,-10+7*d,.50,.453)
        pt=project(im,shot("start"),*args,border=True)
        x,y=pt(1202,908)
        for orig in [(1064,882),(1340,882),(1064,936),(1340,936)]:
            a,b=pt(*orig)
            box(im,a-4,b-4,a+4,b+4,white)
        if not p:
            line(im,pt(0,1601),pt(2560,1601),RED,3)
            line(im,pt(2560,1601),pt(2560,0),RED,3)
        dash(im,(x,y+24),(x,y+24+s*79),HOT,12)
        label(im,'D10',x,y+127,26)
    elif idx==5:
        source='start' if f<240 else 'select' if f<247 else 'typing0' if f<251 else 'typing1' if f<255 else 'typing2' if f<259 else 'typing3' if f<265 else 'updated'
        span=(492 if p else 894)+(1-s)*186-60*u
        pt=project(im,shot(source),1202,463,span,8-6*u,-6+4*u,-3+2*u,.5,.438)
        x,y=pt(1202,476)
        ax,ay=pt(1064,449);bx,by=pt(1341,504)
        corners(im,x,y,bx-ax+31,by-ay+29,(230,228,230),17)
        mv=step((f-232)/8)
        px,py=pt(1380-106*mv,558-68*mv)
        pointer(im,px+step((f-243)/9)*.19*w,py+step((f-243)/9)*.175*h,1.16,k1)
        tx1,ty1=pt(1202,366)
        label(im,"D2",tx1,ty1,38)
        dash(im,(tx1,ty1+37),(tx1,ay-20),HOT,13)
    elif idx==6:
        src=shot('start' if f<327 else 'updated')
        span=(470 if p else 946)-67*d-31*roll
        pt=project(im,src,1202,908,span,6.0-5*d,-6+6*d,1.8-1.8*d,.5,.476)
        x,y=pt(1202,908);l,top=pt(1064,882);right,bot=pt(1341,936)
        cv.multiply(im,self.band,im,scale=1/255)
        corners(im,x,y,right-l+34+(1-roll)*18,bot-top+36,IVORY if f<327 else HOT,18)
        ly=y-(315 if p else 214)
        dash(im,(x,ly+35),(x,top-25),IVORY,17)
        label(im,'=SUM(D2:D9)',x,ly,38 if p else 34,IVORY)
        if not night_edit and 327<=f<339:
            add=(1-roll)*.32
            im=cv.addWeighted(im,1-add,self.red,add,0)
    elif idx==7:
        src=shot('updated').copy()
        # Bring the actual March bar from its pre-edit height to its new height.
        if chart<.995:
            src[1240:1408,683:738]=shot('start')[1240:1408,683:738]
            cv.rectangle(src,(688,round(mix(1286,1265,chart))),(731,1408),(80,53,238),-1)
        span=(636 if p else 1330)+152*u
        pt=project(im,src,724+64*u,1285,span,14-7*d,8-12*u,-3+4*u,.5,.464)
        x,y=pt(709,1286-21*chart)
        circle(im,(x,y),8,IVORY,-1)
        dash(im,(x,y-11),(x,y-119),IVORY,14)
        label(im,"$4,980" if chart>.48 else "$4,280",x,y-145,31)
    elif idx==9:
        src=shot('sql' if f<471 else 'query0' if f<475 else 'query1' if f<480 else 'query2' if f<485 else 'query3' if f<490 else 'query4')
        span=mix(1480,985,s) if not p else mix(980,884,s)
        pt=project(im,src,1013 if p else 1015,396,span,14-12*d,-8+7*d,-3+3*d,.49,.423)
    elif idx==10:
        src=shot('query4' if f<551 else 'answer')
        pt=project(im,src,2393,183,(516 if p else 822)-80*u,6,-4,-3,.51,.415)
        v=step((f-529)/18)
        x,y=pt(2100+304*v,318-120*v)
        pointer(im,x,y,1.28,step((f-547)/3)*(1-step((f-551)/4)))
    elif idx==11:
        pt=project(im,shot('answer'),634,827,(393 if p else 660)-114*d,5-4*u,-4+2*u,1-1*d,.496,.423)
        x,y=pt(633,858)
        corners(im,x,y,(440 if p else 370)*bounce,155*bounce,HOT,28)
        dash(im,(x,y+85),(x,y+139),HOT,14)
        label(im,"D10  =  $4,980",x,y+184,37 if p else 34)
    elif idx==12:
        pt=project(im,shot('horse'),283,476,(522 if p else 1018)-99*d,10-7*d,4-2*d,-4+3*d,.505,.45)
        x,y=pt(300,476)
        pointer(im,*pt(406-45*d,513-24*d),1.26,k3)
    if idx!=3:
        cv.multiply(im,self.vig,im,scale=1/255)
    if idx not in (3,4,13):
        cv.multiply(im,self.fade,im,scale=1/255)
    if idx not in (3,4):
        self.caption(im,t)
    j=(frame*13)%49;l=(frame*23)%49
    noise=self.noise[j:j+h,l:l+w]
    cv.addWeighted(im,1,noise,1,-128,im)
    return im
