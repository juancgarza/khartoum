"""New clock and a softer finish for the original Khartoum demo."""
from titles import *
assert night_edit
# Pairs are (new edit frame, original UI cue). Camera moves use the new Blood clock.
events={
    5: [(327,232),(337,240),(343,243),(360,246),(405,246),(406,247),(414,251),(424,255),(431,259),(445,265),(456,278)],
    6: [(456,278),(485,327),(624,371)],
    9: [(816,464),(822,471),(828,475),(834,480),(845,485),(856,490),(878,526)],
    10:[(878,526),(881,529),(895,547),(898,551),(902,555),(910,566)],
}
def ui_frame(frame,shot):
    if shot not in events:return frame
    a,b=zip(*events[shot])
    return float(np.interp(frame,a,b))

def colour_curve():
    # A little blue in the darks and a gentler white point, preserving the red UI marks.
    abscissa=[0,12,30,70,128,206,255]
    rgb=[[3,14,34,76,141,201,233],
         [3,12,30,69,125,194,225],
         [7,18,39,84,144,202,226]]
    return np.round(np.stack([np.interp(np.arange(256),abscissa,c) for c in rgb[::-1]],axis=-1)).astype('uint8')[None,:,:]

class AfterHours(Movie):
    def __init__(self,vert):
        super().__init__(vert)
        self.curve=colour_curve()
        self.previous=None
        self.starts={int(row[1]):int(row[0]) for row in moves[::-1]}
        self.noise=cv.addWeighted(self.noise,.58,self.noise,0,53.76)
    def plate(self,im,frame,idx,press):
        title(im,moves[frame,2],idx==13)
    def caption(self,im,t):
        # This edit captions after the optical dissolves.
        pass
    def expose(self,f):
        shot=int(moves[f,1])
        im=super().frame(f,ui_frame(f,shot))
        if shot not in (4,13):
            im=cv.LUT(im,self.curve)
        return im
    def frame(self,f):
        t=f/30
        idx=int(moves[f,1])
        cut=self.starts[idx]
        im=self.expose(f)
        if not cut:
            opacity=.55+.45*step(t/.65)
            if opacity<1:im=cv.addWeighted(im,opacity,self.std,1-opacity,0)
        else:
            n=13 if idx in [4,5,13] else 7 if idx in [9,10,11] else 10
            if f-cut<n:
                if self.previous is None or self.previous[0]!=cut-1:
                    self.previous=(cut-1,self.expose(cut-1))
                a=step((f-cut+1)/(n+1))
                # Move through a narrow band of defocus instead of crossing two sharp grids.
                old=blur(self.previous[1],a*8)
                im=cv.addWeighted(old,1-a,blur(im,(1-a)*8),a,0)
        if f>=1092:
            w=step((f-1092)/11)
            im=cv.addWeighted(im,1-w,self.std,w,0)
        words(im,t)
        return im
