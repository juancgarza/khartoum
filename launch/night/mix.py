"""Assemble the three original Sound recordings. Run in launch/. No sound synthesis."""
import subprocess
from pathlib import Path
import numpy as np

rate=48000
duration=36.8
ns=round(duration*rate)
source=Path('.sound/night')
target=Path('output/ASMR')
target.mkdir(exist_ok=True, parents=True)
def take(name,filters):
    data=subprocess.check_output(['ffmpeg','-v','error','-i',str(source/f'{name}.wav'),'-af',filters,'-ac','2','-ar',str(rate),'-f','f32le','-'])
    return np.frombuffer(data,dtype='<f4').reshape(-1,2)
def todb(level):
    return 20*np.log10(max(level,1e-9))
def level(dB):
    return 10**(dB/20)
def curve(x,points):
    times,values=zip(*points)
    return np.interp(x,times,values).astype('f')
def edge(y,attack,release):
    m,n=round(attack*rate),round(release*rate)
    assert m+n<len(y)
    y[:m]*=np.sin(np.linspace(0,np.pi/2,m)[:,None])**2
    y[-n:]*=np.cos(np.linspace(0,np.pi/2,n)[:,None])**2
    return y
def pan(mono,position):
    # Constant-power stereo pan. Centre is unity gain in each ear.
    return mono[:,None]*np.sqrt(1+np.array([-1.,1.],dtype='f')*np.asarray(position,dtype='f')[...,None])

voice=take('lull','highpass=f=120,highpass=f=105,equalizer=f=7100:t=q:w=1.3:g=-3.1,equalizer=f=430:t=q:w=0.9:g=1.4').mean(axis=1)
rain=take('drizzle','highpass=f=142,lowpass=f=7300')
keys=take('switches','highpass=f=84,equalizer=f=3300:t=q:w=0.85:g=3.0').mean(axis=1)
assert len(rain)==len(voice)==ns
# The field recording has reversed polarity in its right channel. Centre its low end.
bed=rain@np.array([[.85,.15],[-.15,-.85]],dtype='f')
t=np.arange(ns,dtype='f')/rate
bed*=level(curve(t,[(0,22),(1,18),(10,18.6),(12,18),(14.8,20),(16.5,18),(23,18.3),(27.6,19.5),(30.5,17.8),(34.2,18),(35.3,21.5)]))[:,None]
bed*=level(-3.8)
edge(bed,.44,1.5)
# Keep breaths intact, mute two tiny noises in the opening and the pause before the answer.
gain=curve(t,[(0,-96),(.19,-96),(.4,24.5),(1.24,24.5),(1.5,27.7),(3.55,27.7),(3.84,25.4),
             (7.9,25.4),(8.35,26.5),(10.45,26.5),(11.1,27.4),(13.8,27.4),(15,26),(16.95,26),
             (17.49,29.65),(20.75,29.65),(21.02,20.4),(21.49,20.4),(21.76,27.4),(22.9,27.4),
             (23.1,28),(24.22,28),(24.29,29.3),(25,29.3),(25.2,31.9),(25.97,31.9),(26.25,26),
             (27.25,26),(27.64,-96),(30,-96),(30.38,25),(31.85,25),(32.7,26),(34.92,26),(35.6,-96)])
pos=curve(t,[(0,-.15),(1.25,-.15),(2.9,-.04),(4,.055),(7.9,.12),(9,0),(13.6,-.08),(16.8,0),
             (20.7,.06),(22.6,.03),(24,-.11),(24.3,-.27),(24.95,-.27),(25.32,0),(25.97,0),
             (26.3,.27),(26.98,.27),(30.47,.04),(32.73,-.1),(34.92,-.14)])
# Soften two lip transients between words, without trimming the breaths.
gain+=curve(t,[(12.56,0),(12.605,-5),(12.63,-5),(12.7,0),
               (18.77,0),(18.82,-17),(18.85,-17),(18.9,0)])
words=pan(voice*level(gain),pos)
foley=np.zeros_like(bed)
# Windows include each key's own release. The trigger is the instant of contact.
library={
 'space':(.6, .817,1.10), 'return':(2.8,3.033,3.28), 'red':(8.55,8.703,9),
 'mouse':(10.25,10.385,10.77), 'large':(11.8,11.951,12.28),
 'a':(5.14,5.277,5.408), 'b':(5.412,5.48,5.611), 'c':(5.615,5.683,5.982),
 'd':(7.148,7.28,7.43),'e':(7.435,7.508,7.7),'f':(7.70,7.812,8.074),
 'flurry':(5.109,5.275,6.04),'flurry2':(7.164,7.278,8.11)
}
def place(name,frame,side,peak):
    start,hit,end=library[name]
    start,hit,end=[round(x*rate) for x in (start,hit,end)]
    sample=edge(keys[start:end,None].copy(),.013,.025)[:,0]
    sample*=level(peak-todb(np.max(abs(sample))))
    offset=frame*rate//30-(hit-start)
    foley[offset:offset+len(sample)] += pan(sample,side)
for cue in [
 ('space',93,-.13,-15.5),('return',228,.11,-16.2),
 ('mouse',337,.3,-20.5),('a',406,-.21,-18),('e',414,.07,-19),
 ('d',424,.26,-18.4),('b',431,.24,-18.1),('large',445,.32,-16.6),
 ('red',738,-.54,-13.3),('large',768,0,-14.2),('return',801,.54,-13.6),
 ('flurry',822,-.18,-19.4),('flurry2',845,.23,-19.5),('mouse',898,.42,-15.4),
 ('f',975,-.23,-22)
]: place(*cue)
out=words+bed+foley
for name,samples in [('speech',words),('keys',foley),('rain',bed),('master',out)]:
    print(name,'peak %.2f dB, RMS %.2f dB, L/R correlation %.2f'%(todb(abs(samples).max()),todb(np.sqrt(np.mean(samples**2))),np.corrcoef(samples.T)[0,1]))
assert abs(out).max()<.93
fn=target/'Khartoum-ASMR.wav'
subprocess.run(['ffmpeg','-y','-loglevel','error','-f','f32le','-ar',str(rate),'-ac','2','-i','-','-c:a','pcm_s24le','-metadata','title=Khartoum | After Hours','-metadata','artist=Khartoum',str(fn)],input=out.astype('<f4').tobytes(),check=True)
