from art import *
import time
os.environ["OMP_NUM_THREADS"]="2"
start=time.time()
for vert in [False,True]:
    w,h=(1080,1920) if vert else (1920,1080)
    for f in [*range(89),*range(420,464)]:
        out=cache/f'keys-{w}-{f}.jpg'
        if out.exists():continue
        # Store the high-resolution keycap passes separately so a new edit can reuse them.
        im=keys(f,w,h)
        cv.imwrite(str(out),im,[cv.IMWRITE_JPEG_QUALITY,97,cv.IMWRITE_JPEG_SAMPLING_FACTOR,cv.IMWRITE_JPEG_SAMPLING_FACTOR_444])
        if f%20==0:print(w,f,round(time.time()-start,2),flush=True)
