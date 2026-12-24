"""Pre-render the physical switches so the edit can be reviewed quickly."""
import time
from art import cache, cv, keys, moves, night_edit

assert night_edit
start=time.monotonic()
samples=[0,31,93,104,163,204,228,694,738,768,801,815]
frames=[i for i,row in enumerate(moves) if int(row[1]) in (0,1,8)]
for batch in [samples, [i for i in frames if i not in samples]]:
    for w,h in [(1920,1080),(1080,1920)]:
        for f in batch:
            out=cache/f'keys-{w}-{f}.jpg'
            if out.exists():continue
            im=keys(f,w,h)
            temp=out.with_suffix('.tmp.jpg')
            assert cv.imwrite(str(temp),im,[cv.IMWRITE_JPEG_QUALITY,97,cv.IMWRITE_JPEG_SAMPLING_FACTOR,cv.IMWRITE_JPEG_SAMPLING_FACTOR_444])
            temp.replace(out)
            if f%30==0:print(w,f,round(time.monotonic()-start,2),flush=True)
print('Ready:',len(frames)*2)
