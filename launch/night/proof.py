from after_hours import *
for v in (False,True):
    movie=AfterHours(v)
    frames=[31,138,204,275,376,431,495,560,652,768,862,898,942,1004,1074]
    thumbs=[]
    for f in frames:
        im=movie.frame(f)
        if f in [31,275,560,768,862,1074]:
            cv.imwrite(str(cache/f'proof-{movie.w}-{f}.jpg'),cv.resize(im,(486,864) if v else (864,486),interpolation=cv.INTER_AREA),[cv.IMWRITE_JPEG_QUALITY,94])
        thumbs.append(cv.resize(im,(219,390) if v else (398,224),interpolation=cv.INTER_AREA))
    k=5 if v else 3
    cv.imwrite(str(cache/f'proof-{movie.w}.jpg'),np.vstack([np.hstack(thumbs[i:i+k]) for i in range(0,len(frames),k)]),[cv.IMWRITE_JPEG_QUALITY,94])
