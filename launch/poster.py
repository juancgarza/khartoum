from composite import *
# An auxiliary camera on the same ray-traced set, with room for the title.
W,H=1920,1080
# Freeze the moving light before the first switch bottoms out.
moves[0,2:5]=[.31,.62,1]
keyimg=keys(0,1920,1080)
im=np.empty((H,W,3),np.uint8);im[:]=INK
dx=555
im[:,dx:]=keyimg[:,:W-dx]
t=np.clip((np.arange(W)-dx)/749,0,1)
a=t*t*(3-2*t)
im[:]=np.uint8(im*a[None,:,None]+np.array(INK)[None,None,:]*(1-a)[None,:,None])
draw(im,svg("wordmark",813),103,492,IVORY,anchor='lc')
draw(im,textmask("HORSE SHEETS IN BLOOD","bold",54),105,667,RED,anchor='lc')
cv.imwrite('output/Khartoum-cover.png',im)
cv.imwrite('.cache/poster.jpg',cv.resize(im,(820,461),interpolation=cv.INTER_AREA),[cv.IMWRITE_JPEG_QUALITY,90])

# Keep the horse and title in the centre square of the mobile cover.
W,H=1080,1920
offset=248
im=np.empty((H,W,3),np.uint8)
im[:]=INK
im[:H-offset]=keys(0,W,H)[offset:]
t=np.clip((np.arange(H)-767)/515.,0,1)
a=(t*t*(3-2*t))[:,None,None]
im[:]=np.uint8(im*(1-a)+np.array(INK)*a)
draw(im,svg("wordmark",868),W/2,1236,IVORY)
draw(im,textmask("HORSE SHEETS IN BLOOD","bold",56),W/2,1418,RED)
cv.imwrite('output/Khartoum-cover-vertical.png',im)
cv.imwrite('.cache/poster-vertical.jpg',cv.resize(im,(432,768),interpolation=cv.INTER_AREA),[cv.IMWRITE_JPEG_QUALITY,91])
