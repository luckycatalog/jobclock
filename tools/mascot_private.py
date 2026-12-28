"""Makes sheet/assets/mascot-private.png: the mascot with yellow construction stripes inside the star,
first used on the private job file so it reads as "private records" at a glance.

usage: python3 tools/mascot_private.py sheet/assets/mascot.png sheet/assets/mascot-private.png 72 15
  (stripe period in px, gap-closing radius in px). The job file now uses the cleaned-up
  sheet/assets/mascot-striped.png instead.
"""
from PIL import Image, ImageDraw
import numpy as np, sys
from collections import deque
im=Image.open(sys.argv[1]).convert('RGBA'); a=np.array(im)
dark=(a[:,:,3]>100)&(a[:,:,:3].mean(axis=2)<128)
from PIL import ImageFilter as F
R=int(sys.argv[4]) if len(sys.argv)>4 else 15
bar=np.array(Image.fromarray((dark*255).astype('uint8')).filter(F.MaxFilter(R)))>0
H,W=dark.shape
# flood fill interior from a known inside point
seen=np.zeros_like(dark); q=deque([(500,300)]); seen[500,300]=1
while q:
    y,x=q.popleft()
    for dy,dx in((1,0),(-1,0),(0,1),(0,-1)):
        ny,nx=y+dy,x+dx
        if 0<=ny<H and 0<=nx<W and not seen[ny,nx] and not bar[ny,nx]:
            seen[ny,nx]=1;q.append((ny,nx))
print('inside px',seen.sum(), 'touches edge', seen[0].any() or seen[-1].any() or seen[:,0].any() or seen[:,-1].any())
# grow interior by 2px under the outline so stripes meet the ink
from PIL import ImageFilter
mask=Image.fromarray((seen*255).astype('uint8')).filter(ImageFilter.MaxFilter(R+4))
m=np.array(mask)>0
yy,xx=np.mgrid[0:H,0:W]
period=int(sys.argv[3]) if len(sys.argv)>3 else 64
band=((xx+yy)%period)<period*0.5
out=a.copy()
Y=np.array([255,196,0,255])
sel=m&band&~dark
out[sel]=Y
# keep white elsewhere inside
sel2=m&~band&~dark
out[sel2]=[255,255,255,255]
Image.fromarray(out).save(sys.argv[2])
