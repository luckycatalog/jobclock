import numpy as np, sys
from PIL import Image, ImageFilter
from collections import deque
src=Image.open('/mnt/user-data/uploads/39780043-image.jpg').convert('L')
a=np.array(src); ink=a<140
ys,xs=np.where(ink); m=14
y0,y1,x0,x1=ys.min()-m,ys.max()+m,xs.min()-m,xs.max()+m
ink=ink[y0:y1,x0:x1]; H,W=ink.shape
def mf(mask,r,fn):
    return np.array(Image.fromarray((mask*255).astype('uint8')).filter(fn(2*r+1)))>0
closed=mf(ink,5,ImageFilter.MaxFilter)
out=np.zeros_like(closed); q=deque()
for x in range(W):
    for y in (0,H-1):
        if not closed[y,x] and not out[y,x]: out[y,x]=True; q.append((y,x))
for y in range(H):
    for x in (0,W-1):
        if not closed[y,x] and not out[y,x]: out[y,x]=True; q.append((y,x))
while q:
    y,x=q.popleft()
    for dy,dx in ((1,0),(-1,0),(0,1),(0,-1)):
        ny,nx=y+dy,x+dx
        if 0<=ny<H and 0<=nx<W and not out[ny,nx] and not closed[ny,nx]: out[ny,nx]=True; q.append((ny,nx))
sil=~mf(out,5,ImageFilter.MaxFilter)
sil|=ink & ~out  # keep the drawn lines themselves
np.save('sil.npy',sil); np.save('ink.npy',ink)
TW=int(sys.argv[1]); thr=float(sys.argv[2])
TH=round(H*TW/W)
def down(mask):
    return np.array(Image.fromarray((mask*255).astype('uint8')).resize((TW,TH),Image.BOX))/255.0
s=down(sil)>0.5; k=down(ink)>thr
# outline: anything on the silhouette's outer boundary becomes ink so the edge is a clean 1px line
p=np.pad(s,1); edge=s&~(p[:-2,1:-1]&p[2:,1:-1]&p[1:-1,:-2]&p[1:-1,2:])
img=np.zeros((TH,TW,4),np.uint8); img[s]=(250,248,242,255); img[(k|edge)&s]=(22,22,24,255); img[k&~s]=(22,22,24,255)
Image.fromarray(img).save(f't_{TW}.png')
S=max(1,700//TW); big=Image.fromarray(img).resize((TW*S,TH*S),Image.NEAREST)
orig=Image.open('/mnt/user-data/uploads/39780043-image.jpg').convert('RGBA').crop((x0,y0,x1,y1)).resize((TW*S,TH*S))
c=Image.new('RGBA',(TW*S*2+10,TH*S),(40,90,56,255)); c.alpha_composite(orig,(0,0)); c.alpha_composite(big,(TW*S+10,0)); c.save(f'cmp_{TW}.png'); print(TW,TH)
