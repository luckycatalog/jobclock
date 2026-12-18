import numpy as np, math
from PIL import Image
b0=np.array(Image.open('t_112.png'))
base=np.zeros((b0.shape[0]+4,b0.shape[1]+18,4),np.uint8); base[4:,:b0.shape[1]]=b0
H,W=base.shape[:2]
INK=np.array([22,22,24,255],np.uint8); WHITE=np.array([250,248,242,255],np.uint8); SHADE=np.array([214,209,198,255],np.uint8)
WOOD=np.array([176,116,58,255],np.uint8); WOOD_D=np.array([120,76,34,255],np.uint8)
STEEL=np.array([168,178,190,255],np.uint8); STEEL_D=np.array([104,114,126,255],np.uint8); STEEL_L=np.array([232,236,242,255],np.uint8)
def edge(m):
    p=np.pad(m,1); return m&~(p[:-2,1:-1]&p[2:,1:-1]&p[1:-1,:-2]&p[1:-1,2:])
def ring(m):
    p=np.pad(m,1); a=np.zeros_like(m)
    for dy in range(3):
        for dx in range(3): a|=p[dy:dy+H,dx:dx+W]
    return a&~m
def poly(pts):
    ys,xs=np.mgrid[0:H,0:W]; px=xs+.5; py=ys+.5; ins=np.zeros((H,W),bool)
    for i in range(len(pts)):
        x1,y1=pts[i]; x2,y2=pts[(i+1)%len(pts)]
        c=((y1>py)!=(y2>py)); xi=(x2-x1)*(py-y1)/(y2-y1+1e-9)+x1; ins^=c&(px<xi)
    return ins
def disc(cx,cy,r):
    ys,xs=np.mgrid[0:H,0:W]; return (xs+.5-cx)**2+(ys+.5-cy)**2<=r*r
sil0=base[...,3]>0; ink0=(base[...,0]<100)&sil0
# eye = the big filled blob near the top notch
from collections import deque
def comp(mask,seed):
    out=np.zeros_like(mask); q=deque([seed]); out[seed]=True
    while q:
        y,x=q.popleft()
        for dy,dx in((1,0),(-1,0),(0,1),(0,-1)):
            ny,nx=y+dy,x+dx
            if 0<=ny<H and 0<=nx<W and mask[ny,nx] and not out[ny,nx]: out[ny,nx]=True; q.append((ny,nx))
    return out
ys,xs=np.where(ink0[30:50,50:70]); 
# find the thickest ink column in that window as the eye
best=None
for y in range(34,56):
    for x in range(52,70):
        if ink0[y,x] and ink0[y,x-1] and ink0[y,x+1] and ink0[y-1,x] and ink0[y+1,x]: best=(y,x); break
    if best: break
eye=np.zeros_like(ink0)
if best:
    yy,xx=best
    # eye pixels: thick ink within a small box around the seed
    for y in range(yy-8,yy+12):
        for x in range(xx-4,xx+4):
            if 0<=y<H and 0<=x<W and ink0[y,x]: eye[y,x]=True
print('eye seed',best, eye.sum())

def render(sil,ink,extra=None):
    img=np.zeros((H,W,4),np.uint8); img[sil]=WHITE
    e=edge(sil); p=np.pad(e,1); sh=sil&~e&~ink&(p[2:,1:-1]|p[1:-1,2:]); img[sh]=SHADE
    img[(ink|e)&sil]=INK
    return img

def close_dent(s):
    from PIL import ImageFilter
    im=Image.fromarray((s*255).astype('uint8'))
    return np.array(im.filter(ImageFilter.MaxFilter(5)).filter(ImageFilter.MinFilter(5)))>0
def closed_eye(ink):
    # lid down: the top of the eye stays dark (it is part of the star's outline), the rest goes white
    k=ink.copy(); ys_,xs_=np.where(eye); top=ys_.min(); hgt=ys_.max()-top+1
    lid=top+int(hgt*0.42)
    m=eye.copy(); m[:lid]=False; k[m]=False
    return k
def _old_closed_eye(ink):
    k=ink.copy(); k[eye]=False
    ys,xs=np.where(eye); cy=int(ys.mean())+2; x0,x1=xs.min()-1,xs.max()+1
    for x in range(x0,x1+1): k[cy,x]=True
    k[cy-1,x0]=True; k[cy-1,x1]=True
    return k

HAND_X=86
def no_hand():
    s=sil0.copy(); k=ink0.copy()
    s[:, HAND_X:]=False; k[:, HAND_X:]=False
    return s,k

def hammer_masks(gx,gy,ang):
    # ang: degrees, 0 = head straight up from the grip; positive = clockwise
    a=math.radians(ang); ux,uy=math.sin(a),-math.cos(a); nx,ny=math.cos(a),math.sin(a)
    def P(t,s): return (gx+ux*t+nx*s, gy+uy*t+ny*s)
    handle=poly([P(-5,-2.2),P(26,-2.2),P(26,2.2),P(-5,2.2)])
    face=poly([P(24,-4),P(32,-4),P(32,-13),P(24,-13)])       # flat striking face, one side
    neck=poly([P(25.5,-4),P(30.5,-4),P(30.5,5),P(25.5,5)])
    bc=P(28,7.5); ball=disc(bc[0],bc[1],4.0)                   # ball peen, other side
    head=face|neck|ball
    return handle,head

def blink_sil(sil):
    ys_,xs_=np.where(eye); top=ys_.min(); mid=int(ys_.mean())
    sb=sil.copy(); sb[top:mid, xs_.min():xs_.max()+1] &= ~eye[top:mid, xs_.min():xs_.max()+1]
    return (close_dent(sb)|sb)&close_dent(sil)
def with_hammer(ang, body_dy=0, closed=False):
    s,k=no_hand()

    if body_dy: s=np.roll(s,body_dy,0); k=np.roll(k,body_dy,0)
    if closed: k=closed_eye(k)&s
    fist=poly([(84,55+body_dy),(93,54+body_dy),(96,57+body_dy),(96,66+body_dy),(93,69+body_dy),(85,69+body_dy),(83,66+body_dy)])
    s=s|fist
    img=render(s,k)
    handle,head=hammer_masks(90,62+body_dy,ang)
    # hammer sits behind the fist
    hm=(handle|head)&~fist
    img[ring(handle|head)&~(s)&(img[...,3]==0)]=INK
    hh=handle&~fist; img[hh]=WOOD; img[edge(handle)&hh]=WOOD_D
    hd=head&~fist; img[hd]=STEEL; img[edge(head)&hd]=STEEL_D
    inner=head&~edge(head)&~fist
    ys=np.where(inner.any(1))[0]
    if len(ys): r=ys.min(); img[r][inner[r]]=STEEL_L
    img[ring(handle|head)&~s&~(handle|head)]=INK
    # fist detail: finger lines across the grip
    for y in (59,62,65):
        for x in range(86,94): img[y+body_dy,x]=INK
    return img

def spark(img,cx,cy):
    Y=np.array([255,206,64,255],np.uint8); L=np.array([255,246,196,255],np.uint8)
    pts=[(0,0,L),(1,0,L),(-1,0,L),(0,1,L),(0,-1,L)]
    for d in range(2,6):
        for dx,dy in ((d,0),(-d,0),(0,d),(0,-d),(d-1,d-1),(-d+1,d-1),(d-1,-d+1),(-d+1,-d+1)):
            if d<5 or dx==0 or dy==0: pts.append((dx,dy,Y))
    for dx,dy,c in pts:
        x,y=cx+dx,cy+dy
        if 0<=x<W and 0<=y<H and img[y,x,3]==0: img[y,x]=c

out={}
out['idle']=render(sil0,ink0)
ys_,xs_=np.where(eye)
sil_b=sil0.copy(); top=ys_.min(); mid=int(ys_.mean())
sil_b[top:mid, xs_.min():xs_.max()+1] &= ~eye[top:mid, xs_.min():xs_.max()+1]
sil_b=close_dent(sil_b)|sil_b
# keep everything else exactly as traced
sil_b=sil_b&(close_dent(sil0))
out['blink']=render(sil0,closed_eye(ink0))
out['work_up']=with_hammer(-40)
out['work_mid']=with_hammer(35)
d=with_hammer(92,body_dy=1); spark(d,120,80); out['work_down']=d
out['rest']=with_hammer(178,closed=True)
for k,v in out.items(): Image.fromarray(v).save(f'{k}.png')
S=4; keys=list(out)
sheet=Image.new('RGBA',((W*S+12)*3,(H*S+12)*2),(32,86,50,255))
for i,k in enumerate(keys): sheet.alpha_composite(Image.fromarray(out[k]).resize((W*S,H*S),Image.NEAREST),((i%3)*(W*S+12),(i//3)*(H*S+12)))
sheet.save('sheet.png')

# --- finger gun set (no hammer) ---
def shifted_hand(dy, closed=False):
    s=sil0.copy(); k=closed_eye(ink0) if closed else ink0.copy()
    hand_s=np.zeros_like(s); hand_s[:,HAND_X:]=s[:,HAND_X:]
    hand_k=np.zeros_like(k); hand_k[:,HAND_X:]=k[:,HAND_X:]
    s[:,HAND_X:]=False; k[:,HAND_X:]=False
    s|=np.roll(hand_s,dy,0); k|=np.roll(hand_k,dy,0)
    # bridge the wrist so the arm stays joined after the hand moves
    for x in range(HAND_X-3,HAND_X+3):
        col=np.where(s[:,x])[0]
    return render(s,k)
def flash(img,cx,cy):
    Y=np.array([255,206,64,255],np.uint8); L=np.array([255,246,196,255],np.uint8); O=np.array([255,140,40,255],np.uint8)
    art=["....O....","..O.Y.O..","...YLY...","OYYLLLYYO","...YLY...","..O.Y.O..","....O...."]
    for j,r in enumerate(art):
        for i,c in enumerate(r):
            x,y=cx+i,cy+j-3
            if c!='.' and 0<=x<W and 0<=y<H and img[y,x,3]==0: img[y,x]={'Y':Y,'L':L,'O':O}[c]
g={}
g['idle']=render(sil0,ink0)
g['blink']=render(sil0,closed_eye(ink0))
r=shifted_hand(-2); flash(r,111,59); g['pew']=r
g['rest']=render(sil0,closed_eye(ink0))
for k,v in g.items(): Image.fromarray(v).save(f'g_{k}.png')
