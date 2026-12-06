import math, re, glob, os
from PIL import Image, ImageDraw, ImageFilter
OUT = os.path.join(os.path.dirname(__file__), 'assets')
OCEAN=(27,108,168); SEA=(58,155,213); NAVY=(11,37,69); SAND=(217,154,58)
DPI=300; SS=3  # supersample

def canvas(win, hin):
    return Image.new('RGBA', (int(win*DPI*SS), int(hin*DPI*SS)), (0,0,0,0))
def fin(im, name):
    w,h=im.size; im=im.resize((w//SS,h//SS), Image.LANCZOS); im.save(os.path.join(OUT,name)); return name
def P(v): return v*DPI*SS

def radar(target, cx, cy, R, rings=4, col=OCEAN, a_line=60, a_sweep=46, sweep=(25,75), blips=(), ticks=True, lw=1.0):
    draw_im=Image.new('RGBA', target.size, (0,0,0,0))
    d=ImageDraw.Draw(draw_im)
    # sweep wedge with angular gradient (layer)
    layer=Image.new('RGBA', draw_im.size, (0,0,0,0)); ld=ImageDraw.Draw(layer)
    a0,a1=sweep; steps=60
    for i in range(steps):
        t=i/steps; a=int(a_sweep*(t**1.6))
        ld.pieslice([P(cx-R),P(cy-R),P(cx+R),P(cy+R)], a0+(a1-a0)*t, a0+(a1-a0)*(t+1/steps)+0.3, fill=col+(a,))
    draw_im.alpha_composite(layer)
    w=max(1,int(P(lw/72)))
    for k in range(1,rings+1):
        r=R*k/rings
        d.ellipse([P(cx-r),P(cy-r),P(cx+r),P(cy+r)], outline=col+(a_line,), width=w)
    d.line([P(cx-R),P(cy),P(cx+R),P(cy)], fill=col+(a_line,), width=w)
    d.line([P(cx),P(cy-R),P(cx),P(cy+R)], fill=col+(a_line,), width=w)
    for ang in (45,135):
        dx=math.cos(math.radians(ang))*R; dy=math.sin(math.radians(ang))*R
        d.line([P(cx-dx),P(cy-dy),P(cx+dx),P(cy+dy)], fill=col+(a_line//2,), width=w)
    if ticks:
        for deg in range(0,360,5):
            L=0.07 if deg%30==0 else 0.035
            c,s=math.cos(math.radians(deg)),math.sin(math.radians(deg))
            d.line([P(cx+c*R),P(cy+s*R),P(cx+c*(R+L)),P(cy+s*(R+L))], fill=col+(a_line,), width=w)
    # leading edge of sweep
    c,s=math.cos(math.radians(sweep[1])),math.sin(math.radians(sweep[1]))
    d.line([P(cx),P(cy),P(cx+c*R),P(cy+s*R)], fill=col+(min(255,a_line*2),), width=w*2)
    for (bx,by,br,bc,ba) in blips:
        glow=Image.new('RGBA', draw_im.size,(0,0,0,0)); gd=ImageDraw.Draw(glow)
        gd.ellipse([P(bx-br*2.6),P(by-br*2.6),P(bx+br*2.6),P(by+br*2.6)], fill=bc+(ba//4,))
        draw_im.alpha_composite(glow)
        d.ellipse([P(bx-br),P(by-br),P(bx+br),P(by+br)], fill=bc+(ba,))
    r=0.03; d.ellipse([P(cx-r),P(cy-r),P(cx+r),P(cy+r)], fill=col+(min(255,a_line*3),))
    target.alpha_composite(draw_im)

def corner_radar():
    W=H=2.3
    im=canvas(W,H)
    radar(im, 0.25, 0.25, 1.85, rings=4, a_line=70, a_sweep=55, sweep=(20,68),
          blips=[(1.05,0.95,0.035,SAND,230),(0.45,1.45,0.025,OCEAN,200)])
    return fin(im,'radar_corner.png')

def wave_line(win=9.0, hin=0.22):
    im=canvas(win,hin); d=ImageDraw.Draw(im)
    for (amp,ph,a,lw) in [(0.045,0,120,1.1),(0.035,1.7,60,0.8)]:
        pts=[]
        n=900
        for i in range(n+1):
            x=win*i/n; y=hin/2+amp*math.sin(2*math.pi*x/0.55+ph)
            pts.append((P(x),P(y)))
        d.line(pts, fill=SEA+(a,), width=int(P(lw/72)), joint='curve')
    # fade both ends
    w,h=im.size; mask=Image.new('L',(w,1))
    for x in range(w):
        t=x/w; f=min(1,t/0.12,(1-t)/0.12); mask.putpixel((x,0),int(255*max(0,f)))
    mask=mask.resize((w,h)); a=im.getchannel('A'); a=Image.composite(a,Image.new('L',(w,h),0),mask); im.putalpha(a)
    return fin(im,'wave_line.png')

def cover_bg(name, big_sweep=(200,255)):
    W,H=13.333,7.5
    im=Image.new('RGBA',(int(W*DPI*SS/3),int(H*DPI*SS/3)))  # bg at 1/3 res then scale
    # vertical gradient
    top=(255,255,255); bot=(232,242,250)
    w,h=im.size; g=Image.new('RGBA',(1,h))
    for y in range(h):
        t=y/h; g.putpixel((0,y),tuple(int(top[i]+(bot[i]-top[i])*t) for i in range(3))+(255,))
    im=g.resize((int(W*DPI*SS),int(H*DPI*SS)))
    gl=Image.new('RGBA',im.size,(0,0,0,0)); d=ImageDraw.Draw(gl)
    # faint chart grid (lat/long)
    lw=int(P(0.6/72))
    for x in [1.0+1.1*i for i in range(12)]:
        for y0 in range(0,int(H*20)):
            if y0%2==0: d.line([P(x),P(y0/20),P(x),P(y0/20+0.025)], fill=OCEAN+(40,), width=lw)
    for y in [0.8+1.1*i for i in range(7)]:
        for x0 in range(0,int(W*20)):
            if x0%2==0: d.line([P(x0/20),P(y),P(x0/20+0.025),P(y)], fill=OCEAN+(40,), width=lw)
    im.alpha_composite(gl)
    radar(im, 3.3, 3.45, 2.55, rings=5, a_line=62, a_sweep=60, sweep=(-70,-15), lw=1.1,
          blips=[(4.75,2.35,0.06,SAND,235),(2.1,4.6,0.045,OCEAN,210),(4.1,4.9,0.035,SEA,200)])
    # coordinates label
    # waves at bottom
    for (base,amp,wl,ph,col,a) in [(6.75,0.12,3.2,0.0,SEA,40),(6.95,0.10,2.6,1.3,OCEAN,38),(7.15,0.08,2.1,2.4,OCEAN,60)]:
        layer=Image.new('RGBA',im.size,(0,0,0,0)); ld=ImageDraw.Draw(layer)
        pts=[(P(0),P(H))]
        for i in range(601):
            x=W*i/600; pts.append((P(x),P(base+amp*math.sin(2*math.pi*x/wl+ph))))
        pts.append((P(W),P(H))); ld.polygon(pts, fill=col+(a,)); im.alpha_composite(layer)
    return fin(im.convert('RGB').convert('RGBA'), name)

def card_rings():
    # faint white rings for inside the blue card
    im=canvas(3.2,3.2)
    radar(im, 3.2, 3.2, 2.9, rings=4, col=(255,255,255), a_line=55, a_sweep=40, sweep=(185,235), ticks=False)
    return fin(im,'card_rings.png')

def icons(colors):
    src='/tmp/claude-0/s/378194930833/scratchpad/oldx/ppt/media'
    for f in glob.glob(src+'/*.png'):
        k=os.path.basename(f)[6:-4]
        a=Image.open(f).convert('RGBA').getchannel('A')
        for cname,c in colors.items():
            im=Image.new('RGBA',a.size,c+(255,)); im.putalpha(a); im.save(os.path.join(OUT,f'ic_{k}_{cname}.png'))

if __name__=='__main__':
    os.makedirs(OUT,exist_ok=True)
    corner_radar(); wave_line(); cover_bg('cover_bg.png'); card_rings()
    icons({'ocean':OCEAN,'white':(255,255,255),'sea':SEA,'sand':SAND})
    print(sorted(os.listdir(OUT))[:8], len(os.listdir(OUT)))
