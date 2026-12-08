import os, copy
from pptx import Presentation
from pptx.util import Inches as I, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.oxml.shapes.picture import CT_Picture
from lxml import etree

A=os.environ.get('ASSETS', os.path.join(os.path.dirname(os.path.abspath(__file__)),'assets'))
def asset(n): return os.path.join(A,n)
def ic(k,c='ocean'): return asset(f'ic_{k}_{c}.png')

NAVY=RGBColor(0x0B,0x25,0x45); OCEAN=RGBColor(0x1B,0x6C,0xA8); SEA=RGBColor(0x3A,0x9B,0xD5)
SKY=RGBColor(0xE4,0xF0,0xFA); MIST=RGBColor(0xF1,0xF6,0xFB); BORDER=RGBColor(0xD5,0xE4,0xF0)
WHITE=RGBColor(0xFF,0xFF,0xFF); GREY=RGBColor(0x4E,0x60,0x73); MUTE=RGBColor(0x8A,0x9C,0xAE)
SAND=RGBColor(0xD9,0x9A,0x3A); BG=RGBColor(0xF9,0xFB,0xFD); PALE=RGBColor(0xCF,0xE3,0xF3)
FONT='Arial'; L,R_=0.6,12.733; CW=R_-L
def hx(c): return str(c)

prs=Presentation(); prs.slide_width=I(13.333); prs.slide_height=I(7.5)
master=prs.slide_master

# ================= THEME (colors + fonts) =================
tpart=master.part.part_related_by(RT.THEME)
th=etree.fromstring(tpart.blob)
cs=th.find('.//'+qn('a:clrScheme')); cs.set('name','Radar Sea')
cmap={'dk1':'0B2545','lt1':'FFFFFF','dk2':'1B3A5C','lt2':'F1F6FB','accent1':'1B6CA8','accent2':'3A9BD5','accent3':'D99A3A',
      'accent4':'7FB8E0','accent5':'2E4A6B','accent6':'8A9CAE','hlink':'1B6CA8','folHlink':'3A9BD5'}
for k,v in cmap.items():
    el=cs.find(qn('a:'+k)); 
    for ch in list(el): el.remove(ch)
    e=etree.SubElement(el,qn('a:srgbClr')); e.set('val',v)
fs=th.find('.//'+qn('a:fontScheme')); fs.set('name','Radar Sea')
for tag in ('a:majorFont','a:minorFont'):
    f=fs.find(qn(tag))
    f.find(qn('a:latin')).set('typeface',FONT); f.find(qn('a:cs')).set('typeface',FONT)
    for s in f.findall(qn('a:font')):
        if s.get('script')=='Arab': s.set('typeface',FONT)
tpart._blob=etree.tostring(th,xml_declaration=True,encoding='UTF-8',standalone=True)

# ================= helpers (shapes on a slide) =================
def _strip(el):
    st=el.find(qn('p:style'))
    if st is not None: el.remove(st)
def _run(p,text,size,color,bold=False):
    r=p.add_run(); r.text=text; f=r.font; f.size=Pt(size); f.bold=bold; f.color.rgb=color; f.name=FONT
    rPr=r._r.get_or_add_rPr(); rPr.set('lang','ar-SA'); c=etree.SubElement(rPr,qn('a:cs')); c.set('typeface',FONT); return r
def tb(s,x,y,w,h,paras,size=14,color=NAVY,bold=False,align='r',anchor='t',ls=1.12,rtl=True):
    box=s.shapes.add_textbox(I(x),I(y),I(w),I(h)); tf=box.text_frame; tf.word_wrap=True
    for sd in ('left','right','top','bottom'): setattr(tf,'margin_'+sd,0)
    tf.vertical_anchor={'t':MSO_ANCHOR.TOP,'m':MSO_ANCHOR.MIDDLE,'b':MSO_ANCHOR.BOTTOM}[anchor]
    tf._txBody.find(qn('a:bodyPr')).set('rtlCol','1' if rtl else '0')
    if isinstance(paras,str): paras=[paras]
    for i,para in enumerate(paras):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph()
        p.alignment={'r':PP_ALIGN.RIGHT,'l':PP_ALIGN.LEFT,'c':PP_ALIGN.CENTER}[align]
        p._p.get_or_add_pPr().set('rtl','1' if rtl else '0'); p.line_spacing=ls
        runs=[(para,{})] if isinstance(para,str) else para
        for t,o in runs: _run(p,t,o.get('size',size),o.get('color',color),o.get('bold',bold))
    return box
def rect(s,x,y,w,h,fill=WHITE,line=BORDER,lw=0.75,radius=0.06):
    shp=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE,I(x),I(y),I(w),I(h))
    if radius: shp.adjustments[0]=radius/min(w,h)
    if fill is None: shp.fill.background()
    else: shp.fill.solid(); shp.fill.fore_color.rgb=fill
    if line is None: shp.line.fill.background()
    else: shp.line.color.rgb=line; shp.line.width=Pt(lw)
    _strip(shp._element); return shp
def oval(s,cx,cy,d,fill=SKY,line=None,lw=1):
    shp=s.shapes.add_shape(MSO_SHAPE.OVAL,I(cx-d/2),I(cy-d/2),I(d),I(d))
    shp.fill.solid(); shp.fill.fore_color.rgb=fill
    if line is None: shp.line.fill.background()
    else: shp.line.color.rgb=line; shp.line.width=Pt(lw)
    _strip(shp._element); return shp
def pic(s,path,x,y,w,h): return s.shapes.add_picture(path,I(x),I(y),I(w),I(h))
def icon(s,k,cx,cy,d=0.72,bg=SKY,fg='ocean',ratio=0.5):
    oval(s,cx,cy,d,fill=bg); g=d*ratio; pic(s,ic(k,fg),cx-g/2,cy-g/2,g,g)
def line(s,x1,y1,x2,y2,color=PALE,w=1.5,dash=None):
    c=s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,I(x1),I(y1),I(x2),I(y2)); _strip(c._element)
    c.line.color.rgb=color; c.line.width=Pt(w)
    if dash: ln=c.line._get_or_add_ln(); pd=etree.SubElement(ln,qn('a:prstDash')); pd.set('val',dash)
    return c
def anchor_pic(s,x,y,size=0.2,color='ocean'): pic(s,ic('1-1',color),x,y,size,size)
def cols(n,gap=0.3,x0=L,x1=R_):
    w=(x1-x0-gap*(n-1))/n; return [(x1-(i+1)*w-i*gap,w) for i in range(n)]

# ================= decorate layouts =================
# scratch slide: build decor there with normal helpers, then move elements into the layout
def decorate(layout, builder):
    scratch=prs.slides.add_slide(prs.slide_layouts[6])
    for ph in list(scratch.placeholders): ph._element.getparent().remove(ph._element)
    builder(scratch)
    src=scratch.shapes._spTree; dst=layout.shapes._spTree
    els=[e for e in src if e.tag in (qn('p:sp'),qn('p:pic'),qn('p:cxnSp'))]
    pos=2
    for e in els:
        if e.tag==qn('p:pic'):
            rid=e.find('.//'+qn('a:blip')).get(qn('r:embed'))
            img=scratch.part.related_part(rid)
            _,nrid=layout.part.get_or_add_image_part(img.blob if False else _img_path[img.partname] )
            e.find('.//'+qn('a:blip')).set(qn('r:embed'),nrid)
        dst.insert(pos,e); pos+=1
    # renumber ids
    for i,e in enumerate(dst.iter(qn('p:cNvPr'))): e.set('id',str(100+i))
    # delete scratch
    sldIdLst=prs.slides._sldIdLst; sid=sldIdLst[-1]; prs.part.drop_rel(sid.rId); sldIdLst.remove(sid)

_img_path={}
_orig_add_picture=type(prs.slides.add_slide(prs.slide_layouts[6]).shapes).add_picture
# (remove the probe slide)
_s=prs.slides._sldIdLst[-1]; prs.part.drop_rel(_s.rId); prs.slides._sldIdLst.remove(_s)
def _add_picture(self,image_file,*a,**k):
    p=_orig_add_picture(self,image_file,*a,**k)
    rid=p._element.find('.//'+qn('a:blip')).get(qn('r:embed'))
    _img_path[self.part.related_part(rid).partname]=image_file
    return p
type(prs.slides.add_slide(prs.slide_layouts[6]).shapes).add_picture=_add_picture
_s=prs.slides._sldIdLst[-1]; prs.part.drop_rel(_s.rId); prs.slides._sldIdLst.remove(_s)

def slide_number_box(s,x,y,w,h,size=10,color=OCEAN):
    box=tb(s,x,y,w,h,'',size=size,color=color,bold=True,align='c',anchor='m',rtl=False)
    p=box.text_frame.paragraphs[0]._p
    for r in p.findall(qn('a:r')): p.remove(r)
    fld=etree.SubElement(p,qn('a:fld')); fld.set('id','{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}'); fld.set('type','slidenum')
    rPr=etree.SubElement(fld,qn('a:rPr')); rPr.set('lang','en-US'); rPr.set('sz',str(size*100)); rPr.set('b','1')
    sf=etree.SubElement(rPr,qn('a:solidFill')); c=etree.SubElement(sf,qn('a:srgbClr')); c.set('val',hx(color))
    la=etree.SubElement(rPr,qn('a:latin')); la.set('typeface',FONT)
    t=etree.SubElement(fld,qn('a:t')); t.text='‹#›'
    # endParaRPr must come last
    end=p.find(qn('a:endParaRPr'))
    if end is not None: p.remove(end); p.append(end)

def content_chrome(s):
    pic(s,asset('radar_corner_ns.png'),0,0,2.3,2.3)
    pic(s,asset('wave_line.png'),1.35,6.96,10.6,0.22)
    anchor_pic(s,12.48,6.97,0.2,'sea')
    oval(s,0.84,7.07,0.36,fill=WHITE,line=PALE,lw=1)
    slide_number_box(s,0.66,6.92,0.36,0.3)
    line(s,R_-0.9,1.2,R_,1.2,color=OCEAN,w=3)
    oval(s,R_-1.05,1.2,0.09,fill=SEA); oval(s,R_-1.22,1.2,0.06,fill=PALE)
def cover_chrome(s):
    pic(s,asset('cover_bg.png'),0,0,13.333,7.5)
    oval(s,R_-0.45,1.25,0.9,fill=OCEAN); pic(s,ic('1-1','white'),R_-0.7,1.0,0.5,0.5)
    line(s,R_-1.3,4.15,R_,4.15,color=SAND,w=3)
def section_chrome(s):
    pic(s,asset('cover_bg.png'),0,0,13.333,7.5)
    line(s,R_-1.3,4.25,R_,4.25,color=SAND,w=3)
    anchor_pic(s,R_-0.5,1.6,0.5,'ocean')
def picture_chrome(s):
    content_chrome(s)

# ================= master text styles =================
def rpr(parent,tag,size,color,bold=False):
    d=etree.SubElement(parent,qn(tag)); d.set('lang','ar-SA'); d.set('sz',str(int(size*100))); d.set('b','1' if bold else '0')
    sf=etree.SubElement(d,qn('a:solidFill')); c=etree.SubElement(sf,qn('a:srgbClr')); c.set('val',hx(color))
    for t in ('a:latin','a:ea','a:cs'):
        e=etree.SubElement(d,qn(t)); e.set('typeface',FONT if t!='a:ea' else '+mn-ea')
    return d
def lvl(parent,n,size,color,bold=False,bullet=None,marL=0,indent=0,spcBef=0,ls=110,anchor_rid=None):
    p=etree.SubElement(parent,qn(f'a:lvl{n}pPr')); p.set('algn','r'); p.set('rtl','1'); p.set('marL',str(int(I(marL)))); p.set('indent',str(int(I(indent))))
    p.set('defTabSz','914400'); p.set('eaLnBrk','1'); p.set('latinLnBrk','0'); p.set('hangingPunct','1')
    e=etree.SubElement(p,qn('a:lnSpc')); etree.SubElement(e,qn('a:spcPct')).set('val',str(ls*1000))
    e=etree.SubElement(p,qn('a:spcBef')); etree.SubElement(e,qn('a:spcPts')).set('val',str(int(spcBef*100)))
    if bullet=='anchor':
        etree.SubElement(p,qn('a:buSzPct')).set('val','90000')
        bb=etree.SubElement(p,qn('a:buBlip')); b=etree.SubElement(bb,qn('a:blip')); b.set(qn('r:embed'),anchor_rid)
    elif bullet:
        bc=etree.SubElement(p,qn('a:buClr')); etree.SubElement(bc,qn('a:srgbClr')).set('val',hx(SEA))
        etree.SubElement(p,qn('a:buSzPct')).set('val','100000')
        etree.SubElement(p,qn('a:buFont')).set('typeface','Arial')
        etree.SubElement(p,qn('a:buChar')).set('char',bullet)
    else:
        etree.SubElement(p,qn('a:buNone'))
    rpr(p,'a:defRPr',size,color,bold)

_,anchor_rid=master.part.get_or_add_image_part(ic('1-1','ocean'))
txS=master._element.find(qn('p:txStyles'))
ts=txS.find(qn('p:titleStyle')); [ts.remove(c) for c in list(ts)]
lvl(ts,1,28,NAVY,True,ls=100)
bs=txS.find(qn('p:bodyStyle')); [bs.remove(c) for c in list(bs)]
lvl(bs,1,20,NAVY,False,'anchor',marL=0.42,indent=-0.42,spcBef=12,ls=115,anchor_rid=anchor_rid)
lvl(bs,2,16,GREY,False,'•',marL=0.85,indent=-0.3,spcBef=6,ls=115)
for n in range(3,10): lvl(bs,n,14,GREY,False,'–',marL=0.85+0.35*(n-2),indent=-0.3,spcBef=4,ls=115)
os_=txS.find(qn('p:otherStyle'))
# master background
mbg=master.background.fill; mbg.solid(); mbg.fore_color.rgb=BG

# ================= layouts =================
def remove_layout(layout):
    lst=master._element.find(qn('p:sldLayoutIdLst'))
    for e in list(lst):
        if master.part.related_part(e.get(qn('r:id'))) is layout.part:
            master.part.drop_rel(e.get(qn('r:id'))); lst.remove(e)
lays=list(prs.slide_layouts)
for i in (4,7,9,10): remove_layout(lays[i])
LT,LC,LS,L2,LO,LB,LP=lays[0],lays[1],lays[2],lays[3],lays[5],lays[6],lays[8]

def strip_util_ph(o):
    for ph in list(o.placeholders):
        if ph.placeholder_format.type in (13,15,16): ph._element.getparent().remove(ph._element)
strip_util_ph(master)
for l in (LT,LC,LS,L2,LO,LB,LP): strip_util_ph(l)

def set_ph(ph,x,y,w,h,anchor=None,lst=None,prompt=None):
    ph.left,ph.top,ph.width,ph.height=I(x),I(y),I(w),I(h)
    txb=ph._element.find(qn('p:txBody'))
    if txb is not None:
        bp=txb.find(qn('a:bodyPr'))
        for k in list(bp.attrib): del bp.attrib[k]
        for ch in list(bp): bp.remove(ch)
        bp.set('rtlCol','1'); bp.set('lIns','0'); bp.set('rIns','0'); bp.set('tIns','45720'); bp.set('bIns','45720')
        if anchor: bp.set('anchor',anchor)
        etree.SubElement(bp,qn('a:normAutofit'))
        ls=txb.find(qn('a:lstStyle')); [ls.remove(c) for c in list(ls)]
        if lst: lst(ls)
        if prompt is not None:
            ph._element.find('.//'+qn('p:ph')).set('hasCustomPrompt','1')
            paras=txb.findall(qn('a:p'))
            for p in paras[1:]: txb.remove(p)
            p=paras[0]; [p.remove(c) for c in list(p) if c.tag!=qn('a:pPr')]
            r=etree.SubElement(p,qn('a:r')); etree.SubElement(r,qn('a:rPr')).set('lang','ar-SA'); etree.SubElement(r,qn('a:t')).text=prompt
def ph_by_idx(l,idx): return [p for p in l.placeholders if p.placeholder_format.idx==idx][0]
def rename(l,name): l._element.find(qn('p:cSld')).set('name',name)

# master placeholders
set_ph(ph_by_idx(master,0),2.5,0.38,R_-2.5,0.72,anchor='b')
set_ph(ph_by_idx(master,1),L,1.6,CW,5.1,anchor='t')

# Title slide
rename(LT,'غلاف'); decorate(LT,cover_chrome)
set_ph(ph_by_idx(LT,0),5.9,1.85,R_-5.9,1.45,anchor='b',lst=lambda s: lvl(s,1,60,NAVY,True,ls=95),prompt='عنوان البحث')
set_ph(ph_by_idx(LT,1),5.9,3.3,R_-5.9,0.8,anchor='t',lst=lambda s: lvl(s,1,22,OCEAN,ls=110),prompt='عنوان فرعي أو وصف مختصر للبحث')
# Title & content
rename(LC,'عنوان ومحتوى'); decorate(LC,content_chrome)
set_ph(ph_by_idx(LC,0),2.5,0.38,R_-2.5,0.72,anchor='b',prompt='عنوان الشريحة')
set_ph(ph_by_idx(LC,1),L+0.4,1.65,CW-0.4,4.6,anchor='t',prompt='اكتب النقطة هنا')
# Section
rename(LS,'فاصل قسم'); decorate(LS,section_chrome)
set_ph(ph_by_idx(LS,0),5.9,2.4,R_-5.9,1.7,anchor='b',lst=lambda s: lvl(s,1,46,NAVY,True,ls=95),prompt='عنوان القسم')
set_ph(ph_by_idx(LS,1),5.9,4.45,R_-5.9,1.0,anchor='t',lst=lambda s: lvl(s,1,18,GREY,ls=115),prompt='وصف قصير لمحتوى هذا القسم')
# Two content
rename(L2,'عمودان'); decorate(L2,content_chrome)
set_ph(ph_by_idx(L2,0),2.5,0.38,R_-2.5,0.72,anchor='b',prompt='عنوان الشريحة')
set_ph(ph_by_idx(L2,1),6.9,1.65,R_-6.9,4.6,anchor='t',prompt='النقطة الأولى')
set_ph(ph_by_idx(L2,2),L,1.65,R_-6.9-0.4,4.6,anchor='t',prompt='النقطة الأولى')
# Title only
rename(LO,'عنوان فقط'); decorate(LO,content_chrome)
set_ph(ph_by_idx(LO,0),2.5,0.38,R_-2.5,0.72,anchor='b',prompt='عنوان الشريحة')
# Blank
rename(LB,'فارغة'); decorate(LB,lambda s:(pic(s,asset('radar_corner_ns.png'),0,0,2.3,2.3),pic(s,asset('wave_line.png'),1.35,6.96,10.6,0.22),anchor_pic(s,12.48,6.97,0.2,'sea')))
# Picture with caption
rename(LP,'صورة مع نص'); decorate(LP,content_chrome)
set_ph(ph_by_idx(LP,0),2.5,0.38,R_-2.5,0.72,anchor='b',prompt='عنوان الشريحة')
set_ph(ph_by_idx(LP,1),L,1.65,6.2,4.55,prompt=None)
pp=ph_by_idx(LP,1)._element
pp.spPr.append(etree.fromstring('<a:prstGeom xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 4000"/></a:avLst></a:prstGeom>')) if pp.spPr.find(qn('a:prstGeom')) is None else None
sp=pp.spPr; f=etree.SubElement(sp,qn('a:solidFill')); etree.SubElement(f,qn('a:srgbClr')).set('val',hx(SKY))
set_ph(ph_by_idx(LP,2),7.2,1.65,R_-7.2,4.55,anchor='t',lst=lambda s:(lvl(s,1,16,GREY,ls=125)),prompt='اكتب شرحاً للصورة هنا')

# ================= example slides =================
ANIMS={}   # slide -> list of (shape, kind, delay_ms)
def anim(s,shape,kind='rise',delay=0): ANIMS.setdefault(id(s),[]).append((shape,kind,delay))
def mark(s): return len(s.shapes._spTree.xpath('./p:sp|./p:pic|./p:cxnSp|./p:graphicFrame|./p:grpSp'))
def group(s,start,name=None):
    shapes=list(s.shapes)[start:]
    g=s.shapes.add_group_shape(shapes)
    if name: g.name=name
    return g
def S(layout): return prs.slides.add_slide(layout)
def fill(ph,lines):
    tf=ph.text_frame; tf.text=''
    for i,(t,lv) in enumerate(lines):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph(); p.text=t; p.level=lv
def ph(s,idx): return [p for p in s.placeholders if p.placeholder_format.idx==idx][0]
SLIDES=[]

# 1 cover
s=S(LT); SLIDES.append(s); s.shapes.title.text='عنوان البحث'; ph(s,1).text='عنوان فرعي أو وصف مختصر للبحث'
anim(s,s.shapes.title,'right',200); anim(s,ph(s,1),'right',450)
m=mark(s)
tb(s,5.9,4.32,R_-5.9,0.45,'اسم المادة أو الجهة',size=14,color=GREY)
tb(s,5.9,4.9,R_-5.9,0.35,'اسم الباحث',size=13,color=NAVY,bold=True)
tb(s,5.9,5.25,R_-5.9,0.35,'التاريخ',size=12,color=GREY)
anim(s,group(s,m),'rise',700)
# 2 agenda
s=S(LO); SLIDES.append(s); s.shapes.title.text='المحتويات'
for i,t in enumerate(['المقدمة','مشكلة البحث','أهداف البحث','المنهجية','النتائج','التوصيات']):
    x,w=cols(2)[i%2]; y=1.7+(i//2)*1.5; m=mark(s)
    rect(s,x,y,w,1.25)
    tb(s,x+w-1.25,y,1.0,1.25,f'0{i+1}',size=34,color=SEA,bold=True,anchor='m',rtl=False)
    line(s,x+w-1.45,y+0.33,x+w-1.45,y+0.92,color=BORDER,w=1)
    tb(s,x+0.35,y,w-1.95,1.25,t,size=20,color=NAVY,bold=True,anchor='m')
    anim(s,group(s,m),'right',150+i*130)
# 3 section
s=S(LS); SLIDES.append(s); s.shapes.title.text='المقدمة'; ph(s,1).text='وصف قصير لمحتوى هذا القسم'
lab=tb(s,5.9,1.55,R_-5.9-0.75,0.6,'القسم 01',size=16,color=SEA,bold=True,anchor='m')
anim(s,lab,'right',150); anim(s,ph(s,1),'rise',500)
# 4 bullets
s=S(LC); SLIDES.append(s); s.shapes.title.text='عنوان الشريحة'
fill(ph(s,1),[('النقطة الأولى: اكتب فكرة رئيسية هنا',0),('تفصيل أو مثال يوضح النقطة',1),('النقطة الثانية: اكتب فكرة رئيسية هنا',0),('النقطة الثالثة: اكتب فكرة رئيسية هنا',0),('تفصيل أو مثال يوضح النقطة',1),('النقطة الرابعة: اكتب فكرة رئيسية هنا',0)])
anim(s,ph(s,1),'right',200)
# 5 two columns
s=S(L2); SLIDES.append(s); s.shapes.title.text='مقارنة بين جانبين'
fill(ph(s,1),[('العنوان الأول',0),('نقطة فرعية',1),('نقطة فرعية',1),('نقطة فرعية',1)])
fill(ph(s,2),[('العنوان الثاني',0),('نقطة فرعية',1),('نقطة فرعية',1),('نقطة فرعية',1)])
anim(s,ph(s,1),'right',200); anim(s,ph(s,2),'right',450)
# 6 three cards
s=S(LO); SLIDES.append(s); s.shapes.title.text='ثلاث أفكار رئيسية'
anim(s,tb(s,2.3,1.38,R_-2.3,0.6,'جملة تمهيدية قصيرة تشرح ما تعرضه هذه الشريحة.',size=14,color=GREY),'rise',100)
for i,((k,t),(x,w)) in enumerate(zip([('9-2','عنوان البطاقة'),('3-1','عنوان البطاقة'),('9-3','عنوان البطاقة')],cols(3))):
    m=mark(s)
    rect(s,x,2.15,w,4.05); icon(s,k,x+w-0.7,2.8,0.8)
    tb(s,x+0.3,3.4,w-0.6,0.5,t,size=19,color=NAVY,bold=True)
    line(s,x+w-0.3-0.5,4.0,x+w-0.3,4.0,color=SAND,w=2)
    tb(s,x+0.3,4.2,w-0.6,1.8,'اكتب وصفاً مختصراً هنا في سطرين أو ثلاثة أسطر يوضح الفكرة.',size=14,color=GREY,ls=1.25)
    anim(s,group(s,m),'right',300+i*200)
# 7 stats
s=S(LO); SLIDES.append(s); s.shapes.title.text='أرقام مهمة'
anim(s,tb(s,2.3,1.38,R_-2.3,0.6,'جملة تمهيدية قصيرة عن الأرقام المعروضة.',size=14,color=GREY),'rise',100)
for i,(x,w) in enumerate(cols(4)):
    dark=i==0; m=mark(s)
    rect(s,x,2.2,w,3.4,fill=OCEAN if dark else WHITE,line=None if dark else BORDER)
    tb(s,x+0.3,2.5,w-0.6,1.0,'00%',size=40,color=WHITE if dark else OCEAN,bold=True,anchor='m',rtl=False,align='r')
    line(s,x+w-0.3-0.6,3.7,x+w-0.3,3.7,color=SAND,w=2)
    tb(s,x+0.3,3.9,w-0.6,1.5,'وصف الرقم ومصدره في سطرين',size=14,color=RGBColor(0xDC,0xEB,0xF7) if dark else GREY,ls=1.2)
    anim(s,group(s,m),'rise',300+i*170)
anim(s,tb(s,L,5.75,6,0.3,'المصدر: اكتب المصدر هنا',size=10,color=MUTE,align='l'),'fade',1100)
# 8 chart
s=S(LO); SLIDES.append(s); s.shapes.title.text='رسم بياني'
cd=CategoryChartData(); cd.categories=['2022','2023','2024','2025','2026']; cd.add_series('القيمة',(1.2,1.6,2.4,3.1,4.0))
gf=s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,I(L),I(1.65),I(7.6),I(4.6),cd); ch=gf.chart
ch.has_legend=False; ch.has_title=False; ch.font.name=FONT; ch.font.size=Pt(12); ch.font.color.rgb=GREY
pl=ch.plots[0]; pl.gap_width=70; pl.vary_by_categories=False
ser=pl.series[0]; ser.format.fill.solid(); ser.format.fill.fore_color.rgb=OCEAN
pl.has_data_labels=True; pl.data_labels.font.size=Pt(12); pl.data_labels.font.color.rgb=NAVY; pl.data_labels.font.bold=True
va=ch.value_axis; va.major_gridlines.format.line.color.rgb=BORDER; va.format.line.fill.background(); va.tick_labels.font.color.rgb=MUTE
ch.category_axis.format.line.color.rgb=PALE
anim(s,gf,'rise',200)
m=mark(s)
rect(s,8.6,1.65,R_-8.6,4.6,fill=SKY,line=None)
tb(s,8.9,1.95,R_-8.9-0.3,0.5,'قراءة الرسم',size=18,color=OCEAN,bold=True)
tb(s,8.9,2.55,R_-8.9-0.3,3.5,'اكتب هنا أهم ما يظهره الرسم البياني، مثل الارتفاع أو الانخفاض وسببه.\n\nلتعديل الأرقام: اضغط على الرسم بالزر الأيمن ثم «تحرير البيانات».',size=14,color=NAVY,ls=1.3)
anim(s,group(s,m),'right',550)
# 9 timeline
s=S(LO); SLIDES.append(s); s.shapes.title.text='المراحل أو الخط الزمني'
cc=cols(5,gap=0.2); ry=2.05
m=mark(s)
line(s,L+0.45,ry,R_-0.45,ry,color=SEA,w=1.75,dash='dash'); anchor_pic(s,R_-0.3,ry-0.15,0.3); pic(s,ic('9-2'),L,ry-0.17,0.34,0.34)
anim(s,group(s,m),'fade',100)
for i,(x,w) in enumerate(cc):
    m=mark(s)
    oval(s,x+w/2,ry,0.42,fill=SAND if i==0 else OCEAN,line=WHITE,lw=2)
    tb(s,x+w/2-0.21,ry-0.21,0.42,0.42,str(i+1),size=13,color=WHITE,bold=True,align='c',anchor='m',rtl=False)
    rect(s,x,2.5,w,3.7,fill=SKY if i==0 else WHITE,line=OCEAN if i==0 else BORDER,lw=1.25 if i==0 else 0.75)
    tb(s,x+0.2,2.7,w-0.4,0.35,'التاريخ',size=12,color=SAND if i==0 else SEA,bold=True)
    tb(s,x+0.2,3.1,w-0.4,0.8,'عنوان المرحلة',size=16,color=NAVY,bold=True)
    tb(s,x+0.2,3.8,w-0.4,2.2,'وصف مختصر لما يحدث في هذه المرحلة',size=12.5,color=GREY,ls=1.2)
    anim(s,group(s,m),'right',300+i*160)
# 10 table
s=S(LO); SLIDES.append(s); s.shapes.title.text='جدول'
rows=[('العنوان','العمود الثاني','العمود الثالث','العمود الرابع')]+[('البند','نص','نص','نص')]*5
nr,nc=len(rows),4; widths=[3.1,3.0,3.0,3.033]
gs=s.shapes.add_table(nr,nc,I(L),I(1.7),I(sum(widths)),I(0.5+0.65*(nr-1))); t=gs.table
tblPr=t._tbl.tblPr; tblPr.set('bandRow','0'); tblPr.find(qn('a:tableStyleId')).text='{2D5ABB26-0587-4C30-8999-92F81FD0307C}'
for j,w in enumerate(reversed(widths)): t.columns[j].width=I(w)
t.rows[0].height=I(0.5)
for i,row in enumerate(rows):
    if i: t.rows[i].height=I(0.65)
    for jr,val in enumerate(row):
        c=t.cell(i,nc-1-jr); c.vertical_anchor=MSO_ANCHOR.MIDDLE; c.margin_left=c.margin_right=I(0.15)
        p=c.text_frame.paragraphs[0]; p.alignment=PP_ALIGN.RIGHT; p._p.get_or_add_pPr().set('rtl','1')
        _run(p,val,14 if i==0 else 13,WHITE if i==0 else (OCEAN if jr==0 else NAVY),i==0 or jr==0)
        tcPr=c._tc.get_or_add_tcPr(); [tcPr.remove(x) for x in list(tcPr)]
        for tag in ('a:lnL','a:lnR','a:lnT','a:lnB'):
            ln=etree.SubElement(tcPr,qn(tag))
            if tag=='a:lnB' and i<nr-1:
                ln.set('w','9525'); f=etree.SubElement(ln,qn('a:solidFill')); etree.SubElement(f,qn('a:srgbClr')).set('val','D5E4F0')
            else: ln.set('w','0'); etree.SubElement(ln,qn('a:noFill'))
        f=etree.SubElement(tcPr,qn('a:solidFill')); etree.SubElement(f,qn('a:srgbClr')).set('val','1B6CA8' if i==0 else ('FFFFFF' if i%2 else 'F4F8FC'))
anim(s,gs,'rise',200)
# 11 picture
s=S(LP); SLIDES.append(s); s.shapes.title.text='صورة مع شرح'
ph(s,2).text='اكتب شرحاً للصورة هنا. لإضافة صورة اضغط على الأيقونة داخل المربع.'
anim(s,ph(s,2),'right',250)
# 12 key message
s=S(LO); SLIDES.append(s); s.shapes.title.text='الفكرة الرئيسية'
m=mark(s)
rect(s,L,1.7,CW,4.5,fill=OCEAN,line=None,radius=0.1)
pic(s,asset('card_rings_l.png'),L,1.7+4.5-3.2,3.2,3.2)
oval(s,R_-0.8,2.45,0.8,fill=RGBColor(0x3D,0x86,0xC0)); pic(s,ic('1-1','white'),R_-1.01,2.24,0.42,0.42)
tb(s,L+1.0,2.2,CW-2.4,0.5,'النتيجة الأهم',size=15,color=RGBColor(0xF3,0xC9,0x7E),bold=True,anchor='m')
anim(s,group(s,m),'zoom',150)
anim(s,tb(s,L+1.0,2.95,CW-1.6,1.9,'اكتب هنا الجملة الأهم في بحثك، الفكرة التي تريد أن يتذكرها الحضور.',size=28,color=WHITE,bold=True,ls=1.25),'right',600)
anim(s,tb(s,L+1.0,5.0,CW-1.6,0.9,'سطر داعم يشرح الفكرة أو يذكر مصدرها.',size=15,color=RGBColor(0xDC,0xEB,0xF7)),'rise',950)
# 13 references
s=S(LC); SLIDES.append(s); s.shapes.title.text='المراجع'
fill(ph(s,1),[('اسم المؤلف، عنوان المرجع، الناشر، السنة',0)]*6)
for p in ph(s,1).text_frame.paragraphs:
    for r in p.runs: r.font.size=Pt(15)
anim(s,ph(s,1),'rise',200)
# 14 closing
s=S(LT); SLIDES.append(s); s.shapes.title.text='شكراً لكم'; ph(s,1).text='أسئلة واستفسارات'
anim(s,s.shapes.title,'zoom',600); anim(s,ph(s,1),'rise',900)

# ================= motion: Morph ship + sweep =================
SHIP_R=2.6/8.0
def ship(s,name,x,w,bottom):
    h=w*SHIP_R; p=s.shapes.add_picture(asset('ship.png'),I(x),I(bottom-h),I(w),I(h)); p.name=name; return p
def to_back(s,shape,pos=2):
    sp=s.shapes._spTree; sp.remove(shape._element); sp.insert(pos,shape._element)
def morph(s):
    xml=('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
         '<mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">'
         '<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
         'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" spd="slow" p14:dur="1400">'
         '<p159:morph option="byObject"/></p:transition></mc:Choice>'
         '<mc:Fallback><p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="slow"><p:fade/></p:transition></mc:Fallback>'
         '</mc:AlternateContent>')
    s._element.find(qn('p:clrMapOvr')).addnext(etree.fromstring(xml))

n=len(SLIDES); POS=[8.9,7.0,5.1,3.2,1.3]; SW=3.0; SB=7.28
sweeps=[30,60,80,40,15,65,30,75,20,55,70,35,25,50]
names=['!!shipA','!!shipB']
def ship_for(j): return names[(j//5)%2]
for i,s in enumerate(SLIDES,1):
    if s.shapes.title is not None: s.shapes.title.name='!!title'
    big=i in (1,n)
    if big or i==3:
        sw=s.shapes.add_picture(asset('sweep_big.png'),I(3.3-2.55),I(3.45-2.55),I(5.1),I(5.1))
        sw.name='!!bigsweep'; sw.rotation={1:-40,3:-5,n:25}[i]
    else:
        sw=s.shapes.add_picture(asset('sweep.png'),I(0.25-1.85),I(0.25-1.85),I(3.7),I(3.7))
        sw.name='!!sweep'; sw.rotation=sweeps[i-1]
    to_back(s,sw)
    if i==1:
        ship(s,names[0],R_-4.8,4.8,7.3)
    elif i==n:
        ship(s,ship_for(n-3),0.4,4.8,7.3)
    else:
        j=i-2; c=j%5; nm=ship_for(j)
        if i==3: ship(s,nm,POS[c]-0.7,4.4,7.3)
        else:    ship(s,nm,POS[c],SW,SB)
        if c==0 and j>0: ship(s,ship_for(j-1),-3.6,SW,SB)          # previous ship sails out on the left
        if c==4 and i+1<n: ship(s,ship_for(j+1),13.7,SW,SB)        # next ship waits off the right edge
    if big or i==3:
        wf=s.shapes.add_picture(asset('wave_front.png'),0,I(6.72),I(13.333),I(0.8)); wf.name='!!wavefront'
    morph(s)

# ================= entrance animations (start automatically) =================
P_NS='http://schemas.openxmlformats.org/presentationml/2006/main'
def timing(s,items):
    if not items: return
    cid=[3]
    def nid(): cid[0]+=1; return cid[0]
    effs=[]; blds=[]
    for shp,kind,delay in items:
        spid=shp.shape_id
        tgt=f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
        dur=700
        beh=[f'<p:set><p:cBhvr><p:cTn id="{nid()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>{tgt}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>',
             f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{nid()}" dur="{dur}"/>{tgt}</p:cBhvr></p:animEffect>']
        def mv(attr,frm,to):
            return (f'<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{nid()}" dur="{dur}" decel="100000" fill="hold"/>{tgt}'
                    f'<p:attrNameLst><p:attrName>{attr}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst>'
                    f'<p:tav tm="0"><p:val><p:strVal val="{frm}"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="{to}"/></p:val></p:tav></p:tavLst></p:anim>')
        if kind=='right': beh.append(mv('ppt_x','#ppt_x+0.12','#ppt_x'))
        elif kind=='rise': beh.append(mv('ppt_y','#ppt_y+0.08','#ppt_y'))
        elif kind=='zoom':
            beh.append(mv('ppt_w','#ppt_w*0.85','#ppt_w')); beh.append(mv('ppt_h','#ppt_h*0.85','#ppt_h'))
        preset={'right':'2','rise':'42','zoom':'53','fade':'10'}[kind]
        sub={'right':'2','rise':'0','zoom':'16','fade':'0'}[kind]
        effs.append(f'<p:par><p:cTn id="{nid()}" presetID="{preset}" presetClass="entr" presetSubtype="{sub}" fill="hold" grpId="0" nodeType="withEffect">'
                    f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst><p:childTnLst>{"".join(beh)}</p:childTnLst></p:cTn></p:par>')
        if shp._element.tag==qn('p:sp'): blds.append(f'<p:bldP spid="{spid}" grpId="0"/>')
        elif shp._element.tag==qn('p:graphicFrame') and shp.has_chart: blds.append(f'<p:bldGraphic spid="{spid}" grpId="0"><p:bldAsOne/></p:bldGraphic>')
    xml=(f'<p:timing xmlns:p="{P_NS}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
         f'<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
         f'<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst>'
         f'<p:par><p:cTn id="{nid()}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>{"".join(effs)}</p:childTnLst></p:cTn></p:par>'
         f'</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn>'
         f'<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
         f'<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>'
         f'</p:childTnLst></p:cTn></p:par></p:tnLst>'+(f'<p:bldLst>{"".join(blds)}</p:bldLst>' if blds else '')+'</p:timing>')
    el=etree.fromstring(xml)
    # timing goes after transition
    s._element.append(el)
for s in SLIDES: timing(s,ANIMS.get(id(s),[]))

out=os.environ.get('OUT','/tmp/claude-0/s/378194930833/scratchpad/build/template.pptx')
prs.save(out); print('saved',out,len(prs.slides),'layouts',len(prs.slide_layouts))
