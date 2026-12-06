import os, copy
from pptx import Presentation
from pptx.util import Inches as I, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree

A = os.environ.get('ASSETS', os.path.join(os.path.dirname(os.path.abspath(__file__)), 'assets'))
def asset(n): return os.path.join(A, n)
def ic(k, c='ocean'): return asset(f'ic_{k}_{c}.png')

NAVY=RGBColor(0x0B,0x25,0x45); OCEAN=RGBColor(0x1B,0x6C,0xA8); SEA=RGBColor(0x3A,0x9B,0xD5)
SKY=RGBColor(0xE4,0xF0,0xFA); MIST=RGBColor(0xF1,0xF6,0xFB); BORDER=RGBColor(0xD5,0xE4,0xF0)
WHITE=RGBColor(0xFF,0xFF,0xFF); GREY=RGBColor(0x4E,0x60,0x73); MUTE=RGBColor(0x8A,0x9C,0xAE)
SAND=RGBColor(0xD9,0x9A,0x3A); BG=RGBColor(0xF9,0xFB,0xFD); PALE=RGBColor(0xCF,0xE3,0xF3)
FONT='Arial'
L,R_=0.6,12.733; CW=R_-L

prs=Presentation(); prs.slide_width=I(13.333); prs.slide_height=I(7.5)
BLANK=prs.slide_layouts[6]

# ---------- text ----------
def _run(p, text, size, color, bold=False, italic=False):
    r=p.add_run(); r.text=text; f=r.font
    f.size=Pt(size); f.bold=bold; f.italic=italic; f.color.rgb=color; f.name=FONT
    rPr=r._r.get_or_add_rPr(); rPr.set('lang','ar-SA')
    cs=etree.SubElement(rPr, qn('a:cs')); cs.set('typeface',FONT)
    return r

def tb(s, x,y,w,h, paras, size=14, color=NAVY, bold=False, align='r', anchor='t', ls=1.12, after=0, inset=0.0, rtl=True):
    box=s.shapes.add_textbox(I(x),I(y),I(w),I(h)); tf=box.text_frame; tf.word_wrap=True
    for side in ('left','right','top','bottom'): setattr(tf,'margin_'+side,I(inset))
    tf.vertical_anchor={'t':MSO_ANCHOR.TOP,'m':MSO_ANCHOR.MIDDLE,'b':MSO_ANCHOR.BOTTOM}[anchor]
    bp=tf._txBody.find(qn('a:bodyPr')); bp.set('rtlCol','1' if rtl else '0')
    if isinstance(paras,str): paras=[paras]
    for i,para in enumerate(paras):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph()
        p.alignment={'r':PP_ALIGN.RIGHT,'l':PP_ALIGN.LEFT,'c':PP_ALIGN.CENTER}[align]
        p._p.get_or_add_pPr().set('rtl','1' if rtl else '0')
        p.line_spacing=ls
        if after: p.space_after=Pt(after)
        runs=[(para,{})] if isinstance(para,str) else para
        for text,o in runs:
            _run(p,text,o.get('size',size),o.get('color',color),o.get('bold',bold),o.get('italic',False))
    return box

# ---------- shapes ----------
def _noeffect(shp):
    st=shp._element.find(qn('p:style'))
    if st is not None: shp._element.remove(st)
    spPr=shp._element.spPr
    if spPr.find(qn('a:effectLst')) is None: etree.SubElement(spPr, qn('a:effectLst'))
def rect(s,x,y,w,h,fill=WHITE,line=BORDER,lw=0.75,radius=0.06,shape=None):
    shp=s.shapes.add_shape(shape or (MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE),I(x),I(y),I(w),I(h))
    if radius and shape is None: shp.adjustments[0]=radius/min(w,h)
    if fill is None: shp.fill.background()
    else: shp.fill.solid(); shp.fill.fore_color.rgb=fill
    if line is None: shp.line.fill.background()
    else: shp.line.color.rgb=line; shp.line.width=Pt(lw)
    _noeffect(shp); shp.text_frame.text=''
    return shp
def oval(s,cx,cy,d,fill=SKY,line=None,lw=1):
    shp=s.shapes.add_shape(MSO_SHAPE.OVAL,I(cx-d/2),I(cy-d/2),I(d),I(d))
    shp.fill.solid(); shp.fill.fore_color.rgb=fill
    if line is None: shp.line.fill.background()
    else: shp.line.color.rgb=line; shp.line.width=Pt(lw)
    _noeffect(shp); return shp
def pic(s,path,x,y,w=None,h=None):
    return s.shapes.add_picture(path,I(x),I(y),I(w) if w else None,I(h) if h else None)
def icon(s,k,cx,cy,d=0.72,bg=SKY,fg='ocean',ratio=0.5):
    oval(s,cx,cy,d,fill=bg); g=d*ratio; pic(s,ic(k,fg),cx-g/2,cy-g/2,g,g)
def line(s,x1,y1,x2,y2,color=PALE,w=1.5,dash=None):
    c=s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,I(x1),I(y1),I(x2),I(y2))
    c.line.color.rgb=color; c.line.width=Pt(w)
    st=c._element.find(qn('p:style'))
    if st is not None: c._element.remove(st)
    if dash:
        ln=c.line._get_or_add_ln(); pd=etree.SubElement(ln,qn('a:prstDash')); pd.set('val',dash)
    return c
def anchor_bullet(s,x,y,size=0.2,color='ocean'):
    pic(s,ic('1-1',color),x,y,size,size)

# ---------- page chrome ----------
page_no=[0]
def new_slide(bg=BG):
    s=prs.slides.add_slide(BLANK); f=s.background.fill; f.solid(); f.fore_color.rgb=bg
    page_no[0]+=1; return s

def chrome(s):
    pic(s,asset('radar_corner.png'),0,0,2.3,2.3)
    # footer
    pic(s,asset('wave_line.png'),2.05,6.96,8.6,0.22)
    tb(s,9.9,6.93,2.5,0.3,'مرساة · نقل ثون 5',size=10,color=MUTE,anchor='m')
    anchor_bullet(s,12.48,6.97,0.2,'sea')
    oval(s,0.84,7.07,0.36,fill=WHITE,line=PALE,lw=1)
    tb(s,0.66,6.92,0.36,0.3,str(page_no[0]),size=10,color=OCEAN,bold=True,align='c',anchor='m',rtl=False)
    tb(s,1.12,6.93,1.4,0.3,'24°05′N  38°03′E',size=8,color=MUTE,align='l',anchor='m',rtl=False)

def title(s,text,lead=None):
    chrome(s)
    tb(s,2.5,0.38,R_-2.5,0.72,text,size=28,color=NAVY,bold=True,anchor='b')
    line(s,R_-0.9,1.2,R_,1.2,color=OCEAN,w=3)
    oval(s,R_-1.05,1.2,0.09,fill=SEA)
    oval(s,R_-1.22,1.2,0.06,fill=PALE)
    if lead: tb(s,2.3,1.38,R_-2.3,0.75,lead,size=14,color=GREY,ls=1.2)

def cols(n,gap=0.3,x0=L,x1=R_):
    """returns list of (x,w) ordered right-to-left (reading order)"""
    w=(x1-x0-gap*(n-1))/n
    return [(x1-(i+1)*w-i*gap, w) for i in range(n)]

def card(s,x,y,w,h,**k): return rect(s,x,y,w,h,**k)

def source(s,text,x=L,y=6.45,w=6):
    tb(s,x,y,w,0.3,text,size=9.5,color=MUTE,align='r' if x>3 else 'l')

# ---------- tables ----------
def table(s,x,y,widths,rows,size=12,head_size=12.5,row_h=0.55,head_h=0.45,col_styles=None,highlight_last=False):
    """widths/rows given in reading order (right-to-left); inserted reversed."""
    nr,nc=len(rows),len(widths)
    gs=s.shapes.add_table(nr,nc,I(x),I(y),I(sum(widths)),I(head_h+row_h*(nr-1)))
    t=gs.table
    tblPr=t._tbl.tblPr; tblPr.set('firstRow','1'); tblPr.set('bandRow','0')
    sid=tblPr.find(qn('a:tableStyleId'))
    if sid is None: sid=etree.SubElement(tblPr,qn('a:tableStyleId'))
    sid.text='{2D5ABB26-0587-4C30-8999-92F81FD0307C}'
    rw=list(reversed(widths))
    for j,w in enumerate(rw): t.columns[j].width=I(w)
    t.rows[0].height=I(head_h)
    for i in range(1,nr): t.rows[i].height=I(row_h)
    for i,row in enumerate(rows):
        for jr,val in enumerate(row):
            j=nc-1-jr; c=t.cell(i,j)
            c.margin_left=c.margin_right=I(0.14); c.margin_top=c.margin_bottom=I(0.06)
            c.vertical_anchor=MSO_ANCHOR.MIDDLE
            tf=c.text_frame; tf.word_wrap=True
            p=tf.paragraphs[0]; p.alignment=PP_ALIGN.RIGHT; p._p.get_or_add_pPr().set('rtl','1'); p.line_spacing=1.08
            last=highlight_last and i==nr-1
            if i==0: _run(p,val,head_size,WHITE,True)
            else:
                st=(col_styles or {}).get(jr,{})
                _run(p,val,size,st.get('color',NAVY if not last else OCEAN),st.get('bold',False) or last)
            tcPr=c._tc.get_or_add_tcPr()
            for ch in list(tcPr): tcPr.remove(ch)
            for tag,show in (('a:lnL',False),('a:lnR',False),('a:lnT',False),('a:lnB',True)):
                ln=etree.SubElement(tcPr,qn(tag)); 
                if show and i<nr-1:
                    ln.set('w',str(int(Pt(0.75)))); sf=etree.SubElement(ln,qn('a:solidFill')); clr=etree.SubElement(sf,qn('a:srgbClr')); clr.set('val','D5E4F0')
                else:
                    ln.set('w','0'); etree.SubElement(ln,qn('a:noFill'))
            sf=etree.SubElement(tcPr,qn('a:solidFill')); clr=etree.SubElement(sf,qn('a:srgbClr'))
            clr.set('val','1B6CA8' if i==0 else ('E4F0FA' if last else ('FFFFFF' if i%2 else 'F4F8FC')))
    return gs

# =====================================================================
# 1 COVER
s=new_slide()
pic(s,asset('cover_bg.png'),0,0,13.333,7.5)
x0=6.9; W=R_-x0
oval(s,R_-0.45,1.25,0.9,fill=OCEAN); pic(s,ic('1-1','white'),R_-0.45-0.25,1.0,0.5,0.5)
tb(s,x0,0.95,W-1.1,0.6,'نقل ثون 5 · المسار الرابع',size=13,color=SEA,bold=True,anchor='m')
tb(s,x0,1.85,W,1.45,'مرساة',size=72,color=NAVY,bold=True,anchor='b')
tb(s,5.9,3.3,R_-5.9,0.95,'منصة وطنية للتأمين البحري وتقييم مخاطر المسارات',size=22,color=OCEAN,ls=1.1)
line(s,R_-1.3,4.15,R_,4.15,color=SAND,w=3)
tb(s,x0,4.32,W,0.7,'الابتكار في الخدمات اللوجستية وسلاسل الإمداد',size=14,color=GREY)
tb(s,x0,4.9,W,0.35,'@sarah alblawi',size=13,color=NAVY,bold=True)
tb(s,x0,5.25,W,0.35,'7 نوفمبر 2026',size=12,color=GREY)
tb(s,0.6,0.5,3,0.3,'24°05′N  38°03′E  ·  YANBU',size=9,color=MUTE,align='l',rtl=False)

# 2 CHALLENGE
s=new_slide()
title(s,'التحدي: سعر التأمين يتبع مناطق الخطر',
 'مع التقلبات الجيوسياسية يرتفع سعر التأمين البحري بحسب مناطق الخطر، ويرجع السوق في تحديدها إلى قوائم دولية أبرزها لجنة الحرب المشتركة (JWC) في لندن. ولا تملك المملكة حتى اليوم قراءتها الوطنية للخطر على مسارات تجارتها.')
cx,cy,cw,ch=5.45,2.3,R_-5.45,3.95
card(s,cx,cy,cw,ch)
tb(s,cx+0.35,cy+0.3,cw-0.7,0.4,'قسط مخاطر الحرب لناقلات ينبع (% من قيمة السفينة)',size=15,color=NAVY,bold=True)
lab_w=2.4; bar_r=cx+cw-0.4-lab_w-0.25; bar_l=cx+1.6; maxlen=bar_r-bar_l
bars=[('مطلع يوليو 2026','أقل من 1%',0.9,PALE),('بعد توسيع منطقة الخطر','3%',3,SEA),('موانئ جنوب ينبع مثل جازان','حتى 7%',7,OCEAN)]
for i,(lab,val,v,col) in enumerate(bars):
    y=cy+1.15+i*0.85
    tb(s,cx+cw-0.4-lab_w,y,lab_w,0.45,lab,size=12.5,color=GREY,anchor='m')
    rect(s,bar_l,y+0.08,maxlen,0.3,fill=MIST,line=None,radius=0.15)
    L_=maxlen*v/7; rect(s,bar_r-L_,y+0.08,L_,0.3,fill=col,line=None,radius=0.15)
    tb(s,cx+0.3,y,1.2,0.45,val,size=15,color=OCEAN if v>1 else GREY,bold=True,align='l',anchor='m')
for (num,cap),y in zip([('3 ملايين $','تكلفة تأمين رحلة من ينبع، مقابل 100 ألف $ على الأقل قبل الحرب'),('24 ساعة','دورة مراجعة أقساط الحرب، التي تغطي عادة سبعة أيام')],[2.3,4.35]):
    card(s,L,y,4.55,1.9)
    tb(s,L+0.35,y+0.22,3.85,0.75,num,size=34,color=OCEAN,bold=True,anchor='m')
    line(s,L+4.55-0.35-0.6,y+1.05,L+4.55-0.35,y+1.05,color=SAND,w=2)
    tb(s,L+0.35,y+1.15,3.85,0.65,cap,size=12,color=GREY)
source(s,'المصدر: رويترز عبر Insurance Journal')

# 3 PROBLEM
s=new_slide()
title(s,'أين تكمن المشكلة؟')
items=[('3-1','مرجعية دولية واحدة','يرجع المؤمّنون إلى قوائم لجنة الحرب المشتركة في لندن، ولا تملك المملكة مرجعاً موثوقاً خاصاً بمسارات تجارتها. وقد وسّعت اللجنة المنطقة عالية الخطر في البحر الأحمر في يوليو 2026.'),
 ('3-2','صعوبة المقارنة','لا توجد بيانات عامة بالأسعار المتفق عليها فعلياً، والأرقام المتداولة عروض من وسطاء ومكتتبين قد تختلف عن الأسعار الفعلية.'),
 ('3-3','الأثر على المستخدم','يتواصل المصدّر مع كل شركة تأمين على حدة، ولا يرى كيف يتغير القسط إذا غيّر الميناء أو المسار، فيقرر دون صورة كاملة.')]
for (k,t,b),(x,w) in zip(items,cols(3)):
    card(s,x,1.75,w,3.35)
    icon(s,k,x+w-0.7,2.35,0.78)
    tb(s,x+0.3,2.9,w-0.6,0.45,t,size=18,color=NAVY,bold=True)
    tb(s,x+0.3,3.4,w-0.6,1.6,b,size=13,color=GREY,ls=1.2)
rect(s,L,5.4,CW,1.2,fill=SKY,line=None,radius=0.08)
rect(s,R_-0.08,5.4,0.08,1.2,fill=OCEAN,line=None,radius=0)
anchor_bullet(s,R_-0.6,5.62,0.32)
tb(s,L+0.35,5.5,CW-1.15,1.0,[[('الوعاء الوطني: ',{'bold':True,'color':OCEAN}),('أُقرّ الوعاء الوطني لتأمين مخاطر الحرب البحرية بقيادة الشركة السعودية لإعادة التأمين، ومرساة منصة مقترحة تكمّل هذا الجهد بمرجعية وطنية لقراءة الخطر وموقع واحد يجمع المعلومات للمستخدم.',{})]],size=13.5,color=NAVY,anchor='m',ls=1.2)

# 4 GOALS
s=new_slide()
title(s,'أهداف مرساة')
goals=['بناء مؤشر خطر سعودي خاص بالمملكة لقراءة مخاطر المسارات البحرية، يكون أساساً يدعم تقدير الأقساط وقرارات الشحن والتأمين',
 'منصة واحدة تجمع كل ما يحتاجه الشحن والتأمين البحري','تمكين شركات التأمين البحري السعودية في السوق',
 'أن تتحول مرساة مع الوقت إلى مرجع عالمي، انسجاماً مع رؤية 2030 لجعل المملكة مركزاً لوجستياً عالمياً']
cc=cols(2)
for i,g in enumerate(goals):
    x,w=cc[i%2]; y=1.75 if i<2 else 4.25
    card(s,x,y,w,2.25)
    tb(s,x+w-1.35,y+0.2,1.1,0.9,f'0{i+1}',size=40,color=SEA,bold=True,rtl=False,align='r')
    line(s,x+w-0.85,y+1.15,x+w-0.3,y+1.15,color=SAND,w=2)
    tb(s,x+0.35,y+0.3,w-1.85,1.7,g,size=16.5,color=NAVY,anchor='m',ls=1.25)

# 5 SOLUTION
s=new_slide()
title(s,'الحل المقترح: مؤشر خطر سعودي في موقع واحد')
bx,bw=6.55,R_-6.55
rect(s,bx,1.75,bw,4.85,fill=OCEAN,line=None,radius=0.1)
pic(s,asset('card_rings.png'),bx,1.75+4.85-3.2,3.2,3.2)
oval(s,R_-0.75,2.45,0.8,fill=RGBColor(0x3D,0x86,0xC0)); pic(s,ic('5-1','white'),R_-0.75-0.21,2.24,0.42,0.42)
tb(s,bx+0.4,2.2,bw-1.6,0.5,'الفكرة الجوهرية',size=14,color=RGBColor(0xF3,0xC9,0x7E),bold=True,anchor='m')
tb(s,bx+0.4,3.05,bw-0.8,1.6,'أن تبني المملكة مؤشر خطر سعودياً خاصاً بها لقراءة مخاطر المسارات البحرية، وأن تضعه في متناول المستخدم عبر موقع واحد.',size=20,color=WHITE,bold=True,ls=1.25)
tb(s,bx+0.4,4.85,bw-0.8,1.4,'المؤشر ليس غاية في ذاته لتحديد الأسعار، بل أساس يدعم تقدير الأقساط وقرارات الشحن والتأمين، ويحقق للمملكة استقلالاً لوجستياً بامتلاك قراءتها الوطنية للخطر.',size=13,color=RGBColor(0xDC,0xEB,0xF7),ls=1.25)
for i,(k,t,b) in enumerate([('5-2','طبقة بيانات وطنية','تملكها المملكة، وتستقبل مدخلات دولية مرخصة'),('5-3','بيانات محلية','تضيف إليها بيانات الموانئ والمؤمّنين المحليين'),('5-4','معرفة تتراكم','معلومات عن المسارات وأنواع التغطية الأكثر طلباً')]):
    y=1.75+i*1.65
    card(s,L,y,5.65,1.45)
    icon(s,k,L+5.65-0.65,y+0.72,0.72)
    tb(s,L+0.3,y+0.22,4.25,0.45,t,size=17,color=NAVY,bold=True)
    tb(s,L+0.3,y+0.7,4.25,0.6,b,size=13,color=GREY)

# 6 JOURNEY
s=new_slide()
title(s,'رحلة المستخدم: من ميناء الشحن إلى أفضل تغطية','مستورد يريد شحن بضاعة من ميناء إلى آخر يفتح مرساة، فيمر بالمحطات التالية بالترتيب:')
steps=[('6-1','الرادار','خريطة حية لمناطق الخطر بدرجة لكل منطقة (مثلاً 5.5 لمنطقة شديدة الخطر و0.4 لمنطقة آمنة نسبياً). يُدخل المستخدم ميناءي الانطلاق والوجهة، فتقترح المنصة مسارين أو أكثر بنسبة خطر ومدة وقسط متوقع.'),
 ('6-2','شركات التأمين','تعرض كل شركة سعودية متعاقدة أنواع الشحنات التي تغطيها ووثائقها وأسعارها المرجعية. يُقدَّر القسط كنسبة من قيمة الشحنة أو السفينة، ويبقى التأكيد النهائي للمؤمّن.'),
 ('6-3','الذكاء الاصطناعي','تنبيه بالوقت المناسب للتأمين، وتوصية بالمؤمّن الأنسب مع سبب الترتيب، ومساعد يجيب عن الأسئلة. أما مناطق الخطر فمصدرها رسمي لا الذكاء الاصطناعي.'),
 ('6-4','قائمة مشاريعي','يسجّل المستخدم شحنته فيصله إشعار عند تغير القسط على مساره، ويمكنه طلب تنبيه عند وصول القسط إلى أقل سعر متاح.')]
cc=cols(4)
ry=2.45
line(s,L+0.45,ry,R_-0.45,ry,color=SEA,w=1.75,dash='dash')
anchor_bullet(s,R_-0.3,ry-0.15,0.3)
pic(s,ic('9-2','ocean'),L,ry-0.17,0.34,0.34)
for i,((k,t,b),(x,w)) in enumerate(zip(steps,cc)):
    oval(s,x+w/2,ry,0.42,fill=OCEAN,line=WHITE,lw=2)
    tb(s,x+w/2-0.21,ry-0.21,0.42,0.42,str(i+1),size=13,color=WHITE,bold=True,align='c',anchor='m',rtl=False)
    card(s,x,2.85,w,3.85)
    icon(s,k,x+w-0.6,3.45,0.7)
    tb(s,x+0.25,3.95,w-0.5,0.45,t,size=16.5,color=NAVY,bold=True,anchor='m')
    line(s,x+w-0.25-0.5,4.5,x+w-0.25,4.5,color=SAND,w=2)
    tb(s,x+0.25,4.62,w-0.5,2.0,b,size=12,color=GREY,ls=1.2)

# 7 WHY SAUDI
s=new_slide()
title(s,'لماذا مؤشر سعودي؟','لأن المملكة وهي تبني مكانتها مركزاً لوجستياً عالمياً تحتاج إلى أن تملك قراءتها الوطنية للخطر ومعلوماته إلى جانب المراجع الدولية. مرساة لا تنافس هذه المراجع بل تعمل بجوارها.')
why=[('7-1','قوة المعلومات','البيانات أول درجة في هرم المعرفة، ومن يملكها يستطيع تحليلها وفهمها وبناء الحلول عليها. وبعد نحو خمس سنوات من التشغيل تملك المملكة بيانات متميزة عن مناطقها.'),
 ('7-2','الاستقلال اللوجستي','امتلاك قدرة وطنية تقلل اعتماد الخطة اللوجستية للمملكة على مراجع خارجية وحدها.'),
 ('7-3','مرجعية مستقبلية','يبدأ المقياس بالمناطق المحيطة بالمملكة ويتوسع تدريجياً، ومع الوقت قد تستفيد منه دول أخرى بوصفه مرجعاً إضافياً.'),
 ('7-4','تكامل مع جهود المملكة','يتكامل مع ما تبنيه المملكة من قطارات وموانئ وبنية لوجستية، فهو جزء من خطة الوصول إلى المركز اللوجستي العالمي.')]
cc=cols(2)
for i,(k,t,b) in enumerate(why):
    x,w=cc[i%2]; y=2.3 if i<2 else 4.55
    card(s,x,y,w,2.05)
    icon(s,k,x+w-0.65,y+0.65,0.74)
    tb(s,x+0.3,y+0.32,w-1.35,0.45,t,size=17,color=NAVY,bold=True)
    tb(s,x+0.3,y+0.82,w-1.35,1.15,b,size=13,color=GREY,ls=1.2)

# 8 COMPARISON
s=new_slide()
title(s,'ما يميز مرساة عن الحلول القائمة','تقدم الحلول القائمة خدمات قيّمة، لكنها عالمية أو تعالج جانباً واحداً. ولم نعثر في بحثنا (نوفمبر 2026) على منصة سعودية تجمع خطر المسار وتكلفته ومقارنة المؤمّنين المحليين في تجربة واحدة.')
rows=[('الحل القائم','ما يقدمه','ما تضيفه مرساة'),
 ('ShipWRITE من Canopius','منصة عرض وإصدار فوري لتأمين الحرب البحرية، مع تتبع عالمي للسفن','مقارنة بين عدة مؤمّنين سعوديين بدل مؤمّن واحد'),
 ('WarRates.com','أسعار استرشادية لتأمين حرب الهياكل في المناطق المدرجة','ربط السعر بمسار الشحنة وميناءيها ونوع الشحنة'),
 ('Insurwave مع Ambrey','منصة تقنية تأمينية أضافت بيانات التهديدات البحرية لرؤية عالمية للمخاطر','تركيز وطني، وبيانات محلية للموانئ والمؤمّنين'),
 ('تأمين حرب البضائع من DP World','وثيقة واحدة تغطي مخاطر الحرب للبضائع من الباب إلى الباب في الشرق الأوسط','مقارنة محايدة بين عدة مؤمّنين، لا منتج واحد'),
 ('الوعاء السعودي لتأمين مخاطر الحرب','آلية وطنية بقيادة الشركة السعودية لإعادة التأمين','واجهة رقمية مكملة تقود المستفيد إلى المؤمّنين المشاركين'),
 ('منصات مقارنة التأمين المرخصة محلياً','وسيط إلكتروني مرخص من هيئة التأمين (لم نتحقق من تغطيتها للتأمين البحري)','الأهم: مؤشر خطر سعودي وتقدير الأقساط بالاعتماد عليه')]
table(s,L,2.3,[3.1,4.83,4.2],rows,size=12,row_h=0.6,col_styles={0:{'bold':True},2:{'color':OCEAN}},highlight_last=True)

# 9 TRACK 4
s=new_slide()
title(s,'صلة الحل بالمسار الرابع','يسأل المسار الرابع: كيف يمكن تقليل تكلفة التوصيل ووقته؟ وتجيب مرساة مباشرة: يقارن المستخدم بين المؤمّنين والمسارات والموانئ في مكان واحد، فيعرف التكلفة الكلية قبل أن يقرر.')
its=[('9-1','كفاءة سلسلة الإمداد','تنبيهات الأسعار تتيح التخطيط لتوقيت التأمين بدل قرار تحت ضغط المراجعة كل 24 ساعة.'),
 ('9-2','تطوير الخدمات اللوجستية البحرية','منصة واحدة تجمع المسار والخطر والتأمين، وبيانات وطنية تتراكم لتصبح أساساً للمؤشر.'),
 ('9-3','دعم الاقتصاد الوطني','تقليل الغموض في كلفة التأمين يشجع الشاحنين على اختيار الموانئ السعودية.'),
 ('9-4','التكلفة والوقت','يوازن المستخدم بين الأسرع والأقل تكلفة والأكثر أماناً لكل مسار.')]
ix=5.25; iw=R_-ix
for i,(k,t,b) in enumerate(its):
    y=2.3+i*1.05
    if i: line(s,ix,y-0.05,R_,y-0.05,color=BORDER,w=0.75)
    icon(s,k,R_-0.36,y+0.45,0.66)
    tb(s,ix,y+0.08,iw-0.95,0.4,t,size=16,color=NAVY,bold=True)
    tb(s,ix,y+0.47,iw-0.95,0.5,b,size=12.5,color=GREY)
for (num,cap),y,fill in zip([('40 مليون','حاوية نمطية سنوياً عبر الموانئ السعودية: هدف 2030'),('8.3 مليون','حاوية نمطية تداولتها موانئ في 2025، بنمو 10.58%')],[2.3,4.35],[OCEAN,WHITE]):
    dark=fill==OCEAN
    card(s,L,y,4.25,1.85,fill=fill,line=None if dark else BORDER)
    tb(s,L+0.35,y+0.2,3.55,0.8,num,size=34,color=WHITE if dark else OCEAN,bold=True,anchor='m')
    tb(s,L+0.35,y+1.05,3.55,0.7,cap,size=12.5,color=RGBColor(0xDC,0xEB,0xF7) if dark else GREY)
source(s,'المصادر: عرب نيوز، Container News',y=6.35)

# 10 BENEFICIARIES
s=new_slide()
title(s,'الفئة المستفيدة','المستفيد الأول هو من يشحن عبر الموانئ السعودية ويحتاج تغطية تأمينية، ويليه شركات التأمين المحلية والجهات المنظمة.')
ben=[('10-1','المصدّرون والمستوردون وشركات الشحن','مقارنة المؤمّنين وتكلفة كل مسار وميناء في مكان واحد، وتنبيهات بتغير الأسعار'),
 ('10-2','شركات التأمين البحري السعودية','واجهة رقمية تعرّف بخدماتها وأنواع الشحنات التي تغطيها، وقناة للوصول إلى عملاء جدد'),
 ('10-3','الوعاء الوطني بقيادة الشركة السعودية لإعادة التأمين','قناة رقمية توجه المستفيدين إلى المؤمّنين المشاركين فيه'),
 ('10-4','هيئة التأمين والهيئة العامة للنقل','بيانات مجمّعة عن المسارات وأنواع التغطية الأكثر طلباً')]
for i,((k,t,b),(x,w)) in enumerate(zip(ben,cols(4))):
    card(s,x,2.3,w,4.3)
    if i==0: rect(s,x,2.3,w,0.09,fill=OCEAN,line=None,radius=0)
    icon(s,k,x+w/2,3.15,0.95,ratio=0.48)
    tb(s,x+0.25,3.8,w-0.5,0.95,t,size=15.5,color=NAVY,bold=True,align='c',anchor='m',ls=1.15)
    line(s,x+w/2-0.25,4.88,x+w/2+0.25,4.88,color=SAND,w=2)
    tb(s,x+0.25,5.05,w-0.5,1.4,b,size=12.5,color=GREY,align='c',ls=1.2)

# 11 TECH
s=new_slide()
title(s,'التقنيات والبيانات ومصادرها','المصادر مقترحة وتتطلب اتفاقيات في مرحلة التنفيذ، ولا تعتمد المنصة على الذكاء الاصطناعي في تحديد مناطق الخطر.')
rows=[('البيانات','المصدر المقترح','آلية الحصول'),
 ('المناطق المدرجة وعالية الخطر','قوائم لجنة الحرب المشتركة المنشورة، وتنبيهات الجهات الوطنية المعنية','متابعة المذكرات المنشورة بعد التحقق من شروط استخدامها، وتنسيق مع الجهات الوطنية'),
 ('حركة السفن والاختناقات','رادار تتبع السفن (AIS) بمصدر سعودي هدفاً للخطة، مع بيانات الهيئة العامة للموانئ؛ ويمكن الاستعانة بمزود مرخص في المرحلة الانتقالية','بناء شبكة تتبع وطنية بالشراكة مع موانئ والجهات المعنية، وترخيص بيانات مؤقت عند الحاجة'),
 ('أسعار شركات التأمين وشروطها','شركات التأمين البحري السعودية','اتفاقية مع كل شركة، وتحديث الأسعار عبر واجهة برمجية أو إدخال دوري'),
 ('تفاصيل الوعاء الوطني والمؤمّنين المشاركين','الشركة السعودية لإعادة التأمين وهيئة التأمين','شراكة وفق الأنظمة المعتمدة')]
table(s,L,2.2,[2.75,5.08,4.3],rows,size=11.5,row_h=0.68,head_h=0.42,col_styles={0:{'bold':True}})
for (k,t),(x,w) in zip([('11-1','خرائط تفاعلية حية'),('11-2','واجهات برمجية لربط المؤمّنين'),('11-3','نموذج تنبؤ بالسلاسل الزمنية لتنبيهات الأسعار'),('11-4','مساعد قائم على نموذج لغوي يفسر سبب الترتيب')],cols(4,gap=0.2)):
    card(s,x,5.75,w,0.85,fill=SKY,line=None)
    pic(s,ic(k,'ocean'),x+w-0.6,5.75+0.2,0.42,0.42)
    tb(s,x+0.15,5.75,w-0.95,0.85,t,size=11.5,color=NAVY,bold=True,anchor='m')

# 12 PLAN
s=new_slide()
title(s,'خطة التنفيذ: 5 مراحل خلال 10 سنوات','نبدأ بصنع مقياس الخطر السعودي ثم نبني عليه المنصة. المراحل والسنوات مقترحة وغير مرسومة بمقياس زمني دقيق.')
ph=[('السنة 1 إلى 5','بناء مقياس الخطر السعودي وجمع المعلومات','جمع بيانات الموانئ والحوادث والمطالبات وحركة السفن (AIS)، وهو أساس الفكرة'),
 ('السنة 5 إلى 6','الاتفاق مع شركات التأمين','شرط الانتقال: اتفاقية مع مؤمّنَين اثنين على الأقل'),
 ('السنة 6 إلى 7','بناء الموقع وتأمينه','التأكد من قوته وحمايته من الاختراق لحساسية المعلومات'),
 ('السنة 7 إلى 8','إطلاق تجريبي','مع شركات معينة للتأكد من الربط بين الخطر والسعر والذكاء الاصطناعي'),
 ('السنة 8 إلى 10','الإطلاق الرسمي','واعتماد المؤشر تدريجياً بالتوازي مع القوائم الدولية')]
cc=cols(5,gap=0.2); ry=2.42
line(s,L+0.45,ry,R_-0.45,ry,color=SEA,w=1.75,dash='dash')
anchor_bullet(s,R_-0.3,ry-0.15,0.3)
pic(s,ic('9-2','ocean'),L,ry-0.17,0.34,0.34)
for i,((yr,t,b),(x,w)) in enumerate(zip(ph,cc)):
    first=i==0
    oval(s,x+w/2,ry,0.42,fill=SAND if first else OCEAN,line=WHITE,lw=2)
    tb(s,x+w/2-0.21,ry-0.21,0.42,0.42,str(i+1),size=13,color=WHITE,bold=True,align='c',anchor='m',rtl=False)
    card(s,x,2.82,w,2.6,fill=SKY if first else WHITE,line=OCEAN if first else BORDER,lw=1.25 if first else 0.75)
    tb(s,x+0.2,2.97,w-0.4,0.35,yr,size=12,color=SAND if first else SEA,bold=True)
    tb(s,x+0.2,3.32,w-0.4,0.85,t,size=14,color=NAVY,bold=True,ls=1.12)
    tb(s,x+0.2,4.2,w-0.4,1.15,b,size=11.5,color=GREY,ls=1.18)
for (lead,txt),(x,w) in zip([('قيمة منذ السنة الأولى: ','نسخة أولى خلال 6 إلى 12 شهراً تعتمد على قوائم لجنة الحرب المنشورة ومؤمّنَين اثنين للمقارنة والتنبيهات.'),('الجهة المالكة المقترحة: ','مشروع مشترك بين هيئة التأمين والهيئة العامة للنقل تحت وزارة النقل والخدمات اللوجستية، بالتنسيق مع موانئ والشركة السعودية لإعادة التأمين.')],cols(2)):
    rect(s,x,5.62,w,1.05,fill=MIST,line=None,radius=0.08)
    rect(s,x+w-0.07,5.62,0.07,1.05,fill=OCEAN,line=None,radius=0)
    tb(s,x+0.25,5.62,w-0.5,1.05,[[(lead,{'bold':True,'color':OCEAN}),(txt,{})]],size=12,color=NAVY,anchor='m',ls=1.18)

# 13 RISKS
s=new_slide()
title(s,'التحديات المتوقعة وكيف نعالجها')
rows=[('الخطر','المعالجة'),
 ('تردد المؤمّنين في المشاركة','تقديم المنصة لهم قناة لعملاء جدد، والبدء باتفاقيات تجريبية محدودة'),
 ('تغير الأسعار بسرعة وانتهاء صلاحية العرض','عرض السعر تقديرياً مع وقته ومدة صلاحيته، والتأكيد النهائي من المؤمّن'),
 ('حساسية بيانات الخطر','الاعتماد على قوائم منشورة ومصادر رسمية، وتقييد صلاحيات الوصول'),
 ('حماية بيانات المستخدمين','سياسة حوكمة بيانات وفق أنظمة حماية البيانات الشخصية'),
 ('تحيز التوصيات','عرض أسباب الترتيب للمستخدم، ومنع الترتيب مدفوع الأجر'),
 ('ترسيخ مرساة مرجعاً رئيسياً عالمياً','بناء الثقة تدريجياً محلياً ثم إقليمياً، ومراجعة مستقلة للمنهجية، واستخدام المؤشر بالتوازي مع القوائم الدولية'),
 ('التنظيم والترخيص','تشغيل المنصة بتشارك الجهات المنظمة: هيئة التأمين للجانب التأميني، والجهات المعنية بالنقل واللوجستيات للجانب اللوجستي')]
table(s,L,1.75,[3.9,8.233],rows,size=12.5,row_h=0.62,head_h=0.45,col_styles={0:{'bold':True,'color':OCEAN}})

# 14 IMPACT
s=new_slide()
title(s,'الأثر المتوقع','يتمثل الأثر في قرارات تأمين أسرع وأوضح للمستخدم، وسوق تأمين بحري محلي أكثر ظهوراً، وبيانات وطنية عن المسارات والمخاطر. ولا نقدّر وفورات مالية قبل المرحلة التجريبية.')
its=[('14-1','للمصدّرين والمستوردين','مقارنة المؤمّنين وتكلفة كل مسار في مكان واحد بدل الاتصال بكل شركة، وتنبيهات تساعد على اختيار توقيت التأمين.'),
 ('14-2','لشركات التأمين المحلية','قناة للتعريف بخدماتها وأنواع الشحنات التي تغطيها، ومساحة للنمو في سوق متنامية.'),
 ('14-3','للوعاء الوطني','واجهة رقمية تسهّل وصول المستفيدين إلى المؤمّنين المشاركين.'),
 ('14-4','للدولة','تراكم بيانات وطنية عن المسارات والتغطيات، تدعم قرارات الجهات المنظمة وتتحول مع الوقت إلى معرفة وطنية بالمخاطر البحرية.')]
ix=5.25; iw=R_-ix
for i,(k,t,b) in enumerate(its):
    y=2.3+i*1.08
    if i: line(s,ix,y-0.05,R_,y-0.05,color=BORDER,w=0.75)
    icon(s,k,R_-0.36,y+0.45,0.66)
    tb(s,ix,y+0.05,iw-0.95,0.4,t,size=16,color=NAVY,bold=True)
    tb(s,ix,y+0.44,iw-0.95,0.6,b,size=12.5,color=GREY,ls=1.15)
for (num,cap),y,fill in zip([('4.5%','فقط من الأقساط المكتتبة في 2023 لحصة التأمين البحري والطيران والنقل والمسؤولية (GlobalData)'),('29.8 مليار ريال','أقساط السوق المكتتبة في الربع الأول 2026، بنمو 14.4% (هيئة التأمين)')],[2.3,4.45],[WHITE,OCEAN]):
    dark=fill==OCEAN
    card(s,L,y,4.25,1.95,fill=fill,line=None if dark else BORDER)
    tb(s,L+0.35,y+0.18,3.55,0.8,num,size=32,color=WHITE if dark else OCEAN,bold=True,anchor='m')
    tb(s,L+0.35,y+1.0,3.55,0.85,cap,size=12,color=RGBColor(0xDC,0xEB,0xF7) if dark else GREY,ls=1.15)

# 15 KPIs
s=new_slide()
title(s,'مؤشرات القياس')
kp=[('عدد شركات التأمين المشاركة','عدد الاتفاقيات الموقعة والفعالة'),('عدد الموانئ والمسارات المغطاة','عدد الموانئ والمسارات المتاحة للمقارنة'),
 ('زمن الحصول على مقارنة موحدة','الزمن من إدخال الشحنة حتى ظهور التقديرات، مقابل التواصل المنفرد مع الشركات في التجربة'),
 ('المستخدمون النشطون والمشاريع المسجلة','عدد المستخدمين شهرياً وعدد الشحنات المسجلة لتلقي التنبيهات'),('طلبات العروض الموجهة للمؤمّنين','عدد الطلبات المرسلة عبر المنصة، وحصة المؤمّنين المحليين منها')]
for i,(t,b) in enumerate(kp):
    y=1.72+i*1.0
    card(s,L,y,CW,0.86)
    oval(s,R_-0.5,y+0.43,0.5,fill=SKY); anchor_bullet(s,R_-0.5-0.14,y+0.43-0.14,0.28)
    tb(s,R_-5.2,y,4.35,0.86,t,size=16,color=NAVY,bold=True,anchor='m')
    line(s,R_-5.4,y+0.2,R_-5.4,y+0.66,color=BORDER,w=1)
    tb(s,L+0.3,y,R_-5.6-L-0.3,0.86,b,size=13,color=GREY,anchor='m')

# 16 TEAM
s=new_slide()
title(s,'الفريق وأدواره','يتكون الفريق من ثلاثة أعضاء على الأقل بحسب شروط نقل ثون 5، وتُستكمل الأسماء والخبرات قبل الرفع.')
tm=[('16-1','قائد الفريق','التنسيق والتسليم وتمثيل الفريق'),('16-2','المجال والأعمال','القيمة والجدوى وعلاقات المؤمّنين'),('16-3','التقنية والبيانات','الحل والنموذج الأولي ومصادر البيانات'),('16-4','التصميم وتجربة المستخدم','الرحلة والواجهات')]
for (k,t,b),(x,w) in zip(tm,cols(4)):
    card(s,x,2.3,w,4.3)
    oval(s,x+w/2,3.3,1.25,fill=WHITE,line=PALE,lw=1.5)
    icon(s,k,x+w/2,3.3,1.0,ratio=0.45)
    tb(s,x+0.2,4.05,w-0.4,0.75,t,size=16,color=NAVY,bold=True,align='c',anchor='m',ls=1.05)
    tb(s,x+0.2,4.85,w-0.4,0.7,b,size=12.5,color=GREY,align='c')
    rect(s,x+0.3,5.65,w-0.6,0.6,fill=MIST,line=PALE,lw=0.75,radius=0.08)
    tb(s,x+0.3,5.65,w-0.6,0.6,'الاسم والخبرة: تُستكمل',size=11.5,color=MUTE,align='c',anchor='m')

# 17 REFERENCES
s=new_slide()
title(s,'المراجع','تاريخ الاطلاع: 7 نوفمبر 2026. الأسعار المذكورة عروض سوقية وليست أسعاراً متفقاً عليها.')
refs=['Saudi Oil Export Strategy Hits New Hurdle as Red Sea Insurance Costs Soar، رويترز عبر Insurance Journal، 25 سبتمبر 2026',
 'London Insurers Expand Red Sea High-Risk Zone، Insurance Journal، 30 يوليو 2026',
 'Saudi Arabia approves marine war-risk insurance pool، ذا سعودي غازيت عبر Hellenic Shipping News، سبتمبر 2026',
 'ShipWRITE، Canopius','WarRates.com','Insurwave وAmbrey، TradeWinds',
 'DP World cargo war risk insurance، وكالة أنباء الإمارات، 7 مايو 2026',
 'ترخيص منصة شاهين وسيطاً إلكترونياً، هيئة التأمين، 18 سبتمبر 2024',
 'Mawani adds Ocean Rise Express service، عرب نيوز، مايو 2026',
 'Mawani reports 10.58% growth in container throughput in 2025، Container News',
 "Saudi Arabia's insurance industry set to surpass $22bn by 2028، GlobalData عبر عرب نيوز، فبراير 2024",
 'تقرير سوق التأمين للربع الأول 2026، هيئة التأمين، 8 سبتمبر 2026',
 'Goharbakhsh وآخرون، The 2026 Strait of Hormuz Shipping Disruption، Sustainability 18، 9534، 2026 (أرقام استرشادية وليست تقديرات سببية)',
 'Lim Boon Chuan، Pricing the Unsailable، SSRN 6747418، مايو 2026 (ورقة بحثية غير محكّمة، نستشهد بها لآلية التأمين فقط)',
 'Klopott, M.، Cargo Insurance in Conflict Zones: Navigating Risks and Limitations، European Research Studies Journal 27(S3)، 2024، ص 919-931',
 'Lobo-Guerrero, L.، Pirates, stewards, and the securitisation of global circulation، International Political Sociology، 2008']
cc=cols(2,gap=0.5)
for col,(x,w) in enumerate(cc):
    group=refs[:9] if col==0 else refs[9:]
    y=2.0
    for r in group:
        lines=1 if len(r)<76 else 2
        anchor_bullet(s,x+w-0.2,y+0.02,0.17)
        tb(s,x,y,w-0.32,0.22*lines+0.05,r,size=10,color=NAVY,ls=1.08)
        y+=0.22*lines+0.2

# 18 CLOSING
s=new_slide()
pic(s,asset('cover_bg.png'),0,0,13.333,7.5)
x0=6.9; W=R_-x0
oval(s,R_-0.45,2.0,0.9,fill=OCEAN); pic(s,ic('1-1','white'),R_-0.45-0.25,1.75,0.5,0.5)
tb(s,x0,2.55,W,1.3,'شكراً لكم',size=60,color=NAVY,bold=True,anchor='b')
line(s,R_-1.3,4.05,R_,4.05,color=SAND,w=3)
tb(s,x0,4.2,W,0.5,'مرساة',size=22,color=OCEAN,bold=True)
tb(s,x0,4.7,W,0.8,'قراءة وطنية لمخاطر مساراتنا البحرية، في موقع واحد',size=17,color=GREY)

out=os.environ.get('OUT','/tmp/claude-0/s/378194930833/scratchpad/build/out.pptx')
prs.save(out); print('saved',out,len(prs.slides))
