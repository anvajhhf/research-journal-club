"""Paper-first layouts. Coordinates are inches on a 13 1/3 x 7 1/2 canvas."""
from __future__ import annotations
from functools import lru_cache
import unicodedata
import os
import math
import re
from PIL import ImageFont
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.util import Pt
from pptx.oxml.xmlchemy import OxmlElement
from pptx.dml.color import RGBColor

FORMATS = {'profiles','rationale','study','literature', 'authors', 'context', 'result', 'support', 'interpretation', 'evidence_table'}
# Preserve comparisons, magnitudes and their units on both layout paths.
NUM = r"\d+(?:,\d{3})*(?:\.\d+)?"
STAT = (r"(?:(?:HR|OR|RR)\s*(?:[=＝]\s*)?|[Nn]\s*[=＝]\s*|[Pp]\s*[≤≥<>=]\s*)" + NUM + r"%?|"
        + NUM + r"(?:\s*×\s*10[⁰¹²³⁴⁵⁶⁷⁸⁹⁻⁺]+|[⁰¹²³⁴⁵⁶⁷⁸⁹⁻⁺]+|\s*(?:mm³|mm²|cm³|cm²|mL|min|h)(?![A-Za-z0-9]))|"
        r"\d{1,3}(?:,\d{3})+(?:\.\d+)?%?|")
TOKEN = re.compile(STAT + r"P\s*[=<>≤≥]\s*[0-9.]+|(?:[≥≤<>]\s*)?\d+(?:\.\d+)?(?:[–∶/]\d+(?:\.\d+)?)*(?:%|\s*(?:分钟|小时|秒|μm/min|μm|min|mg|ng|mL))(?=$|[^a-zA-Z0-9])|[a-zA-Z0-9α-ωΔÀ-ÿ]+(?:[./:∶·–-][A-Za-zα-ω0-9]+)*[%⁺⁻]?|.")
PUNCT = '，。；：、）,.?！？」%)”】'


@lru_cache(maxsize=80)
def face(family, pt, bold):
    names = [family]
    if family == 'Microsoft YaHei':
        names.insert(0, os.path.join(os.environ.get('WINDIR', 'C:/Windows'), 'Fonts',
                                    'msyhbd.ttc' if bold else 'msyh.ttc'))
    for path in names:
        try:
            return ImageFont.truetype(path, round(pt*4))
        except OSError:
            continue
    return None


def measure(t, value, pt, bold=False):
    f = face(t.font, pt, bold)
    if f:
        return f.getlength(value)/4
    # Fall back to conservative CJK em widths without downloading fonts.
    return sum(1 if ord(c)>255 else .36 if c in ' ,.:il' else .72 for c in value)*pt


def lines(t, value, width, pt, bold=False):
    out = []
    limit = width*72
    def length(s):
        return measure(t,s,pt,bold)
    for line in value.split('\n'):
        start = len(out)
        row = ''
        for token in TOKEN.findall(line):
            if row and length(row+token) > limit*.966:
                if token in PUNCT and length(row+token) <= limit:
                    row += token
                    continue
                tail = ''
                if row[-1] in '（“(【' or token in PUNCT:
                    # Move a complete number with its unit when punctuation wraps.
                    tokens = TOKEN.findall(row)
                    last = len(tokens)-1
                    while last and tokens[last] in PUNCT:
                        last -= 1
                    if last and tokens[last-1] in '（“(【':
                        last -= 1
                    cut = len(row) - sum(map(len, tokens[last:]))
                    if cut:
                        tail, row = row[cut:],row[:cut]
                out.append(row.strip())
                row = tail
            row += token if row else token.lstrip()
        out.append(row.strip())
        # Avoid a final line consisting of one ideograph and punctuation.
        if len(out)-start>1 and len(out[-1])<=3 and len(out[-2])>=10:
            prior = out[-2]
            for cut in range(len(prior)-5,len(prior)-1):
                if all('\u4e00'<=c<='\u9fff' for c in prior[cut-1:cut+1]):
                    tail=prior[cut:]+out[-1]
                    if length(tail)<limit*.966:
                        out[-2],out[-1]=prior[:cut],tail
                        break
    return out


def divider(t, x, y, w, h):
    sh = t.slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,*t.rect(x,y,w,h))
    sh.name = 'jc.rule.' + str(sh.shape_id)
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor.from_string('C6CACD')
    sh.line.fill.background()
    sh.shadow.inherit=False
    for effect in sh._element.xpath('./p:style/a:effectRef'):
        effect.set('idx','0')


def header(t, spec):
    label = spec.get('section','')
    x = (.34 + measure(t,label,21,True)/72 + .42) if label else .34
    if label:
        x = max(x,2.05)
        t.text('section',label,.34,.11,x-.47,.62,21,t.teal,True,center=True)
    for pt in (24,23,22,21,20):
        if len(lines(t,spec['title'],12.99-x,pt,True))==1:
            t.text('title',spec['title'],x,.09,12.99-x,.66,pt,bold=True,center=True)
            return
    raise ValueError(f'Page {t.no}: keep the translated heading on one line or use a wider heading area')


def annotations(t, page):
    for i, item in enumerate(page.get('labels',[])):
        t.text(f'label{i}',item['text'],*item['box'],item.get('pt',13),
               item.get('color',t.ink),item.get('bold',False),item.get('align','left'),
               item.get('center',True))


def figures(t, images, area):
    x,y,w,h=area
    if not images:
        raise ValueError(f'Page {t.no} needs an original figure')
    boxed = [isinstance(img,dict) and bool(img.get('box')) for img in images]
    if any(boxed) and not all(boxed):
        raise ValueError('Set box on every panel or none')
    boxes=[]
    for i,img in enumerate(images):
        if boxed[i]:
            a,b,c,d=img['box']
        elif len(images)==1:
            a,b,c,d=area
        else:
            gap=.16
            c=(w-gap*(len(images)-1))/len(images)
            a,b,d=x+i*(c+gap),y,h
        if min(c,d)<=0 or a<x-.01 or b<y-.01 or a+c>x+w+.01 or b+d>y+h+.01:
            raise ValueError(f'Page {t.no}: panel {i+1} exceeds allotted figure area {area}')
        for l,r,u,v in boxes:
            if min(a+c,r)-max(a,l)>.01 and min(b+d,v)-max(b,u)>.01:
                raise ValueError(f'Page {t.no}: intersecting panel boxes')
        boxes.append((a,a+c,b,b+d))
        t.picture(img,a,b,c,d)


def point_pairs(spec):
    entries = spec.get('points')
    if not isinstance(entries, list) or not entries or any(
        not isinstance(pair, list) or len(pair) != 2 or
        any(not isinstance(v, str) or not v.strip() for v in pair) for pair in entries
    ):
        raise ValueError('Provide nonempty [heading, body] pairs')
    return entries


def groups(t, spec, x,y,w,h, *, compact):
    entries = point_pairs(spec)
    n = len(entries)
    lead = spec.get('lead', '')
    if lead and compact:
        if not isinstance(lead, str) or not lead.strip():
            raise ValueError('lead must be a short visible sentence')
        size = spec.get('lead_pt', 12.2)
        if not 10.5 <= size <= 16:
            raise ValueError('Use a readable lead')
        height = len(lines(t, lead, w, size, True))*size*1.34/72 + .035
        after = spec.get('lead_after', False)
        t.text('lead', lead, x, y+h-height if after else y, w, height, size, bold=True)
        h -= height + .185
        if not after:
            y += height + .185
    key_pt = spec.get('key_pt',12.5 if compact else 16)
    key_h = key_pt*1.35/72+.025
    pad = .035 if compact else .10
    min_gap = .09 if compact else .18
    for preferred in ([spec['body_pt']] if 'body_pt' in spec else ([10.5,10.25,10] if compact else [14.5,14,13.5])):
        if not (10 if compact else 10.5)<=preferred<=21 or not 12<=key_pt<=22:
            raise ValueError('Choose readable type, or move a secondary control to a continuation')
        heights=[len(lines(t,txt,w,preferred))*preferred*1.34/72+.025 for _,txt in entries]
        free=h-sum(heights)-n*(key_h+pad)
        if free >= min_gap*(n-1):
            break
    else:
        raise ValueError(f'Page {t.no}: shorten explanations, or split at a panel group')
    if any(len(lines(t,title,w,key_pt,True))>1 for title,_ in entries):
        raise ValueError(f'Page {t.no}: shorten a panel heading')
    gap=min(free/max(1,n-1), .56 if compact else .74)
    y += max(0,free-gap*(n-1))*.37
    for j,((title,txt),height) in enumerate(zip(entries,heights)):
        t.text(f'key{j}',title,x,y,w,key_h,key_pt,t.teal,True,center=True)
        t.text(f'body{j}',txt,x,y+key_h+pad,w,height,preferred)
        y+=height+key_h+pad+gap


def present_results(t,p):
    width=p.get('right_width',3.42)
    if not 3.33<=width<=4.02:
        raise ValueError('Use 3.33–4.02 inches for the right column')
    num=p.get('figure')
    if p['layout']=='result' and (not isinstance(num,int) or isinstance(num,bool) or num<1 or
        p.get('section') not in (f'Result {num}',f'Result {num}（续）')):
        raise ValueError('Set figure to a positive integer matching section "Result N" or "Result N（续）"')
    x=13.02-width
    figures(t,p.get('images'),(.24,.82,x-.59,6.13))
    divider(t,x-.20,.94,.012,5.88)
    groups(t,p,x,.955,width,6.12 if p.get("lead") else 5.86,compact=True)


def cover(t,p):
    t.text('section',p.get('section','文献汇报'),.48,.31,6.25,.44,15,t.teal,True,center=True)
    t.text('journal',p.get('journal',''),6.95,.31,5.9,.44,13,t.grey,align='right',center=True)
    pt=p.get('pt',29)
    t.text('title',p['title'],.46,.87,12.45,1.59,pt,bold=True,center=True)
    t.text('subtitle',p['subtitle'],.49,2.49,12.36,.71,p.get('subtitle_pt',20.5),t.teal,True,center=True)
    t.text('authors',p['authors'],.50,3.27,12.32,.99,15.3,center=True)
    if p.get('images'):
        figures(t,p['images'],(.46,4.48,5.8,2.35))
        t.text('topic',p.get('topic',''),6.65,4.62,6.19,.66,17,bold=True,center=True)
        t.text('caption',p.get('caption',''),6.65,5.39,6.19,1.31,14,t.grey,center=True)
    elif p.get('topic'):
        t.text('topic',p['topic'],.50,4.50,12.29,1.75,19,t.teal,True,center=True)


def frontmatter(t,p):
    data=p['columns']
    if len(data)!=2 or any(len(c)!=3 for c in data):
        raise ValueError('Set two [name, role, affiliation] or [heading, subheading, text] columns')
    for j,(a,b,c) in enumerate(data):
        x=.47+j*6.48
        t.text('name'+str(j),a,x,1.03,5.98,.54,19,bold=True,center=True)
        t.text('role'+str(j),b,x,1.68,5.98,.42,14.5,t.teal,True,center=True)
        t.text('detail'+str(j),c,x,2.28,5.98,1.22,14)
    divider(t,6.63,1.1,.011,2.26)
    t.text('topic',p['topic'],.47,3.70,12.25,.52,16.4,t.teal,True,center=True)
    rows=p['rows']
    if not 1<=len(rows)<=4:
        raise ValueError('Use one to four rows')
    dy=2.54/len(rows)
    left=p.get('key_width',3.74)
    for j,(k,v) in enumerate(rows):
        y=4.34+j*dy
        t.text('rowkey'+str(j),k,.47,y,left-.14,dy-.06,14,bold=True,center=True)
        t.text('rowtext'+str(j),v,.47+left,y,12.25-left,dy-.06,14,center=True)
        if j<len(rows)-1:
            divider(t,.47,y+dy-.026,12.25,.006)


def profiles(t, p):
    """Show a sourced journal masthead, publication date, byline and correspondents."""
    if p.get("images") or p.get("rows") or p.get("labels"):
        raise ValueError("Only masthead artwork is supported on a profiles page")
    bio = p["profiles"]
    if not 1 <= len(bio) <= 3:
        raise ValueError("Select one to three corresponding authors")
    if p.get('masthead'):
        if p.get('section'):
            raise ValueError('The masthead occupies the section position')
        pic = t.picture(p['masthead'], .49, .18, 2.55, .70)
        pic.name = 'jc.masthead'
        pic.left = round(.49*t.sx)
    else:
        t.text('section',p.get('section','文献汇报'),.5,.26,5.45,.42,14,bold=True,center=True)
    t.text('journal',p['journal'],6.08,.28,6.74,.48,14,align='right',center=True)
    t.text('title',p['title'],.49,.98,12.38,1.18,p.get('pt',28),bold=True,center=True)
    t.text('subtitle',p['subtitle'],.51,2.24,12.34,.59,p.get('subtitle_pt',19.5),bold=True,center=True)
    t.text('authors',p['authors'],.51,2.97,12.30,1.31,p.get('author_pt',13.8),center=True)
    divider(t,.52,4.45,12.23,.009)
    step=12.67/len(bio)
    for i,(who,role,content) in enumerate(bio):
        x=.52+step*i
        t.text('name'+str(i),who,x,4.68,step-.46,.45,18,bold=True,center=True)
        t.text('role'+str(i),role,x,5.18,step-.45,.39,13.25,bold=True,center=True)
        t.text('detail'+str(i),content,x,5.70,step-.43,1.42,p.get('bio_pt',13.5))
    if len(bio)==2:
        divider(t,6.58,4.79,.01,1.96)


def rationale(t, p):
    """Keep equal rows when they fit, otherwise give longer paragraphs more space."""
    pts = point_pairs(p)
    show_question = 'question' in p or 'topic' in p
    if show_question and not all(isinstance(p.get(k), str) and p[k].strip()
                                 for k in ('topic', 'question')):
        raise ValueError(f'Page {t.no}: provide both topic and question or omit both')
    space = 4.54 if show_question else 5.90
    gap = .16
    sizes = [p['body_pt']] if 'body_pt' in p else [15.4, 15, 14.5, 14]
    for pt in sizes:
        if not isinstance(pt, (float, int)) or isinstance(pt, bool) or not 10.5 <= pt < float('inf'):
            raise ValueError('Use at least 10.5 pt for background text')
        needs = [max(len(lines(t, key, 2.88, 16.6, True)) * 16.6,
                     len(lines(t, body, 9.31, pt)) * pt) * 1.34 / 72 + gap
                 for key, body in pts]
        if sum(needs) <= space:
            break
    else:
        raise ValueError(f'Page {t.no}: background is too tall. Condense repeated context '
                         'or split at a change of question and update evidence pages.')
    row = space / len(pts)
    if max(needs) <= row:
        heights = [row] * len(pts)
    else:
        extra = (space - sum(needs)) / len(pts)
        heights = [need + extra for need in needs]
    y = 1.00
    for i, ((key, body), dy) in enumerate(zip(pts, heights)):
        t.text(f'key{i}', key, .43, y, 2.88, dy-gap, 16.6, t.teal, True, center=True)
        t.text(f'body{i}', body, 3.52, y, 9.31, dy-gap, pt, center=True)
        y += dy
        if i < len(pts)-1:
            divider(t, .43, y-.075, 12.4, .007)
    if show_question:
        divider(t, .45, 5.69, .056, .94)
        t.text('topic', p['topic'], .70, 5.66, 2.54, 1.00, 17, t.teal, True, center=True)
        t.text('question', p['question'], 3.52, 5.61, 9.32, 1.16, 17.5, bold=True, center=True)


def symbol(t, index, kind, box, color, edge=None):
    sh=t.slide.shapes.add_shape({'dot':MSO_SHAPE.OVAL,'line':MSO_SHAPE.RECTANGLE,
            'arrow':MSO_SHAPE.RIGHT_ARROW, 'lozenge':MSO_SHAPE.DIAMOND, 'cap':MSO_SHAPE.ROUNDED_RECTANGLE}[kind],
            *t.rect(*box))
    sh.name='jc.vector.'+str(index)
    sh.fill.solid()
    sh.fill.fore_color.rgb=RGBColor.from_string(color)
    if edge:
        sh.line.color.rgb=RGBColor.from_string(edge)
        sh.line.width=round(.95*12700*t.scale)
    else:
        sh.line.fill.background()
    sh.shadow.inherit=False
    for effect in sh._element.xpath('./p:style/a:effectRef'):
        effect.set('idx','0')
    return sh


def study_route(t,p):
    """Vertical route. Each model, question and comparison share one row."""
    route=p['route']
    if not isinstance(route, list) or not 2 <= len(route) <= 6 or any(
            not isinstance(row,list) or len(row)!=4 or
            any(not isinstance(v,str) or not v.strip() for v in row) for row in route):
        raise ValueError("Use 2–6 [stage, reference, question, comparison] rows")
    if any(k in p for k in ('steps', 'images', 'drawing', 'labels')):
        raise ValueError('Use route on its own')
    pitch = 6.12 / len(route)
    for i,(stage,ref,question,body) in enumerate(route):
        if (len(lines(t, stage, 2.90, 15.6, True)) > 1 or
                len(lines(t, ref, 2.90, 11.8)) > 1 or
                len(lines(t, question, 8.60, 15.3, True)) > 1):
            raise ValueError(f'Page {t.no}: shorten the label or question at stage {i+1}')
        cy = .90 + (i+.5)*pitch
        if i+1 < len(route):
            symbol(t,'link'+str(i),'line',(.694,cy+.218,.015,pitch-.436),'A7B0B4')
        symbol(t,'node'+str(i),'dot',(.475,cy-.227,.454,.454),'F0F2F3','879198')
        t.text('number'+str(i),str(i+1),.488,cy-.19,.422,.38,14,bold=True,align='center',center=True)
        t.text('stage'+str(i),stage,1.20,cy-.383,2.90,.41,15.6,bold=True,center=True)
        t.text('ref'+str(i),ref,1.21,cy+.045,2.9,.326,11.8,center=True)
        pt=p.get('body_pt',13)
        bw=8.60
        bh=len(lines(t,body,bw,pt))*pt*1.34/72+.025
        qh=.338
        if bh+qh+.14>pitch:
            raise ValueError(f'Page {t.no}: shorten stage {i+1} or split by question')
        top = cy - (bh+qh+.04)/2
        t.text('ask'+str(i),question,4.27,top,bw,qh,15.3,bold=True,center=True)
        t.text('stepbody'+str(i),body,4.27,top+qh+.04,bw,bh,pt)


def crop_bounds(spec):
    """Fractional left, top, right, bottom coordinates of the visible source rectangle."""
    box = spec.get("crop", [0, 0, 1, 1])
    if not isinstance(box, (list,tuple)) or len(box)!=4 or any(
            type(v) not in (int,float) or not math.isfinite(v) for v in box):
        raise ValueError("Expected four fractional crop coordinates")
    l, u, r, b = box
    if not (0 <= l < r <= 1 and 0 <= u < b <= 1):
        raise ValueError("Use a positive crop rectangle within the original image")
    return l, u, r, b


def flow_spec(p):
    """Validate the comparison map and bind each picture to its own stage."""
    f = p['flow']
    if not isinstance(f,dict) or any(k in p for k in ('steps','drawing','labels','route','caption','topic')):
        raise ValueError("Use flow with images only, without another study layout")
    def fields(row, n):
        return isinstance(row,list) and len(row)==n and all(isinstance(x,str) and x.strip() for x in row)
    if 'context' in f and not fields(f['context'],2):
        raise ValueError("Context needs a label and a sentence")
    stages, branches = f.get('stages'), f.get('branches')
    if not isinstance(stages,list) or not 2<=len(stages)<=4 or not all(fields(v,2) for v in stages):
        raise ValueError("Use 2–4 [heading, detail] stages")
    if not isinstance(branches,list) or not 1<=len(branches)<=3 or not all(fields(v,3) for v in branches):
        raise ValueError("Use 1–3 [comparison, model, readout] branches")
    weights = f.get('weights',[1]*len(branches))
    if (not isinstance(weights,list) or len(weights)!=len(branches) or
            any(type(x) not in (int,float) or not math.isfinite(x) or x<=0 for x in weights)
            or not math.isfinite(sum(weights)) or min(weights)/sum(weights)<.20):
        raise ValueError("Allow each branch at least 20% of the width")
    images=p.get("images")
    if not isinstance(images,list) or not images:
        raise ValueError("Provide at least one original illustration per stage")
    ids=[]
    for i,im in enumerate(images):
        if not isinstance(im,dict) or not im.get('file'):
            raise ValueError("Use an image object with file for each illustration")
        k=im.get("stage",i+1)
        if type(k) is not int or not 1<=k<=len(stages):
            raise ValueError('Use one-based stage numbers')
        ids.append(k)
        crop_bounds(im)
        if 'box' in im:
            box=im['box']
            if (not isinstance(box,list) or len(box)!=4 or
                any(type(x) not in (int,float) or not math.isfinite(x) for x in box)
                or min(box[2:])<=0):
                raise ValueError("Use [left, top, width, height] in inches")
    if sorted(ids)!=ids or set(ids)!=set(range(1,len(stages)+1)):
        raise ValueError("Give each stage pictures in reading order")
    if any(ids.count(k)>1 and 'box' not in im for k,im in zip(ids,images)):
        raise ValueError("Position all pieces of a composite picture explicitly")
    return stages, branches, weights, ids


def study_flow(t,p):
    """A separate observation, a pictorial path and parallel comparisons."""
    f = p['flow']
    stages, branches, weights, ids = flow_spec(p)
    n = len(stages)
    prefix='flow.'
    def label(key, text, x, y, w, h, pt, bold=False, left=False):
        for size in (pt,pt-1,pt-2):
            rows=lines(t,text,w,size,bold)
            if len(rows)*size*1.34 <= h*72+1 and all(measure(t,r,size,bold)<=w*72 for r in rows):
                return t.text(prefix+key,text,x,y,w,h,size,bold=bold,align='left' if left else 'center',center=True)
        raise ValueError(f'Page {t.no}: shorten {key} or separate the study phases')
    def wire(key,x,y,x2,y2,arrow=False,main=False):
        if x2<x or y2<y:
            raise ValueError("Keep flow pictures separate and ordered")
        c=t.slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,*t.rect(x,y,x2,y2))
        c.name='jc.'+prefix+key
        c.line.color.rgb=RGBColor.from_string('656F75' if main else '87949C')
        c.line.width=Pt((2 if main else 1.35)*t.scale)
        c.shadow.inherit=False
        if arrow:
            end=OxmlElement('a:tailEnd')
            end.set('type','triangle')
            c._element.spPr.get_or_add_ln().append(end)
    if 'context' in f:
        bg=t.slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,*t.rect(.35,.92,12.62,.65))
        bg.name='jc.flow.band'
        bg.fill.solid()
        bg.fill.fore_color.rgb=RGBColor.from_string('F0F2F3')
        bg.line.fill.background()
        bg.shadow.inherit=False
        for effect in bg._element.xpath('./p:style/a:effectRef'):
            effect.set('idx','0')
        topic,obs=f['context']
        label('label',topic,.39,.94,1.56,.60,16,True)
        wire('divider',2.00,1.05,2.00,1.44)
        label('context',obs,2.20,.94,10.54,.60,15.4,left=True)
    top=1.68 if 'context' in f else .92
    stride=12.8/n
    extents=[]
    for i,(title,detail) in enumerate(stages):
        x=.267+i*stride
        parts=[]
        for j,(k,im) in enumerate(zip(ids,p['images'])):
            if k!=i+1:
                continue
            box=im.get('box',[x+.46,top,stride-.92,3.54-top])
            l,u,w,h=box
            if l<x or l+w>x+stride or u<top-.03 or u+h>3.57:
                raise ValueError('Keep each image above its own stage caption')
            shape=t.picture(im,*box)
            shape.name=f'jc.flow.image{j}'
            parts.append(shape)
        if len(parts)>1:
            group=t.slide.shapes.add_group_shape(parts)
            group.name=f'jc.flow.cluster{i}'
        left=min(q.left for q in parts)/t.sx
        right=max(q.left+q.width for q in parts)/t.sx
        cx=(left+right)/2
        extents.append((left,right,cx))
    # Captions follow the artwork, even when a composite is off-centre.
    for i,((title,detail),(left,right,cx)) in enumerate(zip(stages,extents)):
        before = cx-extents[i-1][2] if i else 2*cx-.22
        after = extents[i+1][2]-cx if i+1<n else 2*(40/3-cx)-.22
        width=min(before,after)-.10
        label('head'+str(i),title,cx-width/2,3.61,width,.40,16.4,True)
        label('detail'+str(i),detail,cx-width/2,4.02,width,.38,14.4)
        if i:
            y=(top+3.54)/2
            wire('next'+str(i-1),extents[i-1][1]+.12,y,left-.12,y,True,True)
    start=extents[-1][2]
    widths=[12.95*w/sum(weights) for w in weights]
    centers=[.19+sum(widths[:i])+w/2 for i,w in enumerate(widths)]
    wire('stem',start,4.47,start,4.74)
    wire('fork',min(start,centers[0]),4.74,max(start,centers[-1]),4.74)
    for i,(cx,w,(title,model,body)) in enumerate(zip(centers,widths,branches)):
        wire('edge'+str(i),cx,4.74,cx,5.02,True)
        left=cx-w/2+.12
        label('branch'+str(i),title,left,5.10,w-.24,.48,18.8,True)
        label('model'+str(i),model,left,5.63,w-.24,.42,14.8,True)
        label('body'+str(i),body,left,6.08,w-.24,.94,14.6)


def study(t,p):
    """Compose a native step diagram or scale an original design diagram."""
    if 'flow' in p:
        return study_flow(t,p)
    if 'route' in p:
        return study_route(t,p)
    if p.get('images'):
        figures(t,p['images'],(.34,.96,12.6,5.82))
        return
    steps=p['steps']
    n=len(steps)
    if n not in (2,3,4):
        raise ValueError('Use 2 to 4 steps per native diagram, split by phase, or supply the original figure')
    t.text('topic',p['topic'],.43,.89,12.46,.50,15,t.grey,center=True)
    stride=12.72/n
    for i,(ref,topic,body) in enumerate(steps):
        cx=.30+stride*(i+.5)
        left=cx-stride/2+.10
        width=stride-.20
        if i<n-1:
            symbol(t,'flow'+str(i),'arrow',(cx+1.36,2.68,stride-2.72,.23),'75AAA6')
        t.text('stepref'+str(i),ref,left,1.59,width,.41,13,t.teal,True,'center',True)
        t.text('steptitle'+str(i),topic,left,3.83,width,.54,16.5,bold=True,align='center',center=True)
        t.text('stepbody'+str(i),body,left+.06,4.55,width-.12,1.55,p.get('body_pt',13.3))
        if i<n-1:
            divider(t,cx+stride/2,3.96,.009,1.99)
    for j,entry in enumerate(p.get('drawing',[])):
        i,kind,local,color,*edge=entry
        x,y,w,h=local
        if not (0<=i<n and 0<w and 0<h and -1.345<=x and x+w<=1.345 and 0<=y and y+h<=1.74):
            raise ValueError('Keep each native drawing within its step')
        symbol(t,j,kind,(.30+stride*(i+.5)+x,2.02+y,w,h),color,*edge)
    if not p.get('drawing'):
        raise ValueError("Choose original art or draw a schematic tied to this paper")
    t.text('caption',p['caption'],.54,6.20,12.26,.59,13.4,t.teal,True,'center',True)


def render(t):
    p=t.item
    mode=p['layout']
    if not p.get('source'):
        raise ValueError('Keep the source in the plan for verification')
    if mode=='profiles':
        profiles(t,p)
    elif mode=='literature':
        cover(t,p)
    else:
        header(t,p)
        if mode=='rationale':
            rationale(t,p)
        elif mode=='study':
            study(t,p)
        elif mode in ('result','support'):
            present_results(t,p)
        elif mode in ('authors','context'):
            if p.get('images'):
                raise ValueError('Use an interpretation layout for a diagram')
            frontmatter(t,p)
        elif mode=='interpretation':
            if p.get('images'):
                w=p.get('left_width',5.02)
                if not 3.5<=w<=7.8:
                    raise ValueError('Use 3.5–7.8 inches for the discussion figure column')
                figures(t,p['images'],(.36,.98,w,5.84))
                divider(t,w+.57,1.03,.012,5.70)
                groups(t,p,w+.88,1.02,12.05-w,5.73,compact=False)
            else:
                groups(t,p,.50,1.02,12.25,5.73,compact=False)
        elif mode=='evidence_table':
            if p.get('images'):
                raise ValueError('Use support for scanned tables')
            t.table(p['table'],.94,5.95)
    annotations(t,p)


def check_evidence(plan):
    """Catch missing sources, dangling assignments and unverified reproductions."""
    slides = plan['slides']
    records = plan['evidence']
    if not isinstance(records,list) or not records:
        raise ValueError('evidence must be a non-empty list')
    used=set()
    for row in records:
        ref = row.get('ref')
        if not ref or ref in used or not row.get('source'):
            raise ValueError(f'Give each evidence entry a unique reference and locator: {ref}')
        used.add(ref)
        state=row.get('status')
        if state not in ('verified','text_only','missing'):
            raise ValueError(f'Unknown verification status for {ref}')
        if state!='verified' and not row.get('limitation'):
            raise ValueError(f'Explain what could not be checked for {ref}')
        pages=row.get('pages',[])
        if not pages and not row.get('reason'):
            raise ValueError(f'Assign {ref} or record why it is omitted')
        for i in pages:
            if type(i) is not int or not 1<=i<=len(slides):
                raise ValueError(f'Nonexistent destination for {ref}')
            refs = slides[i-1].get('refs')
            if refs is not None and ref not in refs:
                raise ValueError(f'Page {i} refs do not include {ref}')
        for f in row.get('files',[]):
            if state!='verified' or not any(f in [im.get('file') if isinstance(im,dict) else im
                    for im in slides[i-1].get('images',[])] for i in pages):
                raise ValueError(f'Unverified or misplaced panel {f}')
    for i,p in enumerate(slides,1):
        if 'refs' in p and (not isinstance(p['refs'],list) or set(p['refs']) !=
                {r['ref'] for r in records if i in r.get('pages',[])}):
            raise ValueError(f'Page {i} refs and evidence.pages disagree')
        if p.get('layout') not in ('result','support') and 'flow' not in p:
            continue
        confirmed=[r for r in records if i in r.get('pages',[]) and r['status']=='verified']
        if not confirmed:
            raise ValueError(f'Page {i} needs a verified source in the evidence list')
        linked={f for r in confirmed for f in r.get('files',[])}
        for im in p.get('images',[]):
            f=im['file'] if isinstance(im,dict) else im
            if f not in linked:
                raise ValueError(f'Page {i}: explicitly assign the source of {f} in evidence.files')


# Old plans mixed the talk with bibliographic and timing blocks.
NOTE_META = re.compile(
    r'^(?:原文小节|文献出处|资料定位|完整署名|版权声明|版权说明|图表索引|主讲时间|讲者计时|'
    r'备查索引|(?:图形摘要|追问|备答|讲述时间|图表来源|许可|资料来源)[\t　:：]|'
    r'.*(?:预排.{0,32}第\s*\d+\s*卷|CC BY(?:-NC)?\s+\d|creativecommons\.org/)|'
    r'(?:主讲|备查)[ \t　:：]+(?:第|\d)|(?:Fig(?:ure)?s?\.?|Table)\s*S?\d[^\n　]*[　\t]|'
    r'©|https?://|doi\s*[:：]|.*(?:doi\.org/|10\.\d{4,9}/\S+))', re.I)


def speaker_notes(item):
    """Only spoken content is exported. Locators stay in the source plan."""
    source = str(item.get('source') or '').strip()
    rows = []
    for raw in item.get('notes', '').splitlines():
        text = raw.strip()
        if text and (text == source or NOTE_META.match(text)):
            continue
        if text or (rows and rows[-1]):
            rows.append(text)
    return '\n'.join(rows).strip()


def visible_requirements(item):
    """Page claims are full sentences. Per-image must_show may include short labels."""
    for spec, key in [(item, 'on_slide')] + [
            (im, 'must_show') for im in item.get('images', []) if isinstance(im, dict)]:
        if key not in spec:
            continue
        values = spec[key]
        if (not isinstance(values, list) or not values or
                any(not isinstance(v, str) or not v.strip() for v in values)):
            raise ValueError(f'{key} requires a list of nonempty strings')
        for value in values:
            yield value, key == 'on_slide'


def visible_match(text, value, sentence):
    def normalize(s):
        return re.sub(r'\s+', '', unicodedata.normalize('NFKC', s))
    t, v = normalize(text), normalize(value)
    if sentence:
        # Match complete clauses so a negated result cannot satisfy its positive form.
        return bool(re.search(r'(?:^|[。！？!?；;])' + re.escape(v.rstrip('。！？!?；;')) +
                              r'(?=$|[。！？!?；;])', t))
    for hit in re.finditer(re.escape(v), t):
        a, b = t[:hit.start()], t[hit.end():]
        if v[0].isdigit() and re.search(r'[\d/+−-]$|\d[.,]$', a):
            continue
        if v[-1].isdigit() and re.match(r'[\d/%]|[.,]\d', b):
            continue
        return True
    return False
