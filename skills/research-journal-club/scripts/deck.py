"""Author a journal club talk from an evidence-checked JSON plan (Python 3.10+)."""
from __future__ import annotations
import argparse
from io import BytesIO
import json
import os
from pathlib import Path
import re
import tempfile
import unicodedata

if __package__:
    from . import journal
else:
    import journal

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Inches, Pt


def col(code):
    return RGBColor.from_string(code.lstrip('#'))


def units(text):
    return sum(1 if unicodedata.east_asian_width(c) in 'WF' else
               .31 if c in ' .il,I:;|' else .66 if c.isupper() else .55 for c in text)


def wrap(text, capacity):
    result = []
    for line in text.split('\n'):
        run = ''
        for word in re.findall(journal.STAT + r"[A-Za-z0-9\u00c0-\u024f]+(?:[./\-][A-Za-z0-9]+)*|.", line):
            if run and units(run+word) > capacity and word not in '，。！？％）】、；：.,;:!?':
                # Carry an opening bracket with its comparison, e.g. （HR 0.85）.
                line_end = run.rstrip()
                if len(line_end) > 1 and line_end[-1] in '（“(【':
                    run, line_end = line_end[-1], line_end[:-1]
                else:
                    run = ''
                if line_end:
                    result.append(line_end.rstrip())
            run += word if run else word.lstrip()
        result.append(run.rstrip())
    return result


class Talk:
    def __init__(self, plan, base):
        self.plan, self.base = plan, base
        self.prs = Presentation(str(base / plan['template'])) if plan.get('template') else Presentation()
        if not plan.get('template'):
            self.prs.slide_width, self.prs.slide_height = Inches(40/3), Inches(7.5)
        if self.prs.slides:
            raise ValueError('Use a zero-slide copy of the template retaining its masters, or edit the existing deck separately.')
        blank = min(self.prs.slide_layouts, key=lambda layout: len([p for p in layout.placeholders
                if p.placeholder_format.idx < 10]))
        self.blank = self.prs.slide_layouts[plan['blank_index']] if 'blank_index' in plan else blank
        self.sx = self.prs.slide_width / (40/3)
        self.sy = self.prs.slide_height / 7.5
        if abs(self.sx/self.sy-1) > .035:
            raise ValueError('Built-in compositions require wide 16:9 slides. Keep the source size and adapt positions for other aspect ratios.')
        self.scale = self.sy / Inches(1)
        self.font = plan.get('font', 'Microsoft YaHei')
        self.ink = self.teal = self.grey = '000000'
        self.prs.core_properties.author = plan.get('author', 'Journal Club')
        self.prs.core_properties.title = plan['slides'][0]['title'].replace('\n',' ')
        self.prs.core_properties.subject = plan.get('paper','')
        self.prs.core_properties.comments = ''
        self.assets = {}

    def rect(self, x, y, w, h):
        return round(x*self.sx),round(y*self.sy),round(w*self.sx),round(h*self.sy)

    def text(self, name, text, x, y, w, h, pt, ink=None, bold=False, align='left', center=False):
        if not text:
            return
        sh = self.slide.shapes.add_textbox(*self.rect(x,y,w,h))
        sh.name = 'jc.' + name
        tf = sh.text_frame
        tf.margin_top = tf.margin_bottom = tf.margin_left = tf.margin_right = 0
        modern = self.item["layout"] in journal.FORMATS
        tf.word_wrap = not modern
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE if center else MSO_ANCHOR.TOP
        spacing = 1.34 if modern else 1.32
        if modern:
            lines = journal.lines(self,text,w,pt,bold)
            too_long = (max(journal.measure(self,row,pt,bold) for row in lines)>w*72+.5
                        or len(lines)*pt*spacing>h*72+1.6)
        else:
            lines = wrap(text, w*72/(pt*1.04))
            too_long = ((len(lines)-1)*pt*1.32+pt*1.08 > h*72+2 or max(map(units,lines))*pt > w*72+3)
        if too_long:
            raise ValueError(f'Page {self.no}, {name} may overflow. Shorten or split {lines}')
        p = tf.paragraphs[0]
        p.space_before = p.space_after = Pt(0)
        p.line_spacing = Pt(pt*spacing*self.scale)
        p.alignment = {'left':PP_ALIGN.LEFT,'center':PP_ALIGN.CENTER,'right':PP_ALIGN.RIGHT}[align]
        for i, line in enumerate(lines):
            if i:
                p.add_line_break()
            r = p.add_run()
            r.text = line
            r.font.name = self.font
            r.font.size = Pt(pt*self.scale)
            r.font.bold = bold
            r.font.color.rgb = col(self.ink)
            props = r._r.get_or_add_rPr()
            props.set('lang','zh-CN')
            for key in ('ea','cs'):
                props.append(parse_xml(f'<a:{key} {nsdecls("a")}/>'))
                props[-1].set('typeface', self.font)
        return sh

    def picture(self, spec, x, y, w, h):
        spec = {'file':spec} if isinstance(spec,str) else spec
        file = (self.base / spec['file']).resolve()
        if file not in self.assets:
            with Image.open(file) as im:
                a,b = im.size
                if im.format not in ('JPEG','PNG'):
                    buf=BytesIO()
                    im.convert('RGB').save(buf,'PNG')
                    data=buf.getvalue()
                else:
                    data=file.read_bytes()
            self.assets[file] = (a,b,data)
        a,b,data = self.assets[file]
        if self.item.get("layout")=="study" and "flow" in self.item:
            left, top, right, bottom = journal.crop_bounds(spec)
        else:
            left, top, right, bottom = 0, 0, 1, 1
        a, b = a*(right-left), b*(bottom-top)
        factor = min(w/a,h/b)
        ww,hh = a*factor,b*factor
        dx = (w-ww)/2
        dy = (h-hh)/2
        if self.item['layout'] in ('focus','model','background') and abs(dy-.15)<.11:
            dy=min(.15,h-hh)
        pic = self.slide.shapes.add_picture(BytesIO(data), *self.rect(x+(dx if dx>.115 or self.item["layout"] in journal.FORMATS else 0),y+dy,ww,hh))
        if 'flow' in self.item and 'crop' in spec:
            pic.crop_left, pic.crop_top = left, top
            pic.crop_right, pic.crop_bottom = 1-right, 1-bottom
        pic.name = 'jc.fig.' + file.stem
        pic._element.nvPicPr.cNvPr.set('descr',spec.get('alt') or file.stem)
        if a/ww < 95:
            print('Check source resolution:',self.no,file.name)
        return pic

    def page(self, n, item):
        self.item, self.no = item,n
        self.slide = self.prs.slides.add_slide(self.blank)
        s = self.slide
        for placeholder in list(s.placeholders):
            node=placeholder._element
            node.getparent().remove(node)
        typ = item['layout']
        s.name = 'jc.layout.'+typ
        notes = journal.speaker_notes(item)
        if not notes.strip():
            raise ValueError(f'Page {n} needs real speaker notes')
        s.notes_slide.notes_text_frame.text = notes
        if typ in journal.FORMATS:
            return journal.render(self)
        t = self.text
        title = item['title']
        source = item.get('source','')
        images = item.get('images',[])
        if images and not source:
            raise ValueError(f'Page {n} needs a source label')
        label = item.get('section','')
        if typ == 'cover':
            if len(images)>1:
                raise ValueError("Cover supports at most one image")
            t('section',label,.68,.48,11.95,.41,15,self.teal,True)
            t('title',title,.68,1.12,12.04,1.5,item.get('pt',35),bold=True)
            t('subtitle',item.get('subtitle',''),.68,2.72,11.96,.84,18,self.grey)
            if images:
                self.picture(images[0],.68,3.64,12.03,2.79)
            else:
                t('question',item.get('question',''),.68,4.28,11.97,1.68,26,self.teal,True)
            return
        t('section',label,.63,.29,7.2,.33,13,self.teal,True)
        t('title',title,.63,.78,12.14,.76,item.get('pt',28),bold=True)
        summary = item.get('summary','')
        if summary:
            t('summary',summary,.63,6.05,12.07,.68,item.get('summary_pt',19),self.teal,True,center=True)
        top, bottom = 1.72, 5.91 if summary else 6.62
        height = bottom-top
        if typ in ('hero','pair','panels'):
            if not images:
                raise ValueError('An evidence slide requires images')
            weights=item.get('weights',[1]*len(images))
            if len(weights)!=len(images) or min(weights)<=0:
                raise ValueError('Set one positive width weight per panel')
            gap=.31
            x=.63
            for j,(im,wt) in enumerate(zip(images,weights)):
                w=(12.06-gap*(len(images)-1))*wt/sum(weights)
                cap=im.get('caption','') if isinstance(im,dict) else ''
                t(f'caption{j}',cap,x,top,w,.44,16,self.grey,True,'center')
                offset=.54 if cap else 0
                self.picture(im,x,top+offset,w,height-offset)
                x+=gap+w
        elif typ in ('focus','model','background'):
            left=item.get('figure_width',7.5)
            if len(images)!=1 or not 3.1<=left<=8.7:
                raise ValueError('Use one image with figure_width between 3.1 and 8.7')
            self.picture(images[0],.63,top,left,height)
            self.facts(item['points'],.63+left+.49,top+.05,11.54-left,height-.10)
        elif typ in ('question','closing','discussion','design','appendix'):
            if images:
                raise ValueError("Use a figure layout for images")
            self.rows(item['rows'],top,height)
        elif typ=='table':
            if images:
                raise ValueError("Use a separate layout for images")
            self.table(item['table'],top,height)
        else:
            raise ValueError(f'Unknown layout {typ}')
        for k,m in enumerate(item.get('labels',[])):
            t(f'label{k}',m['text'],*m['box'],m.get('pt',16),m.get('color',self.teal),True)

    def facts(self, items,x,y,w,h):
        n=len(items)
        if not 1<=n<=3:
            raise ValueError('Use one to three short points')
        for i,(heading,body) in enumerate(items):
            top=y+i*h/n
            self.text(f'key{i}',heading,x,top+.1,w,.50,18,self.teal,True)
            self.text(f'body{i}',body,x,top+.68,w,h/n-.72,self.item.get('body_pt',18),self.ink)

    def rows(self,items,y,h):
        if not 1<=len(items)<=4:
            raise ValueError('Split long discussions or use table')
        rh=h/len(items)
        for i,(key,body) in enumerate(items):
            self.text(f'key{i}',key,.63,y+i*rh,2.73,rh-.05,19,self.teal,True,center=True)
            self.text(f'body{i}',body,3.54,y+i*rh,9.05,rh-.05,self.item.get('body_pt',20),center=True)

    def table(self,rows,y,h):
        if not rows or any(len(row)!=len(rows[0]) for row in rows):
            raise ValueError('Use a rectangular table')
        shape=self.slide.shapes.add_table(len(rows),len(rows[0]),*self.rect(.63,y+.06,12.06,h-.12))
        shape.name='jc.table'
        obj=shape.table
        widths=self.item.get('weights',[1]*len(rows[0]))
        if len(widths)!=len(rows[0]) or min(widths)<=0:
            raise ValueError('Invalid column widths')
        for j,z in enumerate(widths):
            obj.columns[j].width=round(self.sx*12.06*z/sum(widths))
        for i,row in enumerate(rows):
            for j,value in enumerate(row):
                cell=obj.cell(i,j)
                cell.fill.solid()
                cell.fill.fore_color.rgb=col('DFE3E6' if not i else ('FFFFFF' if i%2 else 'F4F5F6'))
                cell.vertical_anchor=MSO_ANCHOR.MIDDLE
                cell.text=str(value)
                for p in cell.text_frame.paragraphs:
                    p.alignment = PP_ALIGN.CENTER
                    for r in p.runs:
                        r.font.name=self.font
                        r.font.size=Pt(self.item.get('body_pt',17)*self.scale)
                        r.font.bold=not i or not j
                        r.font.color.rgb=col(self.ink)


def build(plan_file,output):
    plan=json.loads(plan_file.read_text(encoding='utf-8-sig'))
    if not plan.get('slides'):
        raise ValueError('No slides in plan')
    if plan.get('evidence') is not None:
        journal.check_evidence(plan)
    talk=Talk(plan,plan_file.resolve().parent)
    for i,item in enumerate(plan['slides'],1):
        talk.page(i,item)
    output.parent.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(dir=output.parent) as td:
        candidate=Path(td)/'talk.pptx'
        talk.prs.save(candidate)
        check=Presentation(candidate)
        if len(check.slides)!=len(plan['slides']):
            raise RuntimeError('Slide count changed')
        for i,(s,expected) in enumerate(zip(check.slides,plan['slides']),1):
            if not s.has_notes_slide or s.notes_slide.notes_text_frame.text.strip()!=journal.speaker_notes(expected):
                raise RuntimeError(f'Notes mismatch on {i}')
        os.replace(candidate,output)
    print(output.name,len(plan['slides']),'slides;',len(talk.assets),'unique images')


if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('plan',type=Path)
    cli.add_argument('output',type=Path)
    cli.add_argument('--replace',action='store_true',help='Allow updating a generated draft, never an input template.')
    args=cli.parse_args()
    if args.output.suffix.lower()!='.pptx':
        cli.error('Need a .pptx output')
    if args.output.exists() and not args.replace:
        cli.error('Choose a new filename or --replace a generated draft.')
    template=json.loads(args.plan.read_text(encoding='utf-8-sig')).get('template')
    if template and (args.plan.parent/template).resolve()==args.output.resolve():
        cli.error('Input template and output must differ')
    build(args.plan,args.output)
