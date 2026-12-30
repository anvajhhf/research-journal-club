"""Check editable Journal Club decks without running Office or changing the deck."""
import argparse
import hashlib
import json
import math
import re
import stat
import sys
from pathlib import Path, PureWindowsPath
from zipfile import ZipFile

from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.parts.image import Image

if __package__:
    from . import journal
else:
    import journal


def clean(value):
    return " ".join(str(value or "").split())


def compact(value):
    """Disregard line wrapping and spacing, but keep every numeral, sign and unit."""
    return "".join(str(value).split())


def check_flow(spec, objects, flag, expected):
    """Read back the plotted design, independently of the surrounding talk."""
    try:
        stages,branches,_,ids = journal.flow_spec(spec)
    except ValueError as exc:
        flag('flow_spec',str(exc),True)
        return
    flow=spec['flow']
    art={}
    if 'context' in flow:
        expected['jc.flow.label'],expected['jc.flow.context']=flow['context']
        art.update(band='sp',divider='cxnSp')
    for i,(title,detail) in enumerate(stages):
        expected[f'jc.flow.head{i}']=title
        expected[f'jc.flow.detail{i}']=detail
        if i:
            art[f'next{i-1}']='cxnSp'
    art.update(stem='cxnSp',fork='cxnSp')
    for i,row in enumerate(branches):
        for k,v in zip(('branch','model','body'),row):
            expected[f'jc.flow.{k}{i}']=v
        art[f'edge{i}']='cxnSp'
    for i,img in enumerate(spec['images']):
        name=f'jc.flow.image{i}'
        art[f'image{i}']='pic'
        for q in objects.get(name,[]):
            if tag(q._element)!='pic':
                continue
            l,u,r,b=journal.crop_bounds(img)
            target=(l,u,1-r,1-b)
            crop=(q.crop_left,q.crop_top,q.crop_right,q.crop_bottom)
            if any(abs(a-b)>.000011 for a,b in zip(target,crop)):
                flag('flow_crop',f'第 {i+1} 张插图的裁切范围与原计划不符。',True)
    for key,kind in art.items():
        matches=objects.get('jc.flow.'+key,[])
        if len(matches)!=1 or tag(matches[0]._element)!=kind:
            flag('flow_art',f'设计页缺失或重复了 {key}。',True)
        elif key.startswith(('next','edge')):
            q=matches[0]
            arrow=q._element.xpath('./p:spPr/a:ln/a:tailEnd/@type')
            if (not arrow or arrow[0]=='none' or
                    q._element.xpath('./p:spPr/a:xfrm[@flipH="1" or @flipV="1"]')):
                flag('flow_direction',f'{key} 的箭头缺失或方向不对。',True)
    for name in objects:
        if name.startswith('jc.flow.') and name not in expected and name[8:] not in art:
            flag('flow_extra',f'研究设计图中多出 {name}。', True)


def check_flow_boxes(spec,boxes,flag):
    by_name=dict(boxes)
    for pos,im in enumerate(spec['images']):
        if not isinstance(im,dict):
            continue
        k=im.get('stage',pos+1)
        if type(k) is not int:
            continue
        cap=by_name.get(f'jc.flow.head{k-1}')
        b=by_name.get(f'jc.flow.image{pos}')
        if b and cap and (b[3]>cap[1]+12700 or not cap[0] <= (b[0]+b[2])/2 <= cap[2]):
            flag('flow_pairing',f'第 {pos+1} 张插图和图下说明错位。',True)
    for row,n in [('head','stages'),('branch','branches')]:
        items=[by_name.get(f'jc.flow.{row}{i}') for i in range(len(spec['flow'][n]))]
        if any(a and b and a[0]>=b[0] for a,b in zip(items,items[1:])):
            flag('flow_order','研究设计的图文顺序与原计划不符。',True)


def check_content(spec, objects, flag):
    """Compare native, named shapes instead of looking for a string anywhere on the slide."""
    expected = {}
    families = []
    figure = spec.get("figure")
    strict = spec.get("layout") in ("result", "support") and (
        "points" in spec or "figure" in spec or "table" in spec)
    if strict:
        if spec.get("title"):
            expected["jc.title"] = spec["title"]
    if spec.get("section"):
        expected["jc.section"] = spec["section"]
    mode=spec.get("layout")
    if spec.get("lead"):
        expected["jc.lead"]=spec["lead"]
    if mode in ("profiles", "rationale", "study"):
        for field in ("title","journal","authors","subtitle","topic","question","caption"):
            if spec.get(field):
                expected["jc."+field]=spec[field]
        for family,keys in (("profiles",("name","role","detail")),("steps",("stepref","steptitle","stepbody"))):
            for j,fields in enumerate(spec.get(family,[])):
                for key,content in zip(keys,fields):
                    expected[f"jc.{key}{j}"]=content
        if mode=="study" and "flow" in spec:
            check_flow(spec,objects,flag,expected)
        if mode=="study" and "route" in spec:
            for i,row in enumerate(spec["route"]):
                for k,v in zip(('stage','ref','ask','stepbody'),row):
                    expected[f"jc.{k}{i}"]=v
                expected[f"jc.number{i}"]=str(i+1)
                if len(objects.get(f"jc.vector.node{i}",[])) != 1 or (i and
                        len(objects.get(f"jc.vector.link{i-1}",[])) != 1):
                    flag("route","路线图节点或连接线缺失。",True)
        if mode=="profiles" and spec.get("masthead") and len(objects.get('jc.masthead',[])) != 1:
            flag("missing_masthead","封面缺少期刊原始刊头。",True)
        if mode=="profiles" and any(k.startswith("jc.fig.") or k.startswith("jc.row") for k in objects):
            flag("cover_extras","题名页只使用刊头，不放配图和贡献表。",True)
        if mode=="study" and "drawing" in spec and "route" not in spec:
            expected_parts={f"jc.vector.{i}" for i in range(len(spec["drawing"]))}
            expected_parts.update(f"jc.vector.flow{i}" for i in range(len(spec["steps"])-1))
            actual={k for k in objects if k.startswith("jc.vector.")}
            if expected_parts!=actual or any(len(objects[k])!=1 for k in actual):
                flag("study_art","研究设计示意图与计划的可编辑图元不一致。",True)
    if "points" in spec or strict:
        families.extend(("key", "body"))
        for i, (key, body) in enumerate(spec.get("points", [])):
            expected[f"jc.key{i}"] = key
            expected[f"jc.body{i}"] = body
    if "rows" in spec:
        keys = ("rowkey", "rowtext") if mode in ("authors", "context") else ("key", "body")
        families.extend(keys)
        for j, (heading, text) in enumerate(spec["rows"]):
            expected[f"jc.{keys[0]}{j}"] = heading
            expected[f"jc.{keys[1]}{j}"] = text
    if "labels" in spec or strict:
        families.append("label")
        for i, label in enumerate(spec.get("labels", [])):
            expected[f"jc.label{i}"] = label["text"]
    if "table" in spec:
        expected["jc.table"] = spec["table"]
    if type(figure) is int:
        section = objects.get("jc.section", [])
        if (figure < 1 or len(section) != 1 or not section[0].has_text_frame
                or not re.fullmatch(fr"Result{figure}(?:（续）)?", compact(section[0].text))):
            flag("figure_mismatch", f"页面应标为 Result {figure} 或其续页。", True)
    for name, want in expected.items():
        found = objects.get(name, [])
        if len(found) != 1:
            flag("duplicate_name" if found else "missing_object",
                 f"{name} 应有一个可编辑对象，实际 {len(found)} 个。", True)
            continue
        shape = found[0]
        if name == "jc.table":
            if not shape.has_table:
                flag("table_missing", "需要原生可编辑表格。", True)
                continue
            actual = [[compact(cell.text) for cell in row.cells] for row in shape.table.rows]
            if actual != [[compact(cell) for cell in row] for row in want]:
                flag("table_mismatch", "表格的行列数量、单元格顺序或内容与计划不符。", True)
        elif not shape.has_text_frame or compact(shape.text) != compact(want):
            flag("text_mismatch", f"{name} 不是可编辑文字或内容与计划不符。", True)
    for name in sorted(objects.keys() - expected.keys()):
        field = re.fullmatch(r"jc\.(key|body|label)\d+", name)
        if (field and field[1] in families) or (strict and name == "jc.table"):
            flag("unexpected_object", f"多出计划中没有的对象 {name}。", True)


def check_boxes(boxes, flag):
    """Check all pairs of panels, tables and result text. Labels may overlay figures."""
    for i, (a, (left, top, right, bottom)) in enumerate(boxes):
        for b, (l, t, r, bot) in boxes[:i]:
            dx = min(right, r) - max(left, l)
            dy = min(bottom, bot) - max(top, t)
            if min(dx, dy) > 2 * 12700:
                flag("evidence_overlap", f"{a} 与 {b} 外框相交，请复核遮挡。", min(dx, dy) > 8 * 12700)


def check_panel(image, box, size, number, flag):
    """Check containment, not equality: a fitted picture can leave gutters inside its box."""
    if not isinstance(image, dict) or not image.get("box"):
        return
    frame = image["box"]
    if (not isinstance(frame, (list, tuple)) or len(frame) != 4
            or not all(type(v) in (int, float) and math.isfinite(v) for v in frame)
            or min(frame[2:]) <= 0):
        flag("invalid_image_box", f"第 {number} 张图的计划图框无效。", True)
        return
    if box is None:
        flag("image_position", f"第 {number} 张图的位置无法核实。", True)
        return
    # Use the author's nominal 13⅓ × 7½ inch canvas even on scaled templates.
    sx, sy = size[0] / (40/3), size[1] / 7.5
    x, y, w, h = frame
    left, top, right, bottom = box
    over = max(x*sx - left, y*sy - top, right - (x+w)*sx, bottom - (y+h)*sy)
    if over > 12700 or right <= left or bottom <= top:
        flag("image_position", f"第 {number} 张图未落在对应计划框内，请核对分图顺序和位置。", True)


def cites(expected, text):
    # A literal substring would accept "Fig. 10" or "Fig. 1B" for "Fig. 1".
    return bool(expected and re.search(r"(?<![A-Za-z0-9])" + re.escape(expected) + r"(?![A-Za-z0-9])", text))


def tag(node):
    return node.tag.rsplit("}", 1)[-1]


def point(x, y):
    return x, y


def geometry(shape, parent):
    """Return local outline and a map into slide coordinates, composing nested groups."""
    x, y, w, h = shape.left, shape.top, shape.width, shape.height
    if None in (x, y, w, h):
        return None, parent
    el = shape._element
    transforms = el.xpath("./p:grpSpPr/a:xfrm|./p:spPr/a:xfrm|./p:xfrm")
    xf = transforms[0] if transforms else None
    attrs = xf.attrib if xf is not None else {}
    angle = math.radians(int(attrs.get("rot", 0)) / 60000)
    co, si = math.cos(angle), math.sin(angle)
    fx, fy = (-1 if attrs.get(k) in ("1", "true") else 1 for k in ("flipH", "flipV"))
    origin_x, origin_y = x + w / 2, y + h / 2
    chx, chy, scalex, scaley = x, y, 1, 1
    if tag(el) == "grpSp" and xf is not None:
        off, ext = xf.find(qn("a:chOff")), xf.find(qn("a:chExt"))
        if off is not None and ext is not None:
            chx, chy = int(off.get("x")), int(off.get("y"))
            cw, ch = int(ext.get("cx")), int(ext.get("cy"))
            scalex, scaley = (w / cw if cw else 1), (h / ch if ch else 1)

    def project(px, py):
        dx = fx * ((px - chx) * scalex - w / 2)
        dy = fy * ((py - chy) * scaley - h / 2)
        return parent(origin_x + co * dx - si * dy, origin_y + si * dx + co * dy)

    if tag(el) == "grpSp":
        return None, project
    ends = [(x, y), (x + w, y + h)]
    preset = el.xpath("./p:spPr/a:prstGeom/@prst")
    if preset not in (["line"], ["straightConnector1"]):
        ends.extend([(x, y + h), (x + w, y)])
    px, py = zip(*(project(*v) for v in ends))
    return (min(px), min(py), max(px), max(py)), project


def walk(shapes, transform=point):
    for shape in shapes:
        box, project = geometry(shape, transform)
        if tag(shape._element) == "grpSp":
            yield from walk(shape.shapes, project)
        else:
            yield shape, box


def source_digest(base, item):
    """Only read explicit PNG/JPEG files under the plan, without following links."""
    name = item.get("file") if isinstance(item, dict) else item
    if not isinstance(name, str) or re.search(r'[:*?"<>|\x00-\x1f]', name):
        return None
    rel = PureWindowsPath(name)
    if rel.anchor or rel.suffix.lower() not in (".png", ".jpg", ".jpeg") or str(base).startswith(("\\\\", "//")):
        return None
    if any(p.endswith((".", " ")) or re.fullmatch(r"(?i)(con|prn|aux|nul|com[1-9]|lpt[1-9])(\..*)?", p)
           for p in rel.parts):
        return None
    try:
        for part in rel.parts:
            base = base / part
            st = base.lstat()
            if stat.S_ISLNK(st.st_mode) or getattr(st, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT:
                return None
        if stat.S_ISREG(st.st_mode):
            data = base.read_bytes()
            if data.startswith((b"\x89PNG\r\n\x1a\n", b"\xff\xd8\xff")):
                return hashlib.sha256(data).hexdigest()
    except (OSError, ValueError):
        pass
    return None


def inspect_slide(slide, idx, spec, size, seen, issues, checked, plan_dir, numbered):
    def flag(code, msg, high=False):
        issues.append(dict(slide=idx, severity="high" if high else "warning", code=code, message=msg))

    width, height = size
    layout = slide.name.removeprefix("jc.layout.") if slide.name.startswith("jc.layout.") else ""
    mode = spec.get("layout") or layout
    evidence = mode in ("result", "support")
    images = [spec["masthead"]] if spec.get("masthead") else spec.get("images", [])
    if not isinstance(images, list):
        raise ValueError(f"第 {idx} 页的 images 必须是列表")
    texts, named, signatures, pictures = [], {}, [], []
    objects, boxes, body, annotated = {}, [], [], []
    photos = 0
    column_chars, column_pts = 0, set()
    full_image = False
    root = slide._element
    for tr in root.xpath(".//p:transition"):
        if len(tr) or tr.get("advTm") is not None:
            flag("transition", "有转场效果或自动换页。", True)
            break
    if root.xpath(".//p:timing//p:anim|.//p:timing//p:animMotion|.//p:timing//p:animEffect|"
                  ".//p:timing//p:animRot|.//p:timing//p:animScale|.//p:timing//p:animClr|.//p:timing//p:set"):
        flag("animation", "检测到对象动画。", True)

    for shape, box in walk(slide.shapes):
        el, name = shape._element, shape.name
        kind = tag(el)
        if name.startswith('jc.') and el.xpath('./*/p:cNvPr[@hidden="1" or @hidden="true"]'):
            flag("hidden_object", f"{name} 在放映时不可见。", True)
        objects.setdefault(name, []).append(shape)
        txt = clean(shape.text) if shape.has_text_frame else ""
        if shape.has_table:
            txt = clean(" ".join(c.text for row in shape.table.rows for c in row.cells))
        if layout or spec:
            # Only legacy layout rules. Never infer separators from the paper artwork.
            if ((evidence or mode == "interpretation") and name.startswith("jc.rule.") and box
                    and box[3] - box[1] > height * .50 and box[2] - box[0] < width * .01
                    and width * .20 < box[0] < width * .85):
                flag("figure_text_divider", f"{name} 为图文之间的竖向分隔线，请保留留白并移除该线。", True)
            if name in ("jc.source", "jc.license", "jc.page", "jc.figure") or (
                    name.startswith("jc.rule.") and box and box[1] >= height * .93
                    and box[2]-box[0] > width * .7):
                flag("footer", f"{name} 为多余页脚或右上角图号。", True)
            if txt and any(r.xpath("./a:rPr/a:solidFill/a:srgbClr/@val") != ["000000"]
                           for r in el.xpath(".//a:r[a:t]") if r.xpath("./a:t/text()")):
                flag("font_color", f"{name} 有非黑色或未明确指定为黑色的文字。", True)
            if shape.has_table:
                for cell in shape.table.rows[0].cells:
                    if cell._tc.xpath("./a:tcPr/a:solidFill/a:srgbClr/@val") != ["DFE3E6"]:
                        flag("table_header", "表头需要浅灰底 DFE3E6。", True)
                        break
        if txt and not el.xpath('.//p:cNvPr[@hidden="1" or @hidden="true"]'):
            if shape.has_table:
                body.extend(c.text for row in shape.table.rows for c in row.cells)
            elif re.fullmatch(r"jc\.flow\.(?:context|body\d+|detail\d+)", name):
                body.append(txt)
            elif name.startswith('jc.flow.'):
                annotated.append(txt)
            elif re.fullmatch(r"jc\.(?:body|rowtext|detail|stepbody|label|caption|summary|lead|question)\d*", name):
                body.append(txt)
            elif re.fullmatch(r"jc\.(?:key|rowkey|steptitle)\d+", name):
                annotated.append(txt)
        if evidence and shape.has_text_frame and re.fullmatch(r"jc\.body\d+", name):
            column_chars += len(re.sub(r"\s+", "", shape.text))
            for par in shape.text_frame.paragraphs:
                for run in par.runs:
                    if run.text.strip() and run.font.size is not None:
                        column_pts.add(round(run.font.size.pt * (7.5 * 914400 / height), 2))
        if numbered and name == "jc.page" and txt.lstrip("0") != str(idx):
            flag("page_mismatch", f"页码 {txt!r} 与放映顺序第 {idx} 页不符。", True)
        if txt:
            texts.append(txt)
            if name in ("jc.title", "jc.source"):
                if name in named:
                    flag("duplicate_name", f"重名对象 {name}。")
                named[name] = txt
        if shape.is_placeholder and not txt and kind == "sp":
            continue
        if box is None:
            flag("unknown_bounds", f"{name} 无法解析位置。")
        else:
            l, t, r, b = box
            overflow = max(-l, -t, r - width, b - height)
            if overflow > 1:
                # Decorative bleeds and rotated non-rectangular outlines need a human review.
                precise = kind == "cxnSp" and el.xpath("./p:spPr/a:prstGeom/@prst") in (["line"], ["straightConnector1"])
                flag("out_of_bounds", f"{name} 外框超出页面 {overflow/12700:.2f} pt。",
                     bool(precise or txt or name.startswith("jc.")))
            if kind == "pic" and l <= .01*width and t <= .01*height and r >= .99*width and b >= .99*height:
                full_image = True
            if (kind == "pic" or shape.has_table or name == "jc.lead" or
                    (txt and name.startswith('jc.flow.')) or
                    re.fullmatch(r"jc\.(?:key|body|stage|ref|number|ask|stepbody)\d+", name)):
                boxes.append((name, box))

        assets = []
        for blip in el.xpath(".//a:blip"):
            rid = blip.get(qn("r:embed"))
            if not rid and blip.get(qn("r:link")):
                flag("linked_image", f"{name} 依赖外部图片，未联网读取。")
                continue
            try:
                part = slide.part.related_part(rid)
                blob = part.blob
                if not blob:
                    raise ValueError("空图片")
                key = hashlib.sha256(blob).hexdigest()
                if key not in checked:
                    if not part.content_type.lower().endswith(("wmf", "emf", "svg+xml")):
                        Image.from_blob(blob).size
                    else:
                        flag("vector_image", f"{name} 矢量图请另核对实际渲染。")
                    checked.add(key)
                assets.append(key)
                photos += 1
            except Exception as exc:
                flag("bad_image", f"{name} 图片不可用 {exc}", True)
        if kind == "pic":
            if (evidence or spec.get('flow')) and len(pictures) < len(images):
                check_panel(images[len(pictures)], box, size, len(pictures)+1, flag)
            pictures.append(assets[0] if assets else None)
            if not el.xpath(".//a:blip"):
                flag("bad_image", f"{name} 图片缺少引用。", True)
        signatures.append((kind, txt, box, tuple(assets)))

    if evidence and column_pts:
        if min(column_pts) < 9.99:
            flag("small_body", "结果页右栏正文小于标准宽屏的 10 磅，请删减次要信息或分出续页。", True)
        target = spec.get("body_pt")
        if target is not None and any(abs(value-target) > .02 for value in column_pts):
            flag("body_pt_mismatch", "右栏实际字号与计划不一致。", True)
    check_content(spec, objects, flag)
    if evidence or spec.get('route') or spec.get('flow'):
        check_boxes(boxes, flag)
    if 'flow' in spec and not any(f['slide']==idx and f['code']=='flow_spec' for f in issues):
        check_flow_boxes(spec,boxes,flag)
    if spec.get("lead"):
        lead = dict(boxes).get("jc.lead")
        groups = [b for n, b in boxes if re.fullmatch(r"jc\.(?:key|body)\d+", n)]
        if lead and groups:
            after = spec.get("lead_after", False)
            if any(lead[1] < b[3] if after else lead[3] > b[1] for b in groups):
                flag("lead_position", "整页结论的位置与分图说明的顺序不符。", True)
    if full_image and not texts:
        flag("full_image", "整页图片且无可编辑文字，核实是否为有意展示的原图。")
    key = tuple(signatures)
    if key and (texts or photos):
        if key in seen:
            flag("possible_duplicate", f"文字、图片和位置与第 {seen[key]} 页一致。")
        else:
            seen[key] = idx

    frame = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
    notes = clean(frame.text if frame is not None else "")
    title_shape = slide.shapes.title
    title = named.get("jc.title") or (clean(title_shape.text) if title_shape is not None else "")
    expected_title = clean(spec.get("title"))
    if not title:
        title = expected_title if expected_title and expected_title in texts else (texts[0] if texts else "")
        if title:
            flag("inferred_title", "未使用标题占位符，已按页面文本推定标题。")
    expected_source = clean(spec.get("source"))
    source = expected_source
    if frame is not None and any(journal.NOTE_META.match(line.strip()) or
            (source and clean(line)==source) for line in frame.text.splitlines()):
        flag("notes_metadata","讲稿里夹有文献、计时或图表索引。",True)
    for value, strict in journal.visible_requirements(spec):
        if not any(journal.visible_match(v, value, strict) for v in (body if strict else body + annotated)):
            only_notes = compact(value) in compact(notes)
            flag("notes_only" if only_notes else "missing_visible",
                 ("判断仅见于备注，正文缺少 " if only_notes else "正文未独立呈现 ") + value, True)
    if not title:
        flag("empty_title", "找不到可编辑标题。", bool(expected_title))
    if not notes:
        flag("empty_notes", "原生备注正文为空。", bool(clean(spec.get("notes"))))
    if spec and not source and photos:
        flag("missing_source","计划缺少图源信息。",True)
    for field, value in (("title", title), ("notes", notes)):
        want = clean(journal.speaker_notes(spec) if field == "notes" else spec.get(field))
        same = want == value if field == "notes" else compact(want) == compact(value)
        if want and value and not same:
            flag(field + "_mismatch", f"{field} 与放映顺序中对应的计划不符。", True)
    if spec.get("layout") and spec["layout"] != (layout or slide.slide_layout.name):
        flag("layout_mismatch", "版式标签与计划不同或无法核实。", bool(layout) or evidence)
    matched = 0
    if (layout or evidence) and ("images" in spec or spec.get('layout')=='profiles'):
        if len(pictures) != len(images):
            flag("image_count", f"图片共 {len(pictures)} 张，计划 {len(images)} 张。", True)
        for i, image in enumerate(images if plan_dir is not None else []):
            expected = source_digest(plan_dir, image)
            if not expected:
                flag("image_unchecked", f"第 {i+1} 张图未核对，仅检查计划目录内可读的 PNG/JPEG 相对路径。")
            elif i >= len(pictures) or expected != pictures[i]:
                flag("image_mismatch", f"第 {i+1} 张图缺失或与计划源文件的 SHA-256 不符。", True)
            else:
                matched += 1
    for s in texts + [notes]:
        if re.search(r"(?i)\b(?:lorem ipsum|todo|tbd|x{4,}|click to (?:add|edit))\b|单击此处添加|待填[写入]|插入图片位置", s):
            flag("placeholder", f"疑似遗留占位文字 {s[:70]}")
    return dict(slide=idx, part=str(slide.part.partname), title=title, notes_chars=len(notes),
                source=source, images=photos, images_matched=matched, layout=layout or slide.slide_layout.name,
                right_body_chars=column_chars, right_body_pt=sorted(column_pts))


def audit(path, plan=None, *, plan_dir=None):
    with ZipFile(path) as z:
        bad = z.testzip()
        if bad:
            raise ValueError(f"包内文件损坏 {bad}")
    deck = Presentation(path)
    specs = plan["slides"] if plan is not None else []
    if not isinstance(specs, list) or not all(isinstance(s, dict) for s in specs):
        raise ValueError("计划的 slides 必须是对象列表")
    issues, seen, checked = [], {}, set()
    if not len(deck.slides) or (plan is not None and len(specs) != len(deck.slides)):
        issues.append(dict(slide=None, severity="high", code="slide_count", message="无幻灯片或与计划页数不符。"))
    numbered = all(s.name.startswith("jc.layout.") for s in deck.slides)
    pages = [inspect_slide(s, i, specs[i-1] if i <= len(specs) else {},
                           (deck.slide_width, deck.slide_height), seen, issues, checked, plan_dir, numbered)
             for i, s in enumerate(deck.slides, 1)]
    return dict(slides=pages, findings=issues, slide_count=len(pages),
                high_count=sum(f["severity"] == "high" for f in issues),
                warning_count=sum(f["severity"] == "warning" for f in issues),
                unchecked=["自动检查只核对已声明的可见句子与读数，证据取舍、含义及未声明的结论须人工复读", "实际渲染、字形替换、文字溢出和遮挡", "图中文字、坐标与图例完整性",
                           "原文、结论与统计口径是否一致", "母版继承效果与放映设备兼容性"])


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("deck", type=Path)
    parser.add_argument("--plan", type=Path)
    parser.add_argument("--out", type=Path)
    args = parser.parse_args()
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    if args.out and args.out.resolve() in {p.resolve() for p in (args.deck, args.plan) if p}:
        parser.error("--out 不能覆盖输入文件")
    try:
        spec = json.loads(args.plan.read_text(encoding="utf-8-sig")) if args.plan else None
        report = audit(args.deck, spec, plan_dir=args.plan.resolve().parent if args.plan else None)
    except Exception as exc:
        report = dict(high_count=1, findings=[dict(slide=None, severity="high", code="read_error",
                                                   message=f"{type(exc).__name__} {exc}")])
    data = json.dumps(report, ensure_ascii=False, indent=2)
    if args.out:
        args.out.parent.mkdir(parents=True, exist_ok=True)
        args.out.write_text(data + "\n", encoding="utf-8")
    print(data)
    return int(report["high_count"] > 0)


if __name__ == "__main__":
    sys.exit(main())
