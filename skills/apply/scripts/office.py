"""career-docs office tool: map, build, props, scan and text for .docx and .pptx files.

Run with:  python -X utf8 office.py <command> ...

  map   <file> [--json]                 List every block with its address.
  build <master> <out> <plan.json> [--overwrite] [--force]
                                        Copy <master> to <out> and apply the plan.
                                        <master> itself is never written unless it
                                        is also <out> and --overwrite is given; any
                                        file about to be overwritten is first copied
                                        to a backup/ folder next to it. A build
                                        result edited by hand since the last build
                                        is not overwritten without --force.
  props <file> [--title T] [--author A] [--subject S] [--keywords K] [--comments C]
                                        Set document properties (backup first).
                                        The comments ("description") field is
                                        emptied unless --comments is given.
  scan  <file> <word> [<word> ...]      Find words anywhere in the file: body,
                                        tables, text boxes, headers, notes,
                                        properties.
  text  <file>                          Print all text, one paragraph per line.
  render <pdf> <folder> [--dpi 110]     One PNG per page (needs pymupdf).
  count <answers.md>                    Count characters per section of a
                                        markdown answer sheet (with and without
                                        spaces, bytes).

Addresses (from `map`):
  docx  "12"                body element 12 (a paragraph or a table)
        "12/r0c1/p0"        table at 12, row 0, cell 1, paragraph 0
  pptx  "s3"                slide 3 (1-based)
        "s3/#12/p0"         slide 3, shape id 12, paragraph 0
        "s3/#7/r1c0/p0"     slide 3, table shape id 7, row 1, cell 0, paragraph 0

Plan (JSON).  Every address refers to the file as `map` showed it BEFORE the
build: all addresses are resolved first, then the ops run in order.

  {"ops": [
    {"op": "delete",  "from": "20", "to": "27", "expect": "text in 20"},
    {"op": "move",    "from": "30", "to": "35", "before": "12"},   # or "end"
    {"op": "replace", "at": "14", "old": "old words", "new": "new words"},
    {"op": "replace", "at": "14", "old": null, "new": "whole new paragraph"},
    {"op": "insert_after", "at": "14", "like": "14", "lines": ["line 1", "line 2"]},
    {"op": "remove",  "at": "12/r0c1/p1"},           # one paragraph (also pptx)
    {"op": "keep",    "from": "12", "to": "18"}       # docx: keep on one page
  ]}
  pptx: delete {"slides": [3, 4]}; move {"slide": 5, "before": 2} ("before": "end").
  "expect" (optional, any op) must be contained in the text at "from"/"at".
"""

from __future__ import annotations

import copy
import datetime as _dt
import html
import json
import re
import shutil
import sys
import hashlib
import zipfile
from pathlib import Path

from lxml import etree

try:
    import docx  # python-docx
    from docx.text.paragraph import Paragraph
    from docx.oxml.ns import qn as wqn
    import pptx  # python-pptx
    from pptx.oxml.ns import qn as pqn
except ImportError:  # pragma: no cover
    print("python-docx와 python-pptx가 필요합니다. 설치: python -m pip install --user python-docx python-pptx")
    sys.exit(3)

XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = {"r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
BUILT_RECORD = ".career-docs-built.json"


class PlanError(Exception):
    pass


def fail(msg: str, code: int = 1):
    print(f"오류: {msg}")
    sys.exit(code)


def kind_of(path: Path) -> str:
    ext = path.suffix.lower()
    if ext == ".docx":
        return "docx"
    if ext == ".pptx":
        return "pptx"
    fail(f"docx와 pptx만 다룹니다: {path.name}")


def lock_files(path: Path) -> list[Path]:
    name = path.name
    cands = {path.parent / ("~$" + name), path.parent / ("~$" + name[2:])}
    return [c for c in cands if c.exists()]


def file_hash(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def read_built(path: Path):
    rec = path.parent / BUILT_RECORD
    if not rec.exists():
        return None
    try:
        return json.loads(rec.read_text(encoding="utf-8")).get(path.name)
    except (ValueError, OSError):
        return None


def write_built(path: Path):
    rec = path.parent / BUILT_RECORD
    data = {}
    if rec.exists():
        try:
            data = json.loads(rec.read_text(encoding="utf-8"))
        except ValueError:
            data = {}
    data[path.name] = file_hash(path)
    rec.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8", newline="\n")


def backup(path: Path) -> Path:
    bdir = path.parent / "backup"
    bdir.mkdir(exist_ok=True)
    stamp = _dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    dest = bdir / f"{path.stem}_{stamp}{path.suffix}"
    shutil.copy2(path, dest)
    return dest


# ---------------------------------------------------------------- text nodes

def in_fallback(el) -> bool:
    return any(a.tag.endswith("}Fallback") for a in el.iterancestors())


def docx_text_nodes(el):
    return el.xpath(".//w:t[not(ancestor::w:txbxContent)]")


def pptx_text_nodes(el):
    return el.xpath(".//a:t")


def node_text(nodes) -> str:
    return "".join(n.text or "" for n in nodes)


def fill_empty(p, text: str, ns: str):
    """Put text into a paragraph that has no text yet (an empty form cell).
    The new run takes the paragraph mark's formatting, so it looks like the cell."""
    r = p.makeelement(f"{{{ns}}}r", {})
    if ns == W_NS:
        mark = p.find(f"{{{ns}}}pPr/{{{ns}}}rPr")
    else:
        mark = p.find(f"{{{ns}}}endParaRPr")
    if mark is not None:
        rpr = copy.deepcopy(mark)
        rpr.tag = f"{{{ns}}}rPr"
        r.append(rpr)
    t = r.makeelement(f"{{{ns}}}t", {})
    t.text = text
    if ns == W_NS:
        t.set(XML_SPACE, "preserve")
    r.append(t)
    end = p.find(f"{{{ns}}}endParaRPr")
    if end is not None:
        end.addprevious(r)
    else:
        p.append(r)


def replace_in_nodes(nodes, old, new, is_docx: bool):
    texts = [n.text or "" for n in nodes]
    full = "".join(texts)
    if old is None:  # whole paragraph
        if not nodes:
            raise PlanError("글자가 없는 문단입니다")
        start, end = 0, len(full)
    else:
        if old == "":
            raise PlanError("old가 비어 있습니다")
        count = full.count(old)
        if count != 1:
            raise PlanError(f"바꿀 글자가 문단에 {count}번 있습니다(1번이어야 함): {old!r} / 문단: {full!r}")
        start = full.index(old)
        end = start + len(old)
    pos, first = 0, True
    for n, t in zip(nodes, texts):
        s, e = pos, pos + len(t)
        pos = e
        if old is None:
            a, b = 0, len(t)
        else:
            if e <= start or s >= end:
                continue
            a, b = max(start, s) - s, min(end, e) - s
        if first:
            n.text = t[:a] + new + t[b:]
            first = False
        else:
            n.text = t[:a] + t[b:]
        if is_docx:
            n.set(XML_SPACE, "preserve")


# ---------------------------------------------------------------- docx

def docx_body_children(d):
    body = d.element.body
    return [c for c in body.iterchildren() if c.tag != wqn("w:sectPr")]


def docx_cell_paragraphs(tbl):
    """Yield (address suffix, paragraph element) for paragraphs directly in cells."""
    for r, tr in enumerate(tbl.findall(wqn("w:tr"))):
        for c, tc in enumerate(tr.findall(wqn("w:tc"))):
            for p_i, p in enumerate(tc.findall(wqn("w:p"))):
                yield f"r{r}c{c}/p{p_i}", p


def docx_style(p) -> str:
    st = p.find(f"{wqn('w:pPr')}/{wqn('w:pStyle')}")
    return st.get(wqn("w:val")) if st is not None else ""


def docx_map(path: Path):
    d = docx.Document(str(path))
    rows, warns = [], []
    for i, el in enumerate(docx_body_children(d)):
        tag = el.tag.split("}")[1]
        if tag == "p":
            txt = node_text(docx_text_nodes(el))
            flags = []
            boxes = el.xpath(".//w:txbxContent")
            if boxes:
                flags.append("글상자")
                inner = " / ".join(node_text(b.findall(".//" + wqn("w:t"))) for b in boxes[:1])
                txt = (txt + " " if txt else "") + f"[글상자: {inner}]"
            if el.xpath(".//w:br[@w:type='page']") or el.xpath("./w:pPr/w:pageBreakBefore"):
                flags.append("쪽 나눔")
            if el.xpath("./w:pPr/w:sectPr"):
                flags.append("구역 나눔")
            if el.xpath(".//w:drawing") and "글상자" not in flags:
                flags.append("그림")
            rows.append({"addr": str(i), "kind": "문단", "style": docx_style(el), "text": txt, "flags": flags})
        elif tag == "tbl":
            trs = el.findall(wqn("w:tr"))
            ncol = max((len(tr.findall(wqn("w:tc"))) for tr in trs), default=0)
            flags = ["중첩 표"] if el.xpath(".//w:tc//w:tbl") else []
            rows.append({"addr": str(i), "kind": f"표 {len(trs)}x{ncol}", "style": "", "text": "", "flags": flags})
            for suf, p in docx_cell_paragraphs(el):
                txt = node_text(docx_text_nodes(p))
                if txt.strip():
                    rows.append({"addr": f"{i}/{suf}", "kind": "칸 문단", "style": docx_style(p), "text": txt, "flags": []})
                elif suf.endswith("/p0") and len(p.getparent().findall(wqn("w:p"))) == 1:
                    # an empty cell: in a form, this is where an answer goes
                    rows.append({"addr": f"{i}/{suf}", "kind": "칸 문단", "style": docx_style(p), "text": "", "flags": ["빈 칸"]})
        else:
            txt = node_text(docx_text_nodes(el))
            rows.append({"addr": str(i), "kind": tag, "style": "", "text": txt, "flags": ["편집 안 됨"]})
    n_txbx = len([b for b in d.element.body.iter(wqn("w:txbxContent")) if not in_fallback(b)])
    if n_txbx:
        warns.append(f"글상자 {n_txbx}개. 글상자 안 글자는 이 도구로 고치지 못하니 Word에서 직접 고칩니다.")
    if any(r["kind"] == "sdt" for r in rows):
        warns.append("콘텐츠 컨트롤(sdt)이 있습니다. 그 안은 이 도구로 고치지 못합니다.")
    hf = []
    for s_i, sec in enumerate(d.sections):
        for label, part in (("머리글", sec.header), ("바닥글", sec.footer)):
            try:
                t = " / ".join(p.text for p in part.paragraphs if p.text.strip())
            except Exception:
                t = ""
            if t:
                hf.append(f"구역 {s_i} {label}: {t}")
    return {"file": str(path), "type": "docx", "blocks": rows, "headers_footers": hf, "warnings": warns}


def docx_resolve(children, addr: str):
    parts = addr.split("/")
    try:
        el = children[int(parts[0])]
    except (ValueError, IndexError):
        raise PlanError(f"주소가 없습니다: {addr}")
    if len(parts) == 1:
        return el
    if el.tag != wqn("w:tbl") or len(parts) != 3:
        raise PlanError(f"표 칸 주소는 '번호/r행c칸/p문단' 꼴입니다: {addr}")
    m = re.fullmatch(r"r(\d+)c(\d+)", parts[1])
    pm = re.fullmatch(r"p(\d+)", parts[2])
    if not m or not pm:
        raise PlanError(f"표 칸 주소를 읽지 못했습니다: {addr}")
    try:
        tr = el.findall(wqn("w:tr"))[int(m.group(1))]
        tc = tr.findall(wqn("w:tc"))[int(m.group(2))]
        return tc.findall(wqn("w:p"))[int(pm.group(1))]
    except IndexError:
        raise PlanError(f"표 칸 주소가 없습니다: {addr}")


def _rpr_key(run, rpr_tag):
    rpr = run.find(rpr_tag)
    return etree.tostring(rpr) if rpr is not None else b""


def new_paragraph(like, text: str, ns: str):
    """Copy paragraph `like` with new text. Formatting comes from like's runs:
    when like is shaped "label: body" with the label in its own format (bold
    label), a new line with a colon keeps that split; otherwise the whole line
    takes the format of the run holding most of like's text."""
    r_tag, t_tag, rpr_tag = f"{{{ns}}}r", f"{{{ns}}}t", f"{{{ns}}}rPr"
    keep_tags = {f"{{{ns}}}pPr", f"{{{ns}}}endParaRPr"}
    p = copy.deepcopy(like)
    runs = [r for r in p.iter(r_tag) if r.find(t_tag) is not None and not any(f"{{{NS_R['r']}}}embed" in e.attrib for e in r.iter())]
    texts = ["".join(t.text or "" for t in r.iter(t_tag)) for r in runs]
    body_run = max(zip(runs, texts), key=lambda x: len(x[1]))[0] if runs else None
    label_run = None
    full = "".join(texts)
    colon = min([i for i in (full.find(":"), full.find("：")) if i >= 0], default=-1)
    if runs and colon >= 0 and len(texts[0]) >= colon and runs[0] is not body_run \
            and _rpr_key(runs[0], rpr_tag) != _rpr_key(body_run, rpr_tag):
        label_run = runs[0]

    def make_run(src, txt):
        r = p.makeelement(r_tag, {})
        if src is not None and src.find(rpr_tag) is not None:
            r.append(copy.deepcopy(src.find(rpr_tag)))
        t = r.makeelement(t_tag, {})
        t.text = txt
        if ns == W_NS:
            t.set(XML_SPACE, "preserve")
        r.append(t)
        return r

    for child in list(p):
        if child.tag in keep_tags:
            if child.tag == f"{{{ns}}}pPr":
                for sect in child.findall(f"{{{ns}}}sectPr"):
                    child.remove(sect)
            continue
        p.remove(child)
    new_runs = []
    c2 = min([i for i in (text.find(":"), text.find("：")) if i >= 0], default=-1)
    if label_run is not None and c2 >= 0:
        cut = c2 + 1
        if text[cut:cut + 1] == " ":
            cut += 1
        new_runs = [make_run(label_run, text[:cut]), make_run(body_run, text[cut:])]
    else:
        new_runs = [make_run(body_run, text)]
    end = p.find(f"{{{ns}}}endParaRPr")
    for r in new_runs:
        if end is not None:
            end.addprevious(r)
        else:
            p.append(r)
    return p


def remove_paragraph(p, p_tag):
    """Remove a paragraph. A table cell or text frame must keep one paragraph,
    so the last one is emptied instead of removed."""
    parent = p.getparent()
    if parent is None:
        raise PlanError("이미 지운 문단입니다")
    siblings = [c for c in parent if c.tag == p_tag]
    in_box = not parent.tag.endswith("}body")
    if in_box and len(siblings) == 1:
        for t in list(p.iter()):
            if t.tag.endswith("}t"):
                t.text = ""
        return
    parent.remove(p)


def docx_range(children, a: str, b: str):
    if "/" in a or "/" in b:
        raise PlanError("from/to에는 본문 번호만 씁니다(표 칸 주소는 안 됨)")
    i, j = int(a), int(b)
    if not (0 <= i <= j < len(children)):
        raise PlanError(f"범위가 맞지 않습니다: {a}-{b}")
    return children[i : j + 1]


def check_expect(op, el, is_docx):
    exp = op.get("expect")
    if exp:
        nodes = el.iter(f"{{{W_NS}}}t") if is_docx else el.iter(f"{{{A_NS}}}t")
        txt = node_text(list(nodes))
        if exp not in txt:
            raise PlanError(f"expect 글자가 없습니다. 지도가 바뀌었을 수 있습니다: {exp!r} / 실제: {txt[:80]!r}")


def docx_build(src: Path, out: Path, plan: dict):
    d = docx.Document(str(src))
    children = docx_body_children(d)
    body = d.element.body
    resolved = []
    for n, op in enumerate(plan.get("ops", []), 1):
        kind = op.get("op")
        try:
            if kind in ("delete", "move", "keep"):
                els = docx_range(children, str(op["from"]), str(op["to"]))
                check_expect(op, els[0], True)
                extra = None
                if kind == "move":
                    extra = "end" if op.get("before") == "end" else docx_resolve(children, str(op["before"]))
                resolved.append((kind, op, els, extra))
            elif kind == "replace":
                el = docx_resolve(children, str(op["at"]))
                if el.tag != wqn("w:p"):
                    raise PlanError(f"replace는 문단 주소에만 씁니다: {op['at']}")
                check_expect(op, el, True)
                resolved.append((kind, op, el, None))
            elif kind == "remove":
                el = docx_resolve(children, str(op["at"]))
                if el.tag != wqn("w:p"):
                    raise PlanError(f"remove는 문단 주소에만 씁니다(표나 묶음은 delete): {op['at']}")
                check_expect(op, el, True)
                resolved.append((kind, op, el, None))
            elif kind == "insert_after":
                el = docx_resolve(children, str(op["at"]))
                like = docx_resolve(children, str(op.get("like", op["at"])))
                if like.tag != wqn("w:p"):
                    raise PlanError("like는 문단 주소여야 합니다")
                check_expect(op, el, True)
                resolved.append((kind, op, el, like))
            else:
                raise PlanError(f"모르는 op: {kind}")
        except KeyError as e:
            raise PlanError(f"{n}번째 op에 {e} 값이 없습니다")
        except PlanError as e:
            raise PlanError(f"{n}번째 op({kind}): {e}")

    def attached(e):
        return any(a is body for a in e.iterancestors())

    for n, (kind, op, target, extra) in enumerate(resolved, 1):
        try:
            if kind in ("replace", "insert_after", "remove") and not attached(target):
                raise PlanError("앞 op에서 지운 자리입니다")
            if kind == "insert_after" and not attached(extra) and extra is not target:
                pass  # like may be a deleted paragraph: its copy is still a good template
            if kind == "delete":
                for el in target:
                    if el.xpath(".//w:sectPr"):
                        raise PlanError("구역 나눔이 든 문단은 지우지 않습니다. Word에서 직접 정리하세요")
                    if el.getparent() is not None:
                        body.remove(el)
            elif kind == "move":
                if not all(attached(el) for el in target):
                    raise PlanError("이미 지운 것을 옮기려 합니다")
                if extra == "end":
                    anchor = body.find(wqn("w:sectPr"))
                    for el in target:
                        if anchor is not None:
                            anchor.addprevious(el)
                        else:
                            body.append(el)
                else:
                    if extra in target:
                        raise PlanError("옮길 범위 안의 자리 앞으로는 옮길 수 없습니다")
                    if not attached(extra):
                        raise PlanError("앞 op에서 지운 자리 앞으로는 옮길 수 없습니다")
                    for el in target:
                        extra.addprevious(el)
            elif kind == "keep":
                if not all(attached(el) for el in target):
                    raise PlanError("앞 op에서 지운 자리입니다")
                paras = []
                for el in target:
                    paras.extend([el] if el.tag == wqn("w:p") else el.xpath(".//w:p"))
                for p in paras[:-1]:
                    Paragraph(p, None).paragraph_format.keep_with_next = True
            elif kind == "replace":
                nodes = docx_text_nodes(target)
                if not nodes and op.get("old") is None:
                    fill_empty(target, op["new"], W_NS)
                else:
                    replace_in_nodes(nodes, op.get("old"), op["new"], True)
            elif kind == "remove":
                if target.xpath(".//w:sectPr"):
                    raise PlanError("구역 나눔이 든 문단은 지우지 않습니다")
                remove_paragraph(target, wqn("w:p"))
            elif kind == "insert_after":
                anchor = target
                for line in op["lines"]:
                    newp = new_paragraph(extra, line, W_NS)
                    anchor.addnext(newp)
                    anchor = newp
        except PlanError as e:
            raise PlanError(f"{n}번째 op({kind}): {e}")
    return d


# ---------------------------------------------------------------- pptx

def pptx_shape_rows(slide_no, shape, rows):
    sid = shape.shape_id
    base = f"s{slide_no}/#{sid}"
    if shape.shape_type is not None and shape.shape_type == 6:  # group
        rows.append({"addr": base, "kind": "묶음 도형", "style": shape.name, "text": "", "flags": []})
        for sub in shape.shapes:
            pptx_shape_rows(slide_no, sub, rows)
        return
    if getattr(shape, "has_table", False) and shape.has_table:
        rows.append({"addr": base, "kind": "표", "style": shape.name, "text": "", "flags": []})
        for r, row in enumerate(shape.table.rows):
            for c, cell in enumerate(row.cells):
                paras = cell.text_frame.paragraphs
                for p_i, p in enumerate(paras):
                    if p.text.strip():
                        rows.append({"addr": f"{base}/r{r}c{c}/p{p_i}", "kind": "칸 문단", "style": "", "text": p.text, "flags": []})
                if len(paras) == 1 and not paras[0].text.strip():
                    rows.append({"addr": f"{base}/r{r}c{c}/p0", "kind": "칸 문단", "style": "", "text": "", "flags": ["빈 칸"]})
        return
    if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
        for p_i, p in enumerate(shape.text_frame.paragraphs):
            if p.text.strip():
                rows.append({"addr": f"{base}/p{p_i}", "kind": "문단", "style": shape.name, "text": p.text, "flags": []})
        return
    kind = "그림" if shape.shape_type == 13 else "도형"
    if getattr(shape, "has_chart", False) and shape.has_chart:
        kind = "차트"
    rows.append({"addr": base, "kind": kind, "style": shape.name, "text": "", "flags": []})


def pptx_map(path: Path):
    prs = pptx.Presentation(str(path))
    rows = []
    for s_i, slide in enumerate(prs.slides, 1):
        title = ""
        if slide.shapes.title is not None:
            title = slide.shapes.title.text
        rows.append({"addr": f"s{s_i}", "kind": "쪽", "style": slide.slide_layout.name, "text": title, "flags": []})
        for shape in slide.shapes:
            pptx_shape_rows(s_i, shape, rows)
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
            nt = slide.notes_slide.notes_text_frame.text.strip()
            if nt:
                rows.append({"addr": f"s{s_i}/메모", "kind": "메모", "style": "", "text": nt, "flags": ["편집 안 됨"]})
    return {"file": str(path), "type": "pptx", "slides": len(prs.slides), "blocks": rows, "headers_footers": [], "warnings": []}


def pptx_resolve(prs, addr: str):
    m = re.fullmatch(r"s(\d+)/#(\d+)(?:/r(\d+)c(\d+))?/p(\d+)", addr)
    if not m:
        raise PlanError(f"pptx 문단 주소는 's쪽/#도형/p문단' 꼴입니다: {addr}")
    s_no, sid = int(m.group(1)), m.group(2)
    try:
        slide = prs.slides[s_no - 1]
    except IndexError:
        raise PlanError(f"쪽이 없습니다: {addr}")
    hits = slide.shapes._spTree.xpath(f".//p:cNvPr[@id='{sid}']")
    if not hits:
        raise PlanError(f"도형이 없습니다: {addr}")
    sp = hits[0].getparent().getparent()
    if m.group(3) is not None:
        trs = sp.xpath(".//a:tbl/a:tr")
        try:
            tc = trs[int(m.group(3))].xpath("./a:tc")[int(m.group(4))]
        except IndexError:
            raise PlanError(f"표 칸이 없습니다: {addr}")
        paras = tc.xpath("./a:txBody/a:p")
    else:
        paras = sp.xpath("./p:txBody/a:p")
    try:
        return paras[int(m.group(5))]
    except IndexError:
        raise PlanError(f"문단이 없습니다: {addr}")


def pptx_build(src: Path, out: Path, plan: dict):
    prs = pptx.Presentation(str(src))
    sld_list = prs.slides._sldIdLst
    sld_ids = list(sld_list)

    def slide_el(no):
        try:
            if int(no) < 1:
                raise IndexError
            return sld_ids[int(no) - 1]
        except (IndexError, ValueError):
            raise PlanError(f"쪽 번호가 없습니다: {no}")

    slide_of = {}
    for s_el, slide in zip(sld_ids, prs.slides):
        slide_of[id(slide._element)] = s_el

    def prs_slide_gone(el):
        root = el.getroottree().getroot()
        s_el = slide_of.get(id(root))
        return s_el is not None and s_el.getparent() is None

    resolved = []
    for n, op in enumerate(plan.get("ops", []), 1):
        kind = op.get("op")
        try:
            if kind == "delete":
                if op.get("expect"):
                    check_expect(op, prs.slides[int(op["slides"][0]) - 1]._element, False)
                resolved.append((kind, op, [slide_el(x) for x in op["slides"]], None))
            elif kind == "move":
                before = "end" if op.get("before") == "end" else slide_el(op["before"])
                if op.get("expect"):
                    check_expect(op, prs.slides[int(op["slide"]) - 1]._element, False)
                resolved.append((kind, op, slide_el(op["slide"]), before))
            elif kind == "replace":
                el = pptx_resolve(prs, str(op["at"]))
                check_expect(op, el, False)
                resolved.append((kind, op, el, None))
            elif kind == "remove":
                el = pptx_resolve(prs, str(op["at"]))
                check_expect(op, el, False)
                resolved.append((kind, op, el, None))
            elif kind == "insert_after":
                el = pptx_resolve(prs, str(op["at"]))
                like = pptx_resolve(prs, str(op.get("like", op["at"])))
                check_expect(op, el, False)
                resolved.append((kind, op, el, like))
            elif kind == "keep":
                raise PlanError("keep은 docx에만 씁니다")
            else:
                raise PlanError(f"모르는 op: {kind}")
        except KeyError as e:
            raise PlanError(f"{n}번째 op에 {e} 값이 없습니다")
        except PlanError as e:
            raise PlanError(f"{n}번째 op({kind}): {e}")

    for n, (kind, op, target, extra) in enumerate(resolved, 1):
        try:
            if kind == "delete":
                for el in target:
                    if el.getparent() is None:
                        continue
                    prs.part.drop_rel(el.get(pqn("r:id")))
                    sld_list.remove(el)
            elif kind == "move":
                if target.getparent() is None:
                    raise PlanError("이미 지운 쪽을 옮기려 합니다")
                if extra == "end":
                    sld_list.append(target)
                else:
                    if extra.getparent() is None:
                        raise PlanError("지운 쪽 앞으로는 옮길 수 없습니다")
                    extra.addprevious(target)
            elif kind == "replace":
                if prs_slide_gone(target):
                    raise PlanError("앞 op에서 지운 쪽입니다")
                nodes = pptx_text_nodes(target)
                if not nodes and op.get("old") is None:
                    fill_empty(target, op["new"], A_NS)
                else:
                    replace_in_nodes(nodes, op.get("old"), op["new"], False)
            elif kind == "remove":
                if prs_slide_gone(target) or target.getparent() is None:
                    raise PlanError("앞 op에서 지운 자리입니다")
                remove_paragraph(target, pqn("a:p"))
            elif kind == "insert_after":
                if prs_slide_gone(target):
                    raise PlanError("앞 op에서 지운 쪽입니다")
                anchor = target
                for line in op["lines"]:
                    newp = new_paragraph(extra, line, A_NS)
                    anchor.addnext(newp)
                    anchor = newp
        except PlanError as e:
            raise PlanError(f"{n}번째 op({kind}): {e}")
    return prs


# ---------------------------------------------------------------- commands

def cmd_map(args):
    path = Path(args[0])
    if not path.exists():
        fail(f"파일이 없습니다: {path}")
    info = docx_map(path) if kind_of(path) == "docx" else pptx_map(path)
    if "--json" in args:
        print(json.dumps(info, ensure_ascii=False, indent=1))
        return
    print(f"# {path.name} ({info['type']})")
    for w in info["warnings"]:
        print(f"! {w}")
    for h in info["headers_footers"]:
        print(f"- {h}")
    print("| 주소 | 종류 | 스타일·이름 | 글자 | 표시 |")
    print("|---|---|---|---|---|")
    for r in info["blocks"]:
        t = r["text"].replace("|", "\\|").replace("\n", " ")
        if len(t) > 90:
            t = t[:90] + "…"
        print(f"| {r['addr']} | {r['kind']} | {r['style']} | {t} | {', '.join(r['flags'])} |")


def cmd_build(args):
    if len(args) < 3:
        fail("build <master> <out> <plan.json> [--overwrite]")
    src, out, plan_path = Path(args[0]), Path(args[1]), Path(args[2])
    overwrite = "--overwrite" in args
    if not src.exists():
        fail(f"Master 파일이 없습니다: {src}")
    if kind_of(src) != kind_of(out):
        fail("Master와 결과 파일의 형식이 다릅니다")
    plan = json.loads(plan_path.read_text(encoding="utf-8"))
    same = src.resolve() == out.resolve()
    if out.exists() and not overwrite:
        fail(f"결과 파일이 이미 있습니다. 덮어쓰려면 --overwrite: {out}")
    if same and not overwrite:
        fail("Master 자신에 쓰려면 --overwrite가 필요합니다")
    force = "--force" in args
    if out.exists() and not same and not force:
        rec = read_built(out)
        if rec is not None and rec != file_hash(out):
            fail("결과 파일이 지난 build 뒤에 바뀌었습니다(Word에서 직접 고친 것으로 보입니다). "
                 "덮어쓰면 그 고침이 사라집니다. 그 파일을 기준으로 이어 고치거나, 정말 덮어쓰려면 --force")
    locks = lock_files(out) + (lock_files(src) if same else [])
    if locks:
        fail(f"파일이 Word·PowerPoint에서 열려 있습니다. 닫고 다시 하세요: {locks[0].name}")
    try:
        obj = docx_build(src, out, plan) if kind_of(src) == "docx" else pptx_build(src, out, plan)
    except PlanError as e:
        fail(f"{e}. 아무 파일도 쓰지 않았습니다.")
    if out.exists():
        print(f"백업: {backup(out)}")
    out.parent.mkdir(parents=True, exist_ok=True)
    obj.save(str(out))
    write_built(out)
    print(f"저장: {out} (op {len(plan.get('ops', []))}개)")


def cmd_props(args):
    path = Path(args[0])
    opts = {}
    it = iter(args[1:])
    for a in it:
        if a.startswith("--"):
            opts[a[2:]] = next(it, "")
    if lock_files(path):
        fail("파일이 열려 있습니다. 닫고 다시 하세요")
    obj = docx.Document(str(path)) if kind_of(path) == "docx" else pptx.Presentation(str(path))
    cp = obj.core_properties
    was_built = read_built(path) == file_hash(path)
    print(f"백업: {backup(path)}")
    for key in ("title", "author", "subject", "keywords"):
        if key in opts:
            setattr(cp, key, opts[key])
    if "author" in opts:
        cp.last_modified_by = opts["author"]
    cp.comments = opts.get("comments", "")  # the "description" field: keep it empty in submissions
    obj.save(str(path))
    if was_built:
        write_built(path)  # a property change is not a hand edit
    print(f"제목={cp.title!r} 작성자={cp.author!r} 주제={cp.subject!r} 키워드={cp.keywords!r} 마지막 수정={cp.last_modified_by!r}")


def part_label(name: str) -> str:
    m = re.fullmatch(r"ppt/slides/slide(\d+)\.xml", name)
    if m:
        return f"{m.group(1)}번 슬라이드 파일"
    m = re.fullmatch(r"ppt/notesSlides/notesSlide(\d+)\.xml", name)
    if m:
        return f"{m.group(1)}번 메모 파일"
    return {
        "word/document.xml": "본문",
        "docProps/core.xml": "문서 속성",
        "docProps/app.xml": "앱 속성",
        "word/comments.xml": "메모(댓글)",
    }.get(name, name)


def xml_plain(raw: str) -> str:
    raw = re.sub(r"</(w|a):p>", "\n", raw)
    raw = re.sub(r"<[^>]+>", "", raw)
    return html.unescape(raw)


def cmd_scan(args):
    path, words = Path(args[0]), args[1:]
    if not words:
        fail("찾을 낱말을 하나 이상 주세요")
    found = 0
    with zipfile.ZipFile(path) as z:
        # Masters, layouts, themes and style parts hold template text ("Click to edit
        # Master title style") that never shows in the document, so skip them.
        skip = re.compile(r"(slideMasters|slideLayouts|notesMasters|handoutMasters|theme)/|word/(styles|fontTable|settings|webSettings|numbering|stylesWithEffects)\.xml")
        parts = [n for n in z.namelist() if n.endswith(".xml") and not skip.search(n)]
        texts = {n: xml_plain(z.read(n).decode("utf-8", "ignore")) for n in parts}
    for w in words:
        hits = []
        for n, t in texts.items():
            pat = re.escape(w)
            if w.isascii():  # short Latin names (e.g. "SK") must not match inside other words
                pat = rf"(?<![A-Za-z0-9]){pat}(?![A-Za-z0-9])"
            for m in re.finditer(pat, t, re.IGNORECASE):
                s = t[max(0, m.start() - 20) : m.end() + 20].replace("\n", " ")
                hits.append(f"  - {part_label(n)}: …{s}…")
        if hits:
            found += len(hits)
            print(f"[있음] {w} ({len(hits)}곳)")
            print("\n".join(hits[:10]))
        else:
            print(f"[없음] {w}")
    print(f"합계 {found}곳")


def cmd_text(args):
    path = Path(args[0])
    if kind_of(path) == "docx":
        d = docx.Document(str(path))
        seen_hf = set()
        for sec in d.sections:
            for label, part in (("머리글", sec.header), ("바닥글", sec.footer)):
                try:
                    t = " / ".join(p.text for p in part.paragraphs if p.text.strip())
                except Exception:
                    t = ""
                if t and t not in seen_hf:
                    seen_hf.add(t)
                    print(f"({label}) {t}")
        for p in d.element.body.iter(wqn("w:p")):
            if in_fallback(p):
                continue  # Word stores some text boxes twice; skip the old-format copy
            t = "".join(x.text or "" for x in p.iter(wqn("w:t")) if not in_fallback(x))
            if t.strip():
                print(t)
    else:
        prs = pptx.Presentation(str(path))
        for s_i, slide in enumerate(prs.slides, 1):
            print(f"--- {s_i}쪽")
            for p in slide.shapes._spTree.iter(pqn("a:p")):
                t = "".join(x.text or "" for x in p.iter(pqn("a:t")))
                if t.strip():
                    print(t)
            if slide.has_notes_slide:
                nt = slide.notes_slide.notes_text_frame.text.strip() if slide.notes_slide.notes_text_frame else ""
                if nt:
                    print(f"(메모) {nt}")


def cmd_render(args):
    """Write one PNG per PDF page so the pages can be looked at as pictures."""
    if len(args) < 2:
        fail("render <pdf> <폴더> [--dpi 110]")
    try:
        import pymupdf
    except ImportError:
        try:
            import fitz as pymupdf  # older name of the same library
        except ImportError:
            fail("쪽 그림을 만들려면 pymupdf가 필요합니다. 설치: python -m pip install --user pymupdf", 3)
    pdf, outdir = Path(args[0]), Path(args[1])
    dpi = int(args[args.index("--dpi") + 1]) if "--dpi" in args else 110
    outdir.mkdir(parents=True, exist_ok=True)
    doc = pymupdf.open(str(pdf))
    for i, page in enumerate(doc, 1):
        dest = outdir / f"{pdf.stem}_p{i:02d}.png"
        page.get_pixmap(dpi=dpi).save(str(dest))
        print(dest)
    doc.close()


def cmd_count(args):
    """Count characters per section of a markdown answer sheet (입력본).
    A section is a heading line (#...) and the text under it, up to the next
    heading. Lines starting with '>' and HTML comments are notes, not counted."""
    path = Path(args[0])
    sections, title, buf = [], None, []
    in_comment = False
    for line in path.read_text(encoding="utf-8").splitlines():
        st = line.strip()
        if in_comment:
            in_comment = "-->" not in st
            continue
        if st.startswith("<!--"):
            in_comment = "-->" not in st
            continue
        if st.startswith("#"):
            if title is not None:
                sections.append((title, buf))
            title, buf = st.lstrip("#").strip(), []
            continue
        if st.startswith(">"):
            continue
        buf.append(line)
    if title is not None:
        sections.append((title, buf))
    print("| 칸 | 공백 포함 | 공백 제외 | 바이트(한글 2) | 바이트(UTF-8) | 줄 |")
    print("|---|---|---|---|---|---|")
    for title, lines in sections:
        text = "\n".join(lines).strip("\n")
        if not text.strip():
            continue
        no_space = re.sub(r"\s", "", text)
        euckr = len(text.encode("cp949", errors="replace"))
        print(f"| {title} | {len(text)} | {len(no_space)} | {euckr} | {len(text.encode('utf-8'))} | {text.count(chr(10)) + 1} |")


def main():
    if len(sys.argv) < 3 or sys.argv[1] not in {"map", "build", "props", "scan", "text", "count", "render"}:
        print(__doc__)
        sys.exit(2)
    {"map": cmd_map, "build": cmd_build, "props": cmd_props, "scan": cmd_scan, "text": cmd_text,
     "count": cmd_count, "render": cmd_render}[sys.argv[1]](sys.argv[2:])


if __name__ == "__main__":
    main()
