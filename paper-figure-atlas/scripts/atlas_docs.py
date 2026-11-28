"""Build or audit the index and thematic atlas against a complete V1 DOCX."""
import argparse
import hashlib
import json
import re
import unicodedata
from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.shared import Pt
from docx.text.paragraph import Paragraph


def require(condition, message):
    if not condition:
        raise ValueError(message)


def images(p):
    return [hashlib.sha256(p.part.related_parts[r].blob).hexdigest()
            for r in p._p.xpath(".//a:blip/@r:embed")]


def number(p):
    match = re.match(r"^\[(\d+)\]", p.text.strip())
    require(match, f"Missing reference number: {p.text[:60]}")
    return int(match[1])


def entries(doc):
    refs, notes, items = {}, {}, {}
    identifiers = set()
    n, key = 0, None
    for p in doc.paragraphs:
        style = p.style.name
        if style == "Heading 2":
            n = number(p)
            require(n == len(refs) + 1, "Check V1 reference order")
            refs[n], notes[n], key = p.text, [], None
        elif style == "Heading 3":
            key = (n, p.text)
            require(n in refs and key not in items, f"Ambiguous entry: {key}")
            label = unicodedata.normalize("NFKC", p.text.strip())
            match = re.match(r"^【\s*((?:附录\s*)?[图表])\s*([A-Za-z]*\s*\d+(?:[.\-]\d+)*[a-z]?|[IVXLCDM]+)(?![A-Za-z0-9])", label)
            require(match and label.endswith("】"), f"Verify original figure/table number: {key}")
            identifier = (n, *[re.sub(r"\s+", "", s).upper() for s in match.groups()])
            require(identifier not in identifiers, f"Repeated original figure/table number: {identifier}")
            identifiers.add(identifier)
            items[key] = [p]
        elif style in ("Heading 1", "Title"):
            key = None
        elif p.text.strip() or images(p):
            if key is None:
                require(n in refs and not images(p), "Check opening notes or figure placement")
                notes[n].append(p)
            else:
                items[key].append(p)
    for k, block in items.items():
        require(any(images(p) for p in block), f"Missing screenshot: {k}")
    return refs, notes, items


def copy_paragraph(doc, p):
    el = deepcopy(p._p)
    doc._element.body.insert_element_before(el, "w:sectPr")
    return Paragraph(el, doc._body)


def outline(doc):
    return [(p.style.name, p.text) for p in doc.paragraphs
            if p.style.name in ("Title", "Heading 1", "Heading 2", "Heading 3")]


def payload(block):
    return [(p.text, tuple(images(p))) for p in block if p.text.strip() or images(p)]


def audit(v1, v2, v3):
    source, index, atlas = [Document(p) for p in (v1, v2, v3)]
    refs, notes, items = entries(source)
    require(outline(source) == outline(index), "V2 outline differs from V1")
    require(not any(images(p) for p in index.paragraphs), "V2 still contains screenshots")
    require(all(not p.text.strip() or p.style.name in ("Title","Heading 1","Heading 2","Heading 3")
                for p in index.paragraphs), "V2 still contains body text")
    ps = atlas.paragraphs
    seen = set()
    positions = {k: i for i, k in enumerate(items)}
    i, chapter, previous = 0, "", -1
    while i < len(ps):
        p = ps[i]
        i += 1
        if p.style.name == "Heading 2":
            chapter, previous = p.text, -1
            continue
        if p.style.name != "Heading 3":
            require(not images(p) and (not p.text.strip() or p.style.name in ("Title","Heading 1")),
                    "Unassigned material in V3")
            continue
        require(chapter and i < len(ps), "Label without chapter or citation")
        citation = ps[i]
        n = number(citation)
        key = (n, p.text)
        require(key in items and key not in seen and refs[n] == citation.text, f"Invalid source: {key}")
        require(positions[key] > previous, f"Check chapter order: {key}")
        previous = positions[key]
        seen.add(key)
        start = i + 1
        i = start
        while i < len(ps) and ps[i].style.name not in ("Heading 2", "Heading 3", "Heading 1"):
            i += 1
        expected = payload(notes[n] + items[key][1:])
        require(payload(ps[start:i]) == expected, f"Screenshot, note or continuation changed: {key}")
    require(seen == set(items), "V3 coverage differs from V1")
    return dict(papers=len(refs), entries=len(items), screenshots=len(atlas.inline_shapes))


def working_blocks(doc, refs, items):
    ps = doc.paragraphs
    moved = {}
    claimed = set()
    current = None
    for i, p in enumerate(ps):
        if p.style.name == "Heading 2":
            current = number(p)
            require(refs[current] == p.text, "Work copy uses older numbering/citation")
        if p.style.name != "Heading 3":
            continue
        key = (current, p.text)
        require(i > 0 and ps[i-1].style.name == "Normal" and ps[i-1].text == p.text,
                "Expected upper index label")
        citation = ps[i+1]
        require(citation.text == refs[current] and citation.style.name == "Normal", "Work citation mismatch")
        source = items[key][1:]
        end = i+2
        while end < len(ps) and len(payload(ps[i+2:end])) < len(payload(source)):
            end += 1
        body = ps[i+2:end]
        require(payload(body) == payload(source), "Work screenshots or continuation changed")
        claimed.update(range(i+2, end))
        require(key not in moved, "Repeated work label")
        moved[key] = (ps[i-1], p, citation, body)
    require(set(moved) == set(items), "Incomplete working copy")
    require(all(j in claimed or not images(p) for j, p in enumerate(ps)), "Unassigned screenshot in working copy")
    return moved


def build(v1, routing, output, work=None):
    require(not output.exists(), "Choose a fresh staging directory")
    atlas, index = Document(v1), Document(v1)
    original = atlas.paragraphs
    refs, notes, items = entries(atlas)
    moved = {}
    if work:
        atlas = Document(work)
        moved = working_blocks(atlas, refs, items)
    assignments = {(n, label): chapter for chapter, rows in routing.items() for n, label in rows}
    require(sum(map(len, routing.values())) == len(items) and set(assignments) == set(items),
            "Every V1 label needs exactly one chapter")
    require(all(routing.values()), "Empty chapter")
    atlas._element.body.clear_content()
    title = atlas.add_heading(original[0].text.split(" V1.0")[0] + " V3.0", level=1)
    title.paragraph_format.keep_with_next = True
    for j, chapter in enumerate(routing, 1):
        h = atlas.add_heading(f"{j}　{chapter}", level=2)
        h.paragraph_format.page_break_before = j > 1
        for key, block in items.items():
            if assignments[key] != chapter:
                continue
            n, label = key
            if work:
                upper, heading, reference, material = moved[key]
                copy_paragraph(atlas, heading).paragraph_format.keep_with_next = True
                citation = copy_paragraph(atlas, reference)
            else:
                copy_paragraph(atlas, block[0]).paragraph_format.keep_with_next = True
                citation = atlas.add_paragraph(refs[n])
                material = block[1:]
            citation.paragraph_format.keep_with_next = True
            citation.paragraph_format.keep_together = True
            citation.runs[0].font.size = Pt(10)
            for p in notes[n] + material:
                copied = copy_paragraph(atlas, p)
                copied.paragraph_format.keep_with_next = not bool(images(p))
    if work:
        index = Document(work)
        work_ps = index.paragraphs
        for i, p in enumerate(work_ps):
            if p.style.name == "Heading 3":
                work_ps[i-1].style = "Heading 3"
                p._p.getparent().remove(p._p)
    for p in index.paragraphs:
        if p.style.name not in ("Title", "Heading 1", "Heading 2", "Heading 3"):
            p._p.getparent().remove(p._p)
        else:
            p.paragraph_format.keep_with_next = p.style.name != "Heading 3"
            p.paragraph_format.page_break_before = False
    for key, rel in list(index.part.rels.items()):
        if rel.reltype.endswith("/image"):
            del index.part.rels[key]
    output.mkdir(parents=True)
    v2, v3 = output/"V2.docx", output/"V3.docx"
    atlas.save(v3)
    index.save(v2)
    return audit(v1, v2, v3)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    for command, args in (("build", ("v1", "routing", "output")), ("audit", ("v1", "v2", "v3"))):
        child = sub.add_parser(command)
        for arg in args:
            child.add_argument(arg, type=Path)
        if command == "build":
            child.add_argument("--work", type=Path)
    args = parser.parse_args()
    if args.command == "audit":
        print(audit(args.v1, args.v2, args.v3))
    else:
        print(build(args.v1, json.loads(args.routing.read_text(encoding="utf-8-sig")), args.output, args.work))

