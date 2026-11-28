"""Stage renumbered PDFs and V1 from a plan and curated one-paper V1 additions."""
import argparse
from copy import deepcopy
from hashlib import file_digest
from io import BytesIO
import os
import json
import re
import unicodedata
from pathlib import Path
import shutil

from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from atlas_docs import number, require


def check_citation(paper, citation):
    def words(text):
        text = unicodedata.normalize("NFKC", text).casefold()
        return " ".join(re.findall(r"[^\W_]+", text))
    title = words(paper["title"])
    require(title and " " + title + " " in " " + words(citation) + " ",
            f"Citation does not contain reviewed paper title: {paper['title']}")
    if paper.get("doi"):
        ids = re.findall(r"10\.\d{4,9}/[^\s]+", citation.casefold())
        require(paper["doi"] in [v.rstrip(".,;") for v in ids], f"Verify citation DOI: {citation}")

REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def blocks(doc):
    result = {}
    current = None
    for p in doc.paragraphs:
        if p.style.name in ("Title", "Heading 1"):
            current = None
        elif p.style.name == "Heading 2":
            current = number(p)
            require(current not in result, "Repeated paper number")
            result[current] = []
        if current is not None:
            result[current].append(p)
    return result


def append(doc, p, same_part):
    el = deepcopy(p._p)
    if not same_part:
        for node in el.iter():
            for attr, rid in list(node.attrib.items()):
                if attr.startswith(REL):
                    rel = p.part.rels[rid]
                    require(attr == qn("r:embed") and rel.reltype.endswith("/image"),
                            "Review unsupported linked object in imported paragraph")
                    new_id, _ = doc.part.get_or_add_image(BytesIO(rel.target_part.blob))
                    node.set(attr, new_id)
    doc._element.body.insert_element_before(el, "w:sectPr")
    out = Paragraph(el, doc._body)
    out.style = p.style.name
    return out


def windows_long_path(path):
    absolute = str(path.resolve())
    if os.name != "nt" or absolute.startswith("\\\\?\\"):
        return path
    if absolute.startswith("\\\\"):
        return Path("\\\\?\\UNC\\" + absolute[2:])
    return Path("\\\\?\\" + absolute)


def stage(plan, spec, root, output):
    if plan["status"] == "unchanged":
        return "unchanged"
    require(plan["status"] == "update" and not output.exists(), "Use reviewed plan and fresh directory")
    base = Document(root/spec["base"]) if spec.get("base") else Document()
    previous = blocks(base)
    require(set(previous) == {p["old_number"] for p in plan["papers"] if p.get("old_number") is not None},
            "Existing V1 paper numbers differ from inventory")
    base._element.body.clear_content()
    base.add_paragraph(spec["title"], style="Title")
    output.mkdir(parents=True)
    group = None
    for p in plan["papers"]:
        src = Path(p["path"])
        require(src.suffix.lower() == ".pdf", "Expected PDF")
        require(Path(p["target"]).name == p["target"], "Invalid destination")
        dest = windows_long_path(output/p["target"])
        require(not dest.exists(), "Duplicate destination")
        shutil.copy2(windows_long_path(src), dest)
        with dest.open("rb") as stream:
            require(file_digest(stream, "sha256").hexdigest() == p["sha256"] and
                    src.stat().st_mtime_ns == p["mtime_ns"], "Source changed; replan")
        if p["group"] != group:
            group = p["group"]
            base.add_heading(group, level=1)
        old = p.get("old_number")
        if old is None:
            addition = Document(root/spec["additions"][p["work_id"]])
            sections = blocks(addition)
            require(len(sections) == 1, "Supply one curated paper per addition")
            part = next(iter(sections.values()))
        else:
            part = previous[old]
        require(any(x.style.name == "Heading 3" for x in part), "Paper has no figure/table labels")
        check_citation(p, part[0].text)
        h = append(base, part[0], old is not None)
        text = h.text
        require(text.startswith("[") and "]" in text, "Expected full citation")
        h.text = f"[{p['number']}]" + text.split("]", 1)[1]
        for para in part[1:]:
            append(base, para, old is not None)
    for i, prop in enumerate(base._element.xpath(".//wp:docPr"), 1):
        prop.set("id", str(i))
    base.save(output/"V1.docx")
    return f"Staged {len(plan['papers'])} papers"


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    for name in ("plan", "sources", "output"):
        parser.add_argument(name, type=Path)
    args = parser.parse_args()
    def read(p):
        return json.loads(p.read_text(encoding="utf-8-sig"))
    print(stage(read(args.plan), read(args.sources), args.sources.resolve().parent, args.output))

