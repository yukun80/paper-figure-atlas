"""Read verified paper metadata and PDFs, report duplicates or a full numbering plan."""
import argparse
import hashlib
import json
import re
import unicodedata
from pathlib import Path
from difflib import SequenceMatcher


def normalized(text):
    return " ".join(unicodedata.normalize("NFKC", text).casefold().split())


def doi(text):
    return re.sub(r"^(?:https?://(?:dx\.)?doi\.org/|doi:\s*)", "", normalized(text))


def prepare(row, directory):
    path = (directory / row["path"]).resolve(strict=True)
    if not path.is_file() or path.suffix.casefold() != ".pdf":
        raise ValueError(f"Expected a PDF: {path}")
    with path.open("rb") as stream:
        checksum = hashlib.file_digest(stream, "sha256").hexdigest()
    return dict(row, path=str(path), sha256=checksum, mtime_ns=path.stat().st_mtime_ns,
                doi=doi(row.get("doi", "")), work_id=row.get("work_id", "").strip())


def identify(paper, known):
    matches = [p for p in known if p["sha256"] == paper["sha256"] or
               (p["doi"] and p["doi"] == paper["doi"]) or
               (p["work_id"] and p["work_id"] == paper["work_id"])]
    if len(matches) > 1:
        raise ValueError(f"Conflicting paper identities: {paper['path']}")
    return next(iter(matches), None)


def target_name(number, p):
    if not re.fullmatch(r"(19|20)\d{2}", str(p["accepted_year"])):
        raise ValueError(f"Verify acceptance year: {p['path']}")
    title = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', " - ", p["title"])
    title = " ".join(title.split()).rstrip(". ")
    abbr = p["venue"].strip()
    if not title or not abbr or re.search(r'[<>:"/\\|?*\x00-\x1f]', abbr):
        raise ValueError(f"Invalid title or venue: {p['path']}")
    return f"{number}. {abbr}_{p['accepted_year']}_{title}.pdf"


def plan(spec, directory):
    groups = spec["groups"]
    if len(set(groups)) != len(groups):
        raise ValueError("Duplicate paper category")
    known = []
    for row in spec["existing"]:
        p = prepare(row, directory)
        if identify(p, known):
            raise ValueError(f"Repeated identity in existing inventory: {p['path']}")
        known.append(p)
    if sorted(p["old_number"] for p in known) != list(range(1, len(known) + 1)):
        raise ValueError("Existing numbers must be unique and continuous")
    new, skipped, unresolved = [], [], []
    for row in spec["incoming"]:
        p = prepare(row, directory)
        match = identify(p, known)
        if match:
            skipped.append(dict(path=p["path"], matched_path=match["path"],
                                existing_number=match.get("old_number")))
            continue
        if not p.get("identity_verified") or not p["work_id"] or not p.get("title"):
            unresolved.append(p["path"])
            continue
        similar = [q["work_id"] for q in known
                   if SequenceMatcher(None, normalized(q["title"]), normalized(p["title"])).ratio() >= 0.90
                   and q["work_id"] not in p.get("distinct_from", [])]
        if similar:
            unresolved.append(dict(path=p["path"], check_against=similar))
            continue
        known.append(p)
        new.append(p["path"])
    if unresolved:
        return dict(status="review", unresolved=unresolved, skipped=skipped)
    if not new:
        return dict(status="unchanged", skipped=skipped)
    if any(p["group"] not in groups for p in known):
        raise ValueError("Supply the confirmed/extended category order")
    ordered = sorted(known, key=lambda p: (groups.index(p["group"]), p["mtime_ns"],
                                          normalized(p["title"]), p["work_id"]))
    rows = [dict(p, number=i, target=target_name(i, p)) for i, p in enumerate(ordered, 1)]
    return dict(status="update", new=new, skipped=skipped, papers=rows)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("inventory", type=Path)
    file = parser.parse_args().inventory
    result = plan(json.loads(file.read_text(encoding="utf-8-sig")), file.resolve().parent)
    print(json.dumps(result, ensure_ascii=False, indent=2))

