"""Read-only extraction and regression checks for experimental manuscripts."""

import argparse
from collections import Counter
import hashlib
from io import BytesIO
import json
from pathlib import Path
import posixpath
import re
import struct
import sys
import xml.etree.ElementTree as ET
from zipfile import BadZipFile, ZipFile


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
CAPTION = re.compile(r"^(?:图|Fig(?:ure)?\.?)\s*(\d+)(?=\s|[.．、：:]|$)", re.I)
REFERENCE = re.compile(r"^\[(\d+)\]\s*(.+)$")
CITATION = re.compile(r"\[(\s*\d+(?:\s*[,，、\-–—]\s*\d+)*\s*)\]")
DOI = re.compile(r"\b10\.\d{4,9}/[^\s<>]+", re.I)
PENDING = re.compile(r"【(?:待补充|待核实|待作者确认|待核)[^】]*】")
RESULT_NUMBER = re.compile(r"^3\.\d+[.、\s]+")
SYMBOL = re.compile(
    r"(?<![*#])(?:\*{1,4}|#{1,4})(?![*#])"
    r"(?:P[<≤=]\d+(?:\.\d+)?|表示与[^，。；;]+?比较)"
)
ESCAPED_CAPTION_MARKUP = re.compile(r"(?<!\\)\\[*#]|</?i>", re.I)
SECTION_NAMES = {
    "摘要", "引言", "材料与方法", "结果", "讨论", "缩略语", "参考文献",
    "Abstract", "Introduction", "Materials and Methods", "Results",
    "Discussion", "Abbreviations", "References",
}
SCHEMA_VERSION = 1


def digest(data):
    return hashlib.sha256(data).hexdigest()


def compact(text):
    return re.sub(r"\s+", "", text)


def visible_runs(node):
    """Yield current Word runs, excluding deleted and moved-from content."""
    if node.tag in (W + "del", W + "moveFrom"):
        return
    if node.tag == W + "r":
        yield node
        return
    for child in node:
        yield from visible_runs(child)


def run_text(run):
    pieces = {W + "tab": "\t", W + "br": "\n", W + "cr": "\n"}
    return "".join(
        node.text or "" if node.tag == W + "t" else pieces.get(node.tag, "")
        for node in run
    )


def text_of(node):
    return "".join(run_text(run) for run in visible_runs(node))


def table_cells(table):
    return [
        [text_of(cell) for cell in row.findall(W + "tc")]
        for row in table.findall(W + "tr")
    ]


def png_dimensions(data):
    if data.startswith(b"\x89PNG\r\n\x1a\n") and len(data) >= 24:
        return list(struct.unpack(">II", data[16:24]))
    return None


def read_images(archive, paragraph, relationships):
    images = []
    for run in visible_runs(paragraph):
        for blip in run.iter(A + "blip"):
            embed = blip.get(R + "embed")
            if embed is None:
                images.append({"external": True})
                continue
            relation = relationships[embed]
            if relation.get("TargetMode") == "External":
                images.append({"external": True})
                continue
            target = relation["Target"]
            part = target.lstrip("/") if target.startswith("/") else posixpath.normpath(
                posixpath.join("word", target)
            )
            data = archive.read(part)
            images.append({
                "part": part,
                "sha256": digest(data),
                "pixel_dimensions": png_dimensions(data),
            })
    return images


def reference_key(text):
    doi = DOI.search(text)
    if doi:
        return "doi:" + doi.group().rstrip(".,;)]").lower()
    # Full entry rather than a short title prefix, which can collide.
    return "text:" + digest(compact(text).casefold().encode("utf-8"))


def cite_numbers(text):
    for bracket in CITATION.findall(text):
        for part in re.split(r"\s*[,，、]\s*", bracket.strip()):
            bounds = re.split(r"\s*[-–—]\s*", part)
            if len(bounds) == 1:
                yield int(bounds[0])
            else:
                start, end = map(int, bounds)
                if 0 <= end - start <= 1000:
                    yield from range(start, end + 1)


def read_sections(paragraphs, result_names):
    section = ""
    in_results = False
    headings = []
    for paragraph in paragraphs:
        text = paragraph["text"]
        bare = re.sub(r"^\d+(?:\.\d+)*[.、\s]+", "", text)
        style = paragraph["style"]
        top_heading = bare in SECTION_NAMES
        numbered_result = in_results and RESULT_NUMBER.match(text)
        exact_result = in_results and text in result_names
        styled_result = in_results and style.lower().startswith("heading") and not top_heading
        if top_heading:
            section = bare
            in_results = bare in ("结果", "Results")
        elif numbered_result or exact_result or styled_result:
            section = RESULT_NUMBER.sub("", text)
            headings.append({"id": f"result_{len(headings) + 1}", "text": text,
                             "paragraph": paragraph["index"]})
        elif style.lower().startswith("heading") and not CAPTION.match(text):
            section = bare
        paragraph["section"] = section
    return headings


def map_figures(paragraphs):
    captions = {}
    figures = []
    channels = []
    for paragraph in paragraphs:
        match = CAPTION.match(paragraph["text"])
        if match:
            fig_id = "fig_" + match.group(1)
            caption_text = compact(paragraph["text"])
            if fig_id in captions:
                raise ValueError(f"Figure caption label appears more than once: {fig_id}")
            captions[fig_id] = {
                "paragraph": paragraph["index"],
                "text": paragraph["text"],
                "symbols": dict(Counter(SYMBOL.findall(caption_text))),
                "stars": caption_text.count("*"),
                "escaped_markup": len(ESCAPED_CAPTION_MARKUP.findall(paragraph["text"])),
                "direct_italic_cjk": paragraph["direct_italic_cjk"],
            }
            channels.append(("caption", fig_id))
        elif paragraph["images"]:
            block = [dict(image, id=None, paragraph=paragraph["index"])
                     for image in paragraph["images"]]
            figures.extend(block)
            if channels and channels[-1][0] == "images":
                channels[-1][1].extend(block)
            else:
                channels.append(("images", block))
        elif paragraph["text"]:
            channels.append(("text", None))
    choices = []
    for i, (kind, value) in enumerate(channels):
        if kind == "images":
            before = channels[i - 1] if i > 0 else ("text", None)
            after = channels[i + 1] if i + 1 < len(channels) else ("text", None)
            choices.append((value, before[1] if before[0] == "caption" else None,
                            after[1] if after[0] == "caption" else None))
    before_score = sum(before is not None and after is None for _, before, after in choices)
    after_score = sum(after is not None and before is None for _, before, after in choices)
    for block, before, after in choices:
        slot = before or after
        if before and after:
            slot = (before if before_score > after_score else
                    after if after_score > before_score else None)
        for figure in block:
            figure["id"] = slot
    slots = Counter(f["id"] for f in figures if f["id"] is not None)
    offsets = Counter()
    for figure in figures:
        slot = figure["id"]
        if slot is not None and slots[slot] > 1:
            offsets[slot] += 1
            figure["id"] = f"{slot}.{offsets[slot]}"
    return figures, captions


def read_docx(path, result_names=()):
    payload = path.read_bytes()
    with ZipFile(BytesIO(payload)) as archive:
        body = ET.fromstring(archive.read("word/document.xml")).find(W + "body")
        relationships = {
            node.attrib["Id"]: node.attrib
            for node in ET.fromstring(archive.read("word/_rels/document.xml.rels"))
        }
        paragraphs = []
        tables = []
        for node in body:
            if node.tag == W + "tbl":
                tables.append({"id": f"table_{len(tables) + 1}",
                               "after_paragraph": len(paragraphs),
                               "cells": table_cells(node)})
            elif node.tag == W + "p":
                runs = list(visible_runs(node))
                style = node.find(f"{W}pPr/{W}pStyle")
                italic_cjk = []
                run_colors = []
                for run in runs:
                    value = run_text(run)
                    italic = run.find(f"{W}rPr/{W}i")
                    if (
                        italic is not None
                        and italic.get(W + "val", "1") not in ("0", "off", "false")
                        and re.search(r"[\u3400-\u9fff]", value)
                    ):
                        italic_cjk.append(value)
                    color = run.find(f"{W}rPr/{W}color")
                    run_colors += [color.get(W + "val") if color is not None else None] * len(value)
                untrimmed = "".join(run_text(run) for run in runs)
                pending = []
                for match in PENDING.finditer(untrimmed):
                    colors = set(run_colors[match.start():match.end()])
                    pending.append({"text": match.group(),
                                    "color": next(iter(colors)) if len(colors) == 1 else None})
                paragraph = {
                    "index": len(paragraphs) + 1, "text": untrimmed.strip(),
                    "style": style.get(W + "val", "") if style is not None else "",
                    "images": read_images(archive, node, relationships),
                    "deleted_text": "".join(t.text or "" for t in node.iter(W + "delText")),
                    "insertions": [text_of(ins) for ins in node.iter(W + "ins")],
                    "comment_starts": [x.get(W + "id") for x in node.iter(W + "commentRangeStart")],
                    "comment_ends": [x.get(W + "id") for x in node.iter(W + "commentRangeEnd")],
                    "direct_italic_cjk": italic_cjk, "pending": pending,
                }
                paragraphs.append(paragraph)
        comments = []
        if "word/comments.xml" in archive.namelist():
            for comment in ET.fromstring(archive.read("word/comments.xml")):
                comment_id = comment.get(W + "id")
                anchors = [
                    p["index"] for p in paragraphs
                    if comment_id in p["comment_starts"] or comment_id in p["comment_ends"]
                ]
                comments.append({"id": comment_id, "text": text_of(comment), "anchor_paragraphs": anchors})

    result_headings = read_sections(paragraphs, set(result_names))
    figures, captions = map_figures(paragraphs)
    refs = []
    citations = []
    pending = []
    in_references = False
    for paragraph in paragraphs:
        text = paragraph["text"]
        if paragraph["section"] in ("参考文献", "References"):
            in_references = True
        match = REFERENCE.match(text) if in_references else None
        if match:
            number, entry = match.groups()
            refs.append({"number": int(number), "text": entry, "key": reference_key(entry)})
        elif not in_references:
            numbers = list(cite_numbers(text))
            if numbers:
                citations.append({"paragraph": paragraph["index"], "numbers": numbers})
        for marking in paragraph["pending"]:
            pending.append(dict(marking, section=paragraph["section"], paragraph=paragraph["index"]))
    return {
        "file": str(path), "sha256": digest(payload), "kind": "docx",
        "paragraphs": paragraphs, "tables": tables, "figures": figures, "captions": captions,
        "references": refs, "citations": citations, "pending": pending, "comments": comments,
        "result_headings": result_headings,
    }


def read_pdf(path):
    try:
        from pypdf import PdfReader
    except ModuleNotFoundError as exc:
        if exc.name != "pypdf":
            raise
        try:
            from PyPDF2 import PdfReader
        except ImportError as fallback_error:
            raise ValueError(
                "PDF text extraction needs pypdf or a PyPDF2 version that provides PdfReader."
            ) from fallback_error
    reader = PdfReader(path)
    pages = []
    for number, page in enumerate(reader.pages, 1):
        content = page.extract_text() or ""
        pages.append({"page": number, "text": content,
                      "status": "extracted" if content.strip() else "no_text"})
    return {"file": str(path), "kind": "pdf", "pages": pages}


def baseline_candidate(inventory):
    headings = [{**h, "policy": "frozen"} for h in inventory["result_headings"]]
    pending = [dict(mark, id=f"pending_{i}", policy="pending_verify")
               for i, mark in enumerate(inventory["pending"], 1)]
    return {
        "schema_version": SCHEMA_VERSION,
        "source": {"file": inventory["file"], "sha256": inventory["sha256"]},
        "stage": "draft",
        "expected": {
            "result_headings": headings, "allow_result_numbering": False,
            "figures": inventory["figures"], "tables": inventory["tables"],
            "caption_checks": {
                key: {"symbols": value["symbols"], "stars": value["stars"],
                      "escaped_markup": value["escaped_markup"]}
                for key, value in inventory["captions"].items()
            },
            "references": inventory["references"],
            "require_first_citation_order": False, "require_all_references_cited": False,
            "pending": pending,
        },
        "approved_deltas": [],
    }


class Report:
    def __init__(self):
        self.findings = []
        self.used_deltas = set()

    def add(self, status, code, subject, **detail):
        self.findings.append(dict(status=status, code=code, subject=subject, **detail))

    def check(self, same, code, subject, **detail):
        self.add("PASS" if same else "ERROR", code, subject, **detail)

    def approve(self, delta, code, subject, **detail):
        self.used_deltas.add((delta["kind"], delta["id"]))
        self.add("APPROVED_CHANGE", code, subject, **detail)


def index_deltas(baseline):
    valid_kinds = {"image_replaced", "references_changed", "placeholder_resolved", "title_updated"}
    result = {}
    for entry in baseline.get("approved_deltas", []):
        key = (entry["kind"], entry["id"])
        if key in result or key[0] not in valid_kinds or not entry.get("approval"):
            raise ValueError(f"Duplicate, unsupported, or unapproved delta: {key}")
        result[key] = entry
    return result


def check_headings(expected, actual, deltas, report):
    before = expected["result_headings"]
    after = actual["result_headings"]
    if len(before) != len(after):
        report.add("ERROR", "RESULT_HEADING_COUNT", "result_headings",
                   expected=len(before), actual=len(after))
    for old, new in zip(before, after):
        if old.get("policy") not in ("frozen", "editable"):
            raise ValueError(f"Invalid heading policy: {old['id']}")
        if old["policy"] == "editable":
            report.add("WARN", "EDITABLE_HEADING_REVIEW", old["id"], actual=new["text"])
            continue
        normalize = (lambda value: RESULT_NUMBER.sub("", value)) if expected.get(
            "allow_result_numbering"
        ) else (lambda value: value)
        original = normalize(old["text"])
        current = normalize(new["text"])
        delta = deltas.get(("title_updated", old["id"]))
        if delta and delta.get("expected_text") and current == normalize(delta["expected_text"]):
            report.approve(delta, "TITLE_UPDATED", old["id"], actual=new["text"])
        else:
            report.check(not delta and original == current, "RESULT_HEADING_TEXT", old["id"],
                         expected=delta.get("expected_text") if delta else old["text"],
                         actual=new["text"])


def check_figures(expected, actual, deltas, report):
    old = expected["figures"]
    new = actual["figures"]
    report.check(len(old) == len(new), "FIGURE_COUNT", "figures", expected=len(old), actual=len(new))
    if any(f["id"] is None for f in old + new):
        report.add("WARN", "FIGURE_CAPTION_ALIGNMENT_UNRESOLVED", "figures")
    else:
        slots_before = [figure["id"] for figure in old]
        slots_after = [figure["id"] for figure in new]
        report.check(slots_before == slots_after, "FIGURE_SLOT_ORDER", "figures",
                     expected=slots_before, actual=slots_after)
    expected_by_id = {f["id"]: f for f in old if f["id"] is not None}
    actual_by_id = {f["id"]: f for f in new if f["id"] is not None}
    planned_hashes = {
        slot: deltas.get(("image_replaced", slot), {}).get("expected_new_sha256", fig.get("sha256"))
        for slot, fig in expected_by_id.items()
    }
    hash_counts = Counter(f["sha256"] for f in new if f.get("sha256"))
    allowed_counts = Counter(sha for sha in planned_hashes.values() if sha)
    for slot, before in expected_by_id.items():
        after = actual_by_id.get(slot)
        if not after:
            report.add("ERROR", "FIGURE_SLOT_MISSING", slot)
            continue
        delta = deltas.get(("image_replaced", slot))
        expected_hash = planned_hashes[slot]
        actual_hash = after.get("sha256")
        if delta and not delta.get("expected_new_sha256"):
            report.used_deltas.add(("image_replaced", slot))
            report.add("WARN", "APPROVED_IMAGE_REQUIRES_HASH", slot, actual=actual_hash)
        elif not expected_hash or not actual_hash:
            report.add("WARN", "IMAGE_BYTES_UNAVAILABLE", slot)
        elif actual_hash != expected_hash:
            swapped = actual_hash in allowed_counts or hash_counts[actual_hash] > 1
            report.add("ERROR", "SWAPPED_OR_DUPLICATE_IMAGE" if swapped else "WRONG_IMAGE_HASH",
                       slot, expected=expected_hash, actual=actual_hash)
            if delta:
                report.used_deltas.add(("image_replaced", slot))
        elif delta:
            report.approve(delta, "IMAGE_REPLACED", slot, actual=actual_hash)
        else:
            report.add("PASS", "FIGURE_BYTES", slot, sha256=before["sha256"])


def check_captions(expected, actual, report):
    for slot, rule in expected["caption_checks"].items():
        caption = actual["captions"].get(slot)
        if caption is None:
            report.add("ERROR", "CAPTION_MISSING", slot)
            continue
        report.check(rule["symbols"] == caption["symbols"] and rule["stars"] == caption["stars"],
                     "CAPTION_SYMBOLS", slot, expected=rule, actual={
                         "symbols": caption["symbols"], "stars": caption["stars"]})
        if caption["escaped_markup"] > rule.get("escaped_markup", 0):
            report.add("ERROR", "CAPTION_LITERAL_MARKUP", slot)
        if caption["direct_italic_cjk"]:
            report.add("WARN", "CAPTION_ITALIC_CJK_REVIEW", slot,
                       text=caption["direct_italic_cjk"])


def check_references(expected, actual, deltas, report):
    original = expected["references"]
    current = actual["references"]
    before = {item["key"]: item for item in original}
    after = {item["key"]: item for item in current}
    if len(before) != len(original) or len(after) != len(current):
        report.add("ERROR", "AMBIGUOUS_REFERENCE_IDENTITY", "references")
        return
    delta = deltas.get(("references_changed", "references"))
    cfg = delta or {}
    added = set(cfg.get("added_ref_keys", []))
    removed = set(cfg.get("removed_ref_keys", []))
    if (removed - before.keys()) or (added & before.keys()) or (added & removed):
        raise ValueError("Invalid reference delta: the additions or removals do not match the baseline.")
    wanted = (before.keys() | added) - removed
    same_set = after.keys() == wanted
    report.check(same_set, "REFERENCE_SET", "references", missing=sorted(wanted - after.keys()),
                 unexpected=sorted(after.keys() - wanted))
    stable_text = all(compact(before[k]["text"]) == compact(after[k]["text"])
                      for k in before.keys() & after.keys())
    report.check(stable_text, "RETAINED_REFERENCE_TEXT", "references")
    retitled = {
        str(before[key]["number"]): after[key]["number"]
        for key in before.keys() & after.keys()
    }
    unchanged_numbers = all(int(old) == new for old, new in retitled.items())
    numbered = [item["number"] for item in current]
    report.check(numbered == list(range(1, len(current) + 1)), "REFERENCE_NUMBERING", "references")
    report.check(unchanged_numbers or cfg.get("renumber_allowed", False), "REFERENCE_RENUMBER",
                 "references", old_to_new=dict(sorted(retitled.items(), key=lambda pair: int(pair[0]))))
    cited = list(dict.fromkeys(n for item in actual["citations"] for n in item["numbers"]))
    dangling = sorted(set(cited) - set(numbered))
    uncited = sorted(set(numbered) - set(cited))
    report.check(not dangling, "CITATION_TARGETS", "references", dangling=dangling)
    if uncited:
        report.add("ERROR" if expected.get("require_all_references_cited") else "WARN",
                   "UNCITED_REFERENCES", "references", uncited=uncited)
    if cited != sorted(cited):
        report.add("ERROR" if expected.get("require_first_citation_order") else "WARN",
                   "FIRST_CITATION_ORDER", "references", first_occurrences=cited)
    if delta:
        report.used_deltas.add(("references_changed", "references"))
        if same_set and stable_text and (unchanged_numbers or cfg.get("renumber_allowed")):
            report.approve(delta, "REFERENCE_DELTA_APPLIED", "references")
        if not unchanged_numbers:
            report.add("WARN", "RENUMBERED_CITATION_CONTEXT_REVIEW", "references",
                       note="Check claim-to-reference correspondence in revised prose.")


def check_pending(expected, actual, deltas, report):
    remaining = Counter((p["section"], p["text"], p["color"]) for p in actual["pending"])
    for item in expected["pending"]:
        key = (item["section"], item["text"], item["color"])
        delta = deltas.get(("placeholder_resolved", item["id"]))
        if delta:
            report.used_deltas.add(("placeholder_resolved", item["id"]))
            replacement = delta.get("expected_text")
            section = delta.get("target_section", item["section"])
            found = replacement and any(
                p["section"] == section and replacement in p["text"] for p in actual["paragraphs"]
            )
            if found and not any(x["text"] == item["text"] for x in actual["pending"]):
                report.approve(delta, "APPROVED_RESOLVED", item["id"], section=section)
            else:
                report.add("ERROR", "APPROVED_PLACEHOLDER_REPLACEMENT_MISSING", item["id"],
                           section=section, expected=replacement)
        elif remaining[key]:
            remaining[key] -= 1
            report.add("WARN", "PENDING_RETAINED", item["id"], text=item["text"])
        else:
            report.add("ERROR", "UNAPPROVED_PLACEHOLDER_LOST", item["id"],
                       section=item["section"], text=item["text"])
    for (section, text, color), count in remaining.items():
        if count:
            report.add("WARN", "UNTRACKED_PLACEHOLDER", section, text=text, color=color, count=count)


def verify(baseline, path):
    if baseline.get("schema_version") != SCHEMA_VERSION:
        raise ValueError("Unsupported baseline schema_version.")
    if not re.fullmatch(r"[0-9a-f]{64}", baseline["source"]["sha256"]):
        raise ValueError("The baseline needs the source manuscript SHA-256.")
    expected = baseline["expected"]
    names = [RESULT_NUMBER.sub("", h["text"]) for h in expected["result_headings"]]
    actual = read_docx(path, names)
    deltas = index_deltas(baseline)
    report = Report()
    optional_review_rules = (
        "numerical_facts_lock", "section_scope_rules", "terminology_and_claims_guard",
        "group_significance_truth", "comments_resolution_log",
    )
    for field in optional_review_rules:
        if baseline.get(field) or expected.get(field):
            report.add("WARN", "RULE_REQUIRES_MANUAL_REVIEW", field)
    if source_file := baseline["source"].get("file"):
        source_path = Path(source_file)
        if source_path.is_file():
            report.check(digest(source_path.read_bytes()) == baseline["source"]["sha256"],
                         "SOURCE_BASELINE_HASH", "source")
        else:
            report.add("WARN", "SOURCE_UNAVAILABLE", "source", file=source_file)
    check_headings(expected, actual, deltas, report)
    check_figures(expected, actual, deltas, report)
    check_captions(expected, actual, report)
    report.check([table["cells"] for table in expected["tables"]] ==
                 [table["cells"] for table in actual["tables"]], "TABLE_CELLS", "tables",
                 expected_count=len(expected["tables"]), actual_count=len(actual["tables"]))
    check_references(expected, actual, deltas, report)
    check_pending(expected, actual, deltas, report)
    for key in deltas.keys() - report.used_deltas:
        report.add("ERROR", "APPROVED_DELTA_NOT_APPLIED", key[1], kind=key[0])
    counts = dict(Counter(finding["status"] for finding in report.findings))
    return {"file": str(path), "sha256": actual["sha256"], "stage": baseline.get("stage", "draft"),
            "counts": counts, "findings": report.findings}


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    extract = commands.add_parser("extract")
    extract.add_argument("input", type=Path)
    extract.add_argument("--baseline-candidate", action="store_true")
    extract.add_argument("--result-heading", action="append", default=[])
    check = commands.add_parser("verify")
    check.add_argument("input", type=Path)
    check.add_argument("--baseline", type=Path, required=True)
    for command in (extract, check):
        command.add_argument("-o", "--output", type=Path)
    args = parser.parse_args(argv)
    try:
        inputs = [args.input.resolve()]
        if args.command == "verify":
            inputs.append(args.baseline.resolve())
        if args.output and (args.output.suffix.lower() != ".json" or args.output.resolve() in inputs):
            raise ValueError("The output must be a separate .json file.")
        if args.command == "extract":
            suffix = args.input.suffix.lower()
            if suffix == ".docx":
                result = read_docx(args.input, args.result_heading)
                if args.baseline_candidate:
                    result = baseline_candidate(result)
            elif suffix == ".pdf" and not args.baseline_candidate:
                result = read_pdf(args.input)
            else:
                raise ValueError("Use a .docx input for a baseline, or .docx/.pdf for extraction.")
        else:
            baseline = json.loads(args.baseline.read_text(encoding="utf-8-sig"))
            result = verify(baseline, args.input)
        data = json.dumps(result, ensure_ascii=False, indent=2) + "\n"
        if args.output:
            args.output.write_text(data, encoding="utf-8")
        else:
            print(data, end="")
        return 1 if result.get("counts", {}).get("ERROR") else 0
    except (OSError, BadZipFile, ET.ParseError, ValueError, KeyError, TypeError) as exc:
        print(f"manuscript-qa: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
