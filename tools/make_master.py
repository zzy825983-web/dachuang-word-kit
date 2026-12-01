"""Maintainer-only: distill a de-identified master from the supplied Word file."""
import argparse
from copy import deepcopy
import hashlib
import json
from pathlib import Path
import re
import sys
from xml.dom import minidom

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "skills/dachuang-word/scripts"))
from wordml import children, first, text, paragraph, cell_slot, read_docx, write_docx, signature_hash

KEYS = ("purpose", "content", "related_work", "innovation", "route", "schedule", "foundation")


def main(source, output):
    parts, doc = read_docx(source)
    original_signature = signature_hash(doc)
    body = first(doc.documentElement, "w:body")
    tables = children(body, "w:tbl")
    if len(tables) != 8 or len(children(tables[1], "w:tr")) != 19:
        raise ValueError("原件结构与已核对的母版不符，不能猜测字段映射")
    cover = children(tables[0], "w:tr")
    mapping = {0: {1: "blank"}, 1: {1: "project.title"},
               2: {1: "leader.name", 3: "leader.phone"}, 3: {1: "project.college"},
               4: {1: "leader.student_id", 3: "project.major_class"},
               5: {1: "advisor_names"}, 6: {1: "apply_date"}, 7: {1: "period"}}
    for row, cells in mapping.items():
        for col, key in cells.items():
            cell_slot(children(cover[row], "w:tc")[col], key)
    basic = children(tables[1], "w:tr")
    mapping = {0: {1: "project.title"}, 1: {1: "project.level"}, 2: {1: "project.type"},
               3: {1: "discipline"}, 4: {1: "amount_yuan", 3: "period"},
               5: {1: "leader.name", 3: "leader.gender", 5: "leader.ethnicity", 7: "birth_month"},
               6: {1: "leader.student_id", 3: "leader_contact"}, 7: {1: "advisor_names", 3: "advisor_contacts"},
               8: {1: "summary"}, 9: {1: "background.leader_experience"},
               10: {1: "background.advisor_projects"}, 11: {1: "background.advisor_support"}}
    for row, cells in mapping.items():
        for col, key in cells.items():
            cell_slot(children(basic[row], "w:tc")[col], key)
    for row in range(13, 19):
        for col, key in enumerate(("name", "student_id", "major_class", "college", "role"), 1):
            cell_slot(children(basic[row], "w:tc")[col], f"member.{row-13}.{key}")
    research_cell = children(children(tables[2], "w:tr")[0], "w:tc")[0]
    paragraphs = children(research_cell, "w:p")
    headings = [p for p in paragraphs if re.match(r"^[（(][一二三四五六七][）)]", text(p).strip())]
    if len(headings) != 7:
        raise ValueError("无法唯一识别七个原始分节")
    normal = paragraphs[1].cloneNode(True)
    image_p = next((p for p in paragraphs if p.getElementsByTagName("w:drawing")), normal)
    caption_p = next((p for p in paragraphs if re.match(r"^图\s*\d", text(p).strip())), normal)
    # Preserve a source paragraph prototype for images/captions, without source media/text.
    patterns = doc.cloneNode(True)
    pb = first(patterns.documentElement, "w:body")
    for node in list(pb.childNodes):
        pb.removeChild(node)
    for p in (image_p, caption_p):
        pb.appendChild(patterns.importNode(paragraph(p, "{{pattern}}"), True))
    for p in paragraphs:
        research_cell.removeChild(p)
    for key, heading in zip(KEYS, headings):
        research_cell.appendChild(heading.cloneNode(True))
        research_cell.appendChild(paragraph(normal, "{{section." + key + "}}"))
    budget = children(tables[3], "w:tr")
    for col, key in ((1, "total"), (3, "first_stage"), (4, "second_stage")):
        cell_slot(children(budget[2], "w:tc")[col], "budget." + key)
    for row, key in ((4, "business.0"), (5, "business.1"), (6, "business.2"), (7, "business.3"), (8, "business.4"),
                     (9, "equipment"), (10, "trial"), (11, "materials")):
        for col, field in ((1, "amount"), (2, "purpose"), (3, "first_stage"), (4, "second_stage")):
            cell_slot(children(budget[row], "w:tc")[col], "item." + key + "." + field)
    # Do not retain old data, pictures, external links, author metadata or custom XML.
    keep = {"[Content_Types].xml", "_rels/.rels", "word/document.xml", "word/_rels/document.xml.rels",
            "word/footer1.xml", "word/footer2.xml", "word/endnotes.xml", "word/footnotes.xml",
            "word/theme/theme1.xml", "word/settings.xml", "word/numbering.xml", "word/styles.xml",
            "word/fontTable.xml", "word/webSettings.xml"}
    parts = {name: value for name, value in parts.items() if name in keep}
    for name in ("_rels/.rels", "word/_rels/document.xml.rels"):
        tree = minidom.parseString(parts[name])
        for relation in list(tree.getElementsByTagName("Relationship")):
            target = relation.getAttribute("Target")
            full = ("word/" if name.startswith("word/") else "") + target
            if relation.getAttribute("TargetMode") == "External" or full not in keep:
                relation.parentNode.removeChild(relation)
        parts[name] = tree.toxml(encoding="UTF-8")
    content = minidom.parseString(parts["[Content_Types].xml"])
    for node in list(content.getElementsByTagName("Override")):
        if node.getAttribute("PartName").lstrip("/") not in keep:
            node.parentNode.removeChild(node)
    parts["[Content_Types].xml"] = content.toxml(encoding="UTF-8")
    for name in ("word/footnotes.xml", "word/endnotes.xml"):
        tree = minidom.parseString(parts[name])
        for node in list(children(tree.documentElement)):
            if int(node.getAttribute("w:id") or "0") > 0:
                node.parentNode.removeChild(node)
        parts[name] = tree.toxml(encoding="UTF-8")
    for tag in ("w:commentRangeStart", "w:commentRangeEnd", "w:commentReference", "w:bookmarkStart", "w:bookmarkEnd"):
        for node in list(doc.getElementsByTagName(tag)):
            node.parentNode.removeChild(node)
    if signature_hash(doc) != original_signature:
        raise AssertionError("原件表格/单元格/分节属性发生改变")
    output.mkdir(parents=True, exist_ok=True)
    write_docx(output / "master.docx", parts, doc)
    (output / "patterns.xml").write_bytes(patterns.toxml(encoding="UTF-8"))
    manifest = {"source_sha256": hashlib.sha256(Path(source).read_bytes()).hexdigest(),
                "master_sha256": hashlib.sha256((output / "master.docx").read_bytes()).hexdigest(),
                "layout_signature": original_signature, "table_count": 8, "member_slots": 6,
                "paper_twips": [12240, 15840], "note": "原 Word 的实际 Letter 纸型；未重新设计，未捆绑历史内容或字体"}
    (output / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2)+"\n", encoding="utf-8")
    print(output / "master.docx")
    print("原件与去标识母版：全部表格、单元格和分节几何属性一致")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("source")
    parser.add_argument("output")
    args = parser.parse_args()
    main(args.source, Path(args.output))
