"""Small, format-preserving WordprocessingML helpers; standard library only."""
from copy import deepcopy
import hashlib
import json
import re
from xml.dom import minidom
from zipfile import ZipFile, ZIP_DEFLATED


def children(node, tag=None):
    return [x for x in node.childNodes if x.nodeType == x.ELEMENT_NODE and (tag is None or x.tagName == tag)]


def first(node, tag):
    return next(iter(children(node, tag)), None)


def text(node):
    return "".join(t.firstChild.nodeValue if t.firstChild else "" for t in node.getElementsByTagName("w:t"))


def element(doc, tag, attrs=None):
    e = doc.createElement(tag)
    for key, value in (attrs or {}).items():
        e.setAttribute(key, str(value))
    return e


def paragraph(prototype, value, bold=False):
    """Keep the original pPr and rPr, change only the content runs."""
    p = prototype.cloneNode(True)
    doc = p.ownerDocument
    run = next((r for r in p.getElementsByTagName("w:r") if first(r, "w:rPr") is not None), None)
    rpr = first(run, "w:rPr").cloneNode(True) if run is not None else None
    for child in list(p.childNodes):
        if child.nodeType != child.ELEMENT_NODE or child.tagName != "w:pPr":
            p.removeChild(child)
    for i, segment in enumerate(re.split(r"\*\*(.*?)\*\*", str(value), flags=re.S)):
        if not segment:
            continue
        r = element(doc, "w:r")
        props = rpr.cloneNode(True) if rpr is not None else element(doc, "w:rPr")
        if bold or i % 2:
            for name in ("w:b", "w:bCs"):
                old = first(props, name)
                if old is not None:
                    props.removeChild(old)
                props.appendChild(element(doc, name))
        if props.childNodes:
            r.appendChild(props)
        t = element(doc, "w:t", {"xml:space": "preserve"})
        t.appendChild(doc.createTextNode(segment.replace("\r", "").replace("\n", " ")))
        r.appendChild(t)
        p.appendChild(r)
    if not p.getElementsByTagName("w:r"):
        r = element(doc, "w:r")
        if rpr is not None:
            r.appendChild(rpr)
        p.appendChild(r)
    return p


def cell_slot(cell, key):
    ps = children(cell, "w:p")
    prototype = next((p for p in ps if text(p).strip()), ps[0])
    for p in ps:
        cell.removeChild(p)
    cell.appendChild(paragraph(prototype, "{{" + key + "}}"))


def normalize(node):
    if node is None:
        return None
    return [node.tagName, sorted((k, node.getAttribute(k)) for k in node.attributes.keys()),
            [normalize(x) for x in children(node)]]


def layout_signature(document):
    """Geometry and all original table/cell properties, without any filled text."""
    body = first(document.documentElement, "w:body")
    tables = []
    for table in children(body, "w:tbl"):
        tables.append({"table": normalize(first(table, "w:tblPr")), "grid": normalize(first(table, "w:tblGrid")),
                       "rows": [{"row": normalize(first(row, "w:trPr")),
                                 "cells": [normalize(first(cell, "w:tcPr")) for cell in children(row, "w:tc")]}
                                for row in children(table, "w:tr")]})
    return {"sections": [normalize(x) for x in document.getElementsByTagName("w:sectPr")], "tables": tables}


def signature_hash(document):
    return hashlib.sha256(json.dumps(layout_signature(document), ensure_ascii=False, sort_keys=True).encode()).hexdigest()


def read_docx(path):
    with ZipFile(path) as z:
        parts = {name: z.read(name) for name in z.namelist()}
    return parts, minidom.parseString(parts["word/document.xml"])


def write_docx(path, parts, document):
    parts = dict(parts)
    parts["word/document.xml"] = document.toxml(encoding="UTF-8")
    with ZipFile(path, "w", ZIP_DEFLATED) as z:
        for name, value in parts.items():
            z.writestr(name, value)
