"""Lossless DOCX extractor for empirical paper review.

Handles Word Track Changes (<w:ins>/<w:del>, including inside OMML math),
tables (with gridSpan), footnotes, comments, and embedded images.

Usage:
    python extract_docx.py <input.docx> <output_dir>
"""
import os
import sys
import zipfile
import xml.etree.ElementTree as ET

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}
W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"


def omml_to_text(elem, mode="accepted"):
    local = elem.tag.split("}")[-1] if "}" in elem.tag else elem.tag
    if local == "del":
        if mode == "accepted":
            return ""
        return "{-DEL:" + "".join(omml_to_text(c, mode) for c in elem) + "-}"
    if local == "ins":
        inner = "".join(omml_to_text(c, mode) for c in elem)
        return f"{{+INS:{inner}+}}" if mode == "markup" else inner
    if local == "t":
        return elem.text or ""
    if local == "delText":
        return (elem.text or "") if mode == "markup" else ""
    if local == "f":
        num, den = elem.find("m:num", NS), elem.find("m:den", NS)
        return f"({omml_to_text(num, mode)})/({omml_to_text(den, mode)})" if num is not None and den is not None else ""
    if local == "sSub":
        e, sub = elem.find("m:e", NS), elem.find("m:sub", NS)
        return f"{omml_to_text(e, mode)}_{{{omml_to_text(sub, mode)}}}"
    if local == "sSup":
        e, sup = elem.find("m:e", NS), elem.find("m:sup", NS)
        return f"{omml_to_text(e, mode)}^{{{omml_to_text(sup, mode)}}}"
    if local == "sSubSup":
        e, sub, sup = elem.find("m:e", NS), elem.find("m:sub", NS), elem.find("m:sup", NS)
        return f"{omml_to_text(e, mode)}_{{{omml_to_text(sub, mode)}}}^{{{omml_to_text(sup, mode)}}}"
    if local == "nary":
        chr_el = elem.find("m:naryPr/m:chr", NS)
        sym = chr_el.attrib.get(f"{M_NS}val", "∑") if chr_el is not None else "∑"
        sub, sup, e = elem.find("m:sub", NS), elem.find("m:sup", NS), elem.find("m:e", NS)
        s = sym
        if sub is not None and omml_to_text(sub, mode).strip():
            s += f"_{{{omml_to_text(sub, mode)}}}"
        if sup is not None and omml_to_text(sup, mode).strip():
            s += f"^{{{omml_to_text(sup, mode)}}}"
        s += f" {omml_to_text(e, mode)}" if e is not None else ""
        return s
    if local == "rad":
        deg, e = elem.find("m:deg", NS), elem.find("m:e", NS)
        if deg is not None and omml_to_text(deg, mode).strip():
            return f"root({omml_to_text(deg, mode)}, {omml_to_text(e, mode)})"
        return f"sqrt({omml_to_text(e, mode)})"
    if local == "d":
        beg_el = elem.find("m:dPr/m:begChr", NS)
        end_el = elem.find("m:dPr/m:endChr", NS)
        beg = beg_el.attrib.get(f"{M_NS}val", "(") if beg_el is not None else "("
        end = end_el.attrib.get(f"{M_NS}val", ")") if end_el is not None else ")"
        inner = ",".join(omml_to_text(c, mode) for c in elem.findall("m:e", NS))
        return f"{beg}{inner}{end}"
    return "".join(omml_to_text(child, mode) for child in elem)


def extract_run_text(r_elem, mode="accepted"):
    parts = []
    hl_el = r_elem.find("w:rPr/w:highlight", NS)
    hl = hl_el.attrib.get(f"{W_NS}val") if hl_el is not None else None
    for child in r_elem:
        local = child.tag.split("}")[-1]
        if local == "t":
            parts.append(child.text or "")
        elif local == "delText" and mode == "markup":
            parts.append(child.text or "")
        elif local == "tab":
            parts.append("\t")
        elif local == "br":
            parts.append("\n")
        elif local == "footnoteReference":
            parts.append(f"[FN:{child.attrib.get(f'{W_NS}id', '?')}]")
        elif local == "drawing":
            for b in child.findall(".//a:blip", NS):
                rid = b.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
                if rid:
                    parts.append(f"[IMG:{rid}]")
    text = "".join(parts)
    if not text:
        return ""
    if mode == "markup" and hl and hl != "none":
        return f"{{HL:{hl}|{text}}}"
    return text


def extract_para_child(elem, mode="accepted"):
    local = elem.tag.split("}")[-1]
    if local == "r":
        return extract_run_text(elem, mode)
    if local in ("oMath", "oMathPara"):
        return f" $${omml_to_text(elem, mode)}$$ "
    if local == "ins":
        inner = "".join(extract_para_child(c, mode) for c in elem)
        return f"{{+INS:{inner}+}}" if mode == "markup" else inner
    if local == "del":
        if mode == "markup":
            return "{-DEL:" + "".join(extract_para_child(c, mode) for c in elem) + "-}"
        return ""
    return ""


def extract_para(p_elem, mode="accepted", rels=None):
    parts = []
    for child in p_elem:
        local = child.tag.split("}")[-1]
        if local == "r":
            parts.append(extract_run_text(child, mode))
        elif local == "ins":
            author = child.attrib.get(f"{W_NS}author", "")
            inner = "".join(extract_para_child(c, mode) for c in child)
            parts.append(f"{{+INS({author}):{inner}+}}" if mode == "markup" else inner)
        elif local == "del" and mode == "markup":
            author = child.attrib.get(f"{W_NS}author", "")
            inner = "".join(extract_para_child(c, mode) for c in child)
            parts.append(f"{{-DEL({author}):{inner}-}}")
        elif local in ("oMath", "oMathPara"):
            parts.append(f" $${omml_to_text(child, mode)}$$ ")
        elif local == "hyperlink":
            parts.append("".join(extract_para_child(c, mode) for c in child))
    text = "".join(parts)
    if rels:
        for rid, target in rels.items():
            text = text.replace(f"[IMG:{rid}]", f"[IMAGE: {os.path.basename(target)}]")
    return text.strip()


def extract_table(tbl_elem, mode="accepted", rels=None):
    rows = []
    for tr in tbl_elem.findall("w:tr", NS):
        cells = []
        for tc in tr.findall("w:tc", NS):
            c_texts = [t for p in tc.findall("w:p", NS) if (t := extract_para(p, mode, rels))]
            cell_str = " / ".join(c_texts).replace("|", "\\|").replace("\n", " ")
            gs = tc.find("w:tcPr/w:gridSpan", NS)
            span = int(gs.attrib.get(f"{W_NS}val", "1")) if gs is not None else 1
            cells.append(cell_str)
            cells.extend(["(merged)"] * (span - 1))
        rows.append(cells)
    if not rows:
        return ""
    max_cols = max(len(r) for r in rows)
    norm_rows = [r + [""] * (max_cols - len(r)) for r in rows]
    lines = [
        "| " + " | ".join(norm_rows[0]) + " |",
        "| " + " | ".join(["---"] * max_cols) + " |",
    ]
    lines.extend("| " + " | ".join(r) + " |" for r in norm_rows[1:])
    return "\n".join(lines)


def dump_docx(docx_path, out_dir):
    os.makedirs(out_dir, exist_ok=True)
    img_dir = os.path.join(out_dir, "images")
    os.makedirs(img_dir, exist_ok=True)

    with zipfile.ZipFile(docx_path) as z:
        names = z.namelist()
        rels = {}
        if "word/_rels/document.xml.rels" in names:
            for rel in ET.fromstring(z.read("word/_rels/document.xml.rels")):
                target = rel.attrib.get("Target", "")
                if "media/" in target:
                    rels[rel.attrib.get("Id")] = target
                    src = "word/" + target.lstrip("/") if not target.startswith("word/") else target
                    if src in names:
                        with open(os.path.join(img_dir, os.path.basename(target)), "wb") as f:
                            f.write(z.read(src))

        root = ET.fromstring(z.read("word/document.xml"))
        body = root.find("w:body", NS)
        n_ins = len(root.findall(".//w:ins", NS))
        n_del = len(root.findall(".//w:del", NS))
        n_math = len(root.findall(".//m:oMath", NS))
        n_tbl = len(body.findall("w:tbl", NS))

        footnotes_md, comments_md = [], []
        if "word/footnotes.xml" in names:
            for fn in ET.fromstring(z.read("word/footnotes.xml")).findall("w:footnote", NS):
                if fn.attrib.get(f"{W_NS}type", "") in ("separator", "continuationSeparator"):
                    continue
                ftext = " ".join(extract_para(p, "accepted") for p in fn.findall("w:p", NS)).strip()
                if ftext:
                    footnotes_md.append(f"- **[FN:{fn.attrib.get(f'{W_NS}id', '')}]**: {ftext}")
        if "word/comments.xml" in names:
            for c in ET.fromstring(z.read("word/comments.xml")).findall("w:comment", NS):
                ctext = " ".join(extract_para(p, "accepted") for p in c.findall("w:p", NS))
                comments_md.append(f"- **[Comment {c.attrib.get(f'{W_NS}id', '')} | {c.attrib.get(f'{W_NS}author', '')}]**: {ctext}")

        def build(mode):
            out = [
                f"# Extracted from: {os.path.basename(docx_path)} (mode={mode})",
                f"> Stats: tables={n_tbl}, oMath={n_math}, ins={n_ins}, del={n_del}, comments={len(comments_md)}, footnotes={len(footnotes_md)}",
                "",
            ]
            p_idx, t_idx = 0, 0
            for child in body:
                local = child.tag.split("}")[-1]
                if local == "p":
                    txt = extract_para(child, mode, rels)
                    if txt:
                        p_idx += 1
                        out.extend([f"[P{p_idx:03d}] {txt}", ""])
                elif local == "tbl":
                    t_idx += 1
                    out.extend([f"### [TABLE {t_idx}]", extract_table(child, mode, rels), ""])
            if footnotes_md:
                out.extend(["## Footnotes", *footnotes_md, ""])
            if comments_md:
                out.extend(["## Word Comments", *comments_md, ""])
            return "\n".join(out)

        clean_path = os.path.join(out_dir, "manuscript_clean.md")
        markup_path = os.path.join(out_dir, "manuscript_markup.md")
        with open(clean_path, "w", encoding="utf-8") as f:
            f.write(build("accepted"))
        with open(markup_path, "w", encoding="utf-8") as f:
            f.write(build("markup"))

        print(f"OK: {clean_path} | tables={n_tbl}, oMath={n_math}, ins={n_ins}, del={n_del}, images={len(rels)}")


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: python extract_docx.py <input.docx> <output_dir>")
        sys.exit(1)
    dump_docx(sys.argv[1], sys.argv[2])
