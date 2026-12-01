"""
Bidirectional sync between Piano_Cambi_Scena_Mamma_Mia_DX.docx and piano_cambi_scena.json.
Uses ONLY Python stdlib (zipfile + xml.etree.ElementTree) so it runs in seconds on GitHub Actions
while preserving 100% of the original Word styles, margins, column widths, borders, and shading.

Usage:
  python scripts/sync_json_to_docx.py --to-json   # DOCX -> piano_cambi_scena.json
  python scripts/sync_json_to_docx.py --to-docx   # piano_cambi_scena.json -> DOCX (updates cells in-place)
"""
import argparse
import copy
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOCX_PATH = os.path.join(ROOT, "Piano_Cambi_Scena_Mamma_Mia_DX.docx")
JSON_PATH = os.path.join(ROOT, "piano_cambi_scena.json")

W_URI = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_URI = "http://www.w3.org/XML/1998/namespace"
NS = {"w": W_URI}
W = "{" + W_URI + "}"
XML_SPACE = "{" + XML_URI + "}space"

# Register common Office namespaces so ET preserves clean prefixes when serializing
COMMON_NS = {
    "wpc": "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
    "cx": "http://schemas.microsoft.com/office/drawing/2014/chartex",
    "cx1": "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "o": "urn:schemas-microsoft-com:office:office",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "v": "urn:schemas-microsoft-com:vml",
    "wp14": "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "w10": "urn:schemas-microsoft-com:office:word",
    "w": W_URI,
    "w14": "http://schemas.microsoft.com/office/word/2010/wordprocessingml",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordprocessingml",
    "w16cid": "http://schemas.microsoft.com/office/word/2016/wordprocessingml/cid",
    "w16se": "http://schemas.microsoft.com/office/word/2016/wordprocessingml/se",
    "wpg": "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
    "wpi": "http://schemas.microsoft.com/office/word/2010/wordprocessingInk",
    "wne": "http://schemas.microsoft.com/office/word/2006/wordml",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
}
for prefix, uri in COMMON_NS.items():
    ET.register_namespace(prefix, uri)


def parse_cell(tc):
    paras = []
    for p in tc.findall("w:p", NS):
        runs = []
        for r in p.findall("w:r", NS):
            t = "".join(x.text or "" for x in r.findall("w:t", NS))
            if not t:
                continue
            rPr = r.find("w:rPr", NS)
            hl = None
            bold = False
            italic = False
            if rPr is not None:
                hl_el = rPr.find("w:highlight", NS)
                if hl_el is not None:
                    hl = hl_el.attrib.get(W + "val")
                b_el = rPr.find("w:b", NS)
                if b_el is not None and b_el.attrib.get(W + "val", "true") not in ("0", "false"):
                    bold = True
                i_el = rPr.find("w:i", NS)
                if i_el is not None and i_el.attrib.get(W + "val", "true") not in ("0", "false"):
                    italic = True
            if runs and runs[-1]["hl"] == hl and runs[-1]["bold"] == bold and runs[-1]["italic"] == italic:
                runs[-1]["text"] += t
            else:
                runs.append({"text": t, "hl": hl, "bold": bold, "italic": italic})
        paras.append(runs)
    while paras and not any(r["text"].strip() for r in paras[-1]):
        paras.pop()
    return paras


def docx_to_json(docx_path=DOCX_PATH, json_path=JSON_PATH):
    with zipfile.ZipFile(docx_path, "r") as z:
        xml_content = z.read("word/document.xml")
    root = ET.fromstring(xml_content)
    tbl = root.find(".//w:tbl", NS)
    rows_el = tbl.findall("w:tr", NS)

    headers = []
    for tc in rows_el[0].findall("w:tc", NS):
        txt = "\n".join("".join(r["text"] for r in p) for p in parse_cell(tc)).strip()
        headers.append(txt)

    rows = []
    for tr in rows_el[1:]:
        cells_rich = [parse_cell(tc) for tc in tr.findall("w:tc", NS)]
        cells_plain = ["\n".join("".join(r["text"] for r in p) for p in c).strip() for c in cells_rich]
        rows.append({
            "num": int(cells_plain[0]),
            "scene": " ".join(cells_plain[1].split()),
            "cue": cells_plain[2],
            "entrano": cells_plain[3],
            "oggetti": cells_plain[4],
            "spostano": cells_plain[5],
            "escono": cells_plain[6],
            "tipo": cells_plain[7],
            "note": cells_plain[8],
            "cells_rich": cells_rich,
        })

    payload = {"headers": headers, "rows": rows}
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    print(f"Exported {len(rows)} rows -> {json_path}")
    return payload


def json_to_docx(json_path=JSON_PATH, docx_path=DOCX_PATH, out_path=None):
    if out_path is None:
        out_path = docx_path
    with open(json_path, "r", encoding="utf-8") as f:
        data = json.load(f)

    # Read original DOCX archive in memory
    with zipfile.ZipFile(docx_path, "r") as zin:
        entries = [(info, zin.read(info.filename)) for info in zin.infolist()]
        doc_xml_bytes = zin.read("word/document.xml")

    # Also register any namespace declarations present in original document.xml
    for event, elem in ET.iterparse(io_bytes(doc_xml_bytes), events=["start-ns"]):
        prefix, uri = elem
        if prefix:
            ET.register_namespace(prefix, uri)

    root = ET.fromstring(doc_xml_bytes)
    tbl = root.find(".//w:tbl", NS)
    rows_el = tbl.findall("w:tr", NS)
    data_rows = data["rows"]

    # Update each row in-place, preserving row properties (trPr) and cell properties (tcPr)
    # and template paragraph/run properties!
    for idx, row_obj in enumerate(data_rows):
        tr_idx = idx + 1
        if tr_idx >= len(rows_el):
            break
        tr = rows_el[tr_idx]
        tcs = tr.findall("w:tc", NS)
        cells_rich = row_obj["cells_rich"]

        for c_i, tc in enumerate(tcs):
            if c_i >= len(cells_rich):
                continue
            # Preserve existing pPr and base rPr (font/size) from first paragraph/run in cell if present
            orig_p = tc.find("w:p", NS)
            template_pPr = copy.deepcopy(orig_p.find("w:pPr", NS)) if (orig_p is not None and orig_p.find("w:pPr", NS) is not None) else None
            orig_r = orig_p.find("w:r", NS) if orig_p is not None else None
            template_rPr = copy.deepcopy(orig_r.find("w:rPr", NS)) if (orig_r is not None and orig_r.find("w:rPr", NS) is not None) else None
            if template_rPr is not None:
                # Strip per-run highlight/bold/italic from base template so we set exact JSON values
                for tag in ("w:highlight", "w:b", "w:bCs", "w:i", "w:iCs"):
                    el = template_rPr.find(tag, NS)
                    if el is not None:
                        template_rPr.remove(el)

            # Remove all existing w:p children from tc (keeping w:tcPr intact!)
            for old_p in list(tc.findall("w:p", NS)):
                tc.remove(old_p)

            paras = cells_rich[c_i]
            if not paras:
                # Word requires at least one <w:p> inside every <w:tc>
                p_el = ET.SubElement(tc, W + "p")
                if template_pPr is not None:
                    p_el.append(copy.deepcopy(template_pPr))
                continue

            for runs in paras:
                p_el = ET.SubElement(tc, W + "p")
                if template_pPr is not None:
                    p_el.append(copy.deepcopy(template_pPr))
                for run in runs:
                    txt = run.get("text", "")
                    if txt == "":
                        continue
                    r_el = ET.SubElement(p_el, W + "r")
                    rPr = copy.deepcopy(template_rPr) if template_rPr is not None else ET.Element(W + "rPr")
                    if run.get("bold"):
                        ET.SubElement(rPr, W + "b")
                    if run.get("italic"):
                        ET.SubElement(rPr, W + "i")
                    hl = run.get("hl")
                    if hl in ("green", "yellow", "red"):
                        hl_el = ET.SubElement(rPr, W + "highlight")
                        hl_el.set(W + "val", hl)
                    if len(rPr) > 0:
                        r_el.append(rPr)
                    t_el = ET.SubElement(r_el, W + "t")
                    if txt.startswith(" ") or txt.endswith(" ") or "  " in txt:
                        t_el.set(XML_SPACE, "preserve")
                    t_el.text = txt

    new_xml = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    tmp_path = out_path + ".tmp"
    with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for info, content in entries:
            if info.filename == "word/document.xml":
                zout.writestr(info, new_xml)
            else:
                zout.writestr(info, content)
    os.replace(tmp_path, out_path)
    print(f"Updated DOCX ({len(data_rows)} rows) -> {out_path}")


def io_bytes(b):
    import io
    return io.BytesIO(b)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--to-json", action="store_true")
    ap.add_argument("--to-docx", action="store_true")
    args = ap.parse_args()
    if args.to_json:
        docx_to_json()
    elif args.to_docx:
        json_to_docx()
    else:
        ap.print_help()
        sys.exit(1)
