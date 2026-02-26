#!/usr/bin/env python3
import argparse
import copy
import io
import json
import random
import re
import string
import zipfile
from pathlib import Path
from urllib import parse, request

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
NSMAP = {"w": W_NS}

CITE_BLOCK_RE = re.compile(r"\[([^\]]*@[^]]*)\]")
CITEKEY_RE = re.compile(r"@([A-Za-z0-9_:\-\.]+)")


def parse_args():
    parser = argparse.ArgumentParser(
        description="Replace [@citekey] markers in docx with Zotero field codes."
    )
    parser.add_argument("input_docx", help="Input DOCX with [@citekey] markers")
    parser.add_argument("output_docx", help="Output DOCX with Zotero fields")
    parser.add_argument(
        "--collection-key",
        required=True,
        help="Zotero collection key containing manuscript references",
    )
    parser.add_argument(
        "--user-id",
        default="0",
        help="Local Zotero user id for API path (default: 0)",
    )
    parser.add_argument(
        "--api-base",
        default="http://localhost:23119",
        help="Zotero local API base URL",
    )
    parser.add_argument(
        "--api-version",
        default="3",
        help="Zotero API version header (default: 3)",
    )
    parser.add_argument(
        "--strict",
        action="store_true",
        help="Fail if any citekey in document cannot be resolved",
    )
    parser.add_argument(
        "--report",
        default="",
        help="Optional path to write JSON conversion report",
    )
    return parser.parse_args()


def api_get_json(url, api_version):
    req = request.Request(
        url,
        headers={
            "Zotero-API-Version": api_version,
            "User-Agent": "zotero-docx-field-converter/1.0",
        },
    )
    with request.urlopen(req, timeout=30) as resp:
        return json.loads(resp.read().decode("utf-8"))


def extract_citation_key(data_obj):
    citation_key = data_obj.get("citationKey")
    if citation_key:
        return citation_key.strip()
    extra = data_obj.get("extra", "")
    for line in extra.splitlines():
        if line.lower().startswith("citation key:"):
            return line.split(":", 1)[1].strip()
    return None


def build_mapping(api_base, user_id, collection_key, api_version):
    url = (
        f"{api_base}/api/users/{parse.quote(str(user_id))}/collections/"
        f"{parse.quote(collection_key)}/items?limit=500"
    )
    items = api_get_json(url, api_version)
    mapping = {}
    library_id = None
    for item in items:
        data_obj = item.get("data", {})
        item_key = data_obj.get("key")
        citekey = extract_citation_key(data_obj)
        if library_id is None:
            library_id = item.get("library", {}).get("id")
        if not citekey or not item_key:
            continue
        # Keep first occurrence; collection should be curated.
        if citekey not in mapping:
            mapping[citekey] = item_key
    if library_id is None:
        library_id = 0
    return mapping, library_id


def random_citation_id(length=8):
    alphabet = string.ascii_lowercase + string.digits
    return "".join(random.choice(alphabet) for _ in range(length))


def make_text_run(segment, ref_run):
    import xml.etree.ElementTree as ET

    run = ET.Element(f"{{{W_NS}}}r")
    rpr = ref_run.find("w:rPr", NSMAP)
    if rpr is not None:
        run.append(copy.deepcopy(rpr))
    text = ET.SubElement(run, f"{{{W_NS}}}t")
    if segment.startswith(" ") or segment.endswith(" "):
        text.set(f"{{{XML_NS}}}space", "preserve")
    text.text = segment
    return run


def make_run_with_style(ref_run):
    import xml.etree.ElementTree as ET

    run = ET.Element(f"{{{W_NS}}}r")
    rpr = ref_run.find("w:rPr", NSMAP)
    if rpr is not None:
        run.append(copy.deepcopy(rpr))
    return run


def make_citation_field_runs(citekeys, mapping, library_id, ref_run):
    import xml.etree.ElementTree as ET

    citation_items = []
    unresolved = []
    for key in citekeys:
        item_key = mapping.get(key)
        if not item_key:
            unresolved.append(key)
            continue
        uri = f"http://zotero.org/users/{library_id}/items/{item_key}"
        citation_items.append(
            {
                "id": item_key,
                "uris": [uri],
                "uri": uri,
            }
        )

    display = "[" + "; ".join(citekeys) + "]"
    csl = {
        "citationID": random_citation_id(),
        "properties": {
            "formattedCitation": display,
            "plainCitation": display,
            "noteIndex": 0,
        },
        "citationItems": citation_items,
        "schema": "https://github.com/citation-style-language/schema/raw/master/csl-citation.json",
    }
    instr = "ADDIN ZOTERO_ITEM CSL_CITATION " + json.dumps(csl, ensure_ascii=False)

    # Use complex fields instead of w:fldSimple for better Word compatibility.
    run_begin = make_run_with_style(ref_run)
    fld_begin = ET.SubElement(run_begin, f"{{{W_NS}}}fldChar")
    fld_begin.set(f"{{{W_NS}}}fldCharType", "begin")
    fld_begin.set(f"{{{W_NS}}}dirty", "true")

    run_instr = make_run_with_style(ref_run)
    instr_text = ET.SubElement(run_instr, f"{{{W_NS}}}instrText")
    instr_text.set(f"{{{XML_NS}}}space", "preserve")
    instr_text.text = " " + instr

    run_sep = make_run_with_style(ref_run)
    fld_sep = ET.SubElement(run_sep, f"{{{W_NS}}}fldChar")
    fld_sep.set(f"{{{W_NS}}}fldCharType", "separate")

    run_disp = make_run_with_style(ref_run)
    text = ET.SubElement(run_disp, f"{{{W_NS}}}t")
    text.text = display

    run_end = make_run_with_style(ref_run)
    fld_end = ET.SubElement(run_end, f"{{{W_NS}}}fldChar")
    fld_end.set(f"{{{W_NS}}}fldCharType", "end")

    return [run_begin, run_instr, run_sep, run_disp, run_end], unresolved


def split_text_with_markers(text):
    parts = []
    last = 0
    for match in CITE_BLOCK_RE.finditer(text):
        if match.start() > last:
            parts.append(("text", text[last : match.start()]))
        raw = match.group(1)
        keys = CITEKEY_RE.findall(raw)
        parts.append(("cite", keys if keys else [match.group(0)]))
        last = match.end()
    if last < len(text):
        parts.append(("text", text[last:]))
    return parts


def convert_document_xml(xml_bytes, mapping, library_id, strict=False):
    import xml.etree.ElementTree as ET

    ET.register_namespace("w", W_NS)
    root = ET.fromstring(xml_bytes)
    unresolved_all = set()
    replaced_count = 0

    for paragraph in root.findall(".//w:p", NSMAP):
        runs = list(paragraph.findall("w:r", NSMAP))
        for run in runs:
            t_node = run.find("w:t", NSMAP)
            if t_node is None or not t_node.text:
                continue
            text = t_node.text
            if not CITE_BLOCK_RE.search(text):
                continue

            parts = split_text_with_markers(text)
            insertion = []
            local_replaced = 0
            for kind, payload in parts:
                if kind == "text":
                    if payload:
                        insertion.append(make_text_run(payload, run))
                else:
                    citekeys = payload
                    field_nodes, unresolved = make_citation_field_runs(
                        citekeys, mapping, library_id, run
                    )
                    insertion.extend(field_nodes)
                    local_replaced += 1
                    for key in unresolved:
                        unresolved_all.add(key)

            if local_replaced == 0:
                continue

            children = list(paragraph)
            idx = children.index(run)
            paragraph.remove(run)
            for offset, node in enumerate(insertion):
                paragraph.insert(idx + offset, node)
            replaced_count += local_replaced

    if strict and unresolved_all:
        missing = ", ".join(sorted(unresolved_all))
        raise RuntimeError(f"Unresolved citekeys: {missing}")

    xml_out = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    return xml_out, replaced_count, sorted(unresolved_all)


def convert_docx(input_docx, output_docx, mapping, library_id, strict=False):
    with zipfile.ZipFile(input_docx, "r") as zin:
        doc_xml = zin.read("word/document.xml")
        xml_new, replaced_count, unresolved = convert_document_xml(
            doc_xml, mapping, library_id, strict=strict
        )
        with zipfile.ZipFile(output_docx, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = xml_new if item.filename == "word/document.xml" else zin.read(item.filename)
                zout.writestr(item, data)
    return replaced_count, unresolved


def main():
    args = parse_args()
    input_docx = Path(args.input_docx).resolve()
    output_docx = Path(args.output_docx).resolve()
    mapping, library_id = build_mapping(
        args.api_base, args.user_id, args.collection_key, args.api_version
    )

    replaced_count, unresolved = convert_docx(
        input_docx,
        output_docx,
        mapping,
        library_id,
        strict=args.strict,
    )

    report = {
        "input_docx": str(input_docx),
        "output_docx": str(output_docx),
        "collection_key": args.collection_key,
        "library_id": library_id,
        "mapping_count": len(mapping),
        "replaced_markers": replaced_count,
        "unresolved_citekeys": unresolved,
    }

    print(json.dumps(report, ensure_ascii=False, indent=2))
    if args.report:
        Path(args.report).write_text(
            json.dumps(report, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )


if __name__ == "__main__":
    main()
