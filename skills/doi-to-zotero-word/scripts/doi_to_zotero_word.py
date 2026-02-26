#!/usr/bin/env python3
import argparse
import json
import re
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple
from urllib import error, parse, request

from docx import Document

DOI_RE = re.compile(r"10\.\d{4,9}/[^\s\]\)\}\>,;，。；]+", re.IGNORECASE)
REF_HEADER_RE = re.compile(r"^(#{1,6})\s*.*(参考文献|references?)", re.IGNORECASE)
REF_LINE_RE = re.compile(r"^\[(\d+)\]\s*(.+)$")
CITE_BLOCK_RE = re.compile(r"\[([0-9][0-9\s,\-;，；–—~]*)\](?!\()")
CITATION_KEY_LINE_RE = re.compile(r"^citation key:\s*(.+)$", re.IGNORECASE)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Convert DOI-based references in markdown/docx to Zotero collection items "
            "and output a Word docx with editable Zotero citation fields."
        )
    )
    parser.add_argument("--input-md", default="", help="Input markdown file")
    parser.add_argument("--input-docx", default="", help="Input docx file")
    parser.add_argument(
        "--collection-name",
        default="reviewfordoctor",
        help="Target Zotero collection name (create manually beforehand)",
    )
    parser.add_argument("--collection-key", default="", help="Target Zotero collection key")
    parser.add_argument("--api-base", default="http://localhost:23119", help="Zotero local API base")
    parser.add_argument("--user-id", default="0", help="Local API user id path component")
    parser.add_argument("--out-prefix", default="tmp/doi_to_zotero_word", help="Output file prefix")
    parser.add_argument("--batch-size", type=int, default=25, help="saveItems batch size")
    parser.add_argument("--resolve-timeout", type=int, default=12, help="Timeout per DOI resolver request")
    parser.add_argument("--max-resolve-workers", type=int, default=8, help="Concurrent DOI resolver workers")
    parser.add_argument(
        "--keep-reference-section",
        action="store_true",
        help="Keep original reference section in scan document (default: remove)",
    )
    args = parser.parse_args()
    if bool(args.input_md) == bool(args.input_docx):
        raise SystemExit("Provide exactly one of --input-md or --input-docx")
    return args


def api_request(
    method: str,
    url: str,
    body: Optional[bytes] = None,
    headers: Optional[Dict[str, str]] = None,
    timeout: int = 30,
) -> Tuple[int, Dict[str, str], bytes]:
    req_headers = {
        "Zotero-API-Version": "3",
        "User-Agent": "doi-to-zotero-word/1.0",
    }
    if headers:
        req_headers.update(headers)
    req_obj = request.Request(url=url, method=method.upper(), data=body, headers=req_headers)
    try:
        with request.urlopen(req_obj, timeout=timeout) as resp:
            return resp.status, dict(resp.headers.items()), resp.read()
    except error.HTTPError as exc:
        return exc.code, dict(exc.headers.items()) if exc.headers else {}, exc.read()


def parse_json(raw: bytes) -> Optional[object]:
    text = raw.decode("utf-8", errors="replace").strip()
    if not text:
        return None
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        return None


def normalize_doi(raw: str) -> str:
    return raw.strip().rstrip(").,;，。；]")


def extract_doi_from_text(text: str) -> Optional[str]:
    if "未检索到" in text.lower():
        return None
    match = DOI_RE.search(text)
    if not match:
        return None
    return normalize_doi(match.group(0))


def expand_number_group(group: str) -> List[int]:
    normalized = (
        group.replace("，", ",")
        .replace("；", ";")
        .replace("–", "-")
        .replace("—", "-")
        .replace("~", "-")
    )
    values: List[int] = []
    for token in re.split(r"[;,]\s*|\s+", normalized.strip()):
        token = token.strip()
        if not token:
            continue
        if "-" in token:
            left, right = token.split("-", 1)
            if left.isdigit() and right.isdigit():
                start = int(left)
                end = int(right)
                if start <= end:
                    values.extend(range(start, end + 1))
                else:
                    values.extend(range(end, start + 1))
                continue
        if token.isdigit():
            values.append(int(token))
    return values


def first_string(value: object) -> str:
    if isinstance(value, str):
        return value.strip()
    if isinstance(value, list):
        for item in value:
            if isinstance(item, str) and item.strip():
                return item.strip()
    return ""


def normalize_brackets(text: str) -> str:
    return (
        text.replace("［", "[")
        .replace("］", "]")
        .replace("【", "[")
        .replace("】", "]")
    )


def parse_reference_number_line(line: str) -> Optional[Tuple[int, str]]:
    line = normalize_brackets(line.strip())
    patterns = [
        r"^\[(\d+)\]\s*(.+)$",
        r"^(\d+)[\.\)]\s*(.+)$",
        r"^（(\d+)）\s*(.+)$",
        r"^\((\d+)\)\s*(.+)$",
    ]
    for pattern in patterns:
        match = re.match(pattern, line)
        if match:
            return int(match.group(1)), match.group(2).strip()
    return None


def find_md_ref_start(lines: List[str]) -> Optional[int]:
    for idx, line in enumerate(lines):
        if REF_HEADER_RE.match(line.strip()):
            return idx
    return None


def parse_md_references(lines: List[str], ref_start: int) -> Dict[int, Dict[str, str]]:
    mapping: Dict[int, Dict[str, str]] = {}
    for line in lines[ref_start + 1 :]:
        stripped = line.strip()
        if not stripped:
            continue
        parsed = parse_reference_number_line(stripped)
        if not parsed:
            continue
        ref_no, ref_text = parsed
        doi = extract_doi_from_text(ref_text)
        mapping[ref_no] = {"reference": ref_text, "doi": doi or ""}
    return mapping


def parse_docx_source(input_docx: Path, keep_reference_section: bool) -> Tuple[Path, List[str], Dict[int, Dict[str, str]], int]:
    doc = Document(str(input_docx))
    paragraphs = list(doc.paragraphs)

    ref_start = None
    for idx, paragraph in enumerate(paragraphs):
        text = paragraph.text.strip()
        if re.search(r"(参考文献|references?)", text, re.IGNORECASE):
            ref_start = idx
            break
    if ref_start is None:
        raise RuntimeError("Could not locate reference section heading in DOCX")

    reference_map: Dict[int, Dict[str, str]] = {}
    for paragraph in paragraphs[ref_start + 1 :]:
        text = normalize_brackets(paragraph.text.strip())
        if not text:
            continue
        parsed = parse_reference_number_line(text)
        if not parsed:
            continue
        ref_no, ref_text = parsed
        doi = extract_doi_from_text(ref_text)
        reference_map[ref_no] = {"reference": ref_text, "doi": doi or ""}

    body_lines = [paragraph.text for paragraph in paragraphs[:ref_start]]

    # Save scan-ready docx with reference section optionally removed.
    for paragraph in doc.paragraphs[:ref_start]:
        replaced_run_level = 0
        for run in paragraph.runs:
            if not run.text or "[" not in run.text:
                continue
            run_text = normalize_brackets(run.text)

            def _replace(match: re.Match) -> str:
                nonlocal replaced_run_level
                nums = expand_number_group(match.group(1))
                if not nums:
                    return match.group(0)
                replaced_run_level += 1
                return "[" + "; ".join(f"@r{n}" for n in nums) + "]"

            run.text = CITE_BLOCK_RE.sub(_replace, run_text)

        # Fallback when markers are split across runs.
        paragraph_text = normalize_brackets(paragraph.text)
        if "[" in paragraph_text:
            new_text = CITE_BLOCK_RE.sub(
                lambda m: "[" + "; ".join(f"@r{n}" for n in expand_number_group(m.group(1))) + "]",
                paragraph_text,
            )
            if new_text != paragraph_text:
                paragraph.text = new_text

    if not keep_reference_section:
        for paragraph in reversed(doc.paragraphs[ref_start:]):
            element = paragraph._element
            element.getparent().remove(element)
            paragraph._p = paragraph._element = None

    scan_docx_path = input_docx.parent / f"{input_docx.stem}_zotero_scan.docx"
    doc.save(str(scan_docx_path))
    return scan_docx_path, body_lines, reference_map, ref_start + 1


def date_from_issued(issued: object) -> str:
    if not isinstance(issued, dict):
        return ""
    parts = issued.get("date-parts")
    if not isinstance(parts, list) or not parts:
        return ""
    first = parts[0]
    if not isinstance(first, list):
        return ""
    values = [str(x) for x in first if isinstance(x, int)]
    if not values:
        return ""
    if len(values) >= 3:
        return f"{values[0]}-{values[1].zfill(2)}-{values[2].zfill(2)}"
    if len(values) == 2:
        return f"{values[0]}-{values[1].zfill(2)}"
    return values[0]


def map_csl_type_to_zotero(csl_type: str) -> str:
    mapping = {
        "article-journal": "journalArticle",
        "article-magazine": "magazineArticle",
        "article-newspaper": "newspaperArticle",
        "paper-conference": "conferencePaper",
        "chapter": "bookSection",
        "book": "book",
        "report": "report",
        "thesis": "thesis",
        "webpage": "webpage",
        "entry-encyclopedia": "encyclopediaArticle",
    }
    return mapping.get(csl_type, "journalArticle")


def csl_creators(csl_obj: Dict[str, object]) -> List[Dict[str, str]]:
    creators: List[Dict[str, str]] = []
    authors = csl_obj.get("author")
    if not isinstance(authors, list):
        return creators
    for author in authors:
        if not isinstance(author, dict):
            continue
        family = str(author.get("family", "")).strip()
        given = str(author.get("given", "")).strip()
        literal = str(author.get("literal", "")).strip()
        if family or given:
            creators.append({"firstName": given, "lastName": family or given, "creatorType": "author"})
        elif literal:
            creators.append({"name": literal, "creatorType": "author"})
    return creators


def build_item_from_csl(
    csl_obj: Dict[str, object], doi: str, citekey: str, ref_no: int, collection_key: str, source: str
) -> Optional[Dict[str, object]]:
    title = first_string(csl_obj.get("title"))
    if not title:
        return None

    item_type = map_csl_type_to_zotero(str(csl_obj.get("type", "")).strip())
    creators = csl_creators(csl_obj)
    date_value = date_from_issued(csl_obj.get("issued"))

    item: Dict[str, object] = {
        "itemType": item_type,
        "title": title,
        "DOI": doi,
        "citationKey": citekey,
        "collections": [collection_key],
        "extra": (
            f"Citation Key: {citekey}\n"
            f"Source Ref Number: [{ref_no}]\n"
            f"Import Source: {source}\n"
            "Import Mode: DOI-first-csl"
        ),
        "tags": [{"tag": "doi-to-zotero-word"}],
    }

    if creators:
        item["creators"] = creators
    if date_value:
        item["date"] = date_value

    publication_title = first_string(csl_obj.get("container-title"))
    if publication_title:
        item["publicationTitle"] = publication_title
    volume = first_string(csl_obj.get("volume"))
    issue = first_string(csl_obj.get("issue"))
    pages = first_string(csl_obj.get("page"))
    url = first_string(csl_obj.get("URL"))
    abstract_note = first_string(csl_obj.get("abstract"))
    language = first_string(csl_obj.get("language"))
    publisher = first_string(csl_obj.get("publisher"))

    if volume:
        item["volume"] = volume
    if issue:
        item["issue"] = issue
    if pages:
        item["pages"] = pages
    if url:
        item["url"] = url
    if abstract_note:
        item["abstractNote"] = abstract_note
    if language:
        item["language"] = language
    if publisher and item_type in {"book", "report", "thesis"}:
        item["publisher"] = publisher
    return item


def resolve_doi_crossref(doi: str, timeout: int) -> Tuple[Optional[Dict[str, object]], str]:
    encoded = parse.quote(doi, safe="")
    url = f"https://api.crossref.org/works/{encoded}"
    status, _, raw = api_request("GET", url, timeout=timeout)
    if status >= 400:
        return None, f"crossref-http-{status}"
    payload = parse_json(raw)
    if not isinstance(payload, dict):
        return None, "crossref-nonjson"
    message = payload.get("message")
    if not isinstance(message, dict):
        return None, "crossref-no-message"

    csl_obj: Dict[str, object] = {"type": "article-journal"}
    work_type = message.get("type")
    if work_type == "proceedings-article":
        csl_obj["type"] = "paper-conference"
    elif work_type == "book-chapter":
        csl_obj["type"] = "chapter"
    elif work_type == "book":
        csl_obj["type"] = "book"
    elif work_type == "posted-content":
        csl_obj["type"] = "report"

    csl_obj["title"] = message.get("title", [])
    csl_obj["container-title"] = message.get("container-title", [])
    csl_obj["volume"] = message.get("volume", "")
    csl_obj["issue"] = message.get("issue", "")
    csl_obj["page"] = message.get("page", "")
    csl_obj["URL"] = message.get("URL", "")
    csl_obj["language"] = message.get("language", "")
    csl_obj["publisher"] = message.get("publisher", "")
    if isinstance(message.get("abstract"), str):
        csl_obj["abstract"] = message.get("abstract")
    if isinstance(message.get("issued"), dict):
        csl_obj["issued"] = message.get("issued")
    elif isinstance(message.get("created"), dict):
        csl_obj["issued"] = message.get("created")

    authors = message.get("author", [])
    if isinstance(authors, list):
        csl_authors = []
        for author in authors:
            if not isinstance(author, dict):
                continue
            family = str(author.get("family", "")).strip()
            given = str(author.get("given", "")).strip()
            name = str(author.get("name", "")).strip()
            if family or given:
                csl_authors.append({"family": family, "given": given})
            elif name:
                csl_authors.append({"literal": name})
        if csl_authors:
            csl_obj["author"] = csl_authors

    if not first_string(csl_obj.get("title")):
        return None, "crossref-no-title"
    return csl_obj, "crossref-api"


def resolve_doi_datacite(doi: str, timeout: int) -> Tuple[Optional[Dict[str, object]], str]:
    encoded = parse.quote(doi, safe="")
    url = f"https://api.datacite.org/dois/{encoded}"
    status, _, raw = api_request("GET", url, timeout=timeout)
    if status >= 400:
        return None, f"datacite-http-{status}"
    payload = parse_json(raw)
    if not isinstance(payload, dict):
        return None, "datacite-nonjson"
    data_obj = payload.get("data")
    if not isinstance(data_obj, dict):
        return None, "datacite-no-data"
    attrs = data_obj.get("attributes")
    if not isinstance(attrs, dict):
        return None, "datacite-no-attributes"

    csl_obj: Dict[str, object] = {"type": "report"}
    titles = attrs.get("titles", [])
    if isinstance(titles, list):
        title_values = []
        for title_obj in titles:
            if isinstance(title_obj, dict):
                value = str(title_obj.get("title", "")).strip()
                if value:
                    title_values.append(value)
        if title_values:
            csl_obj["title"] = title_values

    creators = attrs.get("creators", [])
    if isinstance(creators, list):
        csl_authors = []
        for creator in creators:
            if not isinstance(creator, dict):
                continue
            family = str(creator.get("familyName", "")).strip()
            given = str(creator.get("givenName", "")).strip()
            literal = str(creator.get("name", "")).strip()
            if family or given:
                csl_authors.append({"family": family, "given": given})
            elif literal:
                csl_authors.append({"literal": literal})
        if csl_authors:
            csl_obj["author"] = csl_authors

    publisher = str(attrs.get("publisher", "")).strip()
    if publisher:
        csl_obj["publisher"] = publisher
    year = attrs.get("publicationYear")
    if isinstance(year, int):
        csl_obj["issued"] = {"date-parts": [[year]]}
    url_value = str(attrs.get("url", "")).strip()
    if url_value:
        csl_obj["URL"] = url_value

    if not first_string(csl_obj.get("title")):
        return None, "datacite-no-title"
    return csl_obj, "datacite-api"


def resolve_doi_openalex(doi: str, timeout: int) -> Tuple[Optional[Dict[str, object]], str]:
    encoded = parse.quote(f"https://doi.org/{doi}", safe="")
    url = f"https://api.openalex.org/works/{encoded}"
    status, _, raw = api_request("GET", url, timeout=timeout)
    if status >= 400:
        return None, f"openalex-http-{status}"
    payload = parse_json(raw)
    if not isinstance(payload, dict):
        return None, "openalex-nonjson"

    csl_obj: Dict[str, object] = {"type": "article-journal"}
    title = str(payload.get("display_name", "")).strip()
    if title:
        csl_obj["title"] = [title]
    host_venue = payload.get("host_venue")
    if isinstance(host_venue, dict):
        venue = str(host_venue.get("display_name", "")).strip()
        if venue:
            csl_obj["container-title"] = [venue]
    pages = str(payload.get("biblio", {}).get("first_page", "")).strip() if isinstance(payload.get("biblio"), dict) else ""
    if pages:
        last = str(payload.get("biblio", {}).get("last_page", "")).strip()
        csl_obj["page"] = f"{pages}-{last}" if last else pages

    year = payload.get("publication_year")
    if isinstance(year, int):
        csl_obj["issued"] = {"date-parts": [[year]]}

    authorships = payload.get("authorships")
    if isinstance(authorships, list):
        csl_authors = []
        for auth in authorships:
            if not isinstance(auth, dict):
                continue
            author_obj = auth.get("author")
            if not isinstance(author_obj, dict):
                continue
            name = str(author_obj.get("display_name", "")).strip()
            if name:
                csl_authors.append({"literal": name})
        if csl_authors:
            csl_obj["author"] = csl_authors

    if not first_string(csl_obj.get("title")):
        return None, "openalex-no-title"
    return csl_obj, "openalex-api"


def resolve_doi_csl(doi: str, timeout: int) -> Tuple[Optional[Dict[str, object]], str]:
    encoded = parse.quote(doi, safe="/")
    status, headers, raw = api_request(
        "GET",
        f"https://doi.org/{encoded}",
        headers={"Accept": "application/vnd.citationstyles.csl+json"},
        timeout=timeout,
    )
    if status == 200:
        payload = parse_json(raw)
        if isinstance(payload, dict):
            return payload, "doi.org-csljson"

    # Fallback chain
    for resolver in (resolve_doi_crossref, resolve_doi_datacite, resolve_doi_openalex):
        obj, src = resolver(doi, timeout)
        if obj:
            return obj, src

    if status >= 400:
        return None, f"doi.org-http-{status}"
    if "json" in headers.get("Content-Type", "").lower():
        payload = parse_json(raw)
        if isinstance(payload, dict):
            return payload, "doi.org-json"
    return None, "doi.org-nonjson"


def find_collection_key(api_base: str, user_id: str, collection_name: str) -> str:
    status, _, raw = api_request(
        "GET", f"{api_base}/api/users/{parse.quote(user_id)}/collections?limit=300"
    )
    if status >= 400:
        raise RuntimeError(f"Failed to list collections: HTTP {status}")
    payload = parse_json(raw)
    if not isinstance(payload, list):
        raise RuntimeError("Unexpected collection list response")
    target = collection_name.strip().lower()
    for item in payload:
        data = item.get("data", {}) if isinstance(item, dict) else {}
        if not isinstance(data, dict):
            continue
        name = str(data.get("name", "")).strip().lower()
        key = data.get("key")
        if name == target and isinstance(key, str):
            return key
    raise RuntimeError(f"Collection not found: {collection_name}")


def fetch_collection_items(api_base: str, user_id: str, collection_key: str) -> List[Dict]:
    items: List[Dict] = []
    start = 0
    while True:
        status, _, raw = api_request(
            "GET",
            f"{api_base}/api/users/{parse.quote(user_id)}/collections/{parse.quote(collection_key)}/items?limit=100&start={start}",
        )
        if status >= 400:
            raise RuntimeError(f"Failed to fetch collection items: HTTP {status}")
        payload = parse_json(raw)
        if not isinstance(payload, list):
            raise RuntimeError("Unexpected collection items response")
        items.extend(payload)
        if len(payload) < 100:
            break
        start += 100
    return items


def extract_citation_key(extra: str) -> Optional[str]:
    for line in extra.splitlines():
        match = CITATION_KEY_LINE_RE.match(line.strip())
        if match:
            return match.group(1).strip()
    return None


def existing_citekey_map(items: List[Dict]) -> Dict[str, str]:
    mapping: Dict[str, str] = {}
    for item in items:
        data = item.get("data", {}) if isinstance(item, dict) else {}
        if not isinstance(data, dict):
            continue
        key = data.get("key")
        if not isinstance(key, str):
            continue
        citekey = data.get("citationKey")
        if isinstance(citekey, str):
            citekey = citekey.strip()
        else:
            extra = data.get("extra", "")
            citekey = extract_citation_key(extra) if isinstance(extra, str) else None
        if citekey and citekey not in mapping:
            mapping[citekey] = key
    return mapping


def post_save_items(api_base: str, items: List[Dict[str, object]]) -> Tuple[bool, int, str]:
    payload = json.dumps({"items": items}, ensure_ascii=False).encode("utf-8")
    status, _, raw = api_request(
        "POST",
        f"{api_base}/connector/saveItems",
        body=payload,
        headers={"Content-Type": "application/json"},
    )
    return status < 400, status, raw.decode("utf-8", errors="replace").strip()


def build_scan_markdown(body_lines: List[str], available_refs: Set[int]) -> Tuple[str, int, List[int]]:
    replaced = 0
    skipped: Set[int] = set()
    out: List[str] = []

    for line in body_lines:
        line = normalize_brackets(line)
        def _replace(match: re.Match) -> str:
            nonlocal replaced
            numbers = expand_number_group(match.group(1))
            if not numbers:
                return match.group(0)
            if all(n in available_refs for n in numbers):
                replaced += 1
                return "[" + "; ".join(f"@r{n}" for n in numbers) + "]"
            for n in numbers:
                if n not in available_refs:
                    skipped.add(n)
            return match.group(0)

        out.append(CITE_BLOCK_RE.sub(_replace, line))

    return "\n".join(out).rstrip() + "\n", replaced, sorted(skipped)


def run_cmd(cmd: List[str]) -> None:
    completed = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True)
    if completed.returncode != 0:
        raise RuntimeError(f"Command failed ({completed.returncode}): {' '.join(cmd)}\n{completed.stdout}")


def main() -> None:
    args = parse_args()
    script_dir = Path(__file__).resolve().parent
    out_prefix = Path(args.out_prefix).resolve()
    out_prefix.parent.mkdir(parents=True, exist_ok=True)

    if args.input_md:
        input_path = Path(args.input_md).resolve()
        if not input_path.exists():
            raise RuntimeError(f"Input markdown not found: {input_path}")
        lines = input_path.read_text(encoding="utf-8").splitlines()
        ref_start = find_md_ref_start(lines)
        if ref_start is None:
            raise RuntimeError("Could not find markdown reference section heading")
        body_lines = lines[:ref_start]
        reference_map = parse_md_references(lines, ref_start)
        scan_docx_path = out_prefix.with_name(out_prefix.name + "_zotero_scan.docx")
    else:
        input_path = Path(args.input_docx).resolve()
        if not input_path.exists():
            raise RuntimeError(f"Input DOCX not found: {input_path}")
        scan_docx_detected, body_lines, reference_map, ref_line_no = parse_docx_source(
            input_path, args.keep_reference_section
        )
        ref_start = ref_line_no - 1
        scan_docx_path = out_prefix.with_name(out_prefix.name + "_zotero_scan.docx")
        scan_docx_detected.replace(scan_docx_path)

    if not reference_map:
        raise RuntimeError("No numbered references parsed from reference section")

    collection_key = args.collection_key.strip() or find_collection_key(
        args.api_base, args.user_id, args.collection_name
    )

    used_refs: Set[int] = set()
    for line in body_lines:
        for match in CITE_BLOCK_RE.finditer(line):
            used_refs.update(expand_number_group(match.group(1)))

    items = fetch_collection_items(args.api_base, args.user_id, collection_key)
    existing_map = existing_citekey_map(items)

    planned: List[Dict[str, object]] = []
    unresolved: Dict[int, str] = {}
    resolution_log: Dict[int, Dict[str, str]] = {}
    available_refs: Set[int] = set()
    resolve_targets: List[Tuple[int, str, str]] = []

    for ref_no in sorted(used_refs):
        citekey = f"r{ref_no}"
        if citekey in existing_map:
            available_refs.add(ref_no)
            resolution_log[ref_no] = {"status": "existing", "source": "collection-citekey"}
            continue

        ref_entry = reference_map.get(ref_no)
        if not ref_entry:
            unresolved[ref_no] = "missing-reference-entry"
            continue
        doi = ref_entry.get("doi", "").strip()
        if not doi:
            unresolved[ref_no] = "missing-doi"
            continue
        resolve_targets.append((ref_no, doi, citekey))

    if resolve_targets:
        workers = max(1, min(args.max_resolve_workers, len(resolve_targets)))
        with ThreadPoolExecutor(max_workers=workers) as executor:
            futures = {
                executor.submit(resolve_doi_csl, doi, args.resolve_timeout): (ref_no, doi, citekey)
                for ref_no, doi, citekey in resolve_targets
            }
            for future in as_completed(futures):
                ref_no, doi, citekey = futures[future]
                try:
                    csl_obj, source = future.result()
                except Exception as exc:
                    unresolved[ref_no] = f"resolve-exception:{exc}"
                    resolution_log[ref_no] = {"status": "resolve-exception", "source": "exception"}
                    continue
                if not csl_obj:
                    unresolved[ref_no] = f"resolve-failed:{source}"
                    resolution_log[ref_no] = {"status": "resolve-failed", "source": source}
                    continue
                item = build_item_from_csl(csl_obj, doi, citekey, ref_no, collection_key, source)
                if not item:
                    unresolved[ref_no] = "resolved-no-title"
                    resolution_log[ref_no] = {"status": "resolved-no-title", "source": source}
                    continue
                planned.append(item)
                available_refs.add(ref_no)
                resolution_log[ref_no] = {"status": "resolved", "source": source}

    imported_batches: List[Dict[str, object]] = []
    if planned:
        for idx in range(0, len(planned), args.batch_size):
            chunk = planned[idx : idx + args.batch_size]
            ok, status, message = post_save_items(args.api_base, chunk)
            imported_batches.append(
                {
                    "batch_index": (idx // args.batch_size) + 1,
                    "count": len(chunk),
                    "ok": ok,
                    "status": status,
                    "message": message,
                }
            )
            if not ok:
                raise RuntimeError(f"saveItems failed: HTTP {status} {message}")

    # Build scan docx if markdown input.
    scan_md_path = out_prefix.with_name(out_prefix.name + "_zotero_scan.md")
    if args.input_md:
        scan_text, replaced_blocks, skipped_refs = build_scan_markdown(body_lines, available_refs)
        scan_md_path.write_text(scan_text, encoding="utf-8")
        run_cmd(["python3", str(script_dir / "md_to_docx_basic.py"), str(scan_md_path), str(scan_docx_path)])
    else:
        replaced_blocks = 0
        skipped_refs: List[int] = []
        if args.input_docx:
            # Re-parse body for replacement statistics in docx mode.
            scan_doc = Document(str(scan_docx_path))
            for paragraph in scan_doc.paragraphs:
                replaced_blocks += len(re.findall(r"\[@r\d+", paragraph.text))

    field_docx_path = out_prefix.with_name(out_prefix.name + "_zotero_fields.docx")
    field_report_path = out_prefix.with_name(out_prefix.name + "_zotero_field_report.json")
    run_cmd(
        [
            "python3",
            str(script_dir / "docx_citekey_to_zotero_fields.py"),
            str(scan_docx_path),
            str(field_docx_path),
            "--collection-key",
            collection_key,
            "--user-id",
            args.user_id,
            "--report",
            str(field_report_path),
        ]
    )

    payload_path = out_prefix.with_name(out_prefix.name + "_doi_payload.json")
    payload_path.write_text(json.dumps({"items": planned}, ensure_ascii=False, indent=2), encoding="utf-8")

    unresolved_detail = {
        ref_no: {
            "reason": reason,
            "reference": reference_map.get(ref_no, {}).get("reference", ""),
            "doi": reference_map.get(ref_no, {}).get("doi", ""),
        }
        for ref_no, reason in unresolved.items()
    }

    report = {
        "input_path": str(input_path),
        "input_type": "md" if args.input_md else "docx",
        "collection_name": args.collection_name,
        "collection_key": collection_key,
        "reference_section_start_line_1based": ref_start + 1,
        "used_reference_numbers": sorted(used_refs),
        "used_reference_count": len(used_refs),
        "existing_citekey_count": len(existing_map),
        "planned_import_count": len(planned),
        "imported_batches": imported_batches,
        "doi_resolution_log": resolution_log,
        "unresolved_references": unresolved_detail,
        "scan_markdown_path": str(scan_md_path) if args.input_md else "",
        "scan_docx_path": str(scan_docx_path),
        "field_docx_path": str(field_docx_path),
        "field_report_path": str(field_report_path),
        "payload_path": str(payload_path),
        "citation_blocks_replaced": replaced_blocks,
        "citation_blocks_skipped_ref_numbers": skipped_refs,
    }

    report_path = out_prefix.with_name(out_prefix.name + "_doi_import_report.json")
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False, indent=2))

if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(json.dumps({"ok": False, "error": str(exc)}, ensure_ascii=False, indent=2))
        sys.exit(1)
