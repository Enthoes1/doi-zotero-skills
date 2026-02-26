#!/usr/bin/env python3
import argparse
import json
import re
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from difflib import SequenceMatcher
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from urllib import error, parse, request

from docx import Document

DOI_RE = re.compile(r"10\.[0-9]{4,9}/[^\s\]\)\}>,;，。；]+", re.IGNORECASE)
REF_HEADER_MD_RE = re.compile(r"^#{1,6}\s*.*(参考文献|references?|bibliography|文献来源)", re.IGNORECASE)
REF_HEADER_PLAIN_RE = re.compile(r"^(参考文献|references?|bibliography|文献来源)\s*$", re.IGNORECASE)
CITE_BLOCK_RE = re.compile(r"\[([0-9][0-9\s,;，；\-–—~]*)\]")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Normalize mixed reference styles and resolve missing DOI to produce a "
            "DOI-annotated markdown manuscript."
        )
    )
    parser.add_argument("--input-md", default="", help="Input markdown file")
    parser.add_argument("--input-docx", default="", help="Input docx file")
    parser.add_argument("--out-prefix", default="tmp/reference_to_doi", help="Output prefix")
    parser.add_argument(
        "--title-search",
        choices=["crossref", "off"],
        default="crossref",
        help="Resolve missing DOI from bibliographic text",
    )
    parser.add_argument("--min-score", type=float, default=0.60, help="Minimum confidence for inferred DOI")
    parser.add_argument("--resolve-timeout", type=int, default=12, help="Timeout per DOI search request")
    parser.add_argument("--max-resolve-workers", type=int, default=6, help="Concurrent DOI resolver workers")
    args = parser.parse_args()
    if bool(args.input_md) == bool(args.input_docx):
        raise SystemExit("Provide exactly one of --input-md or --input-docx")
    return args


def api_request(url: str, timeout: int = 12) -> Tuple[int, bytes]:
    req = request.Request(
        url,
        method="GET",
        headers={
            "User-Agent": "reference-to-doi/1.0",
            "Accept": "application/json",
        },
    )
    try:
        with request.urlopen(req, timeout=timeout) as resp:
            return resp.status, resp.read()
    except error.HTTPError as exc:
        return exc.code, exc.read()


def parse_json(raw: bytes) -> Optional[object]:
    text = raw.decode("utf-8", errors="replace").strip()
    if not text:
        return None
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        return None


def normalize_brackets(text: str) -> str:
    text = text.replace("［", "[").replace("］", "]").replace("【", "[").replace("】", "]")
    text = text.replace("（", "(").replace("）", ")")
    text = text.replace("[[", "[").replace("]]", "]")
    return text


def normalize_text_for_similarity(text: str) -> str:
    lowered = text.lower()
    lowered = re.sub(r"https?://\S+", " ", lowered)
    lowered = re.sub(r"10\.[0-9]{4,9}/[^\s]+", " ", lowered)
    lowered = re.sub(r"[^\w\u4e00-\u9fff]+", " ", lowered)
    return re.sub(r"\s+", " ", lowered).strip()


def extract_doi(text: str) -> Optional[str]:
    match = DOI_RE.search(text)
    if not match:
        return None
    return match.group(0).rstrip(").,;，。；]")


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
    # Keep order and uniqueness.
    seen = set()
    deduped: List[int] = []
    for value in values:
        if value not in seen:
            seen.add(value)
            deduped.append(value)
    return deduped


def parse_reference_line(line: str) -> Optional[Tuple[List[int], str]]:
    text = normalize_brackets(line.strip())
    if not text:
        return None

    # [1], [1,2,3], [1-3]
    match = re.match(r"^\[([0-9][0-9\s,;\-~]*)\][\.\)]?\s*(.+)$", text)
    if match:
        numbers = expand_number_group(match.group(1))
        if numbers:
            return numbers, match.group(2).strip()

    # 1. / 1)
    match = re.match(r"^(\d+)[\.\)]\s*(.+)$", text)
    if match:
        return [int(match.group(1))], match.group(2).strip()

    # (1)
    match = re.match(r"^\((\d+)\)\s*(.+)$", text)
    if match:
        return [int(match.group(1))], match.group(2).strip()

    return None


def detect_reference_start(lines: List[str]) -> Optional[int]:
    for idx, line in enumerate(lines):
        stripped = line.strip()
        if REF_HEADER_MD_RE.match(stripped) or REF_HEADER_PLAIN_RE.match(stripped):
            return idx

    # Fallback: detect dense numbered reference block.
    for idx in range(len(lines)):
        window = lines[idx : idx + 20]
        hits = 0
        for candidate in window:
            if parse_reference_line(candidate):
                hits += 1
        if hits >= 4:
            return idx
    return None


def normalize_body_citations(line: str) -> str:
    text = normalize_brackets(line)

    def repl(match: re.Match) -> str:
        nums = expand_number_group(match.group(1))
        if not nums:
            return match.group(0)
        return "[" + ",".join(str(n) for n in nums) + "]"

    return CITE_BLOCK_RE.sub(repl, text)


def guess_title(reference_text: str) -> str:
    text = reference_text
    text = re.sub(r"https?://\S+", " ", text)
    text = re.sub(r"doi\s*:?\s*10\.[0-9]{4,9}/\S+", " ", text, flags=re.IGNORECASE)
    text = DOI_RE.sub(" ", text)
    segments = re.split(r"[。.]\s+", text)
    segments = [segment.strip(" ;,，；") for segment in segments]
    segments = [segment for segment in segments if len(segment) >= 12]
    if segments:
        # Pick the longest non-trivial segment as title candidate.
        segments.sort(key=len, reverse=True)
        return segments[0]
    return re.sub(r"\s+", " ", text).strip()[:240]


def resolve_doi_crossref(reference_text: str, timeout: int, min_score: float) -> Tuple[Optional[str], str, float]:
    query = parse.quote(reference_text)
    url = f"https://api.crossref.org/works?rows=5&query.bibliographic={query}"
    status, raw = api_request(url, timeout=timeout)
    if status >= 400:
        return None, f"search-http-{status}", 0.0

    payload = parse_json(raw)
    if not isinstance(payload, dict):
        return None, "search-nonjson", 0.0
    message = payload.get("message")
    if not isinstance(message, dict):
        return None, "search-no-message", 0.0
    items = message.get("items")
    if not isinstance(items, list) or not items:
        return None, "search-no-match", 0.0

    guessed = normalize_text_for_similarity(guess_title(reference_text))
    best_doi = None
    best_conf = 0.0

    for item in items:
        if not isinstance(item, dict):
            continue
        doi = str(item.get("DOI", "")).strip()
        titles = item.get("title")
        title = ""
        if isinstance(titles, list) and titles:
            title = str(titles[0]).strip()
        score_raw = float(item.get("score", 0.0) or 0.0)
        score_norm = max(0.0, min(score_raw / 100.0, 1.0))

        title_norm = normalize_text_for_similarity(title)
        similarity = SequenceMatcher(None, guessed, title_norm).ratio() if guessed and title_norm else 0.0

        # Blend Crossref rank and textual similarity.
        confidence = 0.6 * score_norm + 0.4 * similarity

        if doi and confidence > best_conf:
            best_conf = confidence
            best_doi = doi

    if not best_doi:
        return None, "search-no-match", 0.0
    if best_conf < min_score:
        return None, "search-low-confidence", best_conf
    return best_doi, "crossref-title-search", best_conf


def parse_input_lines(input_md: str, input_docx: str, out_prefix: Path) -> Tuple[Path, List[str], str]:
    if input_md:
        input_path = Path(input_md).resolve()
        if not input_path.exists():
            raise RuntimeError(f"Input markdown not found: {input_path}")
        lines = input_path.read_text(encoding="utf-8").splitlines()
        return input_path, lines, "md"

    input_path = Path(input_docx).resolve()
    if not input_path.exists():
        raise RuntimeError(f"Input DOCX not found: {input_path}")
    doc = Document(str(input_path))
    lines = [paragraph.text for paragraph in doc.paragraphs]
    source_dump = out_prefix.with_name(out_prefix.name + "_source_dump.md")
    source_dump.parent.mkdir(parents=True, exist_ok=True)
    source_dump.write_text("\n".join(lines).rstrip() + "\n", encoding="utf-8")
    return input_path, lines, "docx"


def main() -> None:
    args = parse_args()
    out_prefix = Path(args.out_prefix).resolve()
    out_prefix.parent.mkdir(parents=True, exist_ok=True)

    input_path, lines, input_type = parse_input_lines(args.input_md, args.input_docx, out_prefix)
    ref_start = detect_reference_start(lines)
    if ref_start is None:
        raise RuntimeError("Could not locate reference section")

    body_lines = [normalize_body_citations(line) for line in lines[:ref_start]]
    header_line = lines[ref_start].strip() if ref_start < len(lines) else "## References"
    reference_lines = lines[ref_start + 1 :]

    # Parse references.
    ref_map: Dict[int, Dict[str, str]] = {}
    parse_warnings: List[str] = []
    for line in reference_lines:
        parsed = parse_reference_line(line)
        if not parsed:
            continue
        numbers, ref_text = parsed
        for number in numbers:
            if number in ref_map:
                # Keep first hit for deterministic behavior.
                continue
            ref_map[number] = {"reference": ref_text, "doi": extract_doi(ref_text) or ""}

    if not ref_map:
        raise RuntimeError("No numbered references parsed from reference section")

    resolution_log: Dict[int, Dict[str, object]] = {}
    unresolved: Dict[int, Dict[str, str]] = {}

    resolve_targets: List[Tuple[int, str]] = []
    for ref_no in sorted(ref_map):
        doi = ref_map[ref_no]["doi"]
        if doi:
            resolution_log[ref_no] = {"status": "existing", "source": "reference-text", "confidence": 1.0}
        else:
            if args.title_search == "off":
                unresolved[ref_no] = {
                    "reason": "missing-doi",
                    "reference": ref_map[ref_no]["reference"],
                    "doi": "",
                }
                resolution_log[ref_no] = {"status": "missing-doi", "source": "none", "confidence": 0.0}
            else:
                resolve_targets.append((ref_no, ref_map[ref_no]["reference"]))

    if resolve_targets and args.title_search == "crossref":
        workers = max(1, min(args.max_resolve_workers, len(resolve_targets)))
        with ThreadPoolExecutor(max_workers=workers) as executor:
            futures = {
                executor.submit(
                    resolve_doi_crossref,
                    reference_text,
                    args.resolve_timeout,
                    args.min_score,
                ): (ref_no, reference_text)
                for ref_no, reference_text in resolve_targets
            }
            for future in as_completed(futures):
                ref_no, reference_text = futures[future]
                try:
                    doi, source, confidence = future.result()
                except Exception as exc:
                    unresolved[ref_no] = {
                        "reason": f"search-error:{exc}",
                        "reference": reference_text,
                        "doi": "",
                    }
                    resolution_log[ref_no] = {
                        "status": "search-error",
                        "source": "crossref",
                        "confidence": 0.0,
                    }
                    continue

                if not doi:
                    unresolved[ref_no] = {
                        "reason": source,
                        "reference": reference_text,
                        "doi": "",
                    }
                    resolution_log[ref_no] = {
                        "status": "unresolved",
                        "source": source,
                        "confidence": round(confidence, 4),
                    }
                    continue

                ref_map[ref_no]["doi"] = doi
                resolution_log[ref_no] = {
                    "status": "resolved",
                    "source": source,
                    "confidence": round(confidence, 4),
                }

    # Build DOI-annotated reference lines.
    out_reference_lines: List[str] = []
    for ref_no in sorted(ref_map):
        ref_text = ref_map[ref_no]["reference"].strip()
        doi = ref_map[ref_no]["doi"].strip()
        if doi and not extract_doi(ref_text):
            ref_text = f"{ref_text} DOI: {doi}"
        out_reference_lines.append(f"[{ref_no}] {ref_text}")

    # Ensure heading keeps markdown compatibility.
    if REF_HEADER_MD_RE.match(header_line):
        out_header = header_line
    else:
        out_header = "## References"

    out_lines = body_lines + ["", out_header, ""] + out_reference_lines
    out_text = "\n".join(out_lines).rstrip() + "\n"

    doiized_md = out_prefix.with_name(out_prefix.name + "_doiized.md")
    doiized_md.write_text(out_text, encoding="utf-8")

    existing_count = 0
    resolved_count = 0
    for _, item in resolution_log.items():
        status = str(item.get("status", ""))
        if status == "existing":
            existing_count += 1
        elif status == "resolved":
            resolved_count += 1

    report = {
        "input_path": str(input_path),
        "input_type": input_type,
        "reference_section_start_line_1based": ref_start + 1,
        "parsed_reference_count": len(ref_map),
        "doi_existing_count": existing_count,
        "doi_resolved_count": resolved_count,
        "doi_unresolved_count": len(unresolved),
        "resolution_log": resolution_log,
        "unresolved_references": unresolved,
        "parse_warnings": parse_warnings,
        "doiized_markdown_path": str(doiized_md),
    }

    report_path = out_prefix.with_name(out_prefix.name + "_doi_resolution_report.json")
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(json.dumps({"ok": False, "error": str(exc)}, ensure_ascii=False, indent=2))
        sys.exit(1)
