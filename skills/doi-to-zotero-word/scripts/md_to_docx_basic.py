#!/usr/bin/env python3
import argparse
import re
from pathlib import Path

from docx import Document
from docx.shared import Inches, Pt


HEADING_RE = re.compile(r"^(#{1,6})\s+(.*)$")
IMAGE_RE = re.compile(r"!\[([^\]]*)\]\(([^)]+)\)")
ORDERED_RE = re.compile(r"^\d+\.\s+(.*)$")
BULLET_RE = re.compile(r"^[-*]\s+(.*)$")
TABLE_SEP_RE = re.compile(r"^\|\s*:?[-]+:?\s*(\|\s*:?[-]+:?\s*)+\|?\s*$")
CITATION_BLOCK_RE = re.compile(r"\[([^\]]*@[^]]*)\]")
BIB_ENTRY_START_RE = re.compile(r"@(\w+)\s*\{\s*([^,]+)\s*,", re.IGNORECASE)


def parse_args():
    parser = argparse.ArgumentParser(
        description="Convert Markdown to DOCX with basic structure preservation."
    )
    parser.add_argument("input_md", help="Input Markdown file")
    parser.add_argument("output_docx", help="Output DOCX file")
    parser.add_argument(
        "--resource-path",
        default="",
        help="Colon-separated resource paths for image lookup",
    )
    parser.add_argument(
        "--image-width",
        type=float,
        default=6.2,
        help="Image width in inches (default: 6.2)",
    )
    parser.add_argument(
        "--bibliography",
        default="",
        help="BibTeX file path for resolving [@citekey] citations",
    )
    return parser.parse_args()


def split_table_row(line: str):
    content = line.strip()
    if content.startswith("|"):
        content = content[1:]
    if content.endswith("|"):
        content = content[:-1]
    return [cell.strip() for cell in content.split("|")]


def resolve_image(path_text: str, md_dir: Path, resource_dirs):
    img_candidate = Path(path_text.strip().strip('"').strip("'"))
    if img_candidate.is_absolute() and img_candidate.exists():
        return img_candidate

    local_candidate = (md_dir / img_candidate).resolve()
    if local_candidate.exists():
        return local_candidate

    for directory in resource_dirs:
        candidate = (directory / img_candidate).resolve()
        if candidate.exists():
            return candidate
    return None


def add_code_block(document: Document, lines):
    if not lines:
        return
    paragraph = document.add_paragraph()
    run = paragraph.add_run("\n".join(lines))
    run.font.name = "Consolas"
    run.font.size = Pt(9)


def add_table(document: Document, table_lines, citation_manager=None):
    rows = []
    for line in table_lines:
        if TABLE_SEP_RE.match(line.strip()):
            continue
        if "|" not in line:
            continue
        rows.append(split_table_row(line))
    if not rows:
        return

    col_count = max(len(row) for row in rows)
    table = document.add_table(rows=1, cols=col_count)
    table.style = "Table Grid"

    for col_idx, value in enumerate(rows[0]):
        content = citation_manager.replace_citations(value) if citation_manager else value
        table.cell(0, col_idx).text = content

    for row in rows[1:]:
        cells = table.add_row().cells
        for col_idx in range(col_count):
            value = row[col_idx] if col_idx < len(row) else ""
            content = citation_manager.replace_citations(value) if citation_manager else value
            cells[col_idx].text = content


def flush_paragraph(document: Document, buffer, citation_manager=None):
    text = " ".join(part.strip() for part in buffer if part.strip()).strip()
    if text:
        if citation_manager:
            text = citation_manager.replace_citations(text)
        document.add_paragraph(text)
    buffer.clear()


def normalize_whitespace(text: str):
    return re.sub(r"\s+", " ", text).strip()


def strip_braces(text: str):
    return text.replace("{", "").replace("}", "")


def clean_latex_text(text: str):
    cleaned = text
    replacements = {
        r"\"a": "ä",
        r"\"o": "ö",
        r"\"u": "ü",
        r"\"A": "Ä",
        r"\"O": "Ö",
        r"\"U": "Ü",
        r"\'a": "á",
        r"\'e": "é",
        r"\'i": "í",
        r"\'o": "ó",
        r"\'u": "ú",
        r"\&": "&",
    }
    for src, dst in replacements.items():
        cleaned = cleaned.replace(src, dst)
    cleaned = strip_braces(cleaned)
    return normalize_whitespace(cleaned)


def parse_bibtex_value(body: str, index: int):
    while index < len(body) and body[index].isspace():
        index += 1
    if index >= len(body):
        return "", index

    if body[index] == "{":
        index += 1
        start = index
        depth = 1
        while index < len(body) and depth > 0:
            if body[index] == "{":
                depth += 1
            elif body[index] == "}":
                depth -= 1
            index += 1
        value = body[start : index - 1]
        return value, index

    if body[index] == '"':
        index += 1
        start = index
        while index < len(body):
            if body[index] == '"' and body[index - 1] != "\\":
                break
            index += 1
        value = body[start:index]
        if index < len(body) and body[index] == '"':
            index += 1
        return value, index

    start = index
    while index < len(body) and body[index] not in {",", "\n", "\r"}:
        index += 1
    return body[start:index], index


def parse_bibtex_fields(body: str):
    fields = {}
    index = 0
    while index < len(body):
        while index < len(body) and (body[index].isspace() or body[index] == ","):
            index += 1
        if index >= len(body):
            break

        name_start = index
        while index < len(body) and (body[index].isalnum() or body[index] in {"_", "-"}):
            index += 1
        field_name = body[name_start:index].strip().lower()
        if not field_name:
            index += 1
            continue

        while index < len(body) and body[index].isspace():
            index += 1
        if index >= len(body) or body[index] != "=":
            continue

        index += 1
        value, index = parse_bibtex_value(body, index)
        fields[field_name] = clean_latex_text(value)
    return fields


def parse_bibtex_file(path: Path):
    text = path.read_text(encoding="utf-8")
    entries = {}
    index = 0
    while True:
        match = BIB_ENTRY_START_RE.search(text, index)
        if not match:
            break

        entry_type = match.group(1).lower().strip()
        key = match.group(2).strip()
        body_start = match.end()
        depth = 1
        cursor = body_start
        while cursor < len(text) and depth > 0:
            if text[cursor] == "{":
                depth += 1
            elif text[cursor] == "}":
                depth -= 1
            cursor += 1
        body = text[body_start : cursor - 1]
        fields = parse_bibtex_fields(body)
        entries[key] = {"type": entry_type, "fields": fields}
        index = cursor
    return entries


def split_authors(author_text: str):
    if not author_text:
        return []
    parts = [part.strip() for part in re.split(r"\s+and\s+", author_text) if part.strip()]
    return parts


def format_authors(author_text: str):
    names = []
    for raw_name in split_authors(author_text):
        name = clean_latex_text(raw_name)
        if "," in name:
            family, given = [x.strip() for x in name.split(",", 1)]
            names.append(f"{family} {given}".strip())
        else:
            names.append(name)
    return ", ".join(names)


def format_reference_entry(entry, cite_key: str):
    fields = entry.get("fields", {})
    author = format_authors(fields.get("author", ""))
    title = fields.get("title", "")
    journal = fields.get("journal", "") or fields.get("booktitle", "")
    year = fields.get("year", "")
    volume = fields.get("volume", "")
    number = fields.get("number", "")
    pages = fields.get("pages", "")
    doi = fields.get("doi", "")
    url = fields.get("url", "")

    chunks = []
    if author:
        chunks.append(f"{author}.")
    if title:
        chunks.append(f"{title}.")
    if journal:
        chunks.append(f"{journal}.")

    volume_block = ""
    if year:
        volume_block += year
    if volume:
        volume_block += f";{volume}"
        if number:
            volume_block += f"({number})"
    if pages:
        volume_block += f":{pages}"
    if volume_block:
        chunks.append(f"{volume_block}.")

    if doi:
        chunks.append(f"doi:{doi}.")
    elif url:
        chunks.append(f"{url}.")

    if not chunks:
        return f"[missing metadata for {cite_key}]"
    return " ".join(chunks)


def format_number_list(values):
    if not values:
        return ""
    values = sorted(set(values))
    ranges = []
    start = values[0]
    end = values[0]
    for value in values[1:]:
        if value == end + 1:
            end = value
        else:
            ranges.append((start, end))
            start = value
            end = value
    ranges.append((start, end))
    parts = []
    for start, end in ranges:
        parts.append(str(start) if start == end else f"{start}-{end}")
    return ", ".join(parts)


class CitationManager:
    def __init__(self, bib_entries):
        self.bib_entries = bib_entries
        self.key_to_number = {}
        self.number_to_key = []
        self.missing_keys = []

    def cite_number(self, key: str):
        if key not in self.key_to_number:
            self.key_to_number[key] = len(self.number_to_key) + 1
            self.number_to_key.append(key)
            if key not in self.bib_entries:
                self.missing_keys.append(key)
        return self.key_to_number[key]

    def replace_citations(self, text: str):
        def repl(match):
            raw = match.group(1)
            keys = re.findall(r"@([A-Za-z0-9_:\-\.]+)", raw)
            if not keys:
                return match.group(0)
            numbers = [self.cite_number(key) for key in keys]
            return f"[{format_number_list(numbers)}]"

        return CITATION_BLOCK_RE.sub(repl, text)

    def append_references(self, document: Document):
        if not self.number_to_key:
            return
        document.add_page_break()
        document.add_heading("参考文献（自动生成）", level=2)
        for key in self.number_to_key:
            number = self.key_to_number[key]
            entry = self.bib_entries.get(key, {"fields": {}})
            ref_text = format_reference_entry(entry, key)
            document.add_paragraph(f"[{number}] {ref_text}")

        if self.missing_keys:
            document.add_paragraph("未在 BibTeX 中找到以下 citekey：")
            for key in self.missing_keys:
                document.add_paragraph(key, style="List Bullet")


def convert_markdown(
    input_md: Path, output_docx: Path, resource_dirs, image_width_in, citation_manager=None
):
    document = Document()
    md_dir = input_md.parent.resolve()
    lines = input_md.read_text(encoding="utf-8").splitlines()

    paragraph_buffer = []
    in_code_block = False
    code_lines = []
    i = 0

    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        if stripped.startswith("```"):
            flush_paragraph(document, paragraph_buffer, citation_manager)
            if in_code_block:
                add_code_block(document, code_lines)
                code_lines = []
                in_code_block = False
            else:
                in_code_block = True
            i += 1
            continue

        if in_code_block:
            code_lines.append(line)
            i += 1
            continue

        if not stripped:
            flush_paragraph(document, paragraph_buffer, citation_manager)
            i += 1
            continue

        if stripped in {"---", "***"}:
            flush_paragraph(document, paragraph_buffer, citation_manager)
            i += 1
            continue

        heading_match = HEADING_RE.match(line)
        if heading_match:
            flush_paragraph(document, paragraph_buffer, citation_manager)
            level = min(len(heading_match.group(1)), 6)
            text = heading_match.group(2).strip()
            document.add_heading(text, level=level)
            i += 1
            continue

        image_match = IMAGE_RE.search(line)
        if image_match:
            flush_paragraph(document, paragraph_buffer, citation_manager)
            caption = image_match.group(1).strip()
            image_path = resolve_image(image_match.group(2), md_dir, resource_dirs)
            if image_path:
                document.add_picture(str(image_path), width=Inches(image_width_in))
                if caption:
                    document.add_paragraph(caption)
            else:
                placeholder = f"[Image missing: {image_match.group(2)}]"
                if caption:
                    placeholder = f"{placeholder} {caption}"
                document.add_paragraph(placeholder)
            i += 1
            continue

        if "|" in line and stripped.startswith("|"):
            flush_paragraph(document, paragraph_buffer, citation_manager)
            table_lines = []
            while i < len(lines):
                candidate = lines[i]
                if "|" not in candidate or not candidate.strip().startswith("|"):
                    break
                table_lines.append(candidate)
                i += 1
            add_table(document, table_lines, citation_manager)
            continue

        bullet_match = BULLET_RE.match(stripped)
        if bullet_match:
            flush_paragraph(document, paragraph_buffer, citation_manager)
            text = bullet_match.group(1).strip()
            if citation_manager:
                text = citation_manager.replace_citations(text)
            document.add_paragraph(text, style="List Bullet")
            i += 1
            continue

        ordered_match = ORDERED_RE.match(stripped)
        if ordered_match:
            flush_paragraph(document, paragraph_buffer, citation_manager)
            text = ordered_match.group(1).strip()
            if citation_manager:
                text = citation_manager.replace_citations(text)
            document.add_paragraph(text, style="List Number")
            i += 1
            continue

        if stripped.startswith(">"):
            flush_paragraph(document, paragraph_buffer, citation_manager)
            text = stripped.lstrip(">").strip()
            if citation_manager:
                text = citation_manager.replace_citations(text)
            document.add_paragraph(text)
            i += 1
            continue

        paragraph_buffer.append(line)
        i += 1

    flush_paragraph(document, paragraph_buffer, citation_manager)
    if in_code_block and code_lines:
        add_code_block(document, code_lines)

    if citation_manager:
        citation_manager.append_references(document)

    output_docx.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(output_docx))


def main():
    args = parse_args()
    input_md = Path(args.input_md).resolve()
    output_docx = Path(args.output_docx).resolve()
    resource_dirs = []
    if args.resource_path:
        for part in args.resource_path.split(":"):
            part = part.strip()
            if not part:
                continue
            resource_dirs.append(Path(part).resolve())
    citation_manager = None
    if args.bibliography:
        bib_path = Path(args.bibliography).resolve()
        bib_entries = parse_bibtex_file(bib_path)
        citation_manager = CitationManager(bib_entries)

    convert_markdown(
        input_md,
        output_docx,
        resource_dirs,
        args.image_width,
        citation_manager=citation_manager,
    )


if __name__ == "__main__":
    main()
