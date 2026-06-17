"""
DocGen engine: extract variables [variable_category (value)] from docx and fill template.
Default values can be set in default_values.json (keys = placeholders, values = default text).
Product variables (nom, montant, quantité, prix unitaire) are grouped as repeating lines.
"""
import copy
import json
import os
import re
import shutil
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime
from pathlib import Path

from docx import Document

# Product line: one row per product with these 4 placeholders (value part)
PRODUCT_LINE_VALUES = ("product name", "product amount", "product quantity", "product unit_prices")
# French/alternate names in template (value in parentheses) -> canonical value for product line
PRODUCT_LINE_VALUE_ALIASES = {
    "nom": "product name",
    "montant": "product amount",
    "quantité": "product quantity",
    "quantite": "product quantity",
    "prix unitaire": "product unit_prices",
    "prix unitaires": "product unit_prices",
}

# Match [anything (anything)] - variable_category (value)
PLACEHOLDER_PATTERN = re.compile(r'\[([^\]]+)\s*\(\s*([^)]*)\s*\)\]')
# Also match [single_part] as category "General", value "single_part"
SIMPLE_PLACEHOLDER_PATTERN = re.compile(r'\[([^\]]+)\]')

TEMPLATE_DIR = Path(__file__).parent / "Template"
RESULT_DIR = Path(__file__).parent / "result"
DEFAULT_VALUES_FILE = Path(__file__).parent / "default_values.json"


def load_default_values():
    """Load default values from default_values.json. Keys = placeholder, values = default text. Returns {} if missing/invalid."""
    if not DEFAULT_VALUES_FILE.exists():
        return {}
    try:
        with open(DEFAULT_VALUES_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        if not isinstance(data, dict):
            return {}
        return {k: str(v) for k, v in data.items()}
    except (json.JSONDecodeError, IOError):
        return {}


def _paragraphs_from_element(parent):
    """Yield paragraph text from a block (document, header, table cell, etc.)."""
    if parent is None:
        return
    for p in getattr(parent, "paragraphs", []):
        if p.text:
            yield p.text
    for table in getattr(parent, "tables", []):
        for row in table.rows:
            for cell in row.cells:
                yield from _paragraphs_from_element(cell)


def get_full_text_from_docx(docx_path):
    """
    Extract all text from docx for variable detection.
    Uses python-docx so we see the same content we replace: body, tables,
    and for each section: header, footer, first_page_header, first_page_footer.
    """
    doc = Document(docx_path)
    chunks = []
    # Body: paragraphs and tables
    chunks.extend(_paragraphs_from_element(doc))
    # Each section: default header/footer and first-page header/footer
    for section in doc.sections:
        for part in (
            section.header,
            section.footer,
            getattr(section, "first_page_header", None),
            getattr(section, "first_page_footer", None),
        ):
            if part is not None:
                chunks.extend(_paragraphs_from_element(part))
    return "\n".join(chunks)


def _all_text_from_xml_part(zip_ref, part_path):
    """Extract all w:t text from a single XML part in document order."""
    try:
        with zip_ref.open(part_path) as f:
            root = ET.parse(f).getroot()
    except (KeyError, ET.ParseError):
        return ""
    texts = []
    for t in root.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t"):
        if t.text:
            texts.append(t.text)
        if t.tail:
            texts.append(t.tail)
    return "".join(texts)


def _placeholder_regex_for_xml(placeholder):
    """
    Build a regex that matches the placeholder even when split across Word XML runs
    (e.g. <w:t>[Deal </w:t><w:t>titre (deal title)]</w:t>). Allows optional XML tags
    and whitespace between any two characters.
    """
    # Allow optional XML tags or whitespace between each character of the placeholder
    part = r"(?:<[^>]+>|\s)*"
    pattern = part.join(re.escape(c) for c in placeholder)
    return re.compile(pattern)


def _replace_in_docx_xml(docx_path, replacements):
    """
    Second pass: replace placeholders directly in the docx XML (document + headers + footers).
    Catches placeholders in text boxes, shapes, or split across runs in a way python-docx missed.
    Modifies docx_path in place.
    """
    if not replacements:
        return
    xml_parts = ["word/document.xml"]
    with zipfile.ZipFile(docx_path, "r") as z:
        for name in z.namelist():
            if name.startswith("word/header") and name.endswith(".xml"):
                xml_parts.append(name)
            if name.startswith("word/footer") and name.endswith(".xml"):
                xml_parts.append(name)
    # Read and replace in each XML part
    modified = {}
    with zipfile.ZipFile(docx_path, "r") as z:
        for part in xml_parts:
            if part not in z.namelist():
                continue
            data = z.read(part)
            try:
                text = data.decode("utf-8")
            except UnicodeDecodeError:
                continue
            changed = False
            repl_escaped = {k: _xml_escape(str(v)) for k, v in replacements.items()}
            for placeholder, replacement in repl_escaped.items():
                # 1) Replace contiguous occurrences (faster)
                if placeholder in text:
                    text = text.replace(placeholder, replacement)
                    changed = True
                # 2) Also replace split occurrences (proofErr, multiple w:t runs, etc.).
                # Do not skip this when (1) matched: the same placeholder can appear both
                # contiguous and split in the same document.
                pattern = _placeholder_regex_for_xml(placeholder)
                new_text, n = pattern.subn(replacement, text)
                if n > 0:
                    text = new_text
                    changed = True
            if changed:
                modified[part] = text.encode("utf-8")
    if not modified:
        return
    # Write back: copy zip to temp, then replace with updated version
    fd, temp_path = tempfile.mkstemp(suffix=".docx")
    try:
        os.close(fd)
        with zipfile.ZipFile(docx_path, "r") as z_in:
            with zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as z_out:
                for name in z_in.namelist():
                    if name in modified:
                        z_out.writestr(name, modified[name])
                    else:
                        z_out.writestr(name, z_in.read(name))
        shutil.move(temp_path, docx_path)
    finally:
        if os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except OSError:
                pass


def _xml_escape(s):
    """Escape for use inside XML text content."""
    return (
        s.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&apos;")
    )


def get_full_text_from_docx_xml(docx_path):
    """
    Fallback: read docx as zip and concatenate all text from document.xml
    and every header/footer part. Catches placeholders in any XML part
    (e.g. first-page header, text boxes if stored as separate parts).
    """
    chunks = []
    with zipfile.ZipFile(docx_path, "r") as z:
        # Main document
        if "word/document.xml" in z.namelist():
            chunks.append(_all_text_from_xml_part(z, "word/document.xml"))
        # All header and footer parts
        for name in z.namelist():
            if name.startswith("word/header") and name.endswith(".xml"):
                chunks.append(_all_text_from_xml_part(z, name))
            if name.startswith("word/footer") and name.endswith(".xml"):
                chunks.append(_all_text_from_xml_part(z, name))
    return "\n".join(chunks)


def extract_variables(docx_path):
    """
    Extract all placeholders from template.
    Returns list of dicts: [{"placeholder": "[Cat (val)]", "category": "Cat", "value": "val"}, ...]
    unique by placeholder, ordered by first occurrence; categories sorted for display.
    Uses both python-docx (body + all header/footer including first page) and raw XML
    so placeholders in first-page header or split across runs are not missed.
    """
    text_docx = get_full_text_from_docx(docx_path)
    text_xml = get_full_text_from_docx_xml(docx_path)
    text = text_docx + "\n" + text_xml
    seen = set()
    variables = []
    # Prefer [category (value)] form
    for m in PLACEHOLDER_PATTERN.finditer(text):
        full = m.group(0)
        if full in seen:
            continue
        seen.add(full)
        variables.append({
            "placeholder": full,
            "category": m.group(1).strip(),
            "value": m.group(2).strip(),
        })
    # Then [single] without parentheses -> category "General"
    for m in SIMPLE_PLACEHOLDER_PATTERN.finditer(text):
        full = m.group(0)
        if full in seen:
            continue
        seen.add(full)
        variables.append({
            "placeholder": full,
            "category": "General",
            "value": m.group(1).strip(),
        })
    # Default values: first from default_values.json (if key matches), else built-in
    json_defaults = load_default_values()
    _MONTHS_FR = (
        "janvier", "février", "mars", "avril", "mai", "juin",
        "juillet", "août", "septembre", "octobre", "novembre", "décembre"
    )
    for v in variables:
        ph = v["placeholder"]
        if ph in json_defaults:
            v["default_value"] = json_defaults[ph]
        else:
            val_lower = (v.get("value") or "").lower()
            cat_lower = (v.get("category") or "").lower()
            if any(kw in val_lower or kw in cat_lower for kw in ("date", "jour", "today", "datetime", "extension")):
                now = datetime.now()
                v["default_value"] = f"{now.day} {_MONTHS_FR[now.month - 1]} {now.year}"
            else:
                v["default_value"] = v.get("value") or ""

    # Mark product line fields (repeating row: nom, montant, quantité, prix unitaire)
    for v in variables:
        cat = (v.get("category") or "").strip().lower()
        val = (v.get("value") or "").strip().lower()
        canonical = PRODUCT_LINE_VALUE_ALIASES.get(val) or (val if val in PRODUCT_LINE_VALUES else None)
        v["product_line"] = cat.startswith("product") and canonical is not None
        if v["product_line"] and canonical:
            v["value"] = canonical  # normalize so frontend order/labels work

    # Display under Product section (grouping only; placeholder unchanged)
    for v in variables:
        if v.get("placeholder") == "[Deal valeur (deal value)]":
            v["category"] = "Product"
            break

    # Exclude "product custom" from the form (still filled from default_values when generating)
    variables = [v for v in variables if (v.get("value") or "").strip().lower() != "product custom"]

    variables.sort(key=lambda x: (x["category"].lower(), x["value"].lower()))
    return variables


def get_product_line_placeholders(variables):
    """Return list of placeholder strings that belong to the product line (nom, montant, quantité, prix unitaire)."""
    return [v["placeholder"] for v in variables if v.get("product_line")]


def _row_text(row):
    """Full text of a table row (all cells concatenated)."""
    parts = []
    for cell in row.cells:
        for p in getattr(cell, "paragraphs", []):
            if p.text:
                parts.append(p.text)
    return " ".join(parts)


def _fill_product_rows_in_element(element, products, product_placeholders):
    """
    In tables: find row containing any product placeholder, duplicate it to have len(products) rows,
    then replace in each row the product placeholders with the corresponding product values.
    """
    if not products or not product_placeholders:
        return
    for table in getattr(element, "tables", []):
        product_row_index = None
        for ri, row in enumerate(table.rows):
            text = _row_text(row)
            if any(ph in text for ph in product_placeholders):
                product_row_index = ri
                break
        if product_row_index is None:
            continue
        row = table.rows[product_row_index]
        parent = row._tr.getparent()
        idx = list(parent).index(row._tr)
        # Insert duplicated rows right after the product row (before Totaux, etc.)
        for i in range(len(products) - 1):
            new_tr = copy.deepcopy(row._tr)
            parent.insert(idx + 1 + i, new_tr)
        # Fill each of the len(products) rows with the corresponding product (same order as form)
        for i, prod_vals in enumerate(products):
            target_row = table.rows[product_row_index + i]
            replacements = {k: (prod_vals.get(k) if prod_vals else "") or "" for k in product_placeholders}
            for cell in target_row.cells:
                _fill_in_element(cell, replacements)


def _replace_in_paragraph(paragraph, replacements):
    """Replace placeholders in a paragraph, handling text split across runs."""
    full_text = paragraph.text
    if not full_text:
        return
    new_text = full_text
    for placeholder, replacement in replacements.items():
        new_text = new_text.replace(placeholder, str(replacement))
    if new_text == full_text:
        return
    # Clear and set new text (preserves paragraph style; runs get merged)
    for run in paragraph.runs:
        run.text = ""
    if paragraph.runs:
        paragraph.runs[0].text = new_text
    else:
        paragraph.add_run(new_text)


def _fill_in_element(element, replacements):
    """Replace placeholders in all paragraphs of an element (body, header, footer, or cell). Includes tables."""
    for p in getattr(element, "paragraphs", []):
        _replace_in_paragraph(p, replacements)
    for table in getattr(element, "tables", []):
        for row in table.rows:
            for cell in row.cells:
                _fill_in_element(cell, replacements)


def fill_template(template_path, values, output_path, products=None):
    """
    Fill template with values. values: dict mapping placeholder string -> replacement string.
    products: optional list of dicts, each mapping product line placeholders to values for one row.
    When products is provided, product line placeholders are replaced per row (row duplicated in tables).
    Saves to output_path.
    """
    doc = Document(template_path)
    product_placeholders = None
    if products and len(products) > 0:
        # Infer product placeholders from the keys of the first product
        product_placeholders = [k for k in products[0].keys() if k]
    replacements = {k: (v if v is not None else "") for k, v in values.items()}
    if product_placeholders and products:
        # Add first product to replacements for stray placeholders (e.g. outside table)
        for ph in product_placeholders:
            if ph not in replacements and products:
                replacements[ph] = (products[0].get(ph) or "") or ""

    if not replacements and not products:
        doc.save(output_path)
        return

    # 1) Product rows: duplicate row and fill each with corresponding product (body + headers/footers)
    if products and product_placeholders:
        _fill_product_rows_in_element(doc, products, product_placeholders)
        for section in doc.sections:
            for part in (
                section.header,
                section.footer,
                getattr(section, "first_page_header", None),
                getattr(section, "first_page_footer", None),
            ):
                if part is not None:
                    _fill_product_rows_in_element(part, products, product_placeholders)

    # 2) Body and headers/footers: replace all other placeholders
    _fill_in_element(doc, replacements)
    for section in doc.sections:
        for part in (
            section.header,
            section.footer,
            getattr(section, "first_page_header", None),
            getattr(section, "first_page_footer", None),
        ):
            if part is not None:
                _fill_in_element(part, replacements)

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    doc.save(output_path)
    # 3) Second pass: replace in raw XML (placeholders in text boxes, split runs)
    _replace_in_docx_xml(output_path, replacements)


def list_templates():
    """Return list of .docx filenames in Template directory."""
    if not TEMPLATE_DIR.exists():
        return []
    return sorted(
        f.name for f in TEMPLATE_DIR.iterdir()
        if f.suffix.lower() == ".docx" and not f.name.startswith("~")
    )


def get_template_path(filename):
    """Return full path for a template filename; None if not allowed."""
    # Avoid path traversal: only base name
    base = os.path.basename(filename)
    if base != filename or ".." in filename:
        return None
    path = TEMPLATE_DIR / base
    if not path.exists() or not path.is_file():
        return None
    return path


def get_result_path(filename):
    """Return path in result directory for an output filename."""
    RESULT_DIR.mkdir(parents=True, exist_ok=True)
    return RESULT_DIR / filename


def get_result_path_unique(base_name):
    """
    Return a path in result/ for base_name (e.g. 'ACP_Template-devis-INTER_filled.docx')
    that does not overwrite an existing file. If the file exists, use base_name_1.docx, _2, etc.
    """
    RESULT_DIR.mkdir(parents=True, exist_ok=True)
    path = RESULT_DIR / base_name
    if not path.exists():
        return path
    stem = path.stem
    suffix = path.suffix
    n = 1
    while True:
        path = RESULT_DIR / f"{stem}_{n}{suffix}"
        if not path.exists():
            return path
        n += 1
