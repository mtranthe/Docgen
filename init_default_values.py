"""
Initialize default_values.json from a template: extract all variables and write
placeholder -> default_value. Run from DocGen folder:
  python init_default_values.py
  python init_default_values.py ACP_Template-devis-INTER.docx
"""
import json
import sys
from pathlib import Path

from doc_engine import TEMPLATE_DIR, extract_variables, get_template_path

DEFAULT_VALUES_FILE = Path(__file__).parent / "default_values.json"
DEFAULT_TEMPLATE = "ACP_Template-devis-INTER.docx"


def main():
    template_name = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_TEMPLATE
    path = get_template_path(template_name)
    if not path:
        print(f"Template not found: {template_name}", file=sys.stderr)
        print(f"Looked in: {TEMPLATE_DIR}", file=sys.stderr)
        sys.exit(1)
    variables = extract_variables(path)
    defaults = {v["placeholder"]: v.get("default_value", "") for v in variables}
    with open(DEFAULT_VALUES_FILE, "w", encoding="utf-8") as f:
        json.dump(defaults, f, ensure_ascii=False, indent=2)
    print(f"Written {len(defaults)} variables to {DEFAULT_VALUES_FILE}")


if __name__ == "__main__":
    main()
