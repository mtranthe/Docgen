"""
DocGen Flask server: list templates, expose variables, generate docx to result folder.
"""
import os
from pathlib import Path

from flask import Flask, jsonify, request, send_file

from doc_engine import (
    extract_variables,
    fill_template,
    load_default_values,
    list_templates,
    get_template_path,
    get_result_path_unique,
    RESULT_DIR,
)

app = Flask(__name__, static_folder="static", static_url_path="")


@app.route("/api/templates", methods=["GET"])
def api_templates():
    """List available .docx templates in Template directory."""
    return jsonify({"templates": list_templates()})


@app.route("/api/templates/<path:filename>/variables", methods=["GET"])
def api_variables(filename):
    """Extract variables from template. Default values come from default_values.json when key matches."""
    path = get_template_path(filename)
    if not path:
        return jsonify({"error": "Template not found"}), 404
    try:
        variables = extract_variables(path)
        return jsonify({"variables": variables})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/generate", methods=["POST"])
def api_generate():
    """
    POST JSON: {
      "template": "filename.docx",
      "values": { "[category (value)]": "user input", ... },
      "products": [ { "[Product nom (product name)]": "...", "[Product montant (product amount)]": "...", ... }, ... ]
    }
    Generates docx and returns it as download; also saves to result/.
    """
    data = request.get_json()
    if not data or "template" not in data:
        return jsonify({"error": "Missing 'template' in body"}), 400
    template_filename = data["template"]
    values = dict(data.get("values") or {})
    products = data.get("products")  # list of dicts, one per product line

    # Fill placeholders not in the form (e.g. "product custom") from default_values.json
    defaults = load_default_values()
    for k, v in defaults.items():
        if k not in values:
            values[k] = v

    path = get_template_path(template_filename)
    if not path:
        return jsonify({"error": "Template not found"}), 404

    # Output filename: template name + _filled; if file exists, use _filled_1, _2, etc.
    base = Path(template_filename).stem
    out_name = f"{base}_filled.docx"
    out_path = get_result_path_unique(out_name)
    out_name = out_path.name

    try:
        fill_template(path, values, out_path, products=products)
    except Exception as e:
        return jsonify({"error": str(e)}), 500

    response = send_file(
        out_path,
        as_attachment=True,
        download_name=out_name,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )
    response.headers["X-Generated-Filename"] = out_name
    return response


@app.route("/api/result/<path:filename>", methods=["GET"])
def api_result(filename):
    """Serve a generated document from the result folder (for Open in Office Online)."""
    base = os.path.basename(filename)
    if base != filename or ".." in filename or not base.endswith(".docx"):
        return jsonify({"error": "Invalid filename"}), 400
    path = RESULT_DIR / base
    if not path.exists() or not path.is_file():
        return jsonify({"error": "File not found"}), 404
    return send_file(
        path,
        as_attachment=False,
        download_name=base,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@app.route("/")
def index():
    return send_file(Path(__file__).parent / "static" / "index.html")


if __name__ == "__main__":
    RESULT_DIR.mkdir(parents=True, exist_ok=True)
    app.run(port=5050, debug=True)
