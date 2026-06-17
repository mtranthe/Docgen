# DocGen

Generate a new Word document from an existing `.docx` template. The UI reads all variables from the template in the form **`[variable_category (value)]`** and shows a form with one input per variable, **grouped by `variable_category`**. The generated document is saved in the **`result`** folder and offered for download.

## Setup

1. Create a virtual environment (recommended) and install dependencies:

   ```bash
   cd DocGen
   python -m venv .venv
   .venv\Scripts\activate   # Windows
   pip install -r requirements.txt
   ```

2. Put your `.docx` templates in the **`Template`** folder. Use placeholders like:

   - `[Client (Nom)]` → category: **Client**, field label: **Nom**
   - `[Date (Signature)]` → category: **Date**, field label: **Signature**
   - `[General (Note)]` → category: **General**, field label: **Note**

3. Run the server:

   ```bash
   python server.py
   ```

4. Open **http://localhost:5050** in your browser.

## Usage

1. Select a template from the dropdown.
2. Fill the form (fields are grouped by variable category).
3. Click **Generate document**. The filled document is downloaded and also saved under **`result/`** (e.g. `ACP_Template-devis-INTER_filled.docx`).

## Default values (default_values.json)

To pre-fill the form with your own default values, edit **`default_values.json`** in the DocGen folder. The file is a JSON object: **keys** = exact placeholder text (e.g. `"[Date du jour en extension (datetime today)]"`), **values** = default text for that field. When a variable matches a key, that value is used to initialise the form; otherwise the app uses built-in defaults (e.g. today’s date for date-like fields).

Example:

```json
{
  "[Date du jour en extension (datetime today)]": "11 février 2026",
  "[Client (Nom)]": "Dupont"
}
```

To **initialize** `default_values.json` from a template (list all variables as keys):

```bash
cd DocGen
python init_default_values.py
# or: python init_default_values.py ACP_Template-devis-INTER.docx
```

## Project layout

- **`Template/`** – Place your `.docx` templates here.
- **`result/`** – Generated documents are saved here.
- **`default_values.json`** – Optional: placeholder → default value for form pre-fill.
- **`init_default_values.py`** – Script to (re)generate `default_values.json` from a template.
- **`doc_engine.py`** – Variable extraction and template filling.
- **`server.py`** – Flask API and static file serving.
- **`static/index.html`** – Web UI (template list + form by category + generate).

## Variable format

- **`[variable_category (value)]`**  
  Defines one placeholder: category = `variable_category`, field label = `value`.  
  Example: `[Client (Nom)]`, `[Client (Prénom)]`.

- **`[something]`** (no parentheses)  
  Treated as category **General**, field label **something**.

Duplicate placeholders in the document are replaced by the same user input.
