from __future__ import annotations

import html
import json
from datetime import datetime
from pathlib import Path
from typing import Any

from docxtpl import DocxTemplate
from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse


BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_PATH = BASE_DIR / "templets" / "templet.docx"
FIELDS_PATH = BASE_DIR / "templets" / "template_fields.json"
OUTPUT_DIR = BASE_DIR / "output"

DOCX_MEDIA_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

app = FastAPI(title="DOCX Template Generator")


def load_fields() -> list[dict[str, Any]]:
    if not FIELDS_PATH.exists():
        raise HTTPException(
            status_code=500,
            detail=(
                "Template field schema is missing. Run the template bootstrap "
                "step before starting the app."
            ),
        )

    return json.loads(FIELDS_PATH.read_text(encoding="utf-8"))


def default_context(fields: list[dict[str, Any]]) -> dict[str, str]:
    return {field["name"]: field.get("default", "") for field in fields}


def build_context(payload: dict[str, Any], fields: list[dict[str, Any]]) -> dict[str, str]:
    context = default_context(fields)
    allowed_names = set(context)

    for name, value in payload.items():
        if name not in allowed_names:
            continue

        if value is None:
            context[name] = ""
        elif isinstance(value, str):
            context[name] = value
        else:
            context[name] = str(value)

    return context


def field_label(field: dict[str, Any]) -> str:
    location = field.get("location", "")
    if field.get("kind") == "table_cell":
        return f"Table {field['table'] + 1}, row {field['row'] + 1}, column {field['column'] + 1}"

    return location or field["name"]


def render_form(fields: list[dict[str, Any]]) -> str:
    controls = []
    for field in fields:
        name = html.escape(field["name"], quote=True)
        label = html.escape(field_label(field))
        value = html.escape(field.get("default", ""))
        rows = max(2, min(8, value.count("\n") + 2))
        controls.append(
            f"""
            <label class="field">
              <span>{label}</span>
              <textarea name="{name}" rows="{rows}">{value}</textarea>
            </label>
            """
        )

    return f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>DOCX Template Generator</title>
  <style>
    :root {{
      color-scheme: light;
      font-family: Arial, Helvetica, sans-serif;
      background: #f6f7f9;
      color: #1f2933;
    }}
    body {{
      margin: 0;
    }}
    header {{
      background: #ffffff;
      border-bottom: 1px solid #d8dee6;
      padding: 18px 28px;
      position: sticky;
      top: 0;
      z-index: 2;
    }}
    h1 {{
      font-size: 20px;
      line-height: 1.3;
      margin: 0;
    }}
    main {{
      max-width: 1080px;
      margin: 0 auto;
      padding: 24px;
    }}
    form {{
      display: grid;
      gap: 14px;
    }}
    .field {{
      display: grid;
      gap: 6px;
      background: #ffffff;
      border: 1px solid #d8dee6;
      border-radius: 8px;
      padding: 12px;
    }}
    .field span {{
      color: #52606d;
      font-size: 12px;
      font-weight: 700;
      text-transform: uppercase;
    }}
    textarea {{
      border: 1px solid #bcccdc;
      border-radius: 6px;
      box-sizing: border-box;
      color: #1f2933;
      font: 14px/1.45 Arial, Helvetica, sans-serif;
      min-height: 42px;
      padding: 10px;
      resize: vertical;
      width: 100%;
    }}
    .actions {{
      align-items: center;
      background: #ffffff;
      border-top: 1px solid #d8dee6;
      bottom: 0;
      display: flex;
      gap: 12px;
      justify-content: flex-end;
      padding: 14px 24px;
      position: sticky;
    }}
    button {{
      background: #146c5c;
      border: 0;
      border-radius: 6px;
      color: #ffffff;
      cursor: pointer;
      font-size: 14px;
      font-weight: 700;
      min-height: 40px;
      padding: 0 18px;
    }}
    button:disabled {{
      cursor: wait;
      opacity: 0.65;
    }}
    #status {{
      color: #52606d;
      font-size: 14px;
    }}
  </style>
</head>
<body>
  <header>
    <h1>DOCX Template Generator</h1>
  </header>
  <main>
    <form id="template-form">
      {''.join(controls)}
      <div class="actions">
        <span id="status"></span>
        <button type="submit">Generate DOCX</button>
      </div>
    </form>
  </main>
  <script>
    const form = document.querySelector("#template-form");
    const statusEl = document.querySelector("#status");
    const button = form.querySelector("button");

    form.addEventListener("submit", async (event) => {{
      event.preventDefault();
      button.disabled = true;
      statusEl.textContent = "Generating...";

      const payload = Object.fromEntries(new FormData(form).entries());
      const response = await fetch("/generate", {{
        method: "POST",
        headers: {{ "Content-Type": "application/json" }},
        body: JSON.stringify(payload)
      }});

      if (!response.ok) {{
        statusEl.textContent = "Generation failed.";
        button.disabled = false;
        return;
      }}

      const blob = await response.blob();
      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = url;
      link.download = "generated-template.docx";
      document.body.appendChild(link);
      link.click();
      link.remove();
      URL.revokeObjectURL(url);

      statusEl.textContent = "Document generated.";
      button.disabled = false;
    }});
  </script>
</body>
</html>"""


@app.get("/", response_class=HTMLResponse)
def index() -> str:
    return render_form(load_fields())


@app.get("/fields")
def fields() -> JSONResponse:
    return JSONResponse(load_fields())


@app.post("/generate")
async def generate_docx(request: Request) -> FileResponse:
    fields = load_fields()
    payload = await request.json()
    if not isinstance(payload, dict):
        raise HTTPException(status_code=400, detail="Request body must be a JSON object.")

    context = build_context(payload, fields)
    OUTPUT_DIR.mkdir(exist_ok=True)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_path = OUTPUT_DIR / f"generated_{timestamp}.docx"

    template = DocxTemplate(TEMPLATE_PATH)
    template.render(context)
    template.save(output_path)

    return FileResponse(
        output_path,
        filename=output_path.name,
        media_type=DOCX_MEDIA_TYPE,
    )


def main() -> None:
    print("Run the app with: uv run uvicorn main:app --reload")


if __name__ == "__main__":
    main()
