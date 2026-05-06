from __future__ import annotations

import json
import shutil
import zipfile
from pathlib import Path
import re
from typing import Any
from xml.sax.saxutils import escape

from docx import Document
from docx.text.paragraph import Paragraph
from docxtpl import DocxTemplate


BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_DIR = BASE_DIR / "templets"
TEMPLATE_PATH = TEMPLATE_DIR / "templet.docx"
BACKUP_PATH = TEMPLATE_DIR / "templet.original.docx"
FIELDS_PATH = TEMPLATE_DIR / "template_fields.json"


def replace_paragraph_text(paragraph: Paragraph, text: str) -> None:
    paragraph.clear()
    paragraph.add_run(text)


def add_field(
    fields: list[dict[str, Any]],
    name: str,
    kind: str,
    default: str,
    **metadata: Any,
) -> None:
    fields.append(
        {
            "name": name,
            "kind": kind,
            "default": default,
            **metadata,
        }
    )


def restore_undetected_fields(
    document: Document,
    fields: list[dict[str, Any]],
    detected_names: set[str],
) -> list[dict[str, Any]]:
    undetected = {field["name"]: field for field in fields if field["name"] not in detected_names}
    if not undetected:
        return fields

    for paragraph in document.paragraphs:
        text = paragraph.text.strip()
        for name, field in undetected.items():
            if text == f"{{{{ {name} }}}}":
                replace_paragraph_text(paragraph, field["default"])
                break

    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    text = paragraph.text.strip()
                    for name, field in undetected.items():
                        if text == f"{{{{ {name} }}}}":
                            replace_paragraph_text(paragraph, field["default"])
                            break

    return [field for field in fields if field["name"] in detected_names]


def replace_docx_xml_placeholders(path: Path, replacements: dict[str, str]) -> None:
    if not replacements:
        return

    temp_path = path.with_suffix(".tmp.docx")
    with zipfile.ZipFile(path, "r") as source, zipfile.ZipFile(temp_path, "w") as target:
        for item in source.infolist():
            content = source.read(item.filename)
            if item.filename.startswith("word/") and item.filename.endswith(".xml"):
                text = content.decode("utf-8")
                for name, value in replacements.items():
                    text = text.replace(f"{{{{ {name} }}}}", escape(value))
                content = text.encode("utf-8")
            target.writestr(item, content)

    temp_path.replace(path)


def normalize_placeholder_defaults(fields: list[dict[str, Any]]) -> None:
    defaults_by_name = {field["name"]: field["default"] for field in fields}
    placeholder_pattern = re.compile(r"^\{\{\s*([A-Za-z_][A-Za-z0-9_]*)\s*\}\}$")

    for field in fields:
        match = placeholder_pattern.match(field["default"])
        if not match:
            continue

        referenced_name = match.group(1)
        field["default"] = defaults_by_name.get(referenced_name, "")


def bootstrap_template() -> None:
    if not TEMPLATE_PATH.exists():
        raise FileNotFoundError(f"Template not found: {TEMPLATE_PATH}")

    if not BACKUP_PATH.exists():
        shutil.copy2(TEMPLATE_PATH, BACKUP_PATH)

    document = Document(BACKUP_PATH)
    fields: list[dict[str, Any]] = []
    paragraph_counter = 1

    for index, paragraph in enumerate(document.paragraphs):
        default = paragraph.text.strip()
        if not default:
            continue

        name = f"p_{paragraph_counter:04d}"
        replace_paragraph_text(paragraph, f"{{{{ {name} }}}}")
        add_field(
            fields,
            name,
            "paragraph",
            default,
            location=f"Paragraph {index + 1}",
            paragraph=index,
        )
        paragraph_counter += 1

    seen_cells: set[int] = set()
    table_counter = 1
    for table_index, table in enumerate(document.tables):
        for row_index, row in enumerate(table.rows):
            for column_index, cell in enumerate(row.cells):
                cell_id = id(cell._tc)
                if cell_id in seen_cells:
                    continue

                seen_cells.add(cell_id)
                default = cell.text.strip()
                if not default:
                    continue

                name = f"t{table_index + 1:02d}_r{row_index + 1:02d}_c{column_index + 1:02d}"
                if cell.paragraphs:
                    replace_paragraph_text(cell.paragraphs[0], f"{{{{ {name} }}}}")
                    for extra_paragraph in cell.paragraphs[1:]:
                        replace_paragraph_text(extra_paragraph, "")

                add_field(
                    fields,
                    name,
                    "table_cell",
                    default,
                    table=table_index,
                    row=row_index,
                    column=column_index,
                    location=f"Table {table_index + 1}, row {row_index + 1}, column {column_index + 1}",
                )
                table_counter += 1

    document.save(TEMPLATE_PATH)

    detected_names = set(DocxTemplate(TEMPLATE_PATH).get_undeclared_template_variables())
    undetected_replacements = {
        field["name"]: field["default"] for field in fields if field["name"] not in detected_names
    }
    fields = restore_undetected_fields(document, fields, detected_names)
    document.save(TEMPLATE_PATH)
    replace_docx_xml_placeholders(TEMPLATE_PATH, undetected_replacements)
    normalize_placeholder_defaults(fields)

    FIELDS_PATH.write_text(
        json.dumps(fields, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    print(f"Template updated: {TEMPLATE_PATH}")
    print(f"Original backup: {BACKUP_PATH}")
    print(f"Fields written: {FIELDS_PATH} ({len(fields)} fields)")


if __name__ == "__main__":
    bootstrap_template()
