"""Generación de reportes HTML, PDF, Excel y JSON."""

import datetime
import html
import json
import os
import re
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import letter, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

DICT_SECTIONS = [
    ("system", "Equipo"),
    ("network", "Red y usuario"),
    ("bios", "BIOS"),
    ("cpu", "Procesador"),
    ("ram", "Memoria RAM"),
    ("os", "Sistema operativo"),
    ("tpm", "TPM"),
    ("secure_boot", "Arranque seguro"),
    ("pending_reboot", "Reinicio pendiente"),
]

LIST_SECTIONS = [
    ("network_adapters", "Adaptadores de red", [
        "Nombre", "Tipo", "MAC", "IPv4", "Máscara", "Puerta de enlace", "DNS", "DHCP",
    ]),
    ("memory_modules", "Módulos de memoria", [
        "Ubicación", "Capacidad", "Tipo", "Velocidad", "Fabricante",
        "Número de parte", "Número de serie", "Factor de forma",
    ]),
    ("disks", "Discos físicos", [
        "Modelo", "Fabricante", "Capacidad", "Tipo de medio", "Bus", "Estado", "Número de serie",
    ]),
    ("volumes", "Volúmenes", [
        "Unidad", "Etiqueta", "Tipo", "Sistema de archivos", "Capacidad", "Espacio libre", "Uso",
    ]),
    ("bitlocker", "BitLocker", [
        "Unidad", "Tipo", "Protección", "Estado", "Porcentaje", "Método",
    ]),
    ("local_admins", "Administradores locales", [
        "Cuenta", "Tipo", "SID",
    ]),
    ("printers", "Impresoras", [
        "Nombre", "Controlador", "Puerto", "Predeterminada", "Compartida", "En red", "Estado",
    ]),
    ("software", "Programas instalados", [
        "Nombre", "Versión", "Vendedor", "Fecha de instalación", "Tamaño",
    ]),
]

_FONTS_READY = False
_FONT = "Helvetica"
_FONT_BOLD = "Helvetica-Bold"


def safe_filename_part(value, limit=50):
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", str(value or ""))
    cleaned = cleaned.strip().rstrip(". ")[:limit].rstrip(". ")
    return cleaned or "equipo"


def meta_rows(meta):
    meta = meta or {}
    rows = []
    if meta.get("empresa"):
        rows.append(("Empresa", meta["empresa"]))
    if meta.get("tecnico"):
        rows.append(("Técnico", meta["tecnico"]))
    if meta.get("codigo_activo"):
        rows.append(("Código de activo", meta["codigo_activo"]))
    rows.append(("Equipo", meta.get("hostname") or "No disponible"))
    rows.append(("Generado", meta.get("generado") or datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
    tool = f"{meta.get('aplicacion', 'System Info Reporter')} {meta.get('version', '')}".strip()
    rows.append(("Herramienta", tool))
    return rows


def _display(value):
    if value is None:
        return "N/A"
    text = str(value).strip()
    return text if text else "N/A"


def _is_only_error(item):
    return isinstance(item, dict) and set(item) == {"Error"}


def _esc(value):
    return html.escape(_display(value), quote=True)


def _ensure_fonts():
    global _FONTS_READY, _FONT, _FONT_BOLD
    if _FONTS_READY:
        return _FONT, _FONT_BOLD
    fonts_dir = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    pairs = (
        ("segoeui.ttf", "segoeuib.ttf"),
        ("calibri.ttf", "calibrib.ttf"),
        ("arial.ttf", "arialbd.ttf"),
    )
    for regular_name, bold_name in pairs:
        regular = fonts_dir / regular_name
        bold = fonts_dir / bold_name
        if not regular.exists():
            continue
        pdfmetrics.registerFont(TTFont("AppSans", str(regular)))
        _FONT = "AppSans"
        if bold.exists():
            pdfmetrics.registerFont(TTFont("AppSans-Bold", str(bold)))
            _FONT_BOLD = "AppSans-Bold"
        else:
            _FONT_BOLD = "AppSans"
        break
    _FONTS_READY = True
    return _FONT, _FONT_BOLD


def generate_html(data, filename, meta=None):
    style = """
    <style>
        body { font-family: "Segoe UI", Tahoma, sans-serif; background: #f4f6f8; color: #1f2933; margin: 0; padding: 24px; }
        .container { max-width: 1100px; margin: 0 auto; background: #fff; padding: 28px 32px; border-radius: 10px; }
        h1 { color: #1f4e79; font-size: 1.7rem; margin: 0 0 6px; }
        h2 { color: #1f4e79; font-size: 1.15rem; margin: 28px 0 8px; border-bottom: 2px solid #e4e7eb; padding-bottom: 4px; }
        .lead, .footer { color: #52606d; }
        .footer { font-size: 0.92rem; margin-top: 28px; }
        .empty, .error { margin: 8px 0 18px; }
        .error { color: #9b1c1c; font-weight: 600; }
        table { width: 100%; border-collapse: collapse; margin: 8px 0 18px; }
        th, td { border-bottom: 1px solid #e4e7eb; padding: 8px 10px; text-align: left; vertical-align: top; }
        thead th { background: #1f4e79; color: #fff; font-weight: 600; }
        table.kv th { width: 32%; background: #f7f9fb; color: #1f2933; }
        tbody tr:nth-child(even) { background: #f7f9fb; }
        @media print { body { background: #fff; padding: 0; } .container { border-radius: 0; } }
    </style>
    """
    parts = [
        "<!DOCTYPE html><html lang='es'><head><meta charset='utf-8'>",
        "<meta name='viewport' content='width=device-width, initial-scale=1'>",
        f"<title>Reporte de información del sistema</title>{style}</head><body>",
        "<div class='container'><h1>Reporte de información del sistema</h1>",
        "<p class='lead'>Inventario local del equipo. Uso interno.</p>",
    ]

    def add_kv(title, rows):
        parts.append(f"<h2>{_esc(title)}</h2><table class='kv'>")
        for key, value in rows:
            css = " class='error'" if str(key) == "Error" else ""
            parts.append(f"<tr><th>{_esc(key)}</th><td{css}>{_esc(value)}</td></tr>")
        parts.append("</table>")

    add_kv("Identificación del reporte", meta_rows(meta))
    for key, title in DICT_SECTIONS:
        section = data.get(key)
        if isinstance(section, dict):
            add_kv(title, section.items())

    for key, title, columns in LIST_SECTIONS:
        rows = data.get(key)
        if not isinstance(rows, list):
            continue
        parts.append(f"<h2>{_esc(title)}</h2>")
        if not rows:
            parts.append("<p class='empty'>Sin registros.</p>")
            continue
        if len(rows) == 1 and _is_only_error(rows[0]):
            parts.append(f"<p class='error'>{_esc(rows[0]['Error'])}</p>")
            continue
        header = "".join(f"<th>{_esc(column)}</th>" for column in columns)
        parts.append(f"<table><thead><tr>{header}</tr></thead><tbody>")
        for item in rows:
            parts.append("<tr>")
            if isinstance(item, dict):
                for column in columns:
                    css = " class='error'" if column == "Error" or (column == columns[0] and _is_only_error(item)) else ""
                    value = item.get("Error") if _is_only_error(item) and column == columns[0] else item.get(column, "N/A")
                    if _is_only_error(item) and column != columns[0]:
                        value = ""
                    parts.append(f"<td{css}>{_esc(value)}</td>")
            else:
                parts.append(f"<td colspan='{len(columns)}'>{_esc(item)}</td>")
            parts.append("</tr>")
        parts.append("</tbody></table>")

    generated = _esc((meta or {}).get("generado"))
    parts.append(
        f"<p class='footer'>Generado {generated}. Este archivo contiene números de serie, "
        "usuario y software instalado. Consérvelo según la política de la organización.</p>"
        "</div></body></html>"
    )
    Path(filename).write_text("".join(parts), encoding="utf-8")


def generate_pdf(data, filename, meta=None):
    font_name, font_bold = _ensure_fonts()
    wide = any(
        key in data and isinstance(data.get(key), list) and len(columns) > 5
        for key, _title, columns in LIST_SECTIONS
    )
    page_size = landscape(letter) if wide else letter
    page_width = page_size[0]
    usable = page_width - 80

    doc = SimpleDocTemplate(
        filename,
        pagesize=page_size,
        leftMargin=40,
        rightMargin=40,
        topMargin=48,
        bottomMargin=46,
        title="Reporte de información del sistema",
        author=_display((meta or {}).get("tecnico") if (meta or {}).get("tecnico") else "System Info Reporter"),
    )
    cell = ParagraphStyle(
        "Cell",
        fontName=font_name,
        fontSize=8,
        leading=10,
        textColor=colors.HexColor("#1f2933"),
    )
    header_style = ParagraphStyle(
        "HeadCell",
        fontName=font_bold,
        fontSize=8,
        leading=10,
        textColor=colors.white,
    )
    title_style = ParagraphStyle(
        "DocTitle",
        fontName=font_bold,
        fontSize=16,
        leading=20,
        alignment=TA_CENTER,
        textColor=colors.HexColor("#1f4e79"),
        spaceAfter=4,
    )
    subtitle_style = ParagraphStyle(
        "DocSub",
        fontName=font_name,
        fontSize=9,
        leading=12,
        alignment=TA_CENTER,
        textColor=colors.HexColor("#52606d"),
        spaceAfter=8,
    )
    heading_style = ParagraphStyle(
        "DocH2",
        fontName=font_bold,
        fontSize=12,
        leading=15,
        textColor=colors.HexColor("#1f4e79"),
        spaceBefore=10,
        spaceAfter=6,
    )
    error_style = ParagraphStyle(
        "DocError",
        parent=cell,
        textColor=colors.HexColor("#9b1c1c"),
    )
    table_style = TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1f4e79")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f4f7fb")]),
        ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#d9e2ec")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ])

    def paragraph(text, style=cell):
        raw = _display(text)
        safe = html.escape(raw).replace("\n", "<br/>")
        return Paragraph(safe, style)

    story = [
        Paragraph("Reporte de información del sistema", title_style),
        Paragraph("Inventario local del equipo. Uso interno.", subtitle_style),
    ]

    def add_kv(title, rows):
        story.append(Paragraph(html.escape(title), heading_style))
        body = [[paragraph("Campo", header_style), paragraph("Valor", header_style)]]
        for key, value in rows:
            value_style = error_style if str(key) == "Error" else cell
            body.append([paragraph(key), paragraph(value, value_style)])
        table = Table(body, colWidths=[160, usable - 160], repeatRows=1)
        table.setStyle(table_style)
        story.append(table)
        story.append(Spacer(1, 6))

    add_kv("Identificación del reporte", meta_rows(meta))
    for key, title in DICT_SECTIONS:
        section = data.get(key)
        if isinstance(section, dict):
            add_kv(title, list(section.items()))

    def add_list(title, columns, rows):
        story.append(Paragraph(html.escape(title), heading_style))
        if not rows:
            story.append(Paragraph("Sin registros.", cell))
            return
        if len(rows) == 1 and _is_only_error(rows[0]):
            story.append(Paragraph(html.escape(_display(rows[0]["Error"])), error_style))
            return
        width = usable / len(columns)
        body = [[paragraph(column, header_style) for column in columns]]
        for item in rows:
            if not isinstance(item, dict):
                body.append([paragraph(item)] + [paragraph("—")] * (len(columns) - 1))
                continue
            if _is_only_error(item):
                body.append([paragraph(item["Error"], error_style)] + [paragraph("—")] * (len(columns) - 1))
                continue
            body.append([paragraph(item.get(column, "N/A")) for column in columns])
        table = Table(body, colWidths=[width] * len(columns), repeatRows=1)
        table.setStyle(table_style)
        story.append(table)
        story.append(Spacer(1, 6))

    for key, title, columns in LIST_SECTIONS:
        rows = data.get(key)
        if isinstance(rows, list):
            add_list(title, columns, rows)

    host = _display((meta or {}).get("hostname"))

    def draw_page(canvas, doc_):
        canvas.saveState()
        canvas.setFillColor(colors.HexColor("#7b8794"))
        canvas.setFont(font_name, 8)
        canvas.drawString(40, 26, f"System Info Reporter  ·  {host}")
        canvas.drawRightString(page_width - 40, 26, f"Página {doc_.page}")
        canvas.restoreState()

    doc.build(story, onFirstPage=draw_page, onLaterPages=draw_page)


def _prepare_sheet(worksheet):
    worksheet.page_setup.orientation = "landscape"
    worksheet.page_setup.paperSize = worksheet.PAPERSIZE_LETTER
    worksheet.page_setup.fitToWidth = 1
    worksheet.page_setup.fitToHeight = 0
    worksheet.page_setup.horizontalCentered = True
    worksheet.sheet_properties.pageSetUpPr.fitToPage = True
    worksheet.page_margins = PageMargins(left=0.5, right=0.5, top=0.6, bottom=0.6, header=0.25, footer=0.25)
    worksheet.oddHeader.left.text = "Uso interno"
    worksheet.oddFooter.left.text = "System Info Reporter"
    worksheet.oddFooter.right.text = "Página &P de &N"
    worksheet.sheet_view.showGridLines = False
    worksheet.sheet_properties.tabColor = "1F4E79"
    worksheet.print_options.horizontalCentered = True


def generate_excel(data, filename, meta=None):
    workbook = Workbook()
    summary = workbook.active
    summary.title = "Resumen"
    _prepare_sheet(summary)

    title_font = Font(bold=True, color="1F4E79", name="Calibri", size=16)
    section_font = Font(bold=True, color="1F4E79", name="Calibri", size=13)
    label_font = Font(bold=True, name="Calibri", size=11, color="1F2933")
    value_font = Font(name="Calibri", size=11, color="1F2933")
    error_font = Font(name="Calibri", size=11, color="9B1C1C")
    header_font = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
    header_fill = PatternFill("solid", fgColor="1F4E79")
    alt_fill = PatternFill("solid", fgColor="F4F7FB")
    wrap = Alignment(wrap_text=True, vertical="center")

    summary["A1"] = "Reporte de información del sistema"
    summary["A1"].font = title_font
    summary.merge_cells("A1:B1")
    summary.row_dimensions[1].height = 24

    row = 3
    for key, value in meta_rows(meta):
        summary.cell(row, 1, key).font = label_font
        cell = summary.cell(row, 2, _display(value))
        cell.font = value_font
        cell.alignment = wrap
        row += 1
    row += 1

    for key, title in DICT_SECTIONS:
        section = data.get(key)
        if not isinstance(section, dict):
            continue
        summary.cell(row, 1, title).font = section_font
        summary.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
        row += 1
        for field, value in section.items():
            summary.cell(row, 1, str(field)).font = label_font
            cell = summary.cell(row, 2, _display(value))
            cell.font = error_font if str(field) == "Error" else value_font
            cell.alignment = wrap
            if row % 2 == 0:
                summary.cell(row, 1).fill = alt_fill
                cell.fill = alt_fill
            row += 1
        row += 1

    summary.column_dimensions["A"].width = 36
    summary.column_dimensions["B"].width = 78
    summary.row_dimensions[1].height = 26
    summary.freeze_panes = "A3"
    summary.print_title_rows = "1:1"
    summary.oddHeader.center.text = "Resumen"

    for key, title, columns in LIST_SECTIONS:
        rows = data.get(key)
        if not isinstance(rows, list):
            continue
        worksheet = workbook.create_sheet(title[:31])
        _prepare_sheet(worksheet)
        if len(rows) == 1 and _is_only_error(rows[0]):
            worksheet["A1"] = _display(rows[0]["Error"])
            worksheet["A1"].font = error_font
            worksheet.column_dimensions["A"].width = 90
            continue
        for column_index, column in enumerate(columns, start=1):
            cell = worksheet.cell(1, column_index, column)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        worksheet.row_dimensions[1].height = 22
        worksheet.freeze_panes = "A2"
        worksheet.print_title_rows = "1:1"
        if not rows:
            worksheet.cell(2, 1, "Sin registros").font = value_font
        for row_index, item in enumerate(rows, start=2):
            for column_index, column in enumerate(columns, start=1):
                if isinstance(item, dict):
                    value = item.get("Error") if _is_only_error(item) and column_index == 1 else item.get(column, "N/A")
                    if _is_only_error(item) and column_index != 1:
                        value = ""
                else:
                    value = item if column_index == 1 else ""
                cell = worksheet.cell(row_index, column_index, _display(value) if value != "" else "")
                cell.font = error_font if _is_only_error(item) and column_index == 1 else value_font
                cell.alignment = wrap
                if row_index % 2 == 0:
                    cell.fill = alt_fill
        for column_index, column in enumerate(columns, start=1):
            width = 38 if column in {"Nombre", "Modelo", "Vendedor", "Controlador"} else 20
            worksheet.column_dimensions[get_column_letter(column_index)].width = width
        if rows:
            last_row = len(rows) + 1
            worksheet.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{last_row}"

    workbook.save(filename)


def generate_json(data, filename, meta=None):
    payload = {
        "meta": meta or {},
        "inventario": data,
    }
    Path(filename).write_text(
        json.dumps(payload, ensure_ascii=False, indent=2, default=str),
        encoding="utf-8",
    )


def write_reports(data, output_dir, formats, meta=None):
    folder = Path(output_dir)
    folder.mkdir(parents=True, exist_ok=True)
    hostname = safe_filename_part((meta or {}).get("hostname") or "equipo")
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    base = folder / f"reporte_sistema_{hostname}_{stamp}"
    writers = {
        "html": (".html", generate_html),
        "pdf": (".pdf", generate_pdf),
        "excel": (".xlsx", generate_excel),
        "xlsx": (".xlsx", generate_excel),
        "json": (".json", generate_json),
    }
    generated = []
    problems = []
    written_extensions = set()
    for raw_format in formats:
        key = str(raw_format).strip().lower()
        writer = writers.get(key)
        if writer is None:
            problems.append(f"Formato no reconocido: {raw_format}")
            continue
        extension, function = writer
        if extension in written_extensions:
            continue
        written_extensions.add(extension)
        path = Path(str(base) + extension)
        try:
            function(data, str(path), meta)
        except Exception as exc:
            problems.append(f"{raw_format}: {exc}")
        else:
            generated.append(str(path))
    if not generated:
        detail = "; ".join(problems) or "No se generó ningún archivo."
        raise RuntimeError(detail)
    return generated, problems
