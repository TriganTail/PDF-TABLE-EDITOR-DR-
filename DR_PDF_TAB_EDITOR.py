from __future__ import annotations

import math
import os
import re
import sys
from io import BytesIO
from pathlib import Path
from typing import List, Optional, Sequence, Tuple

import pdfplumber
from pypdf import PdfReader, PdfWriter
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
from reportlab.platypus import Paragraph

from PyQt5.QtCore import Qt
from PyQt5.QtGui import QColor
from PyQt5.QtWidgets import (
    QApplication, QFileDialog, QGridLayout, QGroupBox, QHBoxLayout,
    QLabel, QLineEdit, QMainWindow, QMessageBox, QPushButton,
    QSizePolicy, QTableWidget, QTableWidgetItem,
    QVBoxLayout, QWidget, QAbstractItemView, QDoubleSpinBox, QCheckBox, QHeaderView, QSpinBox
)


ROWS_PER_PAGE = 12
FONT_SIZE = 8.0
LINE_LEADING = 8.0
DATA_ROW_HEIGHT = 20.0
EDITOR_HEADER_ROW_HEIGHT = 74
EDITOR_DATA_ROW_HEIGHT = 26
PDF_HEADER_MIN_HEIGHT = 42.0
ALIGN_LEFT = int(Qt.AlignLeft | Qt.AlignVCenter)
ALIGN_CENTER = int(Qt.AlignHCenter | Qt.AlignVCenter)
ALIGN_RIGHT = int(Qt.AlignRight | Qt.AlignVCenter)

VIBRO_HEADERS = [
    "№",
    "Лаб. №",
    "Скв. №",
    "Глубина отбора, м",
    "Наименование грунта",
    "Частота f, Гц",
    "Модуль деформации E50 (ГОСТ 12248.3—2020), МПа",
    "Модуль деформации после динамического воздействия E50d (ГОСТ 12248.3—2020), МПа",
    "Коэффициент виброползучести Kd (СП 22.13330.2016 п. 6.14), д.е.",
]


def _clean_text(value: object) -> str:
    return "" if value is None else str(value).strip()


def _strip_html_tags(text: str) -> str:
    return re.sub(r"<[^>]+>", "", text or "")


def _with_subscripts(text: str) -> str:
    escaped = _clean_text(text).replace("&", "&amp;")
    escaped = re.sub(r"([EЕ])50d\b", r"\1<sub>50d</sub>", escaped)
    escaped = re.sub(r"([EЕ])50\b", r"\1<sub>50</sub>", escaped)
    escaped = re.sub(r"Kd\b", r"K<sub>d</sub>", escaped)
    escaped = re.sub(r"Kd(?=\s|$)", r"K<sub>d</sub>", escaped)
    return escaped


def _choose_font() -> str:
    paths = [
        r"C:\Windows\Fonts\consola.ttf",
        r"C:\Windows\Fonts\arial.ttf",
        r"C:\Windows\Fonts\DejaVuSans.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "Helvetica",
    ]
    for path in paths:
        if path == "Helvetica":
            return "Helvetica"
        if os.path.exists(path):
            try:
                pdfmetrics.registerFont(TTFont("CustomFont", path))
                return "CustomFont"
            except Exception:
                pass
    return "Helvetica"


def _default_alignment_for_header(header: str) -> int:
    lowered = _clean_text(header).lower()
    if "наименование" in lowered or "грунт" in lowered:
        return ALIGN_LEFT
    return ALIGN_CENTER


def _alignment_to_paragraph(value: int) -> int:
    if value & int(Qt.AlignRight):
        return 2
    if value & int(Qt.AlignHCenter):
        return 1
    return 0


def _normalize_alignment(value: Optional[int], header: str = "") -> int:
    if value is None:
        return _default_alignment_for_header(header)
    if value & int(Qt.AlignRight):
        return ALIGN_RIGHT
    if value & int(Qt.AlignHCenter):
        return ALIGN_CENTER
    if value & int(Qt.AlignLeft):
        return ALIGN_LEFT
    return _default_alignment_for_header(header)


def _normalize_row(row: Sequence[object], col_count: int) -> List[str]:
    values = [_clean_text(cell) for cell in row]
    if len(values) < col_count:
        values.extend([""] * (col_count - len(values)))
    return values[:col_count]


def _extract_header_and_data(pdf_path: Path) -> Tuple[List[str], List[List[str]]]:
    header: Optional[List[str]] = None
    all_rows: List[List[str]] = []

    with pdfplumber.open(str(pdf_path)) as pdf:
        for page in pdf.pages:
            table = page.extract_table()
            if not table:
                continue

            raw_header = [_clean_text(cell) for cell in table[0]]
            if header is None:
                header = raw_header

            col_count = len(header)
            for row in table[1:]:
                clean = _normalize_row(row, col_count)
                if clean == header:
                    continue
                if any(cell for cell in clean):
                    all_rows.append(clean)

    if not header:
        raise ValueError("Не удалось извлечь таблицу из PDF.")

    return header, all_rows


def _interleave_by_blocks(rows1: List[List[str]], rows2: List[List[str]], block_size: int = 3) -> List[List[str]]:
    result: List[List[str]] = []
    block_size = max(1, int(block_size))
    for i in range(0, max(len(rows1), len(rows2)), block_size):
        result.extend(rows1[i:i + block_size])
        result.extend(rows2[i:i + block_size])
    return result


def _get_layout(pdf_path: Path, col_count_hint: int) -> dict:
    with pdfplumber.open(str(pdf_path)) as pdf:
        page = pdf.pages[0]
        tables = page.find_tables()
        if not tables:
            raise ValueError("На первой странице не найдена таблица для определения геометрии.")

        target = None
        for table in tables:
            try:
                if len(table.rows[0].cells) == col_count_hint:
                    target = table
                    break
            except Exception:
                continue

        if target is None:
            target = max(tables, key=lambda t: sum(len(row.cells) for row in t.rows))

        h_top = target.rows[0].bbox[1]
        h_bottom = target.rows[0].bbox[3]
        bg = colors.Color(0.92, 0.92, 0.92)

        try:
            cropped = page.crop((target.bbox[0], h_top, target.bbox[2], h_bottom))
            rects = cropped.rects
            if rects:
                biggest = max(rects, key=lambda r: (r["x1"] - r["x0"]) * (r["y1"] - r["y0"]))
                c = biggest.get("non_stroking_color", (0.92, 0.92, 0.92))
                if isinstance(c, (tuple, list)) and len(c) == 3:
                    bg = colors.Color(*c)
        except Exception:
            pass

        words = page.extract_words()
        leaf = next((w for w in words if "Лист" in w.get("text", "")), None)
        leaf_value_cell = None
        if leaf:
            try:
                verticals = sorted(
                    line["x0"]
                    for line in page.lines
                    if abs(line.get("x0", 0) - line.get("x1", 0)) < 0.1
                    and line.get("top", 0) <= leaf["top"]
                    and line.get("bottom", 0) >= leaf["bottom"]
                    and line.get("x0", 0) > leaf["x1"]
                )
                horizontals = sorted(
                    line["top"]
                    for line in page.lines
                    if abs(line.get("top", 0) - line.get("bottom", 0)) < 0.1
                    and line.get("x0", 0) <= leaf["x1"]
                    and line.get("x1", 0) >= leaf["x1"]
                )
                top_candidates = [y for y in horizontals if y <= leaf["top"]]
                bottom_candidates = [y for y in horizontals if y >= leaf["bottom"]]
                if len(verticals) >= 2 and top_candidates and bottom_candidates:
                    leaf_value_cell = (
                        verticals[0],
                        max(top_candidates),
                        verticals[1],
                        min(bottom_candidates),
                    )
            except Exception:
                leaf_value_cell = None
        return {
            "bbox": target.bbox,
            "ht": h_top,
            "hb_original": h_bottom,
            "header_height": max(h_bottom - h_top, PDF_HEADER_MIN_HEIGHT),
            "w": page.width,
            "h": page.height,
            "bg": bg,
            "leaf": leaf,
            "leaf_value_cell": leaf_value_cell,
        }


def _column_scores(headers: Sequence[str], rows: Sequence[Sequence[str]]) -> List[float]:
    scores: List[float] = []
    for col_idx, header in enumerate(headers):
        header_plain = _strip_html_tags(_clean_text(header))
        data_lengths = [len(_clean_text(row[col_idx])) for row in rows if col_idx < len(row)]
        max_data = max(data_lengths, default=0)
        avg_data = (sum(data_lengths) / len(data_lengths)) if data_lengths else 0

        score = max(8.0, len(header_plain) * 1.8, max_data * 0.9, avg_data * 1.2)

        lowered = header_plain.lower()
        if col_idx == 0:
            score *= 0.55
        if "наименование" in lowered or "грунт" in lowered:
            score *= 1.45
        if "модуль" in lowered or "коэффициент" in lowered:
            score *= 1.25
        if "глубина" in lowered:
            score *= 1.10

        scores.append(score)
    return scores


def _calc_widths(total_w: float, headers: Sequence[str], rows: Sequence[Sequence[str]], ui_widths: Optional[List[float]] = None) -> List[float]:
    col_count = len(headers)
    if col_count == 0:
        return []

    # Если мы используем ручные настройки из интерфейса
    if ui_widths and len(ui_widths) == col_count and sum(ui_widths) > 0:
        total_ui = sum(ui_widths)
        return [total_w * (w / total_ui) for w in ui_widths]

    # Иначе старый автоматический расчет
    min_w = 26.0 if col_count >= 12 else 34.0
    minimums = [min_w] * col_count
    if col_count > 0:
        minimums[0] = min(30.0, max(20.0, min_w - 6.0))

    minimum_total = sum(minimums)
    if minimum_total >= total_w:
        return [total_w / col_count] * col_count

    scores = _column_scores(headers, rows)
    score_total = sum(scores) or float(col_count)
    extra = total_w - minimum_total

    widths = [minimums[i] + (extra * scores[i] / score_total) for i in range(col_count)]
    widths[-1] += total_w - sum(widths)
    return widths


def _draw_page_number(c: canvas.Canvas, layout: dict, font: str, page_index: int, total_pages: int) -> None:
    leaf = layout.get("leaf")
    if not leaf:
        return

    page_text = f"{page_index} / {total_pages}"
    cell = layout.get("leaf_value_cell")
    c.setFillColor(colors.white)

    if cell:
        x0, y_top, x1, y_bottom = cell
        pad = 1.2
        cell_bottom = layout["h"] - y_bottom
        cell_height = y_bottom - y_top
        center_x = (x0 + x1) / 2
        baseline_y = cell_bottom + (cell_height - 8) / 2 + 2.2
        c.rect(
            x0 + pad,
            cell_bottom + pad,
            max(1.0, (x1 - x0) - 2 * pad),
            max(1.0, cell_height - 2 * pad),
            stroke=0,
            fill=1,
        )
    else:
        center_x = leaf["x1"] + 45
        baseline_y = layout["h"] - leaf["bottom"] + 2
        clear_width = max(34.0, c.stringWidth(page_text, font, 8) + 8)
        c.rect(
            center_x - clear_width / 2,
            baseline_y - 2,
            clear_width,
            7.0,
            stroke=0,
            fill=1,
        )

    c.setFont(font, 8)
    c.setFillColor(colors.black)
    c.drawCentredString(center_x, baseline_y, page_text)


def _draw_page(
        c: canvas.Canvas,
        page_h: float,
        layout: dict,
        widths: Sequence[float],
        rows: Sequence[Sequence[str]],
        font: str,
        headers: Sequence[str],
        alignments: Sequence[int],
        base_font_size: float,
        row_height: float,
) -> None:
    tx0, _, tx1, _ = layout["bbox"]
    ht = layout["ht"]
    header_height = layout["header_height"]
    hb = ht + header_height

    x_pts = [tx0]
    for width in widths:
        x_pts.append(x_pts[-1] + width)

    scale = (tx1 - tx0) / (x_pts[-1] - tx0) if x_pts[-1] != tx0 else 1.0
    x_pts = [tx0 + (x - tx0) * scale for x in x_pts]
    final_right = x_pts[-1]

    data_h = len(rows) * row_height
    clear_h = ROWS_PER_PAGE * row_height

    c.setFillColor(colors.white)
    c.rect(tx0 - 1, page_h - hb - clear_h - 2, (final_right - tx0) + 2, header_height + clear_h + 4, stroke=0, fill=1)
    c.setFillColor(layout["bg"])
    c.rect(tx0, page_h - hb, final_right - tx0, header_height, stroke=0, fill=1)

    c.setStrokeColor(colors.black)
    c.setLineWidth(0.5)

    c.line(tx0, page_h - ht, final_right, page_h - ht)
    c.line(tx0, page_h - hb, final_right, page_h - hb)
    for row_index in range(1, len(rows) + 1):
        y = hb + row_index * row_height
        c.line(tx0, page_h - y, final_right, page_h - y)

    bottom_y = hb + data_h
    for x in x_pts:
        c.line(x, page_h - bottom_y, x, page_h - ht)

    # Отрисовка шапки
    header_style = ParagraphStyle("HeaderStyle", fontName=font, fontSize=base_font_size, leading=base_font_size * 1.1,
                                  alignment=1)
    for col_idx, text in enumerate(headers):
        if col_idx >= len(x_pts) - 1:
            break
        paragraph = Paragraph(_with_subscripts(text).replace("\n", "<br/>"), header_style)
        cell_w = x_pts[col_idx + 1] - x_pts[col_idx]
        paragraph.wrap(cell_w - 4, header_height - 4)
        y_pos = page_h - hb + (header_height - paragraph.height) / 2
        paragraph.drawOn(c, x_pts[col_idx] + 2, max(y_pos, page_h - hb + 2))

    # Отрисовка данных с АДАПТИВНЫМ ШРИФТОМ
    for row_idx, data in enumerate(rows):
        y_top = hb + row_idx * row_height
        for col_idx, value in enumerate(data):
            if col_idx >= len(x_pts) - 1:
                break
            cell_w = x_pts[col_idx + 1] - x_pts[col_idx]
            header_name = _clean_text(headers[col_idx]).lower() if col_idx < len(headers) else ""

            align = _alignment_to_paragraph(
                alignments[col_idx] if col_idx < len(alignments) else _default_alignment_for_header(header_name)
            )
            text_html = _with_subscripts(value).replace("\n", "<br/>")

            # Умный цикл: пытаемся вписать текст, уменьшая шрифт, если нужно
            current_fs = base_font_size
            while current_fs >= 4.0:
                style = ParagraphStyle(
                    f"TempStyle_{current_fs}",
                    fontName=font, fontSize=current_fs, leading=current_fs * 1.05, alignment=align
                )
                paragraph = Paragraph(text_html, style)
                w, h = paragraph.wrap(cell_w - 4, row_height - 2)

                # Если текст поместился по высоте и ширине ячейки, выходим из цикла
                if h <= (row_height - 2) and w <= (cell_w - 4):
                    break
                current_fs -= 0.5  # Иначе делаем шрифт чуть меньше

            paragraph.drawOn(c, x_pts[col_idx] + 2, page_h - (y_top + row_height) + (row_height - h) / 2)


def export_table_to_pdf(template_pdf: Path, output_pdf: Path, headers: List[str], rows: List[List[str]],
                        ui_widths: Optional[List[float]] = None, alignments: Optional[List[int]] = None,
                        font_size: float = 8.0,
                        row_height: float = 20.0) -> Path:
    if not headers:
        raise ValueError("Нет заголовков для экспорта.")

    normalized_rows: List[List[str]] = []
    for row in rows:
        current = list(row[: len(headers)])
        if len(current) < len(headers):
            current.extend([""] * (len(headers) - len(current)))
        normalized_rows.append([_clean_text(cell) for cell in current])

    font = _choose_font()
    layout = _get_layout(template_pdf, len(headers))
    widths = _calc_widths(layout["bbox"][2] - layout["bbox"][0], headers, normalized_rows, ui_widths)
    normalized_alignments = [
        _normalize_alignment(alignments[idx] if alignments and idx < len(alignments) else None, headers[idx])
        for idx in range(len(headers))
    ]

    writer = PdfWriter()

    # Базовая логика редактора: строго 12 строк на страницу.
    # Это соответствует шаблону и не ломает старое поведение.
    rows_per_page = ROWS_PER_PAGE
    total_pages = max(1, math.ceil(len(normalized_rows) / rows_per_page))
    chunks = [normalized_rows[i:i + rows_per_page] for i in range(0, len(normalized_rows), rows_per_page)] or [[]]

    for page_index, chunk in enumerate(chunks, start=1):
        stream = BytesIO()
        c = canvas.Canvas(stream, pagesize=(layout["w"], layout["h"]))
        _draw_page(c, layout["h"], layout, widths, chunk, font, headers, normalized_alignments, font_size, row_height)
        _draw_page_number(c, layout, font, page_index, total_pages)
        c.save()
        stream.seek(0)

        # Важно читать страницу шаблона заново для каждого листа.
        # Повторный clone одной и той же страницы в один PdfWriter может переиспользовать объект
        # и слить несколько наложений в одну страницу.
        base_page = PdfReader(str(template_pdf)).pages[0]
        base_page.merge_page(PdfReader(stream).pages[0])
        writer.add_page(base_page)

    with open(output_pdf, "wb") as file_obj:
        writer.write(file_obj)

    return output_pdf


class PdfTableEditorSelfTest:
    """Мини-проверка экспорта на реальных 1.pdf и 2.pdf без запуска GUI."""

    def __init__(self, work_dir: Path) -> None:
        self.work_dir = work_dir
        self.pdf1 = work_dir / "1.pdf"
        self.pdf2 = work_dir / "2.pdf"
        self.output = work_dir / "1_edited_test.pdf"

    def run(self) -> None:
        if not self.pdf1.exists():
            raise FileNotFoundError(f"Не найден файл: {self.pdf1}")
        if not self.pdf2.exists():
            raise FileNotFoundError(f"Не найден файл: {self.pdf2}")

        headers, rows1 = _extract_header_and_data(self.pdf1)
        _, rows2 = _extract_header_and_data(self.pdf2)
        rows = _interleave_by_blocks(rows1, rows2)

        print(f"PDF 1 rows: {len(rows1)}")
        print(f"PDF 2 rows: {len(rows2)}")
        print(f"Merged rows: {len(rows)}")
        print(f"Headers: {len(headers)}")
        for page_index, start in enumerate(range(0, len(rows), ROWS_PER_PAGE), start=1):
            chunk = rows[start:start + ROWS_PER_PAGE]
            first_col = [row[0] if row else "" for row in chunk]
            print(f"Expected page {page_index}: {len(chunk)} rows | first column: {first_col}")

        export_table_to_pdf(
            self.pdf1,
            self.output,
            headers,
            rows,
            ui_widths=None,
            alignments=None,
            font_size=FONT_SIZE,
            row_height=DATA_ROW_HEIGHT,
        )
        print(f"Exported: {self.output}")
        self.inspect_export()
        self.render_export_previews()

    def inspect_export(self) -> None:
        with pdfplumber.open(str(self.output)) as pdf:
            print(f"Export pages: {len(pdf.pages)}")
            for page_index, page in enumerate(pdf.pages, start=1):
                table = page.extract_table()
                if not table:
                    print(f"Page {page_index}: no table extracted")
                    continue

                non_empty_rows = []
                for row in table[1:]:
                    clean = [_clean_text(cell) for cell in row]
                    if any(clean):
                        non_empty_rows.append(clean)

                first_col = [row[0] if row else "" for row in non_empty_rows]
                print(
                    f"Actual page {page_index}: {len(non_empty_rows)} non-empty rows | first column: {first_col}"
                )
        print("Note: pdfplumber may still see text hidden under white fill; use PNG previews for visual check.")

    def render_export_previews(self) -> None:
        try:
            import fitz  # type: ignore
        except Exception:
            print("PNG previews skipped: PyMuPDF/fitz is not installed.")
            return

        doc = fitz.open(str(self.output))
        for index, page in enumerate(doc, start=1):
            preview_path = self.work_dir / f"{self.output.stem}_page_{index}.png"
            page.get_pixmap(matrix=fitz.Matrix(1.5, 1.5)).save(str(preview_path))
            print(f"Preview page {index}: {preview_path}")


class PdfTableEditor(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("DR | PDF EDITOR")
        self.resize(1200, 780)
        self.template_pdf: Optional[Path] = None
        self.column_alignments: List[int] = [ALIGN_CENTER]
        self._build_ui()

    def _build_ui(self) -> None:
        central = QWidget(self)
        self.setCentralWidget(central)
        root = QVBoxLayout(central)

        # --- БЛОК 1: ФАЙЛЫ ---
        files_box = QGroupBox("PDF файлы")
        files_layout = QGridLayout(files_box)
        root.addWidget(files_box)

        self.pdf1_edit = QLineEdit()
        self.pdf2_edit = QLineEdit()
        btn_pdf1 = QPushButton("Обзор PDF 1")
        btn_pdf1.clicked.connect(lambda: self._pick_pdf(self.pdf1_edit))
        btn_pdf2 = QPushButton("Обзор PDF 2")
        btn_pdf2.clicked.connect(lambda: self._pick_pdf(self.pdf2_edit))

        files_layout.addWidget(QLabel("PDF 1 (шаблон и источник):"), 0, 0)
        files_layout.addWidget(self.pdf1_edit, 0, 1)
        files_layout.addWidget(btn_pdf1, 0, 2)
        files_layout.addWidget(QLabel("PDF 2 (дополнительный источник):"), 1, 0)
        files_layout.addWidget(self.pdf2_edit, 1, 1)
        files_layout.addWidget(btn_pdf2, 1, 2)

        self.mix_pdf2_check = QCheckBox("Подмешивать PDF 2 блоками")
        self.mix_pdf2_check.setChecked(True)
        files_layout.addWidget(self.mix_pdf2_check, 2, 0)
        mix_options_layout = QHBoxLayout()
        mix_options_layout.addWidget(QLabel("Строк в блоке:"))
        self.mix_block_spin = QSpinBox()
        self.mix_block_spin.setRange(1, 100)
        self.mix_block_spin.setValue(3)
        self.mix_block_spin.setEnabled(self.mix_pdf2_check.isChecked())
        self.mix_pdf2_check.toggled.connect(self.mix_block_spin.setEnabled)
        mix_options_layout.addWidget(self.mix_block_spin)
        mix_options_layout.addStretch(1)
        files_layout.addLayout(mix_options_layout, 2, 1, 1, 2)

        # --- БЛОК 2: НАСТРОЙКИ PDF (НОВОЕ) ---
        settings_box = QGroupBox("Настройки PDF (Адаптивность)")
        settings_layout = QHBoxLayout(settings_box)
        root.addWidget(settings_box)

        settings_layout.addWidget(QLabel("Шрифт (базовый):"))
        self.font_spin = QDoubleSpinBox()
        self.font_spin.setValue(8.0)
        self.font_spin.setRange(4.0, 14.0)
        self.font_spin.setSingleStep(0.5)
        settings_layout.addWidget(self.font_spin)

        settings_layout.addWidget(QLabel("Высота строки:"))
        self.row_h_spin = QDoubleSpinBox()
        self.row_h_spin.setValue(20.0)
        self.row_h_spin.setRange(10.0, 50.0)
        settings_layout.addWidget(self.row_h_spin)

        self.use_ui_widths_check = QCheckBox("Ширина столбцов как в редакторе (двигайте мышкой)")
        self.use_ui_widths_check.setChecked(True)
        settings_layout.addWidget(self.use_ui_widths_check)
        settings_layout.addStretch(1)

        # --- БЛОК 3: КНОПКИ ЗАГРУЗКИ ---
        actions_layout = QHBoxLayout()
        root.addLayout(actions_layout)
        self.load_btn = QPushButton("Загрузить таблицу из PDF")
        self.load_btn.clicked.connect(self.load_from_pdf)
        actions_layout.addWidget(self.load_btn)
        self.vibro_btn = QPushButton("Поставить шапку 'вибро'")
        self.vibro_btn.clicked.connect(self.apply_vibro_headers)
        actions_layout.addWidget(self.vibro_btn)
        #self.apply_seals_btn = QPushButton("Заполнить колонку пломб")
        #self.apply_seals_btn.clicked.connect(self.apply_seals_to_table)
        #actions_layout.addWidget(self.apply_seals_btn)
        actions_layout.addStretch(1)

        # --- БЛОК 4: РЕДАКТИРОВАНИЕ ТАБЛИЦЫ ---
        edit_layout = QHBoxLayout()
        root.addLayout(edit_layout)
        self.add_col_btn = QPushButton("+ столбец")
        self.add_col_btn.clicked.connect(self.add_column)
        edit_layout.addWidget(self.add_col_btn)
        self.remove_col_btn = QPushButton("- столбец")
        self.remove_col_btn.clicked.connect(self.remove_selected_columns)
        edit_layout.addWidget(self.remove_col_btn)
        self.add_row_btn = QPushButton("+ строка")
        self.add_row_btn.clicked.connect(self.add_row)
        edit_layout.addWidget(self.add_row_btn)
        self.remove_row_btn = QPushButton("- строка")
        self.remove_row_btn.clicked.connect(self.remove_selected_rows)
        edit_layout.addWidget(self.remove_row_btn)
        self.align_left_btn = QPushButton("Текст влево")
        self.align_left_btn.clicked.connect(lambda: self.apply_alignment(ALIGN_LEFT))
        edit_layout.addWidget(self.align_left_btn)
        self.align_center_btn = QPushButton("Текст по центру")
        self.align_center_btn.clicked.connect(lambda: self.apply_alignment(ALIGN_CENTER))
        edit_layout.addWidget(self.align_center_btn)
        self.align_right_btn = QPushButton("Текст вправо")
        self.align_right_btn.clicked.connect(lambda: self.apply_alignment(ALIGN_RIGHT))
        edit_layout.addWidget(self.align_right_btn)
        edit_layout.addStretch(1)
        self.export_btn = QPushButton("Экспорт в PDF")
        self.export_btn.clicked.connect(self.export_pdf)
        edit_layout.addWidget(self.export_btn)

        # --- БЛОК 5: РАБОЧАЯ ЗОНА ---
        body_layout = QHBoxLayout()
        root.addLayout(body_layout, 1)

        self.table = QTableWidget(1, 1)
        self.table.setWordWrap(True)
        self.table.setAlternatingRowColors(False)
        self.table.setSelectionBehavior(QAbstractItemView.SelectItems)
        self.table.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.table.setEditTriggers(
            QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed | QAbstractItemView.AnyKeyPressed)
        self.table.verticalHeader().setVisible(True)

        # ВКЛЮЧАЕМ ШАПКУ И РАЗРЕШАЕМ МЕНЯТЬ РАЗМЕР КОЛОНОК!
        self.table.horizontalHeader().setVisible(True)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)

        self.table.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        body_layout.addWidget(self.table, 1)

        self.status_label = QLabel("Готово.")
        root.addWidget(self.status_label)

        self._populate_table(["Колонка 1"], [])

    def _set_status(self, text: str) -> None:
        self.status_label.setText(text)

    def _pick_pdf(self, target: QLineEdit) -> None:
        file_path, _ = QFileDialog.getOpenFileName(self, "Выберите PDF", "", "PDF files (*.pdf)")
        if file_path:
            target.setText(file_path)

    def _sync_column_alignments(self, headers: Sequence[str], alignments: Optional[Sequence[int]] = None) -> None:
        if alignments is not None:
            self.column_alignments = [
                _normalize_alignment(alignments[idx] if idx < len(alignments) else None, headers[idx])
                for idx in range(len(headers))
            ]
            return
        existing = list(self.column_alignments)
        self.column_alignments = [
            _normalize_alignment(existing[idx] if idx < len(existing) else None, headers[idx])
            for idx in range(len(headers))
        ]

    def _set_item_alignment(self, item: QTableWidgetItem, col: int, row: int) -> None:
        if row == 0:
            item.setTextAlignment(ALIGN_CENTER)
            return
        alignment = self.column_alignments[col] if col < len(self.column_alignments) else ALIGN_CENTER
        item.setTextAlignment(alignment)

    def _populate_table(self, headers: List[str], rows: List[List[str]], alignments: Optional[Sequence[int]] = None) -> None:
        if not headers:
            headers = ["Колонка 1"]

        col_count = len(headers)
        self._sync_column_alignments(headers, alignments)
        self.table.blockSignals(True)
        self.table.clearContents()
        self.table.setColumnCount(col_count)
        self.table.setRowCount(len(rows) + 1)

        for col_idx, header in enumerate(headers):
            item = QTableWidgetItem(_clean_text(header))
            self._set_item_alignment(item, col_idx, 0)
            self.table.setItem(0, col_idx, item)

        for row_idx, row in enumerate(rows, start=1):
            normalized = list(row[:col_count])
            if len(normalized) < col_count:
                normalized.extend([""] * (col_count - len(normalized)))
            for col_idx, value in enumerate(normalized):
                item = QTableWidgetItem(_clean_text(value))
                self._set_item_alignment(item, col_idx, row_idx)
                self.table.setItem(row_idx, col_idx, item)

        self._restyle_table()
        self.table.resizeColumnsToContents()
        self.table.blockSignals(False)

    def _restyle_table(self) -> None:
        self.table.setRowHeight(0, EDITOR_HEADER_ROW_HEIGHT)
        for row in range(1, self.table.rowCount()):
            self.table.setRowHeight(row, EDITOR_DATA_ROW_HEIGHT)

        for col in range(self.table.columnCount()):
            item = self.table.item(0, col)
            if item is None:
                item = QTableWidgetItem("")
                self.table.setItem(0, col, item)
            item.setBackground(QColor(225, 225, 225))
            item.setTextAlignment(Qt.AlignCenter)

        for row in range(1, self.table.rowCount()):
            for col in range(self.table.columnCount()):
                item = self.table.item(row, col)
                if item is None:
                    item = QTableWidgetItem("")
                    self.table.setItem(row, col, item)
                self._set_item_alignment(item, col, row)

    def _collect_table(self, include_empty_rows: bool = False) -> Tuple[List[str], List[List[str]]]:
        headers: List[str] = []
        for col in range(self.table.columnCount()):
            item = self.table.item(0, col)
            headers.append(_clean_text(item.text() if item else ""))

        rows: List[List[str]] = []
        for row in range(1, self.table.rowCount()):
            row_values: List[str] = []
            for col in range(self.table.columnCount()):
                item = self.table.item(row, col)
                row_values.append(_clean_text(item.text() if item else ""))
            if include_empty_rows or any(cell for cell in row_values):
                rows.append(row_values)
        return headers, rows

    def _append_empty_column(self, title: str = "Новый столбец", index: Optional[int] = None) -> int:
        insert_at = self.table.columnCount() if index is None else max(0, min(index, self.table.columnCount()))
        self.table.insertColumn(insert_at)
        default_alignment = _default_alignment_for_header(title)
        self.column_alignments.insert(insert_at, default_alignment)
        for row in range(self.table.rowCount()):
            item = QTableWidgetItem(title if row == 0 else "")
            self._set_item_alignment(item, insert_at, row)
            self.table.setItem(row, insert_at, item)
        self._restyle_table()
        return insert_at

    def _find_column_by_header(self, expected_title: str) -> int:
        expected = expected_title.strip().lower()
        for col in range(self.table.columnCount()):
            item = self.table.item(0, col)
            if item and item.text().strip().lower() == expected:
                return col
        return -1

    def load_from_pdf(self) -> None:
        try:
            pdf1 = Path(self.pdf1_edit.text().strip())
            pdf2_raw = self.pdf2_edit.text().strip()
            pdf2 = Path(pdf2_raw) if pdf2_raw else None

            if not pdf1.exists():
                raise FileNotFoundError("Выберите корректный PDF 1.")
            if pdf2 is not None and not pdf2.exists():
                raise FileNotFoundError("Путь к PDF 2 некорректен.")

            headers, rows1 = _extract_header_and_data(pdf1)
            rows = rows1
            load_mode = "PDF 1"
            if pdf2 is not None:
                _, rows2 = _extract_header_and_data(pdf2)
                if self.mix_pdf2_check.isChecked():
                    block_size = self.mix_block_spin.value()
                    rows = _interleave_by_blocks(rows1, rows2, block_size)
                    load_mode = f"PDF 1 + PDF 2, подмешивание по {block_size}"
                else:
                    rows = rows1 + rows2
                    load_mode = "PDF 1 + PDF 2, подряд"

            self.template_pdf = pdf1
            self._populate_table(headers, rows)
            self._set_status(f"Загружено строк: {len(rows)} | столбцов: {len(headers)} | {load_mode}")
        except Exception as exc:
            QMessageBox.critical(self, "Ошибка", str(exc))

    def apply_vibro_headers(self) -> None:
        target_columns = max(self.table.columnCount(), len(VIBRO_HEADERS))
        while self.table.columnCount() < target_columns:
            self._append_empty_column()

        for col_idx in range(target_columns):
            title = VIBRO_HEADERS[col_idx] if col_idx < len(VIBRO_HEADERS) else f"Колонка {col_idx + 1}"
            item = self.table.item(0, col_idx)
            if item is None:
                item = QTableWidgetItem(title)
                self.table.setItem(0, col_idx, item)
            else:
                item.setText(title)
            if col_idx < len(self.column_alignments):
                self.column_alignments[col_idx] = _default_alignment_for_header(title)
        self._restyle_table()
        self._set_status("Шапка заменена на вариант 'вибро'.")

    def add_column(self) -> None:
        current = self.table.currentColumn()
        insert_at = self.table.columnCount() if current < 0 else current + 1
        headers, rows = self._collect_table(include_empty_rows=True)
        headers.insert(insert_at, "Новый столбец")
        for row in rows:
            row.insert(insert_at, "")
        alignments = list(self.column_alignments)
        alignments.insert(insert_at, _default_alignment_for_header("Новый столбец"))
        self._populate_table(headers, rows, alignments)
        self.table.setCurrentCell(0, insert_at)
        self._set_status("Столбец добавлен.")

    def remove_selected_columns(self) -> None:
        selected = sorted({index.column() for index in self.table.selectedIndexes()}, reverse=True)
        if not selected:
            current = self.table.currentColumn()
            if current >= 0:
                selected = [current]
        if not selected:
            QMessageBox.information(self, "Информация", "Выберите столбец для удаления.")
            return
        if len(selected) >= self.table.columnCount():
            QMessageBox.warning(self, "Внимание", "Нельзя удалить все столбцы.")
            return

        headers, rows = self._collect_table(include_empty_rows=True)
        alignments = list(self.column_alignments)
        for col in selected:
            headers.pop(col)
            if col < len(alignments):
                alignments.pop(col)
            for row in rows:
                if col < len(row):
                    row.pop(col)
        self._populate_table(headers, rows, alignments)
        self._set_status(f"Удалено столбцов: {len(selected)}")

    def apply_alignment(self, alignment: int) -> None:
        selected_columns = sorted({index.column() for index in self.table.selectedIndexes() if index.row() > 0})
        if not selected_columns:
            current = self.table.currentColumn()
            if current >= 0:
                selected_columns = [current]
        if not selected_columns:
            QMessageBox.information(self, "Информация", "Выберите ячейки или столбец для выравнивания.")
            return

        for col in selected_columns:
            if col < len(self.column_alignments):
                self.column_alignments[col] = alignment
            for row in range(1, self.table.rowCount()):
                item = self.table.item(row, col)
                if item is None:
                    item = QTableWidgetItem("")
                    self.table.setItem(row, col, item)
                self._set_item_alignment(item, col, row)
        self._set_status("Выравнивание текста обновлено.")

    def add_row(self, silent: bool = False) -> None:
        current = self.table.currentRow()
        insert_at = self.table.rowCount() if current <= 0 else current + 1
        self.table.insertRow(insert_at)
        for col in range(self.table.columnCount()):
            self.table.setItem(insert_at, col, QTableWidgetItem(""))
        self.table.setRowHeight(insert_at, EDITOR_DATA_ROW_HEIGHT)
        self._restyle_table()
        if not silent:
            self._set_status("Строка добавлена.")

    def remove_selected_rows(self) -> None:
        selected = sorted({index.row() for index in self.table.selectedIndexes() if index.row() > 0}, reverse=True)
        if not selected:
            current = self.table.currentRow()
            if current > 0:
                selected = [current]
        if not selected:
            QMessageBox.information(self, "Информация", "Выберите строку данных для удаления.")
            return

        for row in selected:
            self.table.removeRow(row)
        self._restyle_table()
        self._set_status(f"Удалено строк: {len(selected)}")

    def export_pdf(self) -> None:
        try:
            template = self.template_pdf or Path(self.pdf1_edit.text().strip())
            if not template or not template.exists():
                raise FileNotFoundError("Сначала выберите и загрузите PDF 1.")

            headers, rows = self._collect_table()
            if not headers:
                raise ValueError("Нет данных для экспорта.")

            default_name = f"{template.stem}_edited.pdf"
            output_file, _ = QFileDialog.getSaveFileName(
                self, "Сохранить PDF", str(template.with_name(default_name)), "PDF files (*.pdf)"
            )
            if not output_file:
                return

            # Читаем настройки из UI
            ui_widths = None
            if self.use_ui_widths_check.isChecked():
                ui_widths = [self.table.columnWidth(i) for i in range(self.table.columnCount())]

            font_size = self.font_spin.value()
            row_height = self.row_h_spin.value()

            result = export_table_to_pdf(
                template,
                Path(output_file),
                headers,
                rows,
                ui_widths,
                self.column_alignments,
                font_size,
                row_height,
            )
            self._set_status(f"Экспорт завершён: {result.name}")
            open_file = QMessageBox.question(
                self, "Готово", f"PDF сохранён:\n{result}\n\nОткрыть файл?",
                QMessageBox.Yes | QMessageBox.No, QMessageBox.Yes,
            )
            if open_file == QMessageBox.Yes:
                os.startfile(str(result)) if sys.platform.startswith("win") else None
        except Exception as exc:
            QMessageBox.critical(self, "Ошибка", str(exc))


def main() -> None:
    if "--test" in sys.argv:
        PdfTableEditorSelfTest(Path(__file__).resolve().parent).run()
        return

    app = QApplication(sys.argv)
    window = PdfTableEditor()
    window.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
