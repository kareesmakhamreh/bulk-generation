#!/usr/bin/env python3
"""
Badge Generator — HD export + optional groups + 4-per-page PDF + color picker + Arabic

What you get:
- Optional grouping (pick "(None)" to disable groups).
- Output modes include:
  - PNG per participant
  - PDF per participant
  - PDF per group
  - All-in-one PDF
  - ZIP groups + PNGs
  - 4-per-page PDF (by group)
  - 4-per-page PDF (all participants)
- Font color picker (applies to all drawn text, including serial).
- High-resolution exports by default (300 DPI). PDF templates are rendered at export DPI.
- Arabic shaping + RTL alignment with fallback fonts.
- Full-res export parity (preview is downscaled ONLY for the on-screen preview).
- Name text is CENTER-ANCHORED: given X/Y are treated as the center of the name.
"""

import os
import sys
import re
import io
import gc
import csv
import zipfile
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
try:
    RESAMPLE_LANCZOS = Image.Resampling.LANCZOS  # Pillow >= 10
except AttributeError:
    RESAMPLE_LANCZOS = Image.LANCZOS

from pdf2image import convert_from_path
import pandas as pd
import arabic_reshaper
from bidi.algorithm import get_display

from PySide6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QPushButton, QLabel,
    QFileDialog, QComboBox, QSpinBox, QLineEdit, QMessageBox, QCheckBox, QTableWidget,
    QTableWidgetItem, QSizePolicy, QScrollArea, QColorDialog
)
from PySide6.QtCore import Qt, QByteArray
from PySide6.QtGui import QPixmap, QColor

# --- CONFIG ---
MAX_DIM = 1600               # preview max dimension (speed)
PDF_DPI_DEFAULT = 300        # default high DPI for export (crisp/HD)
ARABIC_RE = re.compile(r'[؀-ۿݐ-ݿࢠ-ࣿ]')


def contains_arabic(text: str) -> bool:
    return bool(ARABIC_RE.search(text or ''))


def reshape_for_display(text: str) -> str:
    try:
        reshaped = arabic_reshaper.reshape(text or "")
        return get_display(reshaped)
    except Exception:
        return text or ""


def downscale_image(img: Image.Image, max_dim: int = MAX_DIM) -> Image.Image:
    w, h = img.size
    if max(w, h) <= max_dim:
        return img
    scale = max_dim / float(max(w, h))
    new_size = (int(w * scale), int(h * scale))
    return img.resize(new_size, RESAMPLE_LANCZOS)


def pil_image_to_qpixmap(img: Image.Image) -> QPixmap:
    buf = io.BytesIO()
    img.save(buf, format='PNG')
    q = QPixmap()
    q.loadFromData(QByteArray(buf.getvalue()))
    return q


def a4_size_pixels(dpi: int) -> tuple[int, int]:
    # A4 = 8.27 x 11.69 inches
    return int(8.27 * dpi), int(11.69 * dpi)


class FieldRow(QWidget):
    """One text field to render: choose column, X, Y, Size."""
    def __init__(self, columns, on_change):
        super().__init__()
        self.on_change = on_change
        layout = QHBoxLayout(self)
        self.col_combo = QComboBox(); self.col_combo.addItems(columns)
        self.x = QSpinBox(); self.x.setRange(0, 10000); self.x.setValue(100)
        self.y = QSpinBox(); self.y.setRange(0, 10000); self.y.setValue(100)
        self.size = QSpinBox(); self.size.setRange(8, 600); self.size.setValue(48)
        self.col_combo.currentIndexChanged.connect(self.on_change)
        self.x.valueChanged.connect(self.on_change)
        self.y.valueChanged.connect(self.on_change)
        self.size.valueChanged.connect(self.on_change)
        layout.addWidget(QLabel('Column:')); layout.addWidget(self.col_combo)
        layout.addWidget(QLabel('X:')); layout.addWidget(self.x)
        layout.addWidget(QLabel('Y:')); layout.addWidget(self.y)
        layout.addWidget(QLabel('Size:')); layout.addWidget(self.size)

    def spec(self):
        return {
            'column': self.col_combo.currentText(),
            'x': self.x.value(),
            'y': self.y.value(),
            'size': self.size.value(),
        }


class BadgeGenerator(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle('Badge Generator — HD + Preview + Arabic')
        self.resize(1180, 780)

        # Paths & data
        self.template_path = None
        self.data_path = None
        self.output_folder = os.path.join(os.getcwd(), 'output')
        self.data = None

        # Template images
        self.template_img_full = None      # full-res PIL image (RGBA) or None when PDF
        self.template_img_preview = None   # downscaled for preview (RGBA)
        self.template_is_pdf = False

        # Font color (default: black)
        self.font_color_qt = QColor(0, 0, 0)
        self.font_color_rgba = (0, 0, 0, 255)

        # UI build
        main_layout = QHBoxLayout()
        left = QVBoxLayout()

        # Template controls
        self.template_label = QLabel('Template: None')
        self.btn_template = QPushButton('Select Template (PNG/JPG/PDF)')
        self.btn_template.clicked.connect(self.select_template)
        left.addWidget(self.template_label)
        left.addWidget(self.btn_template)

        # Data controls
        self.data_label = QLabel('Excel/CSV: None')
        self.btn_data = QPushButton('Select Excel/CSV')
        self.btn_data.clicked.connect(self.select_data)
        left.addWidget(self.data_label)
        left.addWidget(self.btn_data)

        # Table for data (small)
        self.table = QTableWidget(0, 0)
        self.table.setMinimumHeight(140)
        left.addWidget(self.table)

        # Button to load selected row into preview
        self.btn_load_row = QPushButton('Load selected row into preview')
        self.btn_load_row.clicked.connect(self.load_selected_row_into_preview)
        left.addWidget(self.btn_load_row)

        # Output folder
        self.output_label = QLabel(f'Output Folder: {self.output_folder}')
        self.btn_output = QPushButton('Choose Output Folder')
        self.btn_output.clicked.connect(self.choose_output)
        left.addWidget(self.output_label)
        left.addWidget(self.btn_output)

        # Output format and DPI
        fmt_row = QHBoxLayout()
        self.format_combo = QComboBox()
        self.format_combo.addItems([
            'PNG per participant',
            'PDF per participant',
            'PDF per group',
            'All-in-one PDF',
            'ZIP groups + PNGs',
            '4-per-page PDF (by group)',
            '4-per-page PDF (all participants)',
        ])
        fmt_row.addWidget(QLabel('Output format:'))
        fmt_row.addWidget(self.format_combo)

        self.dpi_spin = QSpinBox(); self.dpi_spin.setRange(150, 600); self.dpi_spin.setValue(PDF_DPI_DEFAULT)
        fmt_row.addWidget(QLabel('Export DPI:'))
        fmt_row.addWidget(self.dpi_spin)
        left.addLayout(fmt_row)

        # Name / Group selectors (group optional)
        col_row = QHBoxLayout()
        self.name_combo = QComboBox(); self.group_combo = QComboBox()
        col_row.addWidget(QLabel('Name column:')); col_row.addWidget(self.name_combo)
        col_row.addWidget(QLabel('Group column:')); col_row.addWidget(self.group_combo)
        left.addLayout(col_row)

        # Preview quick field (manual name)
        prev_group = QVBoxLayout()
        self.preview_name = QLineEdit()
        self.preview_name.setPlaceholderText('Preview name (type here or load from table)')
        self.preview_name.textChanged.connect(self.update_preview)
        prev_group.addWidget(QLabel('Preview name:'))
        prev_group.addWidget(self.preview_name)

        # Name position + size (CENTER-ANCHORED)
        pos_row = QHBoxLayout()
        self.x_spin = QSpinBox(); self.x_spin.setRange(0, 10000); self.x_spin.setValue(100)
        self.x_spin.valueChanged.connect(self.update_preview)
        self.y_spin = QSpinBox(); self.y_spin.setRange(0, 10000); self.y_spin.setValue(100)
        self.y_spin.valueChanged.connect(self.update_preview)
        pos_row.addWidget(QLabel('Name Center X:')); pos_row.addWidget(self.x_spin)
        pos_row.addWidget(QLabel('Center Y:')); pos_row.addWidget(self.y_spin)
        prev_group.addLayout(pos_row)

        fsize_row = QHBoxLayout()
        self.fontsize_spin = QSpinBox(); self.fontsize_spin.setRange(8, 600); self.fontsize_spin.setValue(48)
        self.fontsize_spin.valueChanged.connect(self.update_preview)
        fsize_row.addWidget(QLabel('Name Size:')); fsize_row.addWidget(self.fontsize_spin)

        # Font file + color
        self.font_path = QLineEdit('assets/fonts/OpenSans-Regular.ttf')
        self.font_path.textChanged.connect(self.update_preview)
        self.btn_font = QPushButton('Choose TTF/OTF')
        self.btn_font.clicked.connect(self.choose_font)
        self.btn_color = QPushButton('Choose Text Color')
        self.btn_color.clicked.connect(self.choose_color)
        self.color_preview = QLabel('  ')
        self.color_preview.setFixedSize(28, 20)
        self.color_preview.setStyleSheet(f'background-color: rgb({self.font_color_qt.red()},{self.font_color_qt.green()},{self.font_color_qt.blue()}); border:1px solid #888;')
        fsize_row.addWidget(self.font_path); fsize_row.addWidget(self.btn_font)
        fsize_row.addWidget(self.btn_color); fsize_row.addWidget(self.color_preview)
        prev_group.addLayout(fsize_row)

        # Serial controls (main) + independent position/size (left-anchored)
        serial_row = QHBoxLayout()
        self.chk_serial = QCheckBox('Include serial')
        self.chk_serial.stateChanged.connect(self.update_preview)
        self.serial_prefix = QLineEdit(); self.serial_prefix.setPlaceholderText('Prefix e.g. B-')
        self.serial_prefix.textChanged.connect(self.update_preview)
        self.serial_start = QSpinBox(); self.serial_start.setRange(1, 9999999); self.serial_start.setValue(1)
        self.serial_start.valueChanged.connect(self.update_preview)
        serial_row.addWidget(self.chk_serial)
        serial_row.addWidget(QLabel('Prefix:')); serial_row.addWidget(self.serial_prefix)
        serial_row.addWidget(QLabel('Start:')); serial_row.addWidget(self.serial_start)
        prev_group.addLayout(serial_row)

        serial_pos_row = QHBoxLayout()
        self.serial_x_spin = QSpinBox(); self.serial_x_spin.setRange(0, 10000); self.serial_x_spin.setValue(100)
        self.serial_x_spin.valueChanged.connect(self.update_preview)
        self.serial_y_spin = QSpinBox(); self.serial_y_spin.setRange(0, 10000); self.serial_y_spin.setValue(160)
        self.serial_y_spin.valueChanged.connect(self.update_preview)
        self.serial_fontsize_spin = QSpinBox(); self.serial_fontsize_spin.setRange(8, 600); self.serial_fontsize_spin.setValue(36)
        self.serial_fontsize_spin.valueChanged.connect(self.update_preview)
        serial_pos_row.addWidget(QLabel('Serial X:')); serial_pos_row.addWidget(self.serial_x_spin)
        serial_pos_row.addWidget(QLabel('Y:')); serial_pos_row.addWidget(self.serial_y_spin)
        serial_pos_row.addWidget(QLabel('Size:')); serial_pos_row.addWidget(self.serial_fontsize_spin)
        prev_group.addLayout(serial_pos_row)

        left.addLayout(prev_group)

        # Dynamic fields section (scrollable)
        self.fields_label = QLabel('Fields to render (add one or more):')
        left.addWidget(self.fields_label)

        self.fields_container = QWidget()
        self.fields_v = QVBoxLayout(self.fields_container)
        self.fields_v.setContentsMargins(0, 0, 0, 0)

        self.fields_scroll = QScrollArea()
        self.fields_scroll.setWidgetResizable(True)
        self.fields_scroll.setWidget(self.fields_container)
        left.addWidget(self.fields_scroll)

        fields_btns = QHBoxLayout()
        self.btn_add_field = QPushButton('Add Field')
        self.btn_add_field.clicked.connect(self.add_field_row)
        self.btn_clear_fields = QPushButton('Clear Fields')
        self.btn_clear_fields.clicked.connect(self.clear_field_rows)
        fields_btns.addWidget(self.btn_add_field); fields_btns.addWidget(self.btn_clear_fields)
        left.addLayout(fields_btns)

        self._field_rows = []  # list[FieldRow]

        # Buttons: generate and preview save
        btns_row = QHBoxLayout()
        self.btn_generate = QPushButton('Generate')
        self.btn_generate.clicked.connect(self.generate)
        btns_row.addWidget(self.btn_generate)

        self.btn_save_preview = QPushButton('Save current preview as PNG')
        self.btn_save_preview.clicked.connect(self.save_preview_png)
        btns_row.addWidget(self.btn_save_preview)

        left.addLayout(btns_row)

        # Right side: preview QLabel
        right = QVBoxLayout()
        self.preview_label = QLabel('Preview (load a template)')
        self.preview_label.setAlignment(Qt.AlignCenter)
        self.preview_label.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        right.addWidget(self.preview_label)

        main_layout.addLayout(left, 3)
        main_layout.addLayout(right, 4)
        self.setLayout(main_layout)

        # internal
        self._current_preview_image = None

    # ---------- UI helpers ----------
    def choose_font(self):
        p, _ = QFileDialog.getOpenFileName(self, 'Choose font', str(Path.home()), 'Font files (*.ttf *.otf *.ttc)')
        if p:
            self.font_path.setText(p)

    def choose_color(self):
        col = QColorDialog.getColor(self.font_color_qt, self, "Choose text color")
        if col.isValid():
            self.font_color_qt = col
            self.font_color_rgba = (col.red(), col.green(), col.blue(), 255)
            self.color_preview.setStyleSheet(f'background-color: rgb({col.red()},{col.green()},{col.blue()}); border:1px solid #888;')
            self.update_preview()

    def select_template(self):
        p, _ = QFileDialog.getOpenFileName(self, 'Select template', str(Path.home()), 'Images/PDF (*.png *.jpg *.jpeg *.pdf)')
        if not p:
            return
        self.template_path = p
        self.template_label.setText(f'Template: {os.path.basename(p)}')
        try:
            self.load_template_images()
            self.update_preview()
        except Exception as e:
            QMessageBox.critical(self, 'Error', f'Failed to load template: {e}')
            self.template_img_full = None
            self.template_img_preview = None

    def load_template_images(self):
        """Load template into full-res (if image) and preview image. PDFs: preview now, full-res on export."""
        if not self.template_path:
            raise RuntimeError('No template path')
        p = self.template_path.lower()
        self.template_is_pdf = p.endswith('.pdf')

        if self.template_is_pdf:
            # Preview render at 200 DPI for speed
            pages = convert_from_path(self.template_path, dpi=200, first_page=1, last_page=1)
            prev = pages[0].convert('RGBA')
            self.template_img_preview = downscale_image(prev, MAX_DIM)
            self.template_img_full = None  # rendered later at export DPI
        else:
            full = Image.open(self.template_path).convert('RGBA')
            self.template_img_full = full
            self.template_img_preview = downscale_image(full.copy(), MAX_DIM)

    def select_data(self):
        p, _ = QFileDialog.getOpenFileName(self, 'Open data file', str(Path.home()), 'Data files (*.xlsx *.csv)')
        if not p:
            return
        self.data_path = p
        self.data_label.setText(f'Excel/CSV: {os.path.basename(p)}')
        try:
            if p.lower().endswith(('.xlsx', '.xls')):
                self.data = pd.read_excel(p, dtype=str).fillna('')
            else:
                self.data = pd.read_csv(p, dtype=str).fillna('')
        except Exception as e:
            QMessageBox.critical(self, 'Error', f'Failed to read data file: {e}')
            self.data = None
            return
        # populate table and combos
        self.table.clear()
        cols = self.data.columns.tolist()
        self.table.setColumnCount(len(cols))
        self.table.setHorizontalHeaderLabels(cols)
        self.table.setRowCount(len(self.data))
        for r_idx, row in enumerate(self.data.itertuples(index=False)):
            for c_idx, val in enumerate(row):
                self.table.setItem(r_idx, c_idx, QTableWidgetItem(str(val)))
        self.name_combo.clear(); self.group_combo.clear()
        for c in cols:
            self.name_combo.addItem(c)
        # group is optional: first item is (None)
        self.group_combo.addItem('(None)')
        for c in cols:
            self.group_combo.addItem(c)

        # Seed one field row defaulting to name column
        self.clear_field_rows()
        if cols:
            row = FieldRow(cols, self.update_preview)
            try:
                idx = cols.index(self.name_combo.currentText())
                row.col_combo.setCurrentIndex(idx)
            except ValueError:
                pass
            self._field_rows.append(row)
            self.fields_v.addWidget(row)

    def load_selected_row_into_preview(self):
        r = self.table.currentRow()
        if r < 0:
            QMessageBox.information(self, 'No row', 'Select a row in the table first.')
            return
        vals = {}
        for c in range(self.table.columnCount()):
            header = self.table.horizontalHeaderItem(c).text()
            it = self.table.item(r, c)
            vals[header] = it.text() if it else ''
        name_col = self.name_combo.currentText()
        name = vals.get(name_col, '')
        self.preview_name.setText(name)

    def choose_output(self):
        d = QFileDialog.getExistingDirectory(self, 'Choose output folder', str(Path.cwd()))
        if d:
            # Check write access
            try:
                Path(d).mkdir(parents=True, exist_ok=True)
                test = Path(d) / ".write_test"
                with open(test, "w") as f:
                    f.write("ok")
                test.unlink(missing_ok=True)
            except Exception as e:
                QMessageBox.critical(self, 'Folder error', f'Cannot write to:\n{d}\n\n{e}')
                return
            self.output_folder = d
            self.output_label.setText(f'Output Folder: {d}')

    # ---------- Font helpers ----------
    def _fallback_arabic_font(self, size: int):
        candidates = [
            # macOS
            "/System/Library/Fonts/Supplemental/NotoNaskhArabic-Regular.ttf",
            "/System/Library/Fonts/Supplemental/NotoSansArabic-Regular.ttf",
            "/System/Library/Fonts/AlNile.ttc",
            "/System/Library/Fonts/GeezaPro.ttc",
            # Linux
            "/usr/share/fonts/truetype/noto/NotoNaskhArabic-Regular.ttf",
            "/usr/share/fonts/truetype/noto/NotoSansArabic-Regular.ttf",
            # Windows (if present)
            "C:/Windows/Fonts/NotoNaskhArabic-Regular.ttf",
            "C:/Windows/Fonts/NotoSansArabic-Regular.ttf",
            "C:/Windows/Fonts/arial.ttf",
        ]
        for p in candidates:
            if Path(p).exists():
                try:
                    if p.lower().endswith(".ttc"):
                        return ImageFont.truetype(p, size, index=0)
                    return ImageFont.truetype(p, size, layout_engine=ImageFont.LAYOUT_RAQM)
                except Exception:
                    try:
                        if p.lower().endswith(".ttc"):
                            return ImageFont.truetype(p, size, index=0)
                        return ImageFont.truetype(p, size)
                    except Exception:
                        pass
        return ImageFont.load_default()

    def _get_font(self, size: int):
        p = self.font_path.text().strip()
        try:
            if p and Path(p).exists():
                try:
                    if p.lower().endswith(".ttc"):
                        return ImageFont.truetype(p, size, index=0)
                    return ImageFont.truetype(p, size, layout_engine=ImageFont.LAYOUT_RAQM)
                except Exception:
                    try:
                        if p.lower().endswith(".ttc"):
                            return ImageFont.truetype(p, size, index=0)
                        return ImageFont.truetype(p, size)
                    except Exception:
                        return self._fallback_arabic_font(size)
            else:
                return self._fallback_arabic_font(size)
        except Exception:
            return self._fallback_arabic_font(size)

    # ---------- Drawing ----------
    def _draw_text_on_image(self, img: Image.Image, text: str, x: int, y: int, font: ImageFont.ImageFont, align: str = 'left'):
        """
        Draw text with optional alignment:
        - align='left'   -> x is left edge
        - align='center' -> x is horizontal center (we center the text width on x)
        - align='right'  -> x is right edge
        Y stays as the top baseline for simplicity (consistent with prior behavior).
        Arabic is reshaped+reordered, but alignment math stays the same for both languages.
        """
        draw = ImageDraw.Draw(img)
        t = reshape_for_display(text or '')
        # Measure using textbbox (more accurate)
        try:
            bbox = draw.textbbox((0, 0), t, font=font)
            w = bbox[2] - bbox[0]
            h = bbox[3] - bbox[1]
        except Exception:
            w, h = draw.textsize(t, font=font)

        if align == 'center':
            draw_x = int(x - w / 2)
        elif align == 'right':
            draw_x = int(x - w)
        else:
            draw_x = int(x)

        draw.text((draw_x, int(y)), t, font=font, fill=self.font_color_rgba)

    # ---------- Preview ----------
    def update_preview(self):
        if self.template_img_preview is None:
            self.preview_label.setText('Preview (load a template)')
            return
        try:
            base = self.template_img_preview.copy()

            # Quick "name" preview (CENTER-ANCHORED)
            name_font = self._get_font(self.fontsize_spin.value())
            self._draw_text_on_image(
                base, self.preview_name.text(),
                self.x_spin.value(), self.y_spin.value(),
                name_font, align='center'
            )

            # Dynamic fields preview (LEFT-ANCHORED)
            if self.data is not None and self._field_rows:
                r = self.table.currentRow()
                if r < 0 and self.table.rowCount() > 0:
                    r = 0
                row_vals = {}
                if r >= 0:
                    for c in range(self.table.columnCount()):
                        header = self.table.horizontalHeaderItem(c).text()
                        it = self.table.item(r, c)
                        row_vals[header] = it.text() if it else ''
                for fr in self._field_rows:
                    spec = fr.spec()
                    txt = row_vals.get(spec['column'], '') if row_vals else ''
                    fnt = self._get_font(spec['size'])
                    self._draw_text_on_image(base, txt, spec['x'], spec['y'], fnt, align='center')

            # Serial preview (LEFT-ANCHORED)
            if self.chk_serial.isChecked():
                serial_text = f"{self.serial_prefix.text() or ''}{self.serial_start.value()}"
                s_font = self._get_font(self.serial_fontsize_spin.value())
                self._draw_text_on_image(base, serial_text, self.serial_x_spin.value(), self.serial_y_spin.value(), s_font, align='left')

            pm = pil_image_to_qpixmap(base)
            self.preview_label.setPixmap(pm.scaled(self.preview_label.size(), Qt.KeepAspectRatio, Qt.SmoothTransformation))

            if self._current_preview_image is not None:
                try:
                    self._current_preview_image.close()
                except Exception:
                    pass
            self._current_preview_image = base
        except Exception as e:
            print('Preview error:', e)
            self.preview_label.setText('Preview error')
        gc.collect()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if self._current_preview_image is not None:
            pm = pil_image_to_qpixmap(self._current_preview_image)
            self.preview_label.setPixmap(pm.scaled(self.preview_label.size(), Qt.KeepAspectRatio, Qt.SmoothTransformation))

    def save_preview_png(self):
        if self._current_preview_image is None:
            QMessageBox.information(self, 'No preview', 'Nothing to save. Load template and enter preview name.')
            return
        p, _ = QFileDialog.getSaveFileName(self, 'Save preview', str(Path.cwd() / 'preview.png'), 'PNG files (*.png)')
        if p:
            try:
                self._current_preview_image.save(p)
                QMessageBox.information(self, 'Saved', f'Saved preview to: {p}')
            except Exception as e:
                QMessageBox.critical(self, 'Error', f'Failed to save: {e}')

    # ---------- Fields panel helpers ----------
    def add_field_row(self):
        cols = self.data.columns.tolist() if self.data is not None else []
        if not cols:
            QMessageBox.information(self, 'No data', 'Load an Excel/CSV first to pick columns.')
            return
        row = FieldRow(cols, self.update_preview)
        self._field_rows.append(row)
        self.fields_v.addWidget(row)
        self.update_preview()

    def clear_field_rows(self):
        for r in self._field_rows:
            r.setParent(None)
        self._field_rows.clear()
        self.update_preview()

    # ---------- Export helpers ----------
    def _get_full_res_base_for_export(self, dpi: int) -> Image.Image:
        """Return a full-res RGBA image to draw on."""
        if self.template_is_pdf:
            pages = convert_from_path(self.template_path, dpi=dpi, first_page=1, last_page=1)
            return pages[0].convert('RGBA')
        else:
            return self.template_img_full.copy()

    def _compose_4up_pdf(self, image_paths, out_pdf_path: Path, dpi: int):
        """Make a 4-per-page A4 PDF from PNGs."""
        if not image_paths:
            return
        page_w, page_h = a4_size_pixels(dpi)
        cell_w, cell_h = page_w // 2, page_h // 2

        pages = []
        try:
            # Build pages as RGB PIL images
            for i in range(0, len(image_paths), 4):
                page = Image.new('RGB', (page_w, page_h), (255, 255, 255))
                slots = image_paths[i:i+4]
                positions = [
                    (0, 0), (cell_w, 0),
                    (0, cell_h), (cell_w, cell_h)
                ]
                for img_path, pos in zip(slots, positions):
                    with Image.open(img_path) as im:
                        im = im.convert('RGB')
                        # Fit into cell preserving aspect
                        im_w, im_h = im.size
                        scale = min(cell_w / im_w, cell_h / im_h)
                        new_size = (max(1, int(im_w * scale)), max(1, int(im_h * scale)))
                        im_resized = im.resize(new_size, RESAMPLE_LANCZOS)
                        # Center in cell
                        ox = pos[0] + (cell_w - new_size[0]) // 2
                        oy = pos[1] + (cell_h - new_size[1]) // 2
                        page.paste(im_resized, (ox, oy))
                pages.append(page)

            # Save to PDF (single resolution value)
            if pages:
                pages[0].save(str(out_pdf_path), save_all=True, append_images=pages[1:], resolution=dpi)
        finally:
            for p in pages:
                try:
                    p.close()
                except Exception:
                    pass

    # ---------- Generate ----------
    def generate(self):
        if self.template_img_preview is None:
            QMessageBox.warning(self, 'Missing', 'Please select and load a template first.')
            return
        if self.data is None:
            QMessageBox.warning(self, 'Missing', 'Please select a data file first.')
            return

        name_col = self.name_combo.currentText()
        group_choice = self.group_combo.currentText() if self.group_combo.count() else '(None)'
        group_enabled = (group_choice and group_choice != '(None)')
        out_choice = self.format_combo.currentText()
        dpi = max(150, min(600, self.dpi_spin.value()))  # high by default

        # Build field specs once
        field_specs = [fr.spec() for fr in self._field_rows]

        # Prepare groups (optional)
        groups = {}
        if group_enabled:
            for _, row in self.data.iterrows():
                grp = row.get(group_choice, '')
                grp = grp if grp else 'default'
                groups.setdefault(str(grp), []).append(row)
        else:
            groups['all'] = [row for _, row in self.data.iterrows()]

        all_image_paths = []
        serial = self.serial_start.value() if self.chk_serial.isChecked() else None

        os.makedirs(self.output_folder, exist_ok=True)

        for gname, rows in groups.items():
            safe_g = ''.join(c for c in gname if c.isalnum() or c in ' -_').strip() or 'group'
            group_folder = Path(self.output_folder) / safe_g
            group_folder.mkdir(parents=True, exist_ok=True)

            # snapshot CSV
            csv_path = group_folder / 'participants_snapshot.csv'
            with open(csv_path, 'w', newline='', encoding='utf-8') as cf:
                w = csv.writer(cf)
                w.writerow(self.data.columns.tolist())
                for r in rows:
                    w.writerow([r.get(c, '') for c in self.data.columns.tolist()])

            saved_paths = []
            for idx, r in enumerate(rows):
                base = self._get_full_res_base_for_export(dpi)

                # Scale preview coords/sizes to full export image
                pw, ph = self.template_img_preview.size
                fw, fh = base.size
                scale = max(fw / float(pw), fh / float(ph))

                # Primary name (CENTER-ANCHORED)
                name = str(r.get(name_col, ''))
                name_font = self._get_font(int(self.fontsize_spin.value() * scale))
                self._draw_text_on_image(
                    base, name,
                    int(self.x_spin.value() * scale), int(self.y_spin.value() * scale),
                    name_font, align='center'
                )

                # Dynamic fields (LEFT-ANCHORED)
                for spec in field_specs:
                    col = spec['column']
                    txt = str(r.get(col, ''))
                    fnt = self._get_font(int(spec['size'] * scale))
                    self._draw_text_on_image(base, txt, int(spec['x'] * scale), int(spec['y'] * scale), fnt, align='center')

                # Serial (LEFT-ANCHORED)
                serial_text = None
                if serial is not None:
                    serial_text = f"{self.serial_prefix.text() or ''}{serial}"
                    serial += 1
                if serial_text:
                    s_font = self._get_font(int(self.serial_fontsize_spin.value() * scale))
                    self._draw_text_on_image(base, serial_text, int(self.serial_x_spin.value() * scale), int(self.serial_y_spin.value() * scale), s_font, align='left')

                # Save PNG
                safe_name = ''.join(c for c in (name or f'user_{idx}') if c.isalnum() or c in ' -_').strip()[:200] or f'user_{idx}'
                png_path = group_folder / f"{safe_name}.png"
                try:
                    base.save(png_path)
                finally:
                    try:
                        base.close()
                    except Exception:
                        pass
                saved_paths.append(png_path)
                gc.collect()

            # Output options for this group
            if out_choice == 'PNG per participant':
                pass  # already saved PNGs
            elif out_choice == 'PDF per participant':
                for pth in saved_paths:
                    with Image.open(pth) as im:
                        rgb = im.convert('RGB')
                        pdf_path = pth.with_suffix('.pdf')
                        rgb.save(pdf_path, 'PDF', resolution=dpi)  # single value
                        rgb.close()
            elif out_choice == 'PDF per group':
                if saved_paths:
                    pdf_path = Path(self.output_folder) / f"{safe_g}.pdf"
                    imgs = []
                    try:
                        for pth in saved_paths:
                            im = Image.open(pth).convert('RGB')
                            imgs.append(im)
                        if imgs:
                            imgs[0].save(pdf_path, save_all=True, append_images=imgs[1:], resolution=dpi)
                    finally:
                        for im in imgs:
                            try:
                                im.close()
                            except Exception:
                                pass
            elif out_choice == 'All-in-one PDF':
                all_image_paths.extend(saved_paths)
            elif out_choice == 'ZIP groups + PNGs':
                zip_path = Path(self.output_folder) / f"{safe_g}.zip"
                with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
                    for fpath in group_folder.rglob('*'):
                        zf.write(fpath, arcname=fpath.relative_to(self.output_folder))
            elif out_choice == '4-per-page PDF (by group)':
                if saved_paths:
                    out_pdf = Path(self.output_folder) / f"{safe_g}_4up.pdf"
                    self._compose_4up_pdf(saved_paths, out_pdf, dpi)

        # finalize all-in-one pdf
        if out_choice == 'All-in-one PDF' and all_image_paths:
            allpdf = Path(self.output_folder) / 'all_in_one.pdf'
            imgs = []
            try:
                for p in all_image_paths:
                    im = Image.open(p).convert('RGB')
                    imgs.append(im)
                if imgs:
                    imgs[0].save(allpdf, save_all=True, append_images=imgs[1:], resolution=dpi)
            finally:
                for im in imgs:
                    try:
                        im.close()
                    except Exception:
                        pass

        # 4-up all-participants
        if out_choice == '4-per-page PDF (all participants)':
            out_pdf = Path(self.output_folder) / "all_participants_4up.pdf"
            # Collect every PNG we generated (all groups)
            pngs = []
            for gname in groups.keys():
                gfolder = Path(self.output_folder) / (''.join(c for c in gname if c.isalnum() or c in ' -_').strip() or 'group')
                pngs.extend(sorted(str(p) for p in gfolder.glob("*.png")))
            self._compose_4up_pdf(pngs, out_pdf, dpi)

        QMessageBox.information(self, 'Done', f'Generated files in: {self.output_folder}')
        gc.collect()


if __name__ == '__main__':
    app = QApplication(sys.argv)
    w = BadgeGenerator()
    w.show()
    sys.exit(app.exec())
