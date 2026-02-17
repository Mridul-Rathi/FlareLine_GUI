import sys
import os
import pandas as pd
import numpy as np
import plotly.graph_objects as go
from pathlib import Path
from PySide6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QPushButton,
    QLabel, QFileDialog, QTextEdit, QComboBox, QLineEdit,
    QHBoxLayout, QTableWidget, QTableWidgetItem, QHeaderView,
    QGroupBox, QGridLayout, QMessageBox, QCheckBox, QSpinBox,
    QDoubleSpinBox, QScrollArea, QSizePolicy
)
from PySide6.QtCore import Qt
from PySide6.QtGui import QColor


class PipeViewer3D(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("PipeViewer 3D Inspector - Advanced")
        self.setGeometry(50, 50, 1800, 1000)
        self.showMaximized()

        self.df           = None
        self.raw_df       = None
        self.excel_path   = None
        self.sheet_names  = []
        self.last_fig     = None

        self._oclock_checkboxes: dict = {}

        self.init_ui()

    def init_ui(self):
        main_layout = QHBoxLayout()
        main_layout.setContentsMargins(10, 10, 10, 10)
        main_layout.setSpacing(15)
        main_layout.addWidget(self.create_control_panel(), 1)
        main_layout.addWidget(self.create_data_panel(), 3)
        self.setLayout(main_layout)

    def create_control_panel(self):
        panel = QWidget()
        layout = QVBoxLayout()
        layout.setSpacing(6)

        file_group = QGroupBox("File Loading")
        file_layout = QVBoxLayout()

        self.file_label = QLabel("No file selected")
        self.file_label.setStyleSheet("color: #666; font-size: 10px;")
        file_layout.addWidget(self.file_label)

        self.load_btn = QPushButton("📁 Load Excel File")
        self.load_btn.clicked.connect(self.load_excel_file)
        file_layout.addWidget(self.load_btn)

        sheet_row = QHBoxLayout()
        sheet_row.addWidget(QLabel("Sheet:"))
        self.sheet_combo = QComboBox()
        self.sheet_combo.currentTextChanged.connect(self.load_sheet_data)
        sheet_row.addWidget(self.sheet_combo)
        file_layout.addLayout(sheet_row)

        hdr_row = QHBoxLayout()
        hdr_row.addWidget(QLabel("Header Row:"))
        self.header_spin = QSpinBox()
        self.header_spin.setRange(0, 50)
        self.header_spin.setValue(6)
        self.header_spin.valueChanged.connect(self.load_sheet_data)
        hdr_row.addWidget(self.header_spin)
        file_layout.addLayout(hdr_row)

        file_group.setLayout(file_layout)
        layout.addWidget(file_group)

        geo_group = QGroupBox("Pipe Geometry")
        geo_layout = QGridLayout()

        geo_layout.addWidget(QLabel("Diameter (inches):"), 0, 0)
        self.dia_spin = QDoubleSpinBox()
        self.dia_spin.setRange(1, 12)
        self.dia_spin.setValue(6)
        self.dia_spin.setSingleStep(0.5)
        geo_layout.addWidget(self.dia_spin, 0, 1)

        geo_layout.addWidget(QLabel("Length (meters):"), 1, 0)
        self.len_spin = QSpinBox()
        self.len_spin.setRange(10, 100)
        self.len_spin.setValue(70)
        geo_layout.addWidget(self.len_spin, 1, 1)

        geo_group.setLayout(geo_layout)
        layout.addWidget(geo_group)

        cl_group = QGroupBox("Centerline Shape")
        cl_layout = QGridLayout()
        for i, lbl in enumerate(['L1 (m):', 'L2 (m):', 'L3 (m):', 'L4 (m):']):
            cl_layout.addWidget(QLabel(lbl), i, 0)
            sp = QSpinBox()
            sp.setRange(0, 50)
            sp.setValue([20, 15, 20, 15][i])
            cl_layout.addWidget(sp, i, 1)
            setattr(self, f'l{i+1}_spin', sp)
        cl_group.setLayout(cl_layout)
        layout.addWidget(cl_group)

        viz_group = QGroupBox("Visualization")
        viz_layout = QGridLayout()

        viz_layout.addWidget(QLabel("Smoothness:"), 0, 0)
        self.smooth_slider = QSpinBox()
        self.smooth_slider.setRange(1, 15)
        self.smooth_slider.setValue(6)
        viz_layout.addWidget(self.smooth_slider, 0, 1)

        viz_layout.addWidget(QLabel("Detail:"), 1, 0)
        self.detail_slider = QSpinBox()
        self.detail_slider.setRange(3, 20)
        self.detail_slider.setValue(10)
        viz_layout.addWidget(self.detail_slider, 1, 1)

        viz_layout.addWidget(QLabel("Color Scale:"), 2, 0)
        self.color_combo = QComboBox()
        self.color_combo.addItems(["thermal", "viridis", "plasma", "inferno", "magma"])
        viz_layout.addWidget(self.color_combo, 2, 1)

        viz_group.setLayout(viz_layout)
        layout.addWidget(viz_group)

        self.oclock_group = QGroupBox("🕐 Display O'Clock Filter")
        self.oclock_group.setCheckable(True)
        self.oclock_group.setChecked(False)
        self.oclock_group.toggled.connect(self._on_oclock_master_toggled)

        oclock_outer = QVBoxLayout()

        sel_row = QHBoxLayout()
        sel_all_btn = QPushButton("✔ All")
        sel_all_btn.setFixedHeight(22)
        sel_all_btn.clicked.connect(lambda: self._set_all_oclocks(True))
        clr_all_btn = QPushButton("✘ None")
        clr_all_btn.setFixedHeight(22)
        clr_all_btn.clicked.connect(lambda: self._set_all_oclocks(False))
        sel_row.addWidget(sel_all_btn)
        sel_row.addWidget(clr_all_btn)
        oclock_outer.addLayout(sel_row)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setMaximumHeight(160)
        scroll.setMinimumHeight(80)

        self.oclock_scroll_widget = QWidget()
        self.oclock_scroll_layout = QVBoxLayout(self.oclock_scroll_widget)
        self.oclock_scroll_layout.setSpacing(2)
        self.oclock_scroll_layout.setContentsMargins(4, 4, 4, 4)

        placeholder = QLabel("(check angle columns in the table first)")
        placeholder.setStyleSheet("color: #999; font-style: italic; font-size: 10px;")
        placeholder.setObjectName("placeholder_lbl")
        self.oclock_scroll_layout.addWidget(placeholder)

        scroll.setWidget(self.oclock_scroll_widget)
        oclock_outer.addWidget(scroll)

        self.oclock_group.setLayout(oclock_outer)
        layout.addWidget(self.oclock_group)

        layout.addSpacing(8)

        self.render_btn = QPushButton("🔄 Render 3D Model")
        self.render_btn.clicked.connect(self.render_3d_model)
        self.render_btn.setEnabled(False)
        layout.addWidget(self.render_btn)

        self.browser_btn = QPushButton("🌐 View in Browser")
        self.browser_btn.clicked.connect(self.view_in_browser)
        self.browser_btn.setEnabled(False)
        layout.addWidget(self.browser_btn)

        self.save_html_btn = QPushButton("💾 Save as HTML")
        self.save_html_btn.clicked.connect(self.save_html)
        self.save_html_btn.setEnabled(False)
        layout.addWidget(self.save_html_btn)

        self.status_output = QTextEdit()
        self.status_output.setMaximumHeight(140)
        self.status_output.setReadOnly(True)
        layout.addWidget(QLabel("Status:"))
        layout.addWidget(self.status_output)

        layout.addStretch()
        panel.setLayout(layout)
        panel.setMaximumWidth(430)
        panel.setMinimumWidth(360)
        return panel

    def create_data_panel(self):
        panel = QWidget()
        layout = QVBoxLayout()
        layout.addWidget(QLabel("Excel Data (Check columns as angle data):"))

        self.data_table = QTableWidget()
        self.data_table.setAlternatingRowColors(True)
        layout.addWidget(self.data_table)

        edit_row = QHBoxLayout()
        for label, slot in [("➕ Add Row", self.add_row),
                             ("🗑 Remove Row", self.remove_row),
                             ("🧹 Remove Column", self.remove_column)]:
            btn = QPushButton(label)
            btn.clicked.connect(slot)
            edit_row.addWidget(btn)
        layout.addLayout(edit_row)

        panel.setLayout(layout)
        return panel

    def _on_oclock_master_toggled(self, checked: bool):
        self.oclock_scroll_widget.setEnabled(checked)

    def _set_all_oclocks(self, state: bool):
        for cb in self._oclock_checkboxes.values():
            cb.setChecked(state)

    def rebuild_oclock_panel(self, angle_columns: list):
        while self.oclock_scroll_layout.count():
            item = self.oclock_scroll_layout.takeAt(0)
            if item.widget():
                item.widget().deleteLater()

        self._oclock_checkboxes.clear()

        if not angle_columns:
            lbl = QLabel("(check angle columns in the table first)")
            lbl.setStyleSheet("color: #999; font-style: italic; font-size: 10px;")
            lbl.setObjectName("placeholder_lbl")
            self.oclock_scroll_layout.addWidget(lbl)
            return

        for col in angle_columns:
            cb = QCheckBox(str(col))
            cb.setChecked(True)
            self._oclock_checkboxes[col] = cb
            self.oclock_scroll_layout.addWidget(cb)

    def get_display_oclocks(self, angle_columns: list) -> list:
        if not self.oclock_group.isChecked():
            return list(angle_columns)

        selected = [col for col in angle_columns
                    if col in self._oclock_checkboxes
                    and self._oclock_checkboxes[col].isChecked()]

        return selected if selected else list(angle_columns)

    def load_excel_file(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Open Excel File", "", "Excel Files (*.xlsx *.xls)"
        )
        if path:
            try:
                self.excel_path = path
                self.file_label.setText(f"File: {Path(path).name}")
                ef = pd.ExcelFile(path)
                self.sheet_names = ef.sheet_names
                self.sheet_combo.blockSignals(True)
                self.sheet_combo.clear()
                self.sheet_combo.addItems(self.sheet_names)
                self.sheet_combo.blockSignals(False)
                self.status_output.append(f"✓ {len(self.sheet_names)} sheets loaded")
                self.load_sheet_data()
            except Exception as e:
                QMessageBox.critical(self, "Error", f"Failed to load file:\n{e}")

    def load_sheet_data(self):
        if not self.excel_path or not self.sheet_combo.currentText():
            return
        try:
            sheet = self.sheet_combo.currentText()

            scan = pd.read_excel(self.excel_path, sheet_name=sheet,
                                 header=None, nrows=30, keep_default_na=False)
            detected_hdr = self.header_spin.value()
            for ri in range(len(scan)):
                vals_lower = " ".join(str(v).lower() for v in scan.iloc[ri])
                if any(kw in vals_lower for kw in ["o clock", "o'clock", "clock", "plate no"]):
                    detected_hdr = ri
                    break
            self.header_spin.blockSignals(True)
            self.header_spin.setValue(detected_hdr)
            self.header_spin.blockSignals(False)

            self.raw_df = pd.read_excel(
                self.excel_path, sheet_name=sheet,
                header=detected_hdr, keep_default_na=False
            )
            self.raw_df.columns = [
                str(c) if not str(c).startswith('Unnamed:') else f'Col_{i}'
                for i, c in enumerate(self.raw_df.columns)
            ]
            self.df = self.raw_df.copy()
            self.df = self.df.replace(['', 'NULL', 'null', 'None'], np.nan)

            self.update_data_table()
            self.render_btn.setEnabled(True)

            btw_ok = any('btw' in str(c).lower() for c in self.df.columns)
            na_rows = int((self.df.apply(
                lambda row: row.astype(str).str.upper().eq('NA').any(), axis=1
            )).sum())
            self.status_output.append(
                "✓ BTW column detected" if btw_ok else "⚠️ No BTW column found"
            )
            self.status_output.append(
                f"✓ Header detected at row {detected_hdr}"
            )
            self.status_output.append(
                f"✓ '{sheet}': {len(self.df)} rows ({na_rows} NA rows + "
                f"{len(self.df)-na_rows} measured rows)"
            )
        except Exception as e:
            QMessageBox.critical(self, "Error", f"Failed to load sheet:\n{e}")

    def update_data_table(self):
        if self.df is None:
            return
        self.data_table.setRowCount(len(self.df) + 1)
        self.data_table.setColumnCount(len(self.df.columns))
        self.data_table.setHorizontalHeaderLabels([str(c) for c in self.df.columns])

        for col in range(len(self.df.columns)):
            cb = QCheckBox()
            cb.setObjectName(f"angle_col_{col}")
            cb.stateChanged.connect(self._on_angle_col_toggled)
            w = QWidget()
            lay = QHBoxLayout(w)
            lay.addWidget(cb)
            lay.setAlignment(Qt.AlignCenter)
            lay.setContentsMargins(0, 0, 0, 0)
            self.data_table.setCellWidget(0, col, w)

            hi = QTableWidgetItem("☑ Select")
            hi.setBackground(QColor(70, 130, 180))
            hi.setForeground(QColor(255, 255, 255))
            hi.setTextAlignment(Qt.AlignCenter)
            self.data_table.setItem(0, col, hi)

        for row in range(len(self.df)):
            for col in range(len(self.df.columns)):
                val = self.df.iloc[row, col]
                val_str = str(val).strip()

                if pd.isna(val) or val_str == "":
                    txt, bg, fg = "", QColor(245, 245, 245), QColor(180, 180, 180)
                elif val_str.upper() == "NA":
                    txt, bg, fg = "NA", QColor(255, 235, 180), QColor(160, 80, 0)
                else:
                    txt = val_str
                    try:
                        float(val)
                        bg, fg = QColor(230, 255, 230), QColor(0, 100, 0)
                    except Exception:
                        bg, fg = QColor(220, 235, 255), QColor(30, 60, 140)

                item = QTableWidgetItem(txt)
                item.setBackground(bg)
                item.setForeground(fg)
                item.setFlags(item.flags() | Qt.ItemIsEditable)
                self.data_table.setItem(row + 1, col, item)

        self.data_table.resizeColumnsToContents()

    def _on_angle_col_toggled(self):
        self.rebuild_oclock_panel(self.get_selected_angle_columns())

    def get_selected_angle_columns(self):
        out = []
        for col in range(self.data_table.columnCount()):
            w = self.data_table.cellWidget(0, col)
            if w:
                cb = w.findChild(QCheckBox)
                if cb and cb.isChecked():
                    out.append(self.df.columns[col])
        return out

    def add_row(self):
        if self.df is None:
            return
        r = self.data_table.rowCount()
        self.data_table.insertRow(r)
        for c in range(self.data_table.columnCount()):
            it = QTableWidgetItem("")
            it.setFlags(it.flags() | Qt.ItemIsEditable)
            self.data_table.setItem(r, c, it)

    def remove_row(self):
        sel = self.data_table.selectedItems()
        if not sel:
            QMessageBox.information(self, "Info", "Select a row to remove.")
            return
        for r in sorted({i.row() for i in sel}, reverse=True):
            if r > 0:
                self.data_table.removeRow(r)

    def remove_column(self):
        sel = self.data_table.selectedItems()
        if not sel:
            QMessageBox.information(self, "Info", "Select a column to remove.")
            return
        for c in sorted({i.column() for i in sel}, reverse=True):
            self.data_table.removeColumn(c)

    def update_df_from_table(self):
        if self.df is None:
            return
        for r in range(len(self.df)):
            for c in range(len(self.df.columns)):
                it = self.data_table.item(r + 1, c)
                if it is None:
                    self.df.iat[r, c] = np.nan
                else:
                    txt = it.text().strip()
                    if txt == "":
                        self.df.iat[r, c] = np.nan
                    elif txt.upper() == "NA":
                        self.df.iat[r, c] = "NA"
                    else:
                        try:
                            self.df.iat[r, c] = float(txt)
                        except ValueError:
                            self.df.iat[r, c] = txt

    def render_3d_model(self):
        self.update_df_from_table()
        try:
            all_angle_cols = self.get_selected_angle_columns()
            if not all_angle_cols:
                QMessageBox.warning(self, "Warning", "Select at least one angle column!")
                return
            if len(all_angle_cols) < 2:
                QMessageBox.warning(self, "Warning", "Select at least 2 angle columns!")
                return

            display_cols = self.get_display_oclocks(all_angle_cols)
            if len(display_cols) < 1:
                display_cols = all_angle_cols

            total_length     = self.len_spin.value()
            pipe_dia         = self.dia_spin.value()
            geom_factor      = self.smooth_slider.value()
            smoothing_factor = self.detail_slider.value()
            L1 = self.l1_spin.value()
            L2 = self.l2_spin.value()
            L3 = self.l3_spin.value()
            L4 = self.l4_spin.value()
            colorscale = self.color_combo.currentText()

            n_display = len(display_cols)
            self.status_output.append(
                f"⏳ Rendering with {n_display} O'Clock(s): {display_cols}"
            )

            btw_column = next(
                (c for c in self.df.columns if 'btw' in str(c).lower()), None
            )

            # ── Build exact data matrix from Excel (NO interpolation) ──────────
            # Each cell stores the EXACT value from the Excel sheet.
            # NA / empty = np.nan (rendered as transparent / gap in colorscale).
            n_plates = len(self.df)
            data_matrix = np.full((n_plates, n_display), np.nan)
            for i in range(n_plates):
                for j, col in enumerate(display_cols):
                    val = self.df[col].iloc[i]
                    val_s = str(val).strip()
                    if pd.isna(val) or val_s == "" or val_s.upper() == "NA":
                        pass   # leave as NaN — no measurement
                    else:
                        try:
                            data_matrix[i, j] = float(val)
                        except (ValueError, TypeError):
                            pass

            btw_remarks  = [""] * n_plates
            has_btw_mask = np.zeros(n_plates, dtype=bool)
            if btw_column is not None:
                for i in range(n_plates):
                    v   = self.df[btw_column].iloc[i]
                    v_s = str(v).strip()
                    if not (pd.isna(v) or v_s == "" or v_s.upper() == "NA"):
                        btw_remarks[i]  = v_s
                        has_btw_mask[i] = True

            # ── BTW hover labels ──────────────────────────────────────────────
            btw_hover_labels = ["NA"] * n_plates

            btw_nums = [None] * n_plates
            if btw_column is not None:
                for i in range(n_plates):
                    v = self.df[btw_column].iloc[i]
                    if pd.isna(v):
                        continue
                    s = str(v).strip()
                    if s == "" or s.upper() == "NA" or s.lower() == "nan":
                        continue
                    try:
                        btw_nums[i] = int(float(s))
                    except Exception:
                        pass

            prev_num = [None] * n_plates
            next_num = [None] * n_plates

            last = None
            for i in range(n_plates):
                if isinstance(btw_nums[i], int):
                    last = btw_nums[i]
                prev_num[i] = last

            next_seen = None
            for i in range(n_plates - 1, -1, -1):
                next_num[i] = next_seen
                if isinstance(btw_nums[i], int):
                    next_seen = btw_nums[i]

            for i in range(n_plates):
                v = btw_nums[i]
                if isinstance(v, int):
                    btw_hover_labels[i] = str(v)
                elif v is None:
                    p = prev_num[i]
                    n = next_num[i]
                    if isinstance(p, int) and isinstance(n, int):
                        btw_hover_labels[i] = f"{p}-{n}"
                    elif isinstance(p, int):
                        btw_hover_labels[i] = str(p)
                    else:
                        btw_hover_labels[i] = "NA"
                else:
                    btw_hover_labels[i] = str(v)

            # ── Replicate rows axially for smoothness ─────────────────────────
            # We replicate the DATA rows (geom_factor copies per plate) so the
            # pipe surface looks smooth along its length, while preserving the
            # exact per-plate measurement values.
            def replicate(arr, factor):
                out = np.empty((arr.shape[0] * factor, arr.shape[1]))
                for i in range(arr.shape[0]):
                    out[i*factor:(i+1)*factor] = arr[i]
                return out

            data_rep   = replicate(data_matrix, geom_factor)
            n_rows_rep = data_rep.shape[0]

            # ── SL.No / location lookups ──────────────────────────────────────
            sl_col = next(
                (c for c in self.df.columns
                 if 'sl' in str(c).lower() or 'serial' in str(c).lower()),
                None
            )
            sl_numbers = []
            for i in range(n_plates):
                if sl_col:
                    v = str(self.df[sl_col].iloc[i]).strip()
                    sl_numbers.append(v if v and v != 'nan' else str(i+1))
                else:
                    sl_numbers.append(str(i+1))

            loc_col = next(
                (c for c in self.df.columns
                 if 'plate' in str(c).lower() or 'location' in str(c).lower()),
                None
            )
            loc_numbers = []
            for i in range(n_plates):
                if loc_col:
                    v = str(self.df[loc_col].iloc[i]).strip()
                    loc_numbers.append(v if v and v != 'nan' else str(i+1))
                else:
                    loc_numbers.append(str(i+1))

            def normalize(v):
                n = np.linalg.norm(v)
                return v / n if n > 1e-9 else v

            # ── Smooth centerline ─────────────────────────────────────────────
            radius = pipe_dia / 2
            BLEND  = min(L1, L2, L3, L4, 3.0)

            corners_xy = [
                (0.0,        0.0),
                (L1,         0.0),
                (L1,        -L2),
                (L1+L3,     -L2),
                (L1+L3,     -L2-L4),
            ]
            seg_lens = [0.0]
            for k in range(1, len(corners_xy)):
                dx = corners_xy[k][0] - corners_xy[k-1][0]
                dy = corners_xy[k][1] - corners_xy[k-1][1]
                seg_lens.append(seg_lens[-1] + np.sqrt(dx*dx + dy*dy))
            total_arc = seg_lens[-1]

            s_fine = np.linspace(0, total_arc, n_rows_rep)

            def interp_centerline(s_val):
                for k in range(len(seg_lens)-1):
                    if s_val <= seg_lens[k+1] + 1e-9:
                        t = (s_val - seg_lens[k]) / max(seg_lens[k+1]-seg_lens[k], 1e-9)
                        t = np.clip(t, 0, 1)
                        x = corners_xy[k][0] + t*(corners_xy[k+1][0]-corners_xy[k][0])
                        y = corners_xy[k][1] + t*(corners_xy[k+1][1]-corners_xy[k][1])
                        return x, y
                return corners_xy[-1]

            cx_raw = np.array([interp_centerline(s)[0] for s in s_fine])
            cy_raw = np.array([interp_centerline(s)[1] for s in s_fine])

            from scipy.ndimage import gaussian_filter1d
            spacing = total_arc / n_rows_rep
            sigma   = max(1, int(BLEND / spacing))
            cx = gaussian_filter1d(cx_raw, sigma=sigma)
            cy = gaussian_filter1d(cy_raw, sigma=sigma)

            z_arr      = s_fine
            centerline = np.column_stack((cx, cy, s_fine))

            # ── Parallel-transport frame ──────────────────────────────────────
            n_theta    = n_display * smoothing_factor
            theta_fine = np.linspace(0, 2*np.pi, n_theta, endpoint=False)

            X_grid     = np.zeros((n_rows_rep, n_theta))
            Y_grid     = np.zeros((n_rows_rep, n_theta))
            Z_grid     = np.zeros((n_rows_rep, n_theta))
            color_grid = np.full((n_rows_rep, n_theta), np.nan)
            hover_grid = np.empty((n_rows_rep, n_theta), dtype=object)

            frame_N = np.zeros((n_rows_rep, 3))
            frame_B = np.zeros((n_rows_rep, 3))

            tangents = np.zeros((n_rows_rep, 3))
            for i in range(n_rows_rep):
                if i < n_rows_rep - 1:
                    t = centerline[i+1] - centerline[i]
                else:
                    t = centerline[i] - centerline[i-1]
                tangents[i] = normalize(t)

            T0 = tangents[0]
            up = np.array([0.0, 0.0, 1.0])
            N0 = np.cross(up, T0)
            if np.linalg.norm(N0) < 1e-6:
                N0 = np.cross(np.array([1.0, 0.0, 0.0]), T0)
            N0 = normalize(N0)
            B0 = normalize(np.cross(T0, N0))
            frame_N[0] = N0
            frame_B[0] = B0

            for i in range(1, n_rows_rep):
                T_prev = tangents[i-1]
                T_cur  = tangents[i]
                axis   = np.cross(T_prev, T_cur)
                sin_a  = np.linalg.norm(axis)
                cos_a  = np.dot(T_prev, T_cur)
                if sin_a < 1e-8:
                    frame_N[i] = frame_N[i-1]
                    frame_B[i] = frame_B[i-1]
                else:
                    axis = axis / sin_a
                    def rot(v, ax, s, c):
                        return c*v + s*np.cross(ax, v) + (1-c)*np.dot(ax, v)*ax
                    frame_N[i] = normalize(rot(frame_N[i-1], axis, sin_a, cos_a))
                    frame_B[i] = normalize(rot(frame_B[i-1], axis, sin_a, cos_a))

            # ── Build surface grid ────────────────────────────────────────────
            # FIX: Each theta point maps to the NEAREST o'clock column using
            # round(), NOT floor+interpolation. This ensures:
            #   1. color_grid holds the exact Excel value (no blending)
            #   2. hover shows the exact Excel value for that clock position
            #   3. clock_lbl matches the actual column the value came from
            #
            # The surface still looks smooth because n_theta = n_display *
            # smoothing_factor gives many points per column, forming a clean
            # cylindrical band of the same colour between adjacent o'clocks.
            for i in range(n_rows_rep):
                N  = frame_N[i]
                B  = frame_B[i]
                cp = centerline[i]

                plate_idx  = min(int(i / geom_factor), n_plates - 1)
                sl_no      = sl_numbers[plate_idx]
                loc_no     = loc_numbers[plate_idx]
                btw_remark = btw_remarks[plate_idx]
                is_remarked = has_btw_mask[plate_idx]

                for j, theta in enumerate(theta_fine):
                    # ── EXACT mapping: nearest o'clock column (no interpolation) ──
                    # ang_idx in [0, n_display)
                    ang_idx   = j * n_display / n_theta          # floating position
                    col_idx   = int(round(ang_idx)) % n_display  # nearest column

                    exact_val = data_rep[i, col_idx]             # EXACT Excel value

                    # For BTW-remarked plates, shift color to stand-out sentinel
                    color_cv = exact_val
                    if is_remarked and not np.isnan(exact_val):
                        color_cv = 9.8

                    color_grid[i, j] = color_cv

                    pt = cp + radius * (N * np.cos(theta) + B * np.sin(theta))
                    X_grid[i, j] = pt[0]
                    Y_grid[i, j] = pt[1]
                    Z_grid[i, j] = pt[2]

                    clock_lbl     = display_cols[col_idx]
                    thickness_str = (f"{exact_val:.2f} mm"
                                     if not np.isnan(exact_val) else "NA (no measurement)")
                    hover = (
                        f"══════════════════════<br>"
                        f"<b>BTW: {btw_hover_labels[plate_idx]}  |  Plate: {loc_no}</b><br>"
                        f"══════════════════════<br>"
                        f"<b>Distance (m):</b> {z_arr[i]:.3f}<br>"
                        f"<b>Clock Position:</b> {clock_lbl}<br>"
                        f"<b>Thickness:</b> {thickness_str}<br>"
                    )
                    hover += "══════════════════════"
                    hover_grid[i, j] = hover

            oclock_label = (
                ", ".join(str(c) for c in display_cols)
                if n_display <= 6 else f"{n_display} O'Clocks"
            )
            self.status_output.append(
                f"Surface: {n_rows_rep}×{n_theta} pts | O'Clocks: {oclock_label}"
            )

            fig = go.Figure(data=[go.Surface(
                x=X_grid, y=Y_grid, z=Z_grid,
                surfacecolor=color_grid,
                colorscale=colorscale,
                showscale=True,
                hovertext=hover_grid,
                hoverinfo='text',
                lighting=dict(ambient=0.6, diffuse=0.8, specular=0.2)
            )])

            fig.update_layout(
                title=dict(
                    text=(
                        f'<b>PipeViewer 3D Inspector</b><br>'
                        f'<sub>{pipe_dia}" × {total_length}m | '
                        f'{n_plates} Plates | O\'Clocks: {oclock_label}</sub>'
                    ),
                    font=dict(size=20, color='#1a1a2e'),
                    y=0.98, x=0.5, xanchor='center', yanchor='top'
                ),
                scene=dict(
                    aspectmode='data',
                    xaxis=dict(title='<b>X (m)</b>', gridwidth=2),
                    yaxis=dict(title='<b>Y (m)</b>', gridwidth=2),
                    zaxis=dict(title='<b>Z (m)</b>', gridwidth=2),
                    camera=dict(eye=dict(x=2.5, y=-2.5, z=1.5)),
                    bgcolor='rgba(240,245,250,0.95)'
                ),
                paper_bgcolor='white', plot_bgcolor='white',
                width=1550, height=900,
                margin=dict(l=60, r=200, t=120, b=60),
                hovermode='closest', showlegend=True
            )

            fig.update_traces(
                colorbar=dict(
                    title=dict(
                        text='<b>Thickness</b><br><b>(mm)</b>',
                        font=dict(size=16, color='#1a1a2e')
                    ),
                    thickness=30, len=0.65,
                    x=1.12, y=0.5, yanchor='middle', xanchor='left',
                    tickfont=dict(size=13), outlinewidth=2
                ),
                selector=dict(type='surface')
            )

            # ── BTW Annotations ───────────────────────────────────────────────
            if btw_column is not None and np.any(has_btw_mask):

                PIN_OFFSET   = 1.55
                LABEL_OFFSET = 2.30

                ann_px, ann_py, ann_pz = [], [], []
                ann_lx, ann_ly, ann_lz = [], [], []
                hover_texts = []
                label_texts = []

                for pidx in range(n_plates):
                    if not has_btw_mask[pidx]:
                        continue

                    rep_mid = min(pidx * geom_factor + geom_factor // 2, n_rows_rep - 1)
                    cp   = centerline[rep_mid]
                    N_pt = frame_N[rep_mid]

                    pt_pin = cp + radius * PIN_OFFSET   * N_pt
                    pt_lbl = cp + radius * LABEL_OFFSET * N_pt

                    ann_px.append(float(pt_pin[0]))
                    ann_py.append(float(pt_pin[1]))
                    ann_pz.append(float(pt_pin[2]))
                    ann_lx.append(float(pt_lbl[0]))
                    ann_ly.append(float(pt_lbl[1]))
                    ann_lz.append(float(pt_lbl[2]))

                    btw_raw  = btw_remarks[pidx]
                    btw_disp = (btw_raw[:20] + "...") if len(btw_raw) > 22 else btw_raw

                    sl_lbl  = sl_numbers[pidx]
                    loc_lbl = loc_numbers[pidx]

                    hover_texts.append(
                        f"<b>══════════════════════</b><br>"
                        f"<b>📌 BTW REMARK</b><br>"
                        f"<b>══════════════════════</b><br>"
                        f"<b>SL No     :</b>  {sl_lbl}<br>"
                        f"<b>Plate No  :</b>  {loc_lbl}<br>"
                        f"<b>Distance  :</b>  {z_arr[rep_mid]:.3f} m<br>"
                        f"<b>Remark    :</b>  {btw_raw}<br>"
                        f"<b>══════════════════════</b>"
                    )
                    label_texts.append(f"BTW - {btw_disp}")

                fig.add_trace(go.Scatter3d(
                    x=ann_px, y=ann_py, z=ann_pz, mode='markers',
                    marker=dict(size=24, color='rgba(255,80,80,0.15)',
                                symbol='circle', line=dict(width=0)),
                    hoverinfo='skip', showlegend=False, name='_glow'
                ))
                fig.add_trace(go.Scatter3d(
                    x=ann_px, y=ann_py, z=ann_pz, mode='markers',
                    marker=dict(size=15, color='rgba(255,60,60,0.50)',
                                symbol='circle', line=dict(color='white', width=2)),
                    hoverinfo='skip', showlegend=False, name='_ring'
                ))
                fig.add_trace(go.Scatter3d(
                    x=ann_px, y=ann_py, z=ann_pz, mode='markers',
                    marker=dict(size=9, color='#FF1744', symbol='circle',
                                line=dict(color='#FFFFFF', width=1.5)),
                    hovertext=hover_texts, hoverinfo='text',
                    name='BTW Remarks', showlegend=True
                ))
                fig.add_trace(go.Scatter3d(
                    x=ann_lx, y=ann_ly, z=ann_lz, mode='text',
                    text=label_texts,
                    textfont=dict(size=15, color='rgba(255,255,255,0.92)',
                                  family='Arial Black, sans-serif'),
                    hoverinfo='skip', showlegend=False, name='_shadow'
                ))
                fig.add_trace(go.Scatter3d(
                    x=ann_lx, y=ann_ly, z=ann_lz, mode='text',
                    text=label_texts,
                    textfont=dict(size=13, color='#FF1744',
                                  family='Arial Black, sans-serif'),
                    hoverinfo='skip', showlegend=False, name='_btw_labels'
                ))

                self.status_output.append(
                    f"BTW: {len(ann_px)} annotations placed on pipe surface"
                )

            self.last_fig = fig
            self.status_output.append("✓ 3D Model rendered!")
            if np.any(has_btw_mask):
                self.status_output.append(
                    f"📌 {int(np.sum(has_btw_mask))} plates have BTW remarks"
                )

            self.browser_btn.setEnabled(True)
            self.save_html_btn.setEnabled(True)

        except Exception as e:
            QMessageBox.critical(self, "Error", f"Failed to render:\n{e}")
            self.status_output.append(f"❌ {e}")
            import traceback
            self.status_output.append(traceback.format_exc())

    def view_in_browser(self):
        if not self.last_fig:
            QMessageBox.warning(self, "Error", "Render a model first!")
            return
        try:
            self.last_fig.show()
            self.status_output.append("✓ Opened in browser")
        except Exception as e:
            QMessageBox.critical(self, "Error", str(e))

    def save_html(self):
        if not self.last_fig:
            QMessageBox.warning(self, "Error", "Render a model first!")
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "Save HTML", "pipe_3d_model.html", "HTML Files (*.html)"
        )
        if path:
            try:
                self.last_fig.write_html(path, include_plotlyjs=True, full_html=True)
                self.status_output.append(f"✓ Saved: {Path(path).name}")
                QMessageBox.information(self, "Success", f"Saved to {path}")
            except Exception as e:
                QMessageBox.critical(self, "Error", str(e))


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = PipeViewer3D()
    window.show()
    sys.exit(app.exec())