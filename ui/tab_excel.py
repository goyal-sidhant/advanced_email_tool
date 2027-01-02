"""
Advanced Email Tool - Excel Tab
===============================
Tab for loading Excel files and mapping columns to email fields.
"""

import os
from typing import Callable, Optional, Dict, List, Any
from PyQt5.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QGroupBox,
    QPushButton, QLabel, QComboBox, QTableWidget,
    QTableWidgetItem, QHeaderView, QFileDialog,
    QMessageBox, QSplitter, QFrame, QSpinBox, QRadioButton,
    QProgressDialog
)
from PyQt5.QtCore import Qt, pyqtSignal, QThread
from PyQt5.QtGui import QColor, QBrush

from ui import send_texts
from core.excel_handler import ExcelHandler
from core.validators import is_valid_email
from ui.components.dialogs import show_error, show_info, show_file_dialog, show_save_dialog
from ui.components.tab_navigation import TabNavigationBar
from utils import get_logger

import config
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment


class ExcelLoadWorker(QThread):
    """Loads a workbook off the UI thread so the window never freezes."""

    finished_load = pyqtSignal(bool, str)  # success, error message

    def __init__(self, handler, file_path, sheet_name=None,
                 start_row=None, start_col=None):
        super().__init__()
        self.handler = handler
        self.file_path = file_path
        self.sheet_name = sheet_name
        self.start_row = start_row
        self.start_col = start_col

    def run(self):
        try:
            if self.start_row is not None or self.start_col is not None:
                ok, error = self.handler.load_file_with_offset(
                    self.file_path,
                    self.sheet_name,
                    start_row=self.start_row or 1,
                    start_col=self.start_col or 1
                )
            else:
                ok, error = self.handler.load_file(self.file_path, self.sheet_name)
        except Exception as e:
            ok, error = False, str(e)

        self.finished_load.emit(ok, error)


class TabExcel(QWidget):
    """
    Excel file loading and column mapping tab.

    Features:
    - Load Excel file
    - Select worksheet
    - Preview data
    - Map columns to email fields (To, CC, BCC, Identifier)
    """
    
    # Signals
    data_loaded = pyqtSignal(list, list)  # Emits (columns, data)
    mapping_changed = pyqtSignal(dict)  # Emits column mapping
    navigate_previous = pyqtSignal()  # Navigation signal
    navigate_next = pyqtSignal()  # Navigation signal
    another_list_opened = pyqtSignal()  # The list just read is not the one that stood here
    reading_ended = pyqtSignal()  # A workbook has been read, or could not be, and everything here knows it

    def __init__(self, parent=None):
        """Initialize the Excel tab."""
        super().__init__(parent)
        
        self.logger = get_logger()
        self.excel_handler = ExcelHandler()
        self._file_path: Optional[str] = None
        self._columns: List[str] = []
        self._data: List[Dict[str, Any]] = []
        self._load_worker: Optional[ExcelLoadWorker] = None
        # From the request until the rows stand in the window: longer than the thread runs
        self._is_loading = False
        # Why nothing may be opened now, for the person; "" when it may (set by the main window during a run)
        self._reason_to_wait = ""
        # File, sheet, first row and first column of the list on the screen; None as long as there is none
        self._place_of_list: Optional[tuple] = None
        self._sheet_index_on_screen = -1  # its place in the Worksheet box, for a change that was answered with No
        # Asked before another list is opened; set by the main window
        self.may_leave_list: Optional[Callable[[], bool]] = None

        self._setup_ui()

        # Drop an .xlsx/.xlsm anywhere on the tab to load it
        self.setAcceptDrops(True)

    def dragEnterEvent(self, event) -> None:
        if self._dropped_excel_path(event) is not None:
            event.acceptProposedAction()

    def dropEvent(self, event) -> None:
        path = self._dropped_excel_path(event)
        if path is not None:
            event.acceptProposedAction()
            if self._reason_to_wait:
                show_info(self, send_texts.TITLE_SENDING_IN_PROGRESS, self._reason_to_wait)
            elif self._may_open(None):
                self._load_file(path)

    @staticmethod
    def _dropped_excel_path(event) -> Optional[str]:
        """Return the dropped Excel file path, or None if not applicable."""
        mime = event.mimeData()
        if not mime.hasUrls():
            return None
        for url in mime.urls():
            path = url.toLocalFile()
            if path.lower().endswith(('.xlsx', '.xlsm')):
                return path
        return None

    def _find_column(self, column_name: str) -> Optional[str]:
        """Find actual column name using case-insensitive match."""
        if not column_name:
            return None
        col_lower = column_name.lower()
        for col in self._columns:
            if col.lower() == col_lower:
                return col
        return None

    def _setup_ui(self) -> None:
        """Set up the user interface."""
        layout = QVBoxLayout(self)
        
        # File selection section
        file_group = QGroupBox("Excel File")
        file_layout = QVBoxLayout(file_group)
        
        # File path row
        path_layout = QHBoxLayout()
        
        self.file_label = QLabel("No file selected")
        self.file_label.setStyleSheet("color: gray;")
        path_layout.addWidget(self.file_label, stretch=1)
        
        self.browse_btn = QPushButton("Browse...")
        self.browse_btn.clicked.connect(self._browse_file)
        path_layout.addWidget(self.browse_btn)
        
        self.reload_btn = QPushButton("Refresh")
        self.reload_btn.setToolTip("Reload file to pick up external changes")
        self.reload_btn.clicked.connect(self._reload_file)
        self.reload_btn.setEnabled(False)
        path_layout.addWidget(self.reload_btn)
        
        file_layout.addLayout(path_layout)
        
        # Sheet selection row
        sheet_layout = QHBoxLayout()
        
        sheet_label = QLabel("Worksheet:")
        sheet_layout.addWidget(sheet_label)
        
        self.sheet_combo = QComboBox()
        self.sheet_combo.setMinimumWidth(200)
        self.sheet_combo.currentIndexChanged.connect(self._on_sheet_changed)
        self.sheet_combo.setEnabled(False)
        sheet_layout.addWidget(self.sheet_combo)
        
        sheet_layout.addStretch()
        
        self.row_count_label = QLabel("")
        self.row_count_label.setStyleSheet("color: gray;")
        sheet_layout.addWidget(self.row_count_label)
        
        file_layout.addLayout(sheet_layout)
        
        # Data offset row (for data not starting at A1)
        offset_layout = QHBoxLayout()
        
        offset_label = QLabel("Data starts at:")
        offset_layout.addWidget(offset_label)
        
        offset_layout.addWidget(QLabel("Row:"))
        self.start_row_spin = QSpinBox()
        self.start_row_spin.setRange(1, 1000)
        self.start_row_spin.setValue(1)
        self.start_row_spin.setToolTip("Row number where headers are (1 = first row)")
        offset_layout.addWidget(self.start_row_spin)
        
        offset_layout.addSpacing(10)
        
        offset_layout.addWidget(QLabel("Column:"))
        self.start_col_spin = QSpinBox()
        self.start_col_spin.setRange(1, 100)
        self.start_col_spin.setValue(1)
        self.start_col_spin.setToolTip("Column number where data starts (1 = A, 2 = B, etc.)")
        offset_layout.addWidget(self.start_col_spin)
        
        offset_layout.addSpacing(20)
        
        self.apply_offset_btn = QPushButton("Apply")
        self.apply_offset_btn.clicked.connect(self._reload_with_offset)
        self.apply_offset_btn.setEnabled(False)
        offset_layout.addWidget(self.apply_offset_btn)
        
        offset_layout.addStretch()
        
        # Export template button
        self.export_template_btn = QPushButton("Export Blank Template")
        self.export_template_btn.clicked.connect(self._export_template)
        offset_layout.addWidget(self.export_template_btn)
        
        file_layout.addLayout(offset_layout)
        
        layout.addWidget(file_group)
        
        # Splitter for mapping and preview
        splitter = QSplitter(Qt.Horizontal)
        
        # Column mapping section
        mapping_group = QGroupBox("Column Mapping")
        mapping_layout = QVBoxLayout(mapping_group)
        
        mapping_info = QLabel(
            "Map Excel columns to email fields.\n"
            "Only 'To Email' is required."
        )
        mapping_info.setStyleSheet("color: gray; font-size: 10px;")
        mapping_layout.addWidget(mapping_info)
        
        # To Email (required)
        to_layout = QHBoxLayout()
        to_label = QLabel("To Email *:")
        to_label.setFixedWidth(100)
        to_label.setToolTip("Required. Column containing recipient email addresses.")
        to_layout.addWidget(to_label)
        self.to_combo = QComboBox()
        self.to_combo.setToolTip("Select the column with recipient email addresses")
        self.to_combo.currentIndexChanged.connect(self._on_mapping_changed)
        to_layout.addWidget(self.to_combo)
        mapping_layout.addLayout(to_layout)
        
        # CC (optional)
        cc_layout = QHBoxLayout()
        cc_label = QLabel("CC:")
        cc_label.setFixedWidth(100)
        cc_label.setToolTip("Optional. Carbon Copy recipients.")
        cc_layout.addWidget(cc_label)
        self.cc_combo = QComboBox()
        self.cc_combo.setToolTip("Column with CC email addresses (optional)")
        self.cc_combo.currentIndexChanged.connect(self._on_mapping_changed)
        cc_layout.addWidget(self.cc_combo)
        mapping_layout.addLayout(cc_layout)
        
        # BCC (optional)
        bcc_layout = QHBoxLayout()
        bcc_label = QLabel("BCC:")
        bcc_label.setFixedWidth(100)
        bcc_label.setToolTip("Optional. Blind Carbon Copy - recipients won't see each other.")
        bcc_layout.addWidget(bcc_label)
        self.bcc_combo = QComboBox()
        self.bcc_combo.setToolTip("Column with BCC email addresses (optional)")
        self.bcc_combo.currentIndexChanged.connect(self._on_mapping_changed)
        bcc_layout.addWidget(self.bcc_combo)
        mapping_layout.addLayout(bcc_layout)
        
        # Separator
        separator = QFrame()
        separator.setFrameShape(QFrame.HLine)
        separator.setStyleSheet("color: #ddd;")
        mapping_layout.addWidget(separator)
        
        # Identifier 1 (for attachment matching)
        id1_layout = QHBoxLayout()
        id1_label = QLabel("Identifier 1:")
        id1_label.setFixedWidth(100)
        id1_label.setToolTip(
            "Column used to match attachment files.\n"
            "Files with this value in their filename will be attached.\n"
            "e.g., If identifier is 'PAN001', file 'PAN001_report.pdf' matches."
        )
        id1_layout.addWidget(id1_label)
        self.identifier_combo = QComboBox()
        self.identifier_combo.setToolTip("Select column for attachment matching (e.g., PAN, Client Code)")
        self.identifier_combo.currentIndexChanged.connect(self._on_mapping_changed)
        id1_layout.addWidget(self.identifier_combo)
        mapping_layout.addLayout(id1_layout)
        
        # Identifier 2 (optional, for additional matching)
        id2_layout = QHBoxLayout()
        id2_label = QLabel("Identifier 2:")
        id2_label.setFixedWidth(100)
        id2_label.setToolTip("Optional second identifier for attachment matching.")
        id2_layout.addWidget(id2_label)
        self.identifier2_combo = QComboBox()
        self.identifier2_combo.setToolTip("Optional: Use two identifiers with AND/OR logic")
        self.identifier2_combo.currentIndexChanged.connect(self._on_mapping_changed)
        id2_layout.addWidget(self.identifier2_combo)
        mapping_layout.addLayout(id2_layout)
        
        # AND/OR logic selection
        logic_layout = QHBoxLayout()
        logic_label = QLabel("Match logic:")
        logic_label.setFixedWidth(100)
        logic_label.setToolTip("How to combine Identifier 1 and Identifier 2")
        logic_layout.addWidget(logic_label)
        
        self.logic_or_radio = QRadioButton("OR (either)")
        self.logic_or_radio.setChecked(True)
        self.logic_or_radio.setToolTip("File matches if it contains Identifier 1 OR Identifier 2")
        self.logic_or_radio.toggled.connect(self._on_mapping_changed)
        logic_layout.addWidget(self.logic_or_radio)
        
        self.logic_and_radio = QRadioButton("AND (both)")
        self.logic_and_radio.setToolTip("File matches only if it contains BOTH Identifier 1 AND Identifier 2")
        logic_layout.addWidget(self.logic_and_radio)
        
        logic_layout.addStretch()
        mapping_layout.addLayout(logic_layout)
        
        id_help = QLabel(
            "OR = file matches either identifier\n"
            "AND = file must contain both identifiers"
        )
        id_help.setStyleSheet("color: gray; font-size: 10px;")
        mapping_layout.addWidget(id_help)
        
        mapping_layout.addStretch()
        
        # Validation button
        self.validate_btn = QPushButton("Validate Emails")
        self.validate_btn.clicked.connect(self._validate_emails)
        self.validate_btn.setEnabled(False)
        mapping_layout.addWidget(self.validate_btn)
        
        splitter.addWidget(mapping_group)
        
        # Data preview section
        preview_group = QGroupBox("Data Preview")
        preview_layout = QVBoxLayout(preview_group)
        
        # Validation status row
        validation_row = QHBoxLayout()
        self.validation_label = QLabel("")
        validation_row.addWidget(self.validation_label)
        validation_row.addStretch()
        
        self.preview_count_label = QLabel("")
        self.preview_count_label.setStyleSheet("color: gray;")
        validation_row.addWidget(self.preview_count_label)
        preview_layout.addLayout(validation_row)
        
        self.preview_table = QTableWidget()
        self.preview_table.setAlternatingRowColors(True)
        self.preview_table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.preview_table.horizontalHeader().setStretchLastSection(True)
        self.preview_table.setToolTip("Red rows indicate invalid email addresses")
        preview_layout.addWidget(self.preview_table)
        
        splitter.addWidget(preview_group)
        
        # Set splitter proportions
        splitter.setSizes([300, 500])

        layout.addWidget(splitter, stretch=1)

        # Navigation bar (first tab - no Previous button)
        self.nav_bar = TabNavigationBar(show_previous=False, show_next=True)
        self.nav_bar.next_clicked.connect(self.navigate_next.emit)
        layout.addWidget(self.nav_bar)

    def _browse_file(self) -> None:
        """Open file dialog to select Excel file."""
        file_path = show_file_dialog(
            self,
            title="Select Excel File",
            filter=config.EXCEL_FILTER,
            remember_key="excel"
        )

        if file_path and self._may_open(None):
            self._load_file(file_path)
    
    def _load_file(self, file_path: str) -> None:
        """
        Load an Excel file (in a worker thread — the UI stays responsive).

        Args:
            file_path: Path to Excel file
        """
        self.logger.info(f"Loading file: {file_path}")
        self._start_load(file_path, on_success=self._update_ui_after_load, is_chosen_anew=True)

    def _start_load(
        self,
        file_path: str,
        sheet_name: Optional[str] = None,
        start_row: Optional[int] = None,
        start_col: Optional[int] = None,
        on_success=None,
        is_chosen_anew: bool = False
    ) -> None:
        """
        Run an Excel load in a worker thread with the controls disabled.

        is_chosen_anew: a file was chosen or dropped. It counts as another list even when it is the same file once
        more, because the person has been asked as if it were one (see _may_open).
        """
        if self._is_loading:
            return  # a load is already in flight
        self.wait_for_ended_thread()

        self.row_count_label.setText(f"Loading {os.path.basename(file_path)}…")
        self._is_loading = True
        self._set_loading(True)

        self._load_worker = ExcelLoadWorker(
            self.excel_handler, file_path, sheet_name, start_row, start_col
        )
        self._load_worker.finished_load.connect(
            lambda ok, error: self._on_load_finished(
                ok, error, file_path, on_success, (start_row or 1, start_col or 1), is_chosen_anew
            )
        )
        self._load_worker.start()

    def _on_load_finished(
        self, ok: bool, error: str, file_path: str, on_success, start: tuple = (1, 1), is_chosen_anew: bool = False
    ) -> None:
        """
        WHAT:
            A workbook has been read, or could not be: its rows come into the window, and everybody is told.

        WHY CHANGED:
            What the Send tab still holds of the list before must go with that list (G47), and while something is being
            read nothing may be sent (G48, C31).

        CALLED BY:
            → Qt, when ExcelLoadWorker tells its result

        EDGE CASES HANDLED:
            - It could not be read → the list on the screen stays, and so does what the Send tab holds of it
            - The same file, sheet and start as before (Refresh) → the same list: another_list_opened is not told
            - The first list of this window, or after New Session → there is no list before
            - New Session has closed the workbook while it was being read, or before its result arrived → the result has
              no sheet any more, and counts for nothing

        PARAMETERS:
            ok (bool), error (str): what the worker tells.
            file_path (str): the file.
            on_success (Callable | None): brings the rows into the window.
            start (tuple[int, int]): the row of the headings and the first column it was read from.
            is_chosen_anew (bool): see _start_load().

        RETURNS:
            None
        """
        self._set_loading(False)

        if not ok:
            self._is_loading = False
            self.row_count_label.setText("")
            show_error(self, "Error Loading File", error)
            self.reading_ended.emit()
            return

        if self.excel_handler.worksheet is None:
            self._is_loading = False
            self.excel_handler.close()
            self.row_count_label.setText("")
            self.reading_ended.emit()
            return

        # Until the rows, columns and ticks stand in the window the list still counts as being read
        try:
            self._file_path = file_path
            place = self._describe_place(file_path, self.excel_handler.worksheet.title, *start)
            is_another_list = self._place_of_list is not None and (is_chosen_anew or place != self._place_of_list)
            self._place_of_list = place
            if is_another_list:
                self.another_list_opened.emit()
            if on_success:
                on_success()
        finally:
            self._is_loading = False
        self.reading_ended.emit()

    def _set_loading(self, loading: bool) -> None:
        """Toggle controls while a load is in flight, or while a run holds the list back."""
        is_free = not loading and not self._reason_to_wait
        has_file = bool(self._file_path)
        self.browse_btn.setEnabled(is_free)
        self.validate_btn.setEnabled(not loading and has_file)
        for widget in (self.reload_btn, self.apply_offset_btn):
            widget.setEnabled(is_free and has_file)
        self.sheet_combo.setEnabled(is_free and self.sheet_combo.count() > 0)

    def is_reading_list(self) -> bool:
        """
        WHAT: Whether a workbook is still being read, or its rows do not stand in the window yet.
        CALLED BY: ui/main_window.py → _get_reason_to_wait()
        RETURNS: True or False.
        """
        return self._is_loading

    def wait_for_ended_thread(self) -> None:
        """
        WHAT: Waits for the thread of a reading that has told its result and is only ending.
        WHY ADDED: Qt ends the program when a thread that still runs loses its object.
        CALLED BY: _start_load(); ui/main_window.py → closeEvent()
        RETURNS: Nothing.
        """
        if self._load_worker is not None and not self._is_loading:
            self._load_worker.wait()

    def hold_back(self, reason: str) -> None:
        """
        WHAT:
            During a run nothing here may open another list: Browse, Worksheet, Refresh and Apply are greyed out, and a
            file dropped onto the tab brings this message. An empty text lets everything go again.

        WHY ADDED:
            The list on the screen changed under a run that went on with the old one (Q26, G160).

        CALLED BY:
            → ui/main_window.py → _on_run_started(), _on_run_ended()

        PARAMETERS:
            reason (str): the message, or "".

        RETURNS:
            None
        """
        self._reason_to_wait = reason
        self._set_loading(self._is_loading)

    @staticmethod
    def _describe_place(file_path: str, sheet_name: str, start_row: int, start_col: int) -> tuple:
        """
        WHAT: Where a list stands: the file however it is written, its sheet, the row of its headings, its first column.
        CALLED BY: _on_load_finished(), _on_sheet_changed(), _reload_file(), _reload_with_offset()
        EDGE CASES HANDLED: the sheet was renamed from "Clients" to "CLIENTS" → the same sheet, as for
                            core/excel_handler.py, which finds it by either name
        RETURNS: A tuple; two lists are the same when theirs are equal.
        """
        return os.path.normcase(os.path.abspath(file_path)), sheet_name.lower(), start_row, start_col

    def _may_open(self, place: Optional[tuple]) -> bool:
        """
        WHAT:
            Whether this list may be opened. Before another one than that on the screen the main window is asked: it
            asks the person when clients of the last run have no email yet.

        WHY ADDED:
            Retry Failed goes with its list, and nobody may be lost without a word (Q34).

        CALLED BY:
            → self → _browse_file(), dropEvent(), _on_sheet_changed(), _reload_file(), _reload_with_offset()

        EDGE CASES HANDLED:
            - Refresh, or Apply with the numbers it was read with → the same list, no question
            - Refresh while the Worksheet box names another sheet than the one that was read (G42) → another list
            - A workbook is being read already → no question: the app passes the request over (G66)

        PARAMETERS:
            place (tuple | None): of the list to be opened; None when a file was chosen or dropped, which always counts
                as another list.

        RETURNS:
            bool
        """
        if self._is_loading or self.may_leave_list is None:
            return True
        if place is not None and place == self._place_of_list:
            return True
        return self.may_leave_list()

    def _status_message(self, message: str) -> None:
        """Show a transient message in the main window's status bar."""
        status_bar = getattr(self.window(), 'status_bar', None)
        if status_bar is not None:
            status_bar.showMessage(message, 4000)
    
    def _update_ui_after_load(self) -> None:
        """Update UI after successful file load."""
        # Update file label
        filename = os.path.basename(self._file_path)
        self.file_label.setText(filename)
        self.file_label.setToolTip(self._file_path)
        self.file_label.setStyleSheet("")
        
        # Update sheet combo
        sheets = self.excel_handler.get_sheet_names()
        self.sheet_combo.blockSignals(True)
        self.sheet_combo.clear()
        self.sheet_combo.addItems(sheets)
        self.sheet_combo.blockSignals(False)
        self.sheet_combo.setEnabled(True)
        
        # Enable buttons
        self.reload_btn.setEnabled(True)
        self.validate_btn.setEnabled(True)
        self.apply_offset_btn.setEnabled(True)
        
        # Load data from first sheet
        self._load_sheet_data()
    
    def _on_sheet_changed(self, index: int) -> None:
        """Handle worksheet selection change."""
        if index < 0 or not self._file_path:
            return

        sheet_name = self.sheet_combo.currentText()
        if not self._may_open(self._describe_place(self._file_path, sheet_name, 1, 1)):
            # The person stays with the list on the screen, so the box names its sheet again
            self.sheet_combo.blockSignals(True)
            self.sheet_combo.setCurrentIndex(self._sheet_index_on_screen)
            self.sheet_combo.blockSignals(False)
            return
        self._start_load(self._file_path, sheet_name, on_success=self._load_sheet_data)
    
    def _load_sheet_data(self) -> None:
        """Load data from current sheet and update UI."""
        self._columns = self.excel_handler.get_columns()
        self._data = self.excel_handler.get_data(filtered=False)
        self._sheet_index_on_screen = self.sheet_combo.currentIndex()

        # Update row count
        count = len(self._data)
        self.row_count_label.setText(f"{count} row{'s' if count != 1 else ''}")
        
        # Update column mappings
        self._populate_column_combos()
        
        # Update preview table
        self._populate_preview_table()
        
        # Emit signal
        self.data_loaded.emit(self._columns, self._data)
    
    def _populate_column_combos(self) -> None:
        """Populate column mapping dropdowns."""
        # Block signals during population
        combos = [self.to_combo, self.cc_combo, self.bcc_combo, self.identifier_combo, self.identifier2_combo]
        for combo in combos:
            combo.blockSignals(True)
            combo.clear()
        
        # Add empty option for optional fields
        self.cc_combo.addItem("-- None --")
        self.bcc_combo.addItem("-- None --")
        self.identifier_combo.addItem("-- None --")
        self.identifier2_combo.addItem("-- None --")
        
        # Add columns
        for col in self._columns:
            for combo in combos:
                combo.addItem(col)
        
        # Auto-detect email column
        self._auto_detect_columns()
        
        # Unblock signals
        for combo in combos:
            combo.blockSignals(False)
        
        # Trigger mapping changed
        self._on_mapping_changed()
    
    def _auto_detect_columns(self) -> None:
        """Try to auto-detect column mappings based on names."""
        columns_lower = {col.lower(): col for col in self._columns}
        
        # Detect email column
        email_patterns = ['email', 'e-mail', 'mail', 'to', 'recipient']
        for pattern in email_patterns:
            for col_lower, col in columns_lower.items():
                if pattern in col_lower:
                    idx = self._columns.index(col)
                    self.to_combo.setCurrentIndex(idx)
                    break
            else:
                continue
            break
        
        # Detect identifier column
        id_patterns = ['identifier', 'id', 'code', 'pan', 'gstin', 'client']
        for pattern in id_patterns:
            for col_lower, col in columns_lower.items():
                if pattern in col_lower:
                    idx = self._columns.index(col) + 1  # +1 for "-- None --"
                    self.identifier_combo.setCurrentIndex(idx)
                    break
            else:
                continue
            break
    
    def _populate_preview_table(self, max_rows: int = 100) -> None:
        """
        Populate the preview table with data.
        Validates emails and highlights invalid ones in red.
        
        Args:
            max_rows: Maximum rows to show in preview
        """
        self.preview_table.clear()
        
        if not self._data:
            self.preview_table.setRowCount(0)
            self.preview_table.setColumnCount(0)
            self._update_validation_status(0, 0)
            return
        
        # Set up columns
        self.preview_table.setColumnCount(len(self._columns))
        self.preview_table.setHorizontalHeaderLabels(self._columns)
        
        # Limit rows for preview
        preview_data = self._data[:max_rows]
        self.preview_table.setRowCount(len(preview_data))
        
        # Get email column for validation (case-insensitive)
        email_column = self.to_combo.currentText() if hasattr(self, 'to_combo') else None
        actual_email_col = self._find_column(email_column)
        email_col_idx = self._columns.index(actual_email_col) if actual_email_col else -1
        
        # Get theme-aware colors for validation
        try:
            from utils.theme_manager import get_theme_manager
            theme_manager = get_theme_manager()
            is_dark = theme_manager.is_dark_mode() if theme_manager else False
        except:
            is_dark = False
        
        if is_dark:
            invalid_bg = QBrush(QColor("#4A1F1F"))  # Dark red
            invalid_fg = QColor("#F48771")  # Light red text
        else:
            invalid_bg = QBrush(QColor("#FFEBEE"))  # Light red
            invalid_fg = QColor("#DC3545")  # Red text
        
        # Populate cells (highlighting only covers the visible preview rows)
        for row_idx, row_data in enumerate(preview_data):
            for col_idx, col_name in enumerate(self._columns):
                value = str(row_data.get(col_name, ""))
                item = QTableWidgetItem(value)
                item.setFlags(item.flags() & ~Qt.ItemIsEditable)

                # Validate email column
                if col_idx == email_col_idx and value.strip():
                    if not is_valid_email(value.strip()):
                        item.setBackground(invalid_bg)
                        item.setForeground(invalid_fg)
                        item.setToolTip("Invalid email format")

                self.preview_table.setItem(row_idx, col_idx, item)

        # Resize columns to content
        self.preview_table.resizeColumnsToContents()

        # Validate over ALL rows — an invalid email at row 300 must not hide
        # behind a preview capped at 100 rows
        invalid_count = 0
        if actual_email_col:
            for row_data in self._data:
                value = str(row_data.get(actual_email_col, "")).strip()
                if value and not is_valid_email(value):
                    invalid_count += 1

        self._update_validation_status(len(self._data), invalid_count)

        # Make preview truncation visible
        if len(self._data) > max_rows:
            self.preview_count_label.setText(
                f"Showing first {max_rows} of {len(self._data)} rows"
            )
        else:
            self.preview_count_label.setText("")
    
    def _update_validation_status(self, total: int, invalid: int) -> None:
        """Update the validation status label."""
        if not hasattr(self, 'validation_label'):
            return
        
        # Get theme-aware colors
        try:
            from utils.theme_manager import get_theme_manager
            theme_manager = get_theme_manager()
            is_dark = theme_manager.is_dark_mode() if theme_manager else False
        except:
            is_dark = False
        
        success_color = "#4EC9B0" if is_dark else "#28A745"
        error_color = "#F48771" if is_dark else "#DC3545"
        
        if total == 0:
            self.validation_label.setText("")
            self.validation_label.setStyleSheet("")
        elif invalid == 0:
            self.validation_label.setText(f"✓ All {total} emails valid")
            self.validation_label.setStyleSheet(f"color: {success_color}; font-weight: bold;")
        else:
            self.validation_label.setText(f"⚠ {invalid} invalid email(s)")
            self.validation_label.setStyleSheet(f"color: {error_color}; font-weight: bold;")
    
    def _on_mapping_changed(self) -> None:
        """Handle column mapping changes."""
        mapping = self.get_column_mapping()
        self.mapping_changed.emit(mapping)
    
    def _validate_emails(self) -> None:
        """Validate email addresses in the mapped column."""
        email_column = self.to_combo.currentText()
        if not email_column:
            show_error(self, "Validation Error", "Please select an email column first.")
            return
        
        issues_idx, issues_msg = self.excel_handler.validate_email_column(email_column)
        
        if not issues_msg:
            show_info(
                self,
                "Validation Complete",
                f"All {len(self._data)} email addresses are valid!"
            )
        else:
            # Show issues (limit to first 20)
            display_issues = issues_msg[:20]
            if len(issues_msg) > 20:
                display_issues.append(f"... and {len(issues_msg) - 20} more issues")
            
            QMessageBox.warning(
                self,
                "Email Validation Issues",
                f"Found {len(issues_msg)} issue(s):\n\n" + "\n".join(display_issues)
            )
    
    def _reload_file(self) -> None:
        """Reload the current file to pick up external changes."""
        if not self._file_path:
            return

        # Store current state
        current_sheet = self.sheet_combo.currentText()
        current_mapping = self.get_column_mapping()
        current_row_offset = self.start_row_spin.value()
        current_col_offset = self.start_col_spin.value()
        place = self._describe_place(self._file_path, current_sheet, current_row_offset, current_col_offset)
        if not self._may_open(place):
            return

        def after_reload():
            self._load_sheet_data()
            # Restore column mapping if columns still exist
            self._restore_column_mapping(current_mapping)
            self._status_message(
                f"Refreshed — {len(self._data)} rows reloaded from file"
            )

        # Reload file with current offsets (in a worker thread)
        if current_row_offset > 1 or current_col_offset > 1:
            self._start_load(
                self._file_path, current_sheet,
                start_row=current_row_offset, start_col=current_col_offset,
                on_success=after_reload
            )
        else:
            self._start_load(self._file_path, current_sheet, on_success=after_reload)

    def _restore_column_mapping(self, mapping: Dict[str, Optional[str]]) -> None:
        """
        Restore column mapping after reload if columns still exist.

        Args:
            mapping: Previous column mapping to restore
        """
        def restore_combo(combo: QComboBox, value: Optional[str], has_none: bool = False):
            if not value:
                if has_none:
                    combo.setCurrentIndex(0)
                return
            actual_col = self._find_column(value)
            if actual_col:
                idx = combo.findText(actual_col)
                if idx >= 0:
                    combo.setCurrentIndex(idx)

        # Block signals during restoration
        combos = [self.to_combo, self.cc_combo, self.bcc_combo, self.identifier_combo, self.identifier2_combo]
        for combo in combos:
            combo.blockSignals(True)

        restore_combo(self.to_combo, mapping.get('to'))
        restore_combo(self.cc_combo, mapping.get('cc'), has_none=True)
        restore_combo(self.bcc_combo, mapping.get('bcc'), has_none=True)
        restore_combo(self.identifier_combo, mapping.get('identifier'), has_none=True)
        restore_combo(self.identifier2_combo, mapping.get('identifier2'), has_none=True)

        # Restore logic radio
        if mapping.get('identifier_logic') == 'AND':
            self.logic_and_radio.setChecked(True)
        else:
            self.logic_or_radio.setChecked(True)

        # Unblock signals
        for combo in combos:
            combo.blockSignals(False)

        # Trigger mapping changed
        self._on_mapping_changed()
    
    def get_column_mapping(self) -> Dict[str, Optional[str]]:
        """
        Get the current column mapping.
        
        Returns:
            Dictionary with mapping for each field
        """
        def get_value(combo: QComboBox) -> Optional[str]:
            text = combo.currentText()
            if text and text != "-- None --":
                return text
            return None
        
        return {
            'to': get_value(self.to_combo),
            'cc': get_value(self.cc_combo),
            'bcc': get_value(self.bcc_combo),
            'identifier': get_value(self.identifier_combo),
            'identifier2': get_value(self.identifier2_combo),
            'identifier_logic': 'OR' if self.logic_or_radio.isChecked() else 'AND',
        }
    
    def set_column_mapping(self, mapping: Dict[str, Optional[str]]) -> None:
        """
        Set the column mapping (session/profile restore).

        Delegates to _restore_column_mapping so every saved field —
        including identifier2 and the AND/OR logic — is restored.

        Args:
            mapping: Dictionary with column mappings
        """
        self._restore_column_mapping(mapping)

    def reset(self) -> None:
        """Clear all loaded data and UI state (New Session)."""
        self.excel_handler.close()
        self._file_path = None
        self._place_of_list = None
        self._columns = []
        self._data = []

        self.file_label.setText("No file selected")
        self.file_label.setStyleSheet("color: gray;")
        self.file_label.setToolTip("")
        self.reload_btn.setEnabled(False)

        self.sheet_combo.blockSignals(True)
        self.sheet_combo.clear()
        self.sheet_combo.setEnabled(False)
        self.sheet_combo.blockSignals(False)
        self.row_count_label.setText("")

        combos = [self.to_combo, self.cc_combo, self.bcc_combo,
                  self.identifier_combo, self.identifier2_combo]
        for combo in combos:
            combo.blockSignals(True)
            combo.clear()
            combo.blockSignals(False)
        self.logic_or_radio.setChecked(True)

        self.preview_table.clearContents()
        self.preview_table.setRowCount(0)
        self.preview_table.setColumnCount(0)
        self.validation_label.setText("")
        self.preview_count_label.setText("")

    def get_columns(self) -> List[str]:
        """
        Get list of column names.
        
        Returns:
            List of column names
        """
        return self._columns.copy()
    
    def get_data(self) -> List[Dict[str, Any]]:
        """
        Get the loaded data.
        
        Returns:
            List of row dictionaries
        """
        return self._data.copy()
    
    def get_excel_handler(self) -> ExcelHandler:
        """
        Get the Excel handler instance.
        
        Returns:
            ExcelHandler instance
        """
        return self.excel_handler
    
    def get_file_path(self) -> Optional[str]:
        """
        Get the loaded file path.
        
        Returns:
            File path or None
        """
        return self._file_path
    
    def is_data_loaded(self) -> bool:
        """
        Check if data is loaded.
        
        Returns:
            True if data is loaded
        """
        return len(self._data) > 0
    
    def _reload_with_offset(self) -> None:
        """Reload current file with specified row/column offset."""
        if not self._file_path:
            show_error(self, "Error", "No file loaded.")
            return
        
        start_row = self.start_row_spin.value()
        start_col = self.start_col_spin.value()

        def after_reload():
            self._load_sheet_data()
            self._status_message(
                f"Reloaded starting from row {start_row}, column {start_col}"
            )

        # Load with offset (in a worker thread)
        sheet_name = self.sheet_combo.currentText() if self.sheet_combo.currentIndex() >= 0 else None
        if not self._may_open(self._describe_place(self._file_path, sheet_name, start_row, start_col)):
            return
        self._start_load(
            self._file_path, sheet_name,
            start_row=start_row, start_col=start_col,
            on_success=after_reload
        )
    
    def _export_template(self) -> None:
        """Export a blank Excel template with sample structure."""
        save_path = show_save_dialog(
            self,
            "Save Excel Template",
            "Excel Files (*.xlsx)",
            default_name="email_template.xlsx"
        )
        
        if not save_path:
            return
        
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Recipients"
            
            # Header styling
            header_font = Font(bold=True, color="FFFFFF")
            header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            header_align = Alignment(horizontal="center", vertical="center")
            
            # Headers
            headers = ["Name", "Email", "CC", "Identifier", "Custom1", "Custom2"]
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col, value=header)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_align
            
            # Sample data
            sample_data = [
                ["John Doe", "john@example.com", "", "PAN001", "Value1", "Value2"],
                ["Jane Smith", "jane@example.com", "manager@example.com", "PAN002", "Value1", "Value2"],
                ["", "", "", "", "", ""],
            ]
            
            for row_idx, row_data in enumerate(sample_data, 2):
                for col_idx, value in enumerate(row_data, 1):
                    ws.cell(row=row_idx, column=col_idx, value=value)
            
            # Adjust column widths
            column_widths = [20, 30, 30, 15, 15, 15]
            for col, width in enumerate(column_widths, 1):
                ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = width
            
            # Add instructions sheet
            ws_help = wb.create_sheet(title="Instructions")
            instructions = [
                ["Advanced Email Tool - Template Instructions"],
                [""],
                ["Required Columns:"],
                ["- Email: Recipient email address (required)"],
                [""],
                ["Optional Columns:"],
                ["- Name: Recipient name (use in email as {Name})"],
                ["- CC: CC email address"],
                ["- Identifier: For matching attachments (e.g., PAN, Client Code)"],
                ["- Custom columns: Any additional data to use as {ColumnName} in templates"],
                [""],
                ["Tips:"],
                ["- First row must be headers"],
                ["- Multiple emails in one cell: separate with semicolon (;)"],
                ["- Variables in email template use format: {ColumnName}"],
                ["- Identifier is matched as substring in filenames"],
            ]
            
            for row_idx, row in enumerate(instructions, 1):
                cell = ws_help.cell(row=row_idx, column=1, value=row[0] if row else "")
                if row_idx == 1:
                    cell.font = Font(bold=True, size=14)
                elif row and row[0].endswith(":"):
                    cell.font = Font(bold=True)
            
            ws_help.column_dimensions["A"].width = 70
            
            # Save
            wb.save(save_path)
            wb.close()
            
            show_info(self, "Template Exported", f"Template saved to:\n{save_path}")
            self.logger.info(f"Template exported to: {save_path}")
            
        except Exception as e:
            show_error(self, "Export Error", f"Could not export template: {e}")
            self.logger.error(f"Template export error: {e}")
    
    def load_file_path(self, file_path: str, on_loaded=None) -> bool:
        """
        Load a specific file path (for session/profile restore).

        The load runs in a worker thread; anything that depends on the data
        (column mapping, recipient selection) must go in on_loaded.

        Args:
            file_path: Path to Excel file
            on_loaded: Called after the data is loaded and the UI updated

        Returns:
            True if the file exists and the load was started
        """
        if not os.path.exists(file_path):
            return False

        def after_load():
            self._update_ui_after_load()
            if on_loaded:
                on_loaded()

        self._start_load(file_path, on_success=after_load)
        return True
