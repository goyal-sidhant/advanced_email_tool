"""
Advanced Email Tool - Attachments Tab
=====================================
Tab for configuring static and variable (identifier-matched) attachments.
"""

from typing import Optional, List, Dict, Any
from PyQt5.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QGroupBox,
    QPushButton, QLabel, QLineEdit, QCheckBox,
    QSplitter, QProgressBar, QMessageBox
)
from PyQt5.QtCore import Qt, pyqtSignal, QThread, pyqtSlot

from ui.components.file_list import FileListWidget, MatchedFileListWidget
from ui.components.dialogs import show_error, show_info, show_folder_dialog, show_save_dialog
from ui.components.tab_navigation import TabNavigationBar
from core.attachment_matcher import AttachmentMatcher, FolderReading
from utils import get_logger, format_bytes

import config


class ScanWorker(QThread):
    """Background worker for scanning directories."""
    
    finished = pyqtSignal(int, str)  # count, message
    error = pyqtSignal(str)
    
    def __init__(self, matcher: AttachmentMatcher, extensions: List[str] = None):
        super().__init__()
        self.matcher = matcher
        self.extensions = extensions
        # The folder as it is chosen now; another one may be chosen while this reading goes
        self.directory = matcher.directory
        self.recursive = matcher.recursive
        self.reading: Optional[FolderReading] = None  # what it has found, once it has ended
        self._is_given_up = False

    def run(self):
        try:
            self.reading = self.matcher.read_folder(
                self.directory, self.recursive, self.extensions, self.is_given_up
            )
            self.finished.emit(len(self.reading.files), self.reading.error)
        except Exception as e:
            self.error.emit(str(e))

    def give_up(self) -> None:
        """
        WHAT: Nobody wants this reading any more: it stops at its next file, and what it has found counts for nothing.
        CALLED BY: TabAttachments → _scan_folder(), reset()
        RETURNS: Nothing.
        """
        self._is_given_up = True

    def is_given_up(self) -> bool:
        """WHAT: Whether give_up() was called. CALLED BY: read_folder(), and when the reading ends. RETURNS: True or False."""
        return self._is_given_up


class TabAttachments(QWidget):
    """
    Attachments configuration tab.
    
    Features:
    - Static attachments (sent to everyone)
    - Variable attachments (matched by identifier)
    - Folder scanning with progress
    - Match statistics and report generation
    """
    
    # Signals
    attachments_changed = pyqtSignal()
    reading_ended = pyqtSignal()  # the client folder has been read, and everything here knows its files
    navigate_previous = pyqtSignal()
    navigate_next = pyqtSignal()

    def __init__(self, parent=None):
        """Initialize the Attachments tab."""
        super().__init__(parent)
        
        self.logger = get_logger()
        self.attachment_matcher = AttachmentMatcher()
        self._identifiers: List[str] = []
        self._scan_worker: Optional[ScanWorker] = None
        # From the request until the files are taken over: longer than the thread runs
        self._is_scanning = False

        self._setup_ui()
    
    def _setup_ui(self) -> None:
        """Set up the user interface."""
        layout = QVBoxLayout(self)

        # Attachment toggles row at top
        toggles_layout = QHBoxLayout()

        self.enable_static_check = QCheckBox("Enable Static Attachments")
        self.enable_static_check.setChecked(True)
        self.enable_static_check.setToolTip("Include static attachments in emails")
        self.enable_static_check.stateChanged.connect(self._on_toggle_changed)
        toggles_layout.addWidget(self.enable_static_check)

        toggles_layout.addSpacing(30)

        self.enable_dynamic_check = QCheckBox("Enable Dynamic Attachments")
        self.enable_dynamic_check.setChecked(True)
        self.enable_dynamic_check.setToolTip("Include identifier-matched attachments in emails")
        self.enable_dynamic_check.stateChanged.connect(self._on_toggle_changed)
        toggles_layout.addWidget(self.enable_dynamic_check)

        toggles_layout.addStretch()
        layout.addLayout(toggles_layout)

        # Splitter for static and variable sections
        splitter = QSplitter(Qt.Horizontal)
        
        # Static attachments section
        static_group = QGroupBox("Static Attachments (sent to all recipients)")
        static_layout = QVBoxLayout(static_group)
        
        static_info = QLabel(
            "These files will be attached to every email.\n"
            "e.g., Cover letter, Instructions, Forms"
        )
        static_info.setStyleSheet("color: gray; font-size: 10px;")
        static_layout.addWidget(static_info)
        
        self.static_file_list = FileListWidget(
            title="Static Files",
            show_add_remove=True,
            show_size=True,
            file_filter=config.ALL_FILES_FILTER
        )
        self.static_file_list.files_changed.connect(self._on_attachments_changed)
        static_layout.addWidget(self.static_file_list)
        
        splitter.addWidget(static_group)
        
        # Variable attachments section
        variable_group = QGroupBox("Variable Attachments (matched by identifier)")
        variable_layout = QVBoxLayout(variable_group)
        
        variable_info = QLabel(
            "Files matched using the Identifier column from Excel.\n"
            "Substring match in filename (case-insensitive)."
        )
        variable_info.setStyleSheet("color: gray; font-size: 10px;")
        variable_layout.addWidget(variable_info)
        
        # Folder selection
        folder_layout = QHBoxLayout()
        
        folder_label = QLabel("Folder:")
        folder_label.setToolTip("Folder containing files to match with identifiers")
        folder_layout.addWidget(folder_label)
        
        self.folder_input = QLineEdit()
        self.folder_input.setPlaceholderText("Select folder containing client files...")
        self.folder_input.setReadOnly(True)
        self.folder_input.setToolTip(
            "Files in this folder will be matched to recipients.\n"
            "If identifier is 'PAN001', any file with 'PAN001' in name matches."
        )
        folder_layout.addWidget(self.folder_input)
        
        self.browse_btn = QPushButton("Browse...")
        self.browse_btn.setToolTip("Select folder with attachment files")
        self.browse_btn.clicked.connect(self._browse_folder)
        folder_layout.addWidget(self.browse_btn)
        
        variable_layout.addLayout(folder_layout)
        
        # Options row
        options_layout = QHBoxLayout()
        
        self.recursive_check = QCheckBox("Include subfolders")
        self.recursive_check.setToolTip("Also search files in subfolders")
        self.recursive_check.setChecked(False)
        options_layout.addWidget(self.recursive_check)
        
        options_layout.addStretch()
        
        self.scan_btn = QPushButton("Rescan")
        self.scan_btn.setToolTip("Rescan folder to pick up new or changed files")
        self.scan_btn.clicked.connect(self._scan_folder)
        self.scan_btn.setEnabled(False)
        options_layout.addWidget(self.scan_btn)
        
        variable_layout.addLayout(options_layout)
        
        # Scan progress
        self.progress_bar = QProgressBar()
        self.progress_bar.setVisible(False)
        variable_layout.addWidget(self.progress_bar)
        
        # Scan status
        self.scan_status_label = QLabel("No folder selected")
        self.scan_status_label.setStyleSheet("color: gray;")
        variable_layout.addWidget(self.scan_status_label)
        
        # Match statistics
        stats_layout = QHBoxLayout()
        
        self.stats_label = QLabel("")
        stats_layout.addWidget(self.stats_label)
        
        stats_layout.addStretch()
        
        self.report_btn = QPushButton("Generate Report")
        self.report_btn.clicked.connect(self._generate_report)
        self.report_btn.setEnabled(False)
        stats_layout.addWidget(self.report_btn)
        
        variable_layout.addLayout(stats_layout)
        
        # Unmatched identifiers warning
        self.unmatched_frame = QWidget()
        unmatched_layout = QHBoxLayout(self.unmatched_frame)
        unmatched_layout.setContentsMargins(0, 5, 0, 5)
        
        self.unmatched_icon = QLabel("⚠")
        self.unmatched_icon.setStyleSheet("color: #dc3545; font-size: 16px;")
        unmatched_layout.addWidget(self.unmatched_icon)
        
        self.unmatched_label = QLabel("")
        self.unmatched_label.setStyleSheet("color: #dc3545;")
        unmatched_layout.addWidget(self.unmatched_label)
        
        self.view_unmatched_btn = QPushButton("View List")
        self.view_unmatched_btn.setFixedWidth(80)
        self.view_unmatched_btn.clicked.connect(self._show_unmatched_identifiers)
        unmatched_layout.addWidget(self.view_unmatched_btn)
        
        unmatched_layout.addStretch()
        
        self.unmatched_frame.setVisible(False)
        variable_layout.addWidget(self.unmatched_frame)
        
        # Test matching section
        test_group = QGroupBox("Test Matching")
        test_layout = QVBoxLayout(test_group)
        
        test_input_layout = QHBoxLayout()
        
        self.test_input = QLineEdit()
        self.test_input.setPlaceholderText("Enter identifier to test (press Enter)...")
        self.test_input.returnPressed.connect(self._test_matching)
        test_input_layout.addWidget(self.test_input)

        self.test_btn = QPushButton("Test")
        self.test_btn.clicked.connect(self._test_matching)
        test_input_layout.addWidget(self.test_btn)
        
        test_layout.addLayout(test_input_layout)
        
        self.matched_files_list = MatchedFileListWidget()
        test_layout.addWidget(self.matched_files_list)
        
        variable_layout.addWidget(test_group)
        
        splitter.addWidget(variable_group)
        
        # Set splitter proportions
        splitter.setSizes([350, 450])
        
        layout.addWidget(splitter)
        
        # Size warning
        self.size_warning_label = QLabel("")
        self.size_warning_label.setStyleSheet("color: #fd7e14;")
        layout.addWidget(self.size_warning_label)

        # Navigation bar
        self.nav_bar = TabNavigationBar(show_previous=True, show_next=True)
        self.nav_bar.previous_clicked.connect(self.navigate_previous.emit)
        self.nav_bar.next_clicked.connect(self.navigate_next.emit)
        layout.addWidget(self.nav_bar)

    def _browse_folder(self) -> None:
        """Open folder selection dialog and auto-scan."""
        folder = show_folder_dialog(
            self, "Select Attachments Folder", remember_key="attachments_folder"
        )

        if folder:
            self.folder_input.setText(folder)
            self.folder_input.setToolTip(folder)

            success, error = self.attachment_matcher.set_directory(
                folder,
                self.recursive_check.isChecked()
            )

            if success:
                self.scan_btn.setEnabled(True)
                # Auto-scan immediately after folder selection
                self._scan_folder()
            else:
                show_error(self, "Error", error)
                self.scan_btn.setEnabled(False)
    
    def _scan_folder(self) -> None:
        """
        WHAT:
            Reads the folder shown now in a worker thread.

        WHY CHANGED:
            A folder chosen while another one was being read was never read, and the files of the first one went out
            (G63). Now the first reading is given up, and its end begins the next.

        CALLED BY:
            → self → _browse_folder(), set_folder(), _read_what_is_chosen_now(); the Rescan button

        EDGE CASES HANDLED:
            - A reading is going, of another folder or of the same one → it is given up, and a new one follows it. The
              line and the bar say already that the folder is being read
            - The thread of the reading before is only just ending → waited for, because Qt ends the program when a
              running thread loses its object

        RETURNS:
            None
        """
        # Show progress
        self.progress_bar.setVisible(True)
        self.progress_bar.setRange(0, 0)  # Indeterminate
        self.scan_btn.setEnabled(False)
        self.scan_status_label.setText("Scanning...")

        if self._is_scanning:
            self._scan_worker.give_up()
            return
        self.wait_for_ended_thread()
        self._is_scanning = True

        # Update recursive setting
        self.attachment_matcher.recursive = self.recursive_check.isChecked()

        # Start worker thread
        self._scan_worker = ScanWorker(self.attachment_matcher)
        self._scan_worker.finished.connect(self._on_scan_finished)
        self._scan_worker.error.connect(self._on_scan_error)
        self._scan_worker.start()
    
    @pyqtSlot(int, str)
    def _on_scan_finished(self, count: int, message: str) -> None:
        """
        WHAT:
            The folder has been read: its files are taken over as a whole, and everybody is told.

        WHY CHANGED:
            Until now the files counted one by one while they were being read (G14, G50, G65).

        CALLED BY:
            → Qt, when ScanWorker tells its result

        CALLS:
            → core/attachment_matcher.py → take_over()
            → self → _read_what_is_chosen_now()

        EDGE CASES HANDLED:
            - Another folder has been chosen meanwhile, or none (New Session) → these files count for nothing
            - The client files were switched off meanwhile → Rescan and Generate Report stay grey

        PARAMETERS:
            count (int), message (str): told by the worker; the line for the screen comes from take_over().

        RETURNS:
            None
        """
        if self._scan_worker.is_given_up():
            self._is_scanning = False
            self._read_what_is_chosen_now()
            return
        try:
            count, message = self.attachment_matcher.take_over(self._scan_worker.reading)
        finally:
            self._is_scanning = False  # not before: until then a click on a send button has to wait
        self.progress_bar.setVisible(False)
        self.scan_btn.setEnabled(self.is_dynamic_enabled())
        # Add hint about Rescan button
        self.scan_status_label.setText(f"{message}. Use 'Rescan' to refresh.")
        self.report_btn.setEnabled(self.is_dynamic_enabled() and count > 0)

        # Update match statistics if identifiers available
        if self._identifiers:
            self._update_match_statistics()

        self._on_attachments_changed()
        self.reading_ended.emit()

    @pyqtSlot(str)
    def _on_scan_error(self, error: str) -> None:
        """Handle scan error."""
        self._is_scanning = False
        if self._scan_worker.is_given_up():
            self._read_what_is_chosen_now()
            return
        self.progress_bar.setVisible(False)
        self.scan_btn.setEnabled(self.is_dynamic_enabled())
        self.scan_status_label.setText(f"Error: {error}")
        show_error(self, "Scan Error", error)
        self.reading_ended.emit()

    def _read_what_is_chosen_now(self) -> None:
        """
        WHAT:
            A reading that was given up has ended: the folder chosen meanwhile is read, or nothing when none is chosen.

        WHY ADDED:
            Every change of the folder must end with a reading of the folder that is shown (G63), and after New Session
            no files of the campaign before may arrive (G64).

        CALLED BY:
            → self → _on_scan_finished(), _on_scan_error()

        RETURNS:
            None
        """
        if self.attachment_matcher.directory:
            self._scan_folder()
            return
        self.reading_ended.emit()

    def wait_for_ended_thread(self) -> None:
        """
        WHAT: Waits for the thread of a reading that has told its result and is only ending.
        WHY ADDED: Qt ends the program when a thread that still runs loses its object.
        CALLED BY: _scan_folder(); ui/main_window.py → closeEvent()
        RETURNS: Nothing.
        """
        if self._scan_worker is not None and not self._is_scanning:
            self._scan_worker.wait()

    def is_reading_folder(self) -> bool:
        """
        WHAT: Whether the client folder chosen now has not been read to its end yet.
        CALLED BY: ui/main_window.py → _get_reason_to_wait()
        EDGE CASES HANDLED: no folder is chosen any more (New Session) → False, even while an old reading is ending
        RETURNS: True or False.
        """
        return self._is_scanning and bool(self.attachment_matcher.directory)
    
    def _update_match_statistics(self) -> None:
        """Update match statistics display."""
        if not self._identifiers:
            self.stats_label.setText("")
            self.unmatched_frame.setVisible(False)
            return
        
        stats = self.attachment_matcher.get_match_statistics(self._identifiers)
        
        matched = stats['matched_count']
        total = stats['total_identifiers']
        percent = stats['match_percentage']
        unmatched = stats['unmatched_count']
        
        # Store unmatched list for later
        self._unmatched_identifiers = stats.get('unmatched_identifiers', [])
        
        if unmatched > 0:
            self.stats_label.setText(
                f"<b>{matched}/{total}</b> identifiers matched ({percent:.0f}%) | "
                f"<span style='color: #dc3545;'>{unmatched} unmatched</span>"
            )
            # Show warning frame
            self.unmatched_label.setText(f"{unmatched} identifier(s) have NO matching files")
            self.unmatched_frame.setVisible(True)
        else:
            self.stats_label.setText(
                f"<b>{matched}/{total}</b> identifiers matched ({percent:.0f}%) ✓"
            )
            self.unmatched_frame.setVisible(False)
    
    def _show_unmatched_identifiers(self) -> None:
        """Show list of identifiers with no matching files."""
        if not hasattr(self, '_unmatched_identifiers') or not self._unmatched_identifiers:
            show_info(self, "All Matched", "All identifiers have matching files!")
            return
        
        details = "Identifiers with NO matching files:\n\n"
        for i, identifier in enumerate(self._unmatched_identifiers[:100], 1):  # Limit to 100
            details += f"{i}. {identifier}\n"
        
        if len(self._unmatched_identifiers) > 100:
            details += f"\n... and {len(self._unmatched_identifiers) - 100} more"
        
        QMessageBox.warning(
            self,
            "Unmatched Identifiers",
            details
        )
    
    def _test_matching(self) -> None:
        """Test matching for the entered identifier — all feedback inline."""
        identifier = self.test_input.text().strip()
        if not identifier:
            self.matched_files_list.set_title("Enter an identifier to test")
            return

        if not self.attachment_matcher.total_files:
            self.matched_files_list.set_title("Scan a folder first (Browse… above)")
            return

        matches = self.attachment_matcher.match_identifier(identifier)
        self.matched_files_list.set_matched_files(matches, identifier)

        if not matches:
            self.matched_files_list.set_title(f'No files match "{identifier}"')
    
    def _generate_report(self) -> None:
        """Generate and save match report."""
        if not self._identifiers:
            show_error(self, "Error", "No identifiers available. Load Excel data first.")
            return
        
        save_path = show_save_dialog(
            self,
            "Save Match Report",
            "Excel Files (*.xlsx)",
            default_name="match_report.xlsx",
            remember_key="match_report"
        )
        
        if save_path:
            report = self.attachment_matcher.generate_match_report(
                self._identifiers,
                save_path
            )
            if report.get('saved', True):
                show_info(self, "Report Generated", f"Match report saved to:\n{save_path}")
            else:
                show_error(
                    self,
                    "Report Not Saved",
                    "Could not save the report.\n\n"
                    "If the file is open in Excel, close it and try again."
                )
    
    def _on_attachments_changed(self) -> None:
        """Handle attachment configuration changes."""
        self._update_size_warning()
        self.attachments_changed.emit()

    def _on_toggle_changed(self, state: int) -> None:
        """Handle attachment toggle changes."""
        # Visually indicate disabled sections
        static_enabled = self.enable_static_check.isChecked()
        dynamic_enabled = self.enable_dynamic_check.isChecked()

        # Update static section opacity/enabled state
        self.static_file_list.setEnabled(static_enabled)

        # Update dynamic section controls
        self.folder_input.setEnabled(dynamic_enabled)
        self.browse_btn.setEnabled(dynamic_enabled)
        self.recursive_check.setEnabled(dynamic_enabled)
        self.scan_btn.setEnabled(dynamic_enabled and bool(self.attachment_matcher.directory))
        self.test_input.setEnabled(dynamic_enabled)
        self.test_btn.setEnabled(dynamic_enabled)
        self.report_btn.setEnabled(dynamic_enabled and self.attachment_matcher.total_files > 0)

        self._on_attachments_changed()

    def is_static_enabled(self) -> bool:
        """Check if static attachments are enabled."""
        return self.enable_static_check.isChecked()

    def is_dynamic_enabled(self) -> bool:
        """Check if dynamic attachments are enabled."""
        return self.enable_dynamic_check.isChecked()

    def set_toggles(self, static_enabled: bool, dynamic_enabled: bool) -> None:
        """
        Set toggle states (for session restore).

        Args:
            static_enabled: Whether static attachments are enabled
            dynamic_enabled: Whether dynamic attachments are enabled
        """
        self.enable_static_check.setChecked(static_enabled)
        self.enable_dynamic_check.setChecked(dynamic_enabled)
    
    def _update_size_warning(self) -> None:
        """Update attachment size warning."""
        static_size = self.static_file_list.get_total_size()
        
        if static_size > config.MAX_ATTACHMENT_SIZE_BYTES:
            self.size_warning_label.setText(
                f"⚠ Static attachments ({format_bytes(static_size)}) exceed "
                f"{config.MAX_ATTACHMENT_SIZE_MB}MB limit!"
            )
        elif static_size > config.MAX_ATTACHMENT_SIZE_BYTES * 0.8:
            self.size_warning_label.setText(
                f"⚠ Static attachments ({format_bytes(static_size)}) approaching "
                f"{config.MAX_ATTACHMENT_SIZE_MB}MB limit"
            )
        else:
            self.size_warning_label.setText("")
    
    def set_identifiers(self, identifiers: List[str]) -> None:
        """
        Set identifiers for matching statistics.
        
        Args:
            identifiers: List of identifier values from Excel
        """
        self._identifiers = [str(i).strip() for i in identifiers if i]
        
        if self.attachment_matcher.total_files > 0:
            self._update_match_statistics()
    
    def get_static_attachments(self) -> List[str]:
        """Get list of static attachment paths."""
        return self.static_file_list.get_files()
    
    def set_static_attachments(self, files: List[str]) -> None:
        """Set static attachment files."""
        self.static_file_list.set_files(files)
    
    def get_attachment_folder(self) -> Optional[str]:
        """Get the attachment folder path."""
        return self.attachment_matcher.directory
    
    def get_attachment_matcher(self) -> AttachmentMatcher:
        """Get the attachment matcher instance."""
        return self.attachment_matcher
    
    def is_recursive(self) -> bool:
        """Check if recursive scanning is enabled."""
        return self.recursive_check.isChecked()
    
    def reset(self) -> None:
        """Clear all attachment state (New Session)."""
        self.static_file_list.clear()
        self.matched_files_list.clear()
        if self._is_scanning:
            self._scan_worker.give_up()
            self.progress_bar.setVisible(False)
        self.attachment_matcher.clear()
        self._identifiers = []

        self.folder_input.clear()
        self.folder_input.setToolTip("")
        self.recursive_check.blockSignals(True)
        self.recursive_check.setChecked(False)
        self.recursive_check.blockSignals(False)
        self.scan_btn.setEnabled(False)
        self.scan_status_label.setText("No folder selected")
        self.stats_label.setText("")
        self.test_input.clear()

    def set_folder(self, folder: str, recursive: bool = False) -> bool:
        """
        Set the attachment folder (for session restore).
        
        Args:
            folder: Folder path
            recursive: Whether to scan recursively
            
        Returns:
            True if successful
        """
        import os
        if not os.path.exists(folder):
            return False
        
        self.folder_input.setText(folder)
        self.recursive_check.setChecked(recursive)
        
        success, _ = self.attachment_matcher.set_directory(folder, recursive)
        if success:
            self.scan_btn.setEnabled(True)
            self._scan_folder()
            return True
        return False
