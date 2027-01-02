"""
Advanced Email Tool - Send Tab
==============================
Tab for executing the email send operation with progress tracking.
"""

from typing import Callable, Optional, List, Dict, Any
from PyQt5.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QGroupBox,
    QPushButton, QLabel, QComboBox, QCheckBox,
    QMessageBox, QSpinBox
)
from PyQt5.QtCore import Qt, pyqtSignal, QThread, pyqtSlot

from ui.components.progress_log import ProgressLog
from ui.components.dialogs import show_error, show_info, show_warning, show_question
from ui.components.tab_navigation import TabNavigationBar
from ui import send_texts
import time

from core.outlook_sender import OutlookSender, detect_new_outlook


def format_eta(elapsed_seconds: float, done: int, total: int) -> str:
    """Human-readable time remaining, from progress so far ('' if unknown)."""
    if done <= 0 or done >= total or elapsed_seconds <= 0:
        return ""

    remaining = elapsed_seconds / done * (total - done)
    if remaining < 90:
        return f"about {int(round(remaining))}s left"
    return f"about {int(round(remaining / 60))} min left"
from core.email_builder import EmailBuilder, Email
from data.checkpoint import CheckpointManager
from utils import get_logger

import config


class SendWorker(QThread):
    """Background worker for sending emails."""

    progress = pyqtSignal(int, int, str, bool, str)  # current, total, email, success, message
    sending = pyqtSignal(int, int, str)  # current, total, recipient (in flight)
    finished = pyqtSignal(dict)  # results summary
    error = pyqtSignal(str)

    def __init__(
        self,
        sender: OutlookSender,
        emails: List[Email],
        checkpoint: CheckpointManager,
        interval: float,
        display_only: bool = False
    ):
        super().__init__()
        self.sender = sender
        self.emails = emails
        self.checkpoint = checkpoint
        self.interval = interval
        self.display_only = display_only
        self._cancelled = False
        # Whose email Outlook has been handed and has not answered for; None between two emails. Set in the worker's own
        # thread and read by the window: a signal would come a moment later
        self.address_in_hand: Optional[str] = None

    def run(self):
        try:
            def progress_callback(current, total, email, success, message):
                to_str = "; ".join(email.to) if email.to else "Unknown"
                # Outlook has answered; what follows only notes that down
                self.address_in_hand = None
                self.progress.emit(current, total, to_str, success, message)

                # A run in Preview mode sends nothing, so nothing is recorded as sent (C16)
                if self.display_only:
                    return

                # Record in checkpoint
                if success:
                    self.checkpoint.record_success(email.row_index, to_str)
                else:
                    self.checkpoint.record_failure(email.row_index, to_str, message)

            def before_send(current, total, email):
                to_str = "; ".join(email.to) if email.to else "Unknown"
                self.address_in_hand = to_str
                self.sending.emit(current, total, to_str)

            def cancel_check():
                return self._cancelled

            results = self.sender.send_emails_batch(
                self.emails,
                display_only=self.display_only,
                interval=self.interval,
                progress_callback=progress_callback,
                cancel_check=cancel_check,
                before_send_callback=before_send
            )

            self.finished.emit(results)

        except Exception as e:
            self.address_in_hand = None  # whatever Outlook did with that email, it does nothing with it any more
            self.error.emit(str(e))

    def cancel(self):
        self._cancelled = True


class OutlookInitWorker(QThread):
    """Connects to Outlook off the UI thread so startup never freezes."""

    done = pyqtSignal(bool, str, bool)  # success, error, new_outlook_detected

    def __init__(self, sender: OutlookSender):
        super().__init__()
        self.sender = sender

    def run(self):
        try:
            import pythoncom
            pythoncom.CoInitialize()
        except Exception:
            pass

        try:
            ok, error = self.sender.initialize()
        except Exception as e:
            ok, error = False, str(e)

        new_outlook = False
        if not ok:
            try:
                new_outlook = detect_new_outlook()
            except Exception:
                pass

        self.done.emit(ok, error, new_outlook)


class TestSendWorker(QThread):
    """Background worker for the single test email — keeps the UI responsive."""

    finished_with_result = pyqtSignal(bool, str, str)  # success, message, recipient

    def __init__(self, sender: OutlookSender, email: Email):
        super().__init__()
        self.sender = sender
        self.email = email

    def run(self):
        try:
            success, message = self.sender.send_email(self.email)
        except Exception as e:
            success, message = False, str(e)

        recipient = self.email.to[0] if self.email.to else ""
        self.finished_with_result.emit(success, message, recipient)


class TabSend(QWidget):
    """
    Email sending tab.
    
    Features:
    - Outlook account selection
    - Send interval configuration
    - Preview mode (display only)
    - Real-time progress log
    - Pause/resume/cancel
    - Checkpoint recovery
    """
    
    # Signals
    send_started = pyqtSignal()
    run_ended = pyqtSignal()  # no email goes out any more; the box about it comes after this
    run_told = pyqtSignal()  # that box, if there was one, has been closed
    send_completed = pyqtSignal(dict)  # results
    navigate_previous = pyqtSignal()
    navigate_next = pyqtSignal()
    
    def __init__(self, parent=None):
        """Initialize the Send tab."""
        super().__init__(parent)
        
        self.logger = get_logger()
        self.outlook_sender = OutlookSender()
        self.checkpoint_manager = CheckpointManager()
        self._email_builder: Optional[EmailBuilder] = None
        self._emails: List[Email] = []
        self._send_worker: Optional[SendWorker] = None
        self._test_worker: Optional[TestSendWorker] = None
        self._init_worker: Optional[OutlookInitWorker] = None
        # What is going on; _update_buttons() is the one place that turns it into buttons
        self._is_sending = False
        self._is_cancelled = False  # the run that is going; its email in hand is still being finished
        self._is_testing = False  # a test email is going out
        self._is_connecting = False
        self._is_connected = False
        self._is_preview_run = False  # the newest run only opens its emails
        self._begun_with = send_texts.BUTTON_START  # the button of the newest run, as a message names it
        # Whether Resume and Retry were shown before a run in Preview mode, which leaves both as they were
        self._shown_before_preview = (False, False)
        # Row → address of the clients behind Retry Failed: their email failed in the last real run, which is the run
        # together with the Resumes that went on with it, and they have none since
        self._failed_clients: Dict[int, str] = {}
        # The run these clients belong to. Of a run from before the app was closed only its record knows them
        self._run_of_failed_clients: Optional[str] = None
        # How many emails of the run that is going have gone out (or were opened), and how many have failed
        self._done_count = 0
        self._failed_count = 0
        # What only the main window can do; see connect_to_window()
        self._put_emails_together: Optional[Callable[[], List[Email]]] = None
        self._get_reason_to_wait: Callable[[], str] = lambda: ""
        self._take_session: Callable[[], Callable[[], bool]] = lambda: lambda: True

        self._setup_ui()

        # Outlook connection is deferred: main.py calls start_outlook_init()
        # after the window is shown, so startup never blocks on COM
        self._update_buttons()
        self.online_label.setText("Not connected")
        self.online_label.setStyleSheet("color: gray;")
    
    def _setup_ui(self) -> None:
        """Set up the user interface."""
        layout = QVBoxLayout(self)
        
        # Configuration section
        config_group = QGroupBox("Send Configuration")
        config_layout = QVBoxLayout(config_group)
        
        # Account selection
        account_layout = QHBoxLayout()
        
        account_label = QLabel("Send from:")
        account_layout.addWidget(account_label)
        
        self.account_combo = QComboBox()
        self.account_combo.setMinimumWidth(300)
        account_layout.addWidget(self.account_combo)
        
        self.refresh_accounts_btn = QPushButton("Refresh")
        self.refresh_accounts_btn.clicked.connect(self._refresh_accounts)
        account_layout.addWidget(self.refresh_accounts_btn)
        
        account_layout.addStretch()
        
        config_layout.addLayout(account_layout)
        
        # Options row
        options_layout = QHBoxLayout()
        
        interval_label = QLabel("Delay between emails:")
        interval_label.setToolTip("Wait time between sending each email")
        options_layout.addWidget(interval_label)
        
        self.interval_spin = QSpinBox()
        self.interval_spin.setRange(1, 30)
        self.interval_spin.setValue(int(config.SEND_INTERVAL))
        self.interval_spin.setSuffix(" seconds")
        self.interval_spin.setToolTip(
            "Delay between sending emails.\n"
            "Helps avoid triggering spam filters.\n"
            "Recommended: 2-5 seconds."
        )
        options_layout.addWidget(self.interval_spin)
        
        options_layout.addSpacing(20)
        
        self.preview_check = QCheckBox("Preview mode (display in Outlook, don't send)")
        self.preview_check.setToolTip(
            "Opens each email in Outlook for review.\n"
            "You can then send manually or close.\n"
            "Useful for testing before bulk send."
        )
        options_layout.addWidget(self.preview_check)
        
        options_layout.addStretch()
        
        config_layout.addLayout(options_layout)
        
        layout.addWidget(config_group)
        
        # Pre-Send Summary section
        summary_group = QGroupBox("Pre-Send Summary")
        summary_layout = QVBoxLayout(summary_group)
        
        # Summary stats
        stats_layout = QHBoxLayout()
        
        self.summary_recipients = QLabel("Recipients: 0")
        self.summary_recipients.setStyleSheet("font-weight: bold;")
        stats_layout.addWidget(self.summary_recipients)
        
        stats_layout.addSpacing(30)
        
        self.summary_attachments = QLabel("With attachments: 0")
        stats_layout.addWidget(self.summary_attachments)
        
        stats_layout.addSpacing(30)
        
        self.summary_no_attachments = QLabel("")
        self.summary_no_attachments.setStyleSheet("color: #856404;")
        stats_layout.addWidget(self.summary_no_attachments)
        
        stats_layout.addStretch()
        
        summary_layout.addLayout(stats_layout)
        
        # Warning section
        self.warning_frame = QWidget()
        warning_layout = QHBoxLayout(self.warning_frame)
        warning_layout.setContentsMargins(0, 5, 0, 5)
        
        self.warning_icon = QLabel("⚠")
        self.warning_icon.setStyleSheet("color: #dc3545; font-size: 16px;")
        warning_layout.addWidget(self.warning_icon)
        
        self.warning_label = QLabel("")
        self.warning_label.setStyleSheet("color: #dc3545;")
        warning_layout.addWidget(self.warning_label)
        
        self.view_warnings_btn = QPushButton("View List")
        self.view_warnings_btn.setFixedWidth(80)
        self.view_warnings_btn.clicked.connect(self._show_warning_details)
        warning_layout.addWidget(self.view_warnings_btn)
        
        warning_layout.addStretch()
        
        self.warning_frame.setVisible(False)
        summary_layout.addWidget(self.warning_frame)
        
        # Test send button
        test_layout = QHBoxLayout()
        
        self.test_btn = QPushButton("📧 Send Test Email First")
        self.test_btn.setToolTip("Send first email to yourself for verification")
        self.test_btn.clicked.connect(self._send_test_email)
        test_layout.addWidget(self.test_btn)
        
        test_layout.addStretch()
        
        summary_layout.addLayout(test_layout)
        
        layout.addWidget(summary_group)
        
        # Status section
        status_layout = QHBoxLayout()
        
        self.status_label = QLabel("Ready")
        self.status_label.setStyleSheet("font-weight: bold; font-size: 12px;")
        status_layout.addWidget(self.status_label)
        
        status_layout.addStretch()
        
        self.online_label = QLabel("")
        status_layout.addWidget(self.online_label)
        
        layout.addLayout(status_layout)
        
        # Progress log
        log_group = QGroupBox("Progress")
        log_layout = QVBoxLayout(log_group)
        
        self.progress_log = ProgressLog()
        log_layout.addWidget(self.progress_log)
        
        layout.addWidget(log_group, stretch=1)
        
        # Control buttons
        controls_layout = QHBoxLayout()
        
        self.start_btn = QPushButton("▶ Start Sending")
        self.start_btn.setStyleSheet("font-weight: bold; padding: 10px 20px;")
        self.start_btn.clicked.connect(self._start_sending)
        controls_layout.addWidget(self.start_btn)
        
        self.cancel_btn = QPushButton("⬛ Cancel")
        self.cancel_btn.clicked.connect(self._cancel_sending)
        controls_layout.addWidget(self.cancel_btn)
        
        controls_layout.addStretch()
        
        self.retry_btn = QPushButton()
        self.retry_btn.setToolTip("Send again only to the recipients that failed")
        self.retry_btn.clicked.connect(self._retry_failed)
        self.retry_btn.setVisible(False)
        controls_layout.addWidget(self.retry_btn)

        self.resume_btn = QPushButton("Resume Previous")
        self.resume_btn.clicked.connect(self._resume_sending)
        self.resume_btn.setVisible(False)
        controls_layout.addWidget(self.resume_btn)

        layout.addLayout(controls_layout)

        # Navigation bar (last tab - no Next button)
        self.nav_bar = TabNavigationBar(show_previous=True, show_next=False)
        self.nav_bar.previous_clicked.connect(self.navigate_previous.emit)
        layout.addWidget(self.nav_bar)

    def start_outlook_init(self) -> None:
        """Connect to Outlook in a worker thread (called after window show)."""
        if self.outlook_sender.is_initialized():
            return
        if self._is_connecting:
            return

        self.wait_for_ended_threads()
        self.online_label.setText("⏳ Connecting to Outlook…")
        self.online_label.setStyleSheet("color: gray;")
        self._is_connecting = True
        self._update_buttons()

        self._init_worker = OutlookInitWorker(self.outlook_sender)
        self._init_worker.done.connect(self._on_outlook_init_done)
        self._init_worker.start()

    @pyqtSlot(bool, str, bool)
    def _on_outlook_init_done(self, success: bool, error: str, new_outlook: bool) -> None:
        """Handle Outlook connection result on the UI thread."""
        self._is_connecting = False
        self._is_connected = success
        self._update_buttons()
        if success:
            self._populate_accounts()
            self._update_online_status()
            self.progress_log.log_success("Outlook connected")
        else:
            self.progress_log.log_error(f"Outlook not available: {error}")
            self.online_label.setText("⚠ Outlook not available — click Refresh to retry")
            self.online_label.setStyleSheet("color: #dc3545;")

            if new_outlook:
                show_warning(
                    self,
                    "New Outlook Detected",
                    "This app requires Outlook Classic — New Outlook cannot "
                    "be automated.\n\n"
                    "To switch back:\n"
                    "1. Open Outlook\n"
                    "2. Go to Settings (gear icon)\n"
                    "3. Toggle OFF 'New Outlook'\n\n"
                    "Then click Refresh on the Send tab to reconnect."
                )

    def connect_to_window(
        self,
        put_emails_together: Callable[[], List[Email]],
        get_reason_to_wait: Callable[[], str],
        take_session: Callable[[], Callable[[], bool]]
    ) -> None:
        """
        WHAT:
            Gives this tab the three things only the main window can do, because they need the other tabs.

        WHY ADDED:
            A click here must send what is on the screen at that moment (C31), may have to wait for a file that is still
            being read (Q30), and saves the session first (C33).

        CALLED BY:
            → ui/main_window.py → _connect_signals()

        EDGE CASES HANDLED:
            - Never called (this tab alone, in a test) → the emails of set_emails() are used, nothing waits, and there
              is no session to save

        PARAMETERS:
            put_emails_together: gives the emails from the list, ticks, letter and files on the screen now.
            get_reason_to_wait: gives the message why nothing can be sent now, or "".
            take_session: takes the session as it stands now, and gives the function that saves exactly that; this one
                gives False when the save failed.

        RETURNS:
            None
        """
        self._put_emails_together = put_emails_together
        self._get_reason_to_wait = get_reason_to_wait
        self._take_session = take_session

    def _update_buttons(self) -> None:
        """
        WHAT:
            The one place that says which button can be clicked now. Only one thing goes out at a time (C30).

        WHY ADDED:
            Each button was switched at many places. Resume and Retry could be clicked before Outlook was connected
            (G46) and during a run (G43), the test email and Refresh during a run (G40, G103), and Start during a test
            email (G206).

        CALLED BY:
            → self → after every change of what is going on

        EDGE CASES HANDLED:
            - Cancelled, and the email in hand is still being finished → nothing can be clicked, Cancel neither

        RETURNS:
            None
        """
        is_free = not self._is_sending and not self._is_testing
        can_send = is_free and self._is_connected and not self._is_connecting
        for button in (self.start_btn, self.resume_btn, self.retry_btn):
            button.setEnabled(can_send)
        for button in (self.test_btn, self.refresh_accounts_btn):
            button.setEnabled(is_free)
        self.cancel_btn.setEnabled(self._is_sending and not self._is_cancelled)

    def _refresh_accounts(self) -> None:
        """Refresh accounts — doubles as reconnect if Outlook wasn't available."""
        if not self.outlook_sender.is_initialized():
            self.start_outlook_init()
            return

        self.outlook_sender.refresh_accounts()
        self._populate_accounts()

    def _populate_accounts(self) -> None:
        """Fill the account dropdown from the sender's account list."""
        self.account_combo.clear()

        accounts = self.outlook_sender.get_accounts()
        for account in accounts:
            self.account_combo.addItem(
                f"{account.email} ({account.name})",
                account.email
            )

        if not accounts:
            self.account_combo.addItem("No accounts found")
    
    def _update_online_status(self) -> None:
        """Update Outlook online status."""
        is_online, status = self.outlook_sender.is_online()
        
        if is_online:
            self.online_label.setText("✓ Online")
            self.online_label.setStyleSheet("color: #28a745;")
        else:
            self.online_label.setText(f"⚠ {status}")
            self.online_label.setStyleSheet("color: #fd7e14;")
    
    def set_email_builder(self, builder: EmailBuilder) -> None:
        """Set the email builder."""
        self._email_builder = builder
    
    def set_emails(self, emails: List[Email]) -> None:
        """
        Set emails to send.
        
        Args:
            emails: List of Email objects
        """
        self._emails = emails
        if not self._is_testing:  # while a test email is going out, the line says that
            self._show_what_is_ready()

        # Update pre-send summary
        self._update_summary()

        # After an error in the middle of a run both buttons come back here
        self._show_retry_button()

        # Check for incomplete session
        if self.checkpoint_manager.has_incomplete_session():
            info = self.checkpoint_manager.get_incomplete_session_info()
            if info:
                self.resume_btn.setVisible(True)
                self.progress_log.log_warning(
                    f"Found incomplete session: {info['completed_count']}/{info['total_recipients']} sent"
                )

    def _show_what_is_ready(self) -> None:
        """
        WHAT: The status line while nothing goes out: how many emails are ready, or what is still being read.
        CALLED BY: set_emails(), _on_test_send_done()
        RETURNS: Nothing.
        """
        reason = self._get_reason_to_wait()
        self.status_label.setText(
            send_texts.keep_first_sentence(reason) if reason else f"Ready: {len(self._emails)} emails to send"
        )

    def _prepare_click(self) -> Optional[Callable[[], bool]]:
        """
        WHAT:
            What each of the four send buttons does first: looks whether something can go out now, puts the emails
            together from what is on the screen, and takes the session as it stands with them.

        WHY ADDED:
            The emails were put together when the tab was opened, and the buttons acted on them later: an earlier
            campaign could go out (G47, G48), or emails without the clients' files (G65).

        CALLED BY:
            → self → _start_sending(), _resume_sending(), _retry_failed(), _send_test_email()

        EDGE CASES HANDLED:
            - Something goes out already → nothing happens (the button is greyed out; this is the second lock)
            - The list or the client folder is still being read → a box says so, and nothing else happens

        RETURNS:
            Callable[[], bool] | None: saves the session of this click, see connect_to_window(); None when the click may
            not go on.
        """
        if self._is_sending or self._is_testing:
            return None
        reason = self._get_reason_to_wait()
        if reason:
            show_info(self, send_texts.TITLE_PLEASE_WAIT, reason)
            return None
        if self._put_emails_together is not None:
            self._emails = self._put_emails_together()
            self._update_summary()
        return self._take_session()

    def _save_session_first(self, save_session: Callable[[], bool]) -> bool:
        """
        WHAT:
            Saves the session as a run starts: as it was at the click, like the emails of the run. When that fails, the
            run does not start, and a box says why (C33, Q33).

        WHY ADDED:
            After a crash the app brought back an older campaign, and Resume went on with that (G70).

        CALLED BY:
            → self → _start_sending(), _resume_sending(), _retry_failed(), after the person's Yes

        EDGE CASES HANDLED:
            - Something else has begun to go out while the question stood open → this run does not start (the question
              blocks the window, so nobody can bring that about by hand; this is the second lock)

        PARAMETERS:
            save_session (Callable): of this very click, from _prepare_click().

        RETURNS:
            bool: whether the run may start.
        """
        if self._is_sending or self._is_testing:
            return False
        if save_session():
            return True
        show_error(self, send_texts.TITLE_NOT_STARTED, send_texts.SESSION_NOT_SAVED)
        return False

    def _update_summary(self) -> None:
        """Update the pre-send summary display."""
        if not self._emails:
            self.summary_recipients.setText("Recipients: 0")
            self.summary_attachments.setText("With attachments: 0")
            self.summary_no_attachments.setText("")
            self.warning_frame.setVisible(False)
            return
        
        total = len(self._emails)
        with_attachments = sum(1 for e in self._emails if e.attachments)
        without_attachments = total - with_attachments
        
        self.summary_recipients.setText(f"Recipients: {total}")
        self.summary_attachments.setText(f"With attachments: {with_attachments}")
        
        # Show warning for emails without attachments
        self._no_attachment_emails = [e for e in self._emails if not e.attachments]
        
        if without_attachments > 0:
            self.summary_no_attachments.setText(f"⚠ {without_attachments} without attachments")
            self.warning_label.setText(f"{without_attachments} recipient(s) have no attachments")
            self.warning_frame.setVisible(True)
        else:
            self.summary_no_attachments.setText("✓ All have attachments")
            self.summary_no_attachments.setStyleSheet("color: #28a745;")
            self.warning_frame.setVisible(False)
    
    def _show_warning_details(self) -> None:
        """Show details about warnings (emails without attachments)."""
        if not hasattr(self, '_no_attachment_emails') or not self._no_attachment_emails:
            return
        
        details = "Recipients without attachments:\n\n"
        for i, email in enumerate(self._no_attachment_emails[:50], 1):  # Limit to 50
            to_str = email.to[0] if email.to else "Unknown"
            details += f"{i}. {to_str}\n"
        
        if len(self._no_attachment_emails) > 50:
            details += f"\n... and {len(self._no_attachment_emails) - 50} more"
        
        QMessageBox.information(
            self,
            "Recipients Without Attachments",
            details
        )
    
    def _send_test_email(self) -> None:
        """Send a test email (first email to logged-in user), put together at this click (C31)."""
        if self._prepare_click() is None:
            return

        # The email of this click, whatever happens while the question stands open
        first_email = self._emails[0] if self._emails else None
        if first_email is None:
            show_error(self, "Error", "No emails to test.")
            return

        # Apply the account chosen in the dropdown — the test must verify
        # the same sender identity the real send will use
        account_email = self.account_combo.currentData()
        if account_email:
            self.outlook_sender.select_account(account_email)

        # Get the logged-in user's email
        account = self.outlook_sender.get_selected_account()
        if not account:
            show_error(self, "Error", "No Outlook account selected.")
            return

        my_email = account.email

        # Confirm
        reply = QMessageBox.question(
            self,
            "Send Test Email",
            f"This will send the FIRST email to yourself:\n\n"
            f"To: {my_email}\n"
            f"Subject: [TEST] {first_email.subject[:50]}...\n\n"
            f"Continue?",
            QMessageBox.Yes | QMessageBox.No
        )

        if reply != QMessageBox.Yes or self._is_sending or self._is_testing:
            return

        # Create test email (copy of first email, sent to self)
        from copy import deepcopy
        test_email = deepcopy(first_email)
        test_email.to = [my_email]
        test_email.cc = []
        test_email.bcc = []
        test_email.subject = f"[TEST] {test_email.subject}"

        # Send in the background so the window stays responsive
        self.wait_for_ended_threads()
        self._is_testing = True
        self._update_buttons()
        self.status_label.setText("Sending test email...")

        self._test_worker = TestSendWorker(self.outlook_sender, test_email)
        self._test_worker.finished_with_result.connect(self._on_test_send_done)
        self._test_worker.start()

    @pyqtSlot(bool, str, str)
    def _on_test_send_done(self, success: bool, message: str, recipient: str) -> None:
        """Handle test send completion."""
        self._is_testing = False
        self._update_buttons()
        self._show_what_is_ready()

        if success:
            show_info(self, "Test Sent", f"Test email sent to {recipient}\n\nCheck your inbox!")
            self.progress_log.log_success(f"Test email sent to {recipient}")
        else:
            self.progress_log.log_error(f"Test email failed: {message}")
            show_error(self, "Test Failed", f"Could not send test email:\n{message}")
    
    def _start_sending(self) -> None:
        """
        WHAT:
            Start Sending: the emails are put together at this click, the person is asked, the session is saved, and the
            run begins. In Preview mode it only opens the emails and records nothing.

        WHY CHANGED:
            An earlier campaign could go out (G48), a run in Preview mode counted as sent (G3), and after a crash an
            older campaign came back (G70).

        CALLED BY:
            → the Start Sending button

        CALLS:
            → self → _prepare_click(), _save_session_first(), _launch_send()
            → data/checkpoint.py → start_session(), for a real run

        EDGE CASES HANDLED:
            - Nobody is ticked → "No emails to send."
            - No → nothing has changed, and nothing was saved
            - The session cannot be saved → the run does not start

        RETURNS:
            None
        """
        save_session = self._prepare_click()
        if save_session is None:
            return

        # The emails of this click, whatever happens while the question stands open
        emails = self._emails
        if not emails:
            show_error(self, "Error", "No emails to send.")
            return

        # Confirm
        preview_mode = self.preview_check.isChecked()
        action = "display" if preview_mode else "send"
        question = (
            send_texts.ask_to_open(len(emails)) if preview_mode
            else f"Are you sure you want to send {len(emails)} emails?"
        )

        reply = QMessageBox.question(
            self,
            f"Confirm {action.title()}",
            question,
            QMessageBox.Yes | QMessageBox.No
        )

        if reply != QMessageBox.Yes or not self._save_session_first(save_session):
            return

        # Select account
        account_email = self.account_combo.currentData()
        if account_email:
            self.outlook_sender.select_account(account_email)

        # A run in Preview mode leaves the record of a real one alone (C16)
        self._begun_with = send_texts.BUTTON_START
        self._is_preview_run = preview_mode
        if not preview_mode:
            self._open_record(emails, account_email)

        self._launch_send(emails)

    def _open_record(self, emails: List[Email], account_email: Optional[str]) -> None:
        """
        WHAT:
            A new real run begins: its record is opened, with the row of each client it goes to. So Resume finds its
            emails by row even when only some clients were ticked.

        WHY ADDED:
            Start Sending and Retry Failed did the same in two places. Whoever failed in the run before is no longer
            behind Retry Failed from here on (as before; sub-phase 1.2 will remember them).

        CALLED BY:
            → self → _start_sending(), _retry_failed()

        CALLS:
            → data/checkpoint.py → start_session()

        PARAMETERS:
            emails (list[Email]): of this run.
            account_email (str | None): the mailbox chosen in "Send from".

        RETURNS:
            None
        """
        self.checkpoint_manager.start_session(
            [e.row_index for e in emails],
            sending_account=account_email or ""
        )
        self._failed_clients = {}
        self._run_of_failed_clients = self.checkpoint_manager.session_id

    def _launch_send(self, emails: List[Email]) -> None:
        """
        Start the send worker for the given emails (checkpoint already set up).

        _is_preview_run is set by the three callers, from the tick as it was when they asked: a question that said
        "Nothing is sent" must never be followed by a run that sends.
        """
        preview_mode = self._is_preview_run
        self.wait_for_ended_threads()

        # Update UI
        self._is_sending = True
        self._is_cancelled = False
        self._done_count = self._failed_count = 0
        self._shown_before_preview = (not self.resume_btn.isHidden(), not self.retry_btn.isHidden())
        self._send_started_at = time.monotonic()
        self._update_buttons()
        self.account_combo.setEnabled(False)
        self.interval_spin.setEnabled(False)
        self.preview_check.setEnabled(False)
        self.retry_btn.setVisible(False)
        self.resume_btn.setVisible(False)

        self.progress_log.clear()
        self.progress_log.start_operation(
            f"{'Displaying' if preview_mode else 'Sending'} emails",
            len(emails)
        )

        # Start worker
        self._send_worker = SendWorker(
            self.outlook_sender,
            emails,
            self.checkpoint_manager,
            self.interval_spin.value(),
            preview_mode
        )
        self._send_worker.progress.connect(self._on_progress)
        self._send_worker.sending.connect(self._on_sending)
        self._send_worker.finished.connect(self._on_finished)
        self._send_worker.error.connect(self._on_error)
        self.send_started.emit()  # whoever hears it finds the worker of this run, not that of the one before
        self._send_worker.start()

    def _cancel_sending(self) -> None:
        """
        Cancel the send operation immediately.

        No confirmation dialog: every second spent reading one is another
        email going out, and a cancelled run is fully resumable.
        """
        if self._send_worker and not self._is_cancelled:
            self._send_worker.cancel()
            self._is_cancelled = True
            self._update_buttons()
            self.progress_log.log_warning(send_texts.describe_cancelling(self._is_preview_run))
    
    def _resume_sending(self) -> None:
        """
        WHAT:
            Resume Previous: asks, and then goes on with the run on record: its clients that have not been tried yet.
            In Preview mode it only opens their emails, and the record stays as it is.

        WHY CHANGED:
            It sent at once, without a question (G2), and with the emails of an earlier visit to this tab (G48).

        CALLED BY:
            → the Resume Previous button

        CALLS:
            → self → _prepare_click(), _save_session_first(), _launch_send()
            → data/checkpoint.py → get_incomplete_session_info(), get_remaining_indices(), and resume_session() only
              after the person's Yes: until then the record is only read

        EDGE CASES HANDLED:
            - There is no unfinished run any more, or its file cannot be read just now → "Resume Failed", with the reason.
              The file is read four times, and each of them may fail: another program can hold it for a moment
            - The run has gone on elsewhere while the question stood open → nothing is sent; the next click asks anew
            - None of the waiting clients is ticked in the list on the screen → "Resume Failed", as before
            - Some of them are not → the question says so
            - No → neither the record nor a button has changed
            - Clients whose email had failed before → they stay behind Retry Failed, for it is still the same run. After
              a restart only the record knows them. Those who were left with a Yes for another list do not come back

        RETURNS:
            None
        """
        save_session = self._prepare_click()
        if save_session is None:
            return

        # The emails of this click, whatever happens while the question stands open
        emails = self._emails
        unfinished = self.checkpoint_manager.get_incomplete_session_info()
        if unfinished is None:
            show_error(self, "Resume Failed", self._say_why_nothing_can_be_resumed())
            return

        # Send only the rows the checkpoint says are still pending,
        # without starting a new checkpoint session
        remaining_set = set(self.checkpoint_manager.get_remaining_indices())
        if not remaining_set and unfinished['remaining_count'] > 0:
            show_error(self, "Resume Failed", send_texts.RUN_CANNOT_BE_READ)
            return
        resume_emails = [e for e in emails if e.row_index in remaining_set]

        if not resume_emails:
            show_error(
                self,
                "Resume Failed",
                "The remaining recipients are not in the current email list.\n\n"
                "Reload the same Excel file and select the same recipients, "
                "then try Resume again."
            )
            return

        preview_mode = self.preview_check.isChecked()
        if preview_mode:
            question = send_texts.ask_to_open(len(resume_emails), send_texts.STILL_WAITING)
        else:
            question = send_texts.ask_to_resume(
                [self._get_address(email) for email in resume_emails],
                waiting_count=len(remaining_set),
                sent_count=unfinished['completed_count'],
                planned_count=unfinished['total_recipients'],
                started_at=unfinished['started_at']
            )
        if not show_question(self, send_texts.TITLE_CONFIRM_RESUME, question):
            return
        if not self._save_session_first(save_session):
            return

        account_email = self.account_combo.currentData()
        if account_email:
            self.outlook_sender.select_account(account_email)

        if not preview_mode:
            success, msg, remaining = self.checkpoint_manager.resume_session()
            is_the_same_run = self.checkpoint_manager.session_id == unfinished['session_id']
            if not success or not is_the_same_run or set(remaining) != remaining_set:
                self.checkpoint_manager.suspend_session()
                show_error(self, "Resume Failed", self._say_why_nothing_can_be_resumed())
                return
            if self._run_of_failed_clients != self.checkpoint_manager.session_id:
                self._failed_clients = self._find_failed_clients(emails)
                self._run_of_failed_clients = self.checkpoint_manager.session_id
            self.progress_log.log_info(msg)
        self._begun_with = send_texts.BUTTON_RESUME
        self._is_preview_run = preview_mode
        self._launch_send(resume_emails)

    def _say_why_nothing_can_be_resumed(self) -> str:
        """
        WHAT:
            Why a click on Resume Previous has found no unfinished run. It only looks, and changes nothing.

        WHY ADDED:
            resume_session() was asked for the reason. When another program had held the file for a moment only, that
            second look could read it: the run was taken up without anybody's Yes, and the clients whose email had
            failed before were forgotten afterwards.

        CALLED BY:
            → self → _resume_sending()

        RETURNS:
            str: the message for the box.
        """
        if not self.checkpoint_manager.checkpoint_file.exists():
            return "No checkpoint found"
        # One look for both questions. Nothing can be read from it, or the unfinished run is there now: then an earlier look
        # has failed, or the run has gone on elsewhere
        record = self.checkpoint_manager._load_checkpoint()
        if record is None or record.get('status') == 'in_progress':
            return send_texts.RUN_CANNOT_BE_READ
        return "No incomplete session to resume"

    def _find_failed_clients(self, emails: List[Email]) -> Dict[int, str]:
        """
        WHAT: Row → address of those of these emails that the record of the run holds as failed.
        CALLED BY: _resume_sending(), _close_record()
        RETURNS: dict[int, str]
        """
        failed_rows = set(self.checkpoint_manager.failed)
        return {e.row_index: self._get_address(e) for e in emails if e.row_index in failed_rows}

    @staticmethod
    def _get_address(email: Email) -> str:
        """WHAT: The To line of an email; "" when it has none. CALLED BY: self. RETURNS: str."""
        return "; ".join(email.to)
    
    @pyqtSlot(int, int, str)
    def _on_sending(self, current: int, total: int, recipient: str) -> None:
        """Show the in-flight recipient while the send happens."""
        if self._is_preview_run:
            self.status_label.setText(send_texts.describe_email_being_opened(recipient, current, total))
            return
        self.status_label.setText(f"Sending to {recipient} ({current}/{total})…")

    @pyqtSlot(int, int, str, bool, str)
    def _on_progress(self, current: int, total: int, email: str, success: bool, message: str) -> None:
        """Handle progress updates."""
        self.progress_log.set_progress(current, total)
        if success:
            self._done_count += 1
        else:
            self._failed_count += 1

        if not success:
            self.progress_log.log_error(f"Failed: {email} - {message}")
        elif self._is_preview_run:
            self.progress_log.log_info(send_texts.describe_opened_email(email))
        else:
            self.progress_log.log_success(f"Sent to: {email}")

        # The pause that follows belongs to this email: without it the line said "about 0s left" during the first pause
        elapsed = time.monotonic() - getattr(self, '_send_started_at', time.monotonic())
        eta = format_eta(elapsed + self.interval_spin.value(), current, total)
        if self._is_preview_run:
            self.status_label.setText(send_texts.describe_opening(current, total, eta))
            return
        suffix = f" — {eta}" if eta else ""
        self.status_label.setText(f"Sending: {current}/{total}{suffix}")

    @pyqtSlot(dict)
    def _on_finished(self, results: dict) -> None:
        """Handle send completion."""
        if self._is_preview_run:
            self._end_run()
            self._finish_preview_run(results)
            return

        sent = results.get('sent', 0)
        failed = results.get('failed', 0)
        cancelled = results.get('cancelled', False)
        aborted_reason = results.get('aborted_reason', '')

        # A cancelled or self-aborted run stays resumable; only a run that
        # actually reached the end is finalized
        self._close_record(is_finished=not cancelled and not aborted_reason)
        self._end_run()

        # Update UI
        self.resume_btn.setVisible(False)

        self.progress_log.end_operation("Email sending", sent, failed)

        if cancelled:
            self.status_label.setText(f"Cancelled: {sent} sent, {failed} failed")
            self.progress_log.log_warning("Operation cancelled by user")
            self.resume_btn.setVisible(True)
        elif aborted_reason:
            self.status_label.setText(f"Stopped: {sent} sent, {failed} failed")
            self.progress_log.log_error(aborted_reason)
            self.resume_btn.setVisible(True)
            show_warning(self, "Sending Stopped", aborted_reason)
        else:
            self.status_label.setText(f"Complete: {sent} sent, {failed} failed")
            if failed == 0:
                show_info(self, "Complete", f"Successfully sent {sent} emails!")
            else:
                show_warning(
                    self,
                    "Complete with Errors",
                    f"Sent: {sent}\nFailed: {failed}\n\n"
                    f"Use 'Retry {failed} Failed' to send again to just "
                    f"those recipients."
                )

        self._show_retry_button()
        self.send_completed.emit(results)
        self.run_told.emit()

    def _close_record(self, is_finished: bool) -> None:
        """
        WHAT:
            A real run has ended: nothing more is noted into its record, and whoever failed in it is behind Retry Failed.

        WHY ADDED:
            A client whose email had failed before a Resume fell out when that client was not ticked at the Resume, or
            when nobody failed in it. And after an error of the worker the record stayed open for notes, so a later run
            in Preview mode could have been noted into it.

        CALLED BY:
            → self → _on_finished(), _on_error()

        CALLS:
            → data/checkpoint.py → complete_session() or suspend_session()

        EDGE CASES HANDLED:
            - The list was read again, or other clients were ticked, while the run went → it goes by the run's own emails
            - No run was launched (this tab alone, in a test) → by the emails of set_emails()

        PARAMETERS:
            is_finished (bool): whether the run reached its end. If not, it can be continued with Resume Previous.

        RETURNS:
            None
        """
        if is_finished:
            self.checkpoint_manager.complete_session(success=True)
        else:
            self.checkpoint_manager.suspend_session()
        emails = self._send_worker.emails if self._send_worker is not None else self._emails
        self._failed_clients.update(self._find_failed_clients(emails))

    def _end_run(self) -> None:
        """
        WHAT:
            No email goes out any more, however the run has ended: the buttons and boxes can be used again, the session is
            saved once more (C33), and the main window is told.

        WHY ADDED:
            Three ends of a run each did a part of this.

        CALLED BY:
            → self → _on_finished(), _on_error()

        EDGE CASES HANDLED:
            - The session cannot be saved now → only the app's log says so: nothing hangs on it any more, and the
              automatic save tries again within three minutes
            - A run in Preview mode, also one that broke off → Resume and Retry are shown as they were before it

        RETURNS:
            None
        """
        self._is_sending = False
        self._update_buttons()
        self.account_combo.setEnabled(True)
        self.interval_spin.setEnabled(True)
        self.preview_check.setEnabled(True)
        if self._is_preview_run:
            was_resume_shown, was_retry_shown = self._shown_before_preview
            self.resume_btn.setVisible(was_resume_shown)
            self.retry_btn.setVisible(was_retry_shown)
        self._take_session()()
        self.run_ended.emit()

    def _finish_preview_run(self, results: dict) -> None:
        """
        WHAT:
            The end of a run in Preview mode. It says how many emails were opened and that nothing was sent. Nothing of this
            run is recorded, so nothing is left to resume or retry of it; _end_run() has brought back what stood there.

        WHY ADDED:
            It said "Successfully sent" (G73), closed the record of a real run as if its clients had been sent to (G3),
            and a look at one email made the app forget the clients still waiting (G145).

        CALLED BY:
            → self → _on_finished()

        PARAMETERS:
            results (dict): of OutlookSender.send_emails_batch(); `sent` counts the opened emails.

        RETURNS:
            None
        """
        opened, failed = results.get('sent', 0), results.get('failed', 0)
        is_cancelled = results.get('cancelled', False)
        how_it_ended = send_texts.describe_preview_end(opened, failed, is_cancelled)
        self.progress_log.end_preview(how_it_ended, opened, failed)
        self.status_label.setText(how_it_ended)

        if results.get('aborted_reason'):
            self.progress_log.log_error(send_texts.PREVIEW_STOPPED_LINE)
            show_warning(
                self, send_texts.TITLE_PREVIEW_STOPPED, send_texts.describe_preview_stop(self._begun_with)
            )
        elif is_cancelled:
            pass  # like a real run that was cancelled: the lines on the tab are enough
        elif failed > 0:
            show_warning(self, send_texts.TITLE_PREVIEW_FINISHED_WITH_ERRORS, how_it_ended)
        else:
            show_info(self, send_texts.TITLE_PREVIEW_FINISHED, how_it_ended)
        self.send_completed.emit(results)
        self.run_told.emit()

    def _show_retry_button(self) -> None:
        """
        WHAT: Retry N Failed is shown while clients of the last real run have no email yet, and names their number.
        CALLED BY: _on_finished(), set_emails()
        RETURNS: Nothing.
        """
        if self._failed_clients:
            self.retry_btn.setText(f"↻ Retry {len(self._failed_clients)} Failed")
        self.retry_btn.setVisible(bool(self._failed_clients))

    def get_failed_clients(self) -> List[str]:
        """
        WHAT: The addresses of the clients whose email failed in the last real run and who have none since.
        CALLED BY: ui/main_window.py → before another list, a profile or a new session takes the Retry button away (Q34)
        RETURNS: In the order of the list; empty when there is nobody.
        """
        return [address for _row, address in sorted(self._failed_clients.items())]

    def clear_leftovers(self) -> None:
        """
        WHAT:
            Another campaign has come: the buttons, the lines and the emails of the one before go.

        WHY ADDED:
            An old "Retry 2 Failed" sent to whoever stood at those rows in the new list (G47), and the emails of the
            campaign before could still go out (G48).

        CALLED BY:
            → ui/main_window.py → another list has been opened, a profile is loaded, a new session begins

        EDGE CASES HANDLED:
            - An unfinished run is on record → only the button goes: the record stays, and Resume Previous is offered
              again when this tab is opened
            - A test email is going out → the status line goes on saying so

        RETURNS:
            None
        """
        self._failed_clients = {}
        self._emails = []
        self.retry_btn.setVisible(False)
        self.resume_btn.setVisible(False)
        self.progress_log.clear()
        self._update_summary()
        if not self._is_testing:
            self.status_label.setText("Ready")

    def _retry_failed(self) -> None:
        """
        WHAT:
            Retry Failed: asks, and then sends again to the clients whose email failed in the last real run. In Preview
            mode it only opens their emails, and they stay on offer.

        WHY CHANGED:
            It sent at once, without a question (G2), to whoever stood at the old row numbers (G47).

        CALLED BY:
            → the Retry Failed button

        CALLS:
            → self → _prepare_click(), _save_session_first(), _launch_send()
            → data/checkpoint.py → start_session(), for a real run

        EDGE CASES HANDLED:
            - None of these clients is ticked now → a box says so, and the button stays
            - Some of them are not → the question says so
            - No → neither the record nor a button has changed

        RETURNS:
            None
        """
        save_session = self._prepare_click()
        if save_session is None:
            return

        # The emails of this click, whatever happens while the question stands open
        retry_emails = [e for e in self._emails if e.row_index in self._failed_clients]
        if not retry_emails:
            show_error(self, send_texts.TITLE_NOTHING_TO_RETRY, send_texts.NOBODY_TICKED_TO_RETRY)
            return

        preview_mode = self.preview_check.isChecked()
        if preview_mode:
            question = send_texts.ask_to_open(len(retry_emails), send_texts.EMAIL_FAILED)
        else:
            question = send_texts.ask_to_retry(
                [self._get_address(email) for email in retry_emails], len(self._failed_clients)
            )
        if not show_question(self, send_texts.TITLE_CONFIRM_RETRY, question):
            return
        if not self._save_session_first(save_session):
            return

        account_email = self.account_combo.currentData()
        if account_email:
            self.outlook_sender.select_account(account_email)

        # Fresh checkpoint session covering just the failed rows
        self._begun_with = send_texts.BUTTON_RETRY
        self._is_preview_run = preview_mode
        if not preview_mode:
            self._open_record(retry_emails, account_email)

        self.progress_log.log_info(
            f"Retrying {len(retry_emails)} failed recipient(s)…"
        )
        self._launch_send(retry_emails)
    
    @pyqtSlot(str)
    def _on_error(self, error: str) -> None:
        """
        Handle send error: the run has broken off. What was noted stays, and Resume Previous can go on with it.

        A run in Preview mode says here, too, how many emails were opened and that nothing was sent (C16).
        """
        if not self._is_preview_run:
            self._close_record(is_finished=False)
        self._end_run()

        self.progress_log.log_error(f"Error: {error}")
        if self._is_preview_run:
            how_it_ended = send_texts.describe_preview_end(self._done_count, self._failed_count, is_cancelled=False)
            self.progress_log.end_preview(how_it_ended, self._done_count, self._failed_count)
            self.status_label.setText(how_it_ended)
            show_error(self, "Send Error", f"{error}\n\n{how_it_ended}")
        else:
            self.status_label.setText("Error occurred")
            show_error(self, "Send Error", error)
        self.run_told.emit()

    def get_selected_account(self) -> Optional[str]:
        """Get selected account email."""
        return self.account_combo.currentData()
    
    def is_sending(self) -> bool:
        """Check if currently sending."""
        return self._is_sending

    def is_preview_run(self) -> bool:
        """
        WHAT: Whether the newest run only opens its emails in Outlook.
        CALLED BY: ui/main_window.py → for the words during a run
        RETURNS: True or False.
        """
        return self._is_preview_run

    def get_address_in_hand(self) -> Optional[str]:
        """
        WHAT: Whose email Outlook has in hand at this moment.
        CALLED BY: ui/main_window.py → _ask_to_close_anyway()
        EDGE CASES HANDLED: Outlook has answered, and the app is still noting that down → None
        RETURNS: The address, or None.
        """
        return self._send_worker.address_in_hand if self._send_worker is not None else None

    def cancel_run(self) -> None:
        """
        WHAT: Cancels the run, as the Cancel button does: the email in hand is finished and noted, the others wait.
        CALLED BY: ui/main_window.py → closeEvent()
        RETURNS: Nothing, at once; run_ended and run_told tell when the run has ended.
        """
        self._cancel_sending()

    def wait_for_ended_threads(self) -> None:
        """
        WHAT:
            Waits for the threads of a run, a test email or an attempt to connect that have told their result and are only
            ending. That is a matter of moments.

        WHY ADDED:
            Qt ends the whole program when a thread that still runs loses its object, because another one takes its place
            or because the window goes (G10).

        CALLED BY:
            → self → _launch_send(), _send_test_email(), start_outlook_init()
            → ui/main_window.py → closeEvent()

        EDGE CASES HANDLED:
            - One that is still at work (Outlook is being connected, a test email goes out) → not waited for

        RETURNS:
            None
        """
        for worker, is_at_work in (
            (self._send_worker, self._is_sending),
            (self._test_worker, self._is_testing),
            (self._init_worker, self._is_connecting),
        ):
            if worker is not None and not is_at_work:
                worker.wait()
