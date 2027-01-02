# Changelog

All notable changes to Advanced Email Tool are documented here.

## [1.9.0] - 2027-01-02

Sending is safer: the app asks before it sends again, and it sends what is on the screen. (Versions 1.7 and 1.8 have no entry here.)

### Changed

#### Before emails go out
- **Resume Previous and Retry Failed ask first.** The question says how many emails go out and to whom; for Resume also when the run was started and how many clients have their email already. If some of these clients are not ticked, it says how many would get no email.
- **Every button sends what is on the screen at the click:** the list, the ticks, the letter, the files and the Universal BCC box. Before, an earlier campaign could still go out. (In the HTML view of the letter, click *Hide HTML* first, as before.)
- **The send buttons wait** until the Excel file and the client folder have been read, so that no client's file is missing.
- **The session is saved first.** If that fails, nothing is sent, and the app says why.

#### While emails are going out
- **One thing at a time:** only Cancel can be clicked. While a test email is going out, nothing else can be sent.
- New Session, Load Profile, Save Session and another Excel file wait until the run has ended. A line above the tabs says that changes do not reach the emails that are going out.
- **Closing the app** finishes and notes the email being sent, and then the app closes by itself. If Outlook does not finish it within 30 seconds, the app asks what to do.

#### Afterwards
- **Clients whose email failed** stay on Retry Failed after a Resume, too. Before another list is opened, the app says who has no email yet, and asks.
- After Load Profile the app goes back to tab 1.

#### Preview mode
- It never counts as sent, and no message says so any more. A look in Preview mode no longer makes the app forget who is still waiting.

### Fixed
- Clients could get an email without their own files while the client folder was being read again.
- Another client folder, chosen while one was still being read, was never read.
- A change in the Universal BCC box alone had no effect; an address that had been taken out still got every email.
- The email being sent while the app was closed could go out twice.

### Technical
- New: `ui/send_texts.py`, the words of all new questions and messages.

---

## [1.6.0] - 2026-01-04

### Added

#### Variable Autocomplete (IntelliSense)
- **Type `{` to see suggestions** - Dropdown appears with all available Excel columns
- Works in three locations:
  - Subject line (Compose tab)
  - Email body (Compose tab)
  - Custom display format (Preview tab)
- **Case-insensitive filtering** - Type `{na` to find `Name`, `NAME`, etc.
- **Keyboard navigation** - Use Arrow keys + Enter to select
- **Mouse support** - Click to select variable
- **Auto-completion** - Inserts `{ColumnName} ` with closing brace and space
- Prevents typos in variable names
- No need to remember exact column names

### Technical
- New `ui/components/variable_completer.py` module
- `LineEditCompleter` class for QLineEdit widgets
- `TextEditCompleter` class for QTextEdit widgets
- Popup styled with Microsoft Blue accent color

---

## [1.5.0] - 2026-01-03

### Added

#### Profile System
- **Save Profile** (`Ctrl+Shift+S`) - Export all settings to a shareable JSON file
- **Load Profile** (`Ctrl+Shift+O`) - Import settings from a profile file
- **Profile Info** - View what's included in a profile
- Profiles contain:
  - Excel file path and column mappings
  - Email subject and body templates
  - Static and variable attachment settings
  - BCC settings
- Share profiles with colleagues or reuse for recurring campaigns
- Warnings for missing files when loading profiles

### Fixed

#### Semicolon-Separated Emails
- Emails with `;` separator (e.g., `a@test.com;b@test.com`) now validate correctly
- Both single emails and multiple emails in one cell are supported
- Validation checks each email individually

#### Test Email Crash
- Fixed crash when clicking "Send Test Email First" button
- Added missing `get_selected_account()` method to OutlookSender

---

## [1.4.0] - 2026-01-02

### Added

#### Dark Mode 🌙
- **Full dark theme** with Microsoft Blue accents
- Three options via View → Theme menu:
  - **System (Auto)** - Follows Windows dark/light setting
  - **Light** - Classic light theme
  - **Dark** - Dark mode for low-light use
- Preference saved and restored on restart
- All UI elements styled for both modes

#### Theme-Aware Validation
- Email validation colors adapt to theme
- Dark mode uses softer red tones for better visibility
- Success/error indicators adjust automatically

### Technical
- New `utils/theme_manager.py` module
- New `resources/style_dark.qss` stylesheet (350+ lines)
- Preferences saved to `preferences.json`
- Windows registry detection for system theme

---

## [1.3.0] - 2026-01-02

### Added

#### UI Styling
- **Professional stylesheet** with Microsoft Blue color scheme
- Clean Windows-like appearance
- Styled tabs, buttons, inputs, tables, progress bars
- Consistent colors throughout the app
- Dark tooltips with better readability

#### Email Validation
- **Auto-validates emails** when Excel is loaded
- Invalid emails highlighted in **red** in preview table
- Validation status indicator: "✓ All emails valid" or "⚠ X invalid"
- Hover tooltip on invalid cells

#### In-App Help (Tooltips)
- Tooltips on all major UI elements
- Detailed explanations for:
  - Column mapping (To, CC, BCC, Identifiers)
  - AND/OR logic
  - Variable syntax `{ColumnName}`
  - Static vs Variable attachments
  - Preview mode
  - Send interval

#### New Outlook Detection
- Detects if New Outlook is running (`olk.exe`)
- Shows clear warning with instructions to switch back
- Checks registry for UseNewOutlook setting

### Changed
- Improved error messages throughout
- Better organized code structure

---

## [1.2.0] - 2026-01-01

### Added

#### Table in Email Body
- **Paste Table** button in Compose toolbar (`Ctrl+Shift+V`)
- Paste directly from Excel, Google Sheets, or any spreadsheet
- Auto-styles first row as header (blue background, white text)
- Clean table formatting with borders and padding

#### Image in Email Body  
- **Insert Image** menu in Compose toolbar
- Three insertion methods:
  - From File (file picker)
  - From Clipboard (screenshots, copied images)
  - Drag & Drop (like Gmail!)
- Images embedded using CID attachments (Outlook-native, most reliable)
- Supported formats: PNG, JPG, GIF, BMP

### Technical
- Added `embedded_images` field to Email dataclass
- Images stored as base64 in editor, converted to CID on send
- Outlook PropertyAccessor used to set Content-ID for inline display

---

## [1.1.1] - 2026-01-01

### Added
- **AND/OR Logic** for multiple identifier matching
  - OR: File matches if it contains either identifier
  - AND: File matches only if it contains both identifiers
  - Radio button selection in Excel tab

### Changed
- Identifier matching now supports choosing logic type

---

## [1.1.0] - 2026-01-01

### Added

#### UX Improvements
- **Pre-Send Summary Panel** (Send tab)
  - Shows recipient count
  - Shows count with/without attachments
  - Warning for recipients without attachments
  - "View List" button to see details

- **Test Send Button**
  - Send first email to yourself for verification
  - Subject prefixed with `[TEST]`
  - Uses logged-in Outlook account

- **Unmatched Identifiers Warning** (Attachments tab)
  - Shows count of identifiers with no matching files
  - "View List" button to see which ones

- **Keyboard Shortcuts**
  - `Ctrl+1` to `Ctrl+6`: Jump to specific tab
  - `Ctrl+Tab`: Next tab
  - `Ctrl+Shift+Tab`: Previous tab
  - `←` / `→`: Navigate recipients in Preview tab
  - `Ctrl+S`: Save session
  - `Ctrl+N`: New session

- **Improved Session Restore Dialog**
  - Shows filename, template name, recipient count
  - Shows "time ago" format (e.g., "2 hours ago")

- **Multiple Identifiers Support**
  - Identifier 1 + Identifier 2 columns
  - Match files using either identifier

### Fixed
- **Special characters in column names** now work
  - Supports `/`, `()`, `-`, spaces in `{Variable Names}`
  - Regex updated to allow `{Column Name (GST)}`, `{Tax/Rate}`, etc.

---

## [1.0.3] - 2026-01-01

### Added
- **Export Blank Excel Template** (Excel tab)
  - Creates professional template with sample structure
  - Includes Instructions sheet
  - Styled headers

- **Import Word/TXT/HTML** (Compose tab)
  - Import content from .docx, .txt, .html files
  - Option to replace or append to current body

- **Preview Display Format Options** (Preview tab)
  - Email only
  - Name (Email)
  - Identifier - Email
  - Custom format with `{ColumnName}` support

- **Data Offset Support** (Excel tab)
  - Set start row and column for data
  - For Excel files where data doesn't start at A1

### Fixed
- Missing `_refresh_current` method in Preview tab

---

## [1.0.2] - 2026-01-01

### Fixed
- **Outlook CreateItem error**
  - Root cause: COM connection going stale
  - Fix: Use `EnsureDispatch` + fresh connection per email

- **CSS matched as variables**
  - Root cause: Regex `{...}` too greedy, matching CSS blocks
  - Fix: New regex only matches valid variable names (no `:` or `;`)

- **Added `.app_data` to .gitignore**

---

## [1.0.1] - 2026-01-01

### Fixed
- Missing `ALL_FILES_FILTER` constant in config.py
- Log directory now portable (`.app_data/` in project folder)
- Removed duplicate `import os` in email_builder.py

### Changed
- Data directory changed from user home to app directory
  - From: `C:\Users\...\`.advanced_email_tool\`
  - To: `advanced_email_tool\.app_data\`

---

## [1.0.0] - 2026-01-01

### Initial Release

#### Features
- 6-tab workflow: Excel → Compose → Attachments → Recipients → Preview → Send
- Excel data loading with column mapping
- Rich text email composer with variable support
- Template save/load system
- Static attachments (sent to all)
- Variable attachments (matched by identifier)
- Recipient selection and filtering
- Email preview with substitution
- Outlook integration with account selection
- Session auto-save and restore
- Checkpoint/resume for interrupted sends
- Progress logging

#### Technical
- PyQt5 desktop application
- Outlook COM automation via pywin32
- openpyxl for Excel handling
- 32 Python files, ~9,300 lines of code

---

## Version Numbering

- **Major.Minor.Patch** (e.g., 1.1.1)
- **Major**: Breaking changes or major feature additions
- **Minor**: New features, backward compatible
- **Patch**: Bug fixes, small improvements
