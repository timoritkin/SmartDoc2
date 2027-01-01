# SmartDoc v2: Requirements and Specification

## 0. Instructions for the AI agent

1. Read this whole file and every sample file in the project folder before writing code.
2. Present a plan and your open questions first. Wait for approval.
3. Build in the phases listed in section 7. Stop after each phase so it can be tested.
4. Never modify or delete the original database, Word files, Google Sheet or PDFs unless a feature below requires it.
5. Do not invent column names or template fields. Read them from the sample files, and ask if unclear.
6. Use only fake patient data in code, tests and examples.

## 1. Overview

SmartDoc is a desktop program for one doctor to manage patient records and their Word documents. **Each patient has exactly one Word document.**

- **Language:** Hebrew user interface, fully right-to-left (RTL: text and layout run from right to left)
- **Platform:** Windows (assumed)
- **Users:** a non-technical doctor, so screens must be simple, with large clear buttons and error messages in Hebrew

## 2. Technology

| Part | Choice | What it is |
|---|---|---|
| Language | C# on .NET 10 | Microsoft's language and platform for Windows programs |
| Interface | WPF | Windows screen toolkit with built-in RTL support (`FlowDirection="RightToLeft"`) |
| Database | SQLite | A database stored in a single local file |
| Word file creation | Open XML SDK | Library that creates `.docx` files |
| Control of open Word | COM Interop | Lets one Windows program talk to another, here to Microsoft Word |
| Email | MailKit, over SMTP | SMTP is the standard way to send email |
| Google Sheet | Google Sheets API, read-only | Official way for a program to read a sheet |
| PDF view and print | WebView2 | A browser component built into the program |

## 3. Prerequisites

**Development computer**
- Google Antigravity
- .NET 10 SDK (SDK: the tools needed to build the program)
- Git, to save versions of the code

**Doctor's computer**
- Windows 10 or 11
- Microsoft Word, desktop version (not Word Online)
- .NET 10 Desktop Runtime, or include it in the installer
- WebView2 Runtime
- Internet, for email and Google Sheets

**Accounts and access**
- A Google Cloud project with the Sheets API enabled
- A service account (a Google identity for a program), with the sheet shared to it as Viewer
- The sending email address, server, port and app password (a separate password made for one program)

**Files to place in the project folder**
- Default Word template
- Sample appointments sheet, with fake data
- Current database structure (schema), or a copy filled with fake data
- A few fake PDFs
- The old Python code, as a reference for existing behavior
- A file showing how the old version stores its folders and data, with patient names replaced by fake ones

## 4. Features

### F1. Hebrew and RTL interface
- All screens, menus, tables and dialogs are RTL.
- Typing mixed Hebrew, English and numbers works correctly.
- Phone numbers, emails, IDs and file paths display left-to-right inside the RTL screen.
- Generated Word documents are RTL.

**Done when:** the doctor can fill in every field in Hebrew with no reversed text or misplaced punctuation.

### F2. Data migration from the old SQLite database
- **First review the old version's data layout** from the file in the project folder that shows its folders and storage. The old data is in `C:\Users\SmartDoc`. Explain what you found before writing migration code.
- Read from the old folder only. Do not change, move or delete anything in it.
- Store the new data in a separate folder (suggested: `C:\SmartDocData`, accessible only to the doctor's Windows account). Propose another path if needed, and make the old and new paths configurable.
- Check whether old Word documents contain named fields (content controls). If not, propose how to handle corrections without overwriting the doctor's text.
- Inspect the old schema and show how each old field maps to a new one.
- Work on a copy. The original file is never changed.
- Run a trial first that reports what will be imported and what has problems.
- Link each existing Word file to its patient. List files that cannot be matched, and patients with more than one file, for the doctor to resolve. Never merge or delete files automatically.
- Rows with missing or invalid data are imported and flagged, never dropped.
- Running the migration twice must not create duplicates.

**Done when:** record counts match, and a manual check of 10 patients shows identical data.

### F3. Patient management and search
- Add a patient. Fields come from the old database and the Word template.
- Required: full name and **birthday**. Migrated patients without a birthday are flagged for completion.
- Search by name, ID number or phone, including partial text.
- The patient page shows that patient's document and opens it in Word.

### F4. Create and edit documents
- Create the patient's Word file from the default template with the patient data filled in. If one already exists, open it instead of creating another.
- Use content controls (named fields inside Word) in the template.
- When patient data is corrected, update only those named fields. **Never overwrite text the doctor wrote.**
- Save a backup of the document before updating it.
- If the document is open, ask the doctor to close it first.
- Use clear file names. Never overwrite an existing file when creating a document.

### F5. Send documents by email
- Email is sent from the patient's page: a "Send by email" button attaches that patient's document. There is no Word document selection.
- The doctor can also attach one or more of this patient's PDFs: an "Add PDF" button opens the configured PDF folder, newest first, with search and preview. If file names contain the patient's ID number or name, show those matches at the top. Nothing is attached automatically.
- Pre-fill the recipient with the patient's email (the doctor can change it), then enter the subject and message.
- Offer to send the patient's Word document as Word or converted to PDF.
- Show a confirmation with the patient name, recipient address and all attached file names before sending. Warn if the attachments are too large for email.
- Keep a log: what was sent, to whom and when.
- Show a clear message if sending fails.

### F6. Import appointments from Google Sheets
- The home screen shows a list of appointments, nearest date first. All of today's patients are at the top (for example, all 9 on 25/12/2026), ordered by appointment time, followed by later dates, grouped under date headings with a count.
- Past appointments are hidden by default, with an option to show them.
- Clicking a patient opens their page, or the new-patient form if they are not yet in the program.
- Refresh when the program opens, at midnight, and with a refresh button. If offline, show the last loaded list and when it was loaded.
- The doctor selects a patient, and the program checks whether they already exist (by ID number if available, otherwise phone and name).
- Existing patient: show a message in Hebrew that the patient is already in the program ("המטופל כבר קיים במערכת") with a button to open their page. Never create a duplicate patient or document.
- Mark existing patients in the appointments list before the doctor selects them. A patient appearing in several rows, or a sheet loaded again, still means one patient.
- If the match is uncertain (for example, same phone but a different name, as with family members), show both and let the doctor decide.
- New patient: pre-fill the data from the sheet.
- The sheet has **no birthday**. Show a highlighted, required birthday field, and do not create the patient or document until it is filled with a valid date (not in the future).
- After saving, create the patient and their Word document.
- Normalize phone numbers (for example `972-50...` and `050...` are the same number).
- Handle Hebrew column names and dates. If the sheet format changes, show which column is missing instead of failing silently.

### F7. PDF section
- Show PDFs from the configured folder, **newest modified first**.
- The list updates automatically when the other system adds or changes a file.
- Show file name and date, with search, preview and a print button.
- Read-only: the program never edits, moves or deletes these files.
- Show a clear message if the folder is unreachable.

### F8. Automatic snapshots of open Word documents
**Important:** unsaved text exists only inside Word, not in the file on disk. Watching or copying the file is not enough. The program must read the content from the running Word application through COM.

- When a patient document is opened, start monitoring it.
- Every 2 minutes (configurable), save a timestamped copy to a separate snapshots folder, only if the content changed.
- Do not save over the original, do not switch the doctor to another file, and do not move the cursor or interrupt typing. Do not use `SaveAs` on the open document.
- Also monitor patient documents opened directly from Windows, not only from SmartDoc.
- If Word is busy or showing a dialog, retry shortly after.
- Take a last snapshot when the document is closing.
- The patient page shows "Previous versions" with date and time. Restoring replaces the patient's document with the chosen version, after confirmation and after saving a snapshot of the current one. The document must be closed.
- Keep snapshots for 30 days (configurable).
- SmartDoc must be running, so offer to start it with Windows and keep it in the system tray (the icons next to the clock).

**Done when:** type text, do not save, wait for a snapshot, then end Word from Task Manager. The snapshot opens and contains the text, headers, footers, tables and images.

### F9. Settings
- Email: server, port, address, app password, and a "send test email" button
- PDF folder path
- Patient documents folder
- **Default Word template:** choose a different file, open the current one in Word to edit it, or restore the original
- Google Sheet ID and tab name
- Snapshot interval (default 2 minutes), folder and retention
- Backup folder

**Template rules**
- When a new template is chosen, copy it into the program's data folder, so moving the original does not break anything.
- Check that it contains the required named fields. If any are missing, say which and do not switch.
- Changes apply to new documents only. Existing patient documents are not changed.

## 5. Data model (starting point, adjust to the old schema)

- **Patient:** id, ID number, full name, birthday, phone, email, address, notes, created, updated
- **Document:** id, patient id (unique, one document per patient), file path, created, updated
- **Snapshot:** id, document id, file path, created
- **EmailLog:** id, patient id, attached file names, recipient, sent time, status
- **Setting:** key, value

## 6. Security and reliability

- Medical data is sensitive. Check the obligations under Israel's Privacy Protection Law before real use.
- Never put real patient data in the project folder, in AI prompts or in Git.
- Store passwords with Windows DPAPI (built-in Windows encryption), never in plain text or in code.
- Require a password to open the program, and lock it after inactivity.
- Recommend BitLocker (Windows disk encryption) on the doctor's computer.
- Daily automatic backup of the database and documents to a second location, with a tested restore.
- Write an error log that contains no medical content.

## 7. Build phases

1. **Proof of concept for F8:** snapshot an unsaved Word document. This is the highest risk, so test it first.
2. RTL screens, database, patient management and search (F1, F3)
3. Word creation and editing (F4)
4. Migration (F2)
5. Snapshots, full version (F8), and settings (F9)
6. PDF section (F7) and email (F5)
7. Google Sheets import (F6)
8. Installer, backup and testing on the doctor's computer

## 8. Open questions

- Can more than one person or computer use the program at the same time?
- Does the sheet contain an ID number?
- Which email provider will be used?
- Where are the existing Word files, and how are they named?
- Is the PDF folder local or on the network?
- How are the PDF files named? Do the names include the patient's name or ID number?
