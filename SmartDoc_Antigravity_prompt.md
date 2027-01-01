# SmartDoc: corrections before giving it to users

SmartDoc handles patient files. Do not delete or change real patient data. Test only on copies or dummy data.

Work step by step, in this order. Before each command, explain in simple words what it does.

## 1. Vulnerable NuGet packages

- Fix the build warnings for MailKit, MimeKit, SQLitePCLRaw.lib.e_sqlite3 and System.Security.Cryptography.Pkcs.
- Check which are direct packages and which come through other packages.
- Update to patched stable versions. If there is no fix for one, tell me and do not hide the warning.

## 2. Code warning

- Fix warning CS9124 in `SnapshotsWindow.xaml.cs`, line 96.

## 3. Single running copy

- I ran `SmartDoc.App.exe` several times. Check that it opens correctly.
- Allow only one running copy. If the user starts it again, bring the existing window to the front.

## 4. Spirometry report

- Remove the column "התאמה" (header and values) from the table, on screen and in printed or exported reports (Word/PDF).
- Adjust the other columns so the table fits the page and stays right-to-left.
- Do not change other columns, values or calculations, and do not modify existing patient files.
- Create a sample report with dummy data so I can check it.

## 5. Appointments from Google Drive

- Read appointments from all Google Sheets in one Drive folder, using a service account (Drive API and Sheets API, read-only access).
- Settings: only the Drive folder ID and the path to the JSON key file. Remove the single Sheet ID and tab name.
- Check for new or changed sheets on startup, every few minutes, and with a "בדוק תורים חדשים" button.
- Read the first tab. The expected columns are as in `Agenda_2026-12-24T19_57_14.xlsx` (in the project folder).
- Also support .xlsx files uploaded to the folder.
- Remember locally what was already imported. Never move or edit files in Drive.
- Show new patients in a preview and ask for any missing birthday.
- Never create duplicates: match by ID number. If there is none, ask the user before adding.
- Show clear errors in Hebrew (no internet, folder not shared, missing columns, bad key file).
- Never put the JSON key inside the code, Git or logs.
- Explain step by step how to create the service account and key, and how to share the folder.

## 6. Rebuild and test

- Rebuild with package restore.
- Test the main features, especially email, the database, snapshots, the spirometry report and the Drive import.

## 7. Publish

- Publish a self-contained Release version for win-x64, so users do not need to install .NET.
- Tell me where the output folder is and which files to give the user.

## At the end

Summarize what you changed, what you tested and what I still need to check myself.
