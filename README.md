# Exhibit PDF Converter

**Turn a folder of evidence into numbered, labelled PDF exhibits, on your own computer.**

Exhibit PDF Converter is a Windows app for legal teams. Point it at emails, Word, Excel and PowerPoint files, images and PDFs. It gives you one PDF per source with an exhibit label on every page. It can also read a Word report, find each cited document in your case folder, and number the exhibits in the order the report cites them.

It works offline. Your evidence is never uploaded, and your original files are never changed.

![Home screen with three choices: Convert one file, Convert a batch, Build exhibit list from report](docs/screenshots/home.png)

## What it can do

| You have | Choose | You get |
| --- | --- | --- |
| One email, document, image or PDF | **Convert one file** | One PDF with an optional exhibit label on every page, and an annex entry |
| A pile of files to arrange yourself | **Convert a batch** | One PDF per file, in the order and with the names you set, an Annex A list of exhibits and a conversion log |
| A Word report that cites its evidence in bold brackets, or your own list of citations in Notepad or Word | **Build exhibit list from report** | Matched files, exhibit numbers, an Excel list, an Annex A document and the converted PDFs |

### Check your work before converting

Use the **Single file**, **Batch** and **Report review** tabs to switch tasks. Your edits stay in the window while you work.

- In **Single file**, select **Generate preview** to check the first page. Click the page to enlarge it or select **Annex A** to check its entry.
- In **Batch**, use **Review Annex A** to check numbering, missing files and failed conversions.
- In **Report review**, select **Needs review** or **Missing** to narrow the list. Select **Total exhibits** to see every row again. Use **Show details** to inspect the selected file.

![Single file with a labelled email preview](docs/screenshots/single.png)

### Find a file in a batch

Type in the search box above a batch, or press **Ctrl+F**, to show only the rows whose file name, header, output name, description or citation contain every word you type. Press **Esc** or select **×** to see every row again.

- The search only changes what you see. **Convert all**, **Number files…** and Annex A still cover the whole list, and the exhibit numbers stay the same.
- **Select all** ticks only the rows on show. Rows you ticked earlier stay ticked when the search hides them, and the count beside the search box says how many are hidden.
- **Move up** and **Move down** wait until you clear the search. Adding files clears it, so the new files are on show.

### Label and name every exhibit

- Stamp a centred, bold, searchable label such as `Exhibit 4` on every page. The page size stays the same.
- Number a whole batch in one step: type `Annex 001` and get `Annex 001.pdf`, `Annex 002.pdf` and so on. Reorder by dragging rows first.
- Existing PDFs are never overwritten without asking. A name that is already taken gets a suffix such as `(2)`.

### Describe every exhibit in Annex A

Every screen has a **Description for the annex** for each file. The app fills it in from the file itself. Emails read *Email from (sender) to (recipients), dated (date)*. Documents use their title, and anything else its file name. Type over any description.

**Save annex**, or **Convert all** while its annex option is ticked, writes `Annex A - List of exhibits.docx` in the output folder. It has one numbered entry per exhibit in list order. An existing annex is never replaced.

The annex never suggests a PDF that does not exist. An exhibit without a file keeps its number and is marked *[File not available]*, and one that failed to convert is marked *[File not converted]*. Each time the annex is saved, an **Annex A check** says how many exhibits it lists, which have no PDF, which converted files it leaves out and whether any PDF header carries a different number. **Save annex** asks first when the check finds something.

![Finished batch of four files with type tags, Saved status and a panel to open the folder or the annex](docs/screenshots/plain-batch.png)

### Build the exhibit list from a report

Put citations in round brackets and bold some or all of each one, for example **(Payment ledger, pp. 3–5; Approval email)**. The app reads the report in order, including tables and footnotes, and:

- suggests a file for each citation from filenames, email subjects and document titles, searching the case folder and its subfolders
- flags **Unclear** when two files fit equally well, and leaves the choice to you
- joins repeated citations to their first exhibit, so a later `(Witness transcript, page 12)` keeps its original number
- lists the **references** (pages and paragraphs) and **times cited** for each exhibit
- reports citations that have no file, and files in the folder that no citation uses
- keeps a number reserved for an exhibit with no file, so the others do not shift

**No report yet?** Choose **A list I made** and pick a Notepad (`.txt`) or Word (`.docx`) file with one citation per line, for example `Payment ledger, pp. 3–5`. Brackets and bold are not needed. Numbers or bullets you typed at the start of a line are ignored, and the list order becomes the exhibit order. Matching, review and Annex A then work exactly as they do for a report.

![Review table showing six citations, one missing and one unclear](docs/screenshots/review.png)

### Review, then convert

**Send to converter** opens the batch with every exhibit in report order. Missing exhibits are greyed out and keep their number. Move a row and the numbers, labels and filenames follow. Anything you typed yourself stays as you typed it.

![Batch of six exhibits with headers, output names and annex descriptions](docs/screenshots/batch.png)

- Files the report does not cite can still be added. The app asks whether to number them as exhibits after the report's, so Annex A lists them too, or to convert them only, marked **Not in Annex A**.
- **Annex A - List of exhibits.docx** lists every exhibit with a short description, including exhibits without a file, which are marked as such. Here the description starts from the report's wording, and descriptions that need a second look are flagged **Check**.
- **Exhibit list.xlsx** records number, citation, original file, location, references, times cited and match status.
- Hover over a file to see what it is: sender, subject and date for emails, title and opening text for documents, sheets, slides, or image details. Nothing is downloaded or changed.

### Emails look like emails

Outlook `.msg` and `.eml` files print as a clean Outlook-style page with sender, recipients, date, subject, attachment names and body. Attachments travel inside the PDF as files you can open from Adobe Acrobat Reader. Remote images are left out.

![An email converted to an exhibit PDF labelled Exhibit 3](docs/screenshots/exhibit-email.png)

### Easy to pick up

- Drag files or folders from File Explorer onto the window. (Save Outlook emails to a folder first.)
- Rest the mouse on headings and buttons for a short explanation.
- Coloured tags show each file's type, and status icons show Pending, Converting, Saved, Saved with warnings and Failed.
- When a batch finishes, a panel offers **Open folder**, **Open annex** and **Start a new batch**. The taskbar button shows progress, and Windows tells you when a batch finishes while you work in another window.
- If a file fails, the summary says what to do next, and **Copy details** copies it for IT.
- **Try with sample files** opens made-up documents to practise with or to demonstrate.
- The app remembers your annex, Excel and numbering choices. The **Help** menu has a quick tour, keyboard shortcuts and the full guide.

### Supported files

| Kind | Formats |
| --- | --- |
| Email | MSG, EML |
| Documents and text | DOC, DOCX, ODT, OTT, RTF, TXT |
| Spreadsheets | XLS, XLSX, ODS, OTS, CSV |
| Presentations and drawings | PPT, PPTX, ODP, OTP, ODG, OTG |
| Images and PDFs | JPG, JPEG, PNG, TIF, TIFF, PDF |

For Excel you choose whether hidden sheets, rows and columns appear in the PDF. Each sheet is fitted to one page across.

### Private by design

- No uploads, no telemetry, no downloads while converting.
- Macros, active content and link refresh are switched off in the private LibreOffice session. The private Edge session blocks page requests.
- Network shares and common cloud destinations are blocked as outputs. You can opt in to a SharePoint library that syncs locally and choose a case subfolder there.
- Keep confidential output outside synced folders: OneDrive uploads whatever lands in them.

## System requirements

### Hardware

| | Minimum | Recommended |
| --- | --- | --- |
| Processor | 64-bit Intel or AMD (x64) | 4 cores or more, for faster batches |
| Memory (RAM) | 4 GB | 8 GB or more, for large batches and big spreadsheets |
| Free disk space, Full | 3.5 GB during setup, 2.4 GB once installed | Extra room for your exhibits |
| Free disk space, Lite | 1 GB during setup, 0.5 GB once installed, plus about 1.5 GB for LibreOffice if it is not there yet | Extra room for your exhibits |
| Screen | 1024 × 768 | 1280 × 800 or larger, so a batch table fits without scrolling |

Computers with ARM processors (some Surface and Snapdragon laptops) run x64 apps through Windows' own emulation. The app has not been tested on them and will be slower there.

### Software

| | Full | Lite |
| --- | --- | --- |
| Windows | Windows 10 or 11, 64-bit | Windows 10 or 11, 64-bit |
| LibreOffice | Included | Needed for Word, Excel, PowerPoint and OpenDocument files. Free from [libreoffice.org](https://www.libreoffice.org/) |
| Web engine for emails | Included (Chromium) | Microsoft Edge, which comes with Windows |
| Administrator rights | Not needed | Not needed for the app. Installing LibreOffice may need them |
| Internet | Not needed | Not needed once LibreOffice is installed |

Not required, but useful:

- **Adobe Acrobat Reader** to open email attachments embedded in an exhibit PDF. Other PDF viewers show the exhibit but may not open the attachments.
- **Microsoft Word and Excel** (or LibreOffice) to open `Annex A - List of exhibits.docx` and `Exhibit list.xlsx`.
- **Outlook** only to save emails as `.msg` files. The app reads saved `.msg` and `.eml` files without Outlook.

The app does not run on macOS, Linux, Windows 7 or 8, 32-bit Windows, phones or tablets.

### Running from source

Running from the source code instead of an installer needs 64-bit Windows 10 or 11 and internet access the first time `Setup.bat` runs. It installs the Python packages in `requirements.txt`, and uses Windows Package Manager (`winget`) to install Python 3.11, LibreOffice and Microsoft Edge if they are missing.

## Install

Install the app from the Microsoft Store, using the link from the person who shared it with you. The Store version is the Full edition below, and the Store keeps it up to date.

You can also [build the setup files](#build-the-installers) yourself. They come in two editions:

| | Full | Lite |
| --- | --- | --- |
| File | `Exhibit-PDF-Converter-Setup-Full.exe` | `Exhibit-PDF-Converter-Setup-Lite.exe` |
| Size | about 1 GB | about 300 MB |
| Works offline | Yes, straight after setup | Yes, once Edge and LibreOffice are present |
| Document engine | Bundled LibreOffice | Uses LibreOffice already installed on the computer |
| Email engine | Bundled Chromium | Uses the Microsoft Edge that comes with Windows |
| Choose it when | You are sharing with colleagues or have no admin help | You already have LibreOffice, or can install it |

Setup installs for the current user, needs no administrator rights and adds desktop and Start menu shortcuts. Lite tells you at the end if LibreOffice is missing. You can get it free from [libreoffice.org](https://www.libreoffice.org/). Remove the app from **Windows Settings → Apps → Installed apps**. Your saved exhibits stay where they are. Close and uninstall an older version first.

See [System requirements](#system-requirements) for what each computer needs. To open attachments embedded in an exhibit, install [Adobe Acrobat Reader](https://get.adobe.com/reader/).

## Run from source

1. Download the source and keep the folder together.
2. Double-click `Setup.bat` with internet access. It creates a Python 3.11 environment, installs the packages and installs LibreOffice and Microsoft Edge with Windows Package Manager if they are missing.
3. Double-click `Start Converter.bat`.

Run the tests with:

```powershell
.venv\Scripts\python.exe -m pip install -r requirements-test.txt
.venv\Scripts\python.exe -m unittest discover -s tests -t .
```

## Build the installers

`installer/build-windows.ps1` builds the Full installer. Add `-Lite` for the Lite one. Both are written to `release/v2.1`. `installer/build-msix.ps1` builds the Microsoft Store package from the Full edition. See [installer/Build.txt](installer/Build.txt) for the prerequisites.

## More

- [Detailed user guide and troubleshooting](README.txt)
- [Source and third-party software notice](installer/Distribution.txt)
- [Privacy policy](docs/PRIVACY.md)

The application source is offered under the [GNU Affero General Public License, version 3](LICENSE). It uses PyMuPDF and MuPDF (AGPLv3), extract-msg and pcodedmp, LibreOffice and Chromium, which keep their own licenses. The notice above has the details.
