EXHIBIT PDF CONVERTER FOR WINDOWS

Sharing with a colleague

Send one installer from the release/v2.1 folder. Your colleague can
double-click it, finish Setup, and open the converter from the desktop
shortcut.
  Exhibit-PDF-Converter-Setup-Full.exe (about 1 GB) includes all conversion
  engines and works offline. Choose it when in doubt.
  Exhibit-PDF-Converter-Setup-Lite.exe (about 300 MB) installs the app only.
  It uses the Microsoft Edge that comes with Windows. Word, Excel and
  PowerPoint files also need LibreOffice (free, libreoffice.org) installed on
  the computer. Setup tells you if it is missing.
The instructions below cover launching from the source folder.
If an older version is installed, close it and uninstall it in Windows Settings
under Installed apps before running the version 2.1 installer.

First-time setup

1. Keep the files in this folder together. Double-click Setup.bat while you have
   an internet connection. Setup installs the Python packages and checks for
   Microsoft Edge and LibreOffice. If an app is missing, it uses Windows Package
   Manager to install it. If Package Manager is unavailable, install the named
   app first, then run Setup.bat again.
2. For opening files embedded in a PDF exhibit, install Adobe Acrobat Reader
   separately from https://get.adobe.com/reader/
3. Double-click Start Converter.bat. Conversion works offline after setup.
   You can close your other LibreOffice windows or leave them open.

Finding your way around

The start screen has three large buttons: Convert one file, Convert a batch and
Build exhibit list from report. Try with sample files opens a batch of made-up
documents, handy for practising or for showing colleagues without opening real
case files.
- Switch between Single file, Batch and Report review using the tabs.
  Edits stay in the current session. Save your work before closing the app.
- In Report review, select Needs review or Missing to filter the rows.
  Choose Total exhibits to return to the full list. Show details opens the
  selected file's information on smaller screens.
- In Batch, select Review Annex A to check the list before saving.
- To find a file in a long batch, type in the search box above it or press
  Ctrl+F. Only the rows whose file name, header, output name, description or
  citation contain every word you type stay on show. Press Esc to see every
  row again. Convert all, Number files and Annex A still cover the whole
  list. Select all ticks only the rows on show, and the count beside the
  search box says how many ticked rows are hidden. Move up and Move down
  wait until you clear the search.
- Rest the mouse on a column heading, button or option for a short
  explanation.
- Drag files or folders from File Explorer onto the window instead of using
  Add files. To add an email from Outlook, save it first (drag it to a folder
  or use File > Save As), then add the saved file.
- Each file in a batch shows a coloured tag for its type (PDF, DOC, XLS, PPT,
  MAIL, IMG) and a status with an icon: Pending, Converting, Saved, Saved with
  warnings or Failed.
- While a batch converts, the taskbar button fills up. If you are working in
  another window when it finishes, Windows shows a short notice.
- When it finishes, a panel beside Convert all says what was saved, with Open
  folder, Open annex and Start a new batch. If a file fails, the summary says
  what to do next. Copy details copies the summary, for example to email IT.
- Keyboard: Ctrl+O adds files, Ctrl+Enter converts, Ctrl+F searches a batch,
  Alt+Up and Alt+Down move the ticked rows, and Delete removes the ticked
  rows from the list.
- The Help menu has How it works, the full guide, the keyboard shortcuts and
  About.
- The app remembers the annex option, the Excel options and the last
  numbering style (for example Annex 001) between sessions.

Convert one file

1. Select Convert one file, then Choose file to pick a local file, or drag
   the file onto the window.
2. Type an optional exhibit header. The suggested PDF filename follows what you
   type in the header. Once you edit the name yourself, it stays under your
   control. Leave the header empty to keep the original filename with .pdf.
   Description for the annex is filled in from the file: Email from (sender)
   to (recipients), dated (date) for emails, otherwise the document title or
   the file name. Type over it to change it.
   Choose Generate preview to see the first page. Click it to enlarge it.
   Switch to Annex A to see the entry. A preview saves no output files.
3. Check the output folder or choose another with Browse. The ordinary default
   is a Converted folder beside the original. For recognized cloud-sync folders,
   the app uses a separate Converted folder in your local Windows app data.
4. Select Convert. If the name is already in use, the app asks before replacing
   that PDF. It protects the input even if you pick it as the destination.
   While "Convert also saves the annex" is checked, Convert also saves
   Annex A - List of exhibits.docx with the description in the output folder.
5. Select Open output folder to find the exhibit.

Convert a batch

1. Select Convert a batch. Use Add files or Add folder as often as needed,
   or drag files and folders onto the window.
   Each folder adds its files directly, excluding subfolders. Adding more
   keeps your edits and output folder. The same file path is listed only once.
2. Enter the header and output filename for each file. Set one output folder
   for the batch. If a name is already in use, the batch uses (2), (3), and so on.
3. Click Remove on one row, check multiple rows and click Remove selected,
   or use Clear list to start over. These actions only change the list.
4. Check the rows you want and click Convert selected. Use Select all to
   check or uncheck the entire list. Convert all processes every row regardless
   of checkmarks, including any previously converted files.
5. Progress, summary and log cover only the files in this run. Unchecked
   rows keep their previous status when you use Convert selected.
6. Description for the annex is filled in for each file, the same way as for
   one file. Type over any description. It moves with its row.
   Save annex saves Annex A - List of exhibits.docx in the output folder at
   any time, with one numbered entry per file in the order of the list.
   While "Convert all also saves the annex" is checked, Convert all saves it
   too. Convert selected never does. An existing annex is never replaced;
   the new one gets a suffix such as (2). The app remembers the choice
   for next time.
   When the headers or names from Number files run on from another number,
   such as Annex 010, Annex 011, the annex starts at 10 too.
7. Each time the annex is saved, the summary shows an Annex A check: how
   many exhibits it lists, how many were converted, and which have no PDF.
   An entry whose file failed to convert is marked [File not converted] in
   the annex. If a PDF's header carries a different number from its annex
   entry, the check says so. Save annex asks before saving when the check
   finds something, so you can fix it first.

Build exhibit list from report

1. Choose a Word report (.docx) and the case folder. For a synced SharePoint
   library, select the library and then Browse to the folder. Keep the files
   available locally. Find citations includes subfolders and skips online-only
   files. The converter reads local copies without contacting SharePoint.
   It ignores the Converted folder directly inside the case folder, saved
   exhibit lists and conversion logs, because the app created those files.
   No report yet? Choose A list I made and pick a Notepad (.txt) or Word
   (.docx) file with one citation per line, such as Payment ledger, p. 3.
   Brackets and bold are not needed. Numbers or bullets typed at the start
   of a line are ignored. The list order becomes the exhibit order, and
   step 2 does not apply.
2. Put citations in round brackets and bold at least part of the citation.
   Separate two sources with a semicolon. The app reads tables and follows
   footnotes where they are referenced. A repeated source keeps its first
   wording and number, even when page or paragraph references differ.
   References lists pages and paragraphs in report order. Unspecified means
   the citation has no page or paragraph. Times cited counts every occurrence
   of that wording, including repeats of the same page.
3. Check each suggested file. Matches use filenames, email subjects and
   available document titles. Use the dropdown to correct a match or pick
   No file. Untick notes to remove them from the list and close the gaps.
   When only one file contains every word of the citation, the app picks it.
   Unclear (2) means two files fit equally well, for example two transcripts
   for Transcript of interview, or a Word file and its PDF copy. The app
   leaves the file unassigned. The possible matches appear first after
   No file. Choose the correct file.
   Shared means different wordings point to one file. Check each flagged row.
   Each wording has its own count. They share a number and produce one PDF.
   Repeat of Exhibit 2 means the report cites the same document again with
   other words around it, such as "see also", page numbers or a comment
   after "in which". The app joins it to Exhibit 2, with the same file and
   number. Repeat of Exhibit 2 · Check means the match is close but not
   exact, for example "Transcripts of" for "Transcript of", or the bracket
   also names other documents. Look at those rows. If a repeat is wrong,
   open its file list and choose "Not a repeat". It becomes its own exhibit
   and you choose its file. Choosing a different file does the same. The
   summary line counts the repeats and how many need checking.
4. The row under the mouse is tinted. Click anywhere in a row to select it.
   It stays highlighted, so you can see which file and match belong to it.
   To change the order, click Move up or Move down.
   Add citation adds one the app missed. Type it as written in the report,
   add the page if you like and choose its file. It goes after the selected
   row and is marked Manual.
   Save list writes a new Exhibit list.xlsx in the case folder. If the name
   is taken, the app adds a suffix. It includes References, Times cited and
   Match. OneDrive can sync this list and its paths.
5. Send to converter opens the batch. If some exhibits have no file, a
   scrolling list shows them first. Go back stays on the review so you can
   fix them. Continue opens the batch. Each shared file is sent once.
   Exhibit 01.pdf is stamped Exhibit 1. At 100 exhibits filenames use three
   digits. Check the folder and names before clicking Convert all.
6. The batch shows every exhibit in report order, with its first citation in
   the first column and how many more cite the same file. Rest the mouse on
   it to see them all. Exhibits without a file are greyed out, keep their
   numbers and are not converted. Choose a file from the list in the
   Original file name column to fix one there. Possible matches come first.
   The row becomes a normal exhibit and the review is updated too. You can
   type its header and output name even before it has a file. Moving a row renumbers the header and output
   name of every exhibit, and the review follows the same order. A header
   or output name you typed yourself stays as you typed it. Remove unticks
   that exhibit in the review and closes the gap. Clear list leaves the
   review as it was.
   Files the report does not cite can still be added with Add files, Add
   folder or by dragging them in. The app asks how:
     Add as exhibits (recommended) numbers them after the report's exhibits,
     for example Exhibit 6. Annex A and the exhibit list include them, and
     the review shows them as "(Not cited in the report)" with Match Added.
     Convert only converts them under their own names with no exhibit
     number. Annex A does not list them, the batch shows Not in Annex A
     beside them, and the Annex A check names them.
7. Back to exhibit list returns to the review as you left it. Change what
   you missed and click Send to converter again. Names you typed and the
   output folder are kept. Home and then Build exhibit list from report also
   return to it. Change inputs starts a new review.
8. Rest the mouse on a file to see what it is. A small box shows the file
   type and its main details: sender, recipients, date and subject for
   emails; title, pages and opening text for documents; sheets for
   spreadsheets; slides for presentations; size and date taken for images.
   It works on a chosen file, on the files in the open dropdown list, on
   Unused files and on rows in the batch. Older .doc, .xls and .ppt files
   show their details only. Files that are online-only in OneDrive show
   Not on this computer and are not downloaded. The box closes when the
   mouse moves away.
9. Description for the annex is filled in for each exhibit in the batch.
   It starts from the citation wording in the report, without page numbers
   or comments such as "in which…". For emails it reads Email from (sender)
   to (recipients), dated (date). Check marks a description to look at, for
   example when the wording was shortened, the citation may name more than
   one document, the dates differ or there is no file. Rest the mouse on the
   row to see why. Type over any description to change it. Your wording is
   kept when you move rows or go back to the exhibit list.
10. Convert all also saves Annex A - List of exhibits.docx in the output
   folder. It lists every exhibit in order, including exhibits without a
   file, under the heading ANNEX A: LIST OF EXHIBITS. It uses the report's
   font. Exhibits without a file keep their number and are marked
   [File not available], and a file that failed to convert is marked
   [File not converted], so the annex never suggests a PDF that does not
   exist. The summary starts with an Annex A check of what it lists. Save annex saves it without converting, from the batch to the
   output folder or from the review to the case folder. An existing annex
   is never replaced; the new one gets a suffix such as (2). Save list also
   adds the descriptions to the Excel list.

Arrange and number a batch (optional)

1. Drag an original file name up or down. To move several together, check
   their rows and use Move up or Move down. Each file keeps its own settings.
2. Click Number files. Type the first name with a number at the end.
   Annex 001 gives Annex 001.pdf, Annex 002.pdf and so on. Exhibit 9 gives
   Exhibit 9.pdf, Exhibit 10.pdf and so on.
3. Choose All files or Selected only. If any files are checked, the preview
   starts with those files in list order. Check the header option only if
   you want to replace their PDF headers with the names without .pdf.
4. Review the new names. Cancel keeps everything as it was. Apply names
   replaces the output names shown in the preview. It does not convert or
   rename any originals. You can still edit the fields before conversion.
5. Numbering runs once. If you later move or add files, use Number files
   again to create a new sequence. Existing PDFs keep the usual duplicate
   protection, so a name already in use may get a suffix such as (2).

SharePoint folders (optional)

After selecting files on either screen, choose a library from SharePoint
folders beside Browse. Browse then opens there so you can pick a case folder.
You can also paste a full local folder path. The list refreshes each time
you open a conversion screen. It uses local Windows OneDrive sync entries.
Personal folders, missing folders and unrecognized library URLs are omitted.
If no libraries are found, you can still use Browse for local folders.

OneDrive can upload everything saved in a synced folder, including attachments
inside PDFs and the batch log. For a batch with saved PDFs in a recognized
SharePoint library, the upload notice appears in the status line and the batch
summary window. It is omitted from the log and single-file results. The app
does not check whether OneDrive is running or has completed the upload.

Excel

The three Excel checkboxes control hidden sheets, rows and columns separately.
They appear when the list has an Excel file, and the app remembers them.
All three are checked by default. Clear a box to leave that kind of item hidden
in the PDF. Each printed sheet is fitted to one page across and may use several
pages down. Wide sheets use landscape. The app uses the whole sheet instead of
limiting the exhibit to an old print range. It never saves changes to the workbook.

Email and attachments

The app prints an Outlook-style layout with the sender, message details,
attachment names and body. It reads .msg and .eml locally, including HTML,
plain text and rich text. It displays locally stored inline images and leaves
remote images out. The exhibit contains the original attachments as separate
files. Attachments are not converted to PDF pages.

Open the exhibit in Adobe Acrobat Reader. Open the file by double-clicking its
name on the email page or use the Attachments panel to see and save the files.
Reader may prompt before opening a file, or prevent opening certain file types.
The native application for that file type must be installed to open it.

If an email looks different from Outlook and you need Outlook's own appearance,
you can print the saved message yourself from classic Outlook while offline and
use the resulting PDF as the source. That manual print route adds the exhibit
header to the supplied PDF. It only carries attachments already embedded in that
PDF. The app does not open or change your Outlook mailbox.

What stays on your computer

The app creates temporary copies and saves PDFs, batch logs and any Excel
list you request. It does not upload evidence, fetch email resources, send telemetry
of its own, or run downloads during conversion. Its private Edge session blocks
page requests. Its private LibreOffice session turns off macro execution, active
content and link refresh. To start faster, it keeps one prepared LibreOffice
settings folder under Exhibit PDF Converter in your local Windows app data.
That folder is made from a one-line text file and holds no evidence.
Keep confidential output outside synced folders.
The app blocks network shares and common cloud destinations except recognized
SharePoint libraries you choose. It rejects inputs Windows marks as needing
an online download. Folder detection cannot identify every sync service.

Supported formats and limits

Outlook .msg and .eml, Word .doc and .docx, Excel .xls and .xlsx, PowerPoint
.ppt and .pptx, OpenDocument .odt, .ods, .odp and .odg (and their templates),
RTF, TXT, CSV, JPG, PNG, TIFF and PDF.

The exhibit header is centered, bold, searchable and added to every page. The
page size stays the same. Photos and scanned pages stay images. The app does not
add an OCR text layer. An encrypted PDF needs an unlocked copy first. A digital
signature on an input PDF applies to the original, not the new exhibit.

LibreOffice can reflow certain Office files or substitute fonts. A nested MSG
keeps its exact bytes if the message stores them as a file. If Outlook stored it
as a nested object instead, the app reports that it had to reconstruct an MSG
from that object. Missing attachment data is reported separately.

Troubleshooting

If Start Converter.bat says setup is missing, run Setup.bat again. LibreOffice
must include its Python support. An unusually slow Office file is stopped after
three minutes so the batch can continue. Check the summary for the error and select
a different output name if a PDF reader has the file open.

If a citation is missing, check that it uses round brackets and that some
of the citation is bold. If the proposed file is wrong, pick the correct
file from the Matched file dropdown. Check that the case folder contains
a local copy of the source, including any files in synced subfolders.
