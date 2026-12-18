"""Run only with LibreOffice's Python. The pipe connects to one private Office process."""

import csv
import json
import sys
import time
from pathlib import Path

import uno
from com.sun.star.beans import PropertyValue
from com.sun.star.connection import NoConnectException


def properties(**values):
    result = []
    for name, value in values.items():
        property_value = PropertyValue()
        property_value.Name = name
        property_value.Value = value
        result.append(property_value)
    return tuple(result)


def connect(pipe):
    context = uno.getComponentContext()
    resolver = context.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", context,
    )
    # A first start on a freshly installed copy can be slow while Windows scans its files.
    deadline = time.monotonic() + 120
    while True:
        try:
            remote = resolver.resolve(f"uno:pipe,name={pipe};urp;StarOffice.ComponentContext")
            return remote.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", remote)
        except NoConnectException:
            if time.monotonic() >= deadline:
                raise ValueError("The private LibreOffice session did not start.") from None
            time.sleep(0.2)


PAGE_PROPERTIES = (
    "LeftMargin", "RightMargin", "TopMargin", "BottomMargin", "PageStyleLayout",
    "CenterHorizontally", "CenterVertically", "PrintGrid", "PrintHeaders",
    "PrintAnnotations", "PrintObjects", "PrintCharts", "PrintDrawing", "PrintZeroValues",
    "HeaderIsOn", "FooterIsOn", "HeaderIsShared", "FooterIsShared",
    "RightPageHeaderContent", "LeftPageHeaderContent",
    "RightPageFooterContent", "LeftPageFooterContent",
)


def _sheet_width(sheet, end_column):
    # Scanning only used columns avoids walking the spreadsheet's full row grid.
    columns = sheet.getColumns()
    width = 0
    for index in range(end_column + 1):
        column = columns.getByIndex(index)
        if column.IsVisible:
            width += column.Width
    return width


def _show_dimensions(collection, last_index):
    for index in range(last_index + 1):
        dimension = collection.getByIndex(index)
        if not dimension.IsVisible:
            dimension.IsVisible = True


def prepare_workbook(document, hidden):
    sheets = document.getSheets()
    styles = document.getStyleFamilies().getByName("PageStyles")
    include_sheets, include_rows, include_columns = hidden
    for index in range(sheets.getCount()):
        sheet = sheets.getByIndex(index)
        if not sheet.IsVisible and not include_sheets:
            continue
        if include_sheets:
            sheet.IsVisible = True
        cursor = sheet.createCursor()
        cursor.gotoStartOfUsedArea(False)
        cursor.gotoEndOfUsedArea(True)
        used = cursor.getRangeAddress()
        if include_rows:
            _show_dimensions(sheet.getRows(), used.EndRow)
        if include_columns:
            _show_dimensions(sheet.getColumns(), used.EndColumn)

        original = styles.getByName(sheet.PageStyle)
        stem = f"Exhibit print {index + 1}"
        name = stem
        count = 2
        while styles.hasByName(name):
            name = f"{stem} ({count})"
            count += 1
        style = document.createInstance("com.sun.star.style.PageStyle")
        styles.insertByName(name, style)
        for key in PAGE_PROPERTIES:
            value = original.getPropertyValue(key)
            if value is not None:
                style.setPropertyValue(key, value)

        short, long = sorted((original.Width, original.Height))
        if short <= 0 or long <= 0:
            short, long = 21000, 29700
        wide = original.IsLandscape or _sheet_width(sheet, used.EndColumn) > (
            short - style.LeftMargin - style.RightMargin
        )
        style.IsLandscape = wide
        style.Width, style.Height = (long, short) if wide else (short, long)
        style.ScaleToPagesX = 1
        style.ScaleToPagesY = 0
        sheet.PageStyle = name
        sheet.removeAllManualPageBreaks()
        sheet.setPrintAreas((used,))


def import_options(source):
    if source.suffix == ".txt":
        return {"FilterName": "Text (encoded)", "FilterOptions": "UTF8,LF"}
    if source.suffix == ".csv":
        with source.open(encoding="utf-8", newline="") as stream:
            sample = stream.read(8192)
        try:
            delimiter = csv.Sniffer().sniff(sample, delimiters=",;\t").delimiter
        except csv.Error:
            delimiter = ","
        # Token 13 disables evaluation of imported formulas.
        options = f"{ord(delimiter)},34,76,1,,0,false,false,false,false,false,0,false,false"
        return {"FilterName": "Text - txt - csv (StarCalc)", "FilterOptions": options}
    return {}


def run(job):
    desktop = connect(job["pipe"])
    source = Path(job["source"])
    document = None
    try:
        document = desktop.loadComponentFromURL(
            uno.systemPathToFileUrl(str(source)), "_blank", 0,
            properties(Hidden=True, ReadOnly=False, Silent=True, MacroExecutionMode=0,
                       UpdateDocMode=0, **import_options(source)),
        )
        if document is None:
            raise ValueError("The document is damaged, encrypted, or unsupported.")
        target = job["filter"]
        options = {"FilterName": target, "Overwrite": False}
        if target == "calc_pdf_Export":
            prepare_workbook(document, job["hidden"])
            options["FilterData"] = properties(SinglePageSheets=False, ExportBookmarks=True)
        elif target == "impress_pdf_Export":
            options["FilterData"] = properties(ExportHiddenSlides=True, ExportNotesPages=False)
        document.storeToURL(uno.systemPathToFileUrl(job["output"]), properties(**options))
    finally:
        if document is not None:
            document.dispose()
        desktop.terminate()


if __name__ == "__main__":
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    try:
        run(json.loads(Path(sys.argv[1]).read_text(encoding="utf-8")))
    except Exception as error:
        print(str(error) or type(error).__name__, file=sys.stderr)
        sys.exit(1)
