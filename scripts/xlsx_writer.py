"""Minimal .xlsx writer using only the Python standard library (zipfile + string
templates). No external dependencies (openpyxl etc.) required - built because the
sandbox has no internet access to install packages.

Supports: multiple sheets, string/number/date cells, basic formulas (written as
formula + a precomputed cached value so Excel/LibreOffice shows a value immediately
even before recalculation), and column widths.
"""
import zipfile
import re
from datetime import date, datetime
from xml.sax.saxutils import escape as xml_escape

EXCEL_EPOCH = date(1899, 12, 30)


def col_num_to_letters(n):
    s = ''
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def date_to_serial(d):
    if isinstance(d, datetime):
        d = d.date()
    return (d - EXCEL_EPOCH).days


class SheetData:
    def __init__(self, name):
        self.name = name
        self.rows = {}  # row_num -> {col_num: cell}
        self.col_widths = {}  # col_num -> width
        self.max_col = 0
        self.max_row = 0

    def set_col_width(self, col_num, width):
        self.col_widths[col_num] = width

    def cell(self, row_num, col_num, value=None, formula=None, style=None, cell_type=None):
        self.rows.setdefault(row_num, {})
        self.rows[row_num][col_num] = {
            'value': value,
            'formula': formula,
            'style': style,
            'type': cell_type,
        }
        self.max_col = max(self.max_col, col_num)
        self.max_row = max(self.max_row, row_num)


class XlsxWriter:
    def __init__(self):
        self.sheets = []  # list of SheetData

    def add_sheet(self, name):
        sd = SheetData(name)
        self.sheets.append(sd)
        return sd

    def _build_cell_xml(self, row_num, col_num, cell):
        ref = f"{col_num_to_letters(col_num)}{row_num}"
        style = cell.get('style')
        s_attr = f' s="{style}"' if style else ''
        value = cell.get('value')
        formula = cell.get('formula')
        ctype = cell.get('type')

        if formula is not None:
            f_xml = xml_escape(formula)
            v_xml = ''
            if value is not None:
                v_xml = f"<v>{xml_escape(str(value))}</v>"
            return f'<c r="{ref}"{s_attr}><f>{f_xml}</f>{v_xml}</c>'

        if value is None:
            return f'<c r="{ref}"{s_attr}/>'

        if ctype == 'date':
            serial = date_to_serial(value) if isinstance(value, (date, datetime)) else value
            return f'<c r="{ref}"{s_attr}><v>{serial}</v></c>'
        if ctype == 'number' or isinstance(value, (int, float)):
            return f'<c r="{ref}"{s_attr}><v>{value}</v></c>'
        # default: inline string (avoids needing a shared-strings table)
        text = xml_escape(str(value))
        return f'<c r="{ref}"{s_attr} t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>'

    def _build_sheet_xml(self, sd):
        rows_xml = []
        max_row = sd.max_row
        for rn in range(1, max_row + 1):
            row_cells = sd.rows.get(rn, {})
            if not row_cells:
                continue
            cells_xml = []
            for cn in sorted(row_cells.keys()):
                cells_xml.append(self._build_cell_xml(rn, cn, row_cells[cn]))
            rows_xml.append(f'<row r="{rn}">' + ''.join(cells_xml) + '</row>')

        cols_xml = ''
        if sd.col_widths:
            col_entries = []
            for cn in sorted(sd.col_widths.keys()):
                w = sd.col_widths[cn]
                col_entries.append(f'<col min="{cn}" max="{cn}" width="{w}" customWidth="1"/>')
            cols_xml = '<cols>' + ''.join(col_entries) + '</cols>'

        dim_ref = f"A1:{col_num_to_letters(max(sd.max_col,1))}{max(max_row,1)}"

        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f'<dimension ref="{dim_ref}"/>'
            '<sheetViews><sheetView workbookViewId="0"/></sheetViews>'
            '<sheetFormatPr defaultRowHeight="15"/>'
            f'{cols_xml}'
            '<sheetData>' + ''.join(rows_xml) + '</sheetData>'
            '</worksheet>'
        )

    def _build_styles_xml(self):
        # A minimal styles table: 0=default, 1=bold header, 2=date format
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts>'
            '<fonts count="2">'
            '<font><sz val="11"/><name val="Calibri"/></font>'
            '<font><b/><sz val="11"/><name val="Calibri"/></font>'
            '</fonts>'
            '<fills count="2">'
            '<fill><patternFill patternType="none"/></fill>'
            '<fill><patternFill patternType="solid"><fgColor rgb="FFD9E1F2"/><bgColor indexed="64"/></patternFill></fill>'
            '</fills>'
            '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="4">'
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
            '<xf numFmtId="0" fontId="1" fillId="1" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
            '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumFmt="1"/>'
            '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
            '</cellXfs>'
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            '</styleSheet>'
        )

    def save(self, path):
        n = len(self.sheets)
        with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
            z.writestr('[Content_Types].xml', self._content_types(n))
            z.writestr('_rels/.rels', self._root_rels())
            z.writestr('xl/workbook.xml', self._workbook_xml())
            z.writestr('xl/_rels/workbook.xml.rels', self._workbook_rels(n))
            z.writestr('xl/styles.xml', self._build_styles_xml())
            for i, sd in enumerate(self.sheets, start=1):
                z.writestr(f'xl/worksheets/sheet{i}.xml', self._build_sheet_xml(sd))

    def _content_types(self, n):
        overrides = ''.join(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            for i in range(1, n + 1)
        )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            + overrides +
            '</Types>'
        )

    def _root_rels(self):
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            '</Relationships>'
        )

    def _workbook_xml(self):
        sheets_xml = ''.join(
            f'<sheet name="{xml_escape(sd.name)}" sheetId="{i}" r:id="rId{i}"/>'
            for i, sd in enumerate(self.sheets, start=1)
        )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<sheets>' + sheets_xml + '</sheets>'
            '<calcPr calcId="0" fullCalcOnLoad="1"/>'
            '</workbook>'
        )

    def _workbook_rels(self, n):
        rels = ''.join(
            f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
            for i in range(1, n + 1)
        )
        style_rel = f'<Relationship Id="rId{n+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + rels + style_rel +
            '</Relationships>'
        )
