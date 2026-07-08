import zipfile
import re
import xml.etree.ElementTree as ET
from datetime import date, timedelta, datetime

NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
EPOCH = date(1899, 12, 30)
TODAY = date(2026, 7, 8)

def col_letters_to_num(letters):
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - ord('A') + 1)
    return n

def num_to_col_letters(n):
    s = ''
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s

def split_ref(ref):
    m = re.match(r'([A-Z]+)(\d+)', ref)
    return m.group(1), int(m.group(2))

class Workbook:
    def __init__(self, path):
        self.z = zipfile.ZipFile(path)
        self._load_shared_strings()
        self._load_sheets_meta()

    def _load_shared_strings(self):
        self.shared = []
        try:
            ss_xml = self.z.read('xl/sharedStrings.xml')
        except KeyError:
            return
        root = ET.fromstring(ss_xml)
        for si in root.findall('m:si', NS):
            texts = si.findall('m:t', NS)
            if texts:
                self.shared.append(''.join(t.text or '' for t in texts))
            else:
                runs = si.findall('m:r', NS)
                s = ''
                for r in runs:
                    t = r.find('m:t', NS)
                    if t is not None and t.text:
                        s += t.text
                self.shared.append(s)

    def _load_sheets_meta(self):
        wb_xml = self.z.read('xl/workbook.xml')
        wb_root = ET.fromstring(wb_xml)
        sheets_el = wb_root.find('m:sheets', NS)
        rels_xml = self.z.read('xl/_rels/workbook.xml.rels')
        rels_root = ET.fromstring(rels_xml)
        rid_to_target = {}
        for rel in rels_root:
            rid_to_target[rel.get('Id')] = rel.get('Target')
        RID_NS = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
        self.sheets = []
        for s in sheets_el.findall('m:sheet', NS):
            name = s.get('name')
            state = s.get('state', 'visible')
            rid = s.get(RID_NS)
            target = rid_to_target.get(rid)
            self.sheets.append({'name': name, 'state': state, 'target': target})

    def cell_val(self, c):
        t = c.get('t')
        v = c.find('m:v', NS)
        if t == 's':
            if v is None or v.text is None:
                return None
            return self.shared[int(v.text)]
        if t == 'str':
            return v.text if v is not None else None
        if t == 'inlineStr':
            istr = c.find('m:is', NS)
            if istr is not None:
                tt = istr.find('m:t', NS)
                return tt.text if tt is not None else None
            return None
        if t == 'b':
            return bool(int(v.text)) if v is not None and v.text is not None else None
        # numeric or date-serial (no t attr)
        return v.text if v is not None else None

    def parse_sheet_rows(self, target):
        """Returns list of (row_num, {col_letter: value})"""
        path = 'xl/' + target if not target.startswith('xl/') else target
        sheet_xml = self.z.read(path)
        sroot = ET.fromstring(sheet_xml)
        sd = sroot.find('m:sheetData', NS)
        rows_out = []
        if sd is None:
            return rows_out
        for r in sd.findall('m:row', NS):
            rn = int(r.get('r'))
            rowdict = {}
            for c in r.findall('m:c', NS):
                ref = c.get('r')
                col_letters, _ = split_ref(ref)
                val = self.cell_val(c)
                if val is not None:
                    rowdict[col_letters] = val
            rows_out.append((rn, rowdict))
        return rows_out
