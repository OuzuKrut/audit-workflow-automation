# -*- coding: utf-8 -*-
"""Create real Excel .xlsx files with the Python standard library only.

No artifact-tool or spreadsheet package is required. Small compatibility surface
for the report-building code shipped with this offline insurance workflow.
"""
from __future__ import annotations

from copy import deepcopy
from datetime import date, datetime
from pathlib import Path
import io
import re
import zipfile
import xml.etree.ElementTree as ET

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
P_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
ET.register_namespace('', NS)
ET.register_namespace('r', R_NS)


def x(tag):
    return '{%s}%s' % (NS, tag)


def cell_ref(row, col):
    n = col + 1
    s = ''
    while n:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return f'{s}{row + 1}'


def col_index(s):
    n = 0
    for c in s.upper():
        n = n * 26 + ord(c) - 64
    return n - 1


def parse_cell(s):
    m = re.fullmatch(r'([A-Z]+)([1-9]\d*)', s.upper())
    if not m:
        raise ValueError('Geçersiz hücre: ' + s)
    return int(m.group(2)) - 1, col_index(m.group(1))


def parse_range(address):
    a, sep, b = address.upper().partition(':')
    if not sep:
        r, c = parse_cell(a)
        return r, c, r, c, 'cells'
    if re.fullmatch(r'[A-Z]+', a) and re.fullmatch(r'[A-Z]+', b):
        return 0, col_index(a), 0, col_index(b), 'columns'
    r1, c1 = parse_cell(a)
    r2, c2 = parse_cell(b)
    if r2 < r1 or c2 < c1:
        raise ValueError('Ters Excel aralığı: ' + address)
    return r1, c1, r2, c2, 'cells'


class RangeFormat:
    def __init__(self, rng):
        object.__setattr__(self, '_range', rng)

    def __setattr__(self, name, value):
        if name == 'column_width':
            for c in range(self._range.c1, self._range.c2 + 1):
                self._range.sheet.widths[c] = float(value)
        elif name == 'row_height':
            for r in range(self._range.r1, self._range.r2 + 1):
                self._range.sheet.heights[r] = float(value)
        else:
            if name not in ('fill', 'font', 'wrap_text', 'horizontal_alignment'):
                raise AttributeError('Unsupported format ' + name)
            for r, c in self._range.cells():
                self._range.sheet.styles.setdefault((r, c), {})[name] = deepcopy(value)

    def update(self, settings):
        for k, v in settings.items():
            setattr(self, k, v)


class Range:
    def __init__(self, sheet, r1, c1, r2, c2, mode='cells'):
        self.sheet, self.r1, self.c1, self.r2, self.c2, self.mode = sheet, r1, c1, r2, c2, mode
        self._format = RangeFormat(self)

    def cells(self):
        if self.mode == 'columns':
            raise ValueError('Sütun aralığı yalnızca sütun genişliği için kullanılır.')
        for row in range(self.r1, self.r2 + 1):
            for col in range(self.c1, self.c2 + 1):
                yield row, col

    @property
    def format(self):
        return self._format

    @format.setter
    def format(self, settings):
        self._format.update(settings)

    @property
    def values(self):
        return [[self.sheet.cells.get((r,c)) for c in range(self.c1,self.c2+1)]
                for r in range(self.r1,self.r2+1)]

    @values.setter
    def values(self, values):
        if len(values) != self.r2 - self.r1 + 1:
            raise ValueError('Satır sayısı aralıkla uyuşmuyor.')
        for r, vals in enumerate(values, self.r1):
            if len(vals) != self.c2 - self.c1 + 1:
                raise ValueError('Sütun sayısı aralıkla uyuşmuyor.')
            for c, value in enumerate(vals, self.c1):
                if value is not None:
                    self.sheet.cells[(r,c)] = value

    def set_number_format(self, fmt):
        for r, c in self.cells():
            self.sheet.styles.setdefault((r,c), {})['number_format'] = fmt


class TableCollection:
    def __init__(self, sheet):
        self.sheet = sheet
    def add(self, address, has_headers=True, name=None):
        # Excel-native AutoFilter: dropdowns work with no external dependencies.
        if not has_headers:
            raise ValueError('Başlık satırı bekleniyor.')
        parse_range(address)
        self.sheet.auto_filter = address


class FreezePanes:
    def __init__(self, sheet):
        self.sheet = sheet
    def freeze_rows(self, n):
        self.sheet.frozen_rows = n


class Sheet:
    def __init__(self, name):
        self.name = name
        self.cells = {}
        self.styles = {}
        self.widths = {}
        self.heights = {}
        self.frozen_rows = 0
        self.auto_filter = None
        self.tables = TableCollection(self)
        self.freeze_panes = FreezePanes(self)
    def get_range(self, address):
        return Range(self, *parse_range(address))
    def get_range_by_indexes(self, row, col, rows, cols):
        return Range(self, row, col, row + rows - 1, col + cols - 1)


class Sheets:
    def __init__(self):
        self.items = []
    def add(self, name):
        if len(name) > 31 or any(ch in name for ch in '[]:*?/\\'):
            raise ValueError('Geçersiz Excel sekmesi adı: ' + name)
        if any(s.name.casefold() == name.casefold() for s in self.items):
            raise ValueError('Çift sekme adı: ' + name)
        sheet = Sheet(name)
        self.items.append(sheet)
        return sheet


class Workbook:
    def __init__(self):
        self.worksheets = Sheets()
    @classmethod
    def create(cls):
        return cls()


def a1range(sheet):
    used = set(sheet.cells) | set(sheet.styles)
    if not used:
        return 'A1'
    max_row = max(p[0] for p in used)
    max_col = max(p[1] for p in used)
    return f'A1:{cell_ref(max_row, max_col)}'


def hexrgb(value):
    v = str(value).strip().lstrip('#').upper()
    if len(v) == 6 and all(c in '0123456789ABCDEF' for c in v):
        return 'FF' + v
    return 'FF000000'


class StyleBook:
    def __init__(self):
        self.fonts = [(False, 'FF000000')]
        self.fills = [None, 'gray125']
        self.nums = []
        self.styles = [(0, 0, 0, False, None)]

    def style(self, setting):
        if not setting:
            return 0
        ft = setting.get('font') or {}
        font = (bool(ft.get('bold', False)), hexrgb(ft.get('color', '#000000')))
        if font not in self.fonts:
            self.fonts.append(font)
        font_id = self.fonts.index(font)
        fill = hexrgb(setting['fill']) if setting.get('fill') else None
        if fill is not None and fill not in self.fills:
            self.fills.append(fill)
        fill_id = self.fills.index(fill) if fill is not None else 0
        fmt = setting.get('number_format')
        if fmt and fmt not in self.nums:
            self.nums.append(fmt)
        num_id = 164 + self.nums.index(fmt) if fmt else 0
        item = (font_id, fill_id, num_id, bool(setting.get('wrap_text', False)), setting.get('horizontal_alignment'))
        if item not in self.styles:
            self.styles.append(item)
        return self.styles.index(item)

    def to_xml(self):
        root = ET.Element(x('styleSheet'))
        if self.nums:
            nums = ET.SubElement(root, x('numFmts'), count=str(len(self.nums)))
            for n, fmt in enumerate(self.nums):
                ET.SubElement(nums, x('numFmt'), numFmtId=str(164+n), formatCode=fmt)
        fonts = ET.SubElement(root, x('fonts'), count=str(len(self.fonts)))
        for is_bold, rgb in self.fonts:
            f = ET.SubElement(fonts, x('font'))
            ET.SubElement(f, x('sz'), val='11')
            ET.SubElement(f, x('name'), val='Calibri')
            if is_bold:
                ET.SubElement(f, x('b'))
            ET.SubElement(f, x('color'), rgb=rgb)
        fills = ET.SubElement(root, x('fills'), count=str(len(self.fills)))
        for fill in self.fills:
            el = ET.SubElement(fills, x('fill'))
            if fill is None:
                ET.SubElement(el, x('patternFill'), patternType='none')
            elif fill == 'gray125':
                ET.SubElement(el, x('patternFill'), patternType='gray125')
            else:
                pattern = ET.SubElement(el, x('patternFill'), patternType='solid')
                ET.SubElement(pattern, x('fgColor'), rgb=fill)
                ET.SubElement(pattern, x('bgColor'), indexed='64')
        borders = ET.SubElement(root, x('borders'), count='1')
        ET.SubElement(borders, x('border'))
        style_xfs = ET.SubElement(root, x('cellStyleXfs'), count='1')
        ET.SubElement(style_xfs, x('xf'), numFmtId='0', fontId='0', fillId='0', borderId='0')
        xfs = ET.SubElement(root, x('cellXfs'), count=str(len(self.styles)))
        for font, fill, num, wrap, align in self.styles:
            kw = dict(numFmtId=str(num), fontId=str(font), fillId=str(fill), borderId='0', xfId='0')
            if font: kw['applyFont'] = '1'
            if fill: kw['applyFill'] = '1'
            if num: kw['applyNumberFormat'] = '1'
            if wrap or align: kw['applyAlignment'] = '1'
            xf = ET.SubElement(xfs, x('xf'), **kw)
            if wrap or align:
                ak = {}
                if wrap: ak['wrapText'] = '1'
                if align: ak['horizontal'] = align
                ET.SubElement(xf, x('alignment'), **ak)
        styles = ET.SubElement(root, x('cellStyles'), count='1')
        ET.SubElement(styles, x('cellStyle'), name='Normal', xfId='0', builtinId='0')
        return ET.tostring(root, encoding='utf-8', xml_declaration=True)


def sheet_xml(sheet, style_book):
    root = ET.Element(x('worksheet'))
    ET.SubElement(root, x('dimension'), ref=a1range(sheet))
    if sheet.frozen_rows:
        views = ET.SubElement(root, x('sheetViews'))
        view = ET.SubElement(views, x('sheetView'), workbookViewId='0')
        ET.SubElement(view, x('pane'), ySplit=str(sheet.frozen_rows),
                      topLeftCell=f'A{sheet.frozen_rows+1}', activePane='bottomLeft', state='frozen')
        ET.SubElement(view, x('selection'), pane='bottomLeft', activeCell=f'A{sheet.frozen_rows+1}', sqref=f'A{sheet.frozen_rows+1}')
    ET.SubElement(root, x('sheetFormatPr'), defaultRowHeight='15')
    if sheet.widths:
        cols = ET.SubElement(root, x('cols'))
        for c, width in sorted(sheet.widths.items()):
            ET.SubElement(cols, x('col'), min=str(c+1), max=str(c+1), width=str(width), customWidth='1')
    data = ET.SubElement(root, x('sheetData'))
    all_cells = set(sheet.cells) | set(sheet.styles)
    groups = {}
    for r, c in all_cells:
        groups.setdefault(r, []).append(c)
    epoch = datetime(1899, 12, 30)
    for r in sorted(groups):
        attrs = {'r': str(r+1)}
        if r in sheet.heights:
            attrs.update(ht=str(sheet.heights[r]), customHeight='1')
        row_el = ET.SubElement(data, x('row'), **attrs)
        for c in sorted(groups[r]):
            val = sheet.cells.get((r,c))
            style = style_book.style(sheet.styles.get((r,c)))
            cell = ET.SubElement(row_el, x('c'), r=cell_ref(r,c), s=str(style))
            if val is None:
                continue
            if isinstance(val, (datetime, date)):
                dt = datetime.combine(val, datetime.min.time()) if isinstance(val, date) and not isinstance(val, datetime) else val
                ET.SubElement(cell, x('v')).text = str((dt - epoch).total_seconds() / 86400)
            elif isinstance(val, bool):
                cell.set('t', 'b')
                ET.SubElement(cell, x('v')).text = '1' if val else '0'
            elif isinstance(val, (int,float)):
                ET.SubElement(cell, x('v')).text = str(val)
            else:
                cell.set('t', 'inlineStr')
                inline = ET.SubElement(cell, x('is'))
                t = ET.SubElement(inline, x('t'))
                t.text = str(val)
                if str(val).strip() != str(val):
                    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    if sheet.auto_filter:
        ET.SubElement(root, x('autoFilter'), ref=sheet.auto_filter)
    return ET.tostring(root, encoding='utf-8', xml_declaration=True)


class Exported:
    def __init__(self, wb):
        self.wb = wb
    def save(self, path):
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        wb = self.wb
        if not wb.worksheets.items:
            raise ValueError('Excel çalışma kitabı boş olamaz.')
        styles = StyleBook()
        sheets_xml = [sheet_xml(s,styles) for s in wb.worksheets.items]
        wb_root = ET.Element(x('workbook'))
        ET.SubElement(wb_root, x('bookViews')).append(ET.Element(x('workbookView'), {'activeTab':'0'}))
        shs = ET.SubElement(wb_root, x('sheets'))
        for idx, s in enumerate(wb.worksheets.items, 1):
            ET.SubElement(shs, x('sheet'), name=s.name, sheetId=str(idx), **{'{%s}id' % R_NS: 'rId'+str(idx)})
        wb_rels = ET.Element('Relationships', xmlns=P_NS)
        for idx, _ in enumerate(wb.worksheets.items, 1):
            ET.SubElement(wb_rels, 'Relationship', Id='rId'+str(idx),
                          Type=R_NS+'/worksheet', Target='worksheets/sheet%d.xml'%idx)
        ET.SubElement(wb_rels, 'Relationship', Id='rId'+str(len(sheets_xml)+1),
                      Type=R_NS+'/styles', Target='styles.xml')
        root_rels = ET.Element('Relationships', xmlns=P_NS)
        ET.SubElement(root_rels, 'Relationship', Id='rId1',
                      Type=R_NS+'/officeDocument', Target='xl/workbook.xml')
        content = ET.Element('Types', xmlns=CT_NS)
        ET.SubElement(content, 'Default', Extension='rels', ContentType='application/vnd.openxmlformats-package.relationships+xml')
        ET.SubElement(content, 'Default', Extension='xml', ContentType='application/xml')
        ET.SubElement(content, 'Override', PartName='/xl/workbook.xml', ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml')
        ET.SubElement(content, 'Override', PartName='/xl/styles.xml', ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml')
        for idx in range(1, len(sheets_xml)+1):
            ET.SubElement(content, 'Override', PartName='/xl/worksheets/sheet%d.xml'%idx,
                          ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml')
        with zipfile.ZipFile(path, mode='w', compression=zipfile.ZIP_DEFLATED) as archive:
            archive.writestr('[Content_Types].xml', ET.tostring(content, encoding='utf-8', xml_declaration=True))
            archive.writestr('_rels/.rels', ET.tostring(root_rels, encoding='utf-8', xml_declaration=True))
            archive.writestr('xl/workbook.xml', ET.tostring(wb_root, encoding='utf-8', xml_declaration=True))
            archive.writestr('xl/_rels/workbook.xml.rels', ET.tostring(wb_rels, encoding='utf-8', xml_declaration=True))
            archive.writestr('xl/styles.xml', styles.to_xml())
            for idx, content in enumerate(sheets_xml, 1):
                archive.writestr('xl/worksheets/sheet%d.xml'%idx, content)


class SpreadsheetFile:
    @staticmethod
    def export_xlsx(wb):
        return Exported(wb)
