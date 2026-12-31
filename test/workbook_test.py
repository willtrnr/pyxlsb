import struct
import unittest
from io import BytesIO
from zipfile import ZipFile

from pyxlsb import Workbook, Worksheet, biff12


class SheetTargetTests(unittest.TestCase):
  def check_target(self, target, path):
    data = BytesIO()
    with ZipFile(data, 'w') as archive:
      archive.writestr('xl/_rels/workbook.bin.rels',
        '<Relationships><Relationship Id="r" Target="{}"/></Relationships>'.format(target))
      # A single sheet with relationship id "r" and sheet name "A".
      sheet = struct.pack('<III2sI2s', 0, 1, 1, b'r\x00', 1, b'A\x00')
      archive.writestr('xl/workbook.bin', struct.pack('<HB', biff12.SHEET, len(sheet)) + sheet)
      archive.writestr(path, b'')
      archive.writestr(path.rsplit('/', 1)[0] + '/_rels/sheet1.bin.rels',
        '<Relationships><Relationship Id="ref" Target="example"/></Relationships>')

    with Workbook(ZipFile(data)) as book:
      with book.get_sheet('A', rels=True) as sheet:
        self.assertEqual(sheet.rels['ref'], 'example')

  def test_relative(self):
    self.check_target('worksheets/sheet1.bin', 'xl/worksheets/sheet1.bin')

  def test_absolute(self):
    self.check_target('/xl/worksheets/sheet1.bin', 'xl/worksheets/sheet1.bin')

  def test_nested(self):
    self.check_target('parts/sheets/sheet1.bin', 'xl/parts/sheets/sheet1.bin')


class SheetMetadataTests(unittest.TestCase):
  def test_sheet_filters_preserve_workbook_indices(self):
    def wide(text):
      return struct.pack('<I', len(text)) + text.encode('utf-16-le')

    data = BytesIO()
    names = ['First', 'Hidden', 'VeryHidden', 'Chart', 'Last', 'ExtensionWorksheet', 'ExtensionChart']
    records = []
    relationships = []
    with ZipFile(data, 'w') as archive:
      for i, state in enumerate([0, 1, 2, 0, 0, 0, 0]):
        rid = 'rId%d' % (i + 1)
        kind = 'chartsheet' if names[i] in ('Chart', 'ExtensionChart') else 'worksheet'
        rel_type = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/' + kind
        if names[i].startswith('Extension'):
          rel_type = 'https://example.org/extensions/' + kind
        target = 'parts/sheet%d.bin' % (i + 1)
        part = struct.pack('<II', state, i + 1) + wide(rid) + wide(names[i])
        records.append(struct.pack('<HB', biff12.SHEET, len(part)) + part)
        relationships.append('<Relationship Id="%s" Target="%s" Type="%s"/>' % (rid, target, rel_type))
        archive.writestr('xl/' + target, b'')
      archive.writestr('xl/workbook.bin', b''.join(records))
      archive.writestr('xl/_rels/workbook.bin.rels', '<Relationships>%s</Relationships>' % ''.join(relationships))

    with Workbook(ZipFile(data)) as book:
      self.assertEqual(['First', 'Chart', 'Last', 'ExtensionWorksheet', 'ExtensionChart'], book.visible_sheets)
      self.assertEqual(['First', 'Hidden', 'VeryHidden', 'Last'], book.worksheets)
      self.assertEqual(['Chart'], book.chartsheets)
      with book.get_sheet(5) as sheet:
        self.assertEqual('Last', sheet.name)
      self.assertEqual(names, book.sheets)
      with book.get_sheet(2) as sheet:
        self.assertEqual('Hidden', sheet.name)
      with book.get_sheet('Last') as sheet:
        self.assertEqual('Last', sheet.name)


class WorksheetLimitsTests(unittest.TestCase):
  RELS = b'<Relationships><Relationship Id="r" Target="example"/></Relationships>'

  def sheet(self, last_col, row, link):
    # One row holding a single cell in the last column, then one hyperlink.
    records = b''.join(struct.pack('<HB' if recid > 0xFF else '<BB', recid, len(data)) + data for recid, data in [
      (biff12.DIMENSION, struct.pack('<4I', 0, row, last_col, last_col)),
      (biff12.SHEETDATA, b''),
      (biff12.ROW, struct.pack('<I', row)),
      (biff12.FLOAT, struct.pack('<IId', last_col, 0, 1.5)),
      (biff12.SHEETDATA_END, b''),
      (biff12.HYPERLINK, struct.pack('<5I2s', *(link + (1, b'r\x00'))))
    ])
    return Worksheet('A', BytesIO(records), rels_fp=BytesIO(self.RELS))

  def test_last_cell_is_read(self):
    with self.sheet(16383, 1048575, (1048575, 1048575, 16383, 16383)) as sheet:
      rows = list(sheet.rows(sparse=True))
      self.assertEqual(1, len(rows))
      self.assertEqual((1048575, 16383, 1.5), rows[0][-1])
      self.assertEqual({(1048575, 16383): 'r'}, sheet.hyperlinks)

  def test_cells_past_the_limits_are_refused(self):
    for last_col, row in [(0, 1048576), (16384, 0)]:
      with self.sheet(last_col, row, (0, 0, 0, 0)) as sheet:
        for sparse in (False, True):
          with self.assertRaises(ValueError):
            next(sheet.rows(sparse=sparse))

    for link in [(0, 1048576, 0, 0), (0, 0, 0, 16384)]:
      with self.assertRaises(ValueError):
        self.sheet(0, 0, link)
