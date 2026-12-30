import struct
import unittest
from io import BytesIO
from zipfile import ZipFile
from xml.etree.ElementTree import ParseError

from pyxlsb import Workbook, biff12


class SheetTargetTests(unittest.TestCase):
  def check_target(self, target, path, has_rels=True, rels=True, malformed=False):
    data = BytesIO()
    with ZipFile(data, 'w') as archive:
      archive.writestr('xl/_rels/workbook.bin.rels',
        '<Relationships><Relationship Id="r" Target="{}"/></Relationships>'.format(target))
      # A single sheet with relationship id "r" and sheet name "A".
      sheet = struct.pack('<III2sI2s', 0, 1, 1, b'r\x00', 1, b'A\x00')
      archive.writestr('xl/workbook.bin', struct.pack('<HB', biff12.SHEET, len(sheet)) + sheet)
      archive.writestr(path, b'')
      if has_rels:
        archive.writestr(path.rsplit('/', 1)[0] + '/_rels/sheet1.bin.rels',
          '<Relationships' if malformed else
          '<Relationships><Relationship Id="ref" Target="example"/></Relationships>')

    with Workbook(ZipFile(data)) as book:
      with book.get_sheet('A', rels=rels) as sheet:
        self.assertEqual(sheet.rels, {'ref': 'example'} if rels and has_rels else {})

  def test_relative(self):
    self.check_target('worksheets/sheet1.bin', 'xl/worksheets/sheet1.bin')

  def test_optional_relationships_missing(self):
    self.check_target('worksheets/sheet1.bin', 'xl/worksheets/sheet1.bin', has_rels=False, rels='optional')

  def test_optional_relationships_present(self):
    self.check_target('worksheets/sheet1.bin', 'xl/worksheets/sheet1.bin', rels='optional')

  def test_required_relationships_missing(self):
    with self.assertRaises(KeyError):
      self.check_target('worksheets/sheet1.bin', 'xl/worksheets/sheet1.bin', has_rels=False, rels=True)

  def test_relationships_disabled(self):
    self.check_target('worksheets/sheet1.bin', 'xl/worksheets/sheet1.bin', rels=False)
    self.check_target('worksheets/sheet1.bin', 'xl/worksheets/sheet1.bin', has_rels=False, rels=False)

  def test_optional_relationships_malformed(self):
    with self.assertRaises(ParseError):
      self.check_target('worksheets/sheet1.bin', 'xl/worksheets/sheet1.bin', rels='optional', malformed=True)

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
