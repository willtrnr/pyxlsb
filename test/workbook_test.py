import struct
import unittest
from io import BytesIO
from zipfile import ZipFile

from pyxlsb import Workbook, biff12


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
