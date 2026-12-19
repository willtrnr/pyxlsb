import struct
import unittest
from io import BytesIO
from zipfile import ZipFile

from pyxlsb import biff12, open_workbook


def wide(text):
  return struct.pack('<I', len(text)) + text.encode('utf-16-le')


class VisibilityTest(unittest.TestCase):
  def test_visible_sheets_preserve_workbook_indices(self):
    data = BytesIO()
    names = ['First', 'Hidden', 'VeryHidden', 'Last']
    records = []
    relationships = []
    for i, state in enumerate([0, 1, 2, 0]):
      rid = 'rId%d' % (i + 1)
      part = struct.pack('<II', state, i + 1) + wide(rid) + wide(names[i])
      records.append(struct.pack('<HB', biff12.SHEET, len(part)) + part)
      relationships.append('<Relationship Id="%s" Target="worksheets/sheet%d.bin"/>' % (rid, i + 1))
    with ZipFile(data, 'w') as book:
      book.writestr('xl/workbook.bin', b''.join(records))
      book.writestr('xl/_rels/workbook.bin.rels', '<Relationships>%s</Relationships>' % ''.join(relationships))
    data.seek(0)
    with open_workbook(data) as book:
      self.assertEqual(names, book.sheets)
      self.assertEqual(['First', 'Last'], book.visible_sheets)
      self.assertEqual(names, book.sheets)
