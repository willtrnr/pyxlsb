import struct
import unittest
import zipfile
import xml.etree.ElementTree as ET
from io import BytesIO
from zipfile import ZipFile

from pyxlsb import Workbook, Worksheet, biff12, open_workbook
import pyxlsb.workbook as workbook_module


def record(recid, data=b''):
  header = struct.pack('<H', recid) if recid > 255 else struct.pack('<B', recid)
  return header + struct.pack('<B', len(data)) + data


def workbook_bytes(parts=None):
  sheet = struct.pack('<III2sI2s', 0, 1, 1, b'r\x00', 1, b'A\x00')
  entries = {
    'xl/_rels/workbook.bin.rels': '<Relationships><Relationship Id="r" Target="worksheets/sheet1.bin"/></Relationships>',
    'xl/workbook.bin': record(biff12.SHEET, sheet),
    'xl/worksheets/sheet1.bin': record(biff12.DIMENSION, struct.pack('<IIII', 0, 0, 0, 0)) + record(biff12.SHEETDATA),
    'xl/worksheets/_rels/sheet1.bin.rels': '<Relationships><Relationship Id="link" Target="example"/></Relationships>',
    'xl/sharedStrings.bin': record(biff12.SI, b'\x00' + struct.pack('<I', 5) + 'hello'.encode('utf-16le')),
  }
  entries.update(parts or {})
  data = BytesIO()
  with ZipFile(data, 'w') as archive:
    for name, content in entries.items():
      if content is not None:
        archive.writestr(name, content)
  data.seek(0)
  return data


class ResourceTests(unittest.TestCase):
  def setUp(self):
    self.temps = []
    self.original_temp = workbook_module.TemporaryFile

    def temporary_file():
      stream = self.original_temp()
      self.temps.append(stream)
      return stream

    workbook_module.TemporaryFile = temporary_file
    self.addCleanup(setattr, workbook_module, 'TemporaryFile', self.original_temp)
    self.addCleanup(self.close_temps)

  def close_temps(self):
    for stream in self.temps:
      stream.close()

  def test_workbook_relationship_failure_closes_archive(self):
    archive = ZipFile(workbook_bytes({'xl/_rels/workbook.bin.rels': '<broken'}))
    self.addCleanup(archive.close)
    with self.assertRaises(ET.ParseError):
      Workbook(archive)
    self.assertIsNone(archive.fp)

  def test_workbook_record_failure_closes_archive_and_temp(self):
    archive = ZipFile(workbook_bytes({'xl/_rels/workbook.bin.rels': '<Relationships/>'}))
    self.addCleanup(archive.close)
    with self.assertRaises(KeyError):
      Workbook(archive)
    self.assertIsNone(archive.fp)
    self.assertTrue(all(stream.closed for stream in self.temps))

  def test_open_workbook_failure_closes_created_archive(self):
    original_zip = zipfile.ZipFile
    archives = []

    def zip_file(*args, **kwargs):
      archive = original_zip(*args, **kwargs)
      archives.append(archive)
      self.addCleanup(archive.close)
      return archive

    data = workbook_bytes({'xl/workbook.bin': None})
    zipfile.ZipFile = zip_file
    self.addCleanup(setattr, zipfile, 'ZipFile', original_zip)
    with self.assertRaises(KeyError):
      open_workbook(data)
    self.assertEqual(len(archives), 1)
    self.assertIsNone(archives[0].fp)
    self.assertTrue(all(stream.closed for stream in self.temps))

  def check_sheet_failure(self, parts, error, rels=False):
    with Workbook(ZipFile(workbook_bytes(parts))) as book:
      prior_count = len(self.temps)
      with self.assertRaises(error):
        book.get_sheet(1, rels=rels)
      acquired = self.temps[prior_count:]
      self.assertTrue(acquired)
      self.assertTrue(all(stream.closed for stream in acquired))
      self.assertIsNotNone(book._zf.fp)
      self.assertEqual(book.stringtable[0], 'hello')

  def test_missing_sheet_closes_temp(self):
    self.check_sheet_failure({'xl/worksheets/sheet1.bin': None}, KeyError)

  def test_missing_relationships_closes_both_temps(self):
    self.check_sheet_failure({'xl/worksheets/_rels/sheet1.bin.rels': None}, KeyError, rels=True)

  def test_invalid_relationships_closes_both_temps(self):
    self.check_sheet_failure({'xl/worksheets/_rels/sheet1.bin.rels': '<broken'}, ET.ParseError, rels=True)

  def test_invalid_sheet_closes_both_temps(self):
    self.check_sheet_failure({'xl/worksheets/sheet1.bin': record(biff12.DIMENSION)}, TypeError, rels=True)

  def test_relationship_temp_creation_failure_closes_sheet_temp(self):
    with Workbook(ZipFile(workbook_bytes())) as book:
      prior_count = len(self.temps)
      create_temp = workbook_module.TemporaryFile

      def temporary_file():
        if len(self.temps) > prior_count:
          raise OSError('temporary storage unavailable')
        return create_temp()

      workbook_module.TemporaryFile = temporary_file
      with self.assertRaises(OSError):
        book.get_sheet(1, rels=True)
      self.assertTrue(self.temps[-1].closed)

  def test_direct_worksheet_relationship_failure_closes_streams(self):
    sheet = BytesIO(b'')
    rels = BytesIO(b'<broken')
    with self.assertRaises(ET.ParseError):
      Worksheet('A', sheet, rels_fp=rels)
    self.assertTrue(sheet.closed)
    self.assertTrue(rels.closed)

  def test_direct_worksheet_record_failure_closes_streams(self):
    sheet = BytesIO(record(biff12.DIMENSION))
    rels = BytesIO(b'<Relationships/>')
    with self.assertRaises(TypeError):
      Worksheet('A', sheet, rels_fp=rels)
    self.assertTrue(sheet.closed)
    self.assertTrue(rels.closed)

  def test_successful_workbook_and_sheet_keep_separate_ownership(self):
    archive = ZipFile(workbook_bytes())
    book = Workbook(archive)
    self.addCleanup(book.close)
    sheet = book.get_sheet(1, rels=True)
    self.addCleanup(sheet.close)
    self.assertEqual(sheet.rels['link'], 'example')
    self.assertFalse(sheet._reader._fp.closed)
    self.assertFalse(sheet._rels_fp.closed)
    self.assertFalse(book.stringtable._reader._fp.closed)
    book.close()
    self.assertIsNone(archive.fp)
    self.assertTrue(book.stringtable._reader._fp.closed)
    self.assertFalse(sheet._reader._fp.closed)
    self.assertFalse(sheet._rels_fp.closed)
    sheet.close()
    self.assertTrue(sheet._reader._fp.closed)
    self.assertTrue(sheet._rels_fp.closed)

  def test_interrupted_workbook_parse_closes_all_resources(self):
    class InterruptedWorkbook(Workbook):
      def _parse(self):
        super(InterruptedWorkbook, self)._parse()
        raise KeyboardInterrupt()

    archive = ZipFile(workbook_bytes())
    self.addCleanup(archive.close)
    with self.assertRaises(KeyboardInterrupt):
      InterruptedWorkbook(archive)
    self.assertIsNone(archive.fp)
    self.assertTrue(all(stream.closed for stream in self.temps))

  def test_interrupted_sheet_creation_closes_acquired_temps(self):
    with Workbook(ZipFile(workbook_bytes())) as book:
      original_sheet = workbook_module.Worksheet
      self.addCleanup(setattr, workbook_module, 'Worksheet', original_sheet)

      def interrupted_sheet(**kwargs):
        raise KeyboardInterrupt()

      workbook_module.Worksheet = interrupted_sheet
      prior_count = len(self.temps)
      with self.assertRaises(KeyboardInterrupt):
        book.get_sheet(1, rels=True)
      self.assertEqual(len(self.temps) - prior_count, 2)
      self.assertTrue(all(stream.closed for stream in self.temps[prior_count:]))
      self.assertFalse(book.stringtable._reader._fp.closed)

  def test_workbook_close_attempts_stringtable_after_archive_error(self):
    book = Workbook(ZipFile(workbook_bytes()))
    close_archive = book._zf.close

    def failing_close():
      close_archive()
      raise OSError('archive close failed')

    book._zf.close = failing_close
    try:
      with self.assertRaises(OSError):
        book.close()
      self.assertTrue(book.stringtable._reader._fp.closed)
    finally:
      book._zf.close = close_archive
      book.close()

  def test_worksheet_close_attempts_relationships_after_reader_error(self):
    fp = BytesIO(b'')
    rels = BytesIO(b'<Relationships/>')
    sheet = Worksheet('A', fp, rels_fp=rels)
    close_reader = sheet._reader.close

    def failing_close():
      close_reader()
      raise OSError('reader close failed')

    sheet._reader.close = failing_close
    try:
      with self.assertRaises(OSError):
        sheet.close()
      self.assertTrue(rels.closed)
    finally:
      sheet._reader.close = close_reader
      sheet.close()
