import os
import posixpath
import sys
import xml.etree.ElementTree as ET
from . import biff12
from .reader import BIFF12Reader
from .stringtable import StringTable
from .worksheet import Worksheet
from tempfile import TemporaryFile

if sys.version_info > (3,):
  basestring = (str, bytes)

WORKSHEET_RELATIONSHIP_TYPES = frozenset((
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet',
))
CHARTSHEET_RELATIONSHIP_TYPES = frozenset((
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet',
))

class Workbook(object):
  def __init__(self, fp, debug=False):
    super(Workbook, self).__init__()
    self._zf = fp
    self._debug = debug
    self._sheets = []
    self._visible_sheets = []
    self._worksheets = []
    self._chartsheets = []
    self._date1904 = False
    self.stringtable = None
    try:
      self._parse()
    except BaseException:
      self.close()
      raise

  def __enter__(self):
    return self

  def __exit__(self, type, value, traceback):
    self.close()

  @property
  def sheets(self):
    return [v[0] for v in self._sheets]

  @property
  def visible_sheets(self):
    return list(self._visible_sheets)

  @property
  def worksheets(self):
    return list(self._worksheets)

  @property
  def chartsheets(self):
    return list(self._chartsheets)

  @property
  def date1904(self):
    return self._date1904

  def _parse(self):
    rels = {}
    with self._zf.open('xl/_rels/workbook.bin.rels', 'r') as zf:
      for el in ET.parse(zf).getroot():
        rels[el.attrib['Id']] = el.attrib

    with TemporaryFile() as temp:
      with self._zf.open('xl/workbook.bin', 'r') as zf:
        temp.write(zf.read())
        temp.seek(0, os.SEEK_SET)
      reader = BIFF12Reader(fp=temp, debug=self._debug)
      for item in reader:
        if item[0] == biff12.WORKBOOKPR:
          self._date1904 = item[1].date1904
        elif item[0] == biff12.SHEET:
          rel = rels[item[1].rId]
          self._sheets.append((item[1].name, rel['Target']))
          kind = rel.get('Type')
          if kind in WORKSHEET_RELATIONSHIP_TYPES:
            self._worksheets.append(item[1].name)
          elif kind in CHARTSHEET_RELATIONSHIP_TYPES:
            self._chartsheets.append(item[1].name)
          if item[1].state == 0:  # 0 is the Sheet State enum value for visible.
            self._visible_sheets.append(item[1].name)
        elif item[0] == biff12.SHEETS_END:
          break

    temp = TemporaryFile()
    try:
      with self._zf.open('xl/sharedStrings.bin', 'r') as zf:
        temp.write(zf.read())
        temp.seek(0, os.SEEK_SET)
      self.stringtable = StringTable(fp=temp)
    except KeyError:
      temp.close()
    except BaseException:
      temp.close()
      raise

  def get_sheet(self, idx, rels=False):
    if isinstance(idx, basestring):
      idx = [s.lower() for s, _ in self._sheets].index(idx.lower()) + 1
    if idx < 1 or idx > len(self._sheets):
      raise IndexError('sheet index out of range')

    name = self._sheets[idx - 1][0]
    target = self._sheets[idx - 1][1]
    path = posixpath.normpath(posixpath.join('/xl', target)).lstrip('/')

    temp = TemporaryFile()
    rels_temp = None
    try:
      with self._zf.open(path, 'r') as zf:
        temp.write(zf.read())
        temp.seek(0, os.SEEK_SET)

      if rels:
        rels_temp = TemporaryFile()
        directory, filename = posixpath.split(path)
        rels_path = posixpath.join(directory, '_rels', filename + '.rels')
        with self._zf.open(rels_path, 'r') as zf:
          rels_temp.write(zf.read())
          rels_temp.seek(0, os.SEEK_SET)

      return Worksheet(name=name, fp=temp, rels_fp=rels_temp, stringtable=self.stringtable, debug=self._debug)
    except BaseException:
      try:
        temp.close()
      finally:
        if rels_temp is not None:
          rels_temp.close()
      raise

  def close(self):
    try:
      self._zf.close()
    finally:
      if self.stringtable is not None:
        self.stringtable.close()
