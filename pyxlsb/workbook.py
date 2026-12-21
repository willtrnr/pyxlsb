import os
import posixpath
import sys
import xml.etree.ElementTree as ET
from . import biff12
from .handlers import SheetHandler
from .reader import BIFF12Reader
from .stringtable import StringTable
from .worksheet import Worksheet
from tempfile import TemporaryFile

if sys.version_info > (3,):
  basestring = (str, bytes)

class Workbook(object):
  def __init__(self, fp, debug=False):
    super(Workbook, self).__init__()
    self._zf = fp
    self._debug = debug
    self._sheets = []
    self._visible_sheets = []
    self.stringtable = None
    self._parse()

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

  def _parse(self):
    rels = {}
    with self._zf.open('xl/_rels/workbook.bin.rels', 'r') as zf:
      for el in ET.parse(zf).getroot():
        rels[el.attrib['Id']] = el.attrib['Target']

    with TemporaryFile() as temp:
      with self._zf.open('xl/workbook.bin', 'r') as zf:
        temp.write(zf.read())
        temp.seek(0, os.SEEK_SET)
      reader = BIFF12Reader(fp=temp, debug=self._debug)
      # Keep the default three-field sheet records for other BIFF12 readers.
      reader.handlers = reader.handlers.copy()
      reader.register_handler(biff12.SHEET, SheetHandler(include_state=True))
      for item in reader:
        if item[0] == biff12.SHEET:
          sheet, state = item[1]
          self._sheets.append((sheet.name, rels[sheet.rId]))
          if state == 0:
            self._visible_sheets.append(sheet.name)
        elif item[0] == biff12.SHEETS_END:
          break

    try:
      temp = TemporaryFile()
      with self._zf.open('xl/sharedStrings.bin', 'r') as zf:
        temp.write(zf.read())
        temp.seek(0, os.SEEK_SET)
      self.stringtable = StringTable(fp=temp)
    except KeyError:
      temp.close()
    except Exception:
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
    else:
      rels_temp = None

    return Worksheet(name=name, fp=temp, rels_fp=rels_temp, stringtable=self.stringtable, debug=self._debug)

  def close(self):
    self._zf.close()
    if self.stringtable is not None:
      self.stringtable.close()
