"""Lee los Excel con calamine, con la misma forma que usa actualizar.py de openpyxl.
Es mucho más rápido dentro del navegador."""
import datetime as dt, re, zipfile
from python_calamine import CalamineWorkbook

_abiertos = {}


def _celda(v):
    if v == '':
        return None
    if isinstance(v, float) and v.is_integer():
        return int(v)
    if isinstance(v, dt.date) and not isinstance(v, dt.datetime):
        return dt.datetime(v.year, v.month, v.day)
    return v


class Hoja:
    def __init__(self, libro, nombre):
        self.libro, self.title, self._filas = libro, nombre, None

    def iter_rows(self, values_only=True):
        if self._filas is None:
            hoja = self.libro.get_sheet_by_name(self.title)
            self._filas = [tuple(_celda(v) for v in f) for f in hoja.to_python(skip_empty_area=False)]
        return iter(self._filas)


class Libro:
    def __init__(self, ruta):
        libro = CalamineWorkbook.from_path(str(ruta))
        self.sheetnames = list(libro.sheet_names)
        self.worksheets = [Hoja(libro, n) for n in self.sheetnames]
        activa = 0
        try:
            m = re.search(rb'activeTab="(\d+)"', zipfile.ZipFile(ruta).read('xl/workbook.xml'))
            activa = int(m.group(1)) if m else 0
        except (KeyError, zipfile.BadZipFile):
            pass
        self.active = self.worksheets[min(activa, len(self.worksheets) - 1)]

    def __getitem__(self, nombre):
        return self.worksheets[self.sheetnames.index(nombre)]


def load_workbook(ruta, **_):
    if str(ruta) not in _abiertos:
        _abiertos[str(ruta)] = Libro(ruta)
    return _abiertos[str(ruta)]
