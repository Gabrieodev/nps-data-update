"""Excel falso baseado em openpyxl, para testar o gravador sem o Excel/Windows.

Imita só o que o projeto usa da API COM e (opcionalmente) o comportamento do
Excel de converter texto numérico em número.
"""

import re

import openpyxl


class _Contador:
    Count = 1_048_576


class FakeRange:
    def __init__(self, ws, r1, c1, r2=None, c2=None):
        self.ws, self.r1, self.c1 = ws, r1, c1
        self.r2, self.c2 = r2 or r1, c2 or c1

    @property
    def _unica(self):
        return (self.r1, self.c1) == (self.r2, self.c2)

    @property
    def Row(self):
        return self.r1

    @property
    def Value(self):
        if self._unica:
            return self.ws._get(self.r1, self.c1)
        return tuple(
            tuple(self.ws._get(r, c) for c in range(self.c1, self.c2 + 1))
            for r in range(self.r1, self.r2 + 1))

    @Value.setter
    def Value(self, valor):
        if self._unica:
            self.ws._set(self.r1, self.c1, valor)
            return
        for i, r in enumerate(range(self.r1, self.r2 + 1)):
            for j, c in enumerate(range(self.c1, self.c2 + 1)):
                self.ws._set(r, c, valor[i][j])

    def End(self, direcao):
        assert direcao == -4162
        r = min(self.r1, self.ws._ws.max_row)
        while r > 1 and self.ws._get(r, self.c1) in (None, ""):
            r -= 1
        return FakeRange(self.ws, r, self.c1)


class FakeWorksheet:
    def __init__(self, wb, ws):
        self._wb, self._ws = wb, ws
        self.Rows = _Contador()
        self.ListObjects = []

    @property
    def Name(self):
        return self._ws.title

    def _get(self, r, c):
        return self._ws.cell(r, c).value

    def _set(self, r, c, valor):
        self._wb.escritas += 1
        if self._wb.falhar_apos is not None and self._wb.escritas > self._wb.falhar_apos:
            raise RuntimeError("falha simulada durante a gravação")
        texto_forcado = False
        if isinstance(valor, str) and valor.startswith("'"):
            valor, texto_forcado = valor[1:], True      # apóstrofo = texto literal
        elif isinstance(valor, str) and self._wb.converter_numeros and re.fullmatch(r"\d+", valor):
            valor = int(valor)
        celula = self._ws.cell(r, c)
        celula.value = valor
        if texto_forcado:
            celula.data_type = "s"      # sem isso o openpyxl trataria "=..." como fórmula

    def Cells(self, r, c):
        return FakeRange(self, r, c)

    def Range(self, a, b):
        return FakeRange(self, a.r1, a.c1, b.r1, b.c1)


class _Planilhas:
    def __init__(self, wb):
        self._wb = wb

    def _lista(self):
        return [FakeWorksheet(self._wb, w) for w in self._wb._wb.worksheets]

    def __call__(self, ref):
        lista = self._lista()
        if isinstance(ref, int):
            return lista[ref - 1]
        return next(w for w in lista if w.Name == ref)

    def __iter__(self):
        return iter(self._lista())


class FakeWorkbook:
    def __init__(self, caminho, opcoes):
        self.caminho = caminho
        self._wb = openpyxl.load_workbook(caminho)
        self.ReadOnly = opcoes.get("somente_leitura", False)
        self.AutoSaveOn = True
        self.escritas = 0
        self.falhar_apos = opcoes.get("falhar_apos_escritas")
        self.converter_numeros = opcoes.get("converter_numeros", False)
        self.falhar_save = opcoes.get("falhar_save", False)
        self.corromper_apos_save = opcoes.get("corromper_apos_save", False)
        self.refresh_chamado = False
        self.Worksheets = _Planilhas(self)

    def Save(self):
        if self.falhar_save:
            raise RuntimeError("falha simulada no Save")
        self._wb.save(self.caminho)
        if self.corromper_apos_save:
            wb = openpyxl.load_workbook(self.caminho)
            ws = wb.worksheets[0]
            ws.delete_rows(ws.max_row)       # perde a última linha gravada
            wb.save(self.caminho)

    def Close(self, SaveChanges=False):
        self.fechado = True

    def RefreshAll(self):
        self.refresh_chamado = True


class _Pastas:
    def __init__(self, excel):
        self._excel = excel

    def Open(self, caminho):
        self._excel.aberturas += 1
        if self._excel.falhas_abertura > 0:
            self._excel.falhas_abertura -= 1
            raise OSError("arquivo em uso (simulado)")
        wb = FakeWorkbook(caminho, self._excel.opcoes)
        self._excel.ultimo = wb
        return wb


class FakeExcel:
    def __init__(self, **opcoes):
        self.opcoes = opcoes
        self.falhas_abertura = opcoes.get("falhas_abertura", 0)
        self.aberturas = 0
        self.Visible = True
        self.DisplayAlerts = True
        self.Workbooks = _Pastas(self)
        self.encerrado = False
        self.ultimo = None

    def Quit(self):
        self.encerrado = True

    def CalculateUntilAsyncQueriesDone(self):
        pass
