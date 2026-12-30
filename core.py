"""Leitura dos TXT e geração dos documentos por placa (sem interface)."""
from __future__ import annotations

import csv
import io
import os
import re
import shutil
import unicodedata
import zipfile
import tempfile
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path, PurePosixPath

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.utils.datetime import from_excel, to_excel
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Font, PatternFill

PLACA = r"[A-Z]{3}\d[A-Z0-9]\d{2}"
RE_PLACA = re.compile(PLACA)
# 1a linha do registro: TP REG (valor variável), banco, agência, data ...
RE_INICIO = re.compile(r"^\s*\d{2}\s+\d{3}\s+\d{4}\s+\d{8}\b")
# ... terminando em PLACA + MUNIC
RE_RENAVAM = re.compile(r"(?<!\d)(\d{14})(?!\d)")   # campo RENAVAM/CPF/CNPJ (14 posições)
RE_PLACA_REG = re.compile(rf"\s({PLACA})\s+\d{{4}}\s*$")
# 2a linha do registro: VLR TOTAL + COD-CONF
RE_VALOR = re.compile(r"^\s*(\d[\d.]*,\d{2})\s+(\d{2})\b")
RE_PAG = re.compile(r"\bPAG\.\s*(\d+)\s*$")
RE_DATA = re.compile(r"DATA\s+MOVIMENTO\s*:\s*(\d{2}/\d{2}/\d{4})")
RE_TPREG = re.compile(r"^\s*TP\s*REG\b")

MARCADOR = "{{CONTEUDO}}"
NOME_TXT = "IPVA0610_Z-1ZMT0.txt"   # arquivo procurado em cada dia
MAX_DIAS = 7                        # quantos dias depois da data da planilha tentar


@dataclass
class Registro:
    placa: str
    arquivo: str
    pagina: str
    data_mov: str
    cabecalho: list
    colunas: list
    linhas: list
    valor: str = ""
    cod_conf: str = ""
    rodape: list = field(default_factory=list)
    saida: str = ""
    status: str = ""
    origem: str = ""
    dias: int = 0
    renavam: str = ""


# ---------------------------------------------------------------- planilha
@dataclass
class Linha:
    n: int
    data: date | None = None
    valor: Decimal | None = None
    placa: str = ""
    renavam: str = ""
    achado_por: str = ""
    bruto: tuple = ()
    status: str = ""
    obs: list = field(default_factory=list)
    regs: list = field(default_factory=list)
    docs: list = field(default_factory=list)
    origem: str = ""
    dia_pasta: date | None = None
    dias: int = 0


def _norm(t):
    t = unicodedata.normalize("NFD", str(t or "")).encode("ascii", "ignore").decode()
    return t.lower().strip()


def parse_data(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        n = int(v)
        if n >= 19000101:
            v = str(n)
        else:
            try:
                return from_excel(n).date()
            except Exception:
                return None
    partes = str(v or "").strip().split()
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%Y-%m-%d", "%Y%m%d", "%d/%m/%y"):
        try:
            d = datetime.strptime(partes[0], fmt).date() if partes else None
        except ValueError:
            continue
        if d and 2000 <= d.year <= 2099:
            return d
    return None


def parse_valor(v):
    if v is None or isinstance(v, bool) or str(v).strip() == "":
        return None
    if isinstance(v, (int, float, Decimal)):
        d = Decimal(str(v))
    else:
        s = re.sub(r"[^\d,.\-]", "", str(v))
        if not s:
            return None
        if "," in s:
            s = s.replace(".", "").replace(",", ".")
        elif s.count(".") > 1 or re.fullmatch(r"-?\d{1,3}\.\d{3}", s):
            s = s.replace(".", "")
        try:
            d = Decimal(s)
        except InvalidOperation:
            return None
    return d.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP) if d >= 0 else None


def parse_placa(v):
    s = re.sub(r"[\s\-.]", "", str(v or "")).upper()
    return s if RE_PLACA.fullmatch(s) else None


def parse_renavam(v):
    """Só dígitos, sem zeros à esquerda (o TXT guarda com 14 posições)."""
    if v is None or isinstance(v, bool):
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\D", "", str(v)).lstrip("0")


def _renavam_ok(bruto, norm):
    return not re.search(r"[A-Za-z]", str(bruto)) and 6 <= len(norm) <= 14


def _linhas_brutas(caminho):
    caminho = Path(caminho)
    if caminho.suffix.lower() in (".xlsx", ".xlsm"):
        wb = load_workbook(caminho, read_only=True, data_only=True)
        try:
            ws = wb.worksheets[0]
            ws.reset_dimensions()
            return [tuple(l) for l in ws.iter_rows(values_only=True)]
        finally:
            wb.close()
    dados = caminho.read_bytes()
    try:
        texto = dados.decode("utf-8-sig")
    except UnicodeDecodeError:
        texto = dados.decode("cp1252", errors="replace")
    primeira = texto.split("\n", 1)[0]
    delim = ";" if primeira.count(";") >= primeira.count(",") else ","
    return [tuple(l) for l in csv.reader(io.StringIO(texto), delimiter=delim)]


def _coluna_placa(linhas, excluir):
    pontos = {}
    for l in linhas:
        for j, c in enumerate(l):
            if j not in excluir and parse_placa(c):
                pontos[j] = pontos.get(j, 0) + 1
    return max(pontos, key=pontos.get) if pontos else None


def ler_planilha(caminho):
    """Lê Data, Valor, Placa e Renavam (placa ou renavam). Aceita cabeçalho ou a ordem Data, Valor, Placa, Renavam."""
    brutas = _linhas_brutas(caminho)
    cols, inicio = {"data": 0, "valor": 1, "placa": 2, "renavam": 3}, 0
    for i, l in enumerate(brutas):
        if all(c in (None, "") for c in l):
            continue
        nomes = [_norm(c) for c in l]
        achou = {k: next((j for j, nm in enumerate(nomes) if k in nm), None) for k in cols}
        if achou["data"] is not None and achou["valor"] is not None:
            if achou["placa"] is None:     # cabeçalho diferente (ex.: "PLANILHA"): acha pelo conteúdo
                usadas = tuple(j for j in achou.values() if j is not None)
                achou["placa"] = _coluna_placa(brutas[i + 1:i + 80], usadas)
            if achou["placa"] is not None or achou["renavam"] is not None:
                cols, inicio = achou, i + 1
        break

    linhas = []
    for i in range(inicio, len(brutas)):
        l = brutas[i]
        d, v, p, rn = (l[cols[k]] if cols[k] is not None and cols[k] < len(l) else None
                       for k in ("data", "valor", "placa", "renavam"))
        vazio = lambda c: c is None or str(c).strip() == ""
        if all(vazio(c) for c in (d, v, p, rn)):
            continue
        ln = Linha(i + 1, bruto=(d, v, p, rn))
        ln.data, ln.valor = parse_data(d), parse_valor(v)
        ln.placa, ln.renavam = parse_placa(p) or "", parse_renavam(rn)
        erros = []
        if not ln.data:
            erros.append("DATA INVÁLIDA")
        if ln.valor is None:
            erros.append("VALOR INVÁLIDO")
        if not vazio(p) and not ln.placa:
            erros.append("PLACA INVÁLIDA (7 caracteres)")
        if not vazio(rn) and not _renavam_ok(rn, ln.renavam):
            erros.append("RENAVAM INVÁLIDO")
        if vazio(p) and vazio(rn):
            erros.append("INFORME PLACA OU RENAVAM")
        ln.status = "; ".join(erros)
        linhas.append(ln)
    return linhas


def criar_modelo_planilha(caminho):
    """Planilha vazia com os cabeçalhos e validações (placa com 7 caracteres)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Dados"
    ws.append(["Data", "Valor", "Placa", "Renavam"])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="CC092F")
    for letra, larg in zip("ABCD", (16, 16, 14, 18)):
        ws.column_dimensions[letra].width = larg
    ultimo = 3000
    for r in range(2, ultimo + 1):
        ws.cell(r, 1).number_format = "dd/mm/yyyy"
        ws.cell(r, 2).number_format = "#,##0.00"
        ws.cell(r, 3).number_format = ws.cell(r, 4).number_format = "@"
    regras = (
        ("A", dict(type="date", operator="between", formula1=str(int(to_excel(datetime(2000, 1, 1)))),
                   formula2=str(int(to_excel(datetime(2099, 12, 31))))),
         "Informe uma data válida, por exemplo 14/04/2025."),
        ("B", dict(type="decimal", operator="greaterThanOrEqual", formula1="0"),
         "Informe um valor numérico, por exemplo 1234,56."),
        ("C", dict(type="textLength", operator="equal", formula1="7"),
         "A placa deve ter exatamente 7 caracteres (sem hífen)."),
        ("D", dict(type="textLength", operator="between", formula1="6", formula2="14"),
         "O renavam deve ter somente números (6 a 14 dígitos)."),
    )
    for col, args, msg in regras:
        dv = DataValidation(allow_blank=True, showErrorMessage=True, errorTitle="Valor inválido",
                            error=msg, **args)
        dv.add(f"{col}2:{col}{ultimo}")
        ws.add_data_validation(dv)
    ws["C1"].comment = Comment("Preencha a placa OU o renavam (ou os dois).", "Modelo")
    ws["D1"].comment = Comment("Preencha a placa OU o renavam (ou os dois).", "Modelo")
    ws.freeze_panes = "A2"
    wb.save(caminho)


# ---------------------------------------------------------------- pastas
MESES = ("janeiro", "fevereiro", "marco", "abril", "maio", "junho", "julho",
         "agosto", "setembro", "outubro", "novembro", "dezembro")
MAX_PROF = 9    # níveis de pasta/zip percorridos
# arquivo antigo: "IPVA0610 ZMT0 (ONLINE SP)_27" (27 = dia da data da planilha)
RE_ONLINE = re.compile(r"ipva0610zmt0\(onlinesp\)(\d{1,2})(?:\.txt)?")


@dataclass
class Origem:
    dia: date
    dias: int
    caminho: Path
    membro: str | None
    rotulo: str


def _chave(nome):
    """Ignora maiúsculas, espaços e underscores: "IPVA0610 Z-1ZMT0" = "IPVA0610_Z-1ZMT0"."""
    return re.sub(r"[\s_]+", "", nome.lower())


def _data_ok(a, m, d):
    try:
        dt = date(a, m, d)
    except ValueError:
        return None
    return dt if 1990 <= a <= 2099 else None


def classificar(nome):
    """Interpreta o nome de uma pasta ou zip.

    ("dia", data)       20180406 / 16052019 / 06-04-2018 / 2018-04-06
    ("mes", n, ano|None) 04-ABR / 04 - Abr / 04. ABRIL-2012 / 01-JANEIRO / janeiro
    ("ano", ano)        2018 / EXERCÍCIO 2011
    ("neutro",)         ESTADUAIS, CBARZÃO, PCON...
    """
    base = nome.strip()
    if base.lower().endswith(".zip"):
        base = base[:-4]
    b = _norm(base)
    m = re.match(r"(\d{4})[-_.]?(\d{2})[-_.]?(\d{2})(?!\d)", b)
    if m and (d := _data_ok(int(m[1]), int(m[2]), int(m[3]))):
        return ("dia", d)
    m = re.match(r"(\d{2})[-_.]?(\d{2})[-_.]?(\d{4})(?!\d)", b)
    if m and (d := _data_ok(int(m[3]), int(m[2]), int(m[1]))):
        return ("dia", d)
    m = re.fullmatch(r"(?:exercicio\s*)?((?:19|20)\d{2})", b)
    if m:
        return ("ano", int(m[1]))
    m = re.match(r"(\d{1,2})(?!\d)", b)
    n = int(m[1]) if m else 0
    if not n:
        n = next((i for i, mes in enumerate(MESES, 1) if re.match(rf"{mes}(?![a-z])", b)), 0)
    if 1 <= n <= 12:
        ano = re.search(r"(?<!\d)((?:19|20)\d{2})(?!\d)", b)
        return ("mes", n, int(ano[1]) if ano else None)
    return ("neutro",)


@dataclass
class _E:
    nome: str
    tipo: str                      # "dir", "zip" ou "arq"
    rot: str
    abrir: object = None           # lista os filhos (dir/zip)
    caminho: Path | None = None
    membro: str | None = None


class Buscador:
    """Procura o TXT de um dia em qualquer organização de pastas/zips.

    Cada nível é reconhecido pelo nome (ano, mês ou dia, em vários formatos);
    níveis de outro ano/mês/dia são descartados, e pastas sem data (ESTADUAIS,
    CBARZÃO...) são atravessadas. O TXT só vale dentro de um nível do dia.
    """

    def __init__(self, raiz):
        self.raiz = Path(raiz)
        self._dirs, self._zips = {}, {}

    # -- listagens (com cache, pois a rede é lenta)
    def _entradas_dir(self, pasta, rot):
        if pasta not in self._dirs:
            saida = []
            for e in sorted(os.scandir(pasta), key=lambda e: e.name.lower()):
                p, r = Path(e.path), f"{rot}/{e.name}" if rot else e.name
                if e.is_dir():
                    saida.append(_E(e.name, "dir", r, lambda p=p, r=r: self._entradas_dir(p, r), p))
                elif e.name.lower().endswith(".zip"):
                    saida.append(_E(e.name, "zip", r, lambda p=p, r=r: self._entradas_zip(p, r), p))
                else:
                    saida.append(_E(e.name, "arq", r, None, p))
            self._dirs[pasta] = saida
        return self._dirs[pasta]

    def _entradas_zip(self, zp, rot):
        if zp not in self._zips:
            arvore = {}
            with zipfile.ZipFile(zp) as zf:
                for info in zf.infolist():
                    partes = [x for x in info.filename.replace("\\", "/").split("/") if x]
                    if not partes:
                        continue
                    no = arvore
                    for x in partes[:-1]:
                        if not isinstance(no.get(x), dict):
                            no[x] = {}
                        no = no[x]
                    if info.is_dir():
                        no.setdefault(partes[-1], {})
                    else:
                        no[partes[-1]] = info.filename
            if len(self._zips) >= 3:
                self._zips.pop(next(iter(self._zips)))
            self._zips[zp] = arvore
        return self._entradas_arvore(zp, self._zips[zp], rot + " >", True)

    def _entradas_arvore(self, zp, no, rot, topo):
        saida = []
        for nome, v in sorted(no.items(), key=lambda kv: kv[0].lower()):
            r = f"{rot} {nome}" if topo else f"{rot}/{nome}"
            if isinstance(v, dict):
                saida.append(_E(nome, "dir", r, lambda v=v, r=r: self._entradas_arvore(zp, v, r, False)))
            else:
                saida.append(_E(nome, "arq", r, None, zp, v))
        return saida

    # -- busca
    def achar(self, dia_planilha, avisos):
        """Regra principal: TXT do dia seguinte (ou dos próximos dias).
        Se não houver, regra antiga: 'IPVA0610 ZMT0 (ONLINE SP)_DD', com DD = dia da planilha."""
        raiz = self._entradas_dir(self.raiz, "")
        for n in range(1, MAX_DIAS + 1):
            origem = self._buscar(raiz, dia_planilha + timedelta(days=n), (False, False), 0, avisos, None)
            if origem:
                origem.dias = n
                return origem
        for n in range(0, MAX_DIAS + 1):
            origem = self._buscar(raiz, dia_planilha + timedelta(days=n), (False, False), 0, avisos, dia_planilha)
            if origem:
                origem.dias = n
                return origem
        return None

    def _arquivo(self, entradas, avisos, ref, no_dia):
        arqs = [e for e in entradas if e.tipo == "arq"]
        if ref is not None:                   # regra antiga: o sufixo _DD é o dia da planilha
            for e in arqs:
                m = RE_ONLINE.fullmatch(_chave(e.nome))
                if m and int(m[1]) == ref.day:
                    return e
            return None
        if not no_dia:
            return None
        alvo = [e for e in arqs if _chave(e.nome) == _chave(NOME_TXT)]
        if not alvo:                          # nome parecido (mesmo código IPVA0610)
            parecidos = [e for e in arqs if _chave(e.nome).startswith(_chave(NOME_TXT)[:8])
                         and not RE_ONLINE.fullmatch(_chave(e.nome))]
            if len(parecidos) == 1:
                alvo = parecidos
                avisos.append(f"Usado '{parecidos[0].nome}' (nome parecido com '{NOME_TXT}')")
        return alvo[0] if alvo else None

    def _buscar(self, entradas, d, est, prof, avisos, ref):
        """est = (dentro do dia, dentro do mês). ref=None: regra principal."""
        no_dia, no_mes = est
        if no_dia or (ref is not None and no_mes):
            e = self._arquivo(entradas, avisos, ref, no_dia)
            if e:
                return Origem(d, 0, e.caminho, e.membro, e.rot)
        if prof >= MAX_PROF:
            return None
        base = ref or d                       # data que vale para conferir ano e mês
        for e in sorted((e for e in entradas if e.tipo != "arq"), key=lambda e: e.tipo == "zip"):
            k = classificar(e.nome)
            novo = est
            if k[0] == "dia":
                if k[1] != d:
                    continue
                novo = (True, no_mes)
            elif k[0] == "mes":
                if no_dia or k[1] != base.month or (k[2] and k[2] != base.year):
                    continue
                novo = (no_dia, True)
            elif k[0] == "ano":
                if k[1] != base.year:
                    continue
            elif e.tipo == "zip":             # zip sem data no nome: não abre
                continue
            try:
                achou = self._buscar(e.abrir(), d, novo, prof + 1, avisos, ref)
            except (OSError, zipfile.BadZipFile, NotImplementedError, RuntimeError) as erro:
                avisos.append(f"{e.nome}: não foi possível abrir ({erro})")
                continue
            if achou:
                return achou
            if ref is None and novo[0] and not no_dia:
                avisos.append(f"{e.nome}: encontrado, mas sem o arquivo '{NOME_TXT}'")
        return None


def achar_txt(raiz, dia_planilha, avisos):
    return Buscador(raiz).achar(dia_planilha, avisos)


def _preparar(origem, temp):
    if origem.membro is None:
        return origem.caminho
    destino = Path(temp) / f"{origem.dia:%Y%m%d}.txt"
    with zipfile.ZipFile(origem.caminho) as zf, zf.open(origem.membro) as src, open(destino, "wb") as out:
        shutil.copyfileobj(src, out)
    return destino


# ---------------------------------------------------------------- leitura
def ler_txt(caminho, placas, renavams=(), progresso=None):
    """Lê um TXT e devolve os registros das placas e/ou renavams pedidos."""
    for codificacao in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return _ler(Path(caminho), set(placas), set(renavams), codificacao, progresso)
        except UnicodeDecodeError:
            continue


def _ler(caminho, placas, renavams, codificacao, progresso):
    registros, sem_rodape = [], []
    cabecalho, colunas = [], []
    pagina = data_mov = titulo_rodape = ""
    modo = None          # "cab", "col" ou "rod"
    pendente = None      # registro esperando a linha do valor
    completado = None    # registro que ainda pode ter NSU em linha própria
    tamanho = caminho.stat().st_size or 1

    with open(caminho, encoding=codificacao) as arq:
        for numero, bruta in enumerate(arq):
            if progresso and numero % 5000 == 0:
                progresso(min(arq.buffer.tell() / tamanho, 1))
            linha = bruta.replace("\x0c", "").rstrip()
            if not linha:
                continue

            achou = RE_PAG.search(linha)
            if achou:                                    # nova página
                cabecalho, colunas = [linha], []
                pagina, data_mov, modo = achou[1], "", "cab"
                completado = None
                continue

            if RE_TPREG.match(linha):
                if "PROVEDOR" in linha or "POSTAL" in linha:   # bloco final
                    titulo_rodape, modo = linha, "rod"
                else:                                          # títulos das colunas
                    colunas, modo = [linha], "col"
                completado = None
                continue

            if modo == "rod":                            # valores do bloco final
                for reg in sem_rodape:
                    reg.rodape = [titulo_rodape, linha]
                sem_rodape, modo = [], None
                continue

            if RE_INICIO.match(linha):
                modo, pendente, completado = None, None, None
                achou = RE_PLACA_REG.search(linha)
                placa = achou[1] if achou else ""
                achou = RE_RENAVAM.search(linha)
                renavam = achou[1].lstrip("0") if achou else ""
                if (placa and placa in placas) or (renavam and renavam in renavams):
                    pendente = Registro(placa, caminho.name, pagina, data_mov,
                                        list(cabecalho), list(colunas), [linha], renavam=renavam)
                    registros.append(pendente)
                    sem_rodape.append(pendente)
                continue

            achou = RE_VALOR.match(linha)
            if achou:
                if pendente:
                    pendente.linhas.append(linha)
                    pendente.valor, pendente.cod_conf = achou[1], achou[2]
                    completado, pendente = pendente, None
                continue

            if completado and linha.strip().isdigit():
                completado.linhas.append(linha)
                completado = None
                continue
            completado = None

            if modo == "cab":
                cabecalho.append(linha)
                data = RE_DATA.search(linha)
                if data:
                    data_mov = data[1]
            elif modo == "col":
                colunas.append(linha)
                if "NSU PRODESP" in linha:
                    modo = None

    if progresso:
        progresso(1)
    return registros


# ---------------------------------------------------------------- documento
def montar_documento(modelo, reg, destino):
    """Copia o modelo (cabeçalho/rodapé) e escreve o relatório no corpo."""
    doc = Document(str(modelo))
    linhas = [*reg.cabecalho, "", *reg.rodape, "", *reg.colunas, "", *reg.linhas]

    # fonte monoespaçada no maior tamanho que caiba sem quebrar linha
    secao = doc.sections[0]
    util = (secao.page_width - secao.left_margin - secao.right_margin) / 12700 - 2
    maior = max(len(t) for t in linhas)
    tamanho = max(4, min(9, int(util / (maior * 0.6) * 2) / 2))

    marcador = next((p for p in doc.paragraphs if MARCADOR in p.text), None)
    if marcador is None:
        corpo = doc.paragraphs
        if len(corpo) == 1 and not corpo[0].runs:   # modelo com corpo vazio
            corpo[0]._element.getparent().remove(corpo[0]._element)

    for texto in linhas:
        par = marcador.insert_paragraph_before("") if marcador else doc.add_paragraph()
        fmt = par.paragraph_format
        fmt.space_before = fmt.space_after = Pt(0)
        fmt.line_spacing = 1.0
        fmt.left_indent = fmt.right_indent = fmt.first_line_indent = Pt(0)
        par.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = par.add_run(texto)
        run.font.name = "Courier New"
        run.font.size = Pt(tamanho)
        rpr = run._element.get_or_add_rPr()
        rpr.rFonts.set(qn("w:eastAsia"), "Courier New")
        run.font.no_proof = True     # sem sublinhado do corretor

    if marcador is not None:
        marcador._element.getparent().remove(marcador._element)
    doc.save(str(destino))


class ConversorPDF:
    """Usa o Microsoft Word instalado no computador."""

    def __enter__(self):
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        self._com = pythoncom
        self.word = win32com.client.DispatchEx("Word.Application")
        self.word.Visible = False
        self.word.DisplayAlerts = 0
        return self

    def converter(self, docx, pdf):
        doc = self.word.Documents.Open(str(Path(docx).resolve()), ReadOnly=True,
                                       AddToRecentFiles=False)
        try:
            doc.ExportAsFixedFormat(str(Path(pdf).resolve()), 17)  # 17 = PDF
        finally:
            doc.Close(False)

    def __exit__(self, *_):
        try:
            self.word.Quit()
        finally:
            self._com.CoUninitialize()


# ---------------------------------------------------------------- processo
def _nome_base(reg):
    return reg.placa or f"RENAVAM_{reg.renavam}"


def gerar(planilha, raiz, modelo, destino, word=True, pdf=False, avisar=None):
    """Lê a planilha, localiza o TXT de cada data e gera um documento por registro."""
    avisar = avisar or (lambda *_: None)
    if not (word or pdf):
        raise ValueError("Marque Word, PDF ou os dois.")
    if not Path(modelo).is_file():
        raise FileNotFoundError(f"Modelo não encontrado: {modelo}")
    if not Path(raiz).is_dir():
        raise FileNotFoundError(f"Pasta de pesquisa não encontrada: {raiz}")

    linhas = ler_planilha(planilha)
    if not linhas:
        raise ValueError("A planilha não tem linhas preenchidas.")

    # linhas repetidas na planilha
    vistas_linha = {}
    for ln in linhas:
        if ln.status:
            continue
        chave = (ln.data, ln.valor, ln.placa, ln.renavam)
        if chave in vistas_linha:
            ln.status = f"LINHA DUPLICADA (igual à linha {vistas_linha[chave]})"
        else:
            vistas_linha[chave] = ln.n

    # 1) localizar o TXT de cada data
    pendentes = [ln for ln in linhas if not ln.status]
    origens, grupos = {}, {}
    busca = Buscador(raiz)
    datas = sorted({ln.data for ln in pendentes})
    for i, d in enumerate(datas):
        avisar(0.08 * i / max(len(datas), 1), f"Procurando pasta de {d:%d/%m/%Y}...")
        avisos = []
        origens[d] = (busca.achar(d, avisos), avisos)
    for ln in pendentes:
        origem, avisos = origens[ln.data]
        ln.obs += avisos
        if origem is None:
            ln.status = ("NÃO FOI POSSÍVEL ABRIR O ZIP (veja observações)" if any("abrir" in a for a in avisos)
                         else f"TXT NÃO ENCONTRADO (pastas de {ln.data + timedelta(days=1):%d/%m/%Y} "
                         f"a {ln.data + timedelta(days=MAX_DIAS):%d/%m/%Y})")
            continue
        ln.origem, ln.dia_pasta, ln.dias = origem.rotulo, origem.dia, origem.dias
        if origem.dias > 1:
            ln.obs.append(f"Dados na pasta de {origem.dia:%d/%m/%Y} ({origem.dias} dias após a data)")
        grupos.setdefault((str(origem.caminho), origem.membro), (origem, []))[1].append(ln)

    # 2) ler cada TXT uma vez e casar placa (ou renavam) + valor
    usados = {}
    for gi, (origem, lns) in enumerate(grupos.values()):
        placas = {ln.placa for ln in lns if ln.placa}
        renavams = {ln.renavam for ln in lns if ln.renavam}
        try:
            with tempfile.TemporaryDirectory() as temp:
                arquivo = _preparar(origem, temp)
                regs = ler_txt(arquivo, placas, renavams, lambda f: avisar(
                    0.08 + 0.42 * (gi + f) / len(grupos), f"Lendo {origem.dia:%d/%m/%Y}..."))
        except Exception as erro:   # zip sem acesso, protegido por senha, arquivo bloqueado...
            for ln in lns:
                ln.status = "NÃO FOI POSSÍVEL LER O ARQUIVO (veja observações)"
                ln.obs.append(f"{origem.rotulo}: {type(erro).__name__}: {erro}")
            continue
        por_placa, por_renavam = {}, {}
        for r in regs:
            r.arquivo, r.origem, r.dias = origem.rotulo, origem.rotulo, origem.dias
            if r.placa:
                por_placa.setdefault(r.placa, []).append(r)
            if r.renavam:
                por_renavam.setdefault(r.renavam, []).append(r)
        for ln in lns:
            tentativas = []                       # placa primeiro; se não achar, renavam
            if ln.placa:
                tentativas.append(("placa", por_placa.get(ln.placa, [])))
            if ln.renavam:
                tentativas.append(("renavam", por_renavam.get(ln.renavam, [])))
            todos = [r for _, achados in tentativas for r in achados]
            if not todos:
                ln.status = ("PLACA E RENAVAM NÃO ENCONTRADOS NO TXT" if len(tentativas) == 2 else
                             "PLACA NÃO ENCONTRADA NO TXT" if ln.placa else "RENAVAM NÃO ENCONTRADO NO TXT")
                continue
            iguais = []
            for nome_busca, achados in tentativas:
                iguais = [r for r in achados if parse_valor(r.valor) == ln.valor]
                if iguais:
                    ln.achado_por = nome_busca
                    break
            if not iguais:
                ln.status = "VALOR NÃO CONFERE"
                valores = list(dict.fromkeys(r.valor or "(sem valor)" for r in todos))
                ln.obs.append("Valores no TXT: " + "; ".join(valores))
                continue
            livres = [r for r in iguais if id(r) not in usados]
            if not livres:
                ln.status = f"REGISTRO JÁ USADO PELA LINHA {usados[id(iguais[0])]}"
                continue
            for r in livres:
                if len(r.linhas) < 2:
                    motivo = "registro incompleto (sem linha do valor)"
                elif not r.cabecalho or not r.colunas:
                    motivo = "cabeçalho da página não encontrado"
                elif not r.rodape:
                    motivo = "TXT sem o bloco TP REG final"
                else:
                    usados[id(r)] = ln.n
                    ln.regs.append(r)
                    continue
                ln.obs.append(f"Registro da página {r.pagina} ignorado: {motivo}")
            if not ln.regs:
                ln.status = "NÃO GERADO: registro incompleto no TXT"

    # 3) gerar os documentos
    total = Counter(_nome_base(r) for ln in linhas for r in ln.regs)
    vistas = Counter()
    pasta = Path(destino) / f"Geracao_{datetime.now():%Y%m%d_%H%M%S_%f}"
    pasta.mkdir(parents=True)
    a_gerar = [(ln, r) for ln in linhas for r in ln.regs]
    conversor = ConversorPDF().__enter__() if pdf and a_gerar else None
    try:
        with tempfile.TemporaryDirectory() as temp:
            for i, (ln, reg) in enumerate(a_gerar):
                base = _nome_base(reg)
                vistas[base] += 1
                nome = base + (f"_{vistas[base]}" if total[base] > 1 else "")
                avisar(0.5 + 0.5 * i / len(a_gerar), f"Gerando {nome} ({i + 1}/{len(a_gerar)})")
                try:
                    docx = Path(pasta if word else temp) / f"{nome}.docx"
                    montar_documento(modelo, reg, docx)
                    if word:
                        ln.docs.append(docx.name)
                    if pdf:
                        conversor.converter(docx, pasta / f"{nome}.pdf")
                        ln.docs.append(f"{nome}.pdf")
                except Exception as erro:
                    ln.status = f"ERRO: {erro}"
    finally:
        if conversor:
            conversor.__exit__(None, None, None)
    for ln in linhas:
        if ln.regs and not ln.status:
            ln.status = "Gerado" if len(ln.regs) == 1 else f"Gerado ({len(ln.regs)} registros)"

    _salvar_resumo(pasta / "resumo.xlsx", linhas)
    ok = sum(ln.status.startswith("Gerado") for ln in linhas)
    avisar(1, "Concluído")
    return {"pasta": pasta, "documentos": len(a_gerar), "linhas": len(linhas),
            "gerados": ok, "problemas": len(linhas) - ok}


def _salvar_resumo(caminho, linhas):
    wb = Workbook()
    ws = wb.active
    ws.title = "Resumo"
    ws.append(["Linha", "Data (planilha)", "Valor (planilha)", "Placa", "Renavam", "Status", "Arquivos gerados",
               "Pasta usada", "Dias após a data", "Origem", "Página", "Encontrado por", "Observações"])
    for ln in linhas:
        ws.append([
            ln.n, ln.data or str(ln.bruto[0] or ""),
            float(ln.valor) if ln.valor is not None else str(ln.bruto[1] or ""),
            ln.placa or str(ln.bruto[2] or ""), ln.renavam or str(ln.bruto[3] or ""),
            ln.status, ", ".join(ln.docs), ln.dia_pasta, ln.dias or None, ln.origem,
            ", ".join(r.pagina for r in ln.regs), ln.achado_por, " | ".join(ln.obs)])
        linha = ws.max_row
        ws.cell(linha, 2).number_format = ws.cell(linha, 8).number_format = "dd/mm/yyyy"
        ws.cell(linha, 3).number_format = "#,##0.00"
        ws.cell(linha, 5).number_format = "@"
        cor = "FBE9EC" if not ln.status.startswith("Gerado") else ("FFF4CE" if ln.dias > 1 else None)
        if cor:
            for c in ws[linha]:
                c.fill = PatternFill("solid", fgColor=cor)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="CC092F")
    for letra, larg in zip("ABCDEFGHIJKLM", (7, 15, 15, 11, 15, 44, 26, 13, 10, 52, 9, 13, 60)):
        ws.column_dimensions[letra].width = larg
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(caminho)
