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
from openpyxl.utils.datetime import from_excel, to_excel
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Font, PatternFill

PLACA = r"[A-Z]{3}\d[A-Z0-9]\d{2}"
RE_PLACA = re.compile(PLACA)
# 1a linha do registro: TP REG (valor variável), banco, agência, data ...
RE_INICIO = re.compile(r"^\s*\d{2}\s+\d{3}\s+\d{4}\s+\d{8}\b")
# ... terminando em PLACA + MUNIC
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


# ---------------------------------------------------------------- planilha
@dataclass
class Linha:
    n: int
    data: date | None = None
    valor: Decimal | None = None
    placa: str = ""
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


def ler_planilha(caminho):
    """Lê Data, Valor e Placa. Aceita cabeçalho ou colunas na ordem Data, Valor, Placa."""
    brutas = _linhas_brutas(caminho)
    cols, inicio = {"data": 0, "valor": 1, "placa": 2}, 0
    for i, l in enumerate(brutas):
        if all(c in (None, "") for c in l):
            continue
        nomes = [_norm(c) for c in l]
        achou = {k: next((j for j, nm in enumerate(nomes) if k in nm), None) for k in cols}
        if all(j is not None for j in achou.values()):
            cols, inicio = achou, i + 1
        break

    linhas = []
    for i in range(inicio, len(brutas)):
        l = brutas[i]
        d, v, p = (l[cols[k]] if cols[k] < len(l) else None for k in ("data", "valor", "placa"))
        if all(c is None or str(c).strip() == "" for c in (d, v, p)):
            continue
        ln = Linha(i + 1, bruto=(d, v, p))
        ln.data, ln.valor, ln.placa = parse_data(d), parse_valor(v), parse_placa(p) or ""
        erros = [txt for ok, txt in ((ln.data, "DATA INVÁLIDA"), (ln.valor is not None, "VALOR INVÁLIDO"),
                                     (ln.placa, "PLACA INVÁLIDA (7 caracteres)")) if not ok]
        ln.status = "; ".join(erros)
        linhas.append(ln)
    return linhas


def criar_modelo_planilha(caminho):
    """Planilha vazia com os cabeçalhos e validações (placa com 7 caracteres)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Dados"
    ws.append(["Data", "Valor", "Placa"])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="CC092F")
    for letra, larg in zip("ABC", (16, 16, 14)):
        ws.column_dimensions[letra].width = larg
    ultimo = 3000
    for r in range(2, ultimo + 1):
        ws.cell(r, 1).number_format = "dd/mm/yyyy"
        ws.cell(r, 2).number_format = "#,##0.00"
        ws.cell(r, 3).number_format = "@"
    regras = (
        ("A", dict(type="date", operator="between", formula1=str(int(to_excel(datetime(2000, 1, 1)))),
                   formula2=str(int(to_excel(datetime(2099, 12, 31))))),
         "Informe uma data válida, por exemplo 14/04/2025."),
        ("B", dict(type="decimal", operator="greaterThanOrEqual", formula1="0"),
         "Informe um valor numérico, por exemplo 1234,56."),
        ("C", dict(type="textLength", operator="equal", formula1="7"),
         "A placa deve ter exatamente 7 caracteres (sem hífen)."),
    )
    for col, args, msg in regras:
        dv = DataValidation(allow_blank=True, showErrorMessage=True, errorTitle="Valor inválido",
                            error=msg, **args)
        dv.add(f"{col}2:{col}{ultimo}")
        ws.add_data_validation(dv)
    ws.freeze_panes = "A2"
    wb.save(caminho)


# ---------------------------------------------------------------- pastas
@dataclass
class Origem:
    dia: date
    dias: int
    caminho: Path
    membro: str | None
    rotulo: str


def _filhos(base, teste):
    try:
        entradas = sorted(os.scandir(base), key=lambda e: e.name.lower())
    except OSError:
        return []
    return [e for e in entradas if teste(e)]


def _chave(nome):
    """Ignora maiúsculas, espaços e underscores: "IPVA0610 Z-1ZMT0" = "IPVA0610_Z-1ZMT0"."""
    return re.sub(r"[\s_]+", "", nome.lower())


def _txt_em_pasta(pasta):
    alvo = _chave(NOME_TXT)
    for atual, subs, arquivos in os.walk(pasta):
        for a in sorted(arquivos):
            if _chave(a) == alvo:
                return Path(atual) / a
        if len(Path(atual).relative_to(pasta).parts) >= 3:
            subs.clear()
    return None


def _txt_em_zip(caminho):
    alvo = _chave(NOME_TXT)
    with zipfile.ZipFile(caminho) as zf:
        for info in zf.infolist():
            nome = PurePosixPath(info.filename.replace("\\", "/")).name
            if not info.is_dir() and _chave(nome) == alvo:
                return info.filename
    return None


def achar_txt(raiz, dia_planilha, avisos):
    """Procura o TXT do dia seguinte e, se não houver, dos próximos dias."""
    raiz = Path(raiz)
    for n in range(1, MAX_DIAS + 1):
        d = dia_planilha + timedelta(days=n)
        alvo = d.strftime("%Y%m%d")
        eh_ano = lambda e: e.is_dir() and e.name.strip() == str(d.year)
        bases = []   # ano > mes  ou  ano > ano > mes (2023 e 2024)
        for ano in _filhos(raiz, eh_ano):
            bases.append(ano.path)
            bases += [e.path for e in _filhos(ano.path, eh_ano)]
        for base in bases:
            for mes in _filhos(base, lambda e: e.is_dir() and re.match(rf"{d.month:02d}(?!\d)", e.name.strip())):
                dias = _filhos(mes.path, lambda e: (e.is_dir() and e.name.strip() == alvo) or (
                    e.is_file() and e.name.lower().endswith(".zip") and e.name[:-4].strip() == alvo))
                for e in sorted(dias, key=lambda e: not e.is_dir()):   # pasta antes do zip
                    caminho = Path(e.path)
                    rel = caminho.relative_to(raiz)
                    try:
                        if e.is_dir():
                            txt = _txt_em_pasta(caminho)
                            if txt:
                                return Origem(d, n, txt, None, str(txt.relative_to(raiz)))
                        else:
                            membro = _txt_em_zip(caminho)
                            if membro:
                                return Origem(d, n, caminho, membro, f"{rel} > {membro}")
                        avisos.append(f"{e.name}: encontrado, mas sem o arquivo '{NOME_TXT}'")
                    except (OSError, zipfile.BadZipFile, NotImplementedError, RuntimeError) as erro:
                        avisos.append(f"{e.name}: não foi possível abrir ({erro})")
    return None


def _preparar(origem, temp):
    if origem.membro is None:
        return origem.caminho
    destino = Path(temp) / f"{origem.dia:%Y%m%d}.txt"
    with zipfile.ZipFile(origem.caminho) as zf, zf.open(origem.membro) as src, open(destino, "wb") as out:
        shutil.copyfileobj(src, out)
    return destino


# ---------------------------------------------------------------- leitura
def ler_txt(caminho, placas, progresso=None):
    """Lê um TXT e devolve os registros das placas pedidas."""
    for codificacao in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return _ler(Path(caminho), set(placas), codificacao, progresso)
        except UnicodeDecodeError:
            continue


def _ler(caminho, placas, codificacao, progresso):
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
                if achou and achou[1] in placas:
                    pendente = Registro(achou[1], caminho.name, pagina, data_mov,
                                        list(cabecalho), list(colunas), [linha])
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
        chave = (ln.data, ln.valor, ln.placa)
        if chave in vistas_linha:
            ln.status = f"LINHA DUPLICADA (igual à linha {vistas_linha[chave]})"
        else:
            vistas_linha[chave] = ln.n

    # 1) localizar o TXT de cada data
    pendentes = [ln for ln in linhas if not ln.status]
    origens, grupos = {}, {}
    datas = sorted({ln.data for ln in pendentes})
    for i, d in enumerate(datas):
        avisar(0.08 * i / max(len(datas), 1), f"Procurando pasta de {d:%d/%m/%Y}...")
        avisos = []
        origens[d] = (achar_txt(raiz, d, avisos), avisos)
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

    # 2) ler cada TXT uma vez e casar placa + valor
    usados = {}
    for gi, (origem, lns) in enumerate(grupos.values()):
        placas = {ln.placa for ln in lns}
        try:
            with tempfile.TemporaryDirectory() as temp:
                arquivo = _preparar(origem, temp)
                regs = ler_txt(arquivo, placas, lambda f: avisar(
                    0.08 + 0.42 * (gi + f) / len(grupos), f"Lendo {origem.dia:%d/%m/%Y}..."))
        except Exception as erro:   # zip sem acesso, protegido por senha, arquivo bloqueado...
            for ln in lns:
                ln.status = "NÃO FOI POSSÍVEL LER O ARQUIVO (veja observações)"
                ln.obs.append(f"{origem.rotulo}: {type(erro).__name__}: {erro}")
            continue
        indice = {}
        for r in regs:
            r.arquivo, r.origem, r.dias = origem.rotulo, origem.rotulo, origem.dias
            indice.setdefault(r.placa, []).append(r)
        for ln in lns:
            achados = indice.get(ln.placa, [])
            if not achados:
                ln.status = "PLACA NÃO ENCONTRADA NO TXT"
                continue
            iguais = [r for r in achados if parse_valor(r.valor) == ln.valor]
            if not iguais:
                ln.status = "VALOR NÃO CONFERE"
                ln.obs.append("Valores da placa no TXT: " + "; ".join(
                    r.valor or "(sem valor)" for r in achados))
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
    total = Counter(r.placa for ln in linhas for r in ln.regs)
    vistas = Counter()
    pasta = Path(destino) / f"Geracao_{datetime.now():%Y%m%d_%H%M%S_%f}"
    pasta.mkdir(parents=True)
    a_gerar = [(ln, r) for ln in linhas for r in ln.regs]
    conversor = ConversorPDF().__enter__() if pdf and a_gerar else None
    try:
        with tempfile.TemporaryDirectory() as temp:
            for i, (ln, reg) in enumerate(a_gerar):
                vistas[reg.placa] += 1
                nome = reg.placa + (f"_{vistas[reg.placa]}" if total[reg.placa] > 1 else "")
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
    ws.append(["Linha", "Data (planilha)", "Valor (planilha)", "Placa", "Status", "Arquivos gerados",
               "Pasta usada", "Dias após a data", "Origem", "Página", "Observações"])
    for ln in linhas:
        ws.append([
            ln.n, ln.data or str(ln.bruto[0] or ""),
            float(ln.valor) if ln.valor is not None else str(ln.bruto[1] or ""),
            ln.placa or str(ln.bruto[2] or ""), ln.status, ", ".join(ln.docs),
            ln.dia_pasta, ln.dias or None, ln.origem,
            ", ".join(r.pagina for r in ln.regs), " | ".join(ln.obs)])
        linha = ws.max_row
        ws.cell(linha, 2).number_format = ws.cell(linha, 7).number_format = "dd/mm/yyyy"
        ws.cell(linha, 3).number_format = "#,##0.00"
        cor = "FBE9EC" if not ln.status.startswith("Gerado") else ("FFF4CE" if ln.dias > 1 else None)
        if cor:
            for c in ws[linha]:
                c.fill = PatternFill("solid", fgColor=cor)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="CC092F")
    for letra, larg in zip("ABCDEFGHIJK", (7, 15, 15, 11, 44, 26, 13, 10, 52, 9, 60)):
        ws.column_dimensions[letra].width = larg
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(caminho)
