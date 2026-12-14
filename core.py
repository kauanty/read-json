"""Leitura dos TXT e geração dos documentos por placa (sem interface)."""
import re
import tempfile
from collections import Counter
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt
from openpyxl import Workbook, load_workbook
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


# ---------------------------------------------------------------- placas
def extrair_placas(texto):
    """Devolve (placas válidas sem repetição, trechos ignorados)."""
    placas, ignorados = [], []
    for trecho in re.split(r"[\n,;\t|]+", texto.upper()):
        trecho = trecho.strip()
        if not trecho:
            continue
        junto = re.sub(r"[\s\-.]", "", trecho)
        if RE_PLACA.fullmatch(junto):
            achadas = [junto]
        else:  # várias placas separadas por espaço
            achadas = []
            for parte in trecho.split():
                parte = parte.replace("-", "")
                if RE_PLACA.fullmatch(parte):
                    achadas.append(parte)
                else:
                    ignorados.append(parte)
        placas.extend(p for p in achadas if p not in placas)
    return placas, ignorados


def importar_placas(caminho):
    """Lê placas de um Excel (.xlsx/.xlsm), CSV ou TXT."""
    caminho = Path(caminho)
    if caminho.suffix.lower() in (".xlsx", ".xlsm"):
        wb = load_workbook(caminho, read_only=True, data_only=True)
        celulas = [str(c) for ws in wb.worksheets
                   for linha in ws.iter_rows(values_only=True)
                   for c in linha if c is not None]
        wb.close()
        texto = "\n".join(celulas)
    else:
        dados = caminho.read_bytes()
        try:
            texto = dados.decode("utf-8-sig")
        except UnicodeDecodeError:
            texto = dados.decode("cp1252", errors="replace")
    return extrair_placas(texto)[0]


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
    linhas = [*reg.cabecalho, "", *reg.colunas, "", *reg.rodape, "", *reg.linhas]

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
def gerar(txts, placas, modelo, destino, word=True, pdf=False, avisar=None):
    """Executa tudo. avisar(fração, mensagem) atualiza a tela."""
    avisar = avisar or (lambda *_: None)
    if not (word or pdf):
        raise ValueError("Marque Word, PDF ou os dois.")
    if not Path(modelo).is_file():
        raise FileNotFoundError(f"Modelo não encontrado: {modelo}")

    registros = []
    for i, txt in enumerate(txts):
        nome = Path(txt).name
        registros += ler_txt(txt, placas, lambda f: avisar(
            (i + f) / len(txts) * 0.4, f"Lendo {nome}..."))

    validos = []
    for reg in registros:
        if len(reg.linhas) < 2:
            reg.status = "NÃO GERADO: registro incompleto (sem linha do valor)"
        elif not reg.cabecalho or not reg.colunas:
            reg.status = "NÃO GERADO: cabeçalho da página não encontrado"
        elif not reg.rodape:
            reg.status = "NÃO GERADO: TXT sem o bloco TP REG final"
        else:
            validos.append(reg)

    pasta = Path(destino) / f"Geracao_{datetime.now():%Y%m%d_%H%M%S_%f}"
    pasta.mkdir(parents=True)
    total, vistas = Counter(r.placa for r in validos), Counter()

    conversor = ConversorPDF().__enter__() if pdf and validos else None
    try:
        with tempfile.TemporaryDirectory() as temp:
            for i, reg in enumerate(validos):
                vistas[reg.placa] += 1
                nome = reg.placa
                if total[reg.placa] > 1:            # ABC1234_1, ABC1234_2...
                    nome += f"_{vistas[reg.placa]}"
                avisar(0.4 + 0.6 * i / len(validos),
                       f"Gerando {nome} ({i + 1}/{len(validos)})")
                try:
                    docx = Path(pasta if word else temp) / f"{nome}.docx"
                    montar_documento(modelo, reg, docx)
                    feitos = [docx.name] if word else []
                    if pdf:
                        conversor.converter(docx, pasta / f"{nome}.pdf")
                        feitos.append(f"{nome}.pdf")
                    reg.saida, reg.status = ", ".join(feitos), "Gerado"
                except Exception as erro:
                    reg.status = f"ERRO: {erro}"
    finally:
        if conversor:
            conversor.__exit__(None, None, None)

    faltantes = [p for p in placas if p not in {r.placa for r in registros}]
    _salvar_resumo(pasta / "resumo.xlsx", registros, faltantes)
    gerados = sum(r.status == "Gerado" for r in registros)
    avisar(1, "Concluído")
    return {"pasta": pasta, "gerados": gerados,
            "falhas": len(registros) - gerados, "nao_encontradas": faltantes}


def _salvar_resumo(caminho, registros, faltantes):
    wb = Workbook()
    ws = wb.active
    ws.title = "Resumo"
    ws.append(["Placa", "Status", "Arquivo gerado", "TXT de origem", "Página",
               "Data movimento", "Valor", "COD-CONF"])
    for r in registros:
        valor = float(r.valor.replace(".", "").replace(",", ".")) if r.valor else None
        ws.append([r.placa, r.status, r.saida, r.arquivo,
                   int(r.pagina) if r.pagina else None, r.data_mov, valor, r.cod_conf])
        ws.cell(ws.max_row, 7).number_format = "#,##0.00"
    for placa in faltantes:
        ws.append([placa, "NÃO ENCONTRADA"])
    for celula in ws[1]:
        celula.font = Font(bold=True, color="FFFFFF")
        celula.fill = PatternFill("solid", fgColor="CC092F")
    for letra, largura in zip("ABCDEFGH", (12, 48, 30, 30, 9, 17, 14, 11)):
        ws.column_dimensions[letra].width = largura
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(caminho)
