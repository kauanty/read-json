"""Tela do extrator de movimento por placa."""
import os
import queue
import sys
import threading
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk

import core

VERMELHO, VERMELHO_ESCURO = "#CC092F", "#96031F"
BRANCO, FUNDO, TEXTO, CINZA = "#FFFFFF", "#F4F4F5", "#222222", "#6B6B6B"

# pasta do .exe (ou do script): é onde fica a pasta "modelo"
BASE = Path(sys.executable if getattr(sys, "frozen", False) else __file__).resolve().parent


def achar_modelo():
    pasta = BASE / "modelo"
    if (pasta / "modelo.docx").is_file():
        return pasta / "modelo.docx"
    outros = [p for p in pasta.glob("*.docx") if not p.name.startswith("~$")]
    return outros[0] if len(outros) == 1 else None


class App(ctk.CTk):
    def __init__(self):
        super().__init__(fg_color=FUNDO)
        self.title("Extrator de Movimento por Placa")
        self.geometry("760x620")
        self.minsize(700, 580)
        self.txts = []
        self.destino = BASE / "saida"
        self.fila = queue.Queue()
        self.ocupado = False
        self.botoes = []

        topo = ctk.CTkFrame(self, fg_color=VERMELHO, corner_radius=0, height=64)
        topo.pack(fill="x")
        ctk.CTkLabel(topo, text="Extrator de Movimento por Placa", text_color=BRANCO,
                     font=ctk.CTkFont(size=20, weight="bold")).pack(padx=20, pady=16, anchor="w")

        # rodapé primeiro, para o botão Gerar nunca ficar cortado
        base = ctk.CTkFrame(self, fg_color="transparent")
        base.pack(side="bottom", fill="x", padx=16, pady=(4, 12))
        self.status = ctk.CTkLabel(base, text="", text_color=CINZA, anchor="w")
        self.status.pack(fill="x")
        self.barra = ctk.CTkProgressBar(base, progress_color=VERMELHO)
        self.barra.set(0)
        self.barra.pack(fill="x", pady=(2, 8))
        self.btn_gerar = self.botao(base, "GERAR DOCUMENTOS", self.iniciar, height=42)
        self.btn_gerar.pack(fill="x")

        # 1. TXT
        c = self.cartao("1. Arquivos TXT (um ou vários: use Ctrl ou Shift)")
        linha = ctk.CTkFrame(c, fg_color="transparent")
        linha.pack(fill="x", padx=12)
        self.botao(linha, "Selecionar TXT", self.escolher_txt).pack(side="left")
        self.botao(linha, "Limpar", self.limpar_txt, claro=True).pack(side="left", padx=8)
        self.lbl_txt = ctk.CTkLabel(c, text="Nenhum arquivo selecionado", text_color=CINZA,
                                    anchor="w", justify="left")
        self.lbl_txt.pack(fill="x", padx=12, pady=(4, 8))

        # 3. Saída (empacotado antes das placas para manter a altura)
        s = self.cartao("3. Saída", side="bottom")
        linha = ctk.CTkFrame(s, fg_color="transparent")
        linha.pack(fill="x", padx=12)
        self.var_word, self.var_pdf = ctk.BooleanVar(value=True), ctk.BooleanVar(value=False)
        for texto, var in (("Word", self.var_word), ("PDF", self.var_pdf)):
            ctk.CTkCheckBox(linha, text=texto, variable=var, text_color=TEXTO,
                            fg_color=VERMELHO, hover_color=VERMELHO_ESCURO,
                            width=80).pack(side="left", padx=(0, 16))
        self.botao(linha, "Pasta de destino", self.escolher_destino, claro=True).pack(side="right")
        self.lbl_destino = ctk.CTkLabel(s, text=f"Destino: {self.destino}", text_color=CINZA,
                                        anchor="w", wraplength=680, justify="left")
        self.lbl_destino.pack(fill="x", padx=12, pady=(4, 0))
        modelo = achar_modelo()
        ctk.CTkLabel(s, anchor="w", text_color=CINZA if modelo else VERMELHO,
                     text=f"Modelo: {modelo.name}" if modelo else
                     "Modelo não encontrado: coloque modelo.docx na pasta 'modelo'"
                     ).pack(fill="x", padx=12, pady=(0, 8))

        # 2. Placas
        p = self.cartao("2. Placas (uma por linha)", expandir=True)
        linha = ctk.CTkFrame(p, fg_color="transparent")
        linha.pack(fill="x", padx=12)
        self.botao(linha, "Importar Excel/CSV", self.importar).pack(side="left")
        self.lbl_placas = ctk.CTkLabel(linha, text="0 placas", text_color=CINZA)
        self.lbl_placas.pack(side="right")
        self.caixa = ctk.CTkTextbox(p, height=90, fg_color=BRANCO, text_color=TEXTO,
                                    border_color="#D4D4D8", border_width=1)
        self.caixa.pack(fill="both", expand=True, padx=12, pady=8)
        self.caixa.bind("<KeyRelease>", lambda _: self.contar())
        self.caixa.bind("<<Paste>>", lambda _: self.after(50, self.contar))

        self.after(100, self.ouvir)

    # ---- componentes
    def cartao(self, titulo, side="top", expandir=False):
        c = ctk.CTkFrame(self, fg_color=BRANCO, corner_radius=10)
        c.pack(side=side, fill="both" if expandir else "x", expand=expandir, padx=16, pady=(10, 0))
        ctk.CTkLabel(c, text=titulo, text_color=VERMELHO, anchor="w",
                     font=ctk.CTkFont(size=14, weight="bold")).pack(fill="x", padx=12, pady=(8, 4))
        return c

    def botao(self, pai, texto, comando, claro=False, **extra):
        b = ctk.CTkButton(
            pai, text=texto, command=comando,
            fg_color=BRANCO if claro else VERMELHO,
            hover_color="#FBE9EC" if claro else VERMELHO_ESCURO,
            text_color=VERMELHO if claro else BRANCO,
            border_color=VERMELHO, border_width=1 if claro else 0,
            font=ctk.CTkFont(weight="bold"), **extra)
        self.botoes.append(b)
        return b

    # ---- ações
    def escolher_txt(self):
        arquivos = filedialog.askopenfilenames(title="Selecione um ou vários TXT",
                                               filetypes=[("Arquivos TXT", "*.txt"), ("Todos", "*.*")])
        if arquivos:
            self.txts = list(arquivos)
            nomes = [Path(a).name for a in self.txts]
            extra = f" e mais {len(nomes) - 4}" if len(nomes) > 4 else ""
            self.lbl_txt.configure(text=f"{len(nomes)} arquivo(s): {', '.join(nomes[:4])}{extra}",
                                   wraplength=680)

    def limpar_txt(self):
        self.txts = []
        self.lbl_txt.configure(text="Nenhum arquivo selecionado")

    def importar(self):
        arquivo = filedialog.askopenfilename(
            filetypes=[("Excel, CSV ou TXT", "*.xlsx *.xlsm *.csv *.txt")])
        if not arquivo:
            return
        try:
            placas = core.importar_placas(arquivo)
        except Exception as erro:
            messagebox.showerror("Erro ao importar", str(erro))
            return
        self.caixa.delete("1.0", "end")
        self.caixa.insert("1.0", "\n".join(placas))
        self.contar()

    def contar(self):
        total = len(core.extrair_placas(self.caixa.get("1.0", "end"))[0])
        self.lbl_placas.configure(text=f"{total} placas")

    def escolher_destino(self):
        pasta = filedialog.askdirectory()
        if pasta:
            self.destino = Path(pasta)
            self.lbl_destino.configure(text=f"Destino: {self.destino}")

    def iniciar(self):
        if self.ocupado:
            return
        placas, ignorados = core.extrair_placas(self.caixa.get("1.0", "end"))
        modelo = achar_modelo()
        word, pdf = self.var_word.get(), self.var_pdf.get()
        falta = ("Selecione ao menos um TXT." if not self.txts else
                 "Informe ao menos uma placa válida." if not placas else
                 "Marque Word, PDF ou os dois." if not (word or pdf) else
                 "Modelo não encontrado na pasta 'modelo'." if not modelo else "")
        if falta:
            messagebox.showwarning("Atenção", falta)
            return
        if ignorados and not messagebox.askyesno(
                "Itens ignorados",
                f"Não parecem placas: {', '.join(ignorados[:10])}\n\nContinuar sem eles?"):
            return
        self.travar(True)
        dados = (list(self.txts), placas, modelo, self.destino, word, pdf)
        threading.Thread(target=self.trabalhar, args=dados, daemon=True).start()

    def trabalhar(self, *dados):
        try:
            resultado = core.gerar(*dados, avisar=lambda f, m: self.fila.put(("andamento", f, m)))
            self.fila.put(("fim", resultado))
        except Exception as erro:
            self.fila.put(("erro", str(erro)))

    def travar(self, ocupado):
        self.ocupado = ocupado
        for b in self.botoes:
            b.configure(state="disabled" if ocupado else "normal")

    def ouvir(self):
        while not self.fila.empty():
            tipo, *dados = self.fila.get()
            if tipo == "andamento":
                self.barra.set(dados[0])
                self.status.configure(text=dados[1])
                continue
            self.travar(False)
            if tipo == "erro":
                self.status.configure(text="Falhou")
                messagebox.showerror("Erro", dados[0])
            else:
                self.finalizar(dados[0])
        self.after(100, self.ouvir)

    def finalizar(self, r):
        texto = (f"Documentos gerados: {r['gerados']}\n"
                 f"Registros não gerados: {r['falhas']}\n"
                 f"Placas não encontradas: {len(r['nao_encontradas'])}\n\n"
                 "Detalhes no resumo.xlsx. Abrir a pasta?")
        self.status.configure(text=f"Concluído: {r['gerados']} documento(s)")
        if messagebox.askyesno("Concluído", texto) and hasattr(os, "startfile"):
            os.startfile(r["pasta"])


if __name__ == "__main__":
    ctk.set_appearance_mode("light")
    App().mainloop()
