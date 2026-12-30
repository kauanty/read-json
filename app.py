"""Tela do extrator de movimento por placa."""
import json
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
CONFIG = Path.home() / ".extrator_movimento_placas.json"


def ler_config():
    try:
        return json.loads(CONFIG.read_text(encoding="utf-8"))
    except Exception:
        return {}


def salvar_config(dados):
    try:
        CONFIG.write_text(json.dumps(dados, ensure_ascii=False), encoding="utf-8")
    except OSError:
        pass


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
        self.geometry("760x700")
        self.minsize(700, 660)
        self.config_ = ler_config()
        raiz = self.config_.get("raiz")
        self.raiz = Path(raiz) if raiz and Path(raiz).is_dir() else None
        destino = self.config_.get("destino")
        self.destino = Path(destino) if destino else BASE / "saida"
        self.planilha = None
        self.fila = queue.Queue()
        self.ocupado = False
        self.botoes = []

        topo = ctk.CTkFrame(self, fg_color=VERMELHO, corner_radius=0, height=64)
        topo.pack(fill="x")
        ctk.CTkLabel(topo, text="Extrator de Movimento por Placa", text_color=BRANCO,
                     font=ctk.CTkFont(size=20, weight="bold")).pack(padx=20, pady=16, anchor="w")

        base = ctk.CTkFrame(self, fg_color="transparent")
        base.pack(side="bottom", fill="x", padx=16, pady=(4, 12))
        self.status = ctk.CTkLabel(base, text="", text_color=CINZA, anchor="w")
        self.status.pack(fill="x")
        self.barra = ctk.CTkProgressBar(base, progress_color=VERMELHO)
        self.barra.set(0)
        self.barra.pack(fill="x", pady=(2, 8))
        self.btn_gerar = self.botao(base, "GERAR DOCUMENTOS", self.iniciar, height=42)
        self.btn_gerar.pack(fill="x")

        # 1. pasta de pesquisa
        c = self.cartao("1. Pasta de pesquisa dos TXT")
        linha = ctk.CTkFrame(c, fg_color="transparent")
        linha.pack(fill="x", padx=12)
        self.botao(linha, "Selecionar pasta", self.escolher_raiz).pack(side="left")
        self.lbl_raiz = ctk.CTkLabel(c, anchor="w", justify="left", wraplength=680)
        self.lbl_raiz.pack(fill="x", padx=12, pady=(4, 0))
        ctk.CTkLabel(c, anchor="w", text_color=CINZA, wraplength=680, justify="left",
                     text="Escolha a pasta 'CBAZÃO E PCON' (a que contém os anos). O sistema reconhece ano, mês e dia "
                          f"em vários formatos, em pasta ou zip, e busca '{core.NOME_TXT}' no dia seguinte "
                          "à data da planilha.").pack(
            fill="x", padx=12, pady=(0, 8))
        self.mostrar_raiz()

        # 2. planilha
        c = self.cartao("2. Planilha (Data, Valor, Placa e/ou Renavam)")
        linha = ctk.CTkFrame(c, fg_color="transparent")
        linha.pack(fill="x", padx=12)
        self.botao(linha, "Selecionar planilha", self.escolher_planilha).pack(side="left")
        self.botao(linha, "Gerar planilha modelo", self.gerar_modelo, claro=True).pack(side="left", padx=8)
        self.lbl_planilha = ctk.CTkLabel(c, text="Nenhuma planilha selecionada", text_color=CINZA,
                                         anchor="w", justify="left", wraplength=680)
        self.lbl_planilha.pack(fill="x", padx=12, pady=(4, 8))

        # 3. saída
        s = self.cartao("3. Saída")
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

        self.after(100, self.ouvir)

    # ---- componentes
    def cartao(self, titulo):
        c = ctk.CTkFrame(self, fg_color=BRANCO, corner_radius=10)
        c.pack(fill="x", padx=16, pady=(10, 0))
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

    def lembrar(self):
        salvar_config({"raiz": str(self.raiz or ""), "destino": str(self.destino)})

    # ---- ações
    def mostrar_raiz(self):
        if self.raiz:
            self.lbl_raiz.configure(text=str(self.raiz), text_color=TEXTO)
        else:
            self.lbl_raiz.configure(text="Nenhuma pasta selecionada", text_color=CINZA)

    def escolher_raiz(self):
        pasta = filedialog.askdirectory(title="Pasta que contém os anos (2021, 2022...)",
                                        initialdir=str(self.raiz) if self.raiz else None)
        if pasta:
            self.raiz = Path(pasta)
            self.mostrar_raiz()
            self.lembrar()

    def escolher_planilha(self):
        arquivo = filedialog.askopenfilename(
            title="Selecione a planilha", filetypes=[("Planilhas", "*.xlsx *.xlsm *.csv")])
        if not arquivo:
            return
        try:
            linhas = core.ler_planilha(arquivo)
        except PermissionError:
            messagebox.showerror("Erro", "Não foi possível abrir a planilha. Feche-a no Excel e tente de novo.")
            return
        except Exception as erro:
            messagebox.showerror("Erro ao ler a planilha", str(erro))
            return
        ruins = sum(bool(ln.status) for ln in linhas)
        self.planilha = Path(arquivo)
        texto = f"{self.planilha.name}: {len(linhas)} linha(s)"
        if ruins:
            texto += f", {ruins} com dado inválido (aparecerão no resumo)"
        self.lbl_planilha.configure(text=texto, text_color=VERMELHO if ruins else TEXTO)

    def gerar_modelo(self):
        arquivo = filedialog.asksaveasfilename(
            title="Salvar planilha modelo", defaultextension=".xlsx",
            initialfile="planilha_modelo.xlsx", filetypes=[("Excel", "*.xlsx")])
        if not arquivo:
            return
        try:
            core.criar_modelo_planilha(arquivo)
        except OSError as erro:
            messagebox.showerror("Erro", f"Não foi possível salvar: {erro}")
            return
        messagebox.showinfo("Planilha modelo", f"Planilha salva em:\n{arquivo}\n\n"
                            "Preencha Data (dd/mm/aaaa), Valor e Placa (7 caracteres).")

    def escolher_destino(self):
        pasta = filedialog.askdirectory()
        if pasta:
            self.destino = Path(pasta)
            self.lbl_destino.configure(text=f"Destino: {self.destino}")
            self.lembrar()

    def iniciar(self):
        if self.ocupado:
            return
        modelo = achar_modelo()
        word, pdf = self.var_word.get(), self.var_pdf.get()
        falta = ("Selecione a pasta de pesquisa." if not self.raiz or not self.raiz.is_dir() else
                 "Selecione a planilha." if not self.planilha else
                 "Marque Word, PDF ou os dois." if not (word or pdf) else
                 "Modelo não encontrado na pasta 'modelo'." if not modelo else "")
        if falta:
            messagebox.showwarning("Atenção", falta)
            return
        try:
            anos = any(core.classificar(p.name)[0] == "ano" for p in self.raiz.iterdir())
        except OSError as erro:
            messagebox.showerror("Erro", f"Não foi possível acessar a pasta de pesquisa:\n{erro}")
            return
        if not anos and not messagebox.askyesno(
                "Pasta de pesquisa",
                "Essa pasta não parece ter pastas de ano (2021, 2022, EXERCÍCIO 2011...).\n\nContinuar mesmo assim?"):
            return
        self.travar(True)
        self.barra.set(0)
        dados = (self.planilha, self.raiz, modelo, self.destino, word, pdf)
        threading.Thread(target=self.trabalhar, args=dados, daemon=True).start()

    def trabalhar(self, *dados):
        try:
            resultado = core.gerar(*dados, avisar=lambda f, m: self.fila.put(("andamento", f, m)))
            self.fila.put(("fim", resultado))
        except PermissionError as erro:
            self.fila.put(("erro", f"Sem permissão para acessar um arquivo ou pasta "
                                   f"(planilha aberta no Excel?):\n{erro}"))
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
        texto = (f"Linhas da planilha: {r['linhas']}\n"
                 f"Documentos gerados: {r['documentos']}\n"
                 f"Linhas com documento: {r['gerados']}\n"
                 f"Linhas com problema: {r['problemas']}\n\n"
                 "Detalhes no resumo.xlsx. Abrir a pasta?")
        self.status.configure(text=f"Concluído: {r['documentos']} documento(s)")
        if messagebox.askyesno("Concluído", texto) and hasattr(os, "startfile"):
            os.startfile(r["pasta"])


if __name__ == "__main__":
    ctk.set_appearance_mode("light")
    App().mainloop()
