# -*- coding: utf-8 -*-
"""
LED FINANCE v2.0 — Automação da Planilha Financeira Diária (Led Tools & Led Chair)
Aplicativo Desktop Windows 100% offline.
"""

import json
import os
import shutil
import subprocess
import sys
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

from motor_excel import (
    REGRAS_PADRAO_FALLBACK,
    carregar_config_exclusoes,
    detectar_metadados_base,
    formatar_brl,
    formatar_pct,
    ler_arquivo_bruto,
    processar_planilha_diaria,
    salvar_config_exclusoes,
)


def obter_pasta_base() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


PASTA_APP = obter_pasta_base()
CAMINHO_CONFIG = os.path.join(PASTA_APP, "config_exclusoes.json")
CAMINHO_HISTORICO = os.path.join(PASTA_APP, "historico_execucoes.json")

COR_SIDEBAR = "#0F172A"
COR_SIDEBAR_CARD = "#1E293B"
COR_BG = "#F1F5F9"
COR_CARD = "#FFFFFF"
COR_BORDA = "#CBD5E1"
COR_VERDE = "#217346"
COR_VERDE_ESC = "#185C37"
COR_VERDE_BG = "#E6F4EC"
COR_AZUL = "#2563EB"
COR_AZUL_BG = "#EFF6FF"
COR_LARANJA = "#EA580C"
COR_LARANJA_BG = "#FFF7ED"
COR_AMBAR = "#D97706"
COR_VERMELHO = "#DC2626"
COR_NAVY = "#1B365D"
COR_TEXTO = "#0F172A"
COR_SUBTEXTO = "#475569"
COR_MUTED = "#64748B"


class AppPlanilhaDiaria(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("LED Finance v2.0 — Automação Planilha Diária (Led Tools & Led Chair)")
        self.geometry("1140x705")
        self.minsize(1020, 630)
        self.configure(bg=COR_BG)

        self.loja_var = tk.StringVar(value="LED TOOLS")
        self.aba_var = tk.StringVar(value=datetime.now().strftime("%d-%m"))
        self.caminho_base = ""
        self.caminho_mensal = ""
        self.ultimo_resultado = None

        cfg = carregar_config_exclusoes(CAMINHO_CONFIG)
        self.regras = cfg["regras"]
        self.somente_neg_var = tk.BooleanVar(value=cfg["somente_liquido_negativo"])
        if not os.path.exists(CAMINHO_CONFIG):
            salvar_config_exclusoes(CAMINHO_CONFIG, self.regras, self.somente_neg_var.get())

        self.historico = self._carregar_historico()

        self._configurar_estilos()
        self._montar_layout_principal()
        self._mostrar_tela("processar")

    def _carregar_historico(self):
        if os.path.exists(CAMINHO_HISTORICO):
            try:
                with open(CAMINHO_HISTORICO, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    if isinstance(data, list):
                        return data
            except Exception:
                pass
        return []

    def _salvar_historico(self):
        try:
            with open(CAMINHO_HISTORICO, "w", encoding="utf-8") as f:
                json.dump(self.historico[:100], f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _configurar_estilos(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure(
            "Treeview",
            background="#FFFFFF",
            foreground=COR_TEXTO,
            fieldbackground="#FFFFFF",
            rowheight=26,
            font=("Segoe UI", 9),
            bordercolor=COR_BORDA,
        )
        style.configure(
            "Treeview.Heading",
            background="#E2E8F0",
            foreground=COR_TEXTO,
            font=("Segoe UI", 9, "bold"),
            relief="flat",
        )
        style.map("Treeview", background=[("selected", "#DBEAFE")], foreground=[("selected", COR_TEXTO)])

    def _montar_layout_principal(self):
        self.sidebar = tk.Frame(self, bg=COR_SIDEBAR, width=235)
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)

        brand_frame = tk.Frame(self.sidebar, bg=COR_SIDEBAR, padx=18, pady=20)
        brand_frame.pack(fill="x")
        tk.Label(
            brand_frame, text="LED FINANCE v2.0", bg=COR_SIDEBAR, fg="#4ADE80",
            font=("Segoe UI", 13, "bold"), anchor="w"
        ).pack(fill="x")
        tk.Label(
            brand_frame, text="Fechamento Diário Auto", bg=COR_SIDEBAR, fg="#94A3B8",
            font=("Segoe UI", 9), anchor="w"
        ).pack(fill="x", pady=(2, 0))

        tk.Frame(self.sidebar, bg=COR_SIDEBAR_CARD, height=1).pack(fill="x", padx=16, pady=(0, 14))

        self.nav_buttons = {}
        nav_defs = [
            ("processar", "▶   Gerar Planilha"),
            ("resultado", "▪   Resultado / KPIs"),
            ("exclusoes", "◆   SKUs de Desova"),
            ("historico", "●   Histórico Diário"),
        ]
        for key, label in nav_defs:
            btn = tk.Button(
                self.sidebar,
                text=label,
                anchor="w",
                padx=16,
                pady=10,
                bd=0,
                cursor="hand2",
                font=("Segoe UI", 10, "bold"),
                bg=COR_SIDEBAR,
                fg="#94A3B8",
                activebackground=COR_VERDE_ESC,
                activeforeground="#FFFFFF",
                command=lambda k=key: self._mostrar_tela(k),
            )
            btn.pack(fill="x", padx=12, pady=3)
            self.nav_buttons[key] = btn

        self.sidebar_status = tk.Frame(
            self.sidebar, bg=COR_SIDEBAR_CARD, padx=12, pady=12,
            highlightbackground="#334155", highlightthickness=1
        )
        self.sidebar_status.pack(side="bottom", fill="x", padx=14, pady=16)

        tk.Label(
            self.sidebar_status, text="REGRAS ATIVAS", bg=COR_SIDEBAR_CARD, fg="#94A3B8",
            font=("Segoe UI", 8, "bold"), anchor="w"
        ).pack(fill="x")

        self.lbl_regras_sidebar = tk.Label(
            self.sidebar_status, text="", bg=COR_SIDEBAR_CARD, fg="#CBD5E1",
            font=("Segoe UI", 8), justify="left", anchor="w"
        )
        self.lbl_regras_sidebar.pack(fill="x", pady=(4, 0))
        self._atualizar_status_sidebar()

        self.main_area = tk.Frame(self, bg=COR_BG)
        self.main_area.pack(side="right", fill="both", expand=True)

        self.telas = {
            "processar": self._criar_tela_processar(),
            "resultado": self._criar_tela_resultado(),
            "exclusoes": self._criar_tela_exclusoes(),
            "historico": self._criar_tela_historico(),
        }

    def _atualizar_status_sidebar(self):
        ativas = sum(1 for r in self.regras if r.get("ativo", True))
        regra_neg = "Somente Líq. < 0" if self.somente_neg_var.get() else "Todos da lista"
        self.lbl_regras_sidebar.config(
            text=(
                f"• Rebate (Col. I): Zerado (0)\n"
                f"• Líquido (Col. J): =F-G-H\n"
                f"• Desova: {ativas} SKUs\n"
                f"• Filtro: {regra_neg}"
            )
        )

    def _mostrar_tela(self, chave: str):
        for frame in self.telas.values():
            frame.pack_forget()
        self.telas[chave].pack(fill="both", expand=True, padx=24, pady=18)

        for k, btn in self.nav_buttons.items():
            btn.config(bg=COR_VERDE if k == chave else COR_SIDEBAR, fg="#FFFFFF" if k == chave else "#94A3B8")

        if chave == "exclusoes":
            self._recarregar_lista_exclusoes()
        elif chave == "historico":
            self._recarregar_tabela_historico()

    # ------------------------------------------------------------------
    # TELA 1: GERAR PLANILHA
    # ------------------------------------------------------------------
    def _criar_tela_processar(self):
        frame = tk.Frame(self.main_area, bg=COR_BG)

        tk.Label(
            frame, text="Gerar Planilha Financeira Diária", bg=COR_BG, fg=COR_TEXTO,
            font=("Segoe UI", 17, "bold"), anchor="w"
        ).pack(fill="x")
        tk.Label(
            frame,
            text="Ao carregar o CSV/XLSX do Base, o app já detecta automaticamente a Loja e a Data da aba (DD-MM).",
            bg=COR_BG, fg=COR_MUTED, font=("Segoe UI", 9), anchor="w"
        ).pack(fill="x", pady=(2, 14))

        # CARD 1: Loja e Nome da Aba
        card1 = tk.Frame(frame, bg=COR_CARD, padx=18, pady=14, highlightbackground=COR_BORDA, highlightthickness=1)
        card1.pack(fill="x", pady=(0, 12))

        top_row = tk.Frame(card1, bg=COR_CARD)
        top_row.pack(fill="x")

        f_loja = tk.Frame(top_row, bg=COR_CARD)
        f_loja.pack(side="left", fill="x", expand=True)
        tk.Label(
            f_loja, text="1. LOJA (AUTO-DETECTADA PELO ARQUIVO DO BASE)", bg=COR_CARD, fg=COR_NAVY,
            font=("Segoe UI", 8, "bold"), anchor="w"
        ).pack(fill="x", pady=(0, 6))

        btns_loja = tk.Frame(f_loja, bg=COR_CARD)
        btns_loja.pack(fill="x")

        self.btn_tools = tk.Button(
            btns_loja, text="●  LED TOOLS", width=18, pady=8, bd=0, cursor="hand2",
            font=("Segoe UI", 10, "bold"), command=lambda: self._selecionar_loja("LED TOOLS")
        )
        self.btn_tools.pack(side="left", padx=(0, 10))

        self.btn_chair = tk.Button(
            btns_loja, text="○  LED CHAIR", width=18, pady=8, bd=0, cursor="hand2",
            font=("Segoe UI", 10, "bold"), command=lambda: self._selecionar_loja("LED CHAIR")
        )
        self.btn_chair.pack(side="left")

        f_aba = tk.Frame(top_row, bg=COR_CARD)
        f_aba.pack(side="left", padx=(24, 16))
        tk.Label(
            f_aba, text="NOME DA ABA (DD-MM)", bg=COR_CARD, fg=COR_MUTED,
            font=("Segoe UI", 8, "bold"), anchor="w"
        ).pack(fill="x", pady=(0, 6))
        tk.Entry(
            f_aba, textvariable=self.aba_var, width=14, font=("Segoe UI", 11, "bold"),
            justify="center", bd=1, relief="solid", bg="#F8FAFC", fg=COR_TEXTO
        ).pack(ipady=5)

        f_badge = tk.Frame(top_row, bg=COR_CARD)
        f_badge.pack(side="right", anchor="s")
        self.lbl_regra_loja = tk.Label(
            f_badge, text="", bg=COR_VERDE_BG, fg=COR_VERDE_ESC, font=("Segoe UI", 8, "bold"),
            padx=12, pady=6, justify="center", highlightbackground=COR_VERDE, highlightthickness=1
        )
        self.lbl_regra_loja.pack()
        self._selecionar_loja("LED TOOLS")

        # CARD 2: Uploads lado a lado
        uploads_row = tk.Frame(frame, bg=COR_BG)
        uploads_row.pack(fill="x", pady=(0, 12))
        uploads_row.grid_columnconfigure(0, weight=1)
        uploads_row.grid_columnconfigure(1, weight=1)

        card_base = tk.Frame(
            uploads_row, bg=COR_CARD, padx=16, pady=14,
            highlightbackground=COR_VERDE, highlightthickness=2
        )
        card_base.grid(row=0, column=0, sticky="nsew", padx=(0, 8))

        tk.Label(
            card_base, text="2. PLANILHA BRUTA DO SISTEMA BASE (OBRIGATÓRIO)",
            bg=COR_CARD, fg=COR_VERDE, font=("Segoe UI", 8, "bold"), anchor="w"
        ).pack(fill="x", pady=(0, 8))

        self.box_base = tk.Frame(
            card_base, bg=COR_VERDE_BG, padx=14, pady=16,
            highlightbackground=COR_VERDE, highlightthickness=1
        )
        self.box_base.pack(fill="both", expand=True)

        self.lbl_base_status = tk.Label(
            self.box_base, text="Nenhum arquivo selecionado", bg=COR_VERDE_BG,
            fg=COR_TEXTO, font=("Segoe UI", 10, "bold"), wraplength=350
        )
        self.lbl_base_status.pack(pady=(2, 4))

        self.lbl_base_info = tk.Label(
            self.box_base, text="Aceita .csv ou .xlsx (Relatório Financeiro por Produto do Base)",
            bg=COR_VERDE_BG, fg=COR_SUBTEXTO, font=("Segoe UI", 8), wraplength=350
        )
        self.lbl_base_info.pack(pady=(0, 12))

        tk.Button(
            self.box_base, text="SELECIONAR PLANILHA DO BASE...", bg=COR_VERDE, fg="#FFFFFF",
            activebackground=COR_VERDE_ESC, activeforeground="#FFFFFF",
            font=("Segoe UI", 9, "bold"), bd=0, padx=16, pady=7, cursor="hand2",
            command=self._escolher_arquivo_base
        ).pack()

        # Direita: Planilha Mensal (Opcional)
        card_mensal = tk.Frame(
            uploads_row, bg=COR_CARD, padx=16, pady=14,
            highlightbackground=COR_BORDA, highlightthickness=1
        )
        card_mensal.grid(row=0, column=1, sticky="nsew", padx=(8, 0))

        tk.Label(
            card_mensal, text="3. ANEXAR NA PLANILHA MENSAL (OPCIONAL)",
            bg=COR_CARD, fg=COR_NAVY, font=("Segoe UI", 8, "bold"), anchor="w"
        ).pack(fill="x", pady=(0, 8))

        self.box_mensal = tk.Frame(
            card_mensal, bg="#F8FAFC", padx=14, pady=16,
            highlightbackground="#94A3B8", highlightthickness=1
        )
        self.box_mensal.pack(fill="both", expand=True)

        self.lbl_mensal_status = tk.Label(
            self.box_mensal, text="Criar arquivo novo avulso do dia", bg="#F8FAFC",
            fg=COR_TEXTO, font=("Segoe UI", 10, "bold"), wraplength=350
        )
        self.lbl_mensal_status.pack(pady=(2, 4))

        self.lbl_mensal_info = tk.Label(
            self.box_mensal,
            text="Opcional: selecione sua planilha do mês (.xlsx) para adicionar a nova aba diretamente dentro dela.",
            bg="#F8FAFC", fg=COR_MUTED, font=("Segoe UI", 8), wraplength=350
        )
        self.lbl_mensal_info.pack(pady=(0, 12))

        btn_mensal_bar = tk.Frame(self.box_mensal, bg="#F8FAFC")
        btn_mensal_bar.pack()
        tk.Button(
            btn_mensal_bar, text="SELECIONAR PLANILHA MENSAL...", bg=COR_AZUL, fg="#FFFFFF",
            activebackground="#1D4ED8", activeforeground="#FFFFFF",
            font=("Segoe UI", 9, "bold"), bd=0, padx=14, pady=7, cursor="hand2",
            command=self._escolher_arquivo_mensal
        ).pack(side="left", padx=(0, 6))

        tk.Button(
            btn_mensal_bar, text="Limpar", bg="#E2E8F0", fg=COR_TEXTO,
            font=("Segoe UI", 9), bd=0, padx=10, pady=7, cursor="hand2",
            command=self._limpar_arquivo_mensal
        ).pack(side="left")

        # CARD 3: Resumo das regras automáticas
        card3 = tk.Frame(frame, bg=COR_CARD, padx=18, pady=12, highlightbackground=COR_BORDA, highlightthickness=1)
        card3.pack(fill="x", pady=(0, 14))

        tk.Label(
            card3, text="O QUE SERÁ EXECUTADO AUTOMATICAMENTE (REGRAS v2.0):",
            bg=COR_CARD, fg=COR_MUTED, font=("Segoe UI", 8, "bold"), anchor="w"
        ).pack(fill="x", pady=(0, 6))

        grid_chk = tk.Frame(card3, bg=COR_CARD)
        grid_chk.pack(fill="x")
        itens_auto = [
            "✓ Limpar colunas do Base → 8 colunas padrão (A–H)",
            "✓ Cabeçalho Negrito + Congelar Linha 1 + SKU A→Z",
            "✓ Converter '.' → ',' em formato Contábil (R$)",
            "✓ Col. I=0 | J (=F-G-H) | K (J/F) | L vazia | M (J/G)",
            "✓ Semáforo Condicional (Verde / Amarelo / Vermelho)",
            "✓ Desova: só remove de F e J se SKU na lista E Líquido < 0",
        ]
        for idx, texto in enumerate(itens_auto):
            tk.Label(
                grid_chk, text=texto, bg=COR_CARD, fg=COR_VERDE_ESC,
                font=("Segoe UI", 8, "bold"), anchor="w"
            ).grid(row=idx // 2, column=idx % 2, sticky="w", padx=(0, 26), pady=2)

        self.btn_gerar = tk.Button(
            frame,
            text="▶   PROCESSAR E GERAR PLANILHA DO DIA",
            bg=COR_VERDE,
            fg="#FFFFFF",
            activebackground=COR_VERDE_ESC,
            activeforeground="#FFFFFF",
            font=("Segoe UI", 12, "bold"),
            bd=0,
            pady=13,
            cursor="hand2",
            command=self._executar_processamento,
        )
        self.btn_gerar.pack(fill="x")

        return frame

    def _selecionar_loja(self, loja: str):
        self.loja_var.set(loja)
        if loja == "LED TOOLS":
            self.btn_tools.config(text="●  LED TOOLS", bg=COR_AZUL, fg="#FFFFFF")
            self.btn_chair.config(text="○  LED CHAIR", bg=COR_LARANJA_BG, fg=COR_LARANJA)
            self.lbl_regra_loja.config(
                text="LED TOOLS: Col. I = 0 (Contábil)\nRodapé inclui =SOMA(I2:I_ult)",
                bg=COR_AZUL_BG, fg=COR_AZUL, highlightbackground=COR_AZUL
            )
        else:
            self.btn_tools.config(text="○  LED TOOLS", bg=COR_AZUL_BG, fg=COR_AZUL)
            self.btn_chair.config(text="●  LED CHAIR", bg=COR_LARANJA, fg="#FFFFFF")
            self.lbl_regra_loja.config(
                text="LED CHAIR: Col. I = 0 (Contábil)\nCol. I SEM SOMA no rodapé",
                bg=COR_LARANJA_BG, fg=COR_LARANJA, highlightbackground=COR_LARANJA
            )

    def _escolher_arquivo_base(self):
        caminho = filedialog.askopenfilename(
            title="Selecione o Relatório Financeiro por Produto baixado do Base",
            filetypes=[("Planilhas CSV e Excel", "*.csv *.xlsx *.xlsm"), ("Todos os arquivos", "*.*")],
        )
        if not caminho:
            return
        self.caminho_base = caminho
        nome = os.path.basename(caminho)
        try:
            cabs, dados = ler_arquivo_bruto(caminho)
            n_linhas = sum(1 for r in dados if any(v is not None and str(v).strip() != "" for v in r))
            meta = detectar_metadados_base(cabs, dados)

            detalhes_auto = []
            if meta.get("loja"):
                self._selecionar_loja(meta["loja"])
                detalhes_auto.append(f"Loja: {meta['loja']}")
            if meta.get("aba"):
                self.aba_var.set(meta["aba"])
                detalhes_auto.append(f"Aba: {meta['aba']}")

            auto_str = f"  •  Auto-detectado ({', '.join(detalhes_auto)})" if detalhes_auto else ""
            self.lbl_base_status.config(text=f"✓  {nome}", fg=COR_VERDE_ESC)
            self.lbl_base_info.config(
                text=f"{n_linhas} pedidos  •  {len(cabs)} colunas{auto_str}"
            )
        except Exception as exc:
            self.lbl_base_status.config(text=f"✓  {nome}", fg=COR_VERDE_ESC)
            self.lbl_base_info.config(text=f"Arquivo pronto (aviso prévia: {exc})")

    def _escolher_arquivo_mensal(self):
        caminho = filedialog.askopenfilename(
            title="Selecione a Planilha Mensal (.xlsx) para anexar a nova aba",
            filetypes=[("Planilha Excel (.xlsx)", "*.xlsx *.xlsm")],
        )
        if not caminho:
            return
        self.caminho_mensal = caminho
        nome = os.path.basename(caminho)
        self.lbl_mensal_status.config(text=f"✓  {nome}", fg=COR_AZUL)
        self.lbl_mensal_info.config(
            text=f"A nova aba '{self.aba_var.get()}' será adicionada dentro deste arquivo (com backup .bak automático se sobrescrever)."
        )

    def _limpar_arquivo_mensal(self):
        self.caminho_mensal = ""
        self.lbl_mensal_status.config(text="Criar arquivo novo avulso do dia", fg=COR_TEXTO)
        self.lbl_mensal_info.config(
            text="Opcional: selecione sua planilha do mês (.xlsx) para adicionar a nova aba diretamente dentro dela."
        )

    def _executar_processamento(self):
        if not self.caminho_base or not os.path.exists(self.caminho_base):
            messagebox.showwarning(
                "Arquivo não selecionado",
                "Selecione primeiro a planilha bruta exportada do sistema Base (bloco 2)."
            )
            return

        aba = self.aba_var.get().strip() or datetime.now().strftime("%d-%m")
        loja = self.loja_var.get()

        if self.caminho_mensal and os.path.exists(self.caminho_mensal):
            base_nome = os.path.splitext(os.path.basename(self.caminho_mensal))[0]
            sugestao_nome = f"{base_nome}.xlsx"
            pasta_init = os.path.dirname(self.caminho_mensal)
        else:
            loja_slug = loja.replace(" ", "_")
            sugestao_nome = f"Planilha_Diaria_{loja_slug}_{aba}.xlsx"
            pasta_init = os.path.dirname(self.caminho_base)

        caminho_saida = filedialog.asksaveasfilename(
            title="Onde salvar a Planilha Pronta (.xlsx)?",
            initialdir=pasta_init,
            initialfile=sugestao_nome,
            defaultextension=".xlsx",
            filetypes=[("Planilha Excel (*.xlsx)", "*.xlsx")],
        )
        if not caminho_saida:
            return

        self.btn_gerar.config(state="disabled", text="Processando planilha... aguarde")
        self.update_idletasks()

        try:
            if self.caminho_mensal and os.path.abspath(caminho_saida) == os.path.abspath(self.caminho_mensal):
                shutil.copy2(self.caminho_mensal, self.caminho_mensal + ".bak")

            res = processar_planilha_diaria(
                caminho_base=self.caminho_base,
                loja=loja,
                nome_aba=aba,
                regras_exclusao=self.regras,
                somente_liquido_negativo=self.somente_neg_var.get(),
                caminho_mensal=self.caminho_mensal or None,
                caminho_saida=caminho_saida,
            )
            self.ultimo_resultado = res

            self.historico.insert(
                0,
                {
                    "data_hora": res["timestamp"],
                    "loja": res["loja"],
                    "aba": res["aba"],
                    "pedidos": res["total_pedidos"],
                    "desova": res["qtd_desova"],
                    "repasse_core": res["repasse_core"],
                    "liquido_core": res["liquido_core"],
                    "margem_core": res["margem_core"],
                    "caminho_saida": res["caminho_saida"],
                },
            )
            self._salvar_historico()

            self._popular_tela_resultado(res)
            self._mostrar_tela("resultado")

        except PermissionError:
            messagebox.showerror(
                "Arquivo aberto no Excel",
                "Não foi possível salvar porque o arquivo de destino está aberto no Excel.\n\n"
                "Feche a planilha no Excel ou salve com outro nome e tente novamente."
            )
        except Exception as exc:
            messagebox.showerror("Erro ao processar planilha", f"Ocorreu um erro:\n\n{exc}")
        finally:
            self.btn_gerar.config(state="normal", text="▶   PROCESSAR E GERAR PLANILHA DO DIA")

    # ------------------------------------------------------------------
    # TELA 2: RESULTADO / KPIs + PRÉVIA EXCEL
    # ------------------------------------------------------------------
    def _criar_tela_resultado(self):
        frame = tk.Frame(self.main_area, bg=COR_BG)

        self.banner_ok = tk.Frame(
            frame, bg=COR_VERDE_BG, padx=16, pady=10,
            highlightbackground=COR_VERDE, highlightthickness=1
        )
        self.banner_ok.pack(fill="x", pady=(0, 12))

        self.lbl_res_titulo = tk.Label(
            self.banner_ok, text="Nenhuma planilha processada nesta sessão ainda.",
            bg=COR_VERDE_BG, fg=COR_VERDE_ESC, font=("Segoe UI", 11, "bold"), anchor="w"
        )
        self.lbl_res_titulo.pack(fill="x")

        self.lbl_res_sub = tk.Label(
            self.banner_ok, text="Vá em 'Gerar Planilha', selecione o arquivo do Base e clique em Processar.",
            bg=COR_VERDE_BG, fg=COR_SUBTEXTO, font=("Segoe UI", 8), anchor="w"
        )
        self.lbl_res_sub.pack(fill="x", pady=(2, 0))

        kpi_row = tk.Frame(frame, bg=COR_BG)
        kpi_row.pack(fill="x", pady=(0, 12))
        for i in range(4):
            kpi_row.grid_columnconfigure(i, weight=1)

        self.kpi_widgets = {}
        kpi_defs = [
            ("repasse", "REPASSE CORE (F)", COR_AZUL),
            ("liquido", "LÍQUIDO CORE (J)", COR_VERDE),
            ("margem", "MARGEM REAL (K)", COR_AMBAR),
            ("markup", "MARKUP REAL (M)", COR_VERMELHO),
        ]
        for idx, (key, titulo, cor_topo) in enumerate(kpi_defs):
            card = tk.Frame(kpi_row, bg=COR_CARD, highlightbackground=COR_BORDA, highlightthickness=1)
            card.grid(row=0, column=idx, sticky="nsew", padx=(0 if idx == 0 else 6, 0 if idx == 3 else 6))
            tk.Frame(card, bg=cor_topo, height=4).pack(fill="x")
            inner = tk.Frame(card, bg=COR_CARD, padx=12, pady=10)
            inner.pack(fill="both", expand=True)
            tk.Label(inner, text=titulo, bg=COR_CARD, fg=COR_MUTED, font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x")
            lbl_v = tk.Label(inner, text="—", bg=COR_CARD, fg=COR_TEXTO, font=("Segoe UI", 15, "bold"), anchor="w")
            lbl_v.pack(fill="x", pady=(4, 2))
            lbl_s = tk.Label(inner, text="Aguardando", bg=COR_CARD, fg=cor_topo, font=("Segoe UI", 8, "bold"), anchor="w")
            lbl_s.pack(fill="x")
            self.kpi_widgets[key] = (lbl_v, lbl_s)

        card_prev = tk.Frame(frame, bg=COR_CARD, padx=14, pady=12, highlightbackground=COR_BORDA, highlightthickness=1)
        card_prev.pack(fill="both", expand=True, pady=(0, 12))

        tk.Label(
            card_prev,
            text="PRÉVIA DOS PEDIDOS  |  Vermelho = FORA da soma (Desova c/ Líq. < 0)  •  Azul = Mantido na soma (Desova c/ Líq. >= 0)",
            bg=COR_CARD, fg=COR_NAVY, font=("Segoe UI", 8, "bold"), anchor="w"
        ).pack(fill="x", pady=(0, 6))

        tree_container = tk.Frame(card_prev, bg=COR_CARD)
        tree_container.pack(fill="both", expand=True)

        cols = ("linha", "sku", "repasse", "custo", "taxas", "liquido", "margem", "markup", "status_desova")
        self.tree_preview = ttk.Treeview(tree_container, columns=cols, show="headings", height=10)
        headers = [
            ("linha", "Lin.", 46, "center"),
            ("sku", "SKU (Col. D)", 230, "w"),
            ("repasse", "Repasse (F)", 92, "e"),
            ("custo", "Custo (G)", 88, "e"),
            ("taxas", "Taxas (H)", 78, "e"),
            ("liquido", "Líquido (J)", 92, "e"),
            ("margem", "Margem (K)", 80, "e"),
            ("markup", "Markup (M)", 80, "e"),
            ("status_desova", "Regra Soma", 125, "center"),
        ]
        for cid, txt, wid, anch in headers:
            self.tree_preview.heading(cid, text=txt)
            self.tree_preview.column(cid, width=wid, anchor=anch)

        scroll_y = ttk.Scrollbar(tree_container, orient="vertical", command=self.tree_preview.yview)
        self.tree_preview.configure(yscrollcommand=scroll_y.set)
        self.tree_preview.pack(side="left", fill="both", expand=True)
        scroll_y.pack(side="right", fill="y")

        self.tree_preview.tag_configure("desova_fora", background="#FEE2E2", foreground="#991B1B")
        self.tree_preview.tag_configure("desova_mantida", background="#DBEAFE", foreground="#1E40AF")
        self.tree_preview.tag_configure("lucro_alto", background="#DCFCE7", foreground="#14532D")
        self.tree_preview.tag_configure("alerta", background="#FEF9C3", foreground="#713F12")
        self.tree_preview.tag_configure("total", background="#E2E8F0", foreground="#0F172A", font=("Segoe UI", 9, "bold"))

        self.lbl_formula_f = tk.Label(
            card_prev, text="Fórmula Rodapé (Col. F): —", bg="#F8FAFC", fg=COR_SUBTEXTO,
            font=("Consolas", 8), anchor="w", padx=8, pady=5, wraplength=820, justify="left"
        )
        self.lbl_formula_f.pack(fill="x", pady=(8, 0))

        act_bar = tk.Frame(frame, bg=COR_BG)
        act_bar.pack(fill="x")
        for i in range(3):
            act_bar.grid_columnconfigure(i, weight=1)

        tk.Button(
            act_bar, text="▶  ABRIR PLANILHA NO EXCEL", bg=COR_VERDE, fg="#FFFFFF",
            activebackground=COR_VERDE_ESC, activeforeground="#FFFFFF",
            font=("Segoe UI", 10, "bold"), bd=0, pady=10, cursor="hand2",
            command=self._abrir_excel_atual
        ).grid(row=0, column=0, sticky="ew", padx=(0, 6))

        tk.Button(
            act_bar, text="↓  ABRIR PASTA DO ARQUIVO", bg=COR_AZUL, fg="#FFFFFF",
            activebackground="#1D4ED8", activeforeground="#FFFFFF",
            font=("Segoe UI", 10, "bold"), bd=0, pady=10, cursor="hand2",
            command=self._abrir_pasta_atual
        ).grid(row=0, column=1, sticky="ew", padx=6)

        tk.Button(
            act_bar, text="▪  COPIAR RESUMO TRELLO", bg="#FFFFFF", fg=COR_NAVY,
            activebackground="#E2E8F0", activeforeground=COR_NAVY,
            font=("Segoe UI", 10, "bold"), bd=1, relief="solid", pady=9, cursor="hand2",
            command=self._copiar_resumo_trello
        ).grid(row=0, column=2, sticky="ew", padx=(6, 0))

        return frame

    def _popular_tela_resultado(self, res: dict):
        self.lbl_res_titulo.config(
            text=f"✓  Planilha gerada com sucesso!  —  {res['loja']}  |  Aba '{res['aba']}'"
        )
        self.lbl_res_sub.config(
            text=(
                f"{res['total_pedidos']} pedidos  •  {res['qtd_desova']} removidos de F/J (Desova c/ Líq. < 0)  •  "
                f"{res['qtd_desova_mantida_positiva']} itens desova mantidos (Líq. >= 0)  •  "
                f"Arquivo: {os.path.basename(res['caminho_saida'])}"
            )
        )

        self.kpi_widgets["repasse"][0].config(text=formatar_brl(res["repasse_core"]))
        self.kpi_widgets["repasse"][1].config(text=f"{res['qtd_desova']} itens (<0) removidos")

        self.kpi_widgets["liquido"][0].config(text=formatar_brl(res["liquido_core"]))
        self.kpi_widgets["liquido"][1].config(text="Fórmula =F-G-H (s/ Rebate)")

        margem = res["margem_core"]
        faixa_m = "Faixa Verde (>15%)" if margem > 0.15 else ("Faixa Amarela (10–15%)" if margem >= 0.10 else "Faixa Vermelha (<10%)")
        self.kpi_widgets["margem"][0].config(text=formatar_pct(margem))
        self.kpi_widgets["margem"][1].config(text=faixa_m)

        self.kpi_widgets["markup"][0].config(text=formatar_pct(res["markup_core"]))
        self.kpi_widgets["markup"][1].config(text=f"Custo Total: {formatar_brl(res['custo_total'])}")

        for row_id in self.tree_preview.get_children():
            self.tree_preview.delete(row_id)

        self.tree_preview.insert(
            "", "end",
            values=(
                res["linha_total"],
                f"TOTAL CORE DO DIA ({res['total_pedidos']} pedidos)",
                formatar_brl(res["repasse_core"]),
                formatar_brl(res["custo_total"]),
                "—",
                formatar_brl(res["liquido_core"]),
                formatar_pct(res["margem_core"]),
                formatar_pct(res["markup_core"]),
                f"-{res['qtd_desova']} (<0)",
            ),
            tags=("total",),
        )

        for item in res["preview_rows"][:350]:
            if item["excluido_soma"]:
                tag = ("desova_fora",)
                st_txt = f"FORA (<0 | {item['regra_desova']})"
            elif item["na_lista_desova"]:
                tag = ("desova_mantida",)
                st_txt = f"Mantido (>=0)"
            elif item["margem"] > 0.15:
                tag = ("lucro_alto",)
                st_txt = "Core"
            elif item["margem"] >= 0.10:
                tag = ("alerta",)
                st_txt = "Core"
            else:
                tag = ()
                st_txt = "Core"

            self.tree_preview.insert(
                "", "end",
                values=(
                    item["linha"],
                    item["sku"],
                    formatar_brl(item["repasse"]),
                    formatar_brl(item["custo"]),
                    formatar_brl(item["taxas"]),
                    formatar_brl(item["liquido"]),
                    formatar_pct(item["margem"]),
                    formatar_pct(item["markup"]),
                    st_txt,
                ),
                tags=tag,
            )

        formula_txt = res["formula_f_pt"]
        if len(formula_txt) > 165:
            formula_txt = formula_txt[:162] + "..."
        self.lbl_formula_f.config(text=f"Fórmula Rodapé (F{res['linha_total']}):  {formula_txt}")

    def _abrir_excel_atual(self):
        if not self.ultimo_resultado:
            messagebox.showinfo("Aviso", "Nenhuma planilha gerada ainda.")
            return
        self._abrir_arquivo_sistema(self.ultimo_resultado["caminho_saida"])

    def _abrir_pasta_atual(self):
        if not self.ultimo_resultado:
            messagebox.showinfo("Aviso", "Nenhuma planilha gerada ainda.")
            return
        self._abrir_arquivo_sistema(os.path.dirname(self.ultimo_resultado["caminho_saida"]))

    def _abrir_arquivo_sistema(self, caminho: str):
        if not os.path.exists(caminho):
            messagebox.showerror("Arquivo não encontrado", f"O caminho não existe mais:\n{caminho}")
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(caminho)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", caminho])
            else:
                subprocess.Popen(["xdg-open", caminho])
        except Exception as exc:
            messagebox.showerror("Erro ao abrir", str(exc))

    def _copiar_resumo_trello(self):
        if not self.ultimo_resultado:
            messagebox.showinfo("Aviso", "Gere uma planilha primeiro para copiar o resumo.")
            return
        texto = self.ultimo_resultado["resumo_trello"]
        self.clipboard_clear()
        self.clipboard_append(texto)
        self.update()
        messagebox.showinfo("Copiado!", f"Resumo pronto para colar no Trello / WhatsApp:\n\n{texto}")

    # ------------------------------------------------------------------
    # TELA 3: GERENCIAR SKUs DE DESOVA / LIQUIDAÇÃO
    # ------------------------------------------------------------------
    def _criar_tela_exclusoes(self):
        frame = tk.Frame(self.main_area, bg=COR_BG)

        tk.Label(
            frame, text="Gerenciar SKUs Removidos das Somas (F e J)", bg=COR_BG, fg=COR_TEXTO,
            font=("Segoe UI", 16, "bold"), anchor="w"
        ).pack(fill="x")
        tk.Label(
            frame,
            text="Regra ativa: um item da lista só é removido das somas F e J quando seu Líquido ficar abaixo de 0 (sem apagar a linha).",
            bg=COR_BG, fg=COR_MUTED, font=("Segoe UI", 9), anchor="w"
        ).pack(fill="x", pady=(2, 10))

        # Toggle da condição Líquido < 0
        opt_card = tk.Frame(frame, bg=COR_AZUL_BG, padx=14, pady=9, highlightbackground=COR_AZUL, highlightthickness=1)
        opt_card.pack(fill="x", pady=(0, 10))
        tk.Checkbutton(
            opt_card,
            text="Remover das somas F e J SOMENTE quando o Líquido do item for menor que zero (< 0)  [Recomendado]",
            variable=self.somente_neg_var,
            bg=COR_AZUL_BG,
            fg=COR_NAVY,
            activebackground=COR_AZUL_BG,
            font=("Segoe UI", 9, "bold"),
            cursor="hand2",
            command=self._salvar_opcao_negativo,
        ).pack(anchor="w")

        # Barra de adição
        add_card = tk.Frame(frame, bg=COR_CARD, padx=14, pady=12, highlightbackground=COR_BORDA, highlightthickness=1)
        add_card.pack(fill="x", pady=(0, 10))

        tk.Label(add_card, text="Código/Palavra do SKU:", bg=COR_CARD, fg=COR_TEXTO, font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w")
        self.ent_novo_cod = tk.Entry(add_card, width=22, font=("Consolas", 10), bd=1, relief="solid")
        self.ent_novo_cod.grid(row=1, column=0, padx=(0, 10), ipady=4)

        tk.Label(add_card, text="Categoria:", bg=COR_CARD, fg=COR_TEXTO, font=("Segoe UI", 9, "bold")).grid(row=0, column=1, sticky="w")
        self.cmb_nova_cat = ttk.Combobox(
            add_card, values=["Cadeiras (Desova)", "Natal & Metais", "Outros / Liquidação"],
            width=20, state="readonly", font=("Segoe UI", 9)
        )
        self.cmb_nova_cat.set("Cadeiras (Desova)")
        self.cmb_nova_cat.grid(row=1, column=1, padx=(0, 10), ipady=3)

        tk.Label(add_card, text="Descrição (opcional):", bg=COR_CARD, fg=COR_TEXTO, font=("Segoe UI", 9, "bold")).grid(row=0, column=2, sticky="w")
        self.ent_nova_desc = tk.Entry(add_card, width=28, font=("Segoe UI", 9), bd=1, relief="solid")
        self.ent_nova_desc.grid(row=1, column=2, padx=(0, 10), ipady=4)

        tk.Button(
            add_card, text="+ ADICIONAR SKU", bg=COR_VERDE, fg="#FFFFFF",
            activebackground=COR_VERDE_ESC, activeforeground="#FFFFFF",
            font=("Segoe UI", 9, "bold"), bd=0, padx=14, pady=6, cursor="hand2",
            command=self._adicionar_regra_sku
        ).grid(row=1, column=3)

        list_card = tk.Frame(frame, bg=COR_CARD, padx=14, pady=12, highlightbackground=COR_BORDA, highlightthickness=1)
        list_card.pack(fill="both", expand=True, pady=(0, 10))

        cols = ("status", "codigo", "categoria", "descricao")
        self.tree_regras = ttk.Treeview(list_card, columns=cols, show="headings", height=12)
        self.tree_regras.heading("status", text="Status")
        self.tree_regras.heading("codigo", text="Código / Palavra-chave")
        self.tree_regras.heading("categoria", text="Grupo")
        self.tree_regras.heading("descricao", text="Descrição / Exemplos")

        self.tree_regras.column("status", width=95, anchor="center")
        self.tree_regras.column("codigo", width=180, anchor="w")
        self.tree_regras.column("categoria", width=170, anchor="w")
        self.tree_regras.column("descricao", width=360, anchor="w")

        scroll_r = ttk.Scrollbar(list_card, orient="vertical", command=self.tree_regras.yview)
        self.tree_regras.configure(yscrollcommand=scroll_r.set)
        self.tree_regras.pack(side="left", fill="both", expand=True)
        scroll_r.pack(side="right", fill="y")

        self.tree_regras.tag_configure("ativo", background="#E6F4EC", foreground="#14532D")
        self.tree_regras.tag_configure("inativo", background="#F1F5F9", foreground="#64748B")
        self.tree_regras.bind("<Double-1>", lambda _e: self._alternar_status_regra())

        bar = tk.Frame(frame, bg=COR_BG)
        bar.pack(fill="x")

        tk.Button(
            bar, text="Ativar / Desativar Selecionado", bg=COR_AZUL, fg="#FFFFFF",
            font=("Segoe UI", 9, "bold"), bd=0, padx=14, pady=8, cursor="hand2",
            command=self._alternar_status_regra
        ).pack(side="left", padx=(0, 8))

        tk.Button(
            bar, text="Excluir Selecionado", bg=COR_VERMELHO, fg="#FFFFFF",
            font=("Segoe UI", 9, "bold"), bd=0, padx=14, pady=8, cursor="hand2",
            command=self._excluir_regra_sku
        ).pack(side="left", padx=(0, 8))

        tk.Button(
            bar, text="Restaurar Lista Padrão", bg="#E2E8F0", fg=COR_TEXTO,
            font=("Segoe UI", 9), bd=0, padx=14, pady=8, cursor="hand2",
            command=self._restaurar_regras_padrao
        ).pack(side="right")

        return frame

    def _salvar_opcao_negativo(self):
        salvar_config_exclusoes(CAMINHO_CONFIG, self.regras, self.somente_neg_var.get())
        self._atualizar_status_sidebar()

    def _recarregar_lista_exclusoes(self):
        for rid in self.tree_regras.get_children():
            self.tree_regras.delete(rid)
        for idx, r in enumerate(self.regras):
            ativo = r.get("ativo", True)
            self.tree_regras.insert(
                "", "end", iid=str(idx),
                values=("ATIVO" if ativo else "INATIVO", r.get("codigo", ""), r.get("categoria", ""), r.get("descricao", "")),
                tags=("ativo",) if ativo else ("inativo",)
            )
        self._atualizar_status_sidebar()

    def _adicionar_regra_sku(self):
        cod = self.ent_novo_cod.get().strip().upper()
        if not cod:
            messagebox.showwarning("Campo vazio", "Digite um código ou palavra-chave de SKU.")
            return
        cat = self.cmb_nova_cat.get()
        desc = self.ent_nova_desc.get().strip() or "Adicionado manualmente"
        self.regras.append({"codigo": cod, "categoria": cat, "descricao": desc, "ativo": True})
        salvar_config_exclusoes(CAMINHO_CONFIG, self.regras, self.somente_neg_var.get())
        self.ent_novo_cod.delete(0, "end")
        self.ent_nova_desc.delete(0, "end")
        self._recarregar_lista_exclusoes()

    def _alternar_status_regra(self):
        sel = self.tree_regras.selection()
        if not sel:
            messagebox.showinfo("Selecione um item", "Clique em um SKU da lista para ativar ou desativar.")
            return
        idx = int(sel[0])
        self.regras[idx]["ativo"] = not self.regras[idx].get("ativo", True)
        salvar_config_exclusoes(CAMINHO_CONFIG, self.regras, self.somente_neg_var.get())
        self._recarregar_lista_exclusoes()

    def _excluir_regra_sku(self):
        sel = self.tree_regras.selection()
        if not sel:
            messagebox.showinfo("Selecione um item", "Clique em um SKU da lista para excluir.")
            return
        idx = int(sel[0])
        cod = self.regras[idx].get("codigo", "")
        if messagebox.askyesno("Confirmar exclusão", f"Remover permanentemente a regra '{cod}'?"):
            self.regras.pop(idx)
            salvar_config_exclusoes(CAMINHO_CONFIG, self.regras, self.somente_neg_var.get())
            self._recarregar_lista_exclusoes()

    def _restaurar_regras_padrao(self):
        if messagebox.askyesno("Restaurar padrão", "Restaurar os 12 grupos de SKUs padrão e a regra 'Somente Líquido < 0'?"):
            self.regras = [dict(r) for r in REGRAS_PADRAO_FALLBACK]
            self.somente_neg_var.set(True)
            salvar_config_exclusoes(CAMINHO_CONFIG, self.regras, True)
            self._recarregar_lista_exclusoes()

    # ------------------------------------------------------------------
    # TELA 4: HISTÓRICO DIÁRIO
    # ------------------------------------------------------------------
    def _criar_tela_historico(self):
        frame = tk.Frame(self.main_area, bg=COR_BG)

        tk.Label(
            frame, text="Histórico de Planilhas Geradas", bg=COR_BG, fg=COR_TEXTO,
            font=("Segoe UI", 16, "bold"), anchor="w"
        ).pack(fill="x")
        tk.Label(
            frame, text="Dê duplo clique em qualquer registro para abrir novamente a planilha gerada no Excel.",
            bg=COR_BG, fg=COR_MUTED, font=("Segoe UI", 9), anchor="w"
        ).pack(fill="x", pady=(2, 12))

        card = tk.Frame(frame, bg=COR_CARD, padx=14, pady=12, highlightbackground=COR_BORDA, highlightthickness=1)
        card.pack(fill="both", expand=True, pady=(0, 10))

        cols = ("data", "loja", "aba", "pedidos", "desova", "repasse", "liquido", "margem")
        self.tree_hist = ttk.Treeview(card, columns=cols, show="headings", height=16)
        h_defs = [
            ("data", "Processado em", 125, "center"),
            ("loja", "Loja", 100, "center"),
            ("aba", "Aba", 70, "center"),
            ("pedidos", "Pedidos", 70, "center"),
            ("desova", "Desova (<0)", 85, "center"),
            ("repasse", "Repasse Core", 125, "e"),
            ("liquido", "Líquido Core", 120, "e"),
            ("margem", "Margem %", 90, "e"),
        ]
        for cid, txt, wid, anch in h_defs:
            self.tree_hist.heading(cid, text=txt)
            self.tree_hist.column(cid, width=wid, anchor=anch)

        scroll_h = ttk.Scrollbar(card, orient="vertical", command=self.tree_hist.yview)
        self.tree_hist.configure(yscrollcommand=scroll_h.set)
        self.tree_hist.pack(side="left", fill="both", expand=True)
        scroll_h.pack(side="right", fill="y")
        self.tree_hist.bind("<Double-1>", lambda _e: self._abrir_item_historico())

        bar = tk.Frame(frame, bg=COR_BG)
        bar.pack(fill="x")
        tk.Button(
            bar, text="▶  Abrir Planilha Selecionada no Excel", bg=COR_VERDE, fg="#FFFFFF",
            font=("Segoe UI", 9, "bold"), bd=0, padx=16, pady=8, cursor="hand2",
            command=self._abrir_item_historico
        ).pack(side="left")

        return frame

    def _recarregar_tabela_historico(self):
        for rid in self.tree_hist.get_children():
            self.tree_hist.delete(rid)
        for idx, h in enumerate(self.historico):
            self.tree_hist.insert(
                "", "end", iid=str(idx),
                values=(
                    h.get("data_hora", ""),
                    h.get("loja", ""),
                    h.get("aba", ""),
                    h.get("pedidos", 0),
                    h.get("desova", 0),
                    formatar_brl(h.get("repasse_core", 0.0)),
                    formatar_brl(h.get("liquido_core", 0.0)),
                    formatar_pct(h.get("margem_core", 0.0)),
                )
            )

    def _abrir_item_historico(self):
        sel = self.tree_hist.selection()
        if not sel:
            messagebox.showinfo("Aviso", "Selecione um registro do histórico.")
            return
        idx = int(sel[0])
        self._abrir_arquivo_sistema(self.historico[idx].get("caminho_saida", ""))


if __name__ == "__main__":
    app = AppPlanilhaDiaria()
    app.mainloop()
