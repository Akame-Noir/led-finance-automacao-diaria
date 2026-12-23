# -*- coding: utf-8 -*-
"""
LED Finance v3.0 — Interface Desktop Multi-Plataforma
Shopee (Led Tools / Led Chair) · Mercado Livre (Led Tools / Led Home) · TikTok Shop (Led Tools / Led Home)
"""

import json
import os
import re
import subprocess
import sys
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk
from typing import Any, Dict, List, Optional

import motor_excel as me
from perfis_lojas import PROFILES, PROFILE_ORDER, get_profile

APP_TITLE = "LED Finance v3.0.2 — Automação Diária Multi-Plataforma"
if getattr(sys, "frozen", False):
    APP_DIR = os.path.dirname(sys.executable)
    BUNDLE_DIR = getattr(sys, "_MEIPASS", APP_DIR)
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))
    BUNDLE_DIR = APP_DIR

CONFIG_FILE = os.path.join(APP_DIR, "config_exclusoes.json")
if not os.path.isfile(CONFIG_FILE):
    bundled_cfg = os.path.join(BUNDLE_DIR, "config_exclusoes.json")
    if os.path.isfile(bundled_cfg) and os.path.abspath(bundled_cfg) != os.path.abspath(CONFIG_FILE):
        try:
            import shutil as _shutil
            _shutil.copy2(bundled_cfg, CONFIG_FILE)
        except Exception:
            pass
HISTORY_FILE = os.path.join(APP_DIR, "historico_execucoes.json")
MONTHLY_MAP_FILE = os.path.join(APP_DIR, "planilhas_mensais.json")

# Paleta moderna clara + acento laranja LedTools
BG_MAIN = "#F4F6F9"
BG_CARD = "#FFFFFF"
BG_SIDEBAR = "#111827"
BG_SIDEBAR_ACT = "#1F2937"
ACCENT = "#EA580C"
ACCENT_HOVER = "#C2410C"
TEXT_DARK = "#0F172A"
TEXT_MUTED = "#64748B"
BORDER_COLOR = "#E2E8F0"
GREEN = "#15803D"
RED = "#DC2626"
AMBER = "#B45309"
BLUE = "#1D4ED8"


def open_path_os(path: str):
    if not path or not os.path.exists(path):
        messagebox.showwarning("Arquivo não encontrado", f"Caminho inexistente:\n{path}")
        return
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception as e:
        messagebox.showerror("Erro ao abrir", str(e))


class LedFinanceApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1260x780")
        self.minsize(1060, 680)
        self.configure(bg=BG_MAIN)

        self.cfg, self.cfg_active_path = me.load_config(CONFIG_FILE)
        self.monthly_map = self._load_json(MONTHLY_MAP_FILE, {})
        self.history = self._load_json(HISTORY_FILE, [])
        self.last_result: Optional[Dict[str, Any]] = None
        self.batch_files: List[Dict[str, Any]] = []
        self.batch_results: List[Dict[str, Any]] = []
        self.active_filter_mode = tk.StringVar(value="TODOS")
        self.search_var = tk.StringVar(value="")

        self._setup_styles()
        self._build_layout()
        self._show_page("gerar")

    def _load_json(self, path: str, fallback: Any) -> Any:
        if os.path.isfile(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                pass
        return fallback

    def _save_json(self, path: str, data: Any):
        try:
            with open(path, "w", encoding="utf-8", newline="\n") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _setup_styles(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("TFrame", background=BG_MAIN)
        style.configure("Card.TFrame", background=BG_CARD, relief="flat")
        style.configure("TLabel", background=BG_MAIN, foreground=TEXT_DARK, font=("Segoe UI", 10))
        style.configure("Card.TLabel", background=BG_CARD, foreground=TEXT_DARK, font=("Segoe UI", 10))
        style.configure("Muted.TLabel", background=BG_CARD, foreground=TEXT_MUTED, font=("Segoe UI", 9))
        style.configure("Title.TLabel", background=BG_MAIN, foreground=TEXT_DARK, font=("Segoe UI", 16, "bold"))
        style.configure("SubTitle.TLabel", background=BG_CARD, foreground=TEXT_DARK, font=("Segoe UI", 11, "bold"))
        style.configure("Treeview", font=("Segoe UI", 9), rowheight=24, background="#FFFFFF", fieldbackground="#FFFFFF")
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"), background="#E2E8F0", foreground=TEXT_DARK)
        style.configure("Accent.TButton", font=("Segoe UI", 10, "bold"), foreground="#FFFFFF", background=ACCENT, padding=(14, 8))
        style.map("Accent.TButton", background=[("active", ACCENT_HOVER)])
        style.configure("Sec.TButton", font=("Segoe UI", 9, "bold"), padding=(10, 6))

    # ------------------------------------------------------------------
    # Layout Principal (Sidebar + Container de Páginas)
    # ------------------------------------------------------------------
    def _build_layout(self):
        # Sidebar esquerda
        self.sidebar = tk.Frame(self, bg=BG_SIDEBAR, width=230)
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)

        brand = tk.Frame(self.sidebar, bg=BG_SIDEBAR, pady=20, padx=16)
        brand.pack(fill="x")
        tk.Label(brand, text="LED FINANCE", bg=BG_SIDEBAR, fg="#FFFFFF", font=("Segoe UI", 15, "bold")).pack(anchor="w")
        tk.Label(brand, text="v3.0.2 · Multi-Plataforma", bg=BG_SIDEBAR, fg="#FB923C", font=("Segoe UI", 9, "bold")).pack(anchor="w")
        tk.Label(brand, text="Shopee · Mercado Livre · TikTok", bg=BG_SIDEBAR, fg="#94A3B8", font=("Segoe UI", 8)).pack(anchor="w", pady=(2, 0))

        tk.Frame(self.sidebar, bg="#1F2937", height=1).pack(fill="x", padx=14, pady=(0, 10))

        self.nav_buttons: Dict[str, tk.Button] = {}
        nav_items = [
            ("gerar", "📄  Gerar Planilha"),
            ("resultado", "📊  Resultado & Auditoria"),
            ("lote", "⚡  Modo Lote (Batch)"),
            ("desova", "🛡️  Desova & Blindagem"),
            ("historico", "🕒  Histórico"),
        ]
        for key, label in nav_items:
            btn = tk.Button(
                self.sidebar,
                text=label,
                anchor="w",
                padx=18,
                pady=11,
                bg=BG_SIDEBAR,
                fg="#E2E8F0",
                activebackground=BG_SIDEBAR_ACT,
                activeforeground="#FFFFFF",
                bd=0,
                relief="flat",
                font=("Segoe UI", 10, "bold"),
                cursor="hand2",
                command=lambda k=key: self._show_page(k),
            )
            btn.pack(fill="x", padx=8, pady=2)
            self.nav_buttons[key] = btn

        # Rodapé da sidebar
        foot = tk.Frame(self.sidebar, bg=BG_SIDEBAR, padx=14, pady=14)
        foot.pack(side="bottom", fill="x")
        self.lbl_cfg_status = tk.Label(
            foot,
            text=self._cfg_status_text(),
            bg=BG_SIDEBAR,
            fg="#94A3B8",
            font=("Segoe UI", 8),
            justify="left",
            wraplength=200,
        )
        self.lbl_cfg_status.pack(anchor="w")

        # Área principal
        self.content = tk.Frame(self, bg=BG_MAIN)
        self.content.pack(side="left", fill="both", expand=True)

        self.pages: Dict[str, tk.Frame] = {}
        self._build_page_gerar()
        self._build_page_resultado()
        self._build_page_lote()
        self._build_page_desova()
        self._build_page_historico()

    def _cfg_status_text(self) -> str:
        at_des = sum(1 for r in self.cfg.get("regras_desova", []) if r.get("ativo", True))
        at_exc = sum(1 for e in self.cfg.get("excecoes_blindadas", []) if e.get("ativo", True))
        origem = "Compartilhada" if self.cfg.get("caminho_config_compartilhado") else "Local"
        return f"Config ({origem})\n• {at_des} regras de desova ativas\n• {at_exc} exceção(ões) blindada(s)"

    def _show_page(self, key: str):
        for k, frame in self.pages.items():
            frame.pack_forget()
        self.pages[key].pack(fill="both", expand=True, padx=22, pady=18)
        for k, btn in self.nav_buttons.items():
            if k == key:
                btn.configure(bg=ACCENT, fg="#FFFFFF")
            else:
                btn.configure(bg=BG_SIDEBAR, fg="#E2E8F0")
        if key == "historico":
            self._refresh_history_table()
        elif key == "desova":
            self._refresh_desova_tables()

    # ------------------------------------------------------------------
    # PÁGINA 1: GERAR PLANILHA (INDIVIDUAL)
    # ------------------------------------------------------------------
    def _build_page_gerar(self):
        p = tk.Frame(self.content, bg=BG_MAIN)
        self.pages["gerar"] = p

        ttk.Label(p, text="Gerar Planilha Diária (Individual)", style="Title.TLabel").pack(anchor="w")
        tk.Label(
            p,
            text="Selecione o relatório bruto exportado da Base (.csv ou .xlsx). A loja, a plataforma e a aba são detectadas automaticamente.",
            bg=BG_MAIN,
            fg=TEXT_MUTED,
            font=("Segoe UI", 10),
        ).pack(anchor="w", pady=(2, 14))

        # Card 1: Arquivo da Base
        c1 = self._make_card(p, "1. Relatório Bruto do Sistema Base (.csv ou .xlsx)")
        row1 = tk.Frame(c1, bg=BG_CARD)
        row1.pack(fill="x", pady=(4, 6))
        self.var_base_file = tk.StringVar()
        tk.Entry(row1, textvariable=self.var_base_file, font=("Segoe UI", 10), bg="#F8FAFC", relief="solid", bd=1).pack(
            side="left", fill="x", expand=True, ipady=5, padx=(0, 8)
        )
        ttk.Button(row1, text="SELECIONAR PLANILHA DO BASE", style="Accent.TButton", command=self._pick_base_file).pack(side="left")

        self.lbl_detect_info = tk.Label(
            c1, text="Nenhum arquivo selecionado ainda.", bg=BG_CARD, fg=TEXT_MUTED, font=("Segoe UI", 9)
        )
        self.lbl_detect_info.pack(anchor="w")

        # Card 2: Loja / Plataforma e Aba
        c2 = self._make_card(p, "2. Perfil da Loja, Nome da Aba e Filtros")
        grid2 = tk.Frame(c2, bg=BG_CARD)
        grid2.pack(fill="x", pady=4)

        tk.Label(grid2, text="Loja / Plataforma:", bg=BG_CARD, fg=TEXT_DARK, font=("Segoe UI", 10, "bold")).grid(row=0, column=0, sticky="w", padx=(0, 8))
        self.profile_labels = [PROFILES[k].display_name for k in PROFILE_ORDER]
        self.var_profile = tk.StringVar(value=self.profile_labels[0])
        self.cb_profile = ttk.Combobox(grid2, textvariable=self.var_profile, values=self.profile_labels, state="readonly", width=36, font=("Segoe UI", 10))
        self.cb_profile.grid(row=0, column=1, sticky="w", padx=(0, 20))
        self.cb_profile.bind("<<ComboboxSelected>>", lambda _e: self._on_profile_changed())

        tk.Label(grid2, text="Nome da Aba:", bg=BG_CARD, fg=TEXT_DARK, font=("Segoe UI", 10, "bold")).grid(row=0, column=2, sticky="w", padx=(0, 8))
        self.var_aba = tk.StringVar(value=datetime.now().strftime("%d-%m"))
        tk.Entry(grid2, textvariable=self.var_aba, width=18, font=("Segoe UI", 10), bg="#F8FAFC", relief="solid", bd=1).grid(row=0, column=3, sticky="w", ipady=3)

        self.var_status_filter = tk.BooleanVar(value=True)
        tk.Checkbutton(
            c2,
            text="Aplicar filtro automático de Status por plataforma (remove Canceladas em todas + Não Pagas na Shopee e TikTok)",
            variable=self.var_status_filter,
            bg=BG_CARD,
            fg=TEXT_DARK,
            activebackground=BG_CARD,
            font=("Segoe UI", 10),
        ).pack(anchor="w", pady=(8, 0))

        self.lbl_platform_rule = tk.Label(c2, text="", bg=BG_CARD, fg=BLUE, font=("Segoe UI", 9))
        self.lbl_platform_rule.pack(anchor="w", pady=(4, 0))

        # Card 2B: Auxiliar TikTok (só exibido quando TikTok estiver selecionado)
        self.card_tiktok = self._make_card(p, "2B. Taxas & Afiliados do TikTok Shop (Opcional)")
        tk.Label(
            self.card_tiktok,
            text="Se vazio, o motor calcula automaticamente L (6% + R$6/R$4) e M (6% SFP) com fórmulas nativas (=L+M). "
                 "Ou anexe um relatório do TikTok para cruzar L, M e N (Afiliados) por Numero Pedido MKTP.",
            bg=BG_CARD,
            fg=TEXT_MUTED,
            font=("Segoe UI", 9),
            wraplength=920,
            justify="left",
        ).pack(anchor="w", pady=(0, 6))
        row_tt = tk.Frame(self.card_tiktok, bg=BG_CARD)
        row_tt.pack(fill="x")
        self.var_tiktok_fees = tk.StringVar()
        tk.Entry(row_tt, textvariable=self.var_tiktok_fees, font=("Segoe UI", 10), bg="#F8FAFC", relief="solid", bd=1).pack(
            side="left", fill="x", expand=True, ipady=4, padx=(0, 8)
        )
        ttk.Button(row_tt, text="Selecionar Planilha de Taxas TikTok", style="Sec.TButton", command=self._pick_tiktok_fees).pack(side="left", padx=(0, 6))
        ttk.Button(row_tt, text="Limpar", style="Sec.TButton", command=lambda: self.var_tiktok_fees.set("")).pack(side="left")

        # Card 3: Planilha Mensal (Opcional)
        self.card_monthly = self._make_card(p, "3. Anexar na Planilha Mensal (.xlsx) — Opcional")
        c3 = self.card_monthly
        row3 = tk.Frame(c3, bg=BG_CARD)
        row3.pack(fill="x", pady=(4, 6))
        self.var_monthly_file = tk.StringVar()
        tk.Entry(row3, textvariable=self.var_monthly_file, font=("Segoe UI", 10), bg="#F8FAFC", relief="solid", bd=1).pack(
            side="left", fill="x", expand=True, ipady=4, padx=(0, 8)
        )
        ttk.Button(row3, text="Selecionar Planilha Mensal", style="Sec.TButton", command=self._pick_monthly_file).pack(side="left", padx=(0, 6))
        ttk.Button(row3, text="Limpar", style="Sec.TButton", command=lambda: self.var_monthly_file.set("")).pack(side="left")

        self.var_update_summary = tk.BooleanVar(value=True)
        tk.Checkbutton(
            c3,
            text="Criar / atualizar automaticamente a aba 'Resumo_Mes' (consolidado mensal com todos os dias) ao anexar na planilha mensal",
            variable=self.var_update_summary,
            bg=BG_CARD,
            fg=TEXT_DARK,
            activebackground=BG_CARD,
            font=("Segoe UI", 9),
        ).pack(anchor="w")

        # Botão Processar
        act = tk.Frame(p, bg=BG_MAIN, pady=12)
        act.pack(fill="x")
        ttk.Button(
            act,
            text="▶  PROCESSAR E GERAR PLANILHA DO DIA",
            style="Accent.TButton",
            command=self._run_single_process,
        ).pack(side="left")
        ttk.Button(
            act,
            text="🔍  Apenas Auditar / Visualizar (Sem Salvar)",
            style="Sec.TButton",
            command=lambda: self._run_single_process(dry_run=True),
        ).pack(side="left", padx=(10, 0))

        self._on_profile_changed()

    def _make_card(self, parent, title: str) -> tk.Frame:
        outer = tk.Frame(parent, bg=BG_CARD, highlightbackground=BORDER_COLOR, highlightthickness=1, padx=16, pady=12)
        outer.pack(fill="x", pady=(0, 10))
        tk.Label(outer, text=title, bg=BG_CARD, fg=TEXT_DARK, font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(0, 4))
        return outer

    def _selected_profile_key(self) -> str:
        disp = self.var_profile.get()
        for k in PROFILE_ORDER:
            if PROFILES[k].display_name == disp:
                return k
        return "SHOPEE_LEDTOOLS"

    def _on_profile_changed(self):
        pk = self._selected_profile_key()
        prof = PROFILES[pk]
        if prof.platform == "SHOPEE":
            rule_txt = f"Regra Shopee ({prof.short_tag}): Cols A–M · Líquido = F-G-H · Semáforo 15%/10% · Rebate={'SOMA' if prof.sum_rebate_footer else 'Sem SOMA'} · Filtra Canceladas + Não Pagas."
        elif prof.platform == "MERCADO_LIVRE":
            mk_pos = "M (após CÓDIGO em L)" if prof.ml_codigo_before_markup else "L (CÓDIGO em M)"
            rule_txt = f"Regra Mercado Livre ({prof.short_tag}): Cols A–N · Inclui FRETE (G) + TX ML (H) · TOTAL = E-F-G-H · MARKUP em {mk_pos} · Filtra Canceladas."
        else:
            rule_txt = f"Regra TikTok ({prof.short_tag}): Cols A–N · Taxas = L+M · Afiliados = N · Total = E-F-G-H · Filtra Canceladas + Não Pagas."
        self.lbl_platform_rule.configure(text=rule_txt)

        if prof.platform == "TIKTOK":
            self.card_tiktok.pack(fill="x", pady=(0, 10), before=self.card_monthly)
        else:
            self.card_tiktok.pack_forget()

        # Preenche planilha mensal salva para essa loja se existir
        saved_m = self.monthly_map.get(pk, "")
        if saved_m and os.path.isfile(saved_m):
            self.var_monthly_file.set(saved_m)

    def _pick_base_file(self):
        fp = filedialog.askopenfilename(
            title="Selecione o relatório financeiro da Base",
            filetypes=[("Relatórios Base", "*.csv *.xlsx *.xlsm"), ("Todos os arquivos", "*.*")],
        )
        if not fp:
            return
        self.var_base_file.set(fp)
        try:
            meta = me.inspect_base_file(fp)
            self.var_profile.set(PROFILES[meta["profile_key"]].display_name)
            self.var_aba.set(meta["aba_sugerida"])
            self._on_profile_changed()
            self.lbl_detect_info.configure(
                text=f"Detectado: {meta['profile_name']} | Conta: '{meta['conta'] or 'N/A'}' | {meta['total_linhas']} linhas | Aba sugerida: {meta['aba_sugerida']}",
                fg=GREEN,
            )
        except Exception as e:
            self.lbl_detect_info.configure(text=f"Erro ao inspecionar arquivo: {e}", fg=RED)

    def _pick_tiktok_fees(self):
        fp = filedialog.askopenfilename(
            title="Selecione a planilha de taxas/afiliados do TikTok",
            filetypes=[("Planilhas", "*.xlsx *.csv *.xlsm"), ("Todos", "*.*")],
        )
        if fp:
            self.var_tiktok_fees.set(fp)

    def _pick_monthly_file(self):
        fp = filedialog.askopenfilename(
            title="Selecione a planilha mensal (.xlsx)",
            filetypes=[("Excel", "*.xlsx *.xlsm")],
        )
        if fp:
            self.var_monthly_file.set(fp)
            pk = self._selected_profile_key()
            self.monthly_map[pk] = fp
            self._save_json(MONTHLY_MAP_FILE, self.monthly_map)

    def _run_single_process(self, dry_run: bool = False):
        fp = self.var_base_file.get().strip()
        if not fp or not os.path.isfile(fp):
            messagebox.showwarning("Arquivo obrigatório", "Selecione primeiro a planilha bruta exportada do sistema Base.")
            return

        pk = self._selected_profile_key()
        aba = self.var_aba.get().strip() or datetime.now().strftime("%d-%m")
        tt_fees = self.var_tiktok_fees.get().strip() or None
        monthly_fp = self.var_monthly_file.get().strip() or None

        try:
            res = me.process_base_file(
                filepath=fp,
                profile_key=pk,
                aba_nome=aba,
                config_path=CONFIG_FILE,
                tiktok_fees_file=tt_fees,
                apply_status_filter=self.var_status_filter.get(),
            )
        except Exception as e:
            messagebox.showerror("Erro no processamento", f"Não foi possível processar o arquivo:\n{e}")
            return

        if not dry_run:
            # Alerta se houver Custo = 0 antes de salvar
            crit_alerts = [a for a in res["alerts"] if a["nivel"] == "CRITICO"]
            if crit_alerts:
                msg = "\n".join(f"• {a['mensagem']}" for a in crit_alerts)
                proceed = messagebox.askyesno(
                    "Auditoria Pré-Fechamento — Alertas Críticos",
                    f"Foram detectados alertas críticos antes de gerar o Excel:\n\n{msg}\n\nDeseja continuar e salvar a planilha mesmo assim?",
                )
                if not proceed:
                    self.last_result = res
                    self._populate_result_page(res)
                    self._show_page("resultado")
                    return

            if monthly_fp and os.path.isfile(monthly_fp):
                out_path = filedialog.asksaveasfilename(
                    title="Salvar planilha mensal atualizada",
                    initialdir=os.path.dirname(monthly_fp),
                    initialfile=os.path.basename(monthly_fp),
                    defaultextension=".xlsx",
                    filetypes=[("Excel", "*.xlsx")],
                )
            else:
                safe_aba = re.sub(r'[\\/*?:"<>|]', "_", aba).replace(" ", "_")
                out_path = filedialog.asksaveasfilename(
                    title="Salvar planilha do dia",
                    initialdir=os.path.dirname(fp),
                    initialfile=f"Planilha_Diaria_{res['profile'].short_tag}_{safe_aba}.xlsx",
                    defaultextension=".xlsx",
                    filetypes=[("Excel", "*.xlsx")],
                )
            if not out_path:
                return

            try:
                me.save_result_to_excel(
                    res,
                    output_path=out_path,
                    monthly_workbook_path=monthly_fp if (monthly_fp and os.path.isfile(monthly_fp)) else None,
                    update_monthly_summary=self.var_update_summary.get(),
                )
                self._append_history(res)
            except Exception as e:
                messagebox.showerror("Erro ao salvar Excel", f"Falha ao gravar o arquivo:\n{e}")
                return

        self.last_result = res
        self._populate_result_page(res)
        self._show_page("resultado")

        if not dry_run:
            bkp_msg = f"\nBackup automático criado: {os.path.basename(res['backup_path'])}" if res.get("backup_path") else ""
            messagebox.showinfo(
                "Planilha gerada com sucesso!",
                f"Loja: {res['profile_name']}\nAba: {res['aba_nome']}\nPedidos: {res['total_pedidos']}\n"
                f"Arquivo: {res.get('output_path')}{bkp_msg}",
            )

    def _append_history(self, res: Dict[str, Any]):
        k = res["kpis"]
        self.history.insert(0, {
            "timestamp": datetime.now().strftime("%d/%m/%Y %H:%M"),
            "loja": res["profile_name"],
            "aba": res["aba_nome"],
            "pedidos": res["total_pedidos"],
            "desova": len(res["desova_removida_rows"]),
            "venda_core": k["venda_core"],
            "liquido_core": k["liquido_core"],
            "margem": k["margem_real"],
            "markup": k["markup_real"],
            "arquivo": res.get("output_path", ""),
        })
        self.history = self.history[:200]
        self._save_json(HISTORY_FILE, self.history)

    # ------------------------------------------------------------------
    # PÁGINA 2: RESULTADO, KPIs CLICÁVEIS & AUDITORIA
    # ------------------------------------------------------------------
    def _build_page_resultado(self):
        p = tk.Frame(self.content, bg=BG_MAIN)
        self.pages["resultado"] = p

        hdr = tk.Frame(p, bg=BG_MAIN)
        hdr.pack(fill="x")
        self.lbl_res_title = ttk.Label(hdr, text="Resultado & Auditoria Pré-Fechamento", style="Title.TLabel")
        self.lbl_res_title.pack(side="left")

        # Faixa de 4 KPIs Financeiros
        self.kpi_fin_frame = tk.Frame(p, bg=BG_MAIN, pady=8)
        self.kpi_fin_frame.pack(fill="x")
        self.kpi_fin_labels: Dict[str, tk.Label] = {}
        fin_defs = [
            ("venda_core", "VENDA / REPASSE CORE", TEXT_DARK),
            ("custo_total", "CUSTO TOTAL", TEXT_DARK),
            ("liquido_core", "LÍQUIDO CORE", GREEN),
            ("margem_real", "MARGEM REAL", BLUE),
            ("markup_real", "MARKUP REAL", ACCENT),
        ]
        for key, caption, color in fin_defs:
            box = tk.Frame(self.kpi_fin_frame, bg=BG_CARD, highlightbackground=BORDER_COLOR, highlightthickness=1, padx=12, pady=8)
            box.pack(side="left", fill="x", expand=True, padx=(0, 8))
            tk.Label(box, text=caption, bg=BG_CARD, fg=TEXT_MUTED, font=("Segoe UI", 8, "bold")).pack(anchor="w")
            lbl = tk.Label(box, text="—", bg=BG_CARD, fg=color, font=("Segoe UI", 14, "bold"))
            lbl.pack(anchor="w", pady=(2, 0))
            self.kpi_fin_labels[key] = lbl

        # Painel de Alertas de Auditoria
        self.audit_frame = tk.Frame(p, bg="#FFF7ED", highlightbackground="#FDBA74", highlightthickness=1, padx=12, pady=8)
        self.audit_frame.pack(fill="x", pady=(2, 8))
        self.lbl_audit = tk.Label(
            self.audit_frame,
            text="Processe uma planilha na aba 'Gerar Planilha' para visualizar KPIs e alertas.",
            bg="#FFF7ED",
            fg="#9A3412",
            font=("Segoe UI", 9),
            justify="left",
            wraplength=980,
        )
        self.lbl_audit.pack(anchor="w")

        # Barra de Filtros Clicáveis (estilo Central LedTools) + Busca por SKU
        flt_bar = tk.Frame(p, bg=BG_MAIN, pady=4)
        flt_bar.pack(fill="x")
        self.filter_btns: Dict[str, tk.Button] = {}
        filter_defs = [
            ("TODOS", "Todos (0)"),
            ("DESOVA_REMOVIDA", "Desova Removida (0)"),
            ("PREJUIZO_CORE", "Prejuízo Core <0 (0)"),
            ("MARGEM_BAIXA", "Margem <10% (0)"),
            ("ALERTAS", "Alertas Custo/Venda (0)"),
            ("DESOVA_MANTIDA", "Desova Mantida >=0 (0)"),
        ]
        for fkey, label in filter_defs:
            b = tk.Button(
                flt_bar,
                text=label,
                font=("Segoe UI", 8, "bold"),
                bg="#E2E8F0",
                fg=TEXT_DARK,
                bd=0,
                padx=10,
                pady=5,
                cursor="hand2",
                command=lambda fk=fkey: self._set_result_filter(fk),
            )
            b.pack(side="left", padx=(0, 6))
            self.filter_btns[fkey] = b

        search_box = tk.Frame(flt_bar, bg=BG_MAIN)
        search_box.pack(side="right")
        tk.Label(search_box, text="Buscar SKU/Pedido:", bg=BG_MAIN, fg=TEXT_MUTED, font=("Segoe UI", 9)).pack(side="left", padx=(0, 4))
        ent_s = tk.Entry(search_box, textvariable=self.search_var, width=22, font=("Segoe UI", 10), bg="#FFFFFF", relief="solid", bd=1)
        ent_s.pack(side="left", ipady=2)
        self.search_var.trace_add("write", lambda *_: self._refresh_result_table())

        # Tabela de Pedidos
        tbl_wrap = tk.Frame(p, bg=BG_CARD, highlightbackground=BORDER_COLOR, highlightthickness=1)
        tbl_wrap.pack(fill="both", expand=True, pady=(4, 8))

        cols = ("linha", "pedido", "sku", "qtd", "venda", "custo", "frete_tx", "liquido", "margem", "situacao")
        self.tree_res = ttk.Treeview(tbl_wrap, columns=cols, show="headings")
        headers_cfg = [
            ("linha", "Ln", 42, "center"),
            ("pedido", "Pedido / Anúncio", 140, "w"),
            ("sku", "SKU", 260, "w"),
            ("qtd", "Qtd", 45, "center"),
            ("venda", "Venda/Repasse", 105, "e"),
            ("custo", "Custo", 95, "e"),
            ("frete_tx", "Frete+Taxas", 105, "e"),
            ("liquido", "Líquido", 95, "e"),
            ("margem", "Margem", 78, "e"),
            ("situacao", "Situação / Auditoria", 190, "w"),
        ]
        for cid, txt, w, anc in headers_cfg:
            self.tree_res.heading(cid, text=txt)
            self.tree_res.column(cid, width=w, anchor=anc)

        ysb = ttk.Scrollbar(tbl_wrap, orient="vertical", command=self.tree_res.yview)
        self.tree_res.configure(yscrollcommand=ysb.set)
        self.tree_res.pack(side="left", fill="both", expand=True)
        ysb.pack(side="right", fill="y")

        self.tree_res.tag_configure("desova_rem", background="#FEE2E2", foreground="#991B1B")
        self.tree_res.tag_configure("desova_man", background="#DBEAFE", foreground="#1E3A8A")
        self.tree_res.tag_configure("alerta_crit", background="#FEF3C7", foreground="#92400E")
        self.tree_res.tag_configure("prejuizo_core", background="#FFE4E6", foreground="#9F1239")

        # Rodapé de ações
        act = tk.Frame(p, bg=BG_MAIN)
        act.pack(fill="x")
        ttk.Button(act, text="📂 Abrir Planilha no Excel", style="Accent.TButton", command=self._open_last_excel).pack(side="left")
        ttk.Button(act, text="📁 Abrir Pasta do Arquivo", style="Sec.TButton", command=self._open_last_folder).pack(side="left", padx=8)
        ttk.Button(act, text="📋 Copiar Resumo (Trello / Chat Central)", style="Sec.TButton", command=self._copy_last_summary).pack(side="left")

    def _populate_result_page(self, res: Dict[str, Any]):
        k = res["kpis"]
        self.lbl_res_title.configure(text=f"Resultado — {res['profile_name']} (Aba {res['aba_nome']})")
        self.kpi_fin_labels["venda_core"].configure(text=me.fmt_brl(k["venda_core"]))
        self.kpi_fin_labels["custo_total"].configure(text=me.fmt_brl(k["custo_total"]))
        self.kpi_fin_labels["liquido_core"].configure(
            text=me.fmt_brl(k["liquido_core"]), fg=GREEN if k["liquido_core"] >= 0 else RED
        )
        self.kpi_fin_labels["margem_real"].configure(
            text=me.fmt_pct(k["margem_real"]),
            fg=GREEN if k["margem_real"] > 0.15 else (AMBER if k["margem_real"] >= 0.10 else RED),
        )
        self.kpi_fin_labels["markup_real"].configure(
            text=me.fmt_pct(k["markup_real"]), fg=GREEN if k["markup_real"] > 0.20 else RED
        )

        # Alertas
        if res["alerts"]:
            lines = [f"[{a['nivel']}] {a['mensagem']}" for a in res["alerts"]]
            has_crit = any(a["nivel"] == "CRITICO" for a in res["alerts"])
            bg_a = "#FEF2F2" if has_crit else "#FFF7ED"
            fg_a = "#991B1B" if has_crit else "#9A3412"
            self.audit_frame.configure(bg=bg_a)
            self.lbl_audit.configure(text="\n".join(lines), bg=bg_a, fg=fg_a)
        else:
            self.audit_frame.configure(bg="#ECFDF5")
            self.lbl_audit.configure(text="✅ Auditoria limpa: 0 alertas críticos encontrados neste fechamento.", bg="#ECFDF5", fg="#065F46")

        # Atualiza contadores nos botões clicáveis
        orders = res["orders"]
        cnt_all = len(orders)
        cnt_drem = sum(1 for o in orders if o["desova_status"] == "DESOVA_REMOVIDA")
        cnt_pcore = sum(1 for o in orders if "PREJUIZO_CORE" in o["alertas"])
        cnt_m10 = sum(1 for o in orders if o["margem"] < 0.10)
        cnt_alrt = sum(1 for o in orders if any(x in o["alertas"] for x in ("CUSTO_ZERO", "VENDA_ZERO", "SKU_VAZIO")))
        cnt_dman = sum(1 for o in orders if o["desova_status"] == "DESOVA_MANTIDA")

        labels = {
            "TODOS": f"Todos ({cnt_all})",
            "DESOVA_REMOVIDA": f"Desova Removida ({cnt_drem})",
            "PREJUIZO_CORE": f"Prejuízo Core <0 ({cnt_pcore})",
            "MARGEM_BAIXA": f"Margem <10% ({cnt_m10})",
            "ALERTAS": f"Alertas Custo/Venda ({cnt_alrt})",
            "DESOVA_MANTIDA": f"Desova Mantida >=0 ({cnt_dman})",
        }
        for fk, txt in labels.items():
            self.filter_btns[fk].configure(text=txt)

        self.search_var.set("")
        self._set_result_filter("TODOS")

    def _set_result_filter(self, mode: str):
        self.active_filter_mode.set(mode)
        for fk, btn in self.filter_btns.items():
            if fk == mode:
                btn.configure(bg=ACCENT, fg="#FFFFFF")
            else:
                btn.configure(bg="#E2E8F0", fg=TEXT_DARK)
        self._refresh_result_table()

    def _refresh_result_table(self):
        for item in self.tree_res.get_children():
            self.tree_res.delete(item)
        if not self.last_result:
            return

        mode = self.active_filter_mode.get()
        q = self.search_var.get().strip().lower()

        for o in self.last_result["orders"]:
            if mode == "DESOVA_REMOVIDA" and o["desova_status"] != "DESOVA_REMOVIDA":
                continue
            if mode == "PREJUIZO_CORE" and "PREJUIZO_CORE" not in o["alertas"]:
                continue
            if mode == "MARGEM_BAIXA" and o["margem"] >= 0.10:
                continue
            if mode == "ALERTAS" and not any(x in o["alertas"] for x in ("CUSTO_ZERO", "VENDA_ZERO", "SKU_VAZIO")):
                continue
            if mode == "DESOVA_MANTIDA" and o["desova_status"] != "DESOVA_MANTIDA":
                continue

            if q and (q not in o["sku"].lower() and q not in o["pedido_id"].lower() and q not in o["anuncio_id"].lower()):
                continue

            tag = ""
            sit_parts = []
            if o["desova_status"] == "DESOVA_REMOVIDA":
                tag = "desova_rem"
                sit_parts.append("FORA DA SOMA (Desova <0)")
            elif o["desova_status"] == "DESOVA_MANTIDA":
                tag = "desova_man"
                sit_parts.append("Desova Mantida (>=0)")
            elif o["desova_status"] == "BLINDADO":
                sit_parts.append("Blindado")

            if "CUSTO_ZERO" in o["alertas"]:
                tag = "alerta_crit"
                sit_parts.append("⚠ CUSTO=0")
            if "VENDA_ZERO" in o["alertas"]:
                tag = "alerta_crit"
                sit_parts.append("⚠ VENDA=0")
            if "PREJUIZO_CORE" in o["alertas"] and not tag:
                tag = "prejuizo_core"
                sit_parts.append("Prejuízo Core")

            sit = " | ".join(sit_parts) if sit_parts else "Core OK"
            frete_tx = o["frete"] + o["taxas"] + o["tt_n"]
            id_show = o["pedido_id"] or o["anuncio_id"]

            self.tree_res.insert(
                "",
                "end",
                values=(
                    o["excel_row"],
                    id_show,
                    o["sku"],
                    o["qtd"],
                    me.fmt_brl(o["venda"]),
                    me.fmt_brl(o["custo"]),
                    me.fmt_brl(frete_tx),
                    me.fmt_brl(o["liquido"]),
                    me.fmt_pct(o["margem"]),
                    sit,
                ),
                tags=(tag,) if tag else (),
            )

    def _open_last_excel(self):
        if self.last_result and self.last_result.get("output_path"):
            open_path_os(self.last_result["output_path"])
        else:
            messagebox.showinfo("Sem arquivo salvo", "Esta visualização foi feita no modo auditoria (sem salvar). Clique em Processar e Gerar Planilha.")

    def _open_last_folder(self):
        if self.last_result and self.last_result.get("output_path"):
            open_path_os(os.path.dirname(self.last_result["output_path"]))

    def _copy_last_summary(self):
        if not self.last_result:
            return
        txt = me.build_trello_summary(self.last_result)
        self.clipboard_clear()
        self.clipboard_append(txt)
        messagebox.showinfo("Resumo copiado!", "Resumo formatado copiado para a área de transferência (pronto para colar no Trello ou Chat da Central).")

    # ------------------------------------------------------------------
    # PÁGINA 3: MODO LOTE (BATCH MULTI-LOJA)
    # ------------------------------------------------------------------
    def _build_page_lote(self):
        p = tk.Frame(self.content, bg=BG_MAIN)
        self.pages["lote"] = p

        ttk.Label(p, text="Modo Lote — Fechar Todas as Lojas em 1 Clique", style="Title.TLabel").pack(anchor="w")
        tk.Label(
            p,
            text="Adicione vários CSVs da Base de uma vez (Shopee, Mercado Livre e TikTok juntos). O app identifica cada loja automaticamente.",
            bg=BG_MAIN,
            fg=TEXT_MUTED,
            font=("Segoe UI", 10),
        ).pack(anchor="w", pady=(2, 12))

        top_bar = tk.Frame(p, bg=BG_MAIN)
        top_bar.pack(fill="x", pady=(0, 8))
        ttk.Button(top_bar, text="+ Adicionar Arquivos da Base (.csv / .xlsx)", style="Accent.TButton", command=self._batch_add_files).pack(side="left")
        ttk.Button(top_bar, text="Limpar Fila", style="Sec.TButton", command=self._batch_clear).pack(side="left", padx=8)

        # Fila de arquivos
        q_wrap = tk.Frame(p, bg=BG_CARD, highlightbackground=BORDER_COLOR, highlightthickness=1)
        q_wrap.pack(fill="both", expand=True, pady=(0, 10))
        cols = ("arquivo", "loja", "aba", "linhas", "status")
        self.tree_batch = ttk.Treeview(q_wrap, columns=cols, show="headings", height=10)
        for cid, txt, w, anc in [
            ("arquivo", "Arquivo da Base", 340, "w"),
            ("loja", "Loja Detectada", 230, "w"),
            ("aba", "Aba", 90, "center"),
            ("linhas", "Linhas", 70, "center"),
            ("status", "Resultado / KPIs", 280, "w"),
        ]:
            self.tree_batch.heading(cid, text=txt)
            self.tree_batch.column(cid, width=w, anchor=anc)
        self.tree_batch.pack(fill="both", expand=True)

        # Pasta de saída
        out_card = self._make_card(p, "Destino dos Arquivos Gerados")
        r_out = tk.Frame(out_card, bg=BG_CARD)
        r_out.pack(fill="x")
        self.var_batch_outdir = tk.StringVar(value=os.path.join(APP_DIR, "Saida_Lote"))
        tk.Entry(r_out, textvariable=self.var_batch_outdir, font=("Segoe UI", 10), bg="#F8FAFC", relief="solid", bd=1).pack(
            side="left", fill="x", expand=True, ipady=4, padx=(0, 8)
        )
        ttk.Button(r_out, text="Escolher Pasta", style="Sec.TButton", command=self._batch_pick_outdir).pack(side="left")

        self.var_batch_use_monthly = tk.BooleanVar(value=False)
        tk.Checkbutton(
            out_card,
            text="Se houver planilha mensal vinculada na Tela 1 para aquela loja, anexar diretamente nela (com backup .bak + Resumo_Mes)",
            variable=self.var_batch_use_monthly,
            bg=BG_CARD,
            fg=TEXT_DARK,
            activebackground=BG_CARD,
            font=("Segoe UI", 9),
        ).pack(anchor="w", pady=(6, 0))

        act = tk.Frame(p, bg=BG_MAIN, pady=6)
        act.pack(fill="x")
        ttk.Button(act, text="⚡  PROCESSAR TODAS AS LOJAS EM LOTE", style="Accent.TButton", command=self._batch_run).pack(side="left")
        ttk.Button(act, text="📋 Copiar Resumo Geral do Dia", style="Sec.TButton", command=self._batch_copy_summary).pack(side="left", padx=8)
        ttk.Button(act, text="📁 Abrir Pasta de Saída", style="Sec.TButton", command=lambda: open_path_os(self.var_batch_outdir.get())).pack(side="left")

    def _batch_add_files(self):
        fps = filedialog.askopenfilenames(
            title="Selecione os relatórios da Base (pode marcar várias lojas)",
            filetypes=[("Relatórios Base", "*.csv *.xlsx *.xlsm"), ("Todos", "*.*")],
        )
        if not fps:
            return
        existing = {x["filepath"] for x in self.batch_files}
        for fp in fps:
            if fp in existing:
                continue
            try:
                meta = me.inspect_base_file(fp)
                self.batch_files.append(meta)
                self.tree_batch.insert(
                    "", "end", iid=fp,
                    values=(meta["filename"], meta["profile_name"], meta["aba_sugerida"], meta["total_linhas"], "Pronto para processar")
                )
            except Exception as e:
                messagebox.showwarning("Arquivo ignorado", f"{os.path.basename(fp)}: {e}")

    def _batch_clear(self):
        self.batch_files.clear()
        self.batch_results.clear()
        for iid in self.tree_batch.get_children():
            self.tree_batch.delete(iid)

    def _batch_pick_outdir(self):
        d = filedialog.askdirectory(title="Selecione a pasta de saída do lote")
        if d:
            self.var_batch_outdir.set(d)

    def _batch_run(self):
        if not self.batch_files:
            messagebox.showwarning("Fila vazia", "Adicione pelo menos um arquivo da Base para processar em lote.")
            return
        out_dir = self.var_batch_outdir.get().strip() or os.path.join(APP_DIR, "Saida_Lote")
        mmap = self.monthly_map if self.var_batch_use_monthly.get() else {}
        try:
            self.batch_results = me.process_batch_files(
                [x["filepath"] for x in self.batch_files],
                output_dir=out_dir,
                config_path=CONFIG_FILE,
                monthly_map=mmap,
                update_monthly_summary=True,
            )
            for res in self.batch_results:
                self._append_history(res)
                k = res["kpis"]
                fp = res["source_file"]
                if self.tree_batch.exists(fp):
                    self.tree_batch.set(
                        fp, "status",
                        f"OK · Core {me.fmt_brl(k['venda_core'])} | Líq {me.fmt_brl(k['liquido_core'])} ({me.fmt_pct(k['margem_real'])})"
                    )
            messagebox.showinfo("Lote concluído!", f"{len(self.batch_results)} loja(s) processada(s) com sucesso em:\n{out_dir}")
        except Exception as e:
            messagebox.showerror("Erro no lote", str(e))

    def _batch_copy_summary(self):
        if not self.batch_results:
            messagebox.showwarning("Sem resultados", "Execute o processamento em lote primeiro.")
            return
        blocks = [me.build_trello_summary(r) for r in self.batch_results]
        full_txt = ("\n" + "-" * 42 + "\n").join(blocks)
        self.clipboard_clear()
        self.clipboard_append(full_txt)
        messagebox.showinfo("Resumo Geral copiado!", f"Resumo consolidado de {len(self.batch_results)} loja(s) copiado!")

    # ------------------------------------------------------------------
    # PÁGINA 4: DESOVA & EXCEÇÕES BLINDADAS
    # ------------------------------------------------------------------
    def _build_page_desova(self):
        p = tk.Frame(self.content, bg=BG_MAIN)
        self.pages["desova"] = p

        ttk.Label(p, text="Regras de Desova & Exceções Blindadas", style="Title.TLabel").pack(anchor="w")

        # Opções globais
        opt_card = self._make_card(p, "Configuração Global & Compartilhamento em Equipe")
        self.var_only_neg = tk.BooleanVar(value=bool(self.cfg.get("excluir_somente_liquido_negativo", True)))
        tk.Checkbutton(
            opt_card,
            text="Remover das somas (Venda e Líquido) SOMENTE quando o Líquido do pedido for menor que zero (< 0)",
            variable=self.var_only_neg,
            bg=BG_CARD,
            fg=TEXT_DARK,
            activebackground=BG_CARD,
            font=("Segoe UI", 10, "bold"),
            command=self._save_desova_settings,
        ).pack(anchor="w")

        sh_row = tk.Frame(opt_card, bg=BG_CARD)
        sh_row.pack(fill="x", pady=(6, 0))
        tk.Label(sh_row, text="Config compartilhada (Rede/Drive, opcional):", bg=BG_CARD, fg=TEXT_MUTED, font=("Segoe UI", 9)).pack(side="left", padx=(0, 6))
        self.var_shared_cfg = tk.StringVar(value=self.cfg.get("caminho_config_compartilhado", ""))
        tk.Entry(sh_row, textvariable=self.var_shared_cfg, font=("Segoe UI", 9), bg="#F8FAFC", relief="solid", bd=1).pack(
            side="left", fill="x", expand=True, ipady=3, padx=(0, 6)
        )
        ttk.Button(sh_row, text="Procurar", style="Sec.TButton", command=self._pick_shared_cfg).pack(side="left", padx=(0, 4))
        ttk.Button(sh_row, text="Salvar Caminho", style="Sec.TButton", command=self._save_desova_settings).pack(side="left")

        # Divisão 2 colunas: Regras de Desova (esq) | Exceções Blindadas (dir)
        split = tk.Frame(p, bg=BG_MAIN)
        split.pack(fill="both", expand=True, pady=(4, 0))

        # Esquerda: Desova
        left = tk.Frame(split, bg=BG_CARD, highlightbackground=BORDER_COLOR, highlightthickness=1, padx=12, pady=10)
        left.pack(side="left", fill="both", expand=True, padx=(0, 8))
        tk.Label(left, text="SKUs de Desova / Liquidação (duplo clique ativa/desativa)", bg=BG_CARD, fg=TEXT_DARK, font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(0, 6))

        self.tree_desova = ttk.Treeview(left, columns=("codigo", "modo", "ativo", "desc"), show="headings", height=12)
        for cid, txt, w, anc in [("codigo", "Código / Padrão", 170, "w"), ("modo", "Modo", 68, "center"), ("ativo", "Status", 65, "center"), ("desc", "Descrição", 180, "w")]:
            self.tree_desova.heading(cid, text=txt)
            self.tree_desova.column(cid, width=w, anchor=anc)
        self.tree_desova.pack(fill="both", expand=True)
        self.tree_desova.bind("<Double-1>", lambda _e: self._toggle_desova_item())

        add_d = tk.Frame(left, bg=BG_CARD, pady=6)
        add_d.pack(fill="x")
        self.ent_new_des = tk.Entry(add_d, width=18, font=("Segoe UI", 10), relief="solid", bd=1)
        self.ent_new_des.pack(side="left", ipady=2, padx=(0, 4))
        self.cb_new_modo = ttk.Combobox(add_d, values=["contem", "exato"], state="readonly", width=8)
        self.cb_new_modo.set("contem")
        self.cb_new_modo.pack(side="left", padx=(0, 4))
        ttk.Button(add_d, text="+ Adicionar", style="Sec.TButton", command=self._add_desova_item).pack(side="left", padx=(0, 4))
        ttk.Button(add_d, text="Alternar Modo", style="Sec.TButton", command=self._toggle_desova_modo).pack(side="left", padx=(0, 4))
        ttk.Button(add_d, text="Remover", style="Sec.TButton", command=self._remove_desova_item).pack(side="left")

        # Direita: Exceções Blindadas
        right = tk.Frame(split, bg=BG_CARD, highlightbackground=BORDER_COLOR, highlightthickness=1, padx=12, pady=10)
        right.pack(side="left", fill="both", expand=True)
        tk.Label(right, text="🛡️ Exceções Blindadas (NUNCA entram na desova)", bg=BG_CARD, fg=GREEN, font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(0, 6))

        self.tree_exc = ttk.Treeview(right, columns=("sku", "ativo", "desc"), show="headings", height=12)
        for cid, txt, w, anc in [("sku", "SKU Exato Protegido", 200, "w"), ("ativo", "Status", 65, "center"), ("desc", "Motivo", 160, "w")]:
            self.tree_exc.heading(cid, text=txt)
            self.tree_exc.column(cid, width=w, anchor=anc)
        self.tree_exc.pack(fill="both", expand=True)
        self.tree_exc.bind("<Double-1>", lambda _e: self._toggle_exc_item())

        add_e = tk.Frame(right, bg=BG_CARD, pady=6)
        add_e.pack(fill="x")
        self.ent_new_exc = tk.Entry(add_e, width=22, font=("Segoe UI", 10), relief="solid", bd=1)
        self.ent_new_exc.pack(side="left", ipady=2, padx=(0, 4))
        ttk.Button(add_e, text="+ Blindar SKU", style="Sec.TButton", command=self._add_exc_item).pack(side="left", padx=(0, 4))
        ttk.Button(add_e, text="Remover", style="Sec.TButton", command=self._remove_exc_item).pack(side="left")

        self._refresh_desova_tables()

    def _refresh_desova_tables(self):
        for iid in self.tree_desova.get_children():
            self.tree_desova.delete(iid)
        for idx, r in enumerate(self.cfg.get("regras_desova", [])):
            self.tree_desova.insert(
                "", "end", iid=str(idx),
                values=(r["codigo"], r.get("modo", "contem").upper(), "ATIVO" if r.get("ativo", True) else "INATIVO", r.get("descricao", ""))
            )
        for iid in self.tree_exc.get_children():
            self.tree_exc.delete(iid)
        for idx, e in enumerate(self.cfg.get("excecoes_blindadas", [])):
            self.tree_exc.insert(
                "", "end", iid=str(idx),
                values=(e["sku"], "ATIVO" if e.get("ativo", True) else "INATIVO", e.get("descricao", ""))
            )
        self.lbl_cfg_status.configure(text=self._cfg_status_text())

    def _save_desova_settings(self):
        self.cfg["excluir_somente_liquido_negativo"] = bool(self.var_only_neg.get())
        self.cfg["caminho_config_compartilhado"] = self.var_shared_cfg.get().strip()
        me.save_config(self.cfg, CONFIG_FILE)
        self._refresh_desova_tables()

    def _pick_shared_cfg(self):
        fp = filedialog.asksaveasfilename(
            title="Escolha o config_exclusoes.json compartilhado (Rede ou Google Drive)",
            initialfile="config_exclusoes.json",
            defaultextension=".json",
            filetypes=[("JSON", "*.json")],
        )
        if fp:
            self.var_shared_cfg.set(fp)
            self._save_desova_settings()

    def _toggle_desova_item(self):
        sel = self.tree_desova.selection()
        if not sel:
            return
        idx = int(sel[0])
        self.cfg["regras_desova"][idx]["ativo"] = not self.cfg["regras_desova"][idx].get("ativo", True)
        self._save_desova_settings()

    def _toggle_desova_modo(self):
        sel = self.tree_desova.selection()
        if not sel:
            return
        idx = int(sel[0])
        cur = self.cfg["regras_desova"][idx].get("modo", "contem")
        self.cfg["regras_desova"][idx]["modo"] = "exato" if cur == "contem" else "contem"
        self._save_desova_settings()

    def _add_desova_item(self):
        cod = self.ent_new_des.get().strip().upper()
        if not cod:
            return
        self.cfg["regras_desova"].append({"codigo": cod, "modo": self.cb_new_modo.get(), "descricao": "Adicionado pelo usuário", "ativo": True})
        self.ent_new_des.delete(0, "end")
        self._save_desova_settings()

    def _remove_desova_item(self):
        sel = self.tree_desova.selection()
        if not sel:
            return
        idx = int(sel[0])
        self.cfg["regras_desova"].pop(idx)
        self._save_desova_settings()

    def _toggle_exc_item(self):
        sel = self.tree_exc.selection()
        if not sel:
            return
        idx = int(sel[0])
        self.cfg["excecoes_blindadas"][idx]["ativo"] = not self.cfg["excecoes_blindadas"][idx].get("ativo", True)
        self._save_desova_settings()

    def _add_exc_item(self):
        sku = self.ent_new_exc.get().strip().upper()
        if not sku:
            return
        self.cfg["excecoes_blindadas"].append({"sku": sku, "descricao": "Blindado pelo usuário", "ativo": True})
        self.ent_new_exc.delete(0, "end")
        self._save_desova_settings()

    def _remove_exc_item(self):
        sel = self.tree_exc.selection()
        if not sel:
            return
        idx = int(sel[0])
        self.cfg["excecoes_blindadas"].pop(idx)
        self._save_desova_settings()

    # ------------------------------------------------------------------
    # PÁGINA 5: HISTÓRICO
    # ------------------------------------------------------------------
    def _build_page_historico(self):
        p = tk.Frame(self.content, bg=BG_MAIN)
        self.pages["historico"] = p

        ttk.Label(p, text="Histórico de Fechamentos Executados", style="Title.TLabel").pack(anchor="w", pady=(0, 10))
        wrap = tk.Frame(p, bg=BG_CARD, highlightbackground=BORDER_COLOR, highlightthickness=1)
        wrap.pack(fill="both", expand=True)

        cols = ("ts", "loja", "aba", "ped", "des", "venda", "liq", "mrg", "mk")
        self.tree_hist = ttk.Treeview(wrap, columns=cols, show="headings")
        for cid, txt, w, anc in [
            ("ts", "Data/Hora", 125, "center"),
            ("loja", "Loja / Plataforma", 210, "w"),
            ("aba", "Aba", 85, "center"),
            ("ped", "Ped.", 55, "center"),
            ("des", "Desova", 60, "center"),
            ("venda", "Venda Core", 115, "e"),
            ("liq", "Líquido Core", 110, "e"),
            ("mrg", "Margem", 80, "e"),
            ("mk", "Markup", 80, "e"),
        ]:
            self.tree_hist.heading(cid, text=txt)
            self.tree_hist.column(cid, width=w, anchor=anc)
        self.tree_hist.pack(fill="both", expand=True)

    def _refresh_history_table(self):
        for iid in self.tree_hist.get_children():
            self.tree_hist.delete(iid)
        for h in self.history:
            self.tree_hist.insert(
                "", "end",
                values=(
                    h.get("timestamp", ""),
                    h.get("loja", ""),
                    h.get("aba", ""),
                    h.get("pedidos", 0),
                    h.get("desova", 0),
                    me.fmt_brl(h.get("venda_core", 0)),
                    me.fmt_brl(h.get("liquido_core", 0)),
                    me.fmt_pct(h.get("margem", 0)),
                    me.fmt_pct(h.get("markup", 0)),
                ),
            )


if __name__ == "__main__":
    import traceback
    try:
        app = LedFinanceApp()
        app.mainloop()
    except Exception:
        err = traceback.format_exc()
        log_file = os.path.join(APP_DIR, "erro_inicializacao.log")
        try:
            with open(log_file, "w", encoding="utf-8") as lf:
                lf.write(err)
        except Exception:
            pass
        print(err)
        try:
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("Erro ao abrir LED Finance", f"Ocorreu um erro ao iniciar:\n\n{err}\n\nSalvo em: {log_file}")
        except Exception:
            pass
        sys.exit(1)
