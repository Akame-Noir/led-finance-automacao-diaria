# -*- coding: utf-8 -*-
"""
LED Finance v3.0 — Motor Universal Multi-Plataforma (Shopee, Mercado Livre e TikTok).
Responsável por:
  - Leitura inteligente de CSV/XLSX exportados do sistema Base
  - Auto-detecção de Loja/Plataforma e nome da aba
  - Filtro automático de Status por plataforma (Canceladas / Não Pagas)
  - Regras de Desova v3 (Contém vs Exato + Exceções Blindadas + Líquido < 0)
  - Auditoria preventiva pré-fechamento (Custo=0, Venda=0, SKU vazio, Duplicados, Prejuízo Core)
  - Geração de planilha Excel nativa com fórmulas, formato Contábil PT-BR e Semáforo ARGB
  - Anexo seguro na planilha mensal (.bak automático) + Aba automática 'Resumo_Mes'
  - Processamento em lote (Batch) multi-loja
"""

import csv
import json
import os
import re
import shutil
import unicodedata
from collections import Counter
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from perfis_lojas import PROFILES, PROFILE_ORDER, StoreProfile, detect_profile_key, get_profile


ACCOUNTING_FMT = '_-"R$"\\ * #,##0.00_-;\\-"R$"\\ * #,##0.00_-;_-"R$"\\ * "-"??_-;_-@_-'
import sys as _sys
_BASE_DIR = os.path.dirname(_sys.executable) if getattr(_sys, "frozen", False) else os.path.dirname(os.path.abspath(__file__))
DEFAULT_CONFIG_PATH = os.path.join(_BASE_DIR, "config_exclusoes.json")


# ---------------------------------------------------------------------------
# Utilitários de texto, números e datas
# ---------------------------------------------------------------------------

def strip_accents(text: str) -> str:
    if not text:
        return ""
    return "".join(
        ch for ch in unicodedata.normalize("NFKD", str(text))
        if not unicodedata.combining(ch)
    )


def norm_key(text: str) -> str:
    return re.sub(r"\s+", " ", strip_accents(str(text or "")).strip().lower())


def fix_mojibake(text: Any) -> str:
    if text is None:
        return ""
    s = str(text).strip()
    if any(tok in s for tok in ("Ã", "Â", "â€", "Ã§", "Ã£", "Ã©", "Ã³", "Ã¡", "Ã­", "Ãº")):
        try:
            fixed = s.encode("latin1").decode("utf-8")
            if fixed:
                return fixed
        except Exception:
            pass
    return s


def parse_number(val: Any) -> float:
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    s = s.replace("R$", "").replace("%", "").replace("\xa0", "").replace(" ", "")
    if not s or s == "-":
        return 0.0
    # Se tiver ponto e vírgula, assume formato BR (1.234,56)
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def parse_int(val: Any) -> int:
    n = parse_number(val)
    return int(round(n))


def compact_row_ranges(rows: List[int], col_letter: str) -> str:
    """Agrupa linhas contíguas em intervalos Excel: [7,8,9,15] -> 'F7:F9,F15'."""
    if not rows:
        return ""
    uniq = sorted(set(rows))
    parts = []
    start = prev = uniq[0]
    for r in uniq[1:]:
        if r == prev + 1:
            prev = r
        else:
            parts.append(f"{col_letter}{start}" if start == prev else f"{col_letter}{start}:{col_letter}{prev}")
            start = prev = r
    parts.append(f"{col_letter}{start}" if start == prev else f"{col_letter}{start}:{col_letter}{prev}")
    return ",".join(parts)


def suggest_tab_name(dates: List[Tuple[int, int]], style: str = "shopee") -> str:
    """Gera o nome de aba sugerido a partir das datas únicas (dia, mês) detectadas."""
    if not dates:
        now = datetime.now()
        return now.strftime("%d-%m")
    # Ordena por (mês, dia)
    uniq = sorted(set(dates), key=lambda x: (x[1], x[0]))
    if len(uniq) == 1:
        d, m = uniq[0]
        return f"{d:02d}-{m:02d}"
    # Múltiplos dias (ex: fim de semana)
    d1, m1 = uniq[0]
    d2, m2 = uniq[-1]
    if style == "ml_compact":
        return f"{d1:02d},{d2:02d}-{m2:02d}"
    if style == "ml_space":
        return f"{d1:02d}, {d2:02d}-{m2:02d}"
    if style == "tiktok":
        return f"{d1:02d}-{m1:02d} E {d2:02d}-{m2:02d}"
    return f"{d1:02d} e {d2:02d}"


# ---------------------------------------------------------------------------
# Gestão de Configuração (Desova + Exceções Blindadas + Caminho Compartilhado)
# ---------------------------------------------------------------------------

def default_config() -> Dict[str, Any]:
    return {
        "versao": "3.0",
        "excluir_somente_liquido_negativo": True,
        "caminho_config_compartilhado": "",
        "excecoes_blindadas": [
            {"sku": "CADEIRA--PREMIUM--MESH", "descricao": "Modelo Premium Mesh", "ativo": True}
        ],
        "regras_desova": [
            {"codigo": "9070", "modo": "contem", "descricao": "Cadeira 9070", "ativo": True},
            {"codigo": "9071", "modo": "contem", "descricao": "Cadeira 9071 Diretor", "ativo": True},
            {"codigo": "CADEIRA--9052", "modo": "contem", "descricao": "Cadeira 9052", "ativo": True},
            {"codigo": "CADEIRA--EXECUTIVA--9062", "modo": "contem", "descricao": "Cadeira Executiva 9062", "ativo": True},
            {"codigo": "CADEIRA--REUNIAO", "modo": "contem", "descricao": "Cadeira Reunião", "ativo": True},
            {"codigo": "CADEIRA--STF--PRETO", "modo": "contem", "descricao": "Cadeira STF Preto", "ativo": True},
            {"codigo": "STF--PRETO", "modo": "contem", "descricao": "STF Preto", "ativo": True},
            {"codigo": "CADEIRA--ESCRITORIO", "modo": "exato", "descricao": "Cadeira Escritório genérica", "ativo": True},
            {"codigo": "MESH", "modo": "contem", "descricao": "Cadeira Mesh (desova)", "ativo": False},
            {"codigo": "NATAL", "modo": "contem", "descricao": "Itens de Natal", "ativo": True},
            {"codigo": "TETO", "modo": "contem", "descricao": "Linha TETO", "ativo": True},
            {"codigo": "TN05", "modo": "contem", "descricao": "Torneiras TN05", "ativo": True},
            {"codigo": "TORNEIRA--1008", "modo": "contem", "descricao": "Torneira 1008", "ativo": True},
            {"codigo": "FECHADUR", "modo": "contem", "descricao": "Fechaduras", "ativo": True},
            {"codigo": "CUBA--GRAFITE", "modo": "contem", "descricao": "Cuba Grafite", "ativo": True},
        ],
    }


def _normalize_config(raw: Dict[str, Any]) -> Dict[str, Any]:
    """Garante compatibilidade com config v2.0 (chave 'itens') e v3.0 ('regras_desova')."""
    cfg = default_config()
    if not isinstance(raw, dict):
        return cfg

    cfg["versao"] = str(raw.get("versao", "3.0"))
    cfg["excluir_somente_liquido_negativo"] = bool(raw.get("excluir_somente_liquido_negativo", True))
    cfg["caminho_config_compartilhado"] = str(raw.get("caminho_config_compartilhado", "") or "").strip()

    if "excecoes_blindadas" in raw and isinstance(raw["excecoes_blindadas"], list):
        cfg["excecoes_blindadas"] = [
            {
                "sku": str(e.get("sku", "")).strip().upper(),
                "descricao": str(e.get("descricao", "")).strip(),
                "ativo": bool(e.get("ativo", True)),
            }
            for e in raw["excecoes_blindadas"]
            if str(e.get("sku", "")).strip()
        ]

    regras_src = raw.get("regras_desova") or raw.get("itens")
    if isinstance(regras_src, list):
        regras = []
        for item in regras_src:
            cod = str(item.get("codigo") or item.get("padrao") or "").strip().upper()
            if not cod:
                continue
            modo = str(item.get("modo", "contem")).strip().lower()
            if modo not in ("contem", "exato"):
                modo = "contem"
            regras.append({
                "codigo": cod,
                "modo": modo,
                "descricao": str(item.get("descricao", "")).strip(),
                "ativo": bool(item.get("ativo", True)),
            })
        cfg["regras_desova"] = regras

    return cfg


def load_config(config_path: str = DEFAULT_CONFIG_PATH) -> Tuple[Dict[str, Any], str]:
    """Carrega config local; se houver caminho_config_compartilhado válido, usa o compartilhado."""
    local_cfg = default_config()
    active_path = config_path
    if os.path.isfile(config_path):
        try:
            with open(config_path, "r", encoding="utf-8") as f:
                local_cfg = _normalize_config(json.load(f))
        except Exception:
            pass

    shared = local_cfg.get("caminho_config_compartilhado", "")
    if shared and os.path.isfile(shared):
        try:
            with open(shared, "r", encoding="utf-8") as f:
                shared_cfg = _normalize_config(json.load(f))
            shared_cfg["caminho_config_compartilhado"] = shared
            return shared_cfg, shared
        except Exception:
            pass

    return local_cfg, active_path


def save_config(cfg: Dict[str, Any], config_path: str = DEFAULT_CONFIG_PATH) -> str:
    clean = _normalize_config(cfg)
    with open(config_path, "w", encoding="utf-8", newline="\n") as f:
        json.dump(clean, f, ensure_ascii=False, indent=2)
    shared = clean.get("caminho_config_compartilhado", "")
    if shared and os.path.isdir(os.path.dirname(shared)):
        try:
            with open(shared, "w", encoding="utf-8", newline="\n") as f:
                json.dump(clean, f, ensure_ascii=False, indent=2)
        except Exception:
            pass
    return config_path


def evaluate_desova(sku: str, liquido: float, cfg: Dict[str, Any]) -> Tuple[str, str]:
    """
    Avalia um SKU contra as Exceções Blindadas e Regras de Desova.
    Retorna (status_desova, motivo):
      - "BLINDADO"        : casaria em alguma regra, mas está protegido nas Exceções Blindadas
      - "DESOVA_REMOVIDA" : casou na desova e deve sair das somas F/E e J/I
      - "DESOVA_MANTIDA"  : casou na desova, mas Líquido >= 0 (mantido na soma)
      - "CORE"            : produto regular
    """
    sku_u = (sku or "").strip().upper()
    if not sku_u:
        return "CORE", ""

    # 1. Verifica regras ativas
    matched_rule = None
    for regra in cfg.get("regras_desova", []):
        if not regra.get("ativo", True):
            continue
        cod = str(regra.get("codigo", "")).strip().upper()
        if not cod:
            continue
        modo = regra.get("modo", "contem")
        if (modo == "exato" and sku_u == cod) or (modo == "contem" and cod in sku_u):
            matched_rule = cod
            break

    if not matched_rule:
        return "CORE", ""

    # 2. Verifica se está blindado
    for exc in cfg.get("excecoes_blindadas", []):
        if not exc.get("ativo", True):
            continue
        exc_sku = str(exc.get("sku", "")).strip().upper()
        if exc_sku and sku_u == exc_sku:
            return "BLINDADO", f"Protegido pela exceção '{exc_sku}' (regra '{matched_rule}')"

    # 3. Regra de Líquido < 0
    only_neg = bool(cfg.get("excluir_somente_liquido_negativo", True))
    if only_neg and liquido >= 0:
        return "DESOVA_MANTIDA", f"Desova '{matched_rule}' com Líquido >= 0 (mantido)"
    return "DESOVA_REMOVIDA", f"Desova '{matched_rule}' (Líquido < 0)" if only_neg else f"Desova '{matched_rule}'"


# ---------------------------------------------------------------------------
# Leitura de arquivos brutos (CSV / XLSX da Base + planilha auxiliar TikTok)
# ---------------------------------------------------------------------------

def _read_raw_table(filepath: str) -> Tuple[List[str], List[List[Any]]]:
    ext = os.path.splitext(filepath)[1].lower()
    if ext == ".csv":
        raw_text = None
        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin1"):
            try:
                with open(filepath, "r", encoding=enc, newline="") as f:
                    raw_text = f.read()
                break
            except Exception:
                continue
        if raw_text is None:
            raise ValueError(f"Não foi possível decodificar o CSV: {filepath}")
        first_line = raw_text.splitlines()[0] if raw_text.splitlines() else ""
        delim = ";" if first_line.count(";") >= first_line.count(",") else ","
        reader = csv.reader(raw_text.splitlines(), delimiter=delim)
        all_rows = list(reader)
        if not all_rows:
            raise ValueError("Arquivo CSV está vazio.")
        headers = [fix_mojibake(h) for h in all_rows[0]]
        data = all_rows[1:]
        return headers, data

    if ext in (".xlsx", ".xlsm"):
        wb = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
        ws = wb.active
        all_rows = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
        # Ignora linhas iniciais totalmente vazias
        while all_rows and all(v is None or str(v).strip() == "" for v in all_rows[0]):
            all_rows.pop(0)
        if not all_rows:
            raise ValueError("Planilha Excel está vazia.")
        headers = [fix_mojibake(h) for h in all_rows[0]]
        data = all_rows[1:]
        return headers, data

    raise ValueError(f"Formato de arquivo não suportado: {ext} (use .csv ou .xlsx)")


def _map_base_columns(headers: List[str]) -> Dict[str, Optional[int]]:
    """Localiza índices das colunas oficiais da Base pelo nome normalizado."""
    norm_hdrs = [norm_key(h) for h in headers]

    def find_col(candidates: List[str], fallback_idx: Optional[int] = None) -> Optional[int]:
        for cand in candidates:
            cn = norm_key(cand)
            for idx, h in enumerate(norm_hdrs):
                if h == cn:
                    return idx
        for cand in candidates:
            cn = norm_key(cand)
            for idx, h in enumerate(norm_hdrs):
                if cn in h:
                    return idx
        if fallback_idx is not None and fallback_idx < len(headers):
            return fallback_idx
        return None

    is_full_base = len(headers) >= 19
    return {
        "data_criacao": find_col(["Data de criação", "Data de criacao"], 0 if is_full_base else None),
        "pedido_id": find_col(["Número Pedido MKTP", "Numero Pedido MKTP", "ID do pedido"], 2 if is_full_base else 0),
        "origem": find_col(["Origem do pedido"], 3 if is_full_base else None),
        "status": find_col(["Status"], 4 if is_full_base else 1),
        "anuncio_id": find_col(["ID do anúncio", "ID do anuncio", "Anuncio"], 5 if is_full_base else 2),
        "sku": find_col(["SKU", "Número de referência SKU", "Numero de referencia SKU"], 6 if is_full_base else 3),
        "quantidade": find_col(["Quantidade", "QTD"], 8 if is_full_base else 4),
        "venda_total": find_col(["Preço de venda total", "Preco de venda total", "Repasse", "PÇ PAGO"], 10 if is_full_base else 5),
        "custo_total": find_col(["Preço de custo total", "Preco de custo total", "Custo", "PÇ CUSTO"], 12 if is_full_base else 6),
        "frete_seller": find_col(["Rateio Custo de Envio Seller", "FRETE"], 17 if is_full_base else None),
        "taxas_mkt": find_col(["Taxas do marketplace", "Taxas", "TX ML"], 18 if is_full_base else 7),
        "conta": find_col(["Conta"], 22 if len(headers) >= 23 else None),
        "nome_cliente": find_col(["Nome"], 23 if len(headers) >= 24 else None),
        "codigo_rastreio": find_col(["Código de rastreio", "Codigo de rastreio", "CÓDIGO"], 31 if len(headers) >= 32 else None),
    }


def inspect_base_file(filepath: str) -> Dict[str, Any]:
    """Faz leitura rápida de metadados do arquivo da Base (conta, origem, perfil, datas, total linhas)."""
    headers, rows = _read_raw_table(filepath)
    cmap = _map_base_columns(headers)

    contas = Counter()
    origens = Counter()
    dates = Counter()
    valid_rows = 0

    for row in rows:
        if not row or all(v is None or str(v).strip() == "" for v in row):
            continue
        valid_rows += 1
        if cmap["conta"] is not None and cmap["conta"] < len(row):
            c = fix_mojibake(row[cmap["conta"]])
            if c:
                contas[c] += 1
        if cmap["origem"] is not None and cmap["origem"] < len(row):
            o = fix_mojibake(row[cmap["origem"]])
            if o:
                origens[o] += 1
        if cmap["data_criacao"] is not None and cmap["data_criacao"] < len(row):
            dt_str = str(row[cmap["data_criacao"]] or "").strip()
            m = re.search(r"(\d{2})[/-](\d{2})[/-](\d{4})", dt_str)
            if m:
                dates[(int(m.group(1)), int(m.group(2)))] += 1
            else:
                m2 = re.search(r"(\d{4})[/-](\d{2})[/-](\d{2})", dt_str)
                if m2:
                    dates[(int(m2.group(3)), int(m2.group(2)))] += 1

    top_conta = contas.most_common(1)[0][0] if contas else ""
    top_origem = origens.most_common(1)[0][0] if origens else ""
    profile_key = detect_profile_key(top_conta, top_origem, os.path.basename(filepath)) or "SHOPEE_LEDTOOLS"
    profile = PROFILES[profile_key]

    # Filtra datas majoritárias (ignora eventual 1 pedido perdido de outro dia se houver > 95% num dia só)
    date_list = list(dates.keys())
    if len(dates) > 1 and valid_rows > 0:
        major_dates = [d for d, cnt in dates.items() if cnt / valid_rows >= 0.05]
        if major_dates:
            date_list = major_dates

    aba_sugerida = suggest_tab_name(date_list, profile.weekend_tab_style)

    return {
        "filepath": filepath,
        "filename": os.path.basename(filepath),
        "total_linhas": valid_rows,
        "num_colunas": len(headers),
        "conta": top_conta,
        "origem": top_origem,
        "profile_key": profile_key,
        "profile_name": profile.display_name,
        "platform": profile.platform,
        "aba_sugerida": aba_sugerida,
        "datas_encontradas": sorted(date_list, key=lambda x: (x[1], x[0])),
    }


def load_tiktok_fees_map(filepath: str) -> Dict[str, Tuple[float, float, float]]:
    """
    Lê planilha auxiliar opcional de taxas do TikTok (por Numero Pedido MKTP)
    retornando {pedido_id: (taxa_servico_L, taxa_sfp_M, comissao_afiliado_N)}.
    """
    if not filepath or not os.path.isfile(filepath):
        return {}
    headers, rows = _read_raw_table(filepath)
    norm_hdrs = [norm_key(h) for h in headers]

    def find_any(cands: List[str]) -> Optional[int]:
        for c in cands:
            cn = norm_key(c)
            for i, h in enumerate(norm_hdrs):
                if cn == h or cn in h:
                    return i
        return None

    i_id = find_any(["numero pedido mktp", "order id", "id do pedido", "pedido"])
    i_l = find_any(["taxas de servico", "taxa de servico", "service fee", "transaction fee"])
    i_m = find_any(["sfp", "taxa de servico do sfp", "taxa de servico so sfp"])
    i_n = find_any(["comissoes de afiliados", "comissao de afiliado", "taxas afiliados", "affiliate"])

    if i_id is None:
        return {}

    fees_map: Dict[str, Tuple[float, float, float]] = {}
    for r in rows:
        if not r or i_id >= len(r) or r[i_id] is None:
            continue
        pid = str(r[i_id]).strip()
        if not pid:
            continue
        vl = parse_number(r[i_l]) if (i_l is not None and i_l < len(r)) else 0.0
        vm = parse_number(r[i_m]) if (i_m is not None and i_m < len(r)) else 0.0
        vn = parse_number(r[i_n]) if (i_n is not None and i_n < len(r)) else 0.0
        fees_map[pid] = (vl, vm, vn)
    return fees_map


# ---------------------------------------------------------------------------
# Processamento Principal (Base → Pedidos Limpos + Auditoria + KPIs)
# ---------------------------------------------------------------------------

def process_base_file(
    filepath: str,
    profile_key: Optional[str] = None,
    aba_nome: Optional[str] = None,
    config_path: str = DEFAULT_CONFIG_PATH,
    tiktok_fees_file: Optional[str] = None,
    apply_status_filter: bool = True,
) -> Dict[str, Any]:
    """
    Lê e processa um relatório da Base aplicando todas as regras da loja selecionada.
    Retorna dicionário completo com pedidos ordenados, KPIs, alertas de auditoria e metadados.
    """
    meta = inspect_base_file(filepath)
    prof = get_profile(profile_key or meta["profile_key"])
    aba = (aba_nome or "").strip() or suggest_tab_name(meta["datas_encontradas"], prof.weekend_tab_style)
    cfg, cfg_used_path = load_config(config_path)

    headers, raw_rows = _read_raw_table(filepath)
    cmap = _map_base_columns(headers)
    tiktok_fees_map = load_tiktok_fees_map(tiktok_fees_file) if (prof.platform == "TIKTOK" and tiktok_fees_file) else {}

    def get_val(row: List[Any], field_name: str) -> Any:
        idx = cmap.get(field_name)
        if idx is None or idx >= len(row):
            return ""
        return row[idx]

    orders: List[Dict[str, Any]] = []
    filtered_by_status = Counter()
    tiktok_matched_fees = 0

    for row in raw_rows:
        if not row or all(v is None or str(v).strip() == "" for v in row):
            continue

        status_raw = fix_mojibake(get_val(row, "status"))
        status_norm = norm_key(status_raw)

        # Filtro automático de status por plataforma
        if apply_status_filter and prof.blocked_status_tokens:
            if any(norm_key(tok) in status_norm for tok in prof.blocked_status_tokens):
                filtered_by_status[status_raw or "(vazio)"] += 1
                continue

        pedido_id = str(get_val(row, "pedido_id") or "").strip()
        anuncio_id = str(get_val(row, "anuncio_id") or "").strip()
        sku = fix_mojibake(get_val(row, "sku")).strip()
        qtd = parse_int(get_val(row, "quantidade"))
        if qtd <= 0:
            qtd = 1
        venda = round(parse_number(get_val(row, "venda_total")), 2)
        custo = round(parse_number(get_val(row, "custo_total")), 2)
        frete = round(parse_number(get_val(row, "frete_seller")), 2)
        taxas = round(parse_number(get_val(row, "taxas_mkt")), 2)
        nome_cliente = fix_mojibake(get_val(row, "nome_cliente"))
        codigo_rastreio = str(get_val(row, "codigo_rastreio") or "").strip()

        # Cálculo específico por plataforma
        rebate = 0.0
        tt_l = tt_m = tt_n = 0.0
        if prof.platform == "SHOPEE":
            liquido = round(venda - custo - taxas, 2)
        elif prof.platform == "MERCADO_LIVRE":
            liquido = round(venda - custo - frete - taxas, 2)
        elif prof.platform == "TIKTOK":
            if pedido_id in tiktok_fees_map:
                tt_l, tt_m, tt_n = tiktok_fees_map[pedido_id]
                tiktok_matched_fees += 1
            else:
                unit_price = venda / qtd if qtd > 0 else venda
                fixed_unit = prof.tiktok_fixed_fee_high if unit_price >= prof.tiktok_fixed_fee_threshold else prof.tiktok_fixed_fee_low
                tt_m = round(venda * prof.tiktok_default_sfp_pct, 2)
                tt_l = round(venda * prof.tiktok_default_srv_pct + fixed_unit * qtd, 2)
                tt_n = 0.0
            taxas = round(tt_l + tt_m, 2)
            liquido = round(venda - custo - taxas - tt_n, 2)
        else:
            liquido = round(venda - custo - taxas, 2)

        margem = (liquido / venda) if venda != 0 else 0.0
        markup = (liquido / custo) if custo != 0 else 0.0

        desova_status, desova_motivo = evaluate_desova(sku, liquido, cfg)

        orders.append({
            "pedido_id": pedido_id,
            "status": status_raw,
            "anuncio_id": anuncio_id,
            "sku": sku,
            "qtd": qtd,
            "venda": venda,
            "custo": custo,
            "frete": frete,
            "taxas": taxas,
            "rebate": rebate,
            "tt_l": tt_l,
            "tt_m": tt_m,
            "tt_n": tt_n,
            "liquido": liquido,
            "margem": margem,
            "markup": markup,
            "nome_cliente": nome_cliente,
            "codigo_rastreio": codigo_rastreio,
            "desova_status": desova_status,
            "desova_motivo": desova_motivo,
            "alertas": [],
        })

    # Ordena por SKU (A → Z), preservando estabilidade por pedido_id
    orders.sort(key=lambda o: (o["sku"].upper(), o["pedido_id"]))

    # Auditoria preventiva pré-fechamento
    alerts: List[Dict[str, Any]] = []
    pair_counter = Counter((o["pedido_id"], o["sku"]) for o in orders if o["pedido_id"])

    custo_zero_rows = []
    venda_zero_rows = []
    sku_vazio_rows = []
    dup_rows = []
    prejuizo_core_rows = []
    desova_removida_rows = []
    desova_mantida_rows = []
    blindado_rows = []

    for idx, o in enumerate(orders, start=2):  # Linha Excel (começa em 2)
        o["excel_row"] = idx
        if o["custo"] <= 0:
            o["alertas"].append("CUSTO_ZERO")
            custo_zero_rows.append((idx, o["sku"], o["pedido_id"], o["venda"]))
        if o["venda"] <= 0:
            o["alertas"].append("VENDA_ZERO")
            venda_zero_rows.append((idx, o["sku"], o["pedido_id"]))
        if not o["sku"]:
            o["alertas"].append("SKU_VAZIO")
            sku_vazio_rows.append((idx, o["pedido_id"]))
        if o["pedido_id"] and pair_counter[(o["pedido_id"], o["sku"])] > 1:
            o["alertas"].append("DUPLICADO")
            dup_rows.append((idx, o["sku"], o["pedido_id"]))

        if o["desova_status"] == "DESOVA_REMOVIDA":
            desova_removida_rows.append(idx)
        elif o["desova_status"] == "DESOVA_MANTIDA":
            desova_mantida_rows.append(idx)
        elif o["desova_status"] == "BLINDADO":
            blindado_rows.append(idx)
            if o["liquido"] < 0:
                o["alertas"].append("PREJUIZO_CORE")
                prejuizo_core_rows.append((idx, o["sku"], o["liquido"]))
        else:
            if o["liquido"] < 0:
                o["alertas"].append("PREJUIZO_CORE")
                prejuizo_core_rows.append((idx, o["sku"], o["liquido"]))

    if custo_zero_rows:
        skus_cz = Counter(x[1] for x in custo_zero_rows)
        alerts.append({
            "nivel": "CRITICO",
            "tipo": "CUSTO_ZERO",
            "qtd": len(custo_zero_rows),
            "mensagem": f"{len(custo_zero_rows)} pedido(s) com Custo = R$ 0,00 (distorce Margem/Markup): "
                        + ", ".join(f"{k} ({v}x)" for k, v in skus_cz.most_common(5)),
        })
    if venda_zero_rows:
        alerts.append({
            "nivel": "CRITICO",
            "tipo": "VENDA_ZERO",
            "qtd": len(venda_zero_rows),
            "mensagem": f"{len(venda_zero_rows)} pedido(s) com Valor de Venda/Repasse = R$ 0,00.",
        })
    if sku_vazio_rows:
        alerts.append({
            "nivel": "AVISO",
            "tipo": "SKU_VAZIO",
            "qtd": len(sku_vazio_rows),
            "mensagem": f"{len(sku_vazio_rows)} pedido(s) sem SKU preenchido na Base.",
        })
    if dup_rows:
        unique_dups = len(set((x[2], x[1]) for x in dup_rows))
        alerts.append({
            "nivel": "INFO",
            "tipo": "DUPLICADO",
            "qtd": len(dup_rows),
            "mensagem": f"{unique_dups} par(es) Pedido+SKU repetido(s) ({len(dup_rows)} linhas — confira se são itens separados ou duplicidade).",
        })
    if prejuizo_core_rows:
        skus_pc = Counter(x[1] for x in prejuizo_core_rows)
        alerts.append({
            "nivel": "AVISO",
            "tipo": "PREJUIZO_CORE",
            "qtd": len(prejuizo_core_rows),
            "mensagem": f"{len(prejuizo_core_rows)} pedido(s) CORE (fora da desova) com Líquido < 0: "
                        + ", ".join(f"{k} ({v}x)" for k, v in skus_pc.most_common(5)),
        })
    if filtered_by_status:
        tot_f = sum(filtered_by_status.values())
        alerts.append({
            "nivel": "INFO",
            "tipo": "STATUS_FILTRADO",
            "qtd": tot_f,
            "mensagem": f"{tot_f} linha(s) descartada(s) automaticamente pelo filtro de status ({prof.platform}): "
                        + ", ".join(f"{k}: {v}" for k, v in filtered_by_status.items()),
        })
    if prof.platform == "TIKTOK" and not tiktok_fees_file:
        alerts.append({
            "nivel": "INFO",
            "tipo": "TIKTOK_ESTIMATIVA",
            "qtd": len(orders),
            "mensagem": "TikTok: Colunas L (6% + R$6/R$4) e M (6% SFP) estimadas automaticamente e N (Afiliados) = 0. "
                        "Anexe o relatório de taxas TikTok para valores exatos ou cole diretamente nas colunas L/M/N do Excel.",
        })

    # Cálculo dos KPIs consolidados
    venda_bruta = round(sum(o["venda"] for o in orders), 2)
    custo_total = round(sum(o["custo"] for o in orders), 2)
    frete_total = round(sum(o["frete"] for o in orders), 2)
    taxas_total = round(sum(o["taxas"] for o in orders), 2)
    afiliados_total = round(sum(o["tt_n"] for o in orders), 2)
    liquido_bruto = round(sum(o["liquido"] for o in orders), 2)

    venda_desova = round(sum(o["venda"] for o in orders if o["desova_status"] == "DESOVA_REMOVIDA"), 2)
    liquido_desova = round(sum(o["liquido"] for o in orders if o["desova_status"] == "DESOVA_REMOVIDA"), 2)

    venda_core = round(venda_bruta - (venda_desova if prof.exclude_desova_in_venda else 0.0), 2)
    liquido_core = round(liquido_bruto - (liquido_desova if prof.exclude_desova_in_liquido else 0.0), 2)
    margem_real = (liquido_core / venda_core) if venda_core != 0 else 0.0
    markup_real = (liquido_core / custo_total) if custo_total != 0 else 0.0

    skus_removidos = Counter(o["sku"] for o in orders if o["desova_status"] == "DESOVA_REMOVIDA")

    return {
        "profile": prof,
        "profile_key": prof.key,
        "profile_name": prof.display_name,
        "platform": prof.platform,
        "aba_nome": aba,
        "source_file": filepath,
        "config_path": cfg_used_path,
        "conta_detectada": meta["conta"],
        "orders": orders,
        "total_pedidos": len(orders),
        "filtered_status_count": sum(filtered_by_status.values()),
        "filtered_status_detail": dict(filtered_by_status),
        "desova_removida_rows": desova_removida_rows,
        "desova_mantida_rows": desova_mantida_rows,
        "blindado_rows": blindado_rows,
        "skus_removidos": dict(skus_removidos),
        "tiktok_matched_fees": tiktok_matched_fees,
        "alerts": alerts,
        "kpis": {
            "venda_bruta": venda_bruta,
            "venda_core": venda_core,
            "custo_total": custo_total,
            "frete_total": frete_total,
            "taxas_total": taxas_total,
            "afiliados_total": afiliados_total,
            "liquido_bruto": liquido_bruto,
            "liquido_core": liquido_core,
            "venda_desova": venda_desova,
            "liquido_desova": liquido_desova,
            "margem_real": margem_real,
            "markup_real": markup_real,
        },
    }


# ---------------------------------------------------------------------------
# Geração do Excel Nativo (.xlsx) + Append Mensal + Aba Resumo_Mes
# ---------------------------------------------------------------------------

def _apply_conditional_formatting(ws, prof: StoreProfile, last_row: int, tot_row: int):
    green_fill = PatternFill(start_color="FF00B050", end_color="FF00B050", fill_type="solid")
    red_fill = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")
    yellow_fill = PatternFill(
        start_color=prof.margem_yellow_color,
        end_color=prof.margem_yellow_color,
        fill_type="solid",
    )

    # 1. Líquido (> 0 Verde | < 0 Vermelho)
    rng_liq = f"{prof.col_liquido}2:{prof.col_liquido}{tot_row}"
    ws.conditional_formatting.add(rng_liq, CellIsRule(operator="greaterThan", formula=["0"], fill=green_fill))
    ws.conditional_formatting.add(rng_liq, CellIsRule(operator="lessThan", formula=["0"], fill=red_fill))

    # 2. Margem %
    rng_mrg = f"{prof.col_margem}2:{prof.col_margem}{tot_row}"
    if prof.use_margem_yellow:
        ws.conditional_formatting.add(rng_mrg, CellIsRule(operator="greaterThan", formula=["0.15"], fill=green_fill))
        ws.conditional_formatting.add(
            rng_mrg,
            CellIsRule(operator="between", formula=["0.1", str(prof.margem_yellow_upper)], fill=yellow_fill),
        )
        ws.conditional_formatting.add(rng_mrg, CellIsRule(operator="lessThan", formula=["0.1"], fill=red_fill))
    else:
        # TikTok: >= 10% Verde, < 10% Vermelho
        ws.conditional_formatting.add(rng_mrg, CellIsRule(operator="greaterThanOrEqual", formula=["0.1"], fill=green_fill))
        ws.conditional_formatting.add(rng_mrg, CellIsRule(operator="lessThan", formula=["0.1"], fill=red_fill))

    # 3. Markup % (> 20% Verde | < 20% Vermelho)
    rng_mk = f"{prof.col_markup}2:{prof.col_markup}{tot_row}"
    ws.conditional_formatting.add(rng_mk, CellIsRule(operator="greaterThan", formula=["0.2"], fill=green_fill))
    ws.conditional_formatting.add(rng_mk, CellIsRule(operator="lessThan", formula=["0.2"], fill=red_fill))


def _write_profile_sheet(ws, result: Dict[str, Any]):
    prof: StoreProfile = result["profile"]
    orders: List[Dict[str, Any]] = result["orders"]
    excl_rows: List[int] = result["desova_removida_rows"]

    font_hdr = Font(name="Calibri", size=11, bold=True)
    font_data = Font(name="Calibri", size=11, bold=False)
    font_tot = Font(name="Calibri", size=11, bold=True)

    # Cabeçalho (Linha 1)
    for col_idx, title in enumerate(prof.headers, start=1):
        cell = ws.cell(1, col_idx, title)
        cell.font = font_hdr
    ws.freeze_panes = "A2"

    # Linhas de pedidos (2 .. last_row)
    for r_idx, o in enumerate(orders, start=2):
        if prof.platform == "SHOPEE":
            ws.cell(r_idx, 1, o["pedido_id"])
            ws.cell(r_idx, 2, o["status"])
            ws.cell(r_idx, 3, o["anuncio_id"])
            ws.cell(r_idx, 4, o["sku"])
            ws.cell(r_idx, 5, o["qtd"])
            ws.cell(r_idx, 6, o["venda"])
            ws.cell(r_idx, 7, o["custo"])
            ws.cell(r_idx, 8, o["taxas"])
            ws.cell(r_idx, 9, 0.0)
            ws.cell(r_idx, 10, f"=F{r_idx}-G{r_idx}-H{r_idx}")
            ws.cell(r_idx, 11, f"=IFERROR(J{r_idx}/F{r_idx},0)")
            ws.cell(r_idx, 12, None)
            ws.cell(r_idx, 13, f"=IFERROR(J{r_idx}/G{r_idx},0)")

            for c in range(1, 14):
                ws.cell(r_idx, c).font = font_data
            for c in (6, 7, 8, 9, 10):
                ws.cell(r_idx, c).number_format = ACCOUNTING_FMT
            ws.cell(r_idx, 11).number_format = prof.pct_format
            ws.cell(r_idx, 13).number_format = prof.pct_format

        elif prof.platform == "MERCADO_LIVRE":
            ws.cell(r_idx, 1, o["status"])
            ws.cell(r_idx, 2, o["anuncio_id"])
            ws.cell(r_idx, 3, o["sku"])
            ws.cell(r_idx, 4, o["qtd"])
            ws.cell(r_idx, 5, o["venda"])
            ws.cell(r_idx, 6, o["custo"])
            ws.cell(r_idx, 7, o["frete"])
            ws.cell(r_idx, 8, o["taxas"])
            ws.cell(r_idx, 9, f"=E{r_idx}-F{r_idx}-G{r_idx}-H{r_idx}")
            ws.cell(r_idx, 10, f"=IFERROR(I{r_idx}/E{r_idx},0)")
            ws.cell(r_idx, 11, o["nome_cliente"])
            cod_val = int(o["codigo_rastreio"]) if o["codigo_rastreio"].isdigit() else (o["codigo_rastreio"] or None)
            if prof.ml_codigo_before_markup:
                # ML LED HOME: L=CÓDIGO, M=MARKUP, N=FLEX
                ws.cell(r_idx, 12, cod_val)
                ws.cell(r_idx, 13, f"=IFERROR(I{r_idx}/F{r_idx},0)")
                ws.cell(r_idx, 14, None)
                mk_col_idx = 13
            else:
                # ML LED TOOLS: L=MARKUP, M=CÓDIGO, N=FLEX
                ws.cell(r_idx, 12, f"=IFERROR(I{r_idx}/F{r_idx},0)")
                ws.cell(r_idx, 13, cod_val)
                ws.cell(r_idx, 14, None)
                mk_col_idx = 12

            for c in range(1, 15):
                ws.cell(r_idx, c).font = font_data
            for c in (5, 6, 7, 8, 9):
                ws.cell(r_idx, c).number_format = ACCOUNTING_FMT
            ws.cell(r_idx, 10).number_format = prof.pct_format
            ws.cell(r_idx, mk_col_idx).number_format = prof.pct_format

        elif prof.platform == "TIKTOK":
            ws.cell(r_idx, 1, o["pedido_id"])
            ws.cell(r_idx, 2, o["status"])
            ws.cell(r_idx, 3, o["sku"])
            ws.cell(r_idx, 4, o["qtd"])
            ws.cell(r_idx, 5, o["venda"])
            ws.cell(r_idx, 6, o["custo"])
            ws.cell(r_idx, 7, f"=L{r_idx}+M{r_idx}")
            ws.cell(r_idx, 8, f"=N{r_idx}")
            ws.cell(r_idx, 9, f"=E{r_idx}-F{r_idx}-G{r_idx}-H{r_idx}")
            ws.cell(r_idx, 10, f"=IFERROR(I{r_idx}/E{r_idx},0)")
            ws.cell(r_idx, 11, f"=IFERROR(I{r_idx}/F{r_idx},0)")
            ws.cell(r_idx, 12, o["tt_l"])
            ws.cell(r_idx, 13, o["tt_m"])
            ws.cell(r_idx, 14, o["tt_n"])

            for c in range(1, 15):
                ws.cell(r_idx, c).font = font_data
            for c in (5, 6, 7, 8, 9, 12, 13, 14):
                ws.cell(r_idx, c).number_format = ACCOUNTING_FMT
            ws.cell(r_idx, 10).number_format = prof.pct_format
            ws.cell(r_idx, 11).number_format = prof.pct_format

    # Linha de Totais (Rodapé)
    last_row = len(orders) + 1
    tot_row = last_row + 1
    col_v = prof.col_venda
    col_c = prof.col_custo
    col_l = prof.col_liquido
    col_m = prof.col_margem
    col_k = prof.col_markup

    if orders:
        sub_v = compact_row_ranges(excl_rows, col_v) if prof.exclude_desova_in_venda else ""
        sub_l = compact_row_ranges(excl_rows, col_l) if prof.exclude_desova_in_liquido else ""

        f_venda = f"=SUM({col_v}2:{col_v}{last_row})-SUM({sub_v})" if sub_v else f"=SUM({col_v}2:{col_v}{last_row})"
        f_custo = f"=SUM({col_c}2:{col_c}{last_row})"
        f_liq = f"=SUM({col_l}2:{col_l}{last_row})-SUM({sub_l})" if sub_l else f"=SUM({col_l}2:{col_l}{last_row})"
        f_margem = f"=IFERROR({col_l}{tot_row}/{col_v}{tot_row},0)"
        f_markup = f"=IFERROR({col_l}{tot_row}/{col_c}{tot_row},0)"
    else:
        f_venda = f_custo = f_liq = f_margem = f_markup = 0

    ws[f"{col_v}{tot_row}"] = f_venda
    ws[f"{col_c}{tot_row}"] = f_custo
    ws[f"{col_l}{tot_row}"] = f_liq
    ws[f"{col_m}{tot_row}"] = f_margem
    ws[f"{col_k}{tot_row}"] = f_markup

    for col_let in (col_v, col_c, col_l):
        ws[f"{col_let}{tot_row}"].font = font_tot
        ws[f"{col_let}{tot_row}"].number_format = ACCOUNTING_FMT

    for col_let in (col_m, col_k):
        ws[f"{col_let}{tot_row}"].font = font_tot
        ws[f"{col_let}{tot_row}"].number_format = prof.pct_format

    if prof.col_rebate and prof.sum_rebate_footer and orders:
        ws[f"{prof.col_rebate}{tot_row}"] = f"=SUM({prof.col_rebate}2:{prof.col_rebate}{last_row})"
        ws[f"{prof.col_rebate}{tot_row}"].font = font_tot
        ws[f"{prof.col_rebate}{tot_row}"].number_format = ACCOUNTING_FMT

    # Semáforo condicional + larguras
    if orders:
        _apply_conditional_formatting(ws, prof, last_row, tot_row)

    for col_let, width in prof.col_widths.items():
        ws.column_dimensions[col_let].width = width


def build_monthly_summary_sheet(wb: openpyxl.Workbook, prof: StoreProfile):
    """
    Cria ou recria a aba 'Resumo_Mes' na planilha mensal consolidando todas as abas diárias
    com fórmulas nativas referenciando o rodapé de cada dia!
    """
    summary_name = "Resumo_Mes"
    if summary_name in wb.sheetnames:
        del wb[summary_name]

    daily_entries = []
    for sname in wb.sheetnames:
        ws = wb[sname]
        # Localiza linha de total pela fórmula SUM na coluna de venda ou líquido
        tot_r = None
        col_v_idx = openpyxl.utils.column_index_from_string(prof.col_venda)
        col_c_idx = openpyxl.utils.column_index_from_string(prof.col_custo)
        col_l_idx = openpyxl.utils.column_index_from_string(prof.col_liquido)
        for r in range(ws.max_row, 1, -1):
            v1 = str(ws.cell(r, col_v_idx).value or "").upper()
            v2 = str(ws.cell(r, col_l_idx).value or "").upper()
            if "SUM(" in v1 or "SUM(" in v2:
                tot_r = r
                break
        if tot_r and tot_r >= 2:
            # Conta linhas com SKU ou ID
            pedidos_cnt = max(0, tot_r - 2)
            daily_entries.append((sname, tot_r, pedidos_cnt))

    ws_sum = wb.create_sheet(title=summary_name, index=0)
    ws_sum.freeze_panes = "A4"

    title_fill = PatternFill(start_color="FF1E293B", end_color="FF1E293B", fill_type="solid")
    hdr_fill = PatternFill(start_color="FFE2E8F0", end_color="FFE2E8F0", fill_type="solid")
    tot_fill = PatternFill(start_color="FFF1F5F9", end_color="FFF1F5F9", fill_type="solid")
    thin_border = Border(
        bottom=Side(style="thin", color="FFCBD5E1"),
        top=Side(style="thin", color="FFCBD5E1"),
    )

    ws_sum.merge_cells("A1:G1")
    ws_sum["A1"] = f"RESUMO MENSAL — {prof.display_name.upper()}"
    ws_sum["A1"].font = Font(name="Calibri", size=13, bold=True, color="FFFFFFFF")
    ws_sum["A1"].fill = title_fill
    ws_sum["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[1].height = 28

    ws_sum.merge_cells("A2:G2")
    ws_sum["A2"] = f"Atualizado automaticamente pelo LED Finance v3.0 em {datetime.now().strftime('%d/%m/%Y %H:%M')}"
    ws_sum["A2"].font = Font(name="Calibri", size=9.5, italic=True, color="FF475569")

    cols = ["Aba / Dia", "Pedidos", "Venda / Repasse Core", "Custo Total", "Líquido Core", "Margem Real %", "Markup Real %"]
    for idx, h in enumerate(cols, start=1):
        c = ws_sum.cell(3, idx, h)
        c.font = Font(name="Calibri", size=11, bold=True, color="FF0F172A")
        c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center" if idx > 1 else "left", vertical="center")
    ws_sum.row_dimensions[3].height = 22

    row_cursor = 4
    for sname, tot_r, pedidos_cnt in daily_entries:
        q_name = sname.replace("'", "''")
        ws_sum.cell(row_cursor, 1, sname)
        ws_sum.cell(row_cursor, 2, pedidos_cnt)
        ws_sum.cell(row_cursor, 3, f"='{q_name}'!{prof.col_venda}{tot_r}")
        ws_sum.cell(row_cursor, 4, f"='{q_name}'!{prof.col_custo}{tot_r}")
        ws_sum.cell(row_cursor, 5, f"='{q_name}'!{prof.col_liquido}{tot_r}")
        ws_sum.cell(row_cursor, 6, f"=IFERROR(E{row_cursor}/C{row_cursor},0)")
        ws_sum.cell(row_cursor, 7, f"=IFERROR(E{row_cursor}/D{row_cursor},0)")

        for col_i in range(1, 8):
            cell = ws_sum.cell(row_cursor, col_i)
            cell.font = Font(name="Calibri", size=11)
            cell.border = thin_border
        ws_sum.cell(row_cursor, 2).number_format = "#,##0"
        for col_i in (3, 4, 5):
            ws_sum.cell(row_cursor, col_i).number_format = ACCOUNTING_FMT
        ws_sum.cell(row_cursor, 6).number_format = "0.00%"
        ws_sum.cell(row_cursor, 7).number_format = "0.00%"
        row_cursor += 1

    # Linha Total Acumulado do Mês
    if daily_entries:
        last_d = row_cursor - 1
        ws_sum.cell(row_cursor, 1, "TOTAL ACUMULADO DO MÊS")
        ws_sum.cell(row_cursor, 2, f"=SUM(B4:B{last_d})")
        ws_sum.cell(row_cursor, 3, f"=SUM(C4:C{last_d})")
        ws_sum.cell(row_cursor, 4, f"=SUM(D4:D{last_d})")
        ws_sum.cell(row_cursor, 5, f"=SUM(E4:E{last_d})")
        ws_sum.cell(row_cursor, 6, f"=IFERROR(E{row_cursor}/C{row_cursor},0)")
        ws_sum.cell(row_cursor, 7, f"=IFERROR(E{row_cursor}/D{row_cursor},0)")
        for col_i in range(1, 8):
            c = ws_sum.cell(row_cursor, col_i)
            c.font = Font(name="Calibri", size=11, bold=True)
            c.fill = tot_fill
        ws_sum.cell(row_cursor, 2).number_format = "#,##0"
        for col_i in (3, 4, 5):
            ws_sum.cell(row_cursor, col_i).number_format = ACCOUNTING_FMT
        ws_sum.cell(row_cursor, 6).number_format = "0.00%"
        ws_sum.cell(row_cursor, 7).number_format = "0.00%"

        # Semáforo no Resumo Mensal
        green_fill = PatternFill(start_color="FF00B050", end_color="FF00B050", fill_type="solid")
        yellow_fill = PatternFill(start_color="FFFFC000", end_color="FFFFC000", fill_type="solid")
        red_fill = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")
        ws_sum.conditional_formatting.add(f"E4:E{row_cursor}", CellIsRule(operator="greaterThan", formula=["0"], fill=green_fill))
        ws_sum.conditional_formatting.add(f"E4:E{row_cursor}", CellIsRule(operator="lessThan", formula=["0"], fill=red_fill))
        ws_sum.conditional_formatting.add(f"F4:F{row_cursor}", CellIsRule(operator="greaterThan", formula=["0.15"], fill=green_fill))
        ws_sum.conditional_formatting.add(f"F4:F{row_cursor}", CellIsRule(operator="between", formula=["0.1", "0.15"], fill=yellow_fill))
        ws_sum.conditional_formatting.add(f"F4:F{row_cursor}", CellIsRule(operator="lessThan", formula=["0.1"], fill=red_fill))
        ws_sum.conditional_formatting.add(f"G4:G{row_cursor}", CellIsRule(operator="greaterThan", formula=["0.2"], fill=green_fill))
        ws_sum.conditional_formatting.add(f"G4:G{row_cursor}", CellIsRule(operator="lessThan", formula=["0.2"], fill=red_fill))

    for col_let, w in {"A": 24, "B": 11, "C": 22, "D": 18, "E": 18, "F": 16, "G": 16}.items():
        ws_sum.column_dimensions[col_let].width = w


def save_result_to_excel(
    result: Dict[str, Any],
    output_path: str,
    monthly_workbook_path: Optional[str] = None,
    update_monthly_summary: bool = True,
) -> Dict[str, Any]:
    """
    Salva a aba gerada em um arquivo avulso ou anexa/substitui dentro da planilha mensal.
    Se sobrescrever a planilha mensal original, cria backup .bak automaticamente.
    """
    prof: StoreProfile = result["profile"]
    aba_nome = result["aba_nome"][:31]  # Limite do Excel para nome de aba
    backup_path = None

    if monthly_workbook_path and os.path.isfile(monthly_workbook_path):
        if os.path.abspath(monthly_workbook_path) == os.path.abspath(output_path):
            backup_path = monthly_workbook_path + ".bak"
            shutil.copy2(monthly_workbook_path, backup_path)
        wb = openpyxl.load_workbook(monthly_workbook_path)
        if aba_nome in wb.sheetnames:
            idx = wb.sheetnames.index(aba_nome)
            del wb[aba_nome]
            ws = wb.create_sheet(title=aba_nome, index=idx)
        else:
            ws = wb.create_sheet(title=aba_nome)
        _write_profile_sheet(ws, result)
        if update_monthly_summary:
            build_monthly_summary_sheet(wb, prof)
        wb.save(output_path)
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = aba_nome
        _write_profile_sheet(ws, result)
        wb.save(output_path)

    result["output_path"] = output_path
    result["backup_path"] = backup_path
    return result


# ---------------------------------------------------------------------------
# Formatação de Resumos (Trello / Chat Central LedTools) + Lote (Batch)
# ---------------------------------------------------------------------------

def fmt_brl(val: float) -> str:
    s = f"{val:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {s}"


def fmt_pct(val: float) -> str:
    return f"{val * 100:.2f}%".replace(".", ",")


def build_trello_summary(result: Dict[str, Any]) -> str:
    k = result["kpis"]
    prof: StoreProfile = result["profile"]
    lines = [
        f"📊 FECHAMENTO DIÁRIO — {prof.display_name} ({result['aba_nome']})",
        f"• Pedidos considerados: {result['total_pedidos']}",
        f"• Venda / Repasse Core: {fmt_brl(k['venda_core'])}",
        f"• Custo Total: {fmt_brl(k['custo_total'])}",
    ]
    if prof.platform == "MERCADO_LIVRE":
        lines.append(f"• Frete Seller (ML): {fmt_brl(k['frete_total'])}")
    if prof.platform == "TIKTOK":
        lines.append(f"• Taxas Mkt + Afiliados: {fmt_brl(k['taxas_total'])} + {fmt_brl(k['afiliados_total'])}")
    lines.extend([
        f"• Líquido Core: {fmt_brl(k['liquido_core'])}",
        f"• Margem Real: {fmt_pct(k['margem_real'])} | Markup Real: {fmt_pct(k['markup_real'])}",
    ])
    if result["desova_removida_rows"]:
        lines.append(
            f"• Desova removida (< 0): {len(result['desova_removida_rows'])} un. "
            f"(Venda: {fmt_brl(k['venda_desova'])} | Líq: {fmt_brl(k['liquido_desova'])})"
        )
    if result["filtered_status_count"] > 0:
        lines.append(f"• Status filtrados auto: {result['filtered_status_count']} linha(s)")
    crit = [a for a in result["alerts"] if a["nivel"] == "CRITICO"]
    if crit:
        lines.append("⚠️ Alertas Críticos:")
        for a in crit:
            lines.append(f"  - {a['mensagem']}")
    return "\n".join(lines)


def process_batch_files(
    filepaths: List[str],
    output_dir: str,
    config_path: str = DEFAULT_CONFIG_PATH,
    monthly_map: Optional[Dict[str, str]] = None,
    update_monthly_summary: bool = True,
) -> List[Dict[str, Any]]:
    """Processa múltiplos CSVs/XLSXs de lojas diferentes de uma única vez."""
    os.makedirs(output_dir, exist_ok=True)
    monthly_map = monthly_map or {}
    results = []

    for fp in filepaths:
        res = process_base_file(fp, config_path=config_path)
        prof: StoreProfile = res["profile"]
        monthly_path = monthly_map.get(prof.key)
        safe_aba = re.sub(r'[\\/*?:"<>|]', "_", res["aba_nome"]).replace(" ", "_")

        if monthly_path and os.path.isfile(monthly_path):
            out_path = monthly_path
        else:
            out_path = os.path.join(output_dir, f"Planilha_Diaria_{prof.short_tag}_{safe_aba}.xlsx")

        save_result_to_excel(
            res,
            output_path=out_path,
            monthly_workbook_path=monthly_path,
            update_monthly_summary=update_monthly_summary,
        )
        results.append(res)

    return results
