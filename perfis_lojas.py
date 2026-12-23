# -*- coding: utf-8 -*-
"""
LED Finance v3.0 — Definições de Perfis por Plataforma e Loja.
Centraliza layout de colunas, fórmulas, semáforo condicional,
filtros automáticos de status e padrões de detecção da Base.
"""

from dataclasses import dataclass, field
from typing import List, Dict, Optional, Tuple


@dataclass
class StoreProfile:
    key: str
    display_name: str
    platform: str                 # "SHOPEE", "MERCADO_LIVRE", "TIKTOK"
    short_tag: str                # Ex: "SHOPEE_TOOLS", "ML_HOME"
    account_tokens: List[str]     # Tokens para auto-detecção na coluna Conta
    origin_tokens: List[str]      # Tokens para auto-detecção na coluna Origem do pedido
    blocked_status_tokens: List[str]  # Status bloqueados automaticamente pelo motor
    weekend_tab_style: str        # "shopee" (DD e DD), "ml_compact" (DD,DD-MM), "ml_space" (DD, DD-MM), "tiktok" (DD-MM E DD-MM)
    headers: List[Optional[str]]
    col_widths: Dict[str, float]
    # Letras de colunas-chave no Excel gerado
    col_sku: str
    col_venda: str
    col_custo: str
    col_liquido: str
    col_margem: str
    col_markup: str
    col_rebate: Optional[str] = None
    sum_rebate_footer: bool = False
    # Formatos numéricos
    pct_format: str = "0.00%"
    # Regras de formatação condicional (cores ARGB)
    margem_yellow_color: str = "FFFFC000"
    margem_yellow_upper: float = 0.15
    use_margem_yellow: bool = True
    # Exclusão de desova nas somas de Venda e Líquido
    exclude_desova_in_venda: bool = True
    exclude_desova_in_liquido: bool = True
    # Layout específico ML (MARKUP em L vs M)
    ml_codigo_before_markup: bool = False
    # TikTok: usa taxas L/M/N
    tiktok_default_sfp_pct: float = 0.06
    tiktok_default_srv_pct: float = 0.06
    tiktok_fixed_fee_high: float = 6.00
    tiktok_fixed_fee_low: float = 4.00
    tiktok_fixed_fee_threshold: float = 79.00


PROFILES: Dict[str, StoreProfile] = {
    "SHOPEE_LEDTOOLS": StoreProfile(
        key="SHOPEE_LEDTOOLS",
        display_name="Shopee — LED TOOLS",
        platform="SHOPEE",
        short_tag="LED_TOOLS",
        account_tokens=["led tools", "ledtools", "shopee - led tools", "shopee led tools"],
        origin_tokens=["shopee"],
        blocked_status_tokens=["cancelad", "não pag", "nao pag"],
        weekend_tab_style="shopee",
        headers=[
            "ID do pedido", "Status", "ID do anuncio", "Número de referência SKU",
            "Quantidade", "Repasse", "Custo", "Taxas", "Rebate",
            "Líquido", "Margem Líquída", None, "Markup"
        ],
        col_widths={
            "A": 19.5, "B": 15.0, "C": 16.0, "D": 48.0, "E": 11.5,
            "F": 15.0, "G": 13.5, "H": 12.0, "I": 13.5, "J": 13.5,
            "K": 15.5, "L": 5.5, "M": 11.0
        },
        col_sku="D", col_venda="F", col_custo="G",
        col_liquido="J", col_margem="K", col_markup="M",
        col_rebate="I", sum_rebate_footer=True,
        pct_format="0.00%",
        margem_yellow_color="FFFFC000", margem_yellow_upper=0.15, use_margem_yellow=True,
    ),
    "SHOPEE_LEDCHAIR": StoreProfile(
        key="SHOPEE_LEDCHAIR",
        display_name="Shopee — LED CHAIR",
        platform="SHOPEE",
        short_tag="LED_CHAIR",
        account_tokens=["ledchair", "led chair", "md import", "md imports"],
        origin_tokens=["shopee"],
        blocked_status_tokens=["cancelad", "não pag", "nao pag"],
        weekend_tab_style="shopee",
        headers=[
            "ID do pedido", "Status", "ID do anuncio", "Número de referência SKU",
            "Quantidade", "Repasse", "Custo", "Taxas", "Rebate",
            "Líquido", "Margem Líquída", None, "Markup"
        ],
        col_widths={
            "A": 19.5, "B": 15.0, "C": 16.0, "D": 48.0, "E": 11.5,
            "F": 15.0, "G": 13.5, "H": 12.0, "I": 13.5, "J": 13.5,
            "K": 15.5, "L": 5.5, "M": 11.0
        },
        col_sku="D", col_venda="F", col_custo="G",
        col_liquido="J", col_margem="K", col_markup="M",
        col_rebate="I", sum_rebate_footer=False,
        pct_format="0.00%",
        margem_yellow_color="FFFFC000", margem_yellow_upper=0.15, use_margem_yellow=True,
    ),
    "ML_LEDTOOLS": StoreProfile(
        key="ML_LEDTOOLS",
        display_name="Mercado Livre — LED TOOLS",
        platform="MERCADO_LIVRE",
        short_tag="ML_LEDTOOLS",
        account_tokens=["ml - led tools", "ml led tools", "mercado livre - led tools", "meli - led tools"],
        origin_tokens=["mercado livre", "meli"],
        blocked_status_tokens=["cancelad"],
        weekend_tab_style="ml_compact",
        headers=[
            "Status", "Anuncio", "SKU", "QTD", "PÇ PAGO", "PÇ CUSTO",
            "FRETE", "TX ML", "TOTAL", "Porcentagem", "Nome", "MARKUP", "CÓDIGO", "FLEX"
        ],
        col_widths={
            "A": 18.0, "B": 15.5, "C": 48.0, "D": 8.0, "E": 14.5,
            "F": 13.5, "G": 12.0, "H": 13.0, "I": 13.5, "J": 13.0,
            "K": 26.0, "L": 11.5, "M": 15.5, "N": 11.0
        },
        col_sku="C", col_venda="E", col_custo="F",
        col_liquido="I", col_margem="J", col_markup="L",
        pct_format="0.0%",
        margem_yellow_color="FFFFFF00", margem_yellow_upper=0.1499, use_margem_yellow=True,
        ml_codigo_before_markup=False,
    ),
    "ML_LEDHOME": StoreProfile(
        key="ML_LEDHOME",
        display_name="Mercado Livre — LED HOME",
        platform="MERCADO_LIVRE",
        short_tag="ML_LEDHOME",
        account_tokens=["ml - home house", "home house", "ml - led home", "led home", "ml home"],
        origin_tokens=["mercado livre", "meli"],
        blocked_status_tokens=["cancelad"],
        weekend_tab_style="ml_space",
        headers=[
            "Status", "Anuncio", "SKU", "QTD", "PÇ PAGO", "PÇ CUSTO",
            "FRETE", "TX ML", "TOTAL", "Porcentagem", "Nome", "CÓDIGO", "MARKUP", "FLEX"
        ],
        col_widths={
            "A": 18.0, "B": 15.5, "C": 48.0, "D": 8.0, "E": 14.5,
            "F": 13.5, "G": 12.0, "H": 13.0, "I": 13.5, "J": 13.0,
            "K": 26.0, "L": 15.5, "M": 11.5, "N": 11.0
        },
        col_sku="C", col_venda="E", col_custo="F",
        col_liquido="I", col_margem="J", col_markup="M",
        pct_format="0.0%",
        margem_yellow_color="FFFFFF00", margem_yellow_upper=0.1499, use_margem_yellow=True,
        ml_codigo_before_markup=True,
    ),
    "TIKTOK_LEDTOOLS": StoreProfile(
        key="TIKTOK_LEDTOOLS",
        display_name="TikTok Shop — LED TOOLS",
        platform="TIKTOK",
        short_tag="TIKTOK_LEDTOOLS",
        account_tokens=["tiktok - led tools", "tiktok led tools", "tiktok ledtools"],
        origin_tokens=["tiktok"],
        blocked_status_tokens=["cancelad", "não pag", "nao pag"],
        weekend_tab_style="tiktok",
        headers=[
            "Numero Pedido MKTP", "Status", "SKU", "Quantidade",
            "Preço de venda total", "Preço de custo total",
            "Taxas do marketplace", "Taxas Afiliados", "Total",
            "Porcentagem", "Porcentagem lucro",
            "TAXAS DE SERVIÇO", "TAXA DE SERVIÇO DO SFP", "Comissões de afiliados"
        ],
        col_widths={
            "A": 21.0, "B": 24.0, "C": 40.0, "D": 11.5, "E": 18.0,
            "F": 18.0, "G": 19.0, "H": 15.5, "I": 14.0, "J": 13.0,
            "K": 17.5, "L": 17.5, "M": 22.0, "N": 20.5
        },
        col_sku="C", col_venda="E", col_custo="F",
        col_liquido="I", col_margem="J", col_markup="K",
        pct_format="0.0%",
        use_margem_yellow=False,
    ),
    "TIKTOK_LEDHOME": StoreProfile(
        key="TIKTOK_LEDHOME",
        display_name="TikTok Shop — LED HOME (MD Imports)",
        platform="TIKTOK",
        short_tag="TIKTOK_LEDHOME",
        account_tokens=["tiktok - md import", "tiktok - md imports", "tiktok led home", "tiktok - led home", "tiktok ledchair"],
        origin_tokens=["tiktok"],
        blocked_status_tokens=["cancelad", "não pag", "nao pag"],
        weekend_tab_style="tiktok",
        headers=[
            "Numero Pedido MKTP", "Status", "SKU", "Quantidade",
            "Preço de venda total", "Preço de custo total",
            "Taxas do marketplace", "Taxas Afiliados", "Total",
            "Porcentagem", "Porcentagem lucro",
            "TAXAS DE SERVIÇO", "TAXA DE SERVIÇO DO SFP", "Comissões de afiliados"
        ],
        col_widths={
            "A": 21.0, "B": 24.0, "C": 40.0, "D": 11.5, "E": 18.0,
            "F": 18.0, "G": 19.0, "H": 15.5, "I": 14.0, "J": 13.0,
            "K": 17.5, "L": 17.5, "M": 22.0, "N": 20.5
        },
        col_sku="C", col_venda="E", col_custo="F",
        col_liquido="I", col_margem="J", col_markup="K",
        pct_format="0.0%",
        use_margem_yellow=False,
    ),
}

PROFILE_ORDER = [
    "SHOPEE_LEDTOOLS",
    "SHOPEE_LEDCHAIR",
    "ML_LEDTOOLS",
    "ML_LEDHOME",
    "TIKTOK_LEDTOOLS",
    "TIKTOK_LEDHOME",
]


def detect_profile_key(conta: str = "", origem: str = "", filename: str = "") -> Optional[str]:
    """Identifica o perfil da loja automaticamente pela Conta, Origem do pedido ou nome do arquivo."""
    c = (conta or "").strip().lower()
    o = (origem or "").strip().lower()
    f = (filename or "").strip().lower()

    # 1. Plataforma explícita pela Origem ou Conta
    is_tiktok = ("tiktok" in o) or ("tiktok" in c) or ("tiktok" in f)
    is_ml = ("mercado livre" in o) or ("meli" in o) or ("ml -" in c) or ("ml " in c) or ("mercado livre" in c) or (" ml " in f) or ("_ml_" in f) or ("ml_" in f)
    is_shopee = ("shopee" in o) or ("shopee" in c) or ("shopee" in f)

    if is_tiktok:
        if any(k in c or k in f for k in ["md import", "chair", "home"]):
            return "TIKTOK_LEDHOME"
        if any(k in c or k in f for k in ["led tools", "ledtools", "tools"]):
            return "TIKTOK_LEDTOOLS"
        return "TIKTOK_LEDTOOLS"

    if is_ml:
        if any(k in c or k in f for k in ["home", "house", "ledhome"]):
            return "ML_LEDHOME"
        if any(k in c or k in f for k in ["tools", "ledtools"]):
            return "ML_LEDTOOLS"
        return "ML_LEDTOOLS"

    if is_shopee:
        if any(k in c or k in f for k in ["chair", "md import"]):
            return "SHOPEE_LEDCHAIR"
        return "SHOPEE_LEDTOOLS"

    # 2. Fallback por tokens de conta
    for key in PROFILE_ORDER:
        prof = PROFILES[key]
        if any(tok in c for tok in prof.account_tokens):
            return key

    return None


def get_profile(key_or_name: str) -> StoreProfile:
    if key_or_name in PROFILES:
        return PROFILES[key_or_name]
    k_low = (key_or_name or "").strip().lower()
    for key, prof in PROFILES.items():
        if prof.display_name.lower() == k_low or prof.short_tag.lower() == k_low:
            return prof
    # Compatibilidade com v2.0 ("LED TOOLS", "LED CHAIR")
    if "chair" in k_low:
        return PROFILES["SHOPEE_LEDCHAIR"]
    return PROFILES["SHOPEE_LEDTOOLS"]
