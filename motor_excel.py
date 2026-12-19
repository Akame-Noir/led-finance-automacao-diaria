# -*- coding: utf-8 -*-
"""
Motor de Processamento da Planilha Financeira Diária — v2.0 (Led Tools & Led Chair)

Novidades da v2.0 (calibrado com o CSV real da Base e a planilha manual 17-12):
- Regra exata de desova/liquidação: um SKU da lista só é removido das somas F e J
  quando seu Líquido (F - G - H) ficar abaixo de zero (< 0). Se >= 0, permanece na soma!
- Mapeamento inteligente por nome de coluna do CSV/XLSX da Base (com fallback por índice).
- Auto-detecção da Loja (pela coluna 'Conta') e da Data da Aba (pela coluna 'Data de criação').
- Cores ARGB padrão do Excel na Formatação Condicional (FF00B050 / FFFFC000 / FFFF0000).
"""

import csv
import json
import os
import re
import unicodedata
from collections import Counter
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill


# Formato Contábil padrão PT-BR (idêntico à planilha manual)
FMT_CONTABIL = '_-"R$"\\ * #,##0.00_-;\\-"R$"\\ * #,##0.00_-;_-"R$"\\ * "-"??_-;_-@_-'
FMT_PERCENT = "0.00%"

# Cabeçalhos padrão das colunas A até M (Coluna L vazia como separador visual)
CABECALHOS_PADRAO = [
    "ID do pedido",             # A (1)
    "Status",                   # B (2)
    "ID do anuncio",            # C (3)
    "Número de referência SKU", # D (4)
    "Quantidade",               # E (5)
    "Repasse",                  # F (6)
    "Custo",                    # G (7)
    "Taxas",                    # H (8)
    "Rebate",                   # I (9)
    "Líquido",                  # J (10)
    "Margem Líquida",           # K (11)
    None,                       # L (12) — separador visual em branco
    "Markup",                   # M (13)
]

LARGURAS_COLUNAS = {
    "A": 20.0,
    "B": 22.0,
    "C": 25.0,
    "D": 44.0,
    "E": 11.5,
    "F": 16.0,
    "G": 14.0,
    "H": 13.0,
    "I": 14.0,
    "J": 15.0,
    "K": 15.5,
    "L": 5.5,
    "M": 13.0,
}

# Fallback 0-based para exportação bruta padrão do Base (34 colunas):
# Mantidas (1-based): C(3), E(5), F(6), G(7), I(9), K(11), M(13), S(19)
INDICES_BASE_BRUTO_0BASED = [2, 4, 5, 6, 8, 10, 12, 18]

# Nomes normalizados das colunas no CSV/XLSX oficial exportado do Base
MAPA_NOMES_BASE = {
    "id_pedido": ["NUMERO PEDIDO MKTP", "ID DO PEDIDO"],
    "status": ["STATUS"],
    "id_anuncio": ["ID DO ANUNCIO"],
    "sku": ["SKU", "NUMERO DE REFERENCIA SKU"],
    "quantidade": ["QUANTIDADE"],
    "repasse": ["PRECO DE VENDA TOTAL", "REPASSE"],
    "custo": ["PRECO DE CUSTO TOTAL", "CUSTO"],
    "taxas": ["TAXAS DO MARKETPLACE", "TAXAS"],
}

REGRAS_PADRAO_FALLBACK = [
    {"codigo": "9070", "categoria": "Cadeiras (Desova)", "descricao": "Beige, Black, Gray, Orange", "ativo": True},
    {"codigo": "9071", "categoria": "Cadeiras (Desova)", "descricao": "9071 - Diretor (Black, Coffe, Gray)", "ativo": True},
    {"codigo": "REUNIAO", "categoria": "Cadeiras (Desova)", "descricao": "Cadeira Reunião, Cinza, KIT--2", "ativo": True},
    {"codigo": "2555", "categoria": "Cadeiras (Desova)", "descricao": "Referência 2555 (Reunião Cinza)", "ativo": True},
    {"codigo": "MESH", "categoria": "Cadeiras (Desova)", "descricao": "Cadeira Mesh (itens em desova)", "ativo": True},
    {"codigo": "STF", "categoria": "Cadeiras (Desova)", "descricao": "CADEIRA--STF--PRETO", "ativo": True},
    {"codigo": "NATAL", "categoria": "Natal & Metais", "descricao": "ABAJUR--NATAL e itens de Natal", "ativo": True},
    {"codigo": "TETO", "categoria": "Natal & Metais", "descricao": "TETO--20X20 (Cromado / Dourado)", "ativo": True},
    {"codigo": "TN05", "categoria": "Natal & Metais", "descricao": "TN05 (Torneiras)", "ativo": True},
    {"codigo": "TORNEIRA", "categoria": "Natal & Metais", "descricao": "TORNEIRA--1008 e torneiras liquidação", "ativo": True},
    {"codigo": "FECHADURA", "categoria": "Natal & Metais", "descricao": "Fechaduras em liquidação", "ativo": True},
    {"codigo": "CUBA", "categoria": "Natal & Metais", "descricao": "Cuba Grafite em liquidação", "ativo": True},
]


def normalizar_texto(texto: Any) -> str:
    """Remove acentos e converte para maiúsculas para comparação segura."""
    if texto is None:
        return ""
    s = str(texto).strip()
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return s.upper()


def corrigir_mojibake(valor: Any) -> Any:
    """Corrige textos com acentuação quebrada (ex: EstaÃ§Ã£o -> Estação)."""
    if not isinstance(valor, str):
        return valor
    if "Ã" in valor or "Â" in valor:
        try:
            return valor.encode("latin-1").decode("utf-8")
        except (UnicodeEncodeError, UnicodeDecodeError):
            return valor
    return valor


def converter_numero(valor: Any) -> float:
    """Converte strings numéricas (padrão US '371.47' do Base ou BR '371,47') em float real."""
    if valor is None:
        return 0.0
    if isinstance(valor, (int, float)):
        return float(valor)
    s = str(valor).strip()
    if not s or s in ("-", "R$ -", "N/A", "None"):
        return 0.0
    if s.startswith("="):
        expr = s[1:].replace(",", ".").strip()
        if re.fullmatch(r"[0-9\.\+\-\*\/\(\)\s]+", expr):
            try:
                return float(eval(expr, {"__builtins__": None}, {}))
            except Exception:
                return 0.0
        return 0.0

    s = s.replace("R$", "").replace(" ", "").replace("\xa0", "")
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


def converter_inteiro(valor: Any) -> Any:
    num = converter_numero(valor)
    if num == int(num):
        return int(num)
    return num


def carregar_config_exclusoes(caminho_json: str) -> Dict[str, Any]:
    """Carrega regras + flag 'somente_liquido_negativo' (padrão True)."""
    if os.path.exists(caminho_json):
        try:
            with open(caminho_json, "r", encoding="utf-8") as f:
                data = json.load(f)
                regras = data.get("regras", [])
                somente_neg = data.get("somente_liquido_negativo", True)
                if isinstance(regras, list):
                    return {
                        "somente_liquido_negativo": bool(somente_neg),
                        "regras": regras,
                    }
        except Exception:
            pass
    return {
        "somente_liquido_negativo": True,
        "regras": [dict(r) for r in REGRAS_PADRAO_FALLBACK],
    }


def salvar_config_exclusoes(
    caminho_json: str, regras: List[Dict[str, Any]], somente_liquido_negativo: bool = True
) -> None:
    with open(caminho_json, "w", encoding="utf-8") as f:
        json.dump(
            {
                "somente_liquido_negativo": bool(somente_liquido_negativo),
                "regras": regras,
            },
            f,
            ensure_ascii=False,
            indent=2,
        )


def ler_arquivo_bruto(caminho_arquivo: str) -> Tuple[List[Any], List[List[Any]]]:
    """Lê arquivo .xlsx/.xlsm ou .csv exportado do sistema Base."""
    ext = os.path.splitext(caminho_arquivo)[1].lower()
    linhas: List[List[Any]] = []

    if ext in (".xlsx", ".xlsm"):
        wb = openpyxl.load_workbook(caminho_arquivo, data_only=True)
        ws = wb.active
        for row in ws.iter_rows(values_only=True):
            linhas.append(list(row))
        wb.close()
    elif ext == ".csv":
        conteudo = None
        for enc in ("utf-8-sig", "utf-8", "latin-1", "cp1252"):
            try:
                with open(caminho_arquivo, "r", encoding=enc, newline="") as f:
                    conteudo = f.read()
                break
            except UnicodeDecodeError:
                continue
        if conteudo is None:
            raise ValueError("Não foi possível ler a codificação do arquivo CSV.")
        primeira_linha = conteudo.splitlines()[0] if conteudo.splitlines() else ""
        delim = ";" if primeira_linha.count(";") >= primeira_linha.count(",") else ","
        reader = csv.reader(conteudo.splitlines(), delimiter=delim)
        for row in reader:
            linhas.append(list(row))
    else:
        raise ValueError(
            f"Formato '{ext}' não suportado. Use arquivos .xlsx ou .csv exportados do sistema Base."
        )

    while linhas and all(v is None or str(v).strip() == "" for v in linhas[0]):
        linhas.pop(0)

    if not linhas:
        raise ValueError("O arquivo selecionado está vazio.")

    cabecalhos = [corrigir_mojibake(c) for c in linhas[0]]
    dados = linhas[1:]
    return cabecalhos, dados


def detectar_metadados_base(
    cabecalhos: List[Any], dados: List[List[Any]]
) -> Dict[str, Optional[str]]:
    """
    Auto-detecta a Loja (pela coluna 'Conta') e o Nome da Aba DD-MM (pela coluna 'Data de criação')
    a partir do CSV/XLSX bruto da Base.
    """
    cabs_norm = [normalizar_texto(c) for c in cabecalhos]
    loja_detectada = None
    aba_detectada = None
    conta_texto = None

    # 1. Detecta Loja na coluna 'Conta'
    idx_conta = None
    for i, c in enumerate(cabs_norm):
        if c == "CONTA":
            idx_conta = i
            break
    if idx_conta is not None:
        contas = Counter()
        for row in dados:
            if idx_conta < len(row) and row[idx_conta]:
                contas[str(row[idx_conta]).strip()] += 1
        if contas:
            conta_texto = contas.most_common(1)[0][0]
            cn = normalizar_texto(conta_texto).replace(" ", "")
            if "CHAIR" in cn:
                loja_detectada = "LED CHAIR"
            elif "TOOLS" in cn or "TOOL" in cn:
                loja_detectada = "LED TOOLS"

    # 2. Detecta Data na coluna 'Data de criação' (ex: '17/12/2026 22:46:12' -> '17-12')
    idx_data = None
    for i, c in enumerate(cabs_norm):
        if "DATA DE CRIACAO" in c or c == "DATA":
            idx_data = i
            break
    if idx_data is not None:
        datas_encontradas = Counter()
        for row in dados:
            if idx_data < len(row) and row[idx_data]:
                val = str(row[idx_data]).strip()
                m = re.search(r"(\d{2})/(\d{2})/\d{4}", val)
                if m:
                    datas_encontradas[(m.group(1), m.group(2))] += 1
                else:
                    m2 = re.search(r"\d{4}-(\d{2})-(\d{2})", val)
                    if m2:
                        datas_encontradas[(m2.group(2), m2.group(1))] += 1
        if datas_encontradas:
            if len(datas_encontradas) == 2:
                pares = sorted(datas_encontradas.keys(), key=lambda x: (int(x[1]), int(x[0])))
                # Se forem 2 dias consecutivos do mesmo mês (ex.: sábado e domingo '05 e 06')
                if pares[0][1] == pares[1][1] and int(pares[1][0]) - int(pares[0][0]) == 1:
                    aba_detectada = f"{pares[0][0]} e {pares[1][0]}"
                else:
                    top_d, top_m = datas_encontradas.most_common(1)[0][0]
                    aba_detectada = f"{top_d}-{top_m}"
            else:
                top_d, top_m = datas_encontradas.most_common(1)[0][0]
                aba_detectada = f"{top_d}-{top_m}"

    return {
        "loja": loja_detectada,
        "aba": aba_detectada,
        "conta": conta_texto,
    }


def _resolver_indices_colunas(cabecalhos: List[Any], num_cols: int) -> Tuple[List[int], str]:
    """
    Resolve os índices das 8 colunas prioritariamente pelo nome exato do cabeçalho do Base
    (imune a futuras mudanças de posição das colunas), com fallback seguro para índices fixos.
    """
    cabs_norm = [normalizar_texto(c) for c in cabecalhos]
    chaves_ordem = [
        "id_pedido",
        "status",
        "id_anuncio",
        "sku",
        "quantidade",
        "repasse",
        "custo",
        "taxas",
    ]
    encontrados: List[int] = []
    for chave in chaves_ordem:
        candidatos = MAPA_NOMES_BASE[chave]
        achou = None
        for cand in candidatos:
            if cand in cabs_norm:
                achou = cabs_norm.index(cand)
                break
        if achou is not None:
            encontrados.append(achou)

    if len(encontrados) == 8:
        return encontrados, f"Mapeamento por Cabeçalho Base ({num_cols} cols → 8 cols A–H)"

    if num_cols >= 19:
        return INDICES_BASE_BRUTO_0BASED, f"Mapeamento Padrão Base ({num_cols} cols → 8 cols A–H)"

    if num_cols >= 8:
        return list(range(8)), f"Planilha Pré-Limpa ({num_cols} cols → 8 cols A–H)"

    raise ValueError(
        f"O arquivo possui apenas {num_cols} colunas. "
        "Envie o Relatório Financeiro por Produto exportado do sistema Base."
    )


def extrair_8_colunas_base(
    cabecalhos: List[Any], dados: List[List[Any]]
) -> Tuple[List[List[Any]], str]:
    num_cols = max(len(cabecalhos), max((len(r) for r in dados), default=0))
    indices, modo = _resolver_indices_colunas(cabecalhos, num_cols)

    linhas_limpas: List[List[Any]] = []
    for row in dados:
        linha_ext = list(row) + [None] * max(0, max(indices) + 1 - len(row))
        extraida = [linha_ext[idx] for idx in indices]

        if all(v is None or str(v).strip() == "" for v in extraida):
            continue

        id_ped = extraida[0]
        sku_val = extraida[3]
        if (id_ped is None or str(id_ped).strip() == "") and (
            sku_val is None or str(sku_val).strip() == ""
        ):
            continue

        id_pedido = str(id_ped).strip() if id_ped is not None else ""
        status = corrigir_mojibake(str(extraida[1]).strip() if extraida[1] is not None else "")
        id_anuncio = str(extraida[2]).strip() if extraida[2] is not None else ""
        sku = corrigir_mojibake(str(sku_val).strip() if sku_val is not None else "")
        qtd = converter_inteiro(extraida[4])
        repasse = converter_numero(extraida[5])
        custo = converter_numero(extraida[6])
        taxas = converter_numero(extraida[7])

        linhas_limpas.append([id_pedido, status, id_anuncio, sku, qtd, repasse, custo, taxas])

    if not linhas_limpas:
        raise ValueError("Nenhum pedido válido foi encontrado na planilha enviada.")

    # Ordena pela Coluna D (SKU) em ordem alfabética (A -> Z)
    linhas_limpas.sort(
        key=lambda r: (1 if not r[3] else 0, normalizar_texto(r[3]), str(r[0]))
    )
    return linhas_limpas, modo


def sku_eh_desova(sku: str, regras_ativas: List[Dict[str, Any]]) -> Optional[str]:
    sku_norm = normalizar_texto(sku)
    if not sku_norm:
        return None
    for regra in regras_ativas:
        if not regra.get("ativo", True):
            continue
        cod_norm = normalizar_texto(regra.get("codigo", ""))
        if cod_norm and cod_norm in sku_norm:
            return regra.get("codigo", cod_norm)
    return None


def compactar_intervalos_excel(linhas: List[int], col_letra: str) -> List[str]:
    """Ex: [3, 4, 10, 11, 12] -> ['F3:F4', 'F10:F12']"""
    if not linhas:
        return []
    ordenadas = sorted(set(linhas))
    grupos: List[str] = []
    inicio = anterior = ordenadas[0]

    for num in ordenadas[1:]:
        if num == anterior + 1:
            anterior = num
        else:
            grupos.append(
                f"{col_letra}{inicio}" if inicio == anterior else f"{col_letra}{inicio}:{col_letra}{anterior}"
            )
            inicio = anterior = num

    grupos.append(
        f"{col_letra}{inicio}" if inicio == anterior else f"{col_letra}{inicio}:{col_letra}{anterior}"
    )
    return grupos


def montar_formula_soma_com_exclusao(
    col_letra: str, ultima_linha: int, linhas_excluidas: List[int]
) -> str:
    base = f"=SUM({col_letra}2:{col_letra}{ultima_linha})"
    if not linhas_excluidas:
        return base
    refs = compactar_intervalos_excel(linhas_excluidas, col_letra)
    blocos = [refs[i : i + 200] for i in range(0, len(refs), 200)]
    subtracoes = "".join(f"-SUM({','.join(b)})" for b in blocos)
    return base + subtracoes


def aplicar_formatacao_condicional(ws, linha_total: int) -> None:
    """Aplica semáforo exato da planilha manual com cores ARGB padrão (FF...)."""
    fill_verde = PatternFill(start_color="FF00B050", end_color="FF00B050", fill_type="solid")
    fill_amarelo = PatternFill(start_color="FFFFC000", end_color="FFFFC000", fill_type="solid")
    fill_vermelho = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")

    # Coluna J (Líquido): > 0 Verde | < 0 Vermelho
    rng_j = f"J2:J{linha_total}"
    ws.conditional_formatting.add(
        rng_j, CellIsRule(operator="greaterThan", formula=["0"], fill=fill_verde)
    )
    ws.conditional_formatting.add(
        rng_j, CellIsRule(operator="lessThan", formula=["0"], fill=fill_vermelho)
    )

    # Coluna K (Margem Líquida): > 15% Verde | 10% a 15% Amarelo | < 10% Vermelho
    rng_k = f"K2:K{linha_total}"
    ws.conditional_formatting.add(
        rng_k, CellIsRule(operator="greaterThan", formula=["0.15"], fill=fill_verde)
    )
    ws.conditional_formatting.add(
        rng_k, CellIsRule(operator="between", formula=["0.1", "0.15"], fill=fill_amarelo)
    )
    ws.conditional_formatting.add(
        rng_k, CellIsRule(operator="lessThan", formula=["0.1"], fill=fill_vermelho)
    )

    # Coluna M (Markup): > 20% Verde | < 20% Vermelho
    rng_m = f"M2:M{linha_total}"
    ws.conditional_formatting.add(
        rng_m, CellIsRule(operator="greaterThan", formula=["0.2"], fill=fill_verde)
    )
    ws.conditional_formatting.add(
        rng_m, CellIsRule(operator="lessThan", formula=["0.2"], fill=fill_vermelho)
    )


def formatar_brl(valor: float) -> str:
    sinal = "-" if valor < 0 else ""
    abs_v = abs(valor)
    inteiro, dec = f"{abs_v:,.2f}".split(".")
    return f"{sinal}R$ {inteiro.replace(',', '.')},{dec}"


def formatar_pct(valor: float) -> str:
    return f"{valor * 100:.2f}%".replace(".", ",")


def processar_planilha_diaria(
    caminho_base: str,
    loja: str,
    nome_aba: str,
    regras_exclusao: List[Dict[str, Any]],
    somente_liquido_negativo: bool = True,
    caminho_mensal: Optional[str] = None,
    caminho_saida: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Executa o pipeline diário completo e grava o arquivo .xlsx final.
    Regra de exclusão (v2):
      - Se somente_liquido_negativo=True (padrão): só subtrai das somas F e J
        quando o SKU pertence à lista de desova/liquidação E round(Líquido, 2) < 0.
      - Se o SKU está na lista mas fechou com Líquido >= 0, ele PERMANECE na soma!
    """
    loja_norm = loja.strip().upper()
    if loja_norm not in ("LED TOOLS", "LED CHAIR"):
        loja_norm = "LED TOOLS"

    aba_limpa = re.sub(r'[:\\/?*\[\]]', "-", (nome_aba or "").strip())[:31]
    if not aba_limpa:
        aba_limpa = datetime.now().strftime("%d-%m")

    # 1. Leitura e limpeza
    cabecalhos_orig, dados_orig = ler_arquivo_bruto(caminho_base)
    linhas_ordenadas, modo_leitura = extrair_8_colunas_base(cabecalhos_orig, dados_orig)

    # 2. Preparar workbook de saída (novo ou anexando na planilha mensal)
    anexado_mensal = False
    if caminho_mensal and os.path.exists(caminho_mensal):
        wb = openpyxl.load_workbook(caminho_mensal)
        if aba_limpa in wb.sheetnames:
            idx_pos = wb.sheetnames.index(aba_limpa)
            del wb[aba_limpa]
            ws = wb.create_sheet(title=aba_limpa, index=idx_pos)
        else:
            ws = wb.create_sheet(title=aba_limpa)
        anexado_mensal = True
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = aba_limpa

    # 3. Cabeçalho (Linha 1: Negrito + Congelada no Topo)
    fonte_cab = Font(name="Calibri", size=11, bold=True)
    fonte_dados = Font(name="Calibri", size=11, bold=False)
    fonte_total = Font(name="Calibri", size=11, bold=True)

    for col_idx, titulo in enumerate(CABECALHOS_PADRAO, start=1):
        cell = ws.cell(row=1, column=col_idx, value=titulo)
        cell.font = fonte_cab
        cell.alignment = Alignment(vertical="center")

    ws.freeze_panes = "A2"

    # 4. Preenchimento das linhas (2..ultima_linha)
    regras_ativas = [r for r in regras_exclusao if r.get("ativo", True)]
    linhas_excluidas: List[int] = []
    contagem_excluidas_sku: Dict[str, int] = {}
    qtd_desova_mantida_positiva = 0

    total_repasse_bruto = 0.0
    total_custo = 0.0
    total_liquido_bruto = 0.0
    total_repasse_desova = 0.0
    total_liquido_desova = 0.0

    preview_rows: List[Dict[str, Any]] = []

    for i, item in enumerate(linhas_ordenadas):
        r = i + 2
        id_ped, status, id_anun, sku, qtd, repasse, custo, taxas = item
        repasse_r = round(repasse, 2)
        custo_r = round(custo, 2)
        taxas_r = round(taxas, 2)
        liquido_calc = round(repasse_r - custo_r - taxas_r, 2)
        margem_calc = (liquido_calc / repasse_r) if repasse_r != 0 else 0.0
        markup_calc = (liquido_calc / custo_r) if custo_r != 0 else 0.0

        ws.cell(row=r, column=1, value=id_ped).font = fonte_dados
        ws.cell(row=r, column=2, value=status).font = fonte_dados
        ws.cell(row=r, column=3, value=id_anun).font = fonte_dados
        ws.cell(row=r, column=4, value=sku).font = fonte_dados
        ws.cell(row=r, column=5, value=qtd).font = fonte_dados

        c_f = ws.cell(row=r, column=6, value=repasse_r)
        c_f.font = fonte_dados
        c_f.number_format = FMT_CONTABIL

        c_g = ws.cell(row=r, column=7, value=custo_r)
        c_g.font = fonte_dados
        c_g.number_format = FMT_CONTABIL

        c_h = ws.cell(row=r, column=8, value=taxas_r)
        c_h.font = fonte_dados
        c_h.number_format = FMT_CONTABIL

        # Coluna I (Rebate) — sempre 0 (Contábil)
        c_i = ws.cell(row=r, column=9, value=0)
        c_i.font = fonte_dados
        c_i.number_format = FMT_CONTABIL

        # Coluna J (Líquido) — NÃO soma o Rebate (=F2-G2-H2)
        c_j = ws.cell(row=r, column=10, value=f"=F{r}-G{r}-H{r}")
        c_j.font = fonte_dados
        c_j.number_format = FMT_CONTABIL

        # Coluna K (Margem Líquida) — =J2/F2*100/100
        c_k = ws.cell(row=r, column=11, value=f"=J{r}/F{r}*100/100")
        c_k.font = fonte_dados
        c_k.number_format = FMT_PERCENT

        # Coluna L — em branco
        ws.cell(row=r, column=12, value=None)

        # Coluna M (Markup) — =J2/G2*100/100
        c_m = ws.cell(row=r, column=13, value=f"=J{r}/G{r}*100/100")
        c_m.font = fonte_dados
        c_m.number_format = FMT_PERCENT

        total_repasse_bruto += repasse_r
        total_custo += custo_r
        total_liquido_bruto += liquido_calc

        # REGRA v2: Checa se está na lista de desova E (se configurado) se Líquido < 0
        regra_match = sku_eh_desova(sku, regras_ativas)
        esta_na_lista = regra_match is not None
        deve_excluir = False

        if esta_na_lista:
            if somente_liquido_negativo:
                if liquido_calc < 0:
                    deve_excluir = True
                else:
                    qtd_desova_mantida_positiva += 1
            else:
                deve_excluir = True

        if deve_excluir:
            linhas_excluidas.append(r)
            total_repasse_desova += repasse_r
            total_liquido_desova += liquido_calc
            contagem_excluidas_sku[sku] = contagem_excluidas_sku.get(sku, 0) + 1

        preview_rows.append(
            {
                "linha": r,
                "sku": sku,
                "qtd": qtd,
                "repasse": repasse_r,
                "custo": custo_r,
                "taxas": taxas_r,
                "rebate": 0.0,
                "liquido": liquido_calc,
                "margem": margem_calc,
                "markup": markup_calc,
                "na_lista_desova": esta_na_lista,
                "excluido_soma": deve_excluir,
                "regra_desova": regra_match or "",
            }
        )

    ultima_linha = len(linhas_ordenadas) + 1
    linha_total = ultima_linha + 1

    # 5. Rodapé (Totalizadores)
    formula_f = montar_formula_soma_com_exclusao("F", ultima_linha, linhas_excluidas)
    formula_g = f"=SUM(G2:G{ultima_linha})"
    formula_i = f"=SUM(I2:I{ultima_linha})" if loja_norm == "LED TOOLS" else None
    formula_j = montar_formula_soma_com_exclusao("J", ultima_linha, linhas_excluidas)
    formula_k = f"=J{linha_total}/F{linha_total}*100/100"
    formula_m = f"=J{linha_total}/G{linha_total}*100/100"

    cf_tot = ws.cell(row=linha_total, column=6, value=formula_f)
    cf_tot.font = fonte_total
    cf_tot.number_format = FMT_CONTABIL

    cg_tot = ws.cell(row=linha_total, column=7, value=formula_g)
    cg_tot.font = fonte_total
    cg_tot.number_format = FMT_CONTABIL

    if formula_i is not None:
        ci_tot = ws.cell(row=linha_total, column=9, value=formula_i)
        ci_tot.font = fonte_total
        ci_tot.number_format = FMT_CONTABIL

    cj_tot = ws.cell(row=linha_total, column=10, value=formula_j)
    cj_tot.font = fonte_total
    cj_tot.number_format = FMT_CONTABIL

    ck_tot = ws.cell(row=linha_total, column=11, value=formula_k)
    ck_tot.font = fonte_total
    ck_tot.number_format = FMT_PERCENT

    cm_tot = ws.cell(row=linha_total, column=13, value=formula_m)
    cm_tot.font = fonte_total
    cm_tot.number_format = FMT_PERCENT

    # 6. Formatação Condicional e Larguras
    aplicar_formatacao_condicional(ws, linha_total)
    for col_letra, largura in LARGURAS_COLUNAS.items():
        ws.column_dimensions[col_letra].width = largura

    # 7. Salvar Excel
    if not caminho_saida:
        pasta_origem = os.path.dirname(os.path.abspath(caminho_mensal or caminho_base))
        if anexado_mensal and caminho_mensal:
            base_nome, _ = os.path.splitext(os.path.basename(caminho_mensal))
            caminho_saida = os.path.join(pasta_origem, f"{base_nome}_atualizada.xlsx")
        else:
            loja_slug = loja_norm.replace(" ", "_")
            caminho_saida = os.path.join(
                pasta_origem, f"Planilha_Diaria_{loja_slug}_{aba_limpa}.xlsx"
            )

    wb.save(caminho_saida)
    wb.close()

    # 8. KPIs Finais (Core)
    repasse_core = round(total_repasse_bruto - total_repasse_desova, 2)
    custo_total_r = round(total_custo, 2)
    liquido_core = round(total_liquido_bruto - total_liquido_desova, 2)
    margem_core = (liquido_core / repasse_core) if repasse_core != 0 else 0.0
    markup_core = (liquido_core / custo_total_r) if custo_total_r != 0 else 0.0

    formula_f_pt = formula_f.replace("SUM(", "SOMA(").replace(",", ";")
    formula_j_pt = formula_j.replace("SUM(", "SOMA(").replace(",", ";")

    resumo_trello = (
        f"FECHAMENTO DIÁRIO — {loja_norm} (Aba {aba_limpa})\n"
        f"• Pedidos: {len(linhas_ordenadas)} | Removidos de F/J (Desova c/ Líq. < 0): {len(linhas_excluidas)} "
        f"| Desova positiva mantida: {qtd_desova_mantida_positiva}\n"
        f"• Repasse Core (F): {formatar_brl(repasse_core)}\n"
        f"• Custo Total (G): {formatar_brl(custo_total_r)}\n"
        f"• Líquido Core (J): {formatar_brl(liquido_core)}\n"
        f"• Margem Real (K): {formatar_pct(margem_core)}\n"
        f"• Markup Real (M): {formatar_pct(markup_core)}"
    )

    return {
        "sucesso": True,
        "loja": loja_norm,
        "aba": aba_limpa,
        "modo_leitura": modo_leitura,
        "anexado_mensal": anexado_mensal,
        "caminho_saida": os.path.abspath(caminho_saida),
        "total_pedidos": len(linhas_ordenadas),
        "ultima_linha": ultima_linha,
        "linha_total": linha_total,
        "qtd_desova": len(linhas_excluidas),
        "qtd_desova_mantida_positiva": qtd_desova_mantida_positiva,
        "somente_liquido_negativo": somente_liquido_negativo,
        "skus_desova_encontrados": contagem_excluidas_sku,
        "repasse_core": repasse_core,
        "custo_total": custo_total_r,
        "liquido_core": liquido_core,
        "margem_core": margem_core,
        "markup_core": markup_core,
        "formula_f_pt": formula_f_pt,
        "formula_j_pt": formula_j_pt,
        "resumo_trello": resumo_trello,
        "preview_rows": preview_rows,
        "timestamp": datetime.now().strftime("%d/%m/%Y %H:%M"),
    }
