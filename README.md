# 📊 LED Finance — Automação de Planilha Financeira Diária

> **Status do Projeto:** 🚧 Em evolução contínua (`v2.0` — novas atualizações em desenvolvimento)

Aplicativo desktop desenvolvido em **Python** para automatizar o fechamento financeiro diário de vendas em marketplaces (**Shopee / Sistema Base**). O sistema transforma o relatório bruto exportado da plataforma (`.csv` ou `.xlsx`) em uma planilha Excel (`.xlsx`) 100% padronizada, com fórmulas nativas, formatação contábil PT-BR, semáforo visual de margens e exclusão inteligente de itens de liquidação/desova.

---

## 🎯 Problema Resolvido

No fechamento diário tradicional, a equipe precisava realizar manualmente dezenas de passos repetitivos no Excel para cada loja (excluir colunas extras, congelar cabeçalhos, ordenar por SKU, trocar ponto por vírgula, aplicar fórmulas linha a linha, configurar cores condicionais e localizar manualmente cada SKU de liquidação no rodapé).

Com o **LED Finance**, um processo que levava **20 a 30 minutos por dia** passa a ser concluído em **cerca de 10 segundos**, rodando **100% offline** e eliminando erros manuais de fórmula.

---

## ✨ Funcionalidades Atuais (v2.0)

* **Leitura Inteligente do Relatório Bruto (`.csv` ou `.xlsx`):** identifica automaticamente as colunas pelos cabeçalhos oficiais da Base (com fallback seguro por posição) e corrige problemas comuns de acentuação.
* **Auto-Detecção de Loja e Data:** reconhece automaticamente a loja (coluna `Conta`) e sugere o nome da aba no padrão `DD-MM` (ou `DD e DD` para finais de semana) a partir da data dos pedidos.
* **Anexo Direto na Planilha Mensal (Opcional):** permite criar um arquivo avulso do dia ou adicionar a nova aba diretamente dentro da planilha consolidada do mês (com backup `.bak` automático caso sobrescreva o arquivo).
* **Fórmulas Nativas do Excel (não apenas valores colados):**
  * **Coluna I (`Rebate`):** preenchida com `0` em formato Contábil (`R$`).
  * **Coluna J (`Líquido`):** `=F2-G2-H2` (Repasse − Custo − Taxas).
  * **Coluna K (`Margem Líquida`):** `=J2/F2*100/100` (`%`).
  * **Coluna L:** mantida em branco como separador visual.
  * **Coluna M (`Markup`):** `=J2/G2*100/100` (`%`).
* **Semáforo Visual (Formatação Condicional):**
  * **Líquido (J):** Verde (`> 0`) | Vermelho (`< 0`).
  * **Margem (K):** Verde (`> 15%`) | Amarelo (`10% a 15%`) | Vermelho (`< 10%`).
  * **Markup (M):** Verde (`> 20%`) | Vermelho (`< 20%`).
* **Exclusão Inteligente de Desova / Liquidação:** remove automaticamente das somas de Repasse (`F`) e Líquido (`J`) no rodapé apenas os SKUs ativos na lista de desova que fecharem com **Líquido abaixo de zero (`< 0`)**, sem apagar o histórico das linhas.
* **Gestão de Regras sem Código:** aba dedicada no aplicativo para adicionar, ativar, desativar ou remover SKUs de desova direto pela interface (salvo em `config_exclusoes.json`).
* **Painel de KPIs + Resumo Trello:** exibe na hora Repasse Core, Líquido Core, Margem Real, Markup Real, prévia colorida dos pedidos e botão de 1 clique para copiar o resumo formatado.
* **Compilação em `.exe`:** inclui script pronto para gerar executável standalone para distribuição nos computadores da equipe sem necessidade de Python instalado.

---

## 📁 Estrutura do Repositório

```text
led-finance-automacao-diaria/
├── .gitignore                  # Bloqueia envio acidental de planilhas, .exe, cache e histórico
├── README.md                   # Documentação principal do projeto
├── requirements.txt            # Dependências Python do projeto (openpyxl)
├── app_planilha_diaria.py      # Interface gráfica desktop (Tkinter / TTK)
├── motor_excel.py              # Motor de leitura, cálculo, fórmulas e estilização Excel
├── config_exclusoes.json       # Configuração editável dos SKUs de desova e filtro Líquido < 0
├── INICIAR_APP.bat             # Atalho Windows (instala dependências e abre o app)
├── GERAR_EXECUTAVEL_EXE.bat    # Script PyInstaller para compilar o arquivo .exe
└── LEIA_ME_COMO_USAR.txt       # Guia rápido operacional para a equipe
```

---

## 🚀 Como Executar no Windows

### Requisitos
* Windows 10 ou 11
* **Python 3.9+** instalado (com a opção *"Add Python to PATH"* marcada na instalação)

### Execução Rápida (1 clique)
1. Baixe ou clone este repositório.
2. Dê duplo clique em **`INICIAR_APP.bat`**.
3. Na primeira execução, as dependências de `requirements.txt` serão instaladas automaticamente e o aplicativo será aberto.

### Execução via Terminal
```bash
pip install -r requirements.txt
python app_planilha_diaria.py
```

### Gerar Executável (`.exe`) para a Equipe
1. Dê duplo clique em **`GERAR_EXECUTAVEL_EXE.bat`**.
2. Aguarde a compilação via `PyInstaller`. O executável **`LED_Finance_Diario_v2.exe`** será criado na pasta raiz.
3. Para usar em outros computadores, basta copiar o `.exe` junto com o arquivo `config_exclusoes.json`.

---

## 🛠️ Tecnologias Utilizadas

* **Python 3** — Linguagem principal
* **Tkinter / TTK** — Interface gráfica desktop nativa
* **OpenPyXL** — Geração de planilhas Excel com fórmulas, formato Contábil PT-BR e Formatação Condicional
* **PyInstaller** — Empacotamento em executável Windows (`.exe`)

---

## 🗺️ Roadmap — Próximas Atualizações Planejadas

Este projeto está em desenvolvimento ativo e receberá novas melhorias em breve:

- [ ] **Modo de correspondência exata e lista de "Exceções Blindadas"** (para impedir que SKUs específicos sejam capturados por palavras-chave genéricas na desova).
- [ ] **Suporte a processamento em lote** (enviar os relatórios de múltiplas lojas ao mesmo tempo).
- [ ] **Consolidação mensal automática** (aba resumo acumulando Repasse, Líquido, Margem e Markup de todos os dias do mês).
- [ ] **Exportação de relatório visual em PDF** com os indicadores do fechamento diário.
- [ ] **Regra opcional de Rebate** configurável por tabela de campanhas.

---

## 🔒 Segurança e Privacidade

Este aplicativo roda **100% localmente (offline)**. Nenhuma planilha de vendas, pedido ou dado financeiro é enviado para servidores externos. O arquivo `.gitignore` bloqueia automaticamente arquivos `.xlsx`, `.csv`, `.bak`, `.exe` e o histórico local (`historico_execucoes.json`).
