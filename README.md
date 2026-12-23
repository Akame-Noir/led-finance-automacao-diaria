# 📊 LED Finance v3.0 — Automação Diária Multi-Plataforma

Aplicativo desktop desenvolvido em **Python** para automatizar o fechamento financeiro diário de **6 lojas** em **3 marketplaces** (**Shopee**, **Mercado Livre** e **TikTok Shop**) a partir dos relatórios exportados do sistema **Base**.

## ✨ Novidades da v3.0

* **Arquitetura Multi-Perfil (`perfis_lojas.py`):** auto-detecção automática pela coluna `Conta` / `Origem do pedido`:
  * **Shopee — LED TOOLS** & **Shopee — LED CHAIR** (`A–M`, `Líquido = F-G-H`, semáforo `15%/10%`, Rebate com/sem `SOMA`).
  * **Mercado Livre — LED TOOLS** & **Mercado Livre — LED HOME** (`A–N`, `FRETE` + `TX ML`, `TOTAL = E-F-G-H`, `Código de rastreio` automático, `MARKUP` na coluna exata de cada loja).
  * **TikTok Shop — LED TOOLS** & **TikTok Shop — LED HOME** (`A–N`, `Taxas = L+M`, `Afiliados = N`, cálculo automático das taxas padrão `6% + R$6/R$4` ou importação opcional via PROCV por `Numero Pedido MKTP`).
* **Filtro Automático de Status por Plataforma:** descarta `Canceladas` em todas e `Não Pagas` na Shopee e no TikTok mesmo se alguém esquecer o filtro na Base.
* **Desova Blindada (Contém vs. Exato + Exceções Blindadas):** protege SKUs específicos como `CADEIRA--PREMIUM--MESH` contra regras genéricas e permite apontar um `config_exclusoes.json` compartilhado em rede/Drive.
* **Auditoria Preventiva Pré-Fechamento:** alerta automaticamente pedidos com `Custo = R$ 0,00`, `Venda = R$ 0,00`, SKU vazio, duplicidades e `Prejuízo Core`.
* **KPIs Clicáveis & Busca Rápida:** filtre a tabela clicando diretamente nos cartões (*Desova Removida*, *Prejuízo Core*, *Margem < 10%*, *Alertas*).
* **Modo Lote (Batch):** feche Shopee + Mercado Livre + TikTok juntos em um único clique.
* **Aba Automática `Resumo_Mes`:** ao anexar na planilha mensal, gera/atualiza automaticamente o consolidado diário e acumulado do mês com fórmulas nativas e backup `.bak`.

## 🚀 Execução Rápida (Windows)
1. Instale Python 3.9+ (marcando *Add Python to PATH*).
2. Execute `INICIAR_APP.bat` (instala `openpyxl` automaticamente e abre o app).
3. Para distribuir à equipe sem Python: execute `GERAR_EXECUTAVEL_EXE.bat`.
