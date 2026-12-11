# Controle FEFO · CD MI

Site: https://controladoria-cds.github.io/controle-fefo/ (ou abra `index.html`). Solte os 3 relatórios (CSV ou .xlsx); nada sai do computador.

- Rastreabilidade `WYMS-EXPORT-DLG0601058W`: o que saiu (só `EXPEDICO`).
- Pesquisa SKU `WYMS-EXPORT-DLG0405283W`: estoque atual.
- Custo médio `CONCILIACAO_VFILIAL`.

## Quebra de FEFO
Saiu validade mais nova, tendo no estoque livre (situação `D`, sem bloqueio, áreas marcadas) palete do mesmo produto que vence antes, não vencido e criado antes do faturamento.

## Arquivos
- `logos.js`: logos Seara e Controladoria CDs (data URI, de `../boletim-cds/imagens`).
- `index.html` (tela e CSS), `app.js`: tela, exportação (HTML e CSV) e filtros (`fefo-filtros`) e histórico de até 5 dias (`fefo-historico`, página inteira do dia em HTML comprimido, abas no topo) salvos no navegador (localStorage).
- `fefo.js`: leitura dos CSVs e regra.
- `xlsx.js`: converte .xlsx no formato dos CSVs.
- `teste.mjs`: `node --test teste.mjs`.
