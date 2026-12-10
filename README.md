# Controle FEFO · CD MI

Abra `index.html` (duplo clique) e solte os 3 CSVs. Nada sai do computador.

- Rastreabilidade `WYMS-EXPORT-DLG0601058W`: o que saiu (só `EXPEDICO`).
- Pesquisa SKU `WYMS-EXPORT-DLG0405283W`: estoque atual.
- Custo médio `CONCILIACAO_VFILIAL`.

## Quebra de FEFO
Saiu validade mais nova, tendo no estoque livre (situação `D`, sem bloqueio, áreas marcadas) palete do mesmo produto que vence antes, não vencido e criado antes do faturamento.

## Arquivos
- `index.html` (tela e CSS), `app.js`: tela e exportação (HTML e CSV).
- `fefo.js`: leitura dos CSVs e regra.
- `teste.mjs`: `node --test teste.mjs`.
