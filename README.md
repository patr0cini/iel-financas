# Finanças IEL

Dashboard das finanças da Igreja Evangélica do Livramento (IEL) para 2026 e análise da proposta de orçamento para 2027.

Contém dados financeiros da IEL (receitas, despesas por rubrica, total de gastos com pessoal e saldos das contas), só com totais por rubrica.

## Como abrir

Online: https://patr0cini.github.io/iel-financas/

Ou abrir `index.html` num browser. A página tem os dados embutidos e só precisa de internet para carregar a biblioteca de gráficos (d3).

## Conteúdo

| Pasta / ficheiro | O que é |
|---|---|
| `index.html` | Dashboard em dois separadores: Finanças 2026 e Orçamento 2027 (com o orçamento completo) |
| `dados/iel_mensal.json` | Folhas, transferências, orçamento e saldos mensais de 2024 a novembro de 2026 |
| `dados/iel_tesouraria.json` | Recebimentos e pagamentos de 2026 por rubrica, com o orçamento anual de cada rubrica |
| `dados/iel_extras.json` | Verbas extra aprovadas pela CFP e pelo Presbitério em 2026 |
| `dados/iel_orc2027.json` | Orçamento 2027 por rubrica, versão de 17/12/2026 (só totais) |
| `dados/iel_orc2027_linhas.json` | Orçamento 2027 linha a linha, marcado como fixa, variável ou investimento (salários só pelo total) |
| `dados/iel_orc2027_completo.json` | Orçamento 2027 completo, folha a folha, com preço unitário e quantidade (salários e TSU só pelo total) |
| `dados/iel_orc2027_geral.json` | Folha “Orçamento Geral” do Orçamento 2027 |
| `scripts/` | Scripts Python que extraem os dados dos Excel originais |

## Fontes

- Ficheiros "Recebimentos Selectivos" enviados mensalmente por Martin Müller (CFP), janeiro a novembro de 2026.
- Mapas de Tesouraria enviados pelo IEL - Secretariado (versão de novembro de 2026, cumulativa).
- "Orçamento 2027.xlsx", OneDrive do IEL - Secretariado.

Os Excel originais não estão no repositório, porque incluem remunerações individuais. Os dados aqui guardados usam só totais por rubrica.

## Atualizar

1. Descarregar o novo mapa de tesouraria e o novo ficheiro de recebimentos para uma pasta.
2. Correr os scripts, por exemplo:
   ```
   python3 scripts/build_tesouraria.py "2026_Dezembro_Mapa de Tesouraria.xlsx" dados/iel_tesouraria.json
   python3 scripts/build_data.py <pasta com os Excel> dados/iel_mensal.json
   ```
   O script de tesouraria grava também `dados/iel_tesouraria_extras.json`; renomear para `dados/iel_extras.json`. `build_data.py` procura nomes de ficheiro fixos (de novembro); ajustar os nomes no script para o mês novo.
3. Voltar a gerar o `index.html` com os novos dados, ou pedir ao Claude para o fazer.
