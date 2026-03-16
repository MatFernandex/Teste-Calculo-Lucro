# Radar Product Ads

Sistema web para analisar a planilha `Relatorio_campanhas` usando as regras do documento `saass product ads`.

## O que o sistema faz

- Lê a aba `Relatório de campanha`.
- Consolida métricas por campanha nas janelas de 7, 15 e 30 dias.
- Aplica regras de decisão baseadas no documento fornecido.
- Classifica cada campanha como `Bom`, `Atenção` ou `Ruim`.
- Sugere ações como aumentar ou reduzir ROAS, pausar campanha, revisar criativos ou aumentar orçamento.

## Como rodar

```bash
npm.cmd install
npm.cmd start
```

Depois abra `http://localhost:3000`.

## Observações

- A aplicação já usa a planilha existente na raiz do projeto como fonte padrão.
- Você também pode enviar outra planilha `.xlsx` pela interface.
- Como o relatório disponível cobre 31 dias, a comparação de 90 dias citada no documento não é calculada automaticamente nesta versão.