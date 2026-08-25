# Limpeza e Estruturação de Dados — Estudo Cosmético (simulado)

Projeto pessoal em Python para praticar as etapas centrais de tratamento
de dados de um estudo clínico: limpeza, padronização, sinalização de
inconsistências e geração de indicadores, com exportação para Excel.

## Contexto

Este projeto simula uma base bruta de um estudo fictício de eficácia de
hidratante facial — com os tipos de sujeira mais comuns em dados reais de
pesquisa: valores ausentes, formatos de data inconsistentes, categorias
digitadas de formas diferentes, registros duplicados e outliers.

O objetivo foi praticar, na prática, o processo descrito como "Data
Cleaning" e "sinalização de inconsistências" em vagas de Análise de
Dados Clínicos.

## O que o script faz

1. **Padroniza categorias** — unifica variações como "oleosa", "OLEOSA",
   "Oleosa" em um único formato consistente.
2. **Padroniza datas** — unifica formatos mistos (`15/03/2026` e
   `2026-03-16`) em um formato único.
3. **Remove duplicatas exatas** — identificadas quando todos os campos
   (exceto o ID do participante) são idênticos.
4. **Sinaliza valores ausentes** — em vez de preencher automaticamente
   (o que distorceria a análise), marca os registros afetados numa
   coluna própria, para decisão humana sobre o tratamento adequado.
5. **Sinaliza outliers** — valores fisiologicamente implausíveis (ex: um
   "150" onde o esperado seria algo entre 15 e 80) são marcados para
   revisão, não corrigidos silenciosamente.
6. **Calcula um indicador central do estudo** — variação de hidratação
   antes/depois, por participante.
7. **Gera um resumo agregado por tipo de pele** — média e desvio padrão
   da variação, excluindo os outliers sinalizados.
8. **Exporta tudo para Excel** (`.xlsx`) em duas abas, com cabeçalho em
   negrito e largura de coluna ajustada automaticamente.

## Decisão importante de design

O script **nunca corrige ou remove dados automaticamente** quando há
ambiguidade (valor ausente, outlier) — apenas sinaliza. Isso reflete uma
prática real de qualidade de dados: decisões sobre descartar ou não um
registro suspeito devem ser tomadas por uma pessoa com contexto do
estudo, não por uma regra automática que pode esconder um erro real de
coleta.

## Como rodar

```bash
pip install pandas openpyxl
python limpar_dados.py
```

Saída no terminal:
```
Linhas carregadas: 15
Duplicatas removidas: 1
Registros com pelo menos um dado ausente (sinalizados, não removidos): 3
Outliers sinalizados em 'hidratacao_antes': 1

Arquivo Excel gerado em: output/estudo_hidratante_limpo.xlsx
```

E o arquivo `output/estudo_hidratante_limpo.xlsx` é gerado com as abas
`Dados_Limpos` e `Resumo_Por_Tipo_Pele`.

## Possíveis evoluções

- [ ] Validação com biblioteca dedicada (ex: `pandera`) para regras de
      qualidade mais formais
- [ ] Gráficos de distribuição por grupo (matplotlib)
- [ ] Versão em R do mesmo pipeline, para comparação de abordagens

## Stack

Python · pandas · openpyxl
