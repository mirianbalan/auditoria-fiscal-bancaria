
# Auditoria Fiscal Bancária — Município de Piên/PR (v3)

**Novidades:**
- Validação **completa** de CPF/CNPJ (dígitos verificadores).
- Relatório **DOCX** com **gráfico de barras** dos principais indicadores.
- Exportação para **Excel** (xlsx) com abas: `Resumo`, `Nao_Conciliadas`, `Duplicidades`, `PIX_Incomuns`, `Taxas_Juros_Competencia`, `Receita_vs_Extrato`.

## Como usar no GitHub Actions
- Faça upload dos arquivos do ZIP.
- Rode o workflow em **Actions**.
- Baixe o `.exe` em **Artifacts`.

## Executando no aplicativo
- Informe IBGE (7 dígitos) e selecione os CSVs.
- Clique em **Rodar Auditoria**.
- Para exportar: **Arquivo → Exportar Excel/DOCX**.
