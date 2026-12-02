# Relatório de Gestão de Água

Aplicação Streamlit para importar planilhas Excel, auditar a qualidade dos dados e analisar faturação, cobrança e consumo.

## Executar localmente

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Publicar no Streamlit Community Cloud

1. Envie `app.py`, `auditoria.py`, `requirements.txt` e `README.md` para um repositório GitHub.
2. Aceda a https://share.streamlit.io/
3. Escolha o repositório e indique `app.py` como ficheiro principal.

## Funcionalidades

- Importação de folhas `.xlsx` e `.xls`
- Pré-visualização dos dados
- Auditoria de células vazias, duplicações, formatação, erros visíveis do Excel e coerência financeira
- Análise financeira e de consumo com gráficos
- Relatório narrativo preliminar
- Exportação dos dados e auditoria para Excel/CSV

## Limitações importantes

- Os ficheiros são processados em memória durante a sessão; não há base de dados nem sincronização.
- O sistema não altera a planilha original.
- A inspeção de fórmulas é suportada para `.xlsx`. O openpyxl lê fórmulas e resultados guardados, mas não calcula fórmulas.
- Os nomes das colunas financeiras são sugeridos automaticamente e devem ser confirmados pelo utilizador.
- A coerência financeira básica pode não contemplar descontos, taxas, créditos, ajustes ou regras específicas da empresa.
- O relatório gerado é um diagnóstico preliminar e deve ser validado contra os registos oficiais.
