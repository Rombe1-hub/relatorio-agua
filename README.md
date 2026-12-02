# Auditoria Inteligente de Planilhas

Aplicação Streamlit para importar Excel, identificar estrutura e realizar auditorias básicas.

## Executar localmente
1. Instalar Python 3.10 ou superior.
2. Instalar dependências: `pip install -r requirements.txt`
3. Executar: `streamlit run app.py`

## Publicar no Streamlit Community Cloud
1. Colocar `app.py` e `requirements.txt` na raiz do repositório GitHub.
2. No Streamlit Community Cloud, seleccionar o repositório, branch e `app.py`.
3. Fazer commit das alterações para actualizar a aplicação.

## Limitações
- O programa não altera o Excel original.
- Não recalcula fórmulas como o Excel; lê fórmulas e valores calculados guardados.
- A conferência de totais exige que o utilizador indique as colunas que compõem o total.
- Alertas estatísticos e campos vazios devem ser interpretados no contexto da planilha.
