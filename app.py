
import io
import pandas as pd
import streamlit as st
from openpyxl import load_workbook

st.set_page_config(
    page_title="Sistema Inteligente de Auditoria",
    page_icon="📊",
    layout="wide"
)

st.title("📊 Sistema Inteligente de Auditoria de Planilhas")
st.caption("Importação, identificação de dados e diagnóstico automático de ficheiros Excel.")

ficheiro = st.file_uploader(
    "Carregar qualquer planilha Excel (.xlsx)",
    type=["xlsx"]
)


def nomes_unicos(valores):
    nomes = []
    contagem = {}

    for i, valor in enumerate(valores):
        nome = str(valor).strip() if pd.notna(valor) else f"Coluna_{i+1}"
        if not nome or nome.lower() == "nan":
            nome = f"Coluna_{i+1}"

        contagem[nome] = contagem.get(nome, 0) + 1
        if contagem[nome] > 1:
            nome = f"{nome}_{contagem[nome]}"

        nomes.append(nome)

    return nomes


def analisar_planilha(conteudo, aba, linha_cabecalho):
    xls = pd.ExcelFile(io.BytesIO(conteudo))
    bruto = pd.read_excel(
        xls,
        sheet_name=aba,
        header=None
    )

    cabecalhos = bruto.iloc[linha_cabecalho].tolist()
    nomes = nomes_unicos(cabecalhos)

    df = bruto.iloc[linha_cabecalho + 1:].copy()
    df.columns = nomes
    df = df.dropna(how="all").reset_index(drop=True)

    wb = load_workbook(
        io.BytesIO(conteudo),
        data_only=False
    )
    ws = wb[aba]

    formulas = []
    erros_formula = []

    for linha in ws.iter_rows():
        for celula in linha:
            if isinstance(celula.value, str) and celula.value.startswith("="):
                formulas.append({
                    "Célula": celula.coordinate,
                    "Fórmula": celula.value
                })

    wb_valores = load_workbook(
        io.BytesIO(conteudo),
        data_only=True
    )
    ws_valores = wb_valores[aba]

    for linha in ws_valores.iter_rows():
        for celula in linha:
            if isinstance(celula.value, str) and celula.value.startswith("#"):
                erros_formula.append({
                    "Célula": celula.coordinate,
                    "Erro": celula.value
                })

    return df, formulas, erros_formula, bruto


if ficheiro is not None:
    conteudo = ficheiro.getvalue()

    try:
        xls = pd.ExcelFile(io.BytesIO(conteudo))
        aba = st.selectbox("Escolher folha", xls.sheet_names)

        bruto = pd.read_excel(
            io.BytesIO(conteudo),
            sheet_name=aba,
            header=None
        )

        max_linhas = min(len(bruto), 20)

        linha = st.number_input(
            "Número da linha dos cabeçalhos",
            min_value=1,
            max_value=max_linhas,
            value=1
        )

        st.subheader("Pré-visualização original")
        st.dataframe(
            bruto.head(20),
            use_container_width=True
        )

        df, formulas, erros_formula, bruto = analisar_planilha(
            conteudo,
            aba,
            int(linha) - 1
        )

        st.divider()
        st.header("1. Identificação da planilha")

        c1, c2, c3 = st.columns(3)
        c1.metric("Registos", len(df))
        c2.metric("Colunas", len(df.columns))
        c3.metric("Fórmulas encontradas", len(formulas))

        st.write("**Colunas identificadas:**")
        st.write(", ".join(map(str, df.columns)))

        st.header("2. Dados importados")
        st.dataframe(df, use_container_width=True)

        st.header("3. Auditoria inicial")

        duplicados = int(df.duplicated().sum())
        celulas_vazias = int(df.isna().sum().sum())
        linhas_vazias = int(df.isna().all(axis=1).sum())

        a, b, c, d = st.columns(4)
        a.metric("Linhas duplicadas", duplicados)
        b.metric("Células vazias", celulas_vazias)
        c.metric("Linhas totalmente vazias", linhas_vazias)
        d.metric("Erros de fórmula", len(erros_formula))

        st.subheader("Dados em falta por coluna")
        faltas = pd.DataFrame({
            "Coluna": df.columns,
            "Valores em falta": df.isna().sum().values,
            "Percentagem em falta": (
                df.isna().mean().values * 100
            ).round(2)
        })
        st.dataframe(faltas, use_container_width=True)

        st.subheader("Tipos de dados identificados")
        tipos = pd.DataFrame({
            "Coluna": df.columns,
            "Tipo identificado": [
                str(df[col].dtype) for col in df.columns
            ],
            "Valores distintos": [
                df[col].nunique() for col in df.columns
            ]
        })
        st.dataframe(tipos, use_container_width=True)

        st.subheader("Fórmulas encontradas")
        if formulas:
            st.dataframe(
                pd.DataFrame(formulas),
                use_container_width=True
            )
        else:
            st.info("Não foram encontradas fórmulas nesta folha.")

        st.subheader("Erros de fórmula identificados")
        if erros_formula:
            st.dataframe(
                pd.DataFrame(erros_formula),
                use_container_width=True
            )
        else:
            st.success("Não foram encontrados erros de fórmula armazenados.")

        st.header("4. Resumo numérico")
        numericas = df.select_dtypes(include="number").columns.tolist()

        if numericas:
            st.dataframe(
                df[numericas].describe().T,
                use_container_width=True
            )
        else:
            st.info("Não foram identificadas colunas numéricas.")

        st.header("5. Exportar dados importados")
        csv = df.to_csv(index=False).encode("utf-8-sig")

        st.download_button(
            "Descarregar dados identificados (CSV)",
            data=csv,
            file_name="dados_importados.csv",
            mime="text/csv"
        )

        st.caption(
            "Esta é a primeira fase da auditoria. "
            "Os dados originais não são modificados. "
            "As verificações ainda não confirmam a correção "
            "dos cálculos ou das regras contabilísticas."
        )

    except Exception as erro:
        st.error(f"Não foi possível analisar a planilha: {erro}")
    
