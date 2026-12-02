import io
import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st

# ==============================================================================
# 1. CONFIGURAÇÃO DA PÁGINA E CSS DE ALTO CONTRASTE TOTAL (SEM CAIXAS ESCURAS)
# ==============================================================================
st.set_page_config(
    page_title="Relatório de Gestão de Água",
    page_icon="💧",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    /* Força esquema de cores claro ao nível do navegador */
    :root, html, body, [data-testid="stAppViewContainer"], .stApp {
        color-scheme: light !important;
        background-color: #F8FAFC !important;
        color: #0F172A !important;
    }

    /* Barra superior (Header) */
    header[data-testid="stHeader"] {
        background-color: #F8FAFC !important;
        border-bottom: 1px solid #E2E8F0 !important;
    }
    header[data-testid="stHeader"] * {
        color: #0F172A !important;
    }

    /* Barra lateral */
    section[data-testid="stSidebar"] {
        background-color: #FFFFFF !important;
        border-right: 1px solid #CBD5E1 !important;
    }
    section[data-testid="stSidebar"] * {
        color: #0F172A !important;
    }

    /* Área de upload de ficheiro (Corrige a caixa preta) */
    [data-testid="stFileUploader"] section,
    [data-testid="stFileUploaderDropzone"] {
        background-color: #F1F5F9 !important;
        border: 2px dashed #0284C7 !important;
        border-radius: 10px !important;
        color: #0F172A !important;
    }
    [data-testid="stFileUploader"] section *,
    [data-testid="stFileUploaderDropzone"] * {
        color: #0F172A !important;
    }
    [data-testid="stFileUploader"] button {
        background-color: #0284C7 !important;
        color: #FFFFFF !important;
        border: none !important;
    }
    [data-testid="stFileUploader"] button * {
        color: #FFFFFF !important;
    }

    /* Caixas de Seleção / Dropdowns (Corrige fundo preto com texto escuro) */
    div[data-baseweb="select"] > div,
    div[data-baseweb="input"] > div,
    div[data-baseweb="base-input"] {
        background-color: #FFFFFF !important;
        border: 1px solid #94A3B8 !important;
        color: #0F172A !important;
    }
    div[data-baseweb="select"] *,
    div[data-baseweb="input"] input {
        color: #0F172A !important;
        -webkit-text-fill-color: #0F172A !important;
    }

    /* Menu suspenso aberto (Popover / Listbox) */
    div[data-baseweb="popover"],
    div[data-baseweb="popover"] > div,
    ul[role="listbox"],
    ul[role="listbox"] li,
    div[role="option"] {
        background-color: #FFFFFF !important;
        color: #0F172A !important;
    }
    ul[role="listbox"] li:hover,
    div[role="option"]:hover,
    div[role="option"][aria-selected="true"] {
        background-color: #E0F2FE !important;
        color: #0369A1 !important;
    }

    /* Alertas (st.warning, st.info, st.success) - Corrige caixa escura */
    div[data-testid="stAlert"],
    div[data-baseweb="notification"] {
        background-color: #EFF6FF !important;
        border: 1px solid #93C5FD !important;
        border-left: 5px solid #0284C7 !important;
        color: #0F172A !important;
    }
    div[data-testid="stAlert"] *,
    div[data-baseweb="notification"] * {
        color: #0F172A !important;
    }

    /* Tabelas e DataFrames */
    [data-testid="stDataFrame"],
    [data-testid="stTable"] {
        background-color: #FFFFFF !important;
        border: 1px solid #CBD5E1 !important;
        border-radius: 8px !important;
    }

    /* Cartões de KPI (Métricas) */
    div[data-testid="stMetric"] {
        background-color: #FFFFFF !important;
        border: 1px solid #CBD5E1 !important;
        border-left: 5px solid #0284C7 !important;
        padding: 16px !important;
        border-radius: 10px !important;
        box-shadow: 0 2px 4px rgba(15, 23, 42, 0.05) !important;
    }
    div[data-testid="stMetric"] label,
    div[data-testid="stMetric"] label * {
        color: #475569 !important;
        font-weight: 600 !important;
    }
    div[data-testid="stMetric"] div[data-testid="stMetricValue"],
    div[data-testid="stMetric"] div[data-testid="stMetricValue"] * {
        color: #0F172A !important;
        font-weight: 700 !important;
    }

    /* Botões principais */
    .stButton > button, .stDownloadButton > button {
        background-color: #0284C7 !important;
        color: #FFFFFF !important;
        border: none !important;
        border-radius: 8px !important;
        font-weight: 600 !important;
        padding: 0.5rem 1rem !important;
    }
    .stButton > button:hover, .stDownloadButton > button:hover {
        background-color: #0369A1 !important;
    }
    .stButton > button *, .stDownloadButton > button * {
        color: #FFFFFF !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# 2. MOTOR DE LEITURA E AUDITORIA DO MODELO DA PLANILHA
# ==============================================================================
@st.cache_data
def processar_planilha(file_bytes, nome_aba=None):
    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    aba_alvo = nome_aba if nome_aba in xls.sheet_names else xls.sheet_names[0]
    df_raw = pd.read_excel(xls, sheet_name=aba_alvo, header=None)

    start_row = 4
    for idx, row in df_raw.iterrows():
        valores_linha = [str(x).strip().lower() for x in row.values if pd.notna(x)]
        if "l. anterior" in valores_linha or "consumo" in valores_linha:
            start_row = idx + 1
            break

    df = df_raw.iloc[start_row:].copy()

    mapa_colunas = {
        0: "Rua",
        1: "ID",
        2: "Codigo",
        3: "Nome",
        4: "BI",
        5: "Contacto",
        6: "Data_Ligacao",
        7: "L_Anterior",
        8: "L_Actual",
        9: "Consumo_Planilha",
        10: "Valor",
        11: "Divida",
        12: "T_Pagar_Planilha",
        13: "Observacao",
        18: "Estado",
    }

    for col_idx in mapa_colunas:
        if col_idx not in df.columns:
            df[col_idx] = np.nan

    df = df[list(mapa_colunas.keys())].rename(columns=mapa_colunas)

    df["Rua"] = df["Rua"].replace(r"^\s*$", np.nan, regex=True)
    df["Rua"] = df["Rua"].ffill().fillna("Não Definida")

    df["ID_num"] = pd.to_numeric(df["ID"], errors="coerce")
    df = df[
        df["ID_num"].notna()
        & (df["Nome"].astype(str).str.strip().str.upper() != "TOTAL")
    ].copy()
    df["ID"] = df["ID_num"].astype(int)
    df.drop(columns=["ID_num"], inplace=True)

    for col in ["Rua", "Codigo", "Nome", "BI", "Observacao", "Estado"]:
        df[col] = df[col].fillna("").astype(str).str.strip()

    df["Contacto"] = (
        df["Contacto"]
        .fillna("")
        .astype(str)
        .str.replace(r"\.0$", "", regex=True)
        .str.strip()
    )
    df["Estado"] = df["Estado"].replace("", "não informado").str.lower()
    df["Status_Pagamento"] = np.where(
        df["Observacao"].str.lower() == "pago", "Pago", "Não Pago"
    )

    colunas_numericas = [
        "L_Anterior",
        "L_Actual",
        "Consumo_Planilha",
        "Valor",
        "Divida",
        "T_Pagar_Planilha",
    ]
    for col in colunas_numericas:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    df["Consumo_Calculado"] = df["L_Actual"] - df["L_Anterior"]
    df["T_Pagar_Calculado"] = df["Valor"].fillna(0) + df["Divida"].fillna(0)
    df["Diferenca_T_Pagar"] = df["T_Pagar_Planilha"].fillna(0) - df["T_Pagar_Calculado"]

    return df.reset_index(drop=True), xls.sheet_names, aba_alvo


def gerar_auditoria(df):
    erros = []

    for _, row in df.iterrows():
        motivos = []

        if pd.isna(row["L_Actual"]) or pd.isna(row["L_Anterior"]):
            motivos.append("Leitura em falta (Anterior ou Actual vazia)")

        if (pd.notna(row["Consumo_Planilha"]) and row["Consumo_Planilha"] < 0) or (
            pd.notna(row["Consumo_Calculado"]) and row["Consumo_Calculado"] < 0
        ):
            motivos.append("Consumo negativo (L. Actual menor que L. Anterior)")

        if (
            pd.notna(row["Consumo_Planilha"])
            and pd.notna(row["Consumo_Calculado"])
            and abs(row["Consumo_Planilha"] - row["Consumo_Calculado"]) > 0.01
        ):
            motivos.append(
                f"Consumo divergente (Planilha: {row['Consumo_Planilha']:.0f} vs Real: {row['Consumo_Calculado']:.0f})"
            )

        if abs(row["Diferenca_T_Pagar"]) > 1:
            motivos.append(
                f"Total a Pagar divergente (Planilha: {row['T_Pagar_Planilha']:.0f} MZN vs Soma: {row['T_Pagar_Calculado']:.0f} MZN)"
            )

        if row["Estado"] == "activo" and row["Consumo_Planilha"] == 0:
            motivos.append("Cliente activo com consumo 0 m³")

        if motivos:
            erros.append(
                {
                    "ID": row["ID"],
                    "Código": row["Codigo"],
                    "Rua": row["Rua"],
                    "Nome": row["Nome"],
                    "L. Anterior": row["L_Anterior"],
                    "L. Actual": row["L_Actual"],
                    "Consumo": row["Consumo_Planilha"],
                    "Valor (MZN)": row["Valor"],
                    "Dívida (MZN)": row["Divida"],
                    "T. Pagar (MZN)": row["T_Pagar_Planilha"],
                    "Estado": row["Estado"],
                    "Inconsistências Detectadas": " | ".join(motivos),
                }
            )

    return pd.DataFrame(erros)


def formatar_mzn(valor):
    return f"{valor:,.2f} MZN".replace(",", "X").replace(".", ",").replace("X", ".")


# ==============================================================================
# 3. BARRA LATERAL E NAVEGAÇÃO
# ==============================================================================
with st.sidebar:
    st.markdown("## 💧 Gestão de Água")
    st.caption("Analisar · Controlar · Melhorar")
    st.markdown("---")

    arquivo_carregado = st.file_uploader(
        "Carregar planilha Excel (.xlsx)",
        type=["xlsx", "xls"],
        help="Carregue o mapa mensal no formato padrão (ex: Relatorio de Julho.xlsx)",
    )

    pagina = st.radio(
        "NAVEGAÇÃO",
        [
            "Painel inicial",
            "Importação Excel",
            "Auditoria",
            "Análise financeira",
            "Análise de consumo",
            "Relatório detalhado",
            "Exportação",
        ],
    )

    st.markdown("---")
    if arquivo_carregado is not None:
        st.success(f"Ficheiro activo:\n**{arquivo_carregado.name}**")
    else:
        st.info("Aguardando ficheiro Excel...")
    st.caption("Versão 2.1.0 · Visibilidade Total")


# ==============================================================================
# 4. CABEÇALHO PRINCIPAL
# ==============================================================================
st.title("💧 Relatório de Gestão de Água")
st.markdown("**Sistema de auditoria, análise de faturação, consumo e cobrança**")
st.markdown("---")

if arquivo_carregado is None:
    st.warning(
        "👈 Por favor, carregue a planilha Excel (ex: `Relatorio de Julho.xlsx`) na barra lateral esquerda para iniciar a análise."
    )
    st.stop()

file_bytes = arquivo_carregado.getvalue()
df, abas, aba_activa = processar_planilha(file_bytes)
df_auditoria = gerar_auditoria(df)

with st.sidebar:
    st.markdown("### 🔎 Filtro Rápido")
    ruas_disponiveis = ["Todas as Ruas"] + sorted(df["Rua"].unique().tolist())
    rua_selecionada = st.selectbox("Filtrar por Rua / Zona:", ruas_disponiveis)

if rua_selecionada != "Todas as Ruas":
    df_view = df[df["Rua"] == rua_selecionada].copy()
    df_aud_view = (
        df_auditoria[df_auditoria["Rua"] == rua_selecionada].copy()
        if not df_auditoria.empty
        else df_auditoria
    )
else:
    df_view = df.copy()
    df_aud_view = df_auditoria.copy()


# ==============================================================================
# 5. PÁGINAS DO SISTEMA
# ==============================================================================

if pagina == "Painel inicial":
    st.subheader(f"📊 Resumo Executivo ({rua_selecionada})")

    total_clientes = len(df_view)
    clientes_activos = (df_view["Estado"] == "activo").sum()
    consumo_total = df_view[df_view["Consumo_Planilha"] > 0]["Consumo_Planilha"].sum()
    valor_faturado = df_view["Valor"].sum()
    divida_acumulada = df_view["Divida"].sum()
    total_geral = df_view["T_Pagar_Planilha"].sum()
    total_pago = df_view[df_view["Status_Pagamento"] == "Pago"]["T_Pagar_Planilha"].sum()
    taxa_cobranca = (total_pago / total_geral * 100) if total_geral > 0 else 0

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total de Clientes", f"{total_clientes}", f"{clientes_activos} activos")
    c2.metric("Consumo Facturado", f"{consumo_total:,.0f} m³".replace(",", "."))
    c3.metric("Facturação do Mês", formatar_mzn(valor_faturado))
    c4.metric("Dívida Anterior", formatar_mzn(divida_acumulada))

    st.markdown("")
    c5, c6, c7, c8 = st.columns(4)
    c5.metric("Total a Cobrar (Geral)", formatar_mzn(total_geral))
    c6.metric("Total Arrecadado (Pago)", formatar_mzn(total_pago))
    c7.metric("Taxa de Cobrança", f"{taxa_cobranca:.1f}%")
    c8.metric("Alertas de Auditoria", f"{len(df_aud_view)} registos")

    st.markdown("### 📈 Top 10 Ruas por Facturação (MZN)")
    resumo_ruas = (
        df_view.groupby("Rua", as_index=False)
        .agg(
            Clientes=("ID", "count"),
            Consumo_m3=("Consumo_Planilha", lambda x: x[x > 0].sum()),
            Faturacao_MZN=("Valor", "sum"),
            Divida_MZN=("Divida", "sum"),
            Total_Pagar_MZN=("T_Pagar_Planilha", "sum"),
        )
        .sort_values(by="Total_Pagar_MZN", ascending=False)
    )

    fig = px.bar(
        resumo_ruas.head(10),
        x="Rua",
        y=["Faturacao_MZN", "Divida_MZN"],
        title="Facturação Mensal vs. Dívida Acumulada por Rua",
        labels={"value": "Valor (MZN)", "variable": "Componente", "Rua": "Rua"},
        barmode="group",
        color_discrete_sequence=["#0284C7", "#F59E0B"],
    )
    fig.update_layout(
        plot_bgcolor="#FFFFFF",
        paper_bgcolor="#FFFFFF",
        font=dict(color="#0F172A"),
    )
    st.plotly_chart(fig, use_container_width=True)


elif pagina == "Importação Excel":
    st.subheader("📥 Estrutura e Pré-visualização dos Dados Importados")
    st.info(
        f"Aba lida: **{aba_activa}** | Total de clientes válidos extraídos: **{len(df)}** | Ruas identificadas: **{df['Rua'].nunique()}**"
    )

    st.markdown("**Pré-visualização da base limpa e estruturada:**")
    st.dataframe(df_view, use_container_width=True, height=500)


elif pagina == "Auditoria":
    st.subheader("🔍 Auditoria de Inconsistências e Erros de Lançamento")

    if df_aud_view.empty:
        st.success("✅ Nenhuma inconsistência encontrada nesta selecção!")
    else:
        st.warning(
            f"Foram encontrados **{len(df_aud_view)} registos** que requerem verificação técnica ou contabilística."
        )

        tipos_erro = [
            "Todos",
            "Leitura em falta",
            "Consumo negativo",
            "Total a Pagar divergente",
            "Consumo divergente",
            "consumo 0 m³",
        ]
        filtro_erro = st.selectbox("Filtrar por tipo de ocorrência:", tipos_erro)

        df_aud_filtrado = df_aud_view.copy()
        if filtro_erro != "Todos":
            df_aud_filtrado = df_aud_filtrado[
                df_aud_filtrado["Inconsistências Detectadas"].str.contains(
                    filtro_erro, case=False, na=False
                )
            ]

        st.dataframe(df_aud_filtrado, use_container_width=True, height=500)


elif pagina == "Análise financeira":
    st.subheader("💰 Análise Financeira e Cobrança por Rua")

    fin_ruas = (
        df_view.groupby("Rua", as_index=False)
        .agg(
            Total_Clientes=("ID", "count"),
            Pagos=("Status_Pagamento", lambda x: (x == "Pago").sum()),
            Nao_Pagos=("Status_Pagamento", lambda x: (x != "Pago").sum()),
            Valor_Mes=("Valor", "sum"),
            Divida_Anterior=("Divida", "sum"),
            Total_Pagar=("T_Pagar_Planilha", "sum"),
        )
        .sort_values(by="Total_Pagar", ascending=False)
    )

    arrecadado_rua = (
        df_view[df_view["Status_Pagamento"] == "Pago"]
        .groupby("Rua")["T_Pagar_Planilha"]
        .sum()
        .reset_index()
        .rename(columns={"T_Pagar_Planilha": "Arrecadado_MZN"})
    )

    fin_ruas = fin_ruas.merge(arrecadado_rua, on="Rua", how="left")
    fin_ruas["Arrecadado_MZN"] = fin_ruas["Arrecadado_MZN"].fillna(0)
    fin_ruas["Taxa_Cobranca_%"] = np.where(
        fin_ruas["Total_Pagar"] > 0,
        (fin_ruas["Arrecadado_MZN"] / fin_ruas["Total_Pagar"]) * 100,
        0,
    ).round(1)

    st.dataframe(fin_ruas, use_container_width=True, height=450)

    st.markdown("### 🚨 Maiores Devedores (Top 15)")
    top_devedores = (
        df_view[df_view["Status_Pagamento"] != "Pago"]
        .sort_values(by="T_Pagar_Planilha", ascending=False)[
            ["ID", "Codigo", "Rua", "Nome", "Contacto", "Valor", "Divida", "T_Pagar_Planilha"]
        ]
        .head(15)
    )
    st.dataframe(top_devedores, use_container_width=True)


elif pagina == "Análise de consumo":
    st.subheader("🚰 Análise de Consumo de Água (m³)")

    df_consumo_valido = df_view[df_view["Consumo_Planilha"] >= 0].copy()

    c1, c2, c3 = st.columns(3)
    c1.metric("Consumo Médio por Cliente", f"{df_consumo_valido['Consumo_Planilha'].mean():.1f} m³")
    c2.metric("Consumo Máximo Registado", f"{df_consumo_valido['Consumo_Planilha'].max():.0f} m³")
    c3.metric(
        "Clientes na Taxa Mínima (≤ 5 m³)",
        f"{(df_consumo_valido['Consumo_Planilha'] <= 5).sum()}",
    )

    cons_ruas = (
        df_consumo_valido.groupby("Rua", as_index=False)
        .agg(
            Clientes=("ID", "count"),
            Consumo_Total_m3=("Consumo_Planilha", "sum"),
            Media_m3=("Consumo_Planilha", "mean"),
        )
        .sort_values(by="Consumo_Total_m3", ascending=False)
    )
    cons_ruas["Media_m3"] = cons_ruas["Media_m3"].round(1)

    fig_cons = px.bar(
        cons_ruas.head(15),
        x="Rua",
        y="Consumo_Total_m3",
        title="Top 15 Ruas por Volume de Consumo (m³)",
        color_discrete_sequence=["#0284C7"],
    )
    fig_cons.update_layout(
        plot_bgcolor="#FFFFFF",
        paper_bgcolor="#FFFFFF",
        font=dict(color="#0F172A"),
    )
    st.plotly_chart(fig_cons, use_container_width=True)

    st.markdown("### 🏆 Maiores Consumidores Individuais (Top 15)")
    top_cons = df_consumo_valido.sort_values(by="Consumo_Planilha", ascending=False)[
        ["ID", "Codigo", "Rua", "Nome", "L_Anterior", "L_Actual", "Consumo_Planilha", "Valor"]
    ].head(15)
    st.dataframe(top_cons, use_container_width=True)


elif pagina == "Relatório detalhado":
    st.subheader("📋 Consulta Individual e Detalhada de Clientes")

    busca = st.text_input("Pesquisar por Nome, Código (ex: AS-01) ou Contacto:")
    estado_filtro = st.multiselect(
        "Filtrar por Estado:",
        options=df_view["Estado"].unique().tolist(),
        default=df_view["Estado"].unique().tolist(),
    )

    df_det = df_view[df_view["Estado"].isin(estado_filtro)].copy()
    if busca:
        termo = busca.strip().lower()
        df_det = df_det[
            df_det["Nome"].str.lower().str.contains(termo, na=False)
            | df_det["Codigo"].str.lower().str.contains(termo, na=False)
            | df_det["Contacto"].str.contains(termo, na=False)
        ]

    st.write(f"A mostrar **{len(df_det)}** clientes:")
    st.dataframe(df_det, use_container_width=True, height=520)


elif pagina == "Exportação":
    st.subheader("📤 Exportação de Resultados")
    st.write("Descarregue a base de dados limpa e o relatório completo de auditoria.")

    buffer_excel = io.BytesIO()
    with pd.ExcelWriter(buffer_excel, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Base_Limpa", index=False)
        resumo_export = df.groupby("Rua", as_index=False).agg(
            Clientes=("ID", "count"),
            Consumo_m3=("Consumo_Planilha", lambda x: x[x > 0].sum()),
            Valor_MZN=("Valor", "sum"),
            Divida_MZN=("Divida", "sum"),
            Total_Pagar_MZN=("T_Pagar_Planilha", "sum"),
        )
        resumo_export.to_excel(writer, sheet_name="Resumo_por_Rua", index=False)
        if not df_auditoria.empty:
            df_auditoria.to_excel(writer, sheet_name="Auditoria_Erros", index=False)

    col1, col2 = st.columns(2)
    with col1:
        st.download_button(
            label="📊 Descarregar Relatório Completo (.xlsx)",
            data=buffer_excel.getvalue(),
            file_name="Relatorio_Agua_Auditado.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    with col2:
        csv_auditoria = df_auditoria.to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            label="📄 Descarregar Apenas Erros de Auditoria (.csv)",
            data=csv_auditoria,
            file_name="Auditoria_Inconsistencias.csv",
            mime="text/csv",
        )
