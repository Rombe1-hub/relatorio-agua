from auditoria import auditar_planilha
import io
import pandas as pd
import streamlit as st

# =========================================================
# CONFIGURAÇÃO GERAL
# =========================================================

st.set_page_config(
    page_title="Gestão de Água",
    page_icon="💧",
    layout="wide",
    initial_sidebar_state="expanded",
)

# =========================================================
# ESTILO MODERNO
# =========================================================

st.markdown("""
<style>
    .stApp {
        background-color: #f4f7fc;
    }

    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, #08264e 0%, #061a38 100%);
    }

    [data-testid="stSidebar"] * {
        color: #ffffff !important;
    }

    .brand {
        font-size: 27px;
        font-weight: 800;
        color: #ffffff;
        padding: 10px 0 0 0;
    }

    .brand-sub {
        color: #b9d7ff;
        font-size: 12px;
        margin-bottom: 25px;
    }

    .main-header {
        background: linear-gradient(110deg, #0b3c78, #0878df);
        padding: 28px;
        border-radius: 18px;
        color: white;
        margin-bottom: 25px;
    }

    .main-header h1 {
        color: white;
        font-size: 30px;
        margin: 0;
    }

    .main-header p {
        color: #dceeff;
        margin: 8px 0 0 0;
        font-size: 15px;
    }

    .metric-card {
        background: white;
        border: 1px solid #e2eaf5;
        border-radius: 16px;
        padding: 20px;
        box-shadow: 0 4px 15px rgba(20, 60, 110, 0.05);
        min-height: 115px;
    }

    .metric-label {
        color: #65758b;
        font-size: 13px;
        margin-bottom: 8px;
    }

    .metric-value {
        color: #0b2c55;
        font-size: 27px;
        font-weight: 800;
    }

    .section-title {
        color: #12345b;
        font-size: 21px;
        font-weight: 750;
        margin: 12px 0 16px 0;
    }

    .info-card {
        background: white;
        border: 1px solid #e2eaf5;
        border-radius: 16px;
        padding: 22px;
        margin-bottom: 15px;
    }

    .info-card h3 {
        color: #12345b;
        margin-top: 0;
    }

    .info-card p {
        color: #65758b;
        font-size: 14px;
    }

    div[data-testid="stMetric"] {
        background: white;
        border: 1px solid #e2eaf5;
        padding: 15px;
        border-radius: 14px;
    }

    .stButton button {
        border-radius: 10px;
        font-weight: 600;
    }

    footer {
        visibility: hidden;
    }
</style>
""", unsafe_allow_html=True)

# =========================================================
# ESTADO DA APLICAÇÃO
# =========================================================

if "dados" not in st.session_state:
    st.session_state.dados = None

if "nome_ficheiro" not in st.session_state:
    st.session_state.nome_ficheiro = ""
if "ficheiro_bytes" not in st.session_state:
    st.session_state.ficheiro_bytes = None

if "folha" not in st.session_state:
    st.session_state.folha = None

if "problemas_auditoria" not in st.session_state:
    st.session_state.problemas_auditoria = None
# =========================================================
# MENU LATERAL
# =========================================================

with st.sidebar:
    st.markdown('<div class="brand">💧 Gestão de Água</div>',
                unsafe_allow_html=True)

    st.markdown(
        '<div class="brand-sub">Analisar · Controlar · Melhorar</div>',
        unsafe_allow_html=True
    )

    pagina = st.radio(
        "NAVEGAÇÃO",
        [
            "Início",
            "Importação",
            "Auditoria",
            "Análise Financeira",
            "Análise de Consumo",
            "Relatórios",
            "Exportação",
            "Configurações",
        ],
        index=0,
    )

    st.markdown("---")

    if st.session_state.dados is not None:
        st.success("Planilha carregada")
    else:
        st.info("Aguardando planilha")

    st.caption("Sistema de Gestão de Água")
    st.caption("Versão 1.0.0")

# =========================================================
# CABEÇALHO
# =========================================================

st.markdown("""
<div class="main-header">
    <h1>💧 Relatório de Gestão de Água</h1>
    <p>Análise de Faturas, Consumo e Cobrança</p>
</div>
""", unsafe_allow_html=True)

# =========================================================
# PÁGINA: INÍCIO
# =========================================================

if pagina == "Início":

    st.markdown(
        '<div class="section-title">Painel de Gestão</div>',
        unsafe_allow_html=True
    )

    if st.session_state.dados is None:

        st.markdown("""
        <div class="info-card">
            <h3>Bem-vindo ao sistema</h3>
            <p>
                Carregue uma planilha Excel para começar a analisar
                os dados de faturação, consumo e cobrança.
            </p>
        </div>
        """, unsafe_allow_html=True)

        if st.button("📂 Importar planilha Excel", type="primary"):
            st.session_state.pagina_importacao = True
            st.info("Selecione Importação no menu lateral.")

        st.markdown("### Módulos do sistema")

        col1, col2, col3 = st.columns(3)

        with col1:
            st.markdown("""
            <div class="info-card">
                <h3>📥 Importação</h3>
                <p>Carregar e visualizar planilhas Excel.</p>
            </div>
            """, unsafe_allow_html=True)

        with col2:
            st.markdown("""
            <div class="info-card">
                <h3>🔍 Auditoria</h3>
                <p>Identificar erros e inconsistências.</p>
            </div>
            """, unsafe_allow_html=True)

        with col3:
            st.markdown("""
            <div class="info-card">
                <h3>📊 Relatórios</h3>
                <p>Produzir análises detalhadas e gráficos.</p>
            </div>
            """, unsafe_allow_html=True)

    else:

        df = st.session_state.dados

        total_registos = len(df)
        total_colunas = len(df.columns)
        celulas_em_falta = int(df.isna().sum().sum())
        duplicados = int(df.duplicated().sum())

        col1, col2, col3, col4 = st.columns(4)

        with col1:
            st.metric("Registos", f"{total_registos:,}".replace(",", " "))

        with col2:
            st.metric("Colunas", total_colunas)

        with col3:
            st.metric(
                "Dados em falta",
                f"{celulas_em_falta:,}".replace(",", " ")
            )

        with col4:
            st.metric(
                "Registos duplicados",
                f"{duplicados:,}".replace(",", " ")
            )

        st.markdown("### Visão geral da planilha")

        col1, col2 = st.columns([2, 1])

        with col1:
            st.markdown('<div class="info-card">', unsafe_allow_html=True)
            st.subheader("Estrutura dos dados")
            st.dataframe(df.head(10), use_container_width=True)
            st.markdown("</div>", unsafe_allow_html=True)

        with col2:
            st.markdown('<div class="info-card">', unsafe_allow_html=True)
            st.subheader("Qualidade dos dados")

            st.write(f"Registos analisados: **{total_registos}**")
            st.write(f"Dados em falta: **{celulas_em_falta}**")
            st.write(f"Duplicações: **{duplicados}**")

            st.markdown("</div>", unsafe_allow_html=True)

# =========================================================
# PÁGINA: IMPORTAÇÃO
# =========================================================

elif pagina == "Importação":

    st.markdown(
        '<div class="section-title">Importar Planilha Excel</div>',
        unsafe_allow_html=True
    )

    st.markdown("""
    <div class="info-card">
        <h3>📂 Carregar ficheiro</h3>
        <p>
            Selecione uma planilha Excel para iniciar a análise.
            Os dados originais não serão alterados.
        </p>
    </div>
    """, unsafe_allow_html=True)

    ficheiro = st.file_uploader(
        "Selecionar ficheiro Excel",
        type=["xlsx", "xls"],
        help="Formatos aceites: .xlsx e .xls"
    )

    if ficheiro is not None:

        try:
            conteudo = io.BytesIO(ficheiro.getvalue())
            excel = pd.ExcelFile(conteudo)

            st.success(f"Ficheiro recebido: {ficheiro.name}")

            folha = st.selectbox(
                "Escolher folha de cálculo",
                excel.sheet_names
            )

            if st.button("Carregar dados", type="primary"):

                conteudo.seek(0)

                df = pd.read_excel(
                    conteudo,
                    sheet_name=folha
                )

                st.session_state.dados = df
                st.session_state.nome_ficheiro = ficheiro.name

                st.success("Planilha carregada com sucesso!")

                st.rerun()

        except Exception as erro:
            st.error(
                "Não foi possível ler o ficheiro. "
                "Verifique se é uma planilha Excel válida."
            )
            st.caption(str(erro))

    if st.session_state.dados is not None:

        st.markdown("### Dados atualmente carregados")

        st.write(
            f"Ficheiro: **{st.session_state.nome_ficheiro}**"
        )

        st.dataframe(
            st.session_state.dados.head(20),
            use_container_width=True
        )
st.session_state.ficheiro_bytes = ficheiro.getvalue()
st.session_state.folha = folha
st.session_state.problemas_auditoria = None
# =========================================================
# OUTRAS PÁGINAS - ESTRUTURA INICIAL
# =========================================================


elif pagina == "Auditoria":

    st.markdown("## 🔍 Auditoria de Planilhas Excel")

    if st.session_state.dados is None:
        st.warning("Primeiro importe uma planilha Excel.")

    else:
        st.markdown(
            "Verificação da qualidade, integridade e "
            "consistência dos dados."
        )

        if st.button("🔎 Executar auditoria", type="primary"):

            nome = st.session_state.nome_ficheiro.lower()

            extensao = (
                ".xls" if nome.endswith(".xls")
                and not nome.endswith(".xlsx")
                else ".xlsx"
            )

            st.session_state.problemas_auditoria = (
                auditar_planilha(
                    st.session_state.dados,
                    st.session_state.ficheiro_bytes,
                    st.session_state.folha,
                    extensao
                )
            )

        resultado = st.session_state.problemas_auditoria

        if resultado is not None:

            if resultado.empty:
                st.success("Não foram identificados problemas "
                           "pelas verificações disponíveis.")

            else:
                total = len(resultado)

                altas = int(
                    (resultado["Gravidade"] == "Alta").sum()
                )

                medias = int(
                    (resultado["Gravidade"] == "Média").sum()
                )

                baixas = int(
                    (resultado["Gravidade"] == "Baixa").sum()
                )

                c1, c2, c3, c4 = st.columns(4)

                c1.metric("Problemas", total)
                c2.metric("Gravidade alta", altas)
                c3.metric("Gravidade média", medias)
                c4.metric("Gravidade baixa", baixas)

                st.markdown("### Problemas identificados")

                st.dataframe(
                    resultado,
                    use_container_width=True,
                    hide_index=True
                )

                st.markdown("### Distribuição por gravidade")

                st.bar_chart(
                    resultado["Gravidade"].value_counts()
                )

                st.markdown("### Exportar resultado da auditoria")

                st.download_button(
                    "📥 Descarregar auditoria em CSV",
                    data=resultado.to_csv(
                        index=False
                    ).encode("utf-8-sig"),
                    file_name="auditoria_excel.csv",
                    mime="text/csv"
                )

    )

elif pagina == "Análise Financeira":

    st.markdown("## 💰 Análise Financeira")
    st.info(
        "Este módulo calculará faturação, liquidação, "
        "valores pendentes e taxas de cobrança."
    )

elif pagina == "Análise de Consumo":

    st.markdown("## 💧 Análise de Consumo")
    st.info(
        "Este módulo analisará consumos positivos, "
        "consumos zero e dados em falta."
    )

elif pagina == "Relatórios":

    st.markdown("## 📑 Relatórios")
    st.info(
        "Este módulo produzirá relatórios detalhados "
        "com texto, gráficos, conclusões e recomendações."
    )


elif pagina == "Exportação":

    st.markdown("## 📤 Exportação")
    st.info(
        "Este módulo permitirá exportar relatórios "
        "em PDF, Word e Excel."
    )

elif pagina == "Configurações":

    st.markdown("## ⚙️ Configurações")
    st.info(
        "Neste módulo serão configurados os parâmetros "
        "e preferências do sistema."
    )
