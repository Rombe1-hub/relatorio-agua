import io
import re
import unicodedata
from datetime import datetime

import pandas as pd
import streamlit as st
import plotly.express as px

from auditoria import auditar_planilha, resumo_auditoria, detetar_colunas

st.set_page_config(
    page_title="Relatório de Gestão de Água",
    page_icon="💧",
    layout="wide",
    initial_sidebar_state="expanded",
)

# -------------------- ESTILO --------------------
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
html, body, [class*="css"] {font-family: Inter, sans-serif;}
.stApp {background:#f4f7fc;}
[data-testid="stSidebar"] {background:linear-gradient(180deg,#08264e 0%,#061a38 100%);}
[data-testid="stSidebar"] * {color:#fff;}
.brand {font-size:25px;font-weight:800;color:#fff;margin:8px 0 2px;}
.brand-sub {font-size:12px;color:#bfd8f5;margin-bottom:25px;}
.hero {background:linear-gradient(110deg,#0b315f,#0878df);padding:27px 30px;border-radius:18px;color:white;margin-bottom:22px;}
.hero h1 {color:white;font-size:29px;margin:0;}
.hero p {color:#dceeff;margin:7px 0 0;font-size:14px;}
.section {font-size:21px;font-weight:800;color:#12345b;margin:12px 0 15px;}
.card {background:white;border:1px solid #e3ebf5;border-radius:16px;padding:19px 21px;margin-bottom:14px;box-shadow:0 4px 16px rgba(20,60,110,.04);}
.small-muted {color:#64748b;font-size:13px;}
div[data-testid="stMetric"] {background:white;border:1px solid #e3ebf5;padding:14px;border-radius:14px;}
.stButton button,.stDownloadButton button {border-radius:10px;font-weight:650;}
</style>
""", unsafe_allow_html=True)

# -------------------- ESTADO --------------------
for key, default in {
    "df": None, "file_bytes": None, "file_name": None,
    "sheet": None, "audit": None
}.items():
    if key not in st.session_state:
        st.session_state[key] = default

def money(v):
    if pd.isna(v):
        return "—"
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", " ") + " MT"

def numeric_series(s):
    if pd.api.types.is_numeric_dtype(s):
        return pd.to_numeric(s, errors="coerce")
    x = s.astype(str).str.strip()
    x = x.str.replace(r"(?<=\d)\s(?=\d{3}(\D|$))", "", regex=True)
    x = x.str.replace(".", "", regex=False).str.replace(",", ".", regex=False)
    return pd.to_numeric(x, errors="coerce")

def find_col(df, terms):
    normalized = {re.sub(r"[^a-z0-9]", "", str(c).lower()): c for c in df.columns}
    for term in terms:
        t = re.sub(r"[^a-z0-9]", "", term.lower())
        for k, v in normalized.items():
            if t in k:
                return v
    return None

def get_financial(df):
    billed = find_col(df, ["valor faturado", "total faturado", "a pagar", "valor a pagar", "faturacao"])
    paid = find_col(df, ["valor liquidado", "total liquidado", "valor pago", "liquidado", "pagamento"])
    pending = find_col(df, ["valor pendente", "total pendente", "em falta", "divida", "pendente"])
    result = {}
    for key, col in [("Faturado", billed), ("Liquidado", paid), ("Pendente", pending)]:
        result[key] = numeric_series(df[col]) if col else None
    return result, {"Faturado": billed, "Liquidado": paid, "Pendente": pending}

def make_report_text(df, audit, fin, cols):
    n = len(df)
    lines = [f"Foram analisados {n:,} registos e {len(df.columns)} colunas.".replace(",", " ")]
    if fin["Faturado"] is not None and fin["Liquidado"] is not None:
        total_b = fin["Faturado"].sum()
        total_p = fin["Liquidado"].sum()
        pend = fin["Pendente"].sum() if fin["Pendente"] is not None else total_b-total_p
        rate = total_p/total_b*100 if total_b else 0
        lines.append(
            f"O valor faturado totaliza {money(total_b)}, enquanto os pagamentos "
            f"registados atingem {money(total_p)}. O valor pendente calculado "
            f"é {money(pend)} e a taxa de cobrança é {rate:.2f}%."
        )
        if rate >= 80:
            lines.append("A taxa de cobrança situa-se num nível relativamente elevado; "
                         "ainda assim, recomenda-se acompanhar os valores por cobrar.")
        elif rate >= 50:
            lines.append("A taxa de cobrança revela recuperação parcial da faturação. "
                         "É importante reforçar o acompanhamento dos clientes com dívida.")
        else:
            lines.append("A taxa de cobrança é baixa, indicando necessidade de medidas "
                         "prioritárias de recuperação e análise das causas de incumprimento.")
    else:
        lines.append("Não foi possível calcular os indicadores financeiros principais "
                     "porque não foram reconhecidas automaticamente as colunas de faturação "
                     "e liquidação. Confirme os nomes das colunas na planilha.")
    if audit.empty:
        lines.append("Nas verificações automáticas realizadas, não foram encontrados "
                     "problemas. Este resultado não substitui a validação contabilística.")
    else:
        counts = audit["Gravidade"].value_counts()
        lines.append(f"A auditoria identificou {len(audit)} ocorrências: "
                     f"{int(counts.get('Alta',0))} de gravidade alta, "
                     f"{int(counts.get('Média',0))} média e "
                     f"{int(counts.get('Baixa',0))} baixa.")
        lines.append("As ocorrências devem ser verificadas com os documentos de origem "
                     "antes de qualquer correção.")
    return "\n\n".join(lines)

# -------------------- SIDEBAR --------------------
with st.sidebar:
    st.markdown('<div class="brand">💧 Gestão de Água</div>', unsafe_allow_html=True)
    st.markdown('<div class="brand-sub">Analisar · Controlar · Melhorar</div>', unsafe_allow_html=True)
    page = st.radio("NAVEGAÇÃO", [
        "Painel inicial", "Importação Excel", "Auditoria",
        "Análise financeira", "Análise de consumo",
        "Relatório detalhado", "Exportação"
    ])
    st.markdown("---")
    if st.session_state.df is None:
        st.info("Nenhuma planilha carregada")
    else:
        st.success("Planilha carregada")
        st.caption(st.session_state.file_name or "")
    st.caption("Versão 1.0.0")

st.markdown("""
<div class="hero">
<h1>💧 Relatório de Gestão de Água</h1>
<p>Sistema de auditoria, análise de faturação, consumo e cobrança</p>
</div>
""", unsafe_allow_html=True)

df = st.session_state.df

# -------------------- HOME --------------------
if page == "Painel inicial":
    st.markdown('<div class="section">Painel de gestão</div>', unsafe_allow_html=True)
    if df is None:
        st.markdown('<div class="card"><h3>Bem-vindo ao sistema</h3><p class="small-muted">Importe uma planilha Excel para começar. O sistema preserva o ficheiro original e não altera automaticamente os dados.</p></div>', unsafe_allow_html=True)
        st.info("Comece em «Importação Excel» no menu lateral.")
    else:
        fin, cols = get_financial(df)
        c1,c2,c3,c4 = st.columns(4)
        c1.metric("Registos", f"{len(df):,}".replace(",", " "))
        c2.metric("Colunas", len(df.columns))
        c3.metric("Células vazias", f"{int(df.isna().sum().sum()):,}".replace(",", " "))
        c4.metric("Linhas duplicadas", f"{int(df.duplicated().sum()):,}".replace(",", " "))
        if fin["Faturado"] is not None:
            total_b = fin["Faturado"].sum()
            total_p = fin["Liquidado"].sum() if fin["Liquidado"] is not None else 0
            total_d = fin["Pendente"].sum() if fin["Pendente"] is not None else total_b-total_p
            rate = total_p/total_b*100 if total_b else 0
            a,b,c = st.columns(3)
            a.metric("Total faturado", money(total_b))
            b.metric("Total liquidado", money(total_p))
            c.metric("Taxa de cobrança", f"{rate:.2f}%")
            chart = pd.DataFrame({"Indicador":["Faturado","Liquidado","Pendente"],
                                  "Valor":[total_b,total_p,total_d]})
            st.plotly_chart(px.bar(chart,x="Indicador",y="Valor",text_auto=".2s",
                                   title="Resumo financeiro (MT)", color="Indicador"),
                            use_container_width=True)
        st.markdown("### Pré-visualização dos dados")
        st.dataframe(df.head(15), use_container_width=True)

# -------------------- IMPORT --------------------
elif page == "Importação Excel":
    st.markdown('<div class="section">Importar planilha Excel</div>', unsafe_allow_html=True)
    st.markdown('<div class="card"><b>Carregamento seguro</b><p class="small-muted">Selecione um ficheiro .xlsx ou .xls. O original não será modificado.</p></div>', unsafe_allow_html=True)
    uploaded = st.file_uploader("Selecionar ficheiro", type=["xlsx","xls"])
    if uploaded:
        raw = uploaded.getvalue()
        try:
            book = pd.ExcelFile(io.BytesIO(raw))
            sheet = st.selectbox("Folha de cálculo", book.sheet_names)
            header = st.number_input("Linha do cabeçalho (1 = primeira linha)", min_value=1, value=1, step=1)
            if st.button("Carregar dados", type="primary"):
                loaded = pd.read_excel(io.BytesIO(raw), sheet_name=sheet, header=int(header)-1)
                st.session_state.df = loaded
                st.session_state.file_bytes = raw
                st.session_state.file_name = uploaded.name
                st.session_state.sheet = sheet
                st.session_state.audit = None
                st.success(f"Carregados {len(loaded)} registos da folha «{sheet}».")
                st.rerun()
        except Exception as e:
            st.error(f"Não foi possível ler o ficheiro: {e}")
    if st.session_state.df is not None:
        st.markdown("### Planilha atualmente carregada")
        st.caption(f"{st.session_state.file_name} · Folha: {st.session_state.sheet}")
        st.dataframe(st.session_state.df.head(20), use_container_width=True)

# -------------------- AUDIT --------------------
elif page == "Auditoria":
    st.markdown('<div class="section">Auditoria de dados</div>', unsafe_allow_html=True)
    if df is None:
        st.warning("Importe primeiro uma planilha Excel.")
    else:
        st.write("Execute verificações de estrutura, dados em falta, duplicações, formatos, erros Excel e coerência financeira.")
        if st.button("🔎 Executar auditoria", type="primary"):
            st.session_state.audit = auditar_planilha(
                df, st.session_state.file_bytes, st.session_state.sheet,
                ".xls" if (st.session_state.file_name or "").lower().endswith(".xls")
                and not (st.session_state.file_name or "").lower().endswith(".xlsx") else ".xlsx"
            )
        audit = st.session_state.audit
        if audit is not None:
            if audit.empty:
                st.success("Nenhum problema foi identificado pelas verificações disponíveis.")
            else:
                counts = resumo_auditoria(audit)
                a,b,c,d = st.columns(4)
                a.metric("Ocorrências", len(audit))
                b.metric("Alta", counts.get("Alta",0))
                c.metric("Média", counts.get("Média",0))
                d.metric("Baixa", counts.get("Baixa",0))
                st.dataframe(audit, use_container_width=True, hide_index=True)
                st.plotly_chart(px.histogram(audit, x="Gravidade", color="Gravidade",
                                             title="Ocorrências por gravidade"),
                                use_container_width=True)
                st.download_button("Descarregar auditoria CSV",
                    audit.to_csv(index=False).encode("utf-8-sig"),
                    "auditoria_excel.csv","text/csv")

# -------------------- FINANCE --------------------
elif page == "Análise financeira":
    st.markdown('<div class="section">Análise financeira</div>', unsafe_allow_html=True)
    if df is None:
        st.warning("Importe primeiro uma planilha.")
    else:
        fin, cols = get_financial(df)
        st.caption("O reconhecimento das colunas é automático e deve ser confirmado.")
        mapping = {}
        candidates = ["(Não selecionada)"] + list(df.columns.astype(str))
        for key in ["Faturado","Liquidado","Pendente"]:
            default = str(cols[key]) if cols[key] is not None else "(Não selecionada)"
            idx = candidates.index(default) if default in candidates else 0
            mapping[key] = st.selectbox(f"Coluna — {key}", candidates, index=idx, key=f"map_{key}")
        if st.button("Calcular indicadores", type="primary"):
            vals = {}
            for key, col in mapping.items():
                vals[key] = numeric_series(df[col]) if col != "(Não selecionada)" else None
            if vals["Faturado"] is None or vals["Liquidado"] is None:
                st.error("Selecione pelo menos as colunas Faturado e Liquidado.")
            else:
                billed = vals["Faturado"].sum()
                paid = vals["Liquidado"].sum()
                pending = vals["Pendente"].sum() if vals["Pendente"] is not None else billed-paid
                rate = paid/billed*100 if billed else 0
                x,y,z = st.columns(3)
                x.metric("Faturado", money(billed))
                y.metric("Liquidado", money(paid))
                z.metric("Pendente", money(pending))
                st.metric("Taxa de cobrança", f"{rate:.2f}%")
                chart = pd.DataFrame({"Estado":["Liquidado","Pendente"],"Valor":[paid,pending]})
                st.plotly_chart(px.pie(chart,names="Estado",values="Valor",
                                       title="Distribuição da faturação"),use_container_width=True)

# -------------------- CONSUMPTION --------------------
elif page == "Análise de consumo":
    st.markdown('<div class="section">Análise de consumo</div>', unsafe_allow_html=True)
    if df is None:
        st.warning("Importe primeiro uma planilha.")
    else:
        options = list(df.columns.astype(str))
        col = st.selectbox("Selecione a coluna de consumo", options)
        values = numeric_series(df[col])
        positive = int((values > 0).sum())
        zero = int((values == 0).sum())
        missing = int(values.isna().sum())
        a,b,c = st.columns(3)
        a.metric("Consumo positivo", positive)
        b.metric("Consumo zero", zero)
        c.metric("Consumo em falta/não numérico", missing)
        chart = pd.DataFrame({"Tipo":["Positivo","Zero","Em falta/não numérico"],
                              "Registos":[positive,zero,missing]})
        st.plotly_chart(px.bar(chart,x="Tipo",y="Registos",text_auto=True,
                               title=f"Distribuição — {col}"),use_container_width=True)
        st.caption("Valores não numéricos são agrupados com os dados em falta para esta visualização.")

# -------------------- REPORT --------------------
elif page == "Relatório detalhado":
    st.markdown('<div class="section">Relatório detalhado</div>', unsafe_allow_html=True)
    if df is None:
        st.warning("Importe primeiro uma planilha.")
    else:
        if st.session_state.audit is None:
            st.info("Execute primeiro a auditoria para incluir as ocorrências no relatório.")
            audit = pd.DataFrame(columns=["Categoria","Gravidade","Localização","Problema identificado","Recomendação","Estado"])
        else:
            audit = st.session_state.audit
        fin, cols = get_financial(df)
        narrative = make_report_text(df, audit, fin, cols)
        st.markdown("### 1. Enquadramento e análise")
        st.write(f"**Ficheiro:** {st.session_state.file_name}  \n**Folha:** {st.session_state.sheet}  \n**Data de elaboração:** {datetime.now().strftime('%d/%m/%Y')}")
        st.markdown("### 2. Resumo executivo")
        st.write(narrative)
        st.markdown("### 3. Qualidade dos dados")
        st.write(f"Foram examinadas {len(df)} linhas e {len(df.columns)} colunas. "
                 f"Existem {int(df.isna().sum().sum())} células vazias e "
                 f"{int(df.duplicated().sum())} linhas integralmente duplicadas.")
        st.markdown("### 4. Ocorrências da auditoria")
        if audit.empty:
            st.write("Não há ocorrências registadas ou a auditoria ainda não foi executada.")
        else:
            st.dataframe(audit, use_container_width=True, hide_index=True)
        st.markdown("### 5. Conclusões e recomendações")
        st.write("Recomenda-se validar as ocorrências com os documentos de origem, "
                 "corrigir apenas após confirmação, acompanhar os valores pendentes "
                 "e manter consistência nos registos de consumo e faturação.")
        st.text_area("Texto do relatório (pode copiar)", narrative, height=180)

# -------------------- EXPORT --------------------
elif page == "Exportação":
    st.markdown('<div class="section">Exportação de resultados</div>', unsafe_allow_html=True)
    if df is None:
        st.warning("Importe primeiro uma planilha.")
    else:
        audit = st.session_state.audit
        if audit is None:
            audit = pd.DataFrame()
        st.write("Descarregue os dados carregados e os resultados da auditoria.")
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="Dados originais")
            audit.to_excel(writer, index=False, sheet_name="Auditoria")
        st.download_button("📊 Exportar Excel",
            output.getvalue(),"relatorio_gestao_agua.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        st.download_button("📄 Exportar auditoria CSV",
            audit.to_csv(index=False).encode("utf-8-sig"),
            "auditoria.csv","text/csv")
        st.info("A exportação PDF/Word será acrescentada numa próxima versão, após validar a estrutura do relatório e os modelos de documento.")

st.markdown("---")
st.caption("Relatório de Gestão de Água · Ferramenta de apoio à análise. Confirme os resultados com os registos oficiais.")
