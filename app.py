import io
import re
import json
import hashlib
from datetime import datetime

import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="Auditoria Inteligente de Planilhas",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ----------------------- Configuração e utilidades -----------------------
st.title("📊 Auditoria Inteligente de Planilhas")
st.caption(
    "Importa Excel, identifica a estrutura, procura inconsistências e ajuda a conferir cálculos. "
    "O ficheiro original nunca é alterado."
)

def bytes_sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()

def normalizar_nome(value, idx):
    if pd.isna(value):
        return f"Coluna_{idx + 1}"
    name = str(value).strip()
    if not name or name.lower() in {"nan", "none", "unnamed"}:
        return f"Coluna_{idx + 1}"
    return name

def unique_headers(values):
    result, seen = [], {}
    for i, val in enumerate(values):
        name = normalizar_nome(val, i)
        seen[name] = seen.get(name, 0) + 1
        if seen[name] > 1:
            name = f"{name}_{seen[name]}"
        result.append(name)
    return result

def load_sheet(data, sheet_name, header_row):
    """Lê valores calculados e a estrutura. header_row é índice começando em zero."""
    raw = pd.read_excel(
        io.BytesIO(data),
        sheet_name=sheet_name,
        header=None,
        dtype=object,
    )
    if raw.empty:
        return pd.DataFrame(), raw, [], [], []
    header_row = max(0, min(int(header_row), len(raw) - 1))
    headers = unique_headers(raw.iloc[header_row].tolist())
    df = raw.iloc[header_row + 1:].copy()
    df.columns = headers
    df = df.dropna(how="all").reset_index(drop=True)
    df.insert(0, "N.º linha Excel", df.index + header_row + 2)

    wb_formula = load_workbook(io.BytesIO(data), data_only=False, read_only=True)
    ws_formula = wb_formula[sheet_name]
    formulas = []
    formula_cells = set()
    for row in ws_formula.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                formulas.append({
                    "Célula": cell.coordinate,
                    "Linha Excel": cell.row,
                    "Coluna Excel": cell.column,
                    "Fórmula": cell.value,
                })
                formula_cells.add(cell.coordinate)
    wb_formula.close()

    wb_values = load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    ws_values = wb_values[sheet_name]
    excel_errors = []
    for row in ws_values.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("#"):
                excel_errors.append({
                    "Célula": cell.coordinate,
                    "Linha Excel": cell.row,
                    "Erro": cell.value,
                })
    wb_values.close()

    # Fórmulas e coordenadas sem fórmulas para verificar continuidade.
    formula_rows_by_col = {}
    for f in formulas:
        formula_rows_by_col.setdefault(f["Coluna Excel"], []).append(f["Linha Excel"])
    formula_gaps = []
    for col_num, rows in formula_rows_by_col.items():
        rows = sorted(set(rows))
        if len(rows) >= 2:
            for r1, r2 in zip(rows, rows[1:]):
                if r2 - r1 > 1:
                    formula_gaps.append({
                        "Coluna": get_column_letter(col_num),
                        "Intervalo possível": f"{get_column_letter(col_num)}{r1+1}:{get_column_letter(col_num)}{r2-1}",
                        "Observação": "Há linhas entre fórmulas; confirmar se deveriam conter fórmula.",
                    })
    return df, raw, formulas, excel_errors, formula_gaps

def detect_numeric_columns(df):
    cols = []
    for col in df.columns:
        if col == "N.º linha Excel":
            continue
        s = pd.to_numeric(df[col], errors="coerce")
        nonempty = df[col].notna().sum()
        if nonempty and s.notna().sum() / nonempty >= 0.65:
            cols.append(col)
    return cols

def audit_data(df, numeric_cols):
    alerts = []
    # Duplicados em todas as colunas de conteúdo, excluindo número da linha.
    content_cols = [c for c in df.columns if c != "N.º linha Excel"]
    if content_cols:
        dup = df.duplicated(subset=content_cols, keep=False)
        if dup.any():
            for idx in df.index[dup]:
                alerts.append({
                    "Tipo": "Registo duplicado",
                    "Gravidade": "Confirmar",
                    "Linha Excel": int(df.loc[idx, "N.º linha Excel"]),
                    "Coluna": "",
                    "Valor": "",
                    "Descrição": "Registo com conteúdo repetido.",
                })
    # Campos vazios por coluna, com linhas.
    for col in content_cols:
        missing = df[col].isna() | df[col].astype(str).str.strip().eq("")
        for idx in df.index[missing]:
            alerts.append({
                "Tipo": "Valor em falta",
                "Gravidade": "Depende do campo",
                "Linha Excel": int(df.loc[idx, "N.º linha Excel"]),
                "Coluna": str(col),
                "Valor": "",
                "Descrição": "Célula vazia; confirmar se é obrigatória.",
            })
    # Valores numéricos negativos e outliers (não assumir erro).
    for col in numeric_cols:
        s = pd.to_numeric(df[col], errors="coerce")
        for idx in s.index[s < 0]:
            alerts.append({
                "Tipo": "Valor negativo",
                "Gravidade": "Confirmar",
                "Linha Excel": int(df.loc[idx, "N.º linha Excel"]),
                "Coluna": str(col),
                "Valor": str(s.loc[idx]),
                "Descrição": "Valor negativo. Pode ser legítimo em despesas, ajustes ou devoluções.",
            })
        vals = s.dropna()
        if len(vals) >= 8:
            q1, q3 = vals.quantile(0.25), vals.quantile(0.75)
            iqr = q3 - q1
            if iqr > 0:
                outlier = (s < q1 - 1.5 * iqr) | (s > q3 + 1.5 * iqr)
                for idx in s.index[outlier.fillna(False)]:
                    alerts.append({
                        "Tipo": "Valor atípico",
                        "Gravidade": "Anomalia estatística",
                        "Linha Excel": int(df.loc[idx, "N.º linha Excel"]),
                        "Coluna": str(col),
                        "Valor": str(s.loc[idx]),
                        "Descrição": "Valor distante do padrão da coluna; não é necessariamente erro.",
                    })
    return pd.DataFrame(alerts, columns=[
        "Tipo", "Gravidade", "Linha Excel", "Coluna", "Valor", "Descrição"
    ])

def fmt_num(x):
    try:
        return f"{float(x):,.2f}"
    except Exception:
        return str(x)

# ----------------------- Entrada de ficheiro -----------------------
uploaded = st.file_uploader(
    "Carregar ficheiro Excel",
    type=["xlsx", "xls", "xlsm"],
    help="Suporta .xlsx, .xls e .xlsm. Ficheiros protegidos por palavra-passe podem não abrir.",
)

if uploaded is None:
    st.info("Carregue uma planilha para começar. Pode usar o relatório fictício de Julho como primeiro teste.")
    st.markdown("""
    **O sistema pode:**
    - identificar folhas, cabeçalhos e tipos de dados;
    - localizar campos vazios, duplicações e valores suspeitos;
    - listar fórmulas e erros armazenados pelo Excel;
    - comparar uma coluna de total com a soma de outras colunas, quando indicar a regra;
    - exportar um relatório de auditoria.

    **Limitação:** uma auditoria automática não conhece, por si só, todas as regras contabilísticas da empresa.
    Totais e saldos só podem ser confirmados quando a regra de cálculo é definida.
    """)
    st.stop()

file_bytes = uploaded.getvalue()
file_hash = bytes_sha256(file_bytes)
try:
    engine = "xlrd" if uploaded.name.lower().endswith(".xls") else "openpyxl"
    xl = pd.ExcelFile(io.BytesIO(file_bytes), engine=engine)
    sheet_names = xl.sheet_names
except Exception as e:
    st.error(f"Não foi possível abrir o ficheiro: {e}")
    st.info("Para .xls, confirme que a dependência xlrd está instalada. Para .xlsx, tente guardar novamente no Excel.")
    st.stop()

with st.sidebar:
    st.header("Configuração")
    sheet = st.selectbox("Folha a analisar", sheet_names)
    # Read no-header preview to let user choose row.
    try:
        preview = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet, header=None, nrows=30, engine=engine)
    except Exception as e:
        st.error(f"Erro ao pré-visualizar: {e}")
        st.stop()
    max_header = max(1, len(preview))
    header_row_1based = st.number_input(
        "Linha dos cabeçalhos (1 = primeira linha)",
        min_value=1,
        max_value=max_header,
        value=1,
        step=1,
    )
    st.caption("Se a planilha não tiver cabeçalhos, escolha a primeira linha dos dados e o sistema criará nomes de coluna.")
    run_audit = st.checkbox("Executar auditoria", value=True)

try:
    df, raw, formulas, excel_errors, formula_gaps = load_sheet(
        file_bytes, sheet, int(header_row_1based) - 1
    )
except Exception as e:
    st.error(f"Falha na leitura da folha: {e}")
    st.stop()

if df.empty:
    st.warning("A folha seleccionada não contém dados para analisar.")
    st.stop()

numeric_cols = detect_numeric_columns(df)
st.success(f"Ficheiro carregado: {uploaded.name}")
st.caption(f"SHA-256 do ficheiro original: {file_hash}")

# Overview metrics
m1, m2, m3, m4 = st.columns(4)
m1.metric("Registos", len(df))
m2.metric("Colunas", len(df.columns) - 1)
m3.metric("Fórmulas", len(formulas))
m4.metric("Erros Excel", len(excel_errors))

tabs = st.tabs(["📄 Dados", "🔎 Auditoria", "🧮 Conferência de totais", "🧾 Fórmulas", "📤 Exportar"])

with tabs[0]:
    st.subheader("Pré-visualização dos dados interpretados")
    st.dataframe(df, use_container_width=True, hide_index=True)
    st.subheader("Perfil das colunas")
    profile = []
    for col in df.columns:
        if col == "N.º linha Excel":
            continue
        s = df[col]
        profile.append({
            "Coluna": str(col),
            "Tipo": str(s.dtype),
            "Valores preenchidos": int(s.notna().sum()),
            "Valores em falta": int(s.isna().sum()),
            "Valores distintos": int(s.nunique(dropna=True)),
        })
    st.dataframe(pd.DataFrame(profile), use_container_width=True, hide_index=True)

with tabs[1]:
    st.subheader("Alertas automáticos")
    if run_audit:
        alerts_df = audit_data(df, numeric_cols)
    else:
        alerts_df = pd.DataFrame(columns=["Tipo", "Gravidade", "Linha Excel", "Coluna", "Valor", "Descrição"])
    if alerts_df.empty:
        st.success("Não foram encontrados alertas nas verificações activadas.")
    else:
        st.write(f"Alertas: **{len(alerts_df)}**")
        types = ["Todos"] + sorted(alerts_df["Tipo"].unique().tolist())
        selected_type = st.selectbox("Filtrar por tipo", types)
        shown = alerts_df if selected_type == "Todos" else alerts_df[alerts_df["Tipo"] == selected_type]
        st.dataframe(shown, use_container_width=True, hide_index=True)
        st.download_button(
            "Descarregar alertas CSV",
            data=shown.to_csv(index=False).encode("utf-8-sig"),
            file_name="alertas_auditoria.csv",
            mime="text/csv",
        )
    st.warning("Alertas como valores negativos, atípicos ou campos vazios precisam de contexto; não são automaticamente classificados como erro definitivo.")

with tabs[2]:
    st.subheader("Conferência configurável de totais")
    st.write("Seleccione uma coluna de total e as colunas que, segundo a regra da sua planilha, devem ser somadas.")
    available = [c for c in df.columns if c != "N.º linha Excel"]
    total_col = st.selectbox("Coluna que contém o total", available, key="total_col")
    component_cols = st.multiselect(
        "Colunas componentes a somar",
        [c for c in available if c != total_col],
        key="component_cols",
    )
    tolerance = st.number_input("Tolerância (diferença aceitável)", min_value=0.0, value=0.01, step=0.01)
    if component_cols:
        total_values = pd.to_numeric(df[total_col], errors="coerce")
        component_values = pd.DataFrame({
            c: pd.to_numeric(df[c], errors="coerce") for c in component_cols
        })
        calculated = component_values.sum(axis=1, min_count=1)
        difference = total_values - calculated
        check = pd.DataFrame({
            "Linha Excel": df["N.º linha Excel"],
            "Total informado": total_values,
            "Total calculado": calculated,
            "Diferença": difference,
            "Resultado": difference.abs().le(tolerance).map({True: "Conferido", False: "Diferença"}),
        })
        valid = total_values.notna() & calculated.notna()
        wrong = valid & difference.abs().gt(tolerance)
        c1, c2, c3 = st.columns(3)
        c1.metric("Linhas comparadas", int(valid.sum()))
        c2.metric("Diferenças", int(wrong.sum()))
        c3.metric("Diferença absoluta total", fmt_num(difference[valid].abs().sum()))
        st.dataframe(check, use_container_width=True, hide_index=True)
        st.download_button(
            "Descarregar conferência CSV",
            data=check.to_csv(index=False).encode("utf-8-sig"),
            file_name="conferencia_totais.csv",
            mime="text/csv",
        )
    else:
        st.info("Escolha uma ou mais colunas componentes para activar a conferência.")

with tabs[3]:
    st.subheader("Fórmulas e erros guardados no Excel")
    if formulas:
        st.write("Fórmulas encontradas (a aplicação não as recalcula como o Excel):")
        st.dataframe(pd.DataFrame(formulas), use_container_width=True, hide_index=True)
    else:
        st.info("Não foram encontradas fórmulas na folha.")
    if excel_errors:
        st.error("O ficheiro contém células com erros armazenados.")
        st.dataframe(pd.DataFrame(excel_errors), use_container_width=True, hide_index=True)
    else:
        st.success("Não foram encontrados erros de fórmula armazenados.")
    if formula_gaps:
        st.subheader("Possíveis lacunas na sequência de fórmulas")
        st.dataframe(pd.DataFrame(formula_gaps), use_container_width=True, hide_index=True)
        st.caption("São apenas pistas: linhas intermédias podem conter títulos, subtotais ou separadores.")

with tabs[4]:
    st.subheader("Exportação")
    st.write("Exporta os dados interpretados e as informações de auditoria. O ficheiro de origem permanece intacto.")
    csv_data = df.to_csv(index=False).encode("utf-8-sig")
    st.download_button(
        "Descarregar dados interpretados (CSV)",
        data=csv_data,
        file_name="dados_interpretados.csv",
        mime="text/csv",
    )
    report = {
        "ficheiro": uploaded.name,
        "folha": sheet,
        "data_analise": datetime.now().isoformat(timespec="seconds"),
        "sha256_original": file_hash,
        "linhas": int(len(df)),
        "colunas": [str(c) for c in df.columns],
        "formulas_encontradas": len(formulas),
        "erros_excel": len(excel_errors),
        "avisos": "Alertas automáticos não confirmam erro sem contexto."
    }
    st.download_button(
        "Descarregar resumo da auditoria (JSON)",
        data=json.dumps(report, ensure_ascii=False, indent=2).encode("utf-8"),
        file_name="resumo_auditoria.json",
        mime="application/json",
    )
    st.download_button(
        "Descarregar ficheiro original sem alterações",
        data=file_bytes,
        file_name=uploaded.name,
        mime=uploaded.type or "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

st.divider()
st.caption("Versão inicial operacional • Auditoria assistida • Sem alterações automáticas ao ficheiro original")
