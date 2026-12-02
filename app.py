import io
from datetime import datetime
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor

# ==============================================================================
# 1. CONFIGURAÇÃO DA PÁGINA E CSS DE ALTO CONTRASTE TOTAL
# ==============================================================================
st.set_page_config(
    page_title="Relatório de Gestão e Desempenho — Água",
    page_icon="💧",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    :root, html, body, [data-testid="stAppViewContainer"], .stApp {
        color-scheme: light !important;
        background-color: #F8FAFC !important;
        color: #0F172A !important;
    }
    header[data-testid="stHeader"] {
        background-color: #F8FAFC !important;
        border-bottom: 1px solid #E2E8F0 !important;
    }
    header[data-testid="stHeader"] * {
        color: #0F172A !important;
    }
    section[data-testid="stSidebar"] {
        background-color: #FFFFFF !important;
        border-right: 1px solid #CBD5E1 !important;
    }
    section[data-testid="stSidebar"] * {
        color: #0F172A !important;
    }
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
    [data-testid="stDataFrame"],
    [data-testid="stTable"] {
        background-color: #FFFFFF !important;
        border: 1px solid #CBD5E1 !important;
        border-radius: 8px !important;
    }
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
# 2. MOTOR DE LEITURA DO MODELO OFICIAL DA PLANILHA (TODAS AS ABAS)
# ==============================================================================
def _processar_aba_unica(xls, aba_alvo):
    df_raw = pd.read_excel(xls, sheet_name=aba_alvo, header=None)

    mes_referencia = aba_alvo
    for r in range(min(4, len(df_raw))):
        val_mes = df_raw.iloc[r, 7] if df_raw.shape[1] > 7 else None
        if pd.notna(val_mes) and str(val_mes).strip().lower() not in ["leituras (m3)", "l. anterior", ""]:
            mes_referencia = str(val_mes).strip()
            break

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

    # Captura também o total oficial reportado na linha TOTAL (se existir na planilha)
    total_oficial_planilha = np.nan
    mask_total = df["Nome"].astype(str).str.strip().str.upper() == "TOTAL"
    if mask_total.any():
        val_tot = pd.to_numeric(df.loc[mask_total, "T_Pagar_Planilha"], errors="coerce").dropna()
        if not val_tot.empty:
            total_oficial_planilha = float(val_tot.iloc[0])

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

    df["Aba_Mes"] = str(aba_alvo)
    df["Mes_Referencia"] = str(mes_referencia)
    df["Consumo_Calculado"] = df["L_Actual"] - df["L_Anterior"]
    df["T_Pagar_Calculado"] = df["Valor"].fillna(0) + df["Divida"].fillna(0)
    df["Diferenca_T_Pagar"] = df["T_Pagar_Planilha"].fillna(0) - df["T_Pagar_Calculado"]

    soma_linhas = float(df["T_Pagar_Planilha"].fillna(0).sum())
    if pd.isna(total_oficial_planilha) or total_oficial_planilha <= 0:
        total_oficial_planilha = soma_linhas

    meta = {
        "aba": str(aba_alvo),
        "mes_ref": str(mes_referencia),
        "registos_linhas": len(df),
        "consumo_neg": int((df["Consumo_Planilha"] < 0).sum()),
        "consumo_zero": int((df["Consumo_Planilha"] == 0).sum()),
        "consumo_falta": int(df["Consumo_Planilha"].isna().sum()),
        "valor_falta": int(df["Valor"].isna().sum()),
        "soma_linhas": soma_linhas,
        "total_oficial": total_oficial_planilha,
        "diferenca": soma_linhas - total_oficial_planilha,
    }

    return df.reset_index(drop=True), meta


@st.cache_data
def carregar_todas_abas(file_bytes):
    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    dados_por_aba = {}
    metas_por_aba = {}
    for aba in xls.sheet_names:
        df_aba, meta_aba = _processar_aba_unica(xls, aba)
        if not df_aba.empty:
            dados_por_aba[aba] = df_aba
            metas_por_aba[aba] = meta_aba
    return dados_por_aba, metas_por_aba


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
                    "Aba": row["Aba_Mes"],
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


def formatar_num(valor):
    return f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


# ==============================================================================
# 3. GERADOR DO RELATÓRIO EXECUTIVO DOCX (17 SECÇÕES + GRÁFICOS EMBUTIDOS)
# ==============================================================================
def _set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def _formatar_tabela_docx(table, col_widths=None):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    for r_idx, row in enumerate(table.rows):
        for c_idx, cell in enumerate(row.cells):
            if col_widths and c_idx < len(col_widths):
                cell.width = Cm(col_widths[c_idx])
            tcPr = cell._tc.get_or_add_tcPr()
            tcMar = OxmlElement("w:tcMar")
            for m in ["top", "bottom", "left", "right"]:
                node = OxmlElement(f"w:{m}")
                node.set(qn("w:w"), "90")
                node.set(qn("w:type"), "dxa")
                tcMar.append(node)
            tcPr.append(tcMar)

            if r_idx == 0:
                _set_cell_background(cell, "1E3A8A")
                for p in cell.paragraphs:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for run in p.runs:
                        run.font.bold = True
                        run.font.color.rgb = RGBColor(255, 255, 255)
                        run.font.size = Pt(9)
            else:
                if r_idx % 2 == 0:
                    _set_cell_background(cell, "F1F5F9")
                for p in cell.paragraphs:
                    p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx <= 1 else WD_ALIGN_PARAGRAPH.RIGHT
                    for run in p.runs:
                        run.font.size = Pt(8.5)
                        run.font.color.rgb = RGBColor(15, 23, 42)


def gerar_relatorio_docx_completo(dados_por_aba, metas_por_aba, nome_ficheiro_origem):
    doc = Document()

    # Margens padrão
    for section in doc.sections:
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.0)
        section.right_margin = Cm(2.0)

    style_normal = doc.styles["Normal"]
    style_normal.font.name = "Calibri"
    style_normal.font.size = Pt(10.5)
    style_normal.font.color.rgb = RGBColor(30, 41, 59)

    def add_h1(texto):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(texto)
        run.font.size = Pt(13)
        run.font.bold = True
        run.font.color.rgb = RGBColor(30, 58, 138)
        return p

    # Consolidação de métricas por aba
    abas = list(dados_por_aba.keys())
    periodo_txt = abas[0] if len(abas) == 1 else f"{abas[0]} a {abas[-1]}"
    ano_atual = datetime.now().year

    resumo_mensal = []
    for aba in abas:
        dfa = dados_por_aba[aba]
        tot_pagar = float(dfa["T_Pagar_Planilha"].fillna(0).sum())
        pago_val = float(dfa[dfa["Status_Pagamento"] == "Pago"]["T_Pagar_Planilha"].fillna(0).sum())
        nao_pago_val = tot_pagar - pago_val
        taxa_cob = (pago_val / tot_pagar * 100) if tot_pagar > 0 else 0.0
        faturados = len(dfa)
        pagos_qtd = int((dfa["Status_Pagamento"] == "Pago").sum())
        nao_pagos_qtd = faturados - pagos_qtd
        pct_pagos = (pagos_qtd / faturados * 100) if faturados > 0 else 0.0
        pct_nao_pagos = 100.0 - pct_pagos if faturados > 0 else 0.0

        resumo_mensal.append(
            {
                "mes": aba,
                "total_pagar": tot_pagar,
                "pago": pago_val,
                "nao_pago": nao_pago_val,
                "taxa_cobranca": taxa_cob,
                "faturados": faturados,
                "pagos_qtd": pagos_qtd,
                "nao_pagos_qtd": nao_pagos_qtd,
                "pct_pagos": pct_pagos,
                "pct_nao_pagos": pct_nao_pagos,
            }
        )

    df_res = pd.DataFrame(resumo_mensal)
    tot_geral_pagar = df_res["total_pagar"].sum()
    tot_geral_pago = df_res["pago"].sum()
    tot_geral_nao_pago = df_res["nao_pago"].sum()
    taxa_acumulada = (tot_geral_pago / tot_geral_pagar * 100) if tot_geral_pagar > 0 else 0.0
    pct_pendente_acum = 100.0 - taxa_acumulada

    ultimo = resumo_mensal[-1]
    primeiro = resumo_mensal[0]
    ultima_aba_df = dados_por_aba[abas[-1]]
    ultima_meta = metas_por_aba[abas[-1]]

    # Cabeçalho Principal do Documento
    p_title = doc.add_paragraph()
    r_t = p_title.add_run("RELATÓRIO DE GESTÃO E DESEMPENHO")
    r_t.font.size = Pt(18)
    r_t.font.bold = True
    r_t.font.color.rgb = RGBColor(30, 58, 138)

    p_sub = doc.add_paragraph()
    r_s = p_sub.add_run(f"Análise das Faturas e Cobrança – {periodo_txt} de {ano_atual}")
    r_s.font.size = Pt(12)
    r_s.font.bold = True
    r_s.font.color.rgb = RGBColor(2, 132, 199)

    p_base = doc.add_paragraph()
    r_b = p_base.add_run(f"Base de dados: {nome_ficheiro_origem}")
    r_b.font.italic = True
    r_b.font.size = Pt(10)

    # 1. Sumário Executivo
    add_h1("1. Sumário Executivo")
    doc.add_paragraph(
        f"A análise das planilhas de gestão de faturas referente ao período de {periodo_txt} de {ano_atual} "
        f"evidencia o comportamento da carteira de clientes faturados e a eficiência operacional de cobrança. "
        f"No período analisado, o valor total registado como “a pagar” somou {formatar_mzn(tot_geral_pagar)}, "
        f"dos quais {formatar_mzn(tot_geral_pago)} foram liquidados e {formatar_mzn(tot_geral_nao_pago)} permaneceram pendentes. "
        f"A taxa acumulada de cobrança fixou-se em {taxa_acumulada:.2f}%, mantendo {pct_pendente_acum:.2f}% do montante faturado sem arrecadação."
    )
    doc.add_paragraph(
        f"No encerramento do período ({ultimo['mes']}): o total a pagar atingiu {formatar_mzn(ultimo['total_pagar'])}, "
        f"tendo sido recuperados {formatar_mzn(ultimo['pago'])}, o que corresponde a uma taxa de cobrança de {ultimo['taxa_cobranca']:.2f}%. "
        f"Em termos de carteira, registaram-se {ultimo['nao_pagos_qtd']} clientes com faturas não pagas "
        f"({ultimo['pct_nao_pagos']:.2f}% dos {ultimo['faturados']} faturados) contra {ultimo['pagos_qtd']} clientes adimplentes."
    )
    doc.add_paragraph(
        f"Observam-se igualmente inconsistências na qualidade e integridade dos dados registados. "
        f"Registam-se {ultima_meta['consumo_neg']} consumos negativos em {ultimo['mes']}, valores nulos sem justificação e "
        f"uma discrepância de {formatar_mzn(abs(ultima_meta['diferenca']))} entre a soma dos registos individuais e o total oficial da folha."
    )
    p_diag = doc.add_paragraph()
    r_d1 = p_diag.add_run("Diagnóstico geral: ")
    r_d1.bold = True
    p_diag.add_run(
        "Necessidade de reforço imediato na liquidez financeira e rigor no controlo de dados. "
        "A prioridade estratégica consiste na recuperação dos valores pendentes e na padronização do fluxo de faturação."
    )

    # 2. Objetivos
    add_h1("2. Objetivos")
    objetivos = [
        ("Avaliar: ", f"A evolução da faturação e da arrecadação no período de {periodo_txt} de {ano_atual}."),
        ("Identificar: ", "Tendências de arrecadação, pontos críticos de inadimplência e riscos operacionais."),
        ("Validar: ", "A consistência e a integridade matemática dos registos da base de dados."),
        ("Mapear: ", "Os maiores devedores acumulados para intervenção direta e cobrança direcionada."),
        ("Propor: ", "Um plano de ação estruturado para mitigar a inadimplência e padronizar o registo de informação."),
    ]
    for negrito, desc in objetivos:
        p = doc.add_paragraph(style="List Bullet")
        r = p.add_run(negrito)
        r.bold = True
        p.add_run(desc)

    # 3. Metodologia e Base de Dados
    add_h1("3. Metodologia e Base de Dados")
    doc.add_paragraph(
        f"Foram auditadas {len(abas)} folha(s) mensal(is) do ficheiro Excel ({ ', '.join(abas) }). "
        f"A análise utilizou os totais oficiais reportados nas planilhas para avaliar os indicadores de consolidação financeira, "
        f"cruzando-os com a verificação computacional linha a linha dos registos individuais para atestar a qualidade das leituras, "
        f"variações de consumo e concentração de saldos devedores."
    )
    p_nota = doc.add_paragraph()
    rn = p_nota.add_run("Nota: ")
    rn.bold = True
    p_nota.add_run(
        'Os valores de "Total a Pagar", "Pagos" e "Não Pagos" são baseados nos somatórios apresentados na base operacional '
        "e requerem reconciliação formal com o sistema contabilístico/bancário."
    )

    # 4. Evolução dos Principais Indicadores
    add_h1("4. Evolução dos Principais Indicadores")
    t4 = doc.add_table(rows=1, cols=8)
    headers4 = ["Mês", "Total a Pagar (MZN)", "Pago (MZN)", "Não Pago (MZN)", "Taxa Cobrança", "Faturados", "Pagos", "Não Pagos"]
    for i, h in enumerate(headers4):
        t4.rows[0].cells[i].text = h

    for r in resumo_mensal:
        row_cells = t4.add_row().cells
        row_cells[0].text = r["mes"]
        row_cells[1].text = formatar_num(r["total_pagar"])
        row_cells[2].text = formatar_num(r["pago"])
        row_cells[3].text = formatar_num(r["nao_pago"])
        row_cells[4].text = f"{r['taxa_cobranca']:.2f}%"
        row_cells[5].text = str(r["faturados"])
        row_cells[6].text = str(r["pagos_qtd"])
        row_cells[7].text = str(r["nao_pagos_qtd"])

    row_tot = t4.add_row().cells
    row_tot[0].text = "Acumulado"
    row_tot[1].text = formatar_num(tot_geral_pagar)
    row_tot[2].text = formatar_num(tot_geral_pago)
    row_tot[3].text = formatar_num(tot_geral_nao_pago)
    row_tot[4].text = f"{taxa_acumulada:.2f}%"
    row_tot[5].text = "—"
    row_tot[6].text = "—"
    row_tot[7].text = "—"
    _formatar_tabela_docx(t4, [2.2, 2.6, 2.4, 2.4, 2.0, 1.8, 1.7, 1.9])

    # 5. Análise do Desempenho
    add_h1("5. Análise do Desempenho")
    media_mensal = df_res["total_pagar"].mean()
    pico_row = df_res.loc[df_res["total_pagar"].idxmax()]
    var_clientes = ((ultimo["faturados"] - primeiro["faturados"]) / primeiro["faturados"] * 100) if primeiro["faturados"] > 0 else 0
    doc.add_paragraph(
        f"O período analisado registou uma faturação média mensal de {formatar_mzn(media_mensal)}. "
        f"O maior volume faturado ocorreu em {pico_row['mes']}, atingindo {formatar_mzn(pico_row['total_pagar'])} a pagar "
        f"e {formatar_mzn(pico_row['pago'])} efetivamente arrecadados ({pico_row['taxa_cobranca']:.2f}%)."
    )
    doc.add_paragraph(
        f"A base de clientes faturados variou de {primeiro['faturados']} clientes em {primeiro['mes']} para "
        f"{ultimo['faturados']} clientes em {ultimo['mes']} ({var_clientes:+.2f}%), exigindo maior capacidade operacional de cobrança."
    )

    # 6. Situação Financeira da Cobrança
    add_h1("6. Situação Financeira da Cobrança")
    doc.add_paragraph(
        f"Do montante global de {formatar_mzn(tot_geral_pagar)} faturado no período, a retenção em não pagamentos fixou-se em "
        f"{formatar_mzn(tot_geral_nao_pago)}. No último mês ({ultimo['mes']}), o saldo pendente atingiu {formatar_mzn(ultimo['nao_pago'])}, "
        f"pressionando o fluxo de caixa operacional e a capacidade de investimento do sistema."
    )

    # 7. Situação dos Clientes e Risco de Incumprimento
    add_h1("7. Situação dos Clientes e Risco de Incumprimento")
    doc.add_paragraph(
        f"Em {ultimo['mes']}, a proporção de clientes inadimplentes atingiu {ultimo['pct_nao_pagos']:.2f}% da carteira faturada "
        f"({ultimo['nao_pagos_qtd']} clientes sem pagamento registado)."
    )
    t7 = doc.add_table(rows=1, cols=3)
    for i, h in enumerate(["Mês", "% Clientes Pagos", "% Clientes Não Pagos"]):
        t7.rows[0].cells[i].text = h
    for r in resumo_mensal:
        rc = t7.add_row().cells
        rc[0].text = r["mes"]
        rc[1].text = f"{r['pct_pagos']:.2f}%"
        rc[2].text = f"{r['pct_nao_pagos']:.2f}%"
    _formatar_tabela_docx(t7, [5.0, 5.5, 5.5])

    # 8. Principais Devedores Acumulados
    add_h1(f"8. Principais Devedores Acumulados (Até {ultimo['mes']})")
    doc.add_paragraph(
        f"Com base na verificação dos registos individuais na folha mais recente ({ultimo['mes']}), destacam-se os 10 maiores saldos devedores:"
    )
    top_dev = (
        ultima_aba_df[ultima_aba_df["Status_Pagamento"] != "Pago"]
        .sort_values(by="T_Pagar_Planilha", ascending=False)
        .head(10)
    )
    t8 = doc.add_table(rows=1, cols=5)
    for i, h in enumerate(["ID", "Cliente", "Valor do Mês (MZN)", "Dívida Anterior (MZN)", "Total a Pagar (MZN)"]):
        t8.rows[0].cells[i].text = h
    for _, drow in top_dev.iterrows():
        rc = t8.add_row().cells
        rc[0].text = str(drow["ID"])
        rc[1].text = str(drow["Nome"])
        rc[2].text = formatar_num(float(drow["Valor"] or 0))
        rc[3].text = formatar_num(float(drow["Divida"] or 0))
        rc[4].text = formatar_num(float(drow["T_Pagar_Planilha"] or 0))
    _formatar_tabela_docx(t8, [1.8, 6.2, 3.0, 3.0, 3.0])

    # 9. Qualidade e Consistência dos Dados
    add_h1("9. Qualidade e Consistência dos Dados")
    t9 = doc.add_table(rows=1, cols=9)
    headers9 = ["Mês", "Registos", "Cons. < 0", "Cons. = 0", "Cons. Falta", "Valor Falta", "Soma Linhas", "Total Oficial", "Diferença"]
    for i, h in enumerate(headers9):
        t9.rows[0].cells[i].text = h
    for aba in abas:
        m = metas_por_aba[aba]
        rc = t9.add_row().cells
        rc[0].text = m["aba"]
        rc[1].text = str(m["registos_linhas"])
        rc[2].text = str(m["consumo_neg"])
        rc[3].text = str(m["consumo_zero"])
        rc[4].text = str(m["consumo_falta"])
        rc[5].text = str(m["valor_falta"])
        rc[6].text = formatar_num(m["soma_linhas"])
        rc[7].text = formatar_num(m["total_oficial"])
        rc[8].text = f"{m['diferenca']:+,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    _formatar_tabela_docx(t9, [1.8, 1.5, 1.5, 1.5, 1.6, 1.6, 2.5, 2.5, 2.5])

    doc.add_paragraph(
        f"A auditoria aos dados revela anomalias que exigem saneamento técnico, destacando-se {ultima_meta['consumo_neg']} "
        f"registos com consumo negativo e {ultima_meta['consumo_zero']} clientes com consumo nulo em {ultimo['mes']}."
    )

    # 10. Pontos Fortes
    add_h1("10. Pontos Fortes")
    for titulo_pf, desc_pf in [
        ("Crescimento Sustentado: ", "Manutenção e expansão contínua da carteira ativa de clientes faturados."),
        ("Estruturação dos Dados: ", "Registos mensais organizados por rua com histórico individual de leitura, consumo e dívida acumulada."),
        ("Potencial de Arrecadação: ", "Capacidade comprovada de recuperação financeira quando aplicadas rotinas ativas de cobrança."),
    ]:
        p = doc.add_paragraph(style="List Bullet")
        r = p.add_run(titulo_pf)
        r.bold = True
        p.add_run(desc_pf)

    # 11. Principais Problemas e Riscos
    add_h1("11. Principais Problemas e Riscos")
    t11 = doc.add_table(rows=1, cols=4)
    for i, h in enumerate(["Prioridade", "Problema", "Evidência", "Impacto"]):
        t11.rows[0].cells[i].text = h
    riscos = [
        ("Crítico", "Baixa taxa de cobrança", f"Taxa situou-se em {ultimo['taxa_cobranca']:.2f}% em {ultimo['mes']}.", "Comprometimento do fluxo de caixa e acúmulo de perdas."),
        ("Crítico", "Inadimplência elevada", f"{ultimo['nao_pagos_qtd']} clientes não pagos ({ultimo['pct_nao_pagos']:.2f}%).", "Risco de perda de liquidez financeira."),
        ("Alto", "Divergência de reconciliação", f"Diferença de {formatar_mzn(abs(ultima_meta['diferenca']))} entre linhas e total.", "Falha no controlo orçamental e relatórios imprecisos."),
        ("Alto", "Leituras com anomalia", f"{ultima_meta['consumo_neg']} consumos negativos em {ultimo['mes']}.", "Distorção no cálculo da faturação e do consumo real."),
        ("Médio", "Concentração de dívida", "Saldo expressivo acumulado nos 10 maiores devedores.", "Necessidade de provisionamento para créditos duvidosos."),
    ]
    for prio, prob, evid, imp in riscos:
        rc = t11.add_row().cells
        rc[0].text = prio
        rc[1].text = prob
        rc[2].text = evid
        rc[3].text = imp
    _formatar_tabela_docx(t11, [2.2, 4.0, 5.4, 5.4])

    # 12. Causas Prováveis a Investigar
    add_h1("12. Causas Prováveis a Investigar")
    for causa in [
        "Ineficiência nas rotinas de cobrança pós-vencimento.",
        "Falha na verificação no momento da introdução de leituras dos contadores (substituições/resets sem registo de acerto).",
        "Desfasamento entre as fórmulas de consolidação e a adição de novos clientes nas linhas individuais.",
        "Falta de política formalizada de corte de fornecimento para clientes com inadimplência recorrente.",
    ]:
        doc.add_paragraph(causa, style="List Bullet")

    # 13. Plano de Ação Recomendado
    add_h1("13. Plano de Ação Recomendado")
    t13 = doc.add_table(rows=1, cols=6)
    for i, h in enumerate(["Prioridade", "Ação", "Como Executar", "Responsável", "Prazo", "Resultado Esperado"]):
        t13.rows[0].cells[i].text = h
    acoes = [
        ("1", f"Recuperação de cobrança de {ultimo['mes']}", f"Notificar os {ultimo['nao_pagos_qtd']} clientes inadimplentes.", "Cobrança / Comercial", "0–15 dias", "Redução imediata do saldo pendente."),
        ("2", "Negociação dos grandes devedores", "Contactar os 10 maiores devedores para planos de prestação.", "Gestão / Comercial", "0–15 dias", "Recuperação de receitas acumuladas."),
        ("3", "Reconciliação do ficheiro Excel", "Corrigir fórmulas para eliminar diferenças entre linhas e totais.", "TI / Financeiro", "0–10 dias", "Consistência de 100% nos relatórios."),
        ("4", "Saneamento das leituras", "Auditar e corrigir registos de consumo negativo e nulo.", "Operações / Leitura", "0–30 dias", "Faturação correta do consumo real."),
        ("5", "Implementação de cortes/suspensões", "Aplicar avisos de suspensão a clientes com > 60 dias de atraso.", "Operações / Comercial", "15–45 dias", "Estabilização da inadimplência."),
    ]
    for a in acoes:
        rc = t13.add_row().cells
        for idx_c, val_c in enumerate(a):
            rc[idx_c].text = val_c
    _formatar_tabela_docx(t13, [1.6, 3.2, 4.2, 2.8, 2.0, 3.2])

    # 14. Indicadores de Desempenho Recomendados (KPIs)
    add_h1("14. Indicadores de Desempenho Recomendados (KPIs)")
    t14 = doc.add_table(rows=1, cols=4)
    for i, h in enumerate(["KPI", "Fórmula / Definição", "Frequência", "Meta Recomendada"]):
        t14.rows[0].cells[i].text = h
    kpis = [
        ("Taxa de Cobrança Mensal", "(Valor Pago ÷ Total a Pagar) × 100", "Mensal", "≥ 65,0%"),
        ("Proporção de Clientes Adimplentes", "(Clientes Pagos ÷ Clientes Faturados) × 100", "Mensal", "≥ 75,0%"),
        ("Divergência de Reconciliação", "Soma das Linhas − Total Oficial", "Mensal", "0,00 MZN"),
        ("Registos de Consumo Anómalo", "Nº de linhas com consumo < 0 sem justificação", "Mensal", "0 registos"),
    ]
    for k in kpis:
        rc = t14.add_row().cells
        for idx_c, val_c in enumerate(k):
            rc[idx_c].text = val_c
    _formatar_tabela_docx(t14, [4.5, 6.0, 2.5, 4.0])

    # 15. Plano de Prevenção
    add_h1("15. Plano de Prevenção")
    for prev in [
        "Travar o fecho mensal da planilha até que o somatório das linhas coincida com os totais de consolidação.",
        "Criar regras de validação no ficheiro para impedir a introdução de consumos negativos sem campo de observação obrigatório.",
        "Emitir relatórios semanais de acompanhamento de cobrança para evitar a acumulação de saldos devedores superiores a 30 dias.",
        "Normalizar os cabeçalhos de todas as abas para corresponderem exatamente ao mês de referência da faturação.",
    ]:
        doc.add_paragraph(prev, style="List Bullet")

    # 16. Gráficos
    add_h1("16. Gráficos")

    # Gráfico 1: Evolução Pago vs Não Pago + Taxa de Cobrança
    fig1, ax1 = plt.subplots(figsize=(8.2, 4.2), dpi=180)
    x = np.arange(len(df_res))
    w = 0.35
    ax1.bar(x - w / 2, df_res["pago"] / 1000.0, width=w, label="Pago (Mil MZN)", color="#1D4ED8")
    ax1.bar(x + w / 2, df_res["nao_pago"] / 1000.0, width=w, label="Não Pago (Mil MZN)", color="#DC2626")
    ax1.set_xticks(x)
    ax1.set_xticklabels(df_res["mes"], fontweight="bold")
    ax1.set_ylabel("Valores em Milhares de MZN", fontweight="bold")
    ax1.grid(axis="y", linestyle="--", alpha=0.5)
    ax2 = ax1.twinx()
    ax2.plot(x, df_res["taxa_cobranca"], color="#0F172A", marker="o", linewidth=2.2, label="Taxa Cobrança (%)")
    for i, txt in enumerate(df_res["taxa_cobranca"]):
        ax2.annotate(f"{txt:.1f}%", (x[i], df_res["taxa_cobranca"].iloc[i]), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=8, fontweight="bold", color="#0F172A")
    ax2.set_ylabel("Taxa de Cobrança (%)", fontweight="bold")
    ax2.set_ylim(0, 100)
    ax1.set_title(f"Evolução do Montante Pago vs. Pendente ({periodo_txt})", fontweight="bold", color="#1E3A8A")
    ax1.legend(loc="upper left", fontsize=8)
    fig1.tight_layout()
    buf_g1 = io.BytesIO()
    fig1.savefig(buf_g1, format="png")
    plt.close(fig1)
    doc.add_picture(buf_g1, width=Inches(6.2))

    # Gráfico 2: Evolução da Carteira de Clientes
    fig2, ax = plt.subplots(figsize=(8.2, 4.0), dpi=180)
    ax.plot(df_res["mes"], df_res["pagos_qtd"], marker="o", linewidth=2, color="#1D4ED8", label="Clientes Pagos (Adimplentes)")
    ax.plot(df_res["mes"], df_res["nao_pagos_qtd"], marker="s", linewidth=2, color="#DC2626", label="Clientes Não Pagos (Inadimplentes)")
    ax.plot(df_res["mes"], df_res["faturados"], marker="^", linestyle="--", linewidth=2, color="#0F172A", label="Total de Clientes Faturados")
    ax.set_ylabel("Número de Clientes", fontweight="bold")
    ax.set_title("Evolução da Carteira de Clientes: Adimplentes vs. Inadimplentes", fontweight="bold", color="#1E3A8A")
    ax.grid(True, linestyle="--", alpha=0.5)
    ax.legend(fontsize=8)
    fig2.tight_layout()
    buf_g2 = io.BytesIO()
    fig2.savefig(buf_g2, format="png")
    plt.close(fig2)
    doc.add_picture(buf_g2, width=Inches(6.2))

    # Gráfico 3: Top 5 Maiores Devedores
    top5 = top_dev.head(5).iloc[::-1]
    if not top5.empty:
        fig3, ax = plt.subplots(figsize=(8.2, 3.8), dpi=180)
        nomes_curtos = [n[:24] + "..." if len(n) > 24 else n for n in top5["Nome"]]
        div_ant = top5["Divida"].fillna(0).values
        val_mes = top5["Valor"].fillna(0).values
        ax.barh(nomes_curtos, div_ant, color="#DC2626", label="Dívida Anterior (MZN)")
        ax.barh(nomes_curtos, val_mes, left=div_ant, color="#F59E0B", label="Valor do Mês (MZN)")
        for i, total_v in enumerate(div_ant + val_mes):
            ax.text(total_v + 50, i, f"{total_v:,.0f} MZN".replace(",", "."), va="center", fontsize=8, fontweight="bold")
        ax.set_xlim(0, max(div_ant + val_mes) * 1.22 if len(div_ant) > 0 else 1000)
        ax.set_xlabel("Montante Devedor (MZN)", fontweight="bold")
        ax.set_title(f"Top 5 Maiores Devedores Acumulados (Até {ultimo['mes']})", fontweight="bold", color="#1E3A8A")
        ax.grid(axis="x", linestyle="--", alpha=0.5)
        ax.legend(loc="lower right", fontsize=8)
        fig3.tight_layout()
        buf_g3 = io.BytesIO()
        fig3.savefig(buf_g3, format="png")
        plt.close(fig3)
        doc.add_picture(buf_g3, width=Inches(6.2))

    # 17. Conclusão
    add_h1("17. Conclusão")
    doc.add_paragraph(
        f"A análise consolidada do período de {periodo_txt} de {ano_atual} demonstra o desempenho operacional da carteira de abastecimento de água, "
        f"evidenciando uma taxa de cobrança acumulada de {taxa_acumulada:.2f}% e um montante pendente de {formatar_mzn(tot_geral_nao_pago)}. "
        f"Para assegurar a sustentabilidade financeira, a gestão deve concentrar esforços na recuperação imediata dos créditos pendentes, "
        f"na negociação com os principais devedores e na correção das divergências de dados e leitura nas planilhas de controlo."
    )

    out_docx = io.BytesIO()
    doc.save(out_docx)
    return out_docx.getvalue()


# ==============================================================================
# 4. BARRA LATERAL E NAVEGAÇÃO
# ==============================================================================
with st.sidebar:
    st.markdown("## 💧 Gestão de Água")
    st.caption("Analisar · Controlar · Melhorar")
    st.markdown("---")

    arquivo_carregado = st.file_uploader(
        "Carregar planilha no modelo oficial (.xlsx)",
        type=["xlsx", "xls"],
        help="Suporta ficheiros com 1 mês (ex: Julho) ou vários meses (Janeiro a Junho/Julho)",
    )

    pagina = st.radio(
        "NAVEGAÇÃO",
        [
            "Painel inicial",
            "Relatório Executivo (Modelo)",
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
    st.caption("Versão 3.0.0 · Relatório Executivo")


# ==============================================================================
# 5. CABEÇALHO PRINCIPAL
# ==============================================================================
st.title("💧 Relatório de Gestão e Desempenho — Água")
st.markdown("**Análise das Faturas, Cobrança, Auditoria e Relatório Executivo Padronizado**")
st.markdown("---")

if arquivo_carregado is None:
    st.warning(
        "👈 Carregue a sua planilha Excel (ex: `Relatorio de Julho.xlsx` ou ficheiro semestral) na barra lateral esquerda."
    )
    st.stop()

file_bytes = arquivo_carregado.getvalue()
dados_por_aba, metas_por_aba = carregar_todas_abas(file_bytes)
abas_disponiveis = list(dados_por_aba.keys())

with st.sidebar:
    aba_selecionada = st.selectbox("Selecionar Mês / Aba:", abas_disponiveis, index=len(abas_disponiveis) - 1)
    df_aba_atual = dados_por_aba[aba_selecionada]
    meta_aba_atual = metas_por_aba[aba_selecionada]

    ruas_disponiveis = ["Todas as Ruas"] + sorted(df_aba_atual["Rua"].unique().tolist())
    rua_selecionada = st.selectbox("Filtrar por Rua / Zona:", ruas_disponiveis)

if rua_selecionada != "Todas as Ruas":
    df_view = df_aba_atual[df_aba_atual["Rua"] == rua_selecionada].copy()
else:
    df_view = df_aba_atual.copy()

df_auditoria_atual = gerar_auditoria(df_view)


# ==============================================================================
# 6. PÁGINAS DO SISTEMA
# ==============================================================================

if pagina == "Painel inicial":
    st.subheader(f"📊 Resumo Executivo — {aba_selecionada} ({rua_selecionada})")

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
    c7.metric("Taxa de Cobrança", f"{taxa_cobranca:.2f}%")
    c8.metric("Alertas de Auditoria", f"{len(df_auditoria_atual)} registos")

    st.markdown("### 📈 Top 10 Ruas por Facturação (MZN)")
    resumo_ruas = (
        df_view.groupby("Rua", as_index=False)
        .agg(
            Clientes=("ID", "count"),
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
    fig.update_layout(plot_bgcolor="#FFFFFF", paper_bgcolor="#FFFFFF", font=dict(color="#0F172A"))
    st.plotly_chart(fig, use_container_width=True)


elif pagina == "Relatório Executivo (Modelo)":
    st.subheader("📑 Relatório de Gestão e Desempenho (Estrutura Oficial)")
    st.info(
        "Este relatório segue exactamente as 17 secções do seu modelo oficial (Sumário Executivo, Objetivos, Metodologia, "
        "Evolução dos Indicadores, Desempenho, Cobrança, Risco de Incumprimento, Top 10 Devedores, Qualidade de Dados, "
        "Pontos Fortes, Riscos, Causas, Plano de Ação, KPIs, Prevenção, Gráficos e Conclusão)."
    )

    docx_bytes = gerar_relatorio_docx_completo(dados_por_aba, metas_por_aba, arquivo_carregado.name)
    st.download_button(
        label="📥 Descarregar Relatório Completo em Word (.docx)",
        data=docx_bytes,
        file_name=f"RELATORIO_DE_GESTAO_E_DESEMPENHO_{abas_disponiveis[0]}-{abas_disponiveis[-1]}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )

    st.markdown("---")
    # Pré-visualização das tabelas principais do modelo
    st.markdown("### 4. Evolução dos Principais Indicadores")
    linhas_ind = []
    for aba in abas_disponiveis:
        dfa = dados_por_aba[aba]
        tot_p = dfa["T_Pagar_Planilha"].fillna(0).sum()
        pag_v = dfa[dfa["Status_Pagamento"] == "Pago"]["T_Pagar_Planilha"].fillna(0).sum()
        nao_v = tot_p - pag_v
        tx = (pag_v / tot_p * 100) if tot_p > 0 else 0
        fat_q = len(dfa)
        pag_q = (dfa["Status_Pagamento"] == "Pago").sum()
        linhas_ind.append(
            {
                "Mês": aba,
                "Total a Pagar (MZN)": formatar_num(tot_p),
                "Pago (MZN)": formatar_num(pag_v),
                "Não Pago (MZN)": formatar_num(nao_v),
                "Taxa de Cobrança": f"{tx:.2f}%",
                "Faturados": fat_q,
                "Pagos": pag_q,
                "Não Pagos": fat_q - pag_q,
            }
        )
    st.dataframe(pd.DataFrame(linhas_ind), use_container_width=True)

    st.markdown(f"### 8. Principais Devedores Acumulados ({aba_selecionada})")
    top10_dev = (
        df_aba_atual[df_aba_atual["Status_Pagamento"] != "Pago"]
        .sort_values(by="T_Pagar_Planilha", ascending=False)[
            ["ID", "Nome", "Rua", "Valor", "Divida", "T_Pagar_Planilha"]
        ]
        .head(10)
    )
    st.dataframe(top10_dev, use_container_width=True)

    st.markdown("### 9. Qualidade e Consistência dos Dados")
    st.dataframe(pd.DataFrame(list(metas_por_aba.values())), use_container_width=True)


elif pagina == "Importação Excel":
    st.subheader("📥 Estrutura e Pré-visualização dos Dados Importados")
    st.info(
        f"Aba seleccionada: **{aba_selecionada}** | Clientes válidos: **{len(df_aba_atual)}** | Ruas identificadas: **{df_aba_atual['Rua'].nunique()}**"
    )
    st.dataframe(df_view, use_container_width=True, height=500)


elif pagina == "Auditoria":
    st.subheader("🔍 Auditoria de Inconsistências e Erros de Lançamento")
    if df_auditoria_atual.empty:
        st.success("✅ Nenhuma inconsistência encontrada nesta selecção!")
    else:
        st.warning(f"Foram encontrados **{len(df_auditoria_atual)} registos** com anomalias.")
        tipos_erro = [
            "Todos",
            "Leitura em falta",
            "Consumo negativo",
            "Total a Pagar divergente",
            "Consumo divergente",
            "consumo 0 m³",
        ]
        filtro_erro = st.selectbox("Filtrar por tipo de ocorrência:", tipos_erro)
        df_aud_filtrado = df_auditoria_atual.copy()
        if filtro_erro != "Todos":
            df_aud_filtrado = df_aud_filtrado[
                df_aud_filtrado["Inconsistências Detectadas"].str.contains(filtro_erro, case=False, na=False)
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
        fin_ruas["Total_Pagar"] > 0, (fin_ruas["Arrecadado_MZN"] / fin_ruas["Total_Pagar"]) * 100, 0
    ).round(2)
    st.dataframe(fin_ruas, use_container_width=True, height=450)


elif pagina == "Análise de consumo":
    st.subheader("🚰 Análise de Consumo de Água (m³)")
    df_consumo_valido = df_view[df_view["Consumo_Planilha"] >= 0].copy()
    c1, c2, c3 = st.columns(3)
    c1.metric("Consumo Médio por Cliente", f"{df_consumo_valido['Consumo_Planilha'].mean():.1f} m³")
    c2.metric("Consumo Máximo Registado", f"{df_consumo_valido['Consumo_Planilha'].max():.0f} m³")
    c3.metric("Clientes na Taxa Mínima (≤ 5 m³)", f"{(df_consumo_valido['Consumo_Planilha'] <= 5).sum()}")

    cons_ruas = (
        df_consumo_valido.groupby("Rua", as_index=False)
        .agg(Clientes=("ID", "count"), Consumo_Total_m3=("Consumo_Planilha", "sum"), Media_m3=("Consumo_Planilha", "mean"))
        .sort_values(by="Consumo_Total_m3", ascending=False)
    )
    fig_cons = px.bar(
        cons_ruas.head(15), x="Rua", y="Consumo_Total_m3", title="Top 15 Ruas por Volume de Consumo (m³)", color_discrete_sequence=["#0284C7"]
    )
    fig_cons.update_layout(plot_bgcolor="#FFFFFF", paper_bgcolor="#FFFFFF", font=dict(color="#0F172A"))
    st.plotly_chart(fig_cons, use_container_width=True)


elif pagina == "Relatório detalhado":
    st.subheader("📋 Consulta Individual e Detalhada de Clientes")
    busca = st.text_input("Pesquisar por Nome, Código (ex: AS-01) ou Contacto:")
    estado_filtro = st.multiselect(
        "Filtrar por Estado:", options=df_view["Estado"].unique().tolist(), default=df_view["Estado"].unique().tolist()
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
    st.subheader("📤 Exportação de Relatórios (Word, Excel e CSV)")
    st.write("Descarregue o Relatório Executivo formatado em Word (.docx) ou os dados auditados em Excel/CSV.")

    docx_bytes = gerar_relatorio_docx_completo(dados_por_aba, metas_por_aba, arquivo_carregado.name)

    buffer_excel = io.BytesIO()
    with pd.ExcelWriter(buffer_excel, engine="openpyxl") as writer:
        df_aba_atual.to_excel(writer, sheet_name="Base_Limpa", index=False)
        if not df_auditoria_atual.empty:
            df_auditoria_atual.to_excel(writer, sheet_name="Auditoria_Erros", index=False)

    col1, col2, col3 = st.columns(3)
    with col1:
        st.download_button(
            label="📝 Relatório Executivo Oficial (.docx)",
            data=docx_bytes,
            file_name=f"RELATORIO_DE_GESTAO_E_DESEMPENHO_{abas_disponiveis[0]}-{abas_disponiveis[-1]}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
    with col2:
        st.download_button(
            label="📊 Base Auditada (.xlsx)",
            data=buffer_excel.getvalue(),
            file_name=f"Base_Auditada_{aba_selecionada}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    with col3:
        csv_auditoria = df_auditoria_atual.to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            label="📄 Erros de Auditoria (.csv)",
            data=csv_auditoria,
            file_name=f"Auditoria_{aba_selecionada}.csv",
            mime="text/csv",
        )
