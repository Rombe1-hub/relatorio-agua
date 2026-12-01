import io
import numpy as np
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Relatório de Água",
    page_icon="💧",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.title("💧 Relatório de Gestão de Água")
st.caption("Carrega a planilha mensal (.xlsx) para gerar o diagnóstico e as soluções.")

uploaded_file = st.file_uploader("Escolher ficheiro Excel (.xlsx)", type=["xlsx"])


def processar_planilha(file_bytes: bytes, nome_aba: str) -> pd.DataFrame:
  xls = pd.ExcelFile(io.BytesIO(file_bytes))
  df_raw = pd.read_excel(xls, sheet_name=nome_aba)

  df = df_raw.copy()
  df["rua"] = df["CLIENTES"].ffill()

  # Filtra linhas onde a coluna de ID numérico está preenchida
  clientes = df[pd.to_numeric(df["Unnamed: 1"], errors="coerce").notna()].copy()

  mapa = {
      "Unnamed: 1": "id_num",
      "Unnamed: 2": "codigo",
      "Unnamed: 3": "nome",
      "Unnamed: 5": "contacto",
      "Unnamed: 7": "l_anterior",
      "Unnamed: 8": "l_actual",
      "Unnamed: 9": "consumo",
      "Unnamed: 10": "valor",
      "Unnamed: 11": "divida",
      "Unnamed: 12": "t_pagar",
      "Unnamed: 13": "obs",
      "Unnamed: 18": "estado",
      "Unnamed: 19": "nota_extra",
  }
  clientes = clientes.rename(columns={k: v for k, v in mapa.items() if k in clientes.columns})

  for col in ["l_anterior", "l_actual", "consumo", "valor", "divida", "t_pagar"]:
    if col in clientes.columns:
      clientes[col] = pd.to_numeric(clientes[col], errors="coerce")

  clientes["estado_limpo"] = (
      clientes.get("estado", pd.Series(dtype=str))
      .astype(str)
      .str.strip()
      .str.lower()
      .replace({"nan": "não informado", "supenso": "suspenso"})
  )

  clientes["pago_flag"] = (
      clientes.get("obs", pd.Series(dtype=str))
      .astype(str)
      .str.strip()
      .str.lower()
      .str.contains("pag", na=False)
  )

  clientes["consumo_negativo"] = clientes["consumo"] < 0
  clientes["sem_leitura_actual"] = clientes["l_actual"].isna()
  clientes["sem_contacto"] = (
      clientes.get("contacto", pd.Series(dtype=str)).isna()
      | (clientes.get("contacto", pd.Series(dtype=str)).astype(str).str.strip() == "")
  )

  return clientes


if uploaded_file is not None:
  file_bytes = uploaded_file.getvalue()
  abas = pd.ExcelFile(io.BytesIO(file_bytes)).sheet_names
  aba_escolhida = st.selectbox("Aba da planilha", abas)

  df_cli = processar_planilha(file_bytes, aba_escolhida)

  total_clientes = len(df_cli)
  total_valor = df_cli["valor"].sum(skipna=True)
  total_divida = df_cli["divida"].sum(skipna=True)
  total_pagar = df_cli["t_pagar"].sum(skipna=True)
  consumo_bruto = df_cli["consumo"].sum(skipna=True)
  consumo_valido = df_cli.loc[df_cli["consumo"] >= 0, "consumo"].sum(skipna=True)

  n_neg = int(df_cli["consumo_negativo"].sum())
  n_sem_la = int(df_cli["sem_leitura_actual"].sum())
  n_sem_tel = int(df_cli["sem_contacto"].sum())
  n_pagos = int(df_cli["pago_flag"].sum())

  col1, col2 = st.columns(2)
  col1.metric("Clientes", f"{total_clientes}")
  col2.metric("Total a Pagar", f"{total_pagar:,.0f} MZN")

  col3, col4 = st.columns(2)
  col3.metric("Dívida Acumulada", f"{total_divida:,.0f} MZN")
  col4.metric("Marcados como Pagos", f"{n_pagos}")

  tab1, tab2, tab3 = st.tabs(["📄 Relatório", "🏘️ Por Rua", "⚠️ Auditoria"])

  relatorio_txt = f"""RELATÓRIO DE SITUAÇÃO E SOLUÇÕES — GESTÃO DE ÁGUA ({aba_escolhida})

1. DIAGNÓSTICO GERAL
- Clientes analisados: {total_clientes}
- Consumo bruto: {consumo_bruto:,.1f} m³ | Consumo válido (>= 0): {consumo_valido:,.1f} m³
- Valor facturado no período: {total_valor:,.0f} MZN
- Dívida anterior acumulada: {total_divida:,.0f} MZN
- Total a pagar: {total_pagar:,.0f} MZN (registos com indicação de pagamento: {n_pagos})

2. INCONSISTÊNCIAS E ALERTAS NOS DADOS
- Consumo negativo: {n_neg} registos
- Leitura actual em falta: {n_sem_la} registos
- Sem contacto telefónico: {n_sem_tel} registos

3. SOLUÇÕES RECOMENDADAS
- Evitar calcular consumo quando a leitura actual estiver em branco (marcar como leitura pendente/estimada para não gerar consumo negativo).
- Priorizar cobrança nas ruas com maior saldo em aberto e actualizar contactos em falta ou inválidos.
- Padronizar estados (activo, suspenso, corte) e separar notas de cobrança em campo próprio.
"""

  with tab1:
    st.text_area("Pré-visualização do Relatório", relatorio_txt, height=340)
    st.download_button(
        label="⬇️ Baixar Relatório (.txt)",
        data=relatorio_txt.encode("utf-8"),
        file_name=f"relatorio_agua_{aba_escolhida.lower()}.txt",
        mime="text/plain",
    )

  with tab2:
    por_rua = (
        df_cli.groupby("rua", dropna=False)
        .agg(
            clientes=("nome", "count"),
            consumo_valido=("consumo", lambda s: s[s >= 0].sum()),
            valor_mzn=("valor", "sum"),
            divida_mzn=("divida", "sum"),
            a_pagar_mzn=("t_pagar", "sum"),
            negativos=("consumo_negativo", "sum"),
        )
        .sort_values("a_pagar_mzn", ascending=False)
    )
    st.dataframe(por_rua, use_container_width=True)

  with tab3:
    anomalias = df_cli[
        df_cli["consumo_negativo"] | df_cli["sem_leitura_actual"] | df_cli["sem_contacto"]
    ][["codigo", "nome", "rua", "contacto", "l_anterior", "l_actual", "consumo", "t_pagar"]]
    st.write(f"Total de registos com algum alerta: {len(anomalias)}")
    st.dataframe(anomalias, use_container_width=True)
