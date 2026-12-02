import re
import unicodedata
from io import BytesIO
import pandas as pd
from openpyxl import load_workbook

ERROS_EXCEL = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}

def normalizar(valor):
    texto = str(valor).strip().lower()
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", texto)

def adicionar(lista, categoria, gravidade, local, descricao, recomendacao):
    lista.append({
        "Categoria": categoria, "Gravidade": gravidade,
        "Localização": local, "Problema identificado": descricao,
        "Recomendação": recomendacao, "Estado": "Por analisar"
    })

def detetar_colunas(df):
    norm = {normalizar(c): c for c in df.columns}
    aliases = {
        "Faturado": ["valor faturado", "total faturado", "a pagar", "valor a pagar", "faturacao"],
        "Liquidado": ["valor liquidado", "total liquidado", "valor pago", "liquidado"],
        "Pendente": ["valor pendente", "total pendente", "em falta", "divida", "pendente"]
    }
    result = {}
    for key, terms in aliases.items():
        result[key] = next((col for n, col in norm.items()
                            if any(normalizar(t) in n for t in terms)), None)
    return result

def resumo_auditoria(df):
    return df["Gravidade"].value_counts().to_dict() if not df.empty else {}

def auditar_planilha(df, ficheiro_bytes=None, folha=None, extensao=".xlsx"):
    problemas = []
    if df is None or df.empty:
        adicionar(problemas, "Estrutura", "Alta", "Planilha",
                  "A folha não contém registos.", "Confirmar a folha e a linha do cabeçalho.")
        return pd.DataFrame(problemas)

    # Cabeçalhos duplicados (Pandas pode renomear automaticamente alguns)
    cols = [str(c).strip() for c in df.columns]
    for nome in set(cols):
        if cols.count(nome) > 1:
            adicionar(problemas, "Estrutura", "Alta", nome,
                      "Existem cabeçalhos repetidos.",
                      "Renomear os cabeçalhos e confirmar a origem dos campos.")

    for col in df.columns:
        if df[col].isna().all():
            adicionar(problemas, "Dados em falta", "Média", str(col),
                      "A coluna está completamente vazia.",
                      "Confirmar se a coluna deveria conter dados.")
        missing = int(df[col].isna().sum())
        if missing and not df[col].isna().all():
            adicionar(problemas, "Dados em falta", "Média", str(col),
                      f"{missing} células sem valor.",
                      "Consultar os registos de origem; não preencher por estimativa.")
        if df[col].dtype == "object":
            s = df[col].dropna().astype(str)
            spaces = int((s != s.str.strip()).sum())
            if spaces:
                adicionar(problemas, "Formatação", "Baixa", str(col),
                          f"{spaces} valores têm espaços no início ou no fim.",
                          "Verificar e normalizar os espaços, preservando o original.")

    dup = df.duplicated(keep=False)
    if dup.any():
        adicionar(problemas, "Duplicações", "Alta", "Linhas",
                  f"{int(dup.sum())} linhas pertencem a grupos duplicados.",
                  "Comparar os registos e confirmar se são duplicações reais.")

    # Números em texto: assinala sem converter nem alterar
    for col in df.select_dtypes(include=["object"]).columns:
        s = df[col].dropna().astype(str).str.strip()
        if len(s) >= 3:
            parsed = pd.to_numeric(s.str.replace(",", ".", regex=False), errors="coerce")
            if parsed.notna().mean() >= 0.8:
                adicionar(problemas, "Inconsistência", "Média", str(col),
                          "A maioria dos valores parece numérica, mas está armazenada como texto.",
                          "Confirmar separador decimal e milhares antes de converter.")

        bad = int(df[col].astype(str).str.upper().isin(ERROS_EXCEL).sum())
        if bad:
            adicionar(problemas, "Fórmulas", "Alta", str(col),
                      f"Foram encontrados {bad} erros Excel visíveis.",
                      "Verificar as fórmulas e referências nas células de origem.")

    # Coerência: faturado = liquidado + pendente, apenas se colunas reconhecidas
    financial = detetar_colunas(df)
    if all(financial.values()):
        vals = {}
        for key, col in financial.items():
            vals[key] = pd.to_numeric(df[col], errors="coerce")
        valid = pd.concat(vals, axis=1).notna().all(axis=1)
        diff = (vals["Faturado"] - vals["Liquidado"] - vals["Pendente"]).abs()
        wrong = int(((diff > 0.01) & valid).sum())
        if wrong:
            adicionar(problemas, "Inconsistência financeira", "Alta",
                      "Faturado / Liquidado / Pendente",
                      f"{wrong} registos não respeitam faturado = liquidado + pendente.",
                      "Conferir os valores, descontos, ajustes e arredondamentos aplicáveis.")

    # Inspeção de fórmulas no XLSX: apenas lê fórmulas e valores em cache
    if ficheiro_bytes and extensao.lower() == ".xlsx":
        try:
            bio = BytesIO(ficheiro_bytes)
            wb_f = load_workbook(bio, data_only=False, read_only=True)
            bio.seek(0)
            wb_v = load_workbook(bio, data_only=True, read_only=True)
            sheet = folha if folha in wb_f.sheetnames else wb_f.sheetnames[0]
            ws_f, ws_v = wb_f[sheet], wb_v[sheet]
            formulas, no_cache, formula_errors = 0, 0, 0
            for row in ws_f.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and cell.value.startswith("="):
                        formulas += 1
                        cached = ws_v[cell.coordinate].value
                        if cached is None:
                            no_cache += 1
                        elif isinstance(cached, str) and cached.upper() in ERROS_EXCEL:
                            formula_errors += 1
            if no_cache:
                adicionar(problemas, "Fórmulas", "Média", sheet,
                          f"{no_cache} fórmulas não têm resultado guardado em cache.",
                          "Abrir no Excel, recalcular e guardar; a biblioteca não calcula fórmulas.")
            if formula_errors:
                adicionar(problemas, "Fórmulas", "Alta", sheet,
                          f"{formula_errors} fórmulas têm erros no resultado guardado.",
                          "Verificar referências, divisões e argumentos das fórmulas.")
        except Exception as exc:
            adicionar(problemas, "Fórmulas", "Baixa", "Ficheiro",
                      f"Não foi possível inspecionar fórmulas ({type(exc).__name__}).",
                      "Verificar se o ficheiro XLSX está íntegro.")
    elif extensao.lower() == ".xls":
        adicionar(problemas, "Limitação técnica", "Baixa", "Ficheiro XLS",
                  "A inspeção direta de fórmulas é suportada nesta versão para XLSX.",
                  "Guardar uma cópia em XLSX para análise das fórmulas.")

    return pd.DataFrame(problemas, columns=[
        "Categoria", "Gravidade", "Localização",
        "Problema identificado", "Recomendação", "Estado"
    ])
