
import re
import unicodedata
import pandas as pd
from openpyxl import load_workbook
from io import BytesIO


def normalizar(texto):
    texto = str(texto).strip().lower()
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(
        c for c in texto
        if not unicodedata.combining(c)
    )
    return re.sub(r"\s+", " ", texto)


def adicionar(problemas, categoria, gravidade, local,
              descricao, recomendacao):
    problemas.append({
        "Categoria": categoria,
        "Gravidade": gravidade,
        "Localização": local,
        "Problema identificado": descricao,
        "Recomendação": recomendacao,
        "Estado": "Por analisar"
    })


def auditar_planilha(df, ficheiro_bytes=None, folha=None,
                     extensao=".xlsx"):

    problemas = []

    if df is None or df.empty:
        adicionar(
            problemas, "Estrutura", "Alta", "Planilha",
            "A planilha não contém registos.",
            "Verificar se a folha selecionada contém dados."
        )
        return pd.DataFrame(problemas)

    # 1. Verificar nomes de colunas duplicados
    nomes = [str(c).strip() for c in df.columns]

    for nome in set(nomes):
        if nomes.count(nome) > 1:
            adicionar(
                problemas, "Estrutura", "Alta", nome,
                "Existem colunas com o mesmo nome.",
                "Renomear as colunas para evitar ambiguidades."
            )

    # 2. Verificar colunas totalmente vazias
    for coluna in df.columns:
        if df[coluna].isna().all():
            adicionar(
                problemas, "Dados em falta", "Média",
                str(coluna),
                "A coluna está completamente vazia.",
                "Confirmar se a coluna deve conter informação."
            )

    # 3. Verificar células vazias
    for coluna in df.columns:
        quantidade = int(df[coluna].isna().sum())

        if quantidade > 0:
            adicionar(
                problemas, "Dados em falta", "Média",
                str(coluna),
                f"Foram encontradas {quantidade} células vazias.",
                "Verificar os registos e confirmar se os dados são necessários."
            )

    # 4. Verificar linhas duplicadas
    duplicados = df.duplicated(keep=False)
    quantidade = int(duplicados.sum())

    if quantidade > 0:
        adicionar(
            problemas, "Duplicações", "Alta", "Registos",
            f"Foram identificadas {quantidade} linhas "
            "envolvidas em duplicações.",
            "Comparar os registos antes de decidir se algum deve ser removido."
        )

    # 5. Verificar espaços desnecessários
    for coluna in df.select_dtypes(include=["object"]).columns:
        serie = df[coluna].dropna().astype(str)
        quantidade = int(
            (serie != serie.str.strip()).sum()
        )

        if quantidade > 0:
            adicionar(
                problemas, "Formatação", "Baixa", str(coluna),
                f"{quantidade} valores apresentam espaços "
                "no início ou no fim.",
                "Normalizar os espaços após confirmar os valores originais."
            )

    # 6. Verificar números armazenados como texto
    for coluna in df.select_dtypes(include=["object"]).columns:
        serie = df[coluna].dropna().astype(str).str.strip()

        if len(serie) == 0:
            continue

        conversao = pd.to_numeric(
            serie.str.replace(",", ".", regex=False),
            errors="coerce"
        )

        quantidade = int(conversao.notna().sum())

        if quantidade > 0 and quantidade / len(serie) >= 0.8:
            adicionar(
                problemas, "Inconsistência", "Média",
                str(coluna),
                f"A coluna contém {quantidade} valores "
                "numéricos armazenados como texto.",
                "Verificar o formato e a separação decimal antes de converter."
            )

    # 7. Verificar erros do Excel presentes nos dados
    erros_excel = [
        "#REF!", "#DIV/0!", "#VALUE!", "#NAME?",
        "#N/A", "#NUM!", "#NULL!"
    ]

    for coluna in df.columns:
        if df[coluna].dtype == "object":
            mascara = df[coluna].astype(str).str.upper().isin(erros_excel)
            quantidade = int(mascara.sum())

            if quantidade:
                adicionar(
                    problemas, "Fórmulas", "Alta", str(coluna),
                    f"Foram encontrados {quantidade} erros "
                    "do Excel nos valores.",
                    "Abrir as células originais no Excel e verificar as fórmulas."
                )

    # 8. Verificar relações financeiras conhecidas
    colunas = {
        normalizar(c): c for c in df.columns
    }

    def localizar(alternativas):
        for alternativa in alternativas:
            if alternativa in colunas:
                return colunas[alternativa]
        return None

    faturado = localizar([
        "valor faturado", "total faturado", "a pagar"
    ])
    liquidado = localizar([
        "valor liquidado", "total liquidado", "valor pago"
    ])
    pendente = localizar([
        "valor pendente", "total pendente", "em divida"
    ])

    if faturado and liquidado and pendente:
        try:
            valores = df[
                [faturado, liquidado, pendente]
            ].apply(pd.to_numeric, errors="coerce")

            validos = valores.notna().all(axis=1)

            diferencas = (
                valores[faturado]
                - valores[liquidado]
                - valores[pendente]
            ).abs()

            quantidade = int(
                ((diferencas > 0.01) & validos).sum()
            )

            if quantidade > 0:
                adicionar(
                    problemas, "Inconsistência financeira", "Alta",
                    "Faturação e cobrança",
                    f"{quantidade} registos não respeitam "
                    "a relação faturado = liquidado + pendente.",
                    "Conferir os valores de cada registo e as regras "
                    "de arredondamento."
                )

        except Exception:
            adicionar(
                problemas, "Auditoria financeira", "Média",
                "Faturação",
                "Não foi possível verificar a relação financeira.",
                "Confirmar os formatos das três colunas."
            )

    # 9. Verificar fórmulas em ficheiros XLSX
    if ficheiro_bytes and extensao.lower() == ".xlsx":
        try:
            arquivo = BytesIO(ficheiro_bytes)

            wb_formulas = load_workbook(
                arquivo, data_only=False
            )

            arquivo.seek(0)

            wb_valores = load_workbook(
                arquivo, data_only=True
            )

            nome_folha = folha or wb_formulas.sheetnames[0]

            if nome_folha in wb_formulas.sheetnames:
                ws = wb_formulas[nome_folha]
                ws_valores = wb_valores[nome_folha]

                sem_resultado = 0
                formulas_encontradas = 0
                erros_formula = 0

                for linha in ws.iter_rows():
                    for celula in linha:
                        if (
                            isinstance(celula.value, str)
                            and celula.value.startswith("=")
                        ):
                            formulas_encontradas += 1

                            resultado = ws_valores[
                                celula.coordinate
                            ].value

                            if resultado is None:
                                sem_resultado += 1

                            elif (
                                isinstance(resultado, str)
                                and resultado.upper() in erros_excel
                            ):
                                erros_formula += 1

                if sem_resultado:
                    adicionar(
                        problemas, "Fórmulas", "Média",
                        nome_folha,
                        f"{sem_resultado} fórmulas não apresentam "
                        "resultado guardado em cache.",
                        "Recalcular a planilha no Excel e guardar novamente."
                    )

                if erros_formula:
                    adicionar(
                        problemas, "Fórmulas", "Alta",
                        nome_folha,
                        f"{erros_formula} fórmulas apresentam erros.",
                        "Verificar referências, divisões e argumentos das fórmulas."
                    )

        except Exception:
            adicionar(
                problemas, "Fórmulas", "Média", "Ficheiro",
                "Não foi possível examinar as fórmulas da folha.",
                "Verificar a integridade do ficheiro Excel."
            )

    elif extensao.lower() == ".xls":
        adicionar(
            problemas, "Limitação técnica", "Baixa", "Ficheiro XLS",
            "A inspeção direta de fórmulas está disponível apenas para XLSX.",
            "Guardar uma cópia em formato XLSX para examinar as fórmulas."
        )

    # Resultado final
    return pd.DataFrame(problemas)
