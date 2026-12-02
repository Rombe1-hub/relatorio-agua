import pandas as pd
from auditoria import auditar_planilha

def test_auditoria_encontra_duplicacao_e_inconsistencia():
    df = pd.DataFrame({
        "Registo": ["A", "B", "B"],
        "Valor faturado": [1000, 1500, 1500],
        "Valor liquidado": [700, 500, 500],
        "Valor pendente": [300, 800, 800],
        "Consumo": [10, None, None],
    })
    result = auditar_planilha(df)
    assert "Duplicações" in result["Categoria"].values
    assert "Dados em falta" in result["Categoria"].values
    assert not result.empty

def test_planilha_vazia():
    result = auditar_planilha(pd.DataFrame())
    assert "Estrutura" in result["Categoria"].values
