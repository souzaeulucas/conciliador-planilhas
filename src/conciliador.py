import pandas as pd


def conciliar_dataframes(
    df_a: pd.DataFrame,
    df_b: pd.DataFrame,
    comparar_valor: bool = False,
) -> pd.DataFrame:
    """Cruza dois DataFrames normalizados por chave_limpa e classifica divergências."""
    colunas_a = ["chave_limpa", "status_limpo"] + (
        ["valor_limpo"] if comparar_valor and "valor_limpo" in df_a.columns else []
    )
    colunas_b = ["chave_limpa", "status_limpo"] + (
        ["valor_limpo"] if comparar_valor and "valor_limpo" in df_b.columns else []
    )

    base_a = df_a[colunas_a].drop_duplicates(subset=["chave_limpa"]).copy()
    base_b = df_b[colunas_b].drop_duplicates(subset=["chave_limpa"]).copy()

    mesclado = pd.merge(
        base_a,
        base_b,
        on="chave_limpa",
        how="outer",
        suffixes=("_a", "_b"),
        indicator=True,
    )

    situacoes: list[str] = []
    motivos: list[str] = []

    for _, linha in mesclado.iterrows():
        lado = linha["_merge"]

        if lado == "left_only":
            situacoes.append("SO_NA_BASE_A")
            motivos.append("Registro presente apenas na Base A.")
            continue

        if lado == "right_only":
            situacoes.append("SO_NA_BASE_B")
            motivos.append("Registro presente apenas na Base B.")
            continue

        status_a = linha.get("status_limpo_a", "")
        status_b = linha.get("status_limpo_b", "")

        if status_a != status_b:
            situacoes.append("DIVERGENCIA_STATUS")
            motivos.append(f"Status diferente: Base A='{status_a}' vs Base B='{status_b}'.")
            continue

        if comparar_valor and "valor_limpo_a" in mesclado.columns and "valor_limpo_b" in mesclado.columns:
            valor_a = float(linha.get("valor_limpo_a", 0.0))
            valor_b = float(linha.get("valor_limpo_b", 0.0))
            if round(valor_a, 2) != round(valor_b, 2):
                situacoes.append("DIVERGENCIA_VALOR")
                motivos.append(f"Valor diferente: Base A={valor_a:.2f} vs Base B={valor_b:.2f}.")
                continue

        situacoes.append("OK")
        motivos.append("Chave e dados conferem entre Base A e Base B.")

    mesclado["situacao"] = situacoes
    mesclado["motivo"] = motivos
    return mesclado.drop(columns=["_merge"])

from pathlib import Path


def exportar_por_abas(df_resultado: pd.DataFrame, caminho_saida: str | Path) -> None:
    """Exporta o resultado da conciliação em abas organizadas no Excel."""
    destino = Path(caminho_saida)
    destino.parent.mkdir(parents=True, exist_ok=True)

    abas: dict[str, pd.DataFrame] = {
        "Resumo_Geral": df_resultado,
        "Divergencias": df_resultado[
            df_resultado["situacao"].isin(["DIVERGENCIA_STATUS", "DIVERGENCIA_VALOR"])
        ],
        "So_Na_Base_A": df_resultado[df_resultado["situacao"] == "SO_NA_BASE_A"],
        "So_Na_Base_B": df_resultado[df_resultado["situacao"] == "SO_NA_BASE_B"],
        "OK": df_resultado[df_resultado["situacao"] == "OK"],
    }

    with pd.ExcelWriter(destino, engine="openpyxl") as writer:
        for nome_aba, dados_aba in abas.items():
            dados_aba.to_excel(writer, sheet_name=nome_aba[:31], index=False)