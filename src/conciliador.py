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

from pathlib import Path
import pandas as pd


def conciliar_dataframes(
    df_a: pd.DataFrame,
    df_b: pd.DataFrame,
    comparar_valor: bool = True,
    tolerancia_valor: float = 0.01,
) -> pd.DataFrame:
    """Cruza duas bases normalizadas com tolerância de valor e alerta de duplicidade."""
    contagem_a = df_a["chave_limpa"].value_counts().rename("qtd_base_a")
    contagem_b = df_b["chave_limpa"].value_counts().rename("qtd_base_b")

    a_prep = df_a.copy()
    b_prep = df_b.copy()

    a_prep["qtd_base_a"] = a_prep["chave_limpa"].map(contagem_a).fillna(0).astype(int)
    b_prep["qtd_base_b"] = b_prep["chave_limpa"].map(contagem_b).fillna(0).astype(int)

    merged = pd.merge(
        a_prep,
        b_prep,
        on="chave_limpa",
        how="outer",
        suffixes=("_a", "_b"),
    )

    situacoes: list[str] = []
    motivos: list[str] = []

    for _, linha in merged.iterrows():
        tem_a = pd.notna(linha.get("status_a")) or pd.notna(linha.get("valor_a"))
        tem_b = pd.notna(linha.get("status_b")) or pd.notna(linha.get("valor_b"))

        qtd_a = int(linha["qtd_base_a"]) if pd.notna(linha.get("qtd_base_a")) else 0
        qtd_b = int(linha["qtd_base_b"]) if pd.notna(linha.get("qtd_base_b")) else 0
        alerta_duplicidade = ""
        if qtd_a > 1 or qtd_b > 1:
            alerta_duplicidade = f" [ALERTA: chave repetida A={qtd_a}x, B={qtd_b}x]"

        if tem_a and not tem_b:
            situacoes.append("SO_NA_BASE_A")
            motivos.append(f"Registro presente apenas na Base A.{alerta_duplicidade}")
            continue

        if tem_b and not tem_a:
            situacoes.append("SO_NA_BASE_B")
            motivos.append(f"Registro presente apenas na Base B.{alerta_duplicidade}")
            continue

        status_a = str(linha.get("status_a", "")).strip()
        status_b = str(linha.get("status_b", "")).strip()
        status_igual = status_a == status_b

        valor_igual = True
        diferenca_valor = 0.0
        if comparar_valor:
            val_a = linha.get("valor_a")
            val_b = linha.get("valor_b")
            if pd.notna(val_a) and pd.notna(val_b):
                diferenca_valor = abs(float(val_a) - float(val_b))
                valor_igual = diferenca_valor <= tolerancia_valor
            else:
                valor_igual = pd.isna(val_a) and pd.isna(val_b)

        if not status_igual and not valor_igual:
            situacoes.append("DIVERGENCIA_STATUS")
            motivos.append(
                f"Status difere ('{status_a}' vs '{status_b}') e valor difere em R$ {diferenca_valor:.2f} (tol. R$ {tolerancia_valor:.2f}).{alerta_duplicidade}"
            )
        elif not status_igual:
            situacoes.append("DIVERGENCIA_STATUS")
            motivos.append(
                f"Status difere ('{status_a}' vs '{status_b}').{alerta_duplicidade}"
            )
        elif comparar_valor and not valor_igual:
            situacoes.append("DIVERGENCIA_VALOR")
            motivos.append(
                f"Valor difere em R$ {diferenca_valor:.2f}, acima da tolerância de R$ {tolerancia_valor:.2f}.{alerta_duplicidade}"
            )
        else:
            situacoes.append("OK")
            if comparar_valor and diferenca_valor > 0:
                motivos.append(
                    f"Conferido com diferença de R$ {diferenca_valor:.2f} dentro da tolerância de R$ {tolerancia_valor:.2f}.{alerta_duplicidade}"
                )
            else:
                motivos.append(f"Chave, status e valor conferem.{alerta_duplicidade}")

    merged["situacao"] = situacoes
    merged["motivo"] = motivos
    return merged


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