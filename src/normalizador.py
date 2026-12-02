import pandas as pd


def limpar_texto(serie: pd.Series) -> pd.Series:
    """Padroniza strings removendo espaços extras e uniformizando caixa."""
    return (
        serie.fillna("")
        .astype(str)
        .str.strip()
        .str.upper()
    )


def normalizar_dataframe(
    df: pd.DataFrame,
    coluna_chave: str,
    coluna_status: str,
    coluna_valor: str | None = None,
) -> pd.DataFrame:
    """Padroniza nomes de colunas e prepara chave, status e valor para conciliação."""
    resultado = df.copy()
    resultado.columns = [str(col).strip().lower() for col in resultado.columns]

    chave = coluna_chave.strip().lower()
    status = coluna_status.strip().lower()

    resultado["chave_limpa"] = limpar_texto(resultado[chave])
    resultado["status_limpo"] = limpar_texto(resultado[status])

    if coluna_valor:
        valor = coluna_valor.strip().lower()
        resultado["valor_limpo"] = pd.to_numeric(resultado[valor], errors="coerce").fillna(0.0)

    return resultado

from pathlib import Path


def carregar_planilha(caminho_arquivo: str | Path, separador_csv: str = ";") -> pd.DataFrame:
    """Carrega um arquivo .xlsx ou .csv de forma segura."""
    caminho = Path(caminho_arquivo)

    if not caminho.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {caminho}")

    extensao = caminho.suffix.lower()

    if extensao == ".xlsx":
        return pd.read_excel(caminho)
    if extensao == ".csv":
        try:
            return pd.read_csv(caminho, sep=separador_csv)
        except Exception:
            return pd.read_csv(caminho, sep=",")

    raise ValueError(f"Formato não suportado ('{extensao}'). Use .xlsx ou .csv.")