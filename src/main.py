from pathlib import Path
from conciliador import conciliar_dataframes, exportar_por_abas
from normalizador import carregar_planilha, normalizar_dataframe


def main() -> None:
    pasta_entrada = Path("data/entrada")
    pasta_saida = Path("data/saida")

    arquivo_a = pasta_entrada / "base_a.xlsx"
    arquivo_b = pasta_entrada / "base_b.xlsx"

    col_chave_a, col_status_a, col_valor_a = "codigo", "status", "valor"
    col_chave_b, col_status_b, col_valor_b = "codigo", "status", "valor"

    df_a_bruto = carregar_planilha(arquivo_a)
    df_b_bruto = carregar_planilha(arquivo_b)

    df_a_norm = normalizar_dataframe(df_a_bruto, col_chave_a, col_status_a, col_valor_a)
    df_b_norm = normalizar_dataframe(df_b_bruto, col_chave_b, col_status_b, col_valor_b)

    resultado = conciliar_dataframes(df_a_norm, df_b_norm, comparar_valor=True)

    arquivo_saida = pasta_saida / "conciliacao_resultado.xlsx"
    exportar_por_abas(resultado, arquivo_saida)

    print(resultado["situacao"].value_counts())
    print(f"\nPlanilha com abas gerada em: {arquivo_saida}")

    resultado = conciliar_dataframes(
    df_a_norm,
    df_b_norm,
    comparar_valor=True,
    tolerancia_valor=0.02,
)

if __name__ == "__main__":
    main()