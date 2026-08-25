"""
Projeto: Limpeza e Estruturação de Dados — Estudo Cosmético (simulado)

Objetivo: pegar uma base bruta de um estudo fictício de eficácia de
hidratante facial (com os tipos de sujeira mais comuns em dados de
pesquisa clínica: valores ausentes, formatos de data inconsistentes,
categorias com grafia diferente, duplicatas e outliers) e produzir uma
base limpa + um resumo estatístico, exportados para Excel.

Este projeto simula, em pequena escala, as etapas descritas na vaga de
Analista de Dados Clínicos Júnior: Data Cleaning, sinalização de
inconsistências, e construção de indicadores/controles a partir de uma
base bruta.
"""
import pandas as pd
from pathlib import Path

RAW_PATH = Path("data/estudo_hidratante_raw.csv")
OUTPUT_PATH = Path("output/estudo_hidratante_limpo.xlsx")

# Limite de faturamento fisiologicamente plausível para o valor de
# hidratação (escala do equipamento simulado). Qualquer valor fora disso
# é tratado como outlier a ser sinalizado, não descartado silenciosamente.
VALOR_MIN_PLAUSIVEL = 15.0
VALOR_MAX_PLAUSIVEL = 80.0


def carregar_dados(path: Path) -> pd.DataFrame:
    df = pd.read_csv(path)
    print(f"Linhas carregadas: {len(df)}")
    return df


def padronizar_tipo_pele(df: pd.DataFrame) -> pd.DataFrame:
    """'oleosa', 'OLEOSA', 'Oleosa' -> 'Oleosa' (title case consistente)."""
    df["tipo_pele"] = df["tipo_pele"].str.strip().str.title()
    return df


def padronizar_efeito_adverso(df: pd.DataFrame) -> pd.DataFrame:
    """Normaliza variações de Sim/Não ('S', 'não', 'Não') para um padrão único."""
    mapa = {"s": "Sim", "sim": "Sim", "n": "Não", "não": "Não", "nao": "Não"}
    df["efeito_adverso"] = (
        df["efeito_adverso"].str.strip().str.lower().map(mapa).fillna(df["efeito_adverso"])
    )
    return df


def padronizar_datas(df: pd.DataFrame) -> pd.DataFrame:
    """Unifica formatos mistos (dd/mm/aaaa e aaaa-mm-dd) em um único formato."""
    df["data_visita"] = pd.to_datetime(df["data_visita"], format="mixed", dayfirst=True)
    return df


def remover_duplicatas(df: pd.DataFrame) -> pd.DataFrame:
    antes = len(df)
    df = df.drop_duplicates(subset=[c for c in df.columns if c != "participante_id"])
    removidas = antes - len(df)
    if removidas:
        print(f"Duplicatas removidas: {removidas}")
    return df


def sinalizar_valores_ausentes(df: pd.DataFrame) -> pd.DataFrame:
    """
    Não preenche valores ausentes artificialmente (isso distorceria a
    análise) — apenas sinaliza em uma coluna própria, para que a equipe
    decida o tratamento adequado (ex: exclusão do caso, contato com o
    centro de pesquisa para confirmação).
    """
    colunas_criticas = ["idade", "hidratacao_antes", "hidratacao_depois"]
    df["possui_dado_ausente"] = df[colunas_criticas].isna().any(axis=1)
    n_ausentes = df["possui_dado_ausente"].sum()
    print(f"Registros com pelo menos um dado ausente (sinalizados, não removidos): {n_ausentes}")
    return df


def sinalizar_outliers(df: pd.DataFrame) -> pd.DataFrame:
    """
    Sinaliza valores fisiologicamente implausíveis (ex: erro de digitação
    como 150 em vez de 15.0) para revisão manual — não corrige
    automaticamente, porque isso seria uma suposição sobre o dado real.
    """
    for coluna in ["hidratacao_antes", "hidratacao_depois"]:
        fora_do_intervalo = (df[coluna] < VALOR_MIN_PLAUSIVEL) | (df[coluna] > VALOR_MAX_PLAUSIVEL)
        df[f"{coluna}_outlier"] = fora_do_intervalo.fillna(False)
        if fora_do_intervalo.sum():
            print(f"Outliers sinalizados em '{coluna}': {fora_do_intervalo.sum()}")
    return df


def calcular_indicador_melhora(df: pd.DataFrame) -> pd.DataFrame:
    """Indicador central do estudo: variação de hidratação antes/depois."""
    df["variacao_hidratacao"] = df["hidratacao_depois"] - df["hidratacao_antes"]
    return df


def gerar_resumo_por_tipo_pele(df: pd.DataFrame) -> pd.DataFrame:
    """
    Constrói um indicador agregado por tipo de pele — o tipo de tabela que
    entraria num relatório de acompanhamento do estudo. Exclui outliers
    sinalizados para não distorcer a média do grupo.
    """
    df_valido = df[~df["hidratacao_antes_outlier"] & ~df["hidratacao_depois_outlier"]]
    resumo = (
        df_valido.groupby("tipo_pele")["variacao_hidratacao"]
        .agg(participantes="count", media_variacao="mean", desvio_padrao="std")
        .round(2)
        .reset_index()
    )
    return resumo


def exportar_excel(df_limpo: pd.DataFrame, df_resumo: pd.DataFrame, path: Path) -> None:
    path.parent.mkdir(exist_ok=True)
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df_limpo.to_excel(writer, sheet_name="Dados_Limpos", index=False)
        df_resumo.to_excel(writer, sheet_name="Resumo_Por_Tipo_Pele", index=False)

        # Formatação básica: cabeçalho em negrito e largura de coluna
        # ajustada — o mínimo esperado de uma planilha entregável.
        from openpyxl.styles import Font

        for sheet_name in writer.sheets:
            ws = writer.sheets[sheet_name]
            for cell in ws[1]:
                cell.font = Font(bold=True)
            for col_cells in ws.columns:
                largura = max(len(str(c.value)) for c in col_cells if c.value is not None) + 2
                ws.column_dimensions[col_cells[0].column_letter].width = largura

    print(f"\nArquivo Excel gerado em: {path}")


def main():
    df = carregar_dados(RAW_PATH)
    df = padronizar_tipo_pele(df)
    df = padronizar_efeito_adverso(df)
    df = padronizar_datas(df)
    df = remover_duplicatas(df)
    df = sinalizar_valores_ausentes(df)
    df = sinalizar_outliers(df)
    df = calcular_indicador_melhora(df)

    resumo = gerar_resumo_por_tipo_pele(df)

    exportar_excel(df, resumo, OUTPUT_PATH)

    print("\n--- Resumo por tipo de pele ---")
    print(resumo.to_string(index=False))


if __name__ == "__main__":
    main()
