import sys
import pandas as pd
from datetime import datetime
from database import engine
from kpi_service import gerar_relatorio


def importar_planilha(caminho, id_empresa, competencia):

    print("\nImportando planilha...")

    # ==========================
    # VALIDAR DATA
    # ==========================

    try:
        competencia_dt = datetime.strptime(competencia, "%Y-%m-%d")
    except ValueError:
        print("Formato de data inválido. Use YYYY-MM-DD.")
        return

    # ==========================
    # LER EXCEL
    # ==========================

    try:
        df = pd.read_excel(caminho)
    except Exception as e:
        print("Erro ao abrir planilha:", e)
        return

    print("Planilha carregada com sucesso!")

    # ==========================
    # VALIDAR COLUNAS OBRIGATÓRIAS
    # ==========================

    colunas_obrigatorias = ["id_cliente", "valor_receita"]

    for coluna in colunas_obrigatorias:
        if coluna not in df.columns:
            print(f"Coluna obrigatória não encontrada: {coluna}")
            return

    # ==========================
    # ADAPTAR PARA FORMATO DO BANCO
    # ==========================

    df["id_empresa"] = id_empresa
    df["competencia"] = competencia_dt

    # Receita total
    df["receita_total"] = df["valor_receita"]

    # Margem real (se já existir usa, senão calcula 20%)
    if "margem_real" not in df.columns:
        df["margem_real"] = df["receita_total"] * 0.2

    # Custo total
    df["custo_total"] = df["receita_total"] - df["margem_real"]

    # ==========================
    # PREPARAR DATAFRAME PARA INSERÇÃO
    # ==========================

    df_to_insert = df[[
        "id_cliente",
        "receita_total",
        "custo_total",
        "competencia",
        "id_empresa"
    ]].copy()

    # Renomear para bater com o banco
    df_to_insert.rename(columns={
        "id_cliente": "cliente_id"
    }, inplace=True)

    # ==========================
    # INSERIR NO BANCO
    # ==========================

    try:
        df_to_insert.to_sql(
            "movimentacoes",
            engine,
            schema="public",
            if_exists="append",
            index=False
        )
    except Exception as e:
        print("Erro ao inserir no banco:", e)
        return

    print("\nDados inseridos no banco com sucesso!")

    # ==========================
    # GERAR RELATÓRIO
    # ==========================

    print("\nRodando relatório...")
    gerar_relatorio(id_empresa, competencia, origem="banco")

    print("\nProcesso finalizado com sucesso!")


if __name__ == "__main__":

    if len(sys.argv) != 5:
        print("\nUso correto:")
        print("python main.py importar caminho id_empresa competencia")
        sys.exit(1)

    comando = sys.argv[1]

    if comando == "importar":
        caminho = sys.argv[2]
        id_empresa = int(sys.argv[3])
        competencia = sys.argv[4]

        importar_planilha(caminho, id_empresa, competencia)

    else:
        print("Comando inválido.")