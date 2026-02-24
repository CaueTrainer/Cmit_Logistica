import os
import pandas as pd
from datetime import datetime
from dateutil.relativedelta import relativedelta
from sqlalchemy import text
from database import engine

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, Reference

from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib import colors
from reportlab.lib.units import inch


def carregar_dados(origem="banco", id_empresa=None, competencia=None, mes_anterior=None):

    if origem == "excel":
        df = pd.read_excel("receitas_marco.xlsx")
        print("Dados carregados do Excel")

    elif origem == "banco":
        query = text("""
            SELECT *
            FROM public.vw_kpi_cliente
            WHERE id_empresa = :id_empresa
            AND competencia IN (:competencia, :mes_anterior)
        """)

        df = pd.read_sql(
            query,
            engine,
            params={
                "id_empresa": id_empresa,
                "competencia": competencia,
                "mes_anterior": mes_anterior
            }
        )

        print("Dados carregados do Banco")

    else:
        raise ValueError("Origem inválida. Use 'excel' ou 'banco'.")

    return df


def gerar_relatorio(id_empresa, competencia, origem="banco"):

    os.makedirs("reports", exist_ok=True)

    competencia_dt = datetime.strptime(competencia, "%Y-%m-%d")
    mes_anterior_dt = competencia_dt - relativedelta(months=1)
    mes_anterior = mes_anterior_dt.strftime("%Y-%m-%d")

    df = carregar_dados(
        origem=origem,
        id_empresa=id_empresa,
        competencia=competencia,
        mes_anterior=mes_anterior
    )

    if df.empty:
        print("Nenhum dado encontrado.")
        return

    # Se vier do banco, garante tipo datetime
    if "competencia" in df.columns:
        df["competencia"] = pd.to_datetime(df["competencia"])
        df_atual = df[df["competencia"] == competencia_dt]
    else:
        df_atual = df.copy()

    if df_atual.empty:
        print("Nenhum dado para competência atual.")
        return

    receita = df_atual["receita_total"].sum()
    margem = df_atual["margem_real"].sum()
    margem_percentual = margem / receita if receita != 0 else 0

    # SCORE
    score = 100
    if margem_percentual < 0:
        score -= 40
    elif margem_percentual < 0.1:
        score -= 20

    if score < 40:
        classificacao = "CRÍTICO"
    elif score < 60:
        classificacao = "ATENÇÃO"
    elif score < 80:
        classificacao = "SAUDÁVEL"
    else:
        classificacao = "EXCELENTE"

    plano = []
    if margem_percentual < 0.1:
        plano.append("Revisar precificação")
    if margem_percentual < 0:
        plano.append("Reduzir custos operacionais")
    if not plano:
        plano.append("Operação saudável")

    # RANKING
    ranking = df_atual.copy()

    ranking["margem_percentual"] = ranking.apply(
        lambda x: x["margem_real"] / x["receita_total"]
        if x["receita_total"] != 0 else 0,
        axis=1
    )

    ranking["score_cliente"] = 100
    ranking.loc[ranking["margem_percentual"] < 0.1, "score_cliente"] -= 30
    ranking = ranking.sort_values("score_cliente", ascending=False)

    nome_excel = f"reports/relatorio_empresa_{id_empresa}_{competencia}.xlsx"

    with pd.ExcelWriter(nome_excel, engine="openpyxl") as writer:
        ranking.to_excel(writer, sheet_name="Ranking Clientes", index=False)

    wb = load_workbook(nome_excel)

    azul = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    branco = Font(color="FFFFFF", bold=True)

    # CAPA
    ws_capa = wb.create_sheet("Capa", 0)
    ws_capa["A1"] = "NEXO ANALYTICS"
    ws_capa["A3"] = f"Relatório Operacional - Empresa {id_empresa}"
    ws_capa["A4"] = f"Competência: {competencia}"
    ws_capa["A6"] = "Score Saúde"
    ws_capa["B6"] = score
    ws_capa["A7"] = "Classificação"
    ws_capa["B7"] = classificacao
    ws_capa["A1"].font = Font(size=18, bold=True)

    # RESUMO
    ws_resumo = wb.create_sheet("Resumo Executivo")
    ws_resumo.append(["Indicador", "Valor"])
    ws_resumo.append(["Receita Total", receita])
    ws_resumo.append(["Margem %", margem_percentual])
    ws_resumo.append(["Score", score])
    ws_resumo.append(["Classificação", classificacao])
    ws_resumo.append(["Plano de Ação", " | ".join(plano)])

    for col in range(1, 3):
        ws_resumo.cell(row=1, column=col).fill = azul
        ws_resumo.cell(row=1, column=col).font = branco
        ws_resumo.cell(row=1, column=col).alignment = Alignment(horizontal="center")

    ws_resumo["B2"].number_format = '"R$" #,##0.00'
    ws_resumo["B3"].number_format = '0.00%'

    # GRÁFICO
    ws_rank = wb["Ranking Clientes"]
    col_score = ranking.columns.get_loc("score_cliente") + 1

    chart = BarChart()
    chart.title = "Score por Cliente"

    data = Reference(ws_rank, min_col=col_score, min_row=1, max_row=ws_rank.max_row)
    cats = Reference(ws_rank, min_col=1, min_row=2, max_row=ws_rank.max_row)

    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    ws_rank.add_chart(chart, "H2")

    wb.save(nome_excel)

    # PDF
    nome_pdf = f"reports/relatorio_empresa_{id_empresa}_{competencia}.pdf"

    doc = SimpleDocTemplate(nome_pdf)
    elementos = []
    estilo = ParagraphStyle(name="Normal", fontSize=12)

    elementos.append(Paragraph("NEXO ANALYTICS", estilo))
    elementos.append(Spacer(1, 0.5 * inch))
    elementos.append(Paragraph(f"Empresa: {id_empresa}", estilo))
    elementos.append(Paragraph(f"Competência: {competencia}", estilo))
    elementos.append(Spacer(1, 0.3 * inch))

    dados = [
        ["Indicador", "Valor"],
        ["Receita Total", f"R$ {receita:,.2f}"],
        ["Margem %", f"{margem_percentual:.2%}"],
        ["Score", score],
        ["Classificação", classificacao],
        ["Plano", " | ".join(plano)],
    ]

    tabela = Table(dados)
    tabela.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
        ('ALIGN', (1, 1), (-1, -1), 'CENTER')
    ]))

    elementos.append(tabela)
    doc.build(elementos)

    print("Relatório gerado com sucesso!")