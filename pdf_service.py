from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib import colors
from reportlab.lib.units import inch
from reportlab.lib.styles import getSampleStyleSheet


def gerar_pdf(nome_arquivo, resumo_dict):

    pdf = SimpleDocTemplate(nome_arquivo)
    elements = []

    styles = getSampleStyleSheet()

    elements.append(Paragraph("<b>Relatório Executivo</b>", styles["Heading1"]))
    elements.append(Spacer(1, 0.5 * inch))

    for chave, valor in resumo_dict.items():
        texto = f"{chave}: {valor}"
        elements.append(Paragraph(texto, styles["Normal"]))
        elements.append(Spacer(1, 0.2 * inch))

    pdf.build(elements)