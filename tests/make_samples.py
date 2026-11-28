"""Cria dois DOCX de exemplo (versão A e versão B) para testes."""
import os, sys
import docx
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
def build(path, v2=False):
    d=docx.Document()
    d.sections[0].header.paragraphs[0].text="Cabeçalho: Contrato de Prestação"
    d.sections[0].footer.paragraphs[0].text="Rodapé - confidencial"
    d.add_heading("Contrato de Prestação de Serviços", 0)
    d.add_heading("1. Objeto", 1)
    p=d.add_paragraph("O presente contrato tem por objeto a prestação de serviços de ")
    r=p.add_run("consultoria jurídica"); r.bold=True
    p.add_run(" pelo prazo de " + ("24" if v2 else "12") + " meses.")
    q=d.add_paragraph(); rr=q.add_run("Texto em vermelho e itálico, ação, coração, maçã."); rr.italic=True; rr.font.color.rgb=RGBColor(0xC0,0,0); rr.font.size=Pt(14)
    q.alignment=WD_ALIGN_PARAGRAPH.CENTER
    d.add_paragraph("Primeiro item da lista", style="List Bullet")
    d.add_paragraph("Segundo item da lista", style="List Bullet")
    d.add_paragraph("Passo numerado um", style="List Number")
    d.add_paragraph("Passo numerado dois", style="List Number")
    if not v2: d.add_paragraph("Cláusula que será removida na nova versão.")
    t=d.add_table(rows=3, cols=3); t.style="Table Grid"
    for i,row in enumerate(t.rows):
        for j,c in enumerate(row.cells): c.text=f"L{i+1}C{j+1}" + (" novo" if v2 and i==2 and j==2 else "")
    d.add_heading("2. Pagamento", 1)
    d.add_paragraph("O valor mensal será de R$ " + ("6.000,00" if v2 else "5.000,00") + ", pago até o dia 5 de cada mês. " * 8)
    if v2: d.add_paragraph("Parágrafo novo incluído na segunda versão do contrato.")
    d.add_page_break()
    d.add_paragraph("Página 2: assinaturas.")
    d.save(path)
if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else "."
    os.makedirs(out, exist_ok=True)
    build(os.path.join(out, "a.docx"))
    build(os.path.join(out, "b.docx"), True)
