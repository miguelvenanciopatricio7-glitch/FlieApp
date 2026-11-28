"""Uso por linha de comando (opcional):
  FileApp.exe comparar A.docx B.docx relatorio.txt
  FileApp.exe pdf documento.docx saida.pdf
  FileApp.exe texto documento.docx saida.txt
"""
from .core import compare_documents, convert_to_pdf, extract_text, save_text


def main(argv):
    if len(argv) < 3:
        print(__doc__)
        return 1
    cmd = argv[0].lower()
    if cmd == "comparar" and len(argv) >= 4:
        report, _ = compare_documents(argv[1], argv[2])
        save_text(report, argv[3])
    elif cmd == "pdf":
        print("Conversão feita por:", convert_to_pdf(argv[1], argv[2]))
    elif cmd == "texto":
        save_text(extract_text(argv[1]), argv[2])
    else:
        print(__doc__)
        return 1
    print("Arquivo salvo:", argv[-1])
    return 0
