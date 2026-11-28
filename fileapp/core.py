"""Lógica principal do FileApp: comparar DOCX, converter DOCX em PDF e extrair texto."""

from __future__ import annotations

import datetime as _dt
import difflib
import io
import os
import re
import sys

import docx
from docx.document import Document as _DocxDocument
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.table import Table as _DocxTable
from docx.text.paragraph import Paragraph as _DocxParagraph


# ---------------------------------------------------------------------------
# Leitura do documento
# ---------------------------------------------------------------------------

def _iter_blocks(parent):
    """Percorre parágrafos e tabelas na ordem em que aparecem no documento."""
    if isinstance(parent, _DocxDocument):
        element = parent.element.body
    elif hasattr(parent, "_tc"):  # célula de tabela
        element = parent._tc
    else:  # cabeçalho ou rodapé
        element = parent._element
    for child in element.iterchildren():
        if child.tag == qn("w:p"):
            yield _DocxParagraph(child, parent)
        elif child.tag == qn("w:tbl"):
            yield _DocxTable(child, parent)


def _cell_text(cell) -> str:
    parts = []
    for block in _iter_blocks(cell):
        if isinstance(block, _DocxParagraph):
            parts.append(block.text)
        else:
            parts.extend(_table_lines(block))
    return " ".join(p.strip() for p in parts if p.strip())


def _table_lines(table) -> list[str]:
    lines = []
    for row in table.rows:
        cells = []
        seen = set()
        for cell in row.cells:
            # células mescladas aparecem repetidas; mostramos uma vez só
            if id(cell._tc) in seen:
                continue
            seen.add(id(cell._tc))
            cells.append(_cell_text(cell))
        lines.append(" | ".join(cells))
    return lines


def _section_lines(container) -> list[str]:
    lines = []
    for block in _iter_blocks(container):
        if isinstance(block, _DocxParagraph):
            lines.append(block.text)
        else:
            lines.extend(_table_lines(block))
    return lines


def read_lines(path: str) -> list[str]:
    """Devolve o texto do documento como uma lista de linhas (parágrafos e linhas de tabela)."""
    document = docx.Document(path)
    return _section_lines(document)


def extract_text(path: str, include_header_footer: bool = False) -> str:
    """Extrai o texto sem formatação de um DOCX."""
    document = docx.Document(path)
    lines: list[str] = []
    if include_header_footer:
        for section in document.sections:
            header = [l for l in _section_lines(section.header) if l.strip()]
            if header:
                lines.extend(header)
                lines.append("")
            break
    lines.extend(_section_lines(document))
    if include_header_footer:
        for section in document.sections:
            footer = [l for l in _section_lines(section.footer) if l.strip()]
            if footer:
                lines.append("")
                lines.extend(footer)
            break
    text = "\n".join(lines)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip() + "\n"


def save_text(text: str, out_path: str) -> None:
    # utf-8 com BOM para abrir corretamente no Bloco de Notas antigo
    with open(out_path, "w", encoding="utf-8-sig", newline="\r\n") as fh:
        fh.write(text)


# ---------------------------------------------------------------------------
# Comparação
# ---------------------------------------------------------------------------

def _word_diff(old: str, new: str) -> str:
    """Marca palavras removidas com [-...-] e inseridas com {+...+}."""
    a, b = old.split(), new.split()
    sm = difflib.SequenceMatcher(None, a, b, autojunk=False)
    out = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            out.append(" ".join(a[i1:i2]))
            continue
        if i2 > i1:
            out.append("[-" + " ".join(a[i1:i2]) + "-]")
        if j2 > j1:
            out.append("{+" + " ".join(b[j1:j2]) + "+}")
    return " ".join(out)


def _similarity(a: str, b: str) -> float:
    return difflib.SequenceMatcher(None, a, b, autojunk=False).ratio()


def compare_documents(path_a: str, path_b: str) -> tuple[str, dict]:
    """Compara dois DOCX e devolve (relatório em texto, estatísticas)."""
    raw_a = read_lines(path_a)
    raw_b = read_lines(path_b)
    # guardamos o número do parágrafo original, ignorando linhas vazias
    items_a = [(i + 1, t.strip()) for i, t in enumerate(raw_a) if t.strip()]
    items_b = [(i + 1, t.strip()) for i, t in enumerate(raw_b) if t.strip()]
    text_a = [t for _, t in items_a]
    text_b = [t for _, t in items_b]

    sm = difflib.SequenceMatcher(None, text_a, text_b, autojunk=False)
    changes = []  # (tipo, nº A, nº B, texto)
    stats = {"adicionados": 0, "removidos": 0, "alterados": 0, "iguais": 0}

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            stats["iguais"] += i2 - i1
            continue
        old = list(range(i1, i2))
        new = list(range(j1, j2))
        if tag == "replace":
            # emparelha parágrafos parecidos como "alterados"
            while old and new:
                ia, jb = old[0], new[0]
                if _similarity(text_a[ia], text_b[jb]) >= 0.4:
                    changes.append(("ALTERADO", items_a[ia][0], items_b[jb][0],
                                    text_a[ia], text_b[jb]))
                    stats["alterados"] += 1
                    old.pop(0)
                    new.pop(0)
                elif len(old) >= len(new):
                    changes.append(("REMOVIDO", items_a[ia][0], None, text_a[ia], None))
                    stats["removidos"] += 1
                    old.pop(0)
                else:
                    changes.append(("ADICIONADO", None, items_b[jb][0], None, text_b[jb]))
                    stats["adicionados"] += 1
                    new.pop(0)
        for ia in old:
            changes.append(("REMOVIDO", items_a[ia][0], None, text_a[ia], None))
            stats["removidos"] += 1
        for jb in new:
            changes.append(("ADICIONADO", None, items_b[jb][0], None, text_b[jb]))
            stats["adicionados"] += 1

    words_a = sum(len(t.split()) for t in text_a)
    words_b = sum(len(t.split()) for t in text_b)
    similarity = sm.ratio() * 100 if (text_a or text_b) else 100.0

    sep = "=" * 72
    sub = "-" * 72
    now = _dt.datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    r = [sep, "FileApp - RELATÓRIO DE COMPARAÇÃO DE DOCUMENTOS", sep,
         f"Data da análise: {now}",
         f"Documento ORIGINAL (A): {os.path.basename(path_a)}",
         f"    Caminho: {path_a}",
         f"Documento NOVO (B):     {os.path.basename(path_b)}",
         f"    Caminho: {path_b}",
         "", "RESUMO", sub,
         f"Parágrafos com texto em A: {len(text_a)}   |   em B: {len(text_b)}",
         f"Palavras em A: {words_a}   |   em B: {words_b}   (diferença: {words_b - words_a:+d})",
         f"Parágrafos iguais:      {stats['iguais']}",
         f"Parágrafos alterados:   {stats['alterados']}",
         f"Parágrafos adicionados: {stats['adicionados']}",
         f"Parágrafos removidos:   {stats['removidos']}",
         f"Semelhança geral:       {similarity:.1f}%",
         ""]

    if not changes:
        r += ["RESULTADO", sub, "Os dois documentos têm o mesmo texto. Nenhuma alteração encontrada.", ""]
    else:
        r += ["LEGENDA", sub,
              "[-texto-]  = trecho removido do documento A",
              "{+texto+}  = trecho incluído no documento B",
              "Os números de parágrafo contam também parágrafos vazios e linhas de tabela.",
              "", f"ALTERAÇÕES ENCONTRADAS ({len(changes)})", sub]
        for n, (kind, na, nb, ta, tb) in enumerate(changes, 1):
            if kind == "ALTERADO":
                r.append(f"#{n} ALTERADO  (parágrafo {na} em A -> parágrafo {nb} em B)")
                r.append(f"    Antes:  {ta}")
                r.append(f"    Depois: {tb}")
                r.append(f"    Diferença: {_word_diff(ta, tb)}")
            elif kind == "REMOVIDO":
                r.append(f"#{n} REMOVIDO  (parágrafo {na} em A)")
                r.append(f"    Texto: {ta}")
            else:
                r.append(f"#{n} ADICIONADO  (parágrafo {nb} em B)")
                r.append(f"    Texto: {tb}")
            r.append("")
    r += [sep, "Fim do relatório. Observação: a comparação analisa o texto; mudanças",
          "apenas de formatação (fonte, cor, negrito) não são listadas.", sep]
    return "\n".join(r) + "\n", stats


# ---------------------------------------------------------------------------
# Conversão DOCX -> PDF
# ---------------------------------------------------------------------------

def _convert_with_word(src: str, dst: str) -> bool:
    """Usa o Microsoft Word, se estiver instalado, para máxima fidelidade."""
    if sys.platform != "win32":
        return False
    try:
        import win32com.client  # type: ignore
        import pythoncom  # type: ignore
    except Exception:
        return False
    word = None
    pythoncom.CoInitialize()
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(os.path.abspath(src), ReadOnly=True)
        doc.SaveAs(os.path.abspath(dst), FileFormat=17)  # 17 = PDF
        doc.Close(False)
        return os.path.exists(dst)
    except Exception:
        return False
    finally:
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def convert_to_pdf(src: str, dst: str, prefer_word: bool = True) -> str:
    """Converte DOCX em PDF. Devolve o método usado ("Microsoft Word" ou "FileApp")."""
    if prefer_word and _convert_with_word(src, dst):
        return "Microsoft Word"
    from .pdf_render import render_docx_to_pdf
    render_docx_to_pdf(src, dst)
    return "FileApp"
