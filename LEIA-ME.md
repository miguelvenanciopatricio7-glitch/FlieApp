# FileApp 1.0

Aplicativo para Windows com três funções para documentos do Word (.docx):

1. **Comparar documentos**: compara duas versões de um DOCX e salva um relatório TXT com os parágrafos alterados, adicionados e removidos (com as palavras exatas que mudaram).
2. **Converter em PDF**: cria um PDF a partir de um DOCX. Se o Microsoft Word estiver instalado, ele é usado para um layout idêntico; senão o FileApp converte sozinho (textos, títulos, negrito/itálico, cores, listas, tabelas, imagens, cabeçalho e rodapé).
3. **Extrair texto**: salva todo o texto do DOCX, sem formatação, em um arquivo TXT (UTF-8, abre no Bloco de Notas).

## Como usar
O FileApp é um único arquivo `FileApp.exe`, portátil: não precisa instalar nada. Copie para qualquer pasta (ou pendrive) e dê dois cliques.

> Na primeira execução o Windows SmartScreen pode avisar "O Windows protegeu o computador", porque o programa não tem assinatura digital. Clique em **Mais informações → Executar assim mesmo**.

Também funciona por linha de comando:
```
FileApp.exe comparar original.docx novo.docx relatorio.txt
FileApp.exe pdf documento.docx documento.pdf
FileApp.exe texto documento.docx documento.txt
```

## Como gerar o FileApp.exe
**Opção A – no seu PC com Windows:** instale o Python 3.12 (python.org, marque "Add Python to PATH"), depois dê dois cliques em `build.bat`. O executável fica em `dist\FileApp.exe`.

**Opção B – pelo GitHub:** envie esta pasta para um repositório no GitHub. O fluxo `.github/workflows/build-windows.yml` gera o `FileApp.exe` automaticamente (aba *Actions → artefato FileApp-windows*). Criando uma tag `v1.0.0`, o exe também é publicado em *Releases*.

## Estrutura
- `FileApp.py` – ponto de entrada
- `fileapp/gui.py` – janela (tkinter)
- `fileapp/core.py` – comparação, extração de texto e conversão
- `fileapp/pdf_render.py` – conversor DOCX→PDF próprio
- `tests/` – testes automáticos (`python -m unittest discover -s tests`)

## Limites conhecidos
- A comparação analisa o texto; mudanças só de formatação (fonte, cor) não entram no relatório.
- Sem o Word instalado, layouts muito complexos (caixas de texto, colunas, formas, sumário automático) podem sair diferentes do original.
- Arquivos `.doc` antigos não são aceitos; salve como `.docx` antes.
