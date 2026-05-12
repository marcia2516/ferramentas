from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

doc = Document()

# ── Margens A4 ──────────────────────────────────────────────────────────────
section = doc.sections[0]
section.page_width  = Cm(21)
section.page_height = Cm(29.7)
section.top_margin    = Cm(1.4)
section.bottom_margin = Cm(1.4)
section.left_margin   = Cm(1.8)
section.right_margin  = Cm(1.8)

# ── Helpers ──────────────────────────────────────────────────────────────────
def set_font(run, size=11, bold=False, italic=False, color=None):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = "Arial"
    if color:
        run.font.color.rgb = RGBColor(*color)

def para(text="", size=11, bold=False, italic=False, align=WD_ALIGN_PARAGRAPH.LEFT,
         space_before=0, space_after=4, color=None):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after  = Pt(space_after)
    if text:
        r = p.add_run(text)
        set_font(r, size, bold, italic, color)
    return p

def shade_cell(cell, fill_hex):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  fill_hex)
    tcPr.append(shd)

def set_cell_border(cell, **kwargs):
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for edge in ("top","left","bottom","right","insideH","insideV"):
        tag = OxmlElement(f"w:{edge}")
        tag.set(qn("w:val"),  kwargs.get("val",  "single"))
        tag.set(qn("w:sz"),   kwargs.get("sz",   "4"))
        tag.set(qn("w:space"),"0")
        tag.set(qn("w:color"),kwargs.get("color","555555"))
        tcBorders.append(tag)
    tcPr.append(tcBorders)

def cell_text(cell, text, size=10, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, color=None):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after  = Pt(1)
    r = p.add_run(text)
    set_font(r, size, bold, color=color)

def add_table(headers, rows, col_widths=None, header_fill="222222"):
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    # cabeçalho
    hrow = tbl.rows[0]
    for i, h in enumerate(headers):
        c = hrow.cells[i]
        shade_cell(c, header_fill)
        cell_text(c, h, size=9, bold=True,
                  align=WD_ALIGN_PARAGRAPH.CENTER,
                  color=(255,255,255))
    # linhas
    for ri, row_data in enumerate(rows):
        tr = tbl.rows[ri+1]
        if ri % 2 == 1:
            for c in tr.cells: shade_cell(c, "F7F7F7")
        for ci, val in enumerate(row_data):
            cell_text(tr.cells[ci], val, size=10)
    # larguras
    if col_widths:
        for row in tbl.rows:
            for ci, w in enumerate(col_widths):
                row.cells[ci].width = Cm(w)
    return tbl

def answer_lines(n=2, label=None):
    for i in range(n):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after  = Pt(2)
        if label and i == 0:
            r = p.add_run(f"{label}  ")
            set_font(r, 10, bold=True)
        r = p.add_run("_" * 90)
        set_font(r, 10)

def separator():
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after  = Pt(4)
    r = p.add_run("─" * 100)
    set_font(r, 8, color=(150,150,150))

def eixo_header(title):
    separator()
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after  = Pt(0)
    r = p.add_run(f"  {title}  ")
    set_font(r, 11, bold=True, color=(255,255,255))
    r.font.highlight_color = None
    shade_cell_para(p, "000000")

def shade_cell_para(p, fill):
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"),  "clear")
    shd.set(qn("w:color"),"auto")
    shd.set(qn("w:fill"), fill)
    pPr.append(shd)

def subeixo_header(title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after  = Pt(2)
    r = p.add_run(f"  {title}  ")
    set_font(r, 10, bold=True, color=(255,255,255))
    shade_cell_para(p, "444444")

def exercise_title(num, title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after  = Pt(1)
    r = p.add_run(f"{num} — {title}")
    set_font(r, 10, bold=True)

def habilidades(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(3)
    r = p.add_run(f"Habilidades: {text}")
    set_font(r, 8.5, italic=True, color=(80,80,80))

def instrucao(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after  = Pt(4)
    p.paragraph_format.left_indent  = Pt(8)
    r = p.add_run(text)
    set_font(r, 10, bold=True)
    shade_cell_para(p, "F0F0F0")

def add_page_break():
    doc.add_page_break()

# ────────────────────────────────────────────────────────────────────────────
# CABEÇALHO (função reutilizável)
# ────────────────────────────────────────────────────────────────────────────
def cabecalho():
    tbl = doc.add_table(rows=2, cols=1)
    tbl.style = "Table Grid"
    c0 = tbl.rows[0].cells[0]
    shade_cell(c0, "FFFFFF")
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(2)
    p0.paragraph_format.space_after  = Pt(2)
    r = p0.add_run('CENTRO DE RECURSOS E APOIO PEDAGÓGICO “PROFA. MARIA LÚCIA ZANANDRÉA”')
    set_font(r, 11, bold=True)
    p0.add_run("\n")
    r2 = p0.add_run("Rua Américo Ambrósio, 87 – Jardim Canaã – Sertãozinho – SP  |  Fone: (16) 3491-3566  |  E-mail: crap@sertaozinho.sp.gov.br")
    set_font(r2, 9)

    c1 = tbl.rows[1].cells[0]
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_before = Pt(3)
    p1.paragraph_format.space_after  = Pt(3)
    r3 = p1.add_run("NOME: ")
    set_font(r3, 10, bold=True)
    r4 = p1.add_run("_" * 52)
    set_font(r4, 10)
    r5 = p1.add_run("   ANO/TURMA: ")
    set_font(r5, 10, bold=True)
    r6 = p1.add_run("_" * 14)
    set_font(r6, 10)
    r7 = p1.add_run("   DATA: ")
    set_font(r7, 10, bold=True)
    r8 = p1.add_run("___/___/______")
    set_font(r8, 10)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)

# ═══════════════════════════════════════════════════════════════════════════
# INÍCIO DO DOCUMENTO
# ═══════════════════════════════════════════════════════════════════════════
cabecalho()

# ─── EIXO 1 — LINGUAGEM E ALFABETIZAÇÃO ────────────────────────────────────
eixo_header("EIXO 1 — LINGUAGEM E ALFABETIZAÇÃO")

# ── 1.1 RECONHECIMENTO DE LETRAS ───────────────────────────────────────────
subeixo_header("1.1 — RECONHECIMENTO DE LETRAS")

exercise_title("1.1.1", "NOMEAÇÃO E DISCRIMINAÇÃO DE GRAFEMAS")
habilidades("reconhecimento visual, nomeação de letras, discriminação de grafemas próximos (b/d, p/q, m/n)")
instrucao("OLHE AS LETRAS ABAIXO. ESCREVA O NOME DE CADA UMA DELAS NA LINHA DO LADO.")
add_table(
    ["LETRA", "NOME DA LETRA", "LETRA", "NOME DA LETRA"],
    [["A","_____________","b","_____________"],
     ["d","_____________","p","_____________"],
     ["q","_____________","m","_____________"],
     ["n","_____________","R","_____________"]],
    col_widths=[2.5, 6, 2.5, 6]
)
instrucao("CIRCULE APENAS AS LETRAS 'b' NA FILEIRA ABAIXO.")
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(2)
p.paragraph_format.space_after  = Pt(4)
r = p.add_run("  d   b   p   b   q   d   b   p   b   q   d   b  ")
set_font(r, 16, bold=True)

exercise_title("1.1.2", "RECONHECIMENTO EM DIFERENTES FORMATOS E IDENTIFICAÇÃO DO GRAFEMA INICIAL")
habilidades("identificação da letra em bastão/imprensa, reconhecimento do grafema inicial, transposição de formato")
instrucao("OLHE A IMAGEM E ESCREVA A PRIMEIRA LETRA DA PALAVRA. DEPOIS ESCREVA EM MAIÚSCULA E EM MINÚSCULA.")
add_table(
    ["IMAGEM", "PALAVRA", "1ª LETRA", "MAIÚSCULA", "MINÚSCULA"],
    [["[ Figura: sol ]","SOL","________","________","________"],
     ["[ Figura: bola ]","BOLA","________","________","________"],
     ["[ Figura: pato ]","PATO","________","________","________"],
     ["[ Figura: dado ]","DADO","________","________","________"],
     ["[ Figura: flor ]","FLOR","________","________","________"]],
    col_widths=[4.5, 3.5, 2.5, 2.5, 2.5]
)

# ── 1.2 CONSCIÊNCIA FONOLÓGICA ─────────────────────────────────────────────
subeixo_header("1.2 — CONSCIÊNCIA FONOLÓGICA")

exercise_title("1.2.1", "CONSCIÊNCIA DE PALAVRAS E SEGMENTAÇÃO LEXICAL (RESPOSTA ORAL)")
habilidades("segmentação lexical oral, contagem de palavras, identificação da primeira/última palavra")
instrucao("O APLICADOR LÊ A FRASE. O ESTUDANTE CONTA AS PALAVRAS E RESPONDE ORALMENTE. REGISTRE NA TABELA.")
add_table(
    ["FRASE LIDA","N.º DE PALAVRAS","1ª PALAVRA","ÚLTIMA PALAVRA","SIM","NÃO","PARCIAL"],
    [["\"O gato dorme.\"","________","________","________","","",""],
     ["\"A menina come maçã.\"","________","________","________","","",""],
     ["\"O cachorro corre no parque.\"","________","________","________","","",""]],
    col_widths=[5.5, 2.5, 2.5, 2.8, 1.2, 1.2, 1.6]
)

exercise_title("1.2.2", "RIMAS: RECONHECIMENTO E IDENTIFICAÇÃO DA INTRUSA")
habilidades("reconhecimento de rima, associação por terminação sonora, identificação de palavra intrusa, produção oral de rimas")
instrucao("CIRCULE AS DUAS PALAVRAS QUE RIMAM. MARQUE X NA PALAVRA QUE NÃO RIMA.")
add_table(
    ["PALAVRA 1","PALAVRA 2","PALAVRA 3","QUAL NÃO RIMA?"],
    [["BOLA","ESCOLA","PATO","________"],
     ["PEIXE","LEITE","BEIJO","________"],
     ["FLOR","DOR","CAMA","________"],
     ["MALA","FALA","CHUVA","________"]],
    col_widths=[4,4,4,3.8]
)
instrucao("ESCREVA UMA PALAVRA QUE RIME COM CADA UMA ABAIXO.")
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(4)
for par, space in [("AMOR → ", 28), ("CASA → ", 28), ("PATO → ", 28)]:
    r = p.add_run(par)
    set_font(r, 11, bold=True)
    r2 = p.add_run("_" * space + "     ")
    set_font(r2, 11)

exercise_title("1.2.3", "CONSCIÊNCIA SILÁBICA: CONTAGEM, SEGMENTAÇÃO E MANIPULAÇÃO")
habilidades("contagem de sílabas, segmentação silábica oral e escrita, identificação de sílaba inicial/final, substituição de sílabas")
instrucao("BATA PALMAS PARA CADA PARTE DA PALAVRA, ESCREVA O N.º DE SÍLABAS E SEPARE AS PARTES NOS QUADRINHOS.")
add_table(
    ["PALAVRA","N.º SÍLABAS","PARTES DA PALAVRA","SÍLABA INICIAL","SÍLABA FINAL"],
    [["BOLO","___","____ | ____ | ____ | ____","________","________"],
     ["SAPATO","___","____ | ____ | ____ | ____","________","________"],
     ["BORBOLETA","___","____ | ____ | ____ | ____","________","________"],
     ["JANELA","___","____ | ____ | ____ | ____","________","________"]],
    col_widths=[2.8, 2.2, 5.8, 2.8, 2.2]
)
instrucao("TROQUE A PRIMEIRA SÍLABA DA PALAVRA POR 'MA' E ESCREVA A NOVA PALAVRA.")
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(4)
for item in [("PATO → MA + ","____     "), ("CELA → MA + ","____     "), ("LOCA → MA + ","____")]:
    r = p.add_run(item[0])
    set_font(r, 11, bold=True)
    r2 = p.add_run(item[1])
    set_font(r2, 11)

exercise_title("1.2.4", "CONSCIÊNCIA FONÊMICA: IDENTIFICAÇÃO E MANIPULAÇÃO DE FONEMAS (RESPOSTA ORAL)")
habilidades("identificação de fonema inicial e final, segmentação, substituição e retirada de fonemas")
instrucao("O APLICADOR LÊ A PERGUNTA. O ESTUDANTE RESPONDE ORALMENTE. REGISTRE NA TABELA.")
add_table(
    ["PERGUNTA DO APLICADOR","RESPOSTA ESPERADA","SIM","NÃO","PARCIAL"],
    [["Qual é o primeiro som de 'FACA'?","/F/","","",""],
     ["Qual é o último som de 'MAL'?","/L/","","",""],
     ["'BOLO' começa igual a 'BALA'?","SIM (/B/)","","",""],
     ["Troque o 1º som de 'PATO' por /G/.","GATO","","",""],
     ["Retire o /S/ de 'SOL'. O que sobra?","OL","","",""],
     ["Retire o 1º som de 'FLOR'. O que sobra?","LOR","","",""]],
    col_widths=[7.5, 3.5, 1.2, 1.2, 1.8]
)

# ── 1.3 CORRESPONDÊNCIA GRAFEMA-FONEMA ────────────────────────────────────
subeixo_header("1.3 — CORRESPONDÊNCIA GRAFEMA-FONEMA")

exercise_title("1.3.1", "ASSOCIAÇÃO SOM → LETRA E DISCRIMINAÇÃO AUDITIVA")
habilidades("associação fonema→grafema, discriminação auditiva de pares mínimos (/p/-/b/, /f/-/v/, /t/-/d/)")
instrucao("O APLICADOR DIZ CADA PALAVRA. MARQUE X NA COLUNA DA LETRA QUE VOCÊ OUVIU NO COMEÇO DA PALAVRA.")
add_table(
    ["PALAVRA","P","B","F","V","T","D","S","Z"],
    [["PATO","","","","","","","",""],
     ["BATA","","","","","","","",""],
     ["FACA","","","","","","","",""],
     ["VACA","","","","","","","",""],
     ["DEDO","","","","","","","",""],
     ["TELA","","","","","","","",""]],
    col_widths=[4.5,1.3,1.3,1.3,1.3,1.3,1.3,1.3,1.3]
)

exercise_title("1.3.2", "USO FUNCIONAL DA CORRESPONDÊNCIA PARA ESCRITA DE SÍLABAS E PALAVRAS")
habilidades("uso da relação fonema-grafema para codificação, escrita de sílabas simples e palavras regulares")
instrucao("O APLICADOR DITA EM VOZ ALTA. ESCREVA O QUE VOCÊ OUVIU.")
p = doc.add_paragraph()
r = p.add_run("SÍLABAS (ditar: MA / BI / SO / FE / LU / TO):   ")
set_font(r, 10, bold=True)
r2 = p.add_run("______  ______  ______  ______  ______  ______")
set_font(r2, 11)
p.paragraph_format.space_after = Pt(3)
instrucao("PALAVRAS (ditar: PIPA / DADO / BOTO / FIGO / VELA):")
answer_lines(3)

# ── 1.4 LEITURA DE PALAVRAS ────────────────────────────────────────────────
subeixo_header("1.4 — LEITURA DE PALAVRAS")

exercise_title("1.4.1", "LEITURA DE PALAVRAS REGULARES, COMPLEXAS E PSEUDOPALAVRAS (RESPOSTA ORAL)")
habilidades("decodificação de sílabas CV, CVC e complexas; leitura de pseudopalavras (rota fonológica); vocabulário visual frequente")
instrucao("LEIA CADA PALAVRA EM VOZ ALTA. O APLICADOR REGISTRA NA TABELA.")
add_table(
    ["CATEGORIA","PALAVRA","LÊ CORRETAMENTE","HESITA","NÃO LÊ","OBSERVAÇÃO"],
    [["CV simples","BOLA","","","",""],
     ["CV simples","FACA","","","",""],
     ["CV simples","PATO","","","",""],
     ["Complexa (CVC/CCV)","PLANTA","","","",""],
     ["Complexa (CVC/CCV)","PRATO","","","",""],
     ["Complexa (CVC/CCV)","LIVRO","","","",""],
     ["Pseudopalavra","MIBO","","","",""],
     ["Pseudopalavra","TUFELA","","","",""],
     ["Pseudopalavra","PRALITO","","","",""],
     ["Vocab. visual frequente","DE","","","",""],
     ["Vocab. visual frequente","QUE","","","",""],
     ["Vocab. visual frequente","PARA","","","",""]],
    col_widths=[4.2, 2.8, 2.8, 1.8, 1.8, 3]
)

exercise_title("1.4.2", "LIGAÇÃO FIGURA-PALAVRA (DECODIFICAÇÃO AUTÔNOMA)")
habilidades("reconhecimento da palavra escrita, decodificação autônoma, vocabulário visual")
instrucao("LEIA CADA PALAVRA E LIGUE-A À FIGURA CORRESPONDENTE USANDO UM TRAÇO.")
add_table(
    ["PALAVRAS","","FIGURAS (descritas)"],
    [["BORBOLETA","   ↔","[ Figura: cadeira ]"],
     ["CACHORRO","   ↔","[ Figura: borboleta ]"],
     ["SORVETE","   ↔","[ Figura: navio ]"],
     ["NAVIO","   ↔","[ Figura: sorvete ]"],
     ["CADEIRA","   ↔","[ Figura: cachorro ]"]],
    col_widths=[5, 1.5, 9]
)

add_page_break()
cabecalho()

# ── 1.5 FLUÊNCIA LEITORA ───────────────────────────────────────────────────
subeixo_header("1.5 — FLUÊNCIA LEITORA")

exercise_title("1.5.1", "LEITURA EM VOZ ALTA: PRECISÃO, VELOCIDADE E PROSÓDIA")
habilidades("precisão, velocidade, prosódia, ritmo, automatização, expressividade, continuidade")
instrucao("LEIA O TEXTO ABAIXO EM VOZ ALTA, DO COMEÇO ATÉ O FIM, SEM PRESSA.")

tbl = doc.add_table(rows=1, cols=1)
tbl.style = "Table Grid"
c = tbl.rows[0].cells[0]
shade_cell(c, "FAFAFA")
p_text = c.paragraphs[0]
p_text.paragraph_format.space_before = Pt(4)
p_text.paragraph_format.space_after  = Pt(4)
p_text.paragraph_format.left_indent  = Pt(8)
p_text.paragraph_format.right_indent = Pt(8)
r = p_text.add_run(
    "O menino Pedro tem um cachorro chamado Bolinha.\n"
    "Toda manhã, Pedro acorda cedo e leva Bolinha para passear no parque.\n"
    "Os dois correm, brincam e ficam muito felizes juntos.\n"
    "Quando voltam para casa, Bolinha toma água e Pedro toma o café da manhã.\n"
    "Eles são grandes amigos."
)
set_font(r, 12)
doc.add_paragraph().paragraph_format.space_after = Pt(2)

add_table(
    ["INDICADOR DE FLUÊNCIA","ADEQUADO","EM DESENVOLVIMENTO","DIFICULDADE","OBSERVAÇÃO"],
    [["Precisão (lê palavras corretamente)","","","",""],
     ["Velocidade (ritmo adequado à faixa etária)","","","",""],
     ["Prosódia (entonação e pontuação)","","","",""],
     ["Continuidade (sem soletrar / silabação)","","","",""],
     ["Expressividade (variação de voz / pausas)","","","",""]],
    col_widths=[6.5, 2, 3, 2, 3]
)
p = doc.add_paragraph()
r = p.add_run("N.º total de palavras lidas (em 1 min): ________   |   N.º de erros: ________")
set_font(r, 9.5)
p.paragraph_format.space_after = Pt(4)

# ── 1.6 COMPREENSÃO DE TEXTO ───────────────────────────────────────────────
subeixo_header("1.6 — COMPREENSÃO DE TEXTO")

exercise_title("1.6.1", "COMPREENSÃO: INFORMAÇÃO EXPLÍCITA, INFERÊNCIA E SEQUÊNCIA")
habilidades("localização de informação explícita, inferência simples, sequência lógica de eventos, personagem e cenário")
instrucao("RESPONDA ÀS PERGUNTAS SOBRE O TEXTO QUE VOCÊ LEU.")
for q in [
    "1. Qual é o nome do cachorro do menino Pedro?",
    "2. Para onde Pedro e Bolinha vão toda manhã?",
    "3. O que Bolinha faz quando volta para casa?",
    "4. Por que Pedro e Bolinha são felizes juntos? (escreva sua ideia)",
]:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after  = Pt(1)
    r = p.add_run(q)
    set_font(r, 10, bold=True)
    answer_lines(1 if "4." not in q else 2)

instrucao("NUMERE AS FRASES NA ORDEM EM QUE OS FATOS ACONTECEM NO TEXTO (1, 2, 3, 4).")
for item in [
    "Pedro e Bolinha voltam para casa.  (___)",
    "Pedro acorda cedo.  (___)",
    "Bolinha toma água.  (___)",
    "Os dois correm no parque.  (___)",
]:
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(2)
    r = p.add_run(item)
    set_font(r, 10)

# ── 1.7 ESCRITA ────────────────────────────────────────────────────────────
subeixo_header("1.7 — ESCRITA DE PALAVRAS E FRASES")

exercise_title("1.7.1", "DITADO DE PALAVRAS: LETRAS, SÍLABAS E PALAVRAS SIMPLES")
habilidades("escrita de letras isoladas, codificação de sílabas, escrita de palavras regulares, relação fonema-grafema")
instrucao("O APLICADOR DITA EM VOZ ALTA. ESCREVA O QUE VOCÊ OUVIU NAS LINHAS.")
p = doc.add_paragraph()
r = p.add_run("LETRAS (ditar: A / E / M / B / D / F):   ")
set_font(r, 10, bold=True)
r2 = p.add_run("[___]  [___]  [___]  [___]  [___]  [___]")
set_font(r2, 12)
p.paragraph_format.space_after = Pt(3)
p = doc.add_paragraph()
r = p.add_run("SÍLABAS (ditar: PA / BI / SA / TO / FE / LU):   ")
set_font(r, 10, bold=True)
r2 = p.add_run("[____]  [____]  [____]  [____]  [____]  [____]")
set_font(r2, 12)
p.paragraph_format.space_after = Pt(3)
instrucao("PALAVRAS (ditar: CAMA / PIPA / FIGO / DADO / MOLA / NOVO):")
answer_lines(2)

exercise_title("1.7.2", "ESCRITA ESPONTÂNEA DE FRASES")
habilidades("organização frasal, segmentação escrita, autonomia na escrita, relação fonema-grafema em contexto")
instrucao("OBSERVE A FIGURA E ESCREVA UMA FRASE SOBRE O QUE VOCÊ VÊ.")
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(2)
p.paragraph_format.space_after  = Pt(4)
r = p.add_run("[ Figura: criança brincando com bola no parque ]")
set_font(r, 9, italic=True, color=(120,120,120))
answer_lines(3)
instrucao("ESCREVA DUAS FRASES SOBRE VOCÊ MESMO(A). USE PELO MENOS 4 PALAVRAS EM CADA FRASE.")
answer_lines(4)

# ═══════════════════════════════════════════════════════════════════════════
# EIXO 2 — MATEMÁTICA
# ═══════════════════════════════════════════════════════════════════════════
add_page_break()
cabecalho()

eixo_header("EIXO 2 — MATEMÁTICA")

# ── 2.1 RECONHECIMENTO NUMÉRICO ────────────────────────────────────────────
subeixo_header("2.1 — RECONHECIMENTO NUMÉRICO")

exercise_title("2.1.1", "LEITURA E NOMEAÇÃO DE NUMERAIS (RESPOSTA ORAL)")
habilidades("reconhecimento visual de numerais até 1.000, identificação funcional — dinheiro, calendário, temperatura")
instrucao("LEIA CADA NÚMERO EM VOZ ALTA. O APLICADOR REGISTRA NA TABELA.")
add_table(
    ["NUMERAL","CONTEXTO","LÊ CORRETAMENTE","HESITA","NÃO LÊ"],
    [["7","Isolado","","",""],
     ["15","Calendário","","",""],
     ["38","Temperatura","","",""],
     ["100","Dinheiro (R$ 100)","","",""],
     ["524","Isolado","","",""],
     ["1.200","Isolado","","",""]],
    col_widths=[2.5, 4, 3.5, 2.5, 2.5]
)
instrucao("ESCREVA COM ALGARISMOS OS NÚMEROS QUE O APLICADOR FALAR.")
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(2)
r = p.add_run("(ditar: dezesseis / quarenta e três / duzentos e oito / mil e cinquenta)\n\n")
set_font(r, 8.5, italic=True, color=(100,100,100))
r2 = p.add_run("[__________]   [__________]   [__________]   [__________]")
set_font(r2, 13)

# ── 2.2 NOÇÃO DE QUANTIDADE ────────────────────────────────────────────────
subeixo_header("2.2 — NOÇÃO DE QUANTIDADE")

exercise_title("2.2.1", "CORRESPONDÊNCIA NÚMERO-QUANTIDADE, COMPARAÇÃO E ORDENAÇÃO")
habilidades("correspondência número-quantidade, comparação com < > =, ordenação crescente, composição e decomposição")
instrucao("DESENHE A QUANTIDADE DE BOLINHAS PEDIDA EM CADA QUADRINHO.")
add_table(
    ["3 bolinhas","7 bolinhas","12 bolinhas","20 bolinhas"],
    [["","","",""]],
    col_widths=[4,4,4,4]
)
for row in doc.tables[-1].rows[1:]:
    for c in row.cells:
        c.height = Cm(2)
instrucao("COLOQUE  <,  >  ou  =  para comparar os números.")
tbl = doc.add_table(rows=1, cols=9)
tbl.style = "Table Grid"
for i, val in enumerate(["8","  ___  ","12","   |   ","25","  ___  ","25","   |   ","100  ___  99"]):
    cell_text(tbl.rows[0].cells[i], val, size=13, align=WD_ALIGN_PARAGRAPH.CENTER)
doc.add_paragraph().paragraph_format.space_after = Pt(3)
instrucao("ORDENE OS NÚMEROS DO MENOR PARA O MAIOR:   45  –  12  –  78  –  30  –  5")
p = doc.add_paragraph()
r = p.add_run("[_____]  <  [_____]  <  [_____]  <  [_____]  <  [_____]")
set_font(r, 13)
p.paragraph_format.space_after = Pt(4)
instrucao("DECOMPONHA O NÚMERO 38 DE DUAS FORMAS DIFERENTES.")
p = doc.add_paragraph()
r = p.add_run("38 = _______ + _______          38 = _______ + _______")
set_font(r, 12)
p.paragraph_format.space_after = Pt(5)

# ── 2.3 OPERAÇÕES BÁSICAS ──────────────────────────────────────────────────
subeixo_header("2.3 — OPERAÇÕES BÁSICAS")

exercise_title("2.3.1", "ADIÇÃO E SUBTRAÇÃO: CÁLCULO SIMPLES")
habilidades("adição e subtração com e sem apoio concreto, estratégias de cálculo")
instrucao("RESOLVA AS CONTAS. USE O ESPAÇO AO LADO PARA RABISCAR SE PRECISAR.")
add_table(
    ["23\n+14\n───\n   ","45\n+37\n───\n   ","50\n−18\n───\n   ","83\n−45\n───\n   ","124\n+251\n───\n   ","300\n−157\n───\n   "],
    [],
    col_widths=[2.8, 2.8, 2.8, 2.8, 2.8, 2.8]
)
# Ajuste altura
for row in doc.tables[-1].rows:
    for c in row.cells:
        p2 = c.paragraphs[0]
        p2.paragraph_format.space_before = Pt(3)
        p2.paragraph_format.space_after  = Pt(3)

exercise_title("2.3.2", "MULTIPLICAÇÃO E DIVISÃO: AGRUPAMENTO, CÁLCULO E PARTILHA")
habilidades("multiplicação por agrupamento, cálculo básico, divisão por partilha igual")
instrucao("COMPLETE A MULTIPLICAÇÃO USANDO OS GRUPOS. DEPOIS RESOLVA AS DIVISÕES.")
p = doc.add_paragraph()
r = p.add_run("[ ● ● ● ]  [ ● ● ● ]  [ ● ● ● ]  [ ● ● ● ]")
set_font(r, 13)
p.paragraph_format.space_after = Pt(2)
p = doc.add_paragraph()
r = p.add_run("4 grupos de 3  =  _____ × _____  =  ______")
set_font(r, 11)
p.paragraph_format.space_after = Pt(4)
add_table(
    ["6 × 3 =\n______","5 × 7 =\n______","8 × 4 =\n______","20 ÷ 4 =\n______","36 ÷ 6 =\n______","45 ÷ 9 =\n______"],
    [],
    col_widths=[2.8, 2.8, 2.8, 2.8, 2.8, 2.8]
)
p = doc.add_paragraph()
r = p.add_run("12 figurinhas para 4 amigos → cada um recebe: ______")
set_font(r, 11)
p.paragraph_format.space_after = Pt(4)

# ── 2.4 RESOLUÇÃO DE PROBLEMAS ─────────────────────────────────────────────
subeixo_header("2.4 — RESOLUÇÃO DE PROBLEMAS")

exercise_title("2.4.1", "PROBLEMAS COM UMA E DUAS OPERAÇÕES")
habilidades("compreensão do enunciado, identificação de dados e da pergunta, escolha da operação, estratégia de resolução, resposta final")
instrucao("LEIA CADA PROBLEMA. SUBLINHE OS DADOS E CIRCULE A PERGUNTA. DEPOIS RESOLVA E ESCREVA A RESPOSTA.")

for titulo, texto, campos in [
    ("PROBLEMA 1",
     "Ana tem 24 balas. Ela ganhou mais 13 balas de sua avó.\nQuantas balas Ana tem agora?",
     [("Operação: ","__________________________"),("Conta: ","__________________________")]),
    ("PROBLEMA 2",
     "Na escola havia 60 alunos. 18 faltaram. Dos que ficaram, metade foi para a quadra.\nQuantos alunos foram para a quadra?",
     [("1ª operação: ","______________"),("2ª operação: ","______________")]),
]:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.style = "Table Grid"
    shade_cell(tbl.rows[0].cells[0], "FAFAFA")
    c = tbl.rows[0].cells[0]
    p2 = c.paragraphs[0]
    p2.paragraph_format.space_before = Pt(4)
    p2.paragraph_format.space_after  = Pt(2)
    rb = p2.add_run(f"{titulo}: ")
    set_font(rb, 10, bold=True)
    rt = p2.add_run(texto)
    set_font(rt, 10)
    for lbl, blank in campos:
        p3 = c.add_paragraph()
        p3.paragraph_format.space_before = Pt(3)
        p3.paragraph_format.space_after  = Pt(1)
        rl = p3.add_run(lbl)
        set_font(rl, 10, bold=True)
        rb2 = p3.add_run(blank)
        set_font(rb2, 10)
    p4 = c.add_paragraph()
    p4.paragraph_format.space_before = Pt(3)
    p4.paragraph_format.space_after  = Pt(4)
    rr = p4.add_run("Resposta: ")
    set_font(rr, 10, bold=True)
    rb3 = p4.add_run("_" * 60)
    set_font(rb3, 10)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

# ═══════════════════════════════════════════════════════════════════════════
# EIXO 3 — FUNÇÕES EXECUTIVAS
# ═══════════════════════════════════════════════════════════════════════════
add_page_break()
cabecalho()

eixo_header("EIXO 3 — FUNÇÕES EXECUTIVAS")

nota = doc.add_paragraph()
nota.paragraph_format.space_before = Pt(3)
nota.paragraph_format.space_after  = Pt(6)
nota.paragraph_format.left_indent  = Pt(8)
rn = nota.add_run(
    "NOTA AO APLICADOR: Os exercícios de Funções Executivas são instrumentos de observação direta. "
    "O aplicador observa e registra o comportamento ao longo de toda a aplicação e durante as tarefas desta seção."
)
set_font(rn, 8.5, italic=True, color=(80,80,80))
shade_cell_para(nota, "F5F5F5")

# ── 3.1 ATENÇÃO SUSTENTADA ─────────────────────────────────────────────────
subeixo_header("3.1 — ATENÇÃO SUSTENTADA")

exercise_title("3.1.1", "TAREFA DE BUSCA VISUAL SUSTENTADA")
habilidades("manutenção da atenção, seleção de estímulos relevantes, resistência a distrações, conclusão da tarefa")
instrucao("ENCONTRE E PINTE TODOS OS QUADRADINHOS QUE CONTÊM A LETRA 'A'. NÃO PULE NENHUM!")
letras = [
    "M A S T A P B A L O A F",
    "R E A D I A N A U C A V",
    "A G H A J K A Q A X Z A",
    "W A Y A Ê A Ó A Ã A Í A",
    "A B A C A D E A F G A H",
    "I A J A K L A M A N O A",
]
for linha in letras:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after  = Pt(1)
    r = p.add_run(linha)
    set_font(r, 13, bold=True)

p = doc.add_paragraph()
r = p.add_run("Total de 'A' encontrados: ______   |   Tempo gasto: ______   |   Parou antes de terminar? ______")
set_font(r, 9.5)
p.paragraph_format.space_after = Pt(3)
add_table(
    ["COMPORTAMENTO OBSERVADO","SIM","NÃO","PARCIAL","OBSERVAÇÃO"],
    [["Manteve o olhar na tarefa sem se distrair","","","",""],
     ["Retomou a tarefa após distração externa","","","",""],
     ["Concluiu no tempo proposto (≤ 5 min)","","","",""],
     ["Ignorou estímulos irrelevantes do ambiente","","","",""]],
    col_widths=[7.5, 1.5, 1.5, 1.8, 4]
)

exercise_title("3.1.2", "ATENÇÃO SUSTENTADA NA ESCUTA E EXECUÇÃO DE INSTRUÇÃO LONGA")
habilidades("atenção auditiva sustentada, manutenção do engajamento, execução sem repetição da instrução")
instrucao("OUÇA COM ATENÇÃO. O APLICADOR LERÁ UMA INSTRUÇÃO SÓ UMA VEZ. EXECUTE TUDO O QUE ELE PEDIR.")
tbl = doc.add_table(rows=1, cols=1)
tbl.style = "Table Grid"
shade_cell(tbl.rows[0].cells[0], "FAFAFA")
p2 = tbl.rows[0].cells[0].paragraphs[0]
p2.paragraph_format.space_before = Pt(3)
p2.paragraph_format.space_after  = Pt(3)
rb = p2.add_run("[Instrução do aplicador — ler apenas uma vez]: ")
set_font(rb, 9, bold=True)
rt = p2.add_run('"Escreva seu nome no alto da folha. Depois desenhe um triângulo no centro. '
                'Dentro do triângulo, escreva o número 5. Abaixo do triângulo, escreva a palavra SOL."')
set_font(rt, 9, italic=True)
doc.add_paragraph().paragraph_format.space_after = Pt(2)

p = doc.add_paragraph()
r = p.add_run("[espaço de execução livre]")
set_font(r, 9, italic=True, color=(160,160,160))
p.paragraph_format.space_before = Pt(4)
p.paragraph_format.space_after  = Pt(4)
shade_cell_para(p, "FAFAFA")

add_table(
    ["ETAPA DA INSTRUÇÃO","EXECUTOU","NÃO EXECUTOU","PARCIALMENTE"],
    [["Escreveu o nome no alto","","",""],
     ["Desenhou o triângulo no centro","","",""],
     ["Escreveu '5' dentro do triângulo","","",""],
     ["Escreveu 'SOL' abaixo do triângulo","","",""],
     ["Pediu para repetir a instrução","","",""]],
    col_widths=[8.5, 2.5, 3, 2.5]
)

# ── 3.2 CONTROLE INIBITÓRIO ────────────────────────────────────────────────
subeixo_header("3.2 — CONTROLE INIBITÓRIO")

exercise_title("3.2.1", "TAREFA GO / NO-GO (ADAPTADA PARA PAPEL)")
habilidades("controle inibitório, supressão de resposta automática, seguimento de regras, ajuste comportamental")
instrucao("REGRA: PINTE O QUADRINHO SE A FIGURA FOR UM CÍRCULO. NÃO PINTE SE FOR UM QUADRADO.")
p = doc.add_paragraph()
r = p.add_run("EXEMPLO:  ○ → [■]  (pintado)      □ → [ ]  (não pintado)")
set_font(r, 10)
p.paragraph_format.space_after = Pt(4)

sequencia = [("○","[  ]"),("□","[  ]"),("○","[  ]"),("○","[  ]"),("□","[  ]"),("□","[  ]"),
             ("○","[  ]"),("□","[  ]"),("○","[  ]"),("□","[  ]"),("○","[  ]"),("○","[  ]")]
add_table(
    [f"{f}\n{q}" for f, q in sequencia],
    [],
    col_widths=[1.3]*12
)
p = doc.add_paragraph()
r = p.add_run("Erros (pintou quadrado): ______   |   Não pintou círculo: ______")
set_font(r, 9.5)
p.paragraph_format.space_after = Pt(4)

exercise_title("3.2.2", "OBSERVAÇÃO DE CONTROLE INIBITÓRIO DURANTE A AVALIAÇÃO")
habilidades("aguardar a vez, evitar respostas impulsivas, seguir regras, ajustar comportamento após orientação")
instrucao("O APLICADOR PREENCHE ESTA TABELA AO LONGO DE TODA A SESSÃO DE AVALIAÇÃO.")
add_table(
    ["COMPORTAMENTO OBSERVADO","SIM","NÃO","PARCIAL","OBSERVAÇÃO"],
    [["Aguardou a instrução terminar antes de responder","","","",""],
     ["Evitou respostas impulsivas (pensou antes de responder)","","","",""],
     ["Seguiu as regras de cada atividade","","","",""],
     ["Controlou interrupções ao longo da sessão","","","",""],
     ["Ajustou o comportamento após orientação do aplicador","","","",""]],
    col_widths=[7.5, 1.5, 1.5, 1.8, 4]
)

add_page_break()
cabecalho()

# ── 3.3 ORGANIZAÇÃO ────────────────────────────────────────────────────────
subeixo_header("3.3 — ORGANIZAÇÃO")

exercise_title("3.3.1", "SEQUENCIAMENTO LÓGICO DE FIGURAS / PASSOS")
habilidades("organização sequencial, seguimento de etapas lógicas, registro adequado")
instrucao("AS FIGURAS ABAIXO MOSTRAM COMO FAZER UM SANDUÍCHE, MAS ESTÃO FORA DE ORDEM. NUMERE-AS DE 1 A 5.")
add_table(
    ["[ Figura:\nsanduíche\npronto ]\n\nOrdem: ___",
     "[ Figura:\nfatia de pão ]\n\nOrdem: ___",
     "[ Figura:\ncolocar recheio ]\n\nOrdem: ___",
     "[ Figura:\nsegunda fatia\nde pão ]\n\nOrdem: ___",
     "[ Figura:\ntostar /\nchapa ]\n\nOrdem: ___"],
    [],
    col_widths=[3.2, 3.2, 3.2, 3.2, 3.2]
)
for row in doc.tables[-1].rows:
    for c in row.cells: c.height = Cm(3)

instrucao("ESCREVA OS PASSOS NA ORDEM CORRETA COM SUAS PRÓPRIAS PALAVRAS.")
for i in range(1, 6):
    answer_lines(1, label=f"{i}º passo:")

add_table(
    ["COMPORTAMENTO OBSERVADO","SIM","NÃO","PARCIAL"],
    [["Iniciou com os materiais corretos","","",""],
     ["Manteve o espaço de trabalho organizado","","",""],
     ["Seguiu sequência lógica sem dicas","","",""],
     ["Registrou as respostas de forma adequada","","",""]],
    col_widths=[9.5, 2, 2, 3]
)

exercise_title("3.3.2", "CATEGORIZAÇÃO E ORGANIZAÇÃO DE INFORMAÇÕES")
habilidades("categorização, registro organizado, seguimento de instrução com múltiplas categorias")
instrucao("LEIA AS PALAVRAS DA CAIXA E ESCREVA CADA UMA NA COLUNA CERTA.")
tbl = doc.add_table(rows=1, cols=1)
tbl.style = "Table Grid"
shade_cell(tbl.rows[0].cells[0], "FAFAFA")
p2 = tbl.rows[0].cells[0].paragraphs[0]
p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
p2.paragraph_format.space_before = Pt(4)
p2.paragraph_format.space_after  = Pt(4)
r = p2.add_run("LEÃO  |  MAÇÃ  |  GOLFINHO  |  BANANA  |  TUBARÃO  |  MORANGO  |  ELEFANTE  |  ABACAXI")
set_font(r, 12, bold=True)
doc.add_paragraph().paragraph_format.space_after = Pt(2)

add_table(
    ["ANIMAIS","FRUTAS"],
    [["",""],["",""],["",""],["",""]],
    col_widths=[8, 8]
)

# ── 3.4 PLANEJAMENTO ───────────────────────────────────────────────────────
subeixo_header("3.4 — PLANEJAMENTO")

exercise_title("3.4.1", "TAREFA DE PLANEJAMENTO: LABIRINTO E ESTRATÉGIA")
habilidades("compreensão do objetivo, definição de estratégia, execução em etapas, revisão e ajuste diante de erro")
instrucao("ANTES DE TRAÇAR A LINHA, OBSERVE TODO O LABIRINTO. DEPOIS TRACE O CAMINHO DO INÍCIO ATÉ A SAÍDA SEM LEVANTAR O LÁPIS.")

tbl = doc.add_table(rows=1, cols=1)
tbl.style = "Table Grid"
shade_cell(tbl.rows[0].cells[0], "FAFAFA")
c = tbl.rows[0].cells[0]
p2 = c.paragraphs[0]
p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
p2.paragraph_format.space_before = Pt(6)
p2.paragraph_format.space_after  = Pt(6)
r = p2.add_run(
    "[ LABIRINTO — cole ou imprima um labirinto de nível médio aqui.\n"
    "Recomendação: labirinto retangular com entrada no canto superior esquerdo\n"
    "e saída no canto inferior direito — tamanho mínimo 10 × 10 cm. ]"
)
set_font(r, 9, italic=True, color=(130,130,130))
c.height = Cm(5)
doc.add_paragraph().paragraph_format.space_after = Pt(2)

add_table(
    ["COMPORTAMENTO OBSERVADO","SIM","NÃO","PARCIAL","OBSERVAÇÃO"],
    [["Observou o labirinto antes de iniciar","","","",""],
     ["Planejou visualmente o trajeto","","","",""],
     ["Corrigiu o percurso após erro sem desistir","","","",""],
     ["Concluiu o trajeto até a saída","","","",""]],
    col_widths=[7.5, 1.5, 1.5, 1.8, 4]
)

exercise_title("3.4.2", "PLANEJAMENTO DE PRODUÇÃO TEXTUAL EM ETAPAS")
habilidades("definição de objetivo, execução em etapas planejadas, revisão antes de finalizar")
instrucao("ANTES DE ESCREVER A HISTÓRIA, COMPLETE O PLANEJAMENTO. DEPOIS ESCREVA A HISTÓRIA.")
add_table(
    ["PLANEJAMENTO","RESPOSTA"],
    [["Personagem principal:","__________________________________________"],
     ["Onde acontece:","__________________________________________"],
     ["O que acontece:","__________________________________________"],
     ["Como termina:","__________________________________________"]],
    col_widths=[5, 11]
)
instrucao("AGORA ESCREVA SUA HISTÓRIA:")
answer_lines(5)

# ── 3.5 MEMÓRIA DE TRABALHO ────────────────────────────────────────────────
add_page_break()
cabecalho()

subeixo_header("3.5 — MEMÓRIA DE TRABALHO")

exercise_title("3.5.1", "REPETIÇÃO DE DÍGITOS: ORDEM DIRETA E INVERSA (RESPOSTA ORAL)")
habilidades("manutenção de sequência de dígitos, retenção de informação em ordem direta e inversa")
instrucao("O APLICADOR LÊ OS NÚMEROS UM A UM. REPITA-OS NA MESMA ORDEM EM VOZ ALTA.")
add_table(
    ["SEQUÊNCIA (lida pelo aplicador)","REPETE CORRETAMENTE","OMITE","TROCA ORDEM","ACRESCENTA"],
    [["3 — 7","","","",""],
     ["5 — 2 — 8","","","",""],
     ["4 — 1 — 9 — 6","","","",""],
     ["7 — 3 — 5 — 2 — 8","","","",""]],
    col_widths=[5.5, 3.5, 2, 2.5, 2.5]
)
instrucao("AGORA REPITA OS NÚMEROS NA ORDEM INVERSA (DO ÚLTIMO PARA O PRIMEIRO).")
add_table(
    ["SEQUÊNCIA (ordem direta)","ORDEM INVERSA ESPERADA","ACERTOU","NÃO ACERTOU","PARCIAL"],
    [["2 — 5","5 — 2","","",""],
     ["4 — 7 — 1","1 — 7 — 4","","",""],
     ["9 — 3 — 6 — 2","2 — 6 — 3 — 9","","",""]],
    col_widths=[4.5, 4.5, 2.5, 3, 2]
)

exercise_title("3.5.2", "RETENÇÃO E USO DE INFORMAÇÃO EM TAREFA ATIVA")
habilidades("uso de informações recentes durante atividade, execução de comandos sequenciais sem repetição")
instrucao("O APLICADOR CONTA UMA MINIHISTÓRIA UMA ÚNICA VEZ. DEPOIS RESPONDA ÀS PERGUNTAS.")
tbl = doc.add_table(rows=1, cols=1)
tbl.style = "Table Grid"
shade_cell(tbl.rows[0].cells[0], "FAFAFA")
p2 = tbl.rows[0].cells[0].paragraphs[0]
p2.paragraph_format.space_before = Pt(4)
p2.paragraph_format.space_after  = Pt(4)
p2.paragraph_format.left_indent  = Pt(6)
rb = p2.add_run("[Texto do aplicador — ler apenas uma vez]: ")
set_font(rb, 9, bold=True)
rt = p2.add_run('"Maria foi ao mercado e comprou três maçãs, duas laranjas e um mamão. '
                'Na volta, ela encontrou sua amiga Joana e deu a ela uma maçã."')
set_font(rt, 9, italic=True)
doc.add_paragraph().paragraph_format.space_after = Pt(2)

for q in [
    "1. Quantas maçãs Maria comprou no total?",
    "2. O que Maria comprou além das maçãs?",
    "3. Com quantas maçãs Maria ficou no final?",
    "4. Para quem Maria deu a maçã?",
]:
    p = doc.add_paragraph()
    r = p.add_run(q)
    set_font(r, 10, bold=True)
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after  = Pt(1)
    answer_lines(1)

add_table(
    ["COMPORTAMENTO OBSERVADO","SIM","NÃO","PARCIAL","OBSERVAÇÃO"],
    [["Manteve as informações durante a execução","","","",""],
     ["Usou informações recentes (maçãs restantes)","","","",""],
     ["Pediu para repetir a história","","","",""],
     ["Reteve o conteúdo sem precisar anotar","","","",""]],
    col_widths=[7.5, 1.5, 1.5, 1.8, 4]
)

# ═══════════════════════════════════════════════════════════════════════════
# OBSERVAÇÕES DO APLICADOR
# ═══════════════════════════════════════════════════════════════════════════
separator()
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(6)
p.paragraph_format.space_after  = Pt(2)
r = p.add_run("OBSERVAÇÕES DO APLICADOR")
set_font(r, 11, bold=True)

nota2 = doc.add_paragraph()
nota2.paragraph_format.space_before = Pt(0)
nota2.paragraph_format.space_after  = Pt(6)
r2 = nota2.add_run(
    "Registre aqui comportamentos relevantes observados durante toda a aplicação: "
    "reação às tarefas, estratégias adotadas, comunicação, postura, necessidade de repetição "
    "de instruções, cansaço, recusa, outros indicadores relevantes."
)
set_font(r2, 8.5, italic=True, color=(80,80,80))

for _ in range(10):
    answer_lines(1)

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(14)
p.paragraph_format.space_after  = Pt(2)
r = p.add_run("Aplicador responsável: ")
set_font(r, 10, bold=True)
r2 = p.add_run("_" * 40 + "          Assinatura: " + "_" * 30)
set_font(r2, 10)

# ── Salvar ──────────────────────────────────────────────────────────────────
doc.save("/home/user/ferramentas/avaliacao-psicopedagogica-diagnostica.docx")
print("DOCX gerado com sucesso!")
