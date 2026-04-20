#!/usr/bin/env python3
"""
Processador de Licoes — Revista Educacional Crista
Layout definitivo: capa full-page · cabeçalho/rodapé correntes · hierarquia de títulos
Sistema de paletas automático por número de lição

Uso:
    python processar.py                   → processa todos os arquivos em 01_ENTRADA/
    python processar.py licao01.txt       → processa arquivo específico
"""

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os
import sys

# ============================================================
# IDENTIDADE DA REVISTA — edite aqui uma única vez
# ============================================================
REVISTA_NOME = 'ADP ESCOLA DOMINICAL'
SERIE_NOME   = 'Série: Fundamentos da Fé'
EDICAO_NOME  = '2026 · Trim. 2'

# ============================================================
# TIPOGRAFIA
# ============================================================
FONTE_CORPO  = 'Georgia'
FONTE_LABELS = 'Arial'

PT_TITULO    = 14
PT_SUBTITULO = 11
PT_CORPO     = 13
PT_TOPICO    = 11
PT_SUB       = 11
PT_LABEL     = 8
PT_VERSO     = 11
PT_REF       = 10
PT_HEADER    = 7
PT_META      = 6

# ============================================================
# SISTEMA DE PALETAS DE COR
# Cada lição recebe automaticamente uma paleta pelo seu número.
# Ciclo: lição 1→azul, 2→vinho, 3→verde, 4→dourado, 5→roxo,
#        6→azul novamente, e assim por diante.
# O arquivo de entrada pode sobrescrever com: PALETA: vinho
# ============================================================

PALETAS = {
    # nome        principal   medio     acento    light     ultra     conclusao
    'azul':    ('1A3A6B', '3060A8', '8AB4E8', 'E8F0FB', 'F4F7FD', '152D56'),
    'vinho':   ('6B1A2A', '9E2840', 'E8A0AB', 'FBEAEC', 'FDF5F6', '3D0D15'),
    'verde':   ('1B5E3B', '2D9058', '7ECBA1', 'E0F4EB', 'F2FAF5', '0D3320'),
    'dourado': ('7A5C00', 'A87C00', 'DEAD3A', 'FAF3D0', 'FDFAEE', '4A3800'),
    'roxo':    ('3D1A6B', '6040A8', 'B89CE8', 'EDE8FB', 'F7F5FD', '250D44'),
}

CICLO_PALETAS = ['azul', 'vinho', 'verde', 'dourado', 'roxo']


def get_paleta(licao_num_str, override=None):
    """Retorna o dict de cores da paleta para esta lição."""
    if override and override.lower() in PALETAS:
        nome = override.lower()
    else:
        try:
            idx = (int(licao_num_str) - 1) % len(CICLO_PALETAS)
        except (ValueError, TypeError):
            idx = 0
        nome = CICLO_PALETAS[idx]

    keys = ('principal', 'medio', 'acento', 'light', 'ultra', 'conclusao')
    return dict(zip(keys, PALETAS[nome])), nome


def hex_to_rgb(h):
    h = h.lstrip('#')
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


# ============================================================
# HELPERS CORE
# ============================================================

def spacing(p, bef=0, aft=4, line=None, exact_cm=None):
    pr = p._p.get_or_add_pPr()
    for o in pr.findall(qn('w:spacing')): pr.remove(o)
    s = OxmlElement('w:spacing')
    s.set(qn('w:before'), str(int(bef * 20)))
    s.set(qn('w:after'),  str(int(aft  * 20)))
    if exact_cm:
        s.set(qn('w:line'),     str(int(exact_cm * 1440 / 2.54)))
        s.set(qn('w:lineRule'), 'exact')
    elif line:
        s.set(qn('w:line'),     str(int(line * 240)))
        s.set(qn('w:lineRule'), 'auto')
    pr.append(s)


def indent(p, left=0, right=0):
    pr = p._p.get_or_add_pPr()
    for o in pr.findall(qn('w:ind')): pr.remove(o)
    i = OxmlElement('w:ind')
    if left:  i.set(qn('w:left'),  str(int(left  * 1440 / 2.54)))
    if right: i.set(qn('w:right'), str(int(right * 1440 / 2.54)))
    pr.append(i)


def shading(p, fill_hex):
    pr = p._p.get_or_add_pPr()
    for o in pr.findall(qn('w:shd')): pr.remove(o)
    s = OxmlElement('w:shd')
    s.set(qn('w:val'), 'clear')
    s.set(qn('w:color'), 'auto')
    s.set(qn('w:fill'), fill_hex.lstrip('#'))
    pr.append(s)


def border(p, sides='top', sz=12, color='1A3A6B', space=4):
    pr = p._p.get_or_add_pPr()
    for o in pr.findall(qn('w:pBdr')): pr.remove(o)
    bd = OxmlElement('w:pBdr')
    for side in sides.split(','):
        e = OxmlElement(f'w:{side.strip()}')
        e.set(qn('w:val'), 'single')
        e.set(qn('w:sz'),    str(sz))
        e.set(qn('w:space'), str(space))
        e.set(qn('w:color'), color.lstrip('#'))
        bd.append(e)
    pr.append(bd)


def keep_together(p):
    pr = p._p.get_or_add_pPr()
    pr.append(OxmlElement('w:keepNext'))


def run(p, txt, bold=False, italic=False, pt=None, col=None, font=None, caps=False):
    r = p.add_run(txt)
    r.font.name   = font or FONTE_CORPO
    r.font.size   = Pt(pt or PT_CORPO)
    r.font.bold   = bold
    r.font.italic = italic
    if col:  r.font.color.rgb = col
    if caps: r.font.all_caps  = True
    return r


def label_p(doc, txt, col_hex, aft=2, left_ind=0):
    p = doc.add_paragraph()
    run(p, txt, bold=True, pt=PT_LABEL,
        col=hex_to_rgb(col_hex), font=FONTE_LABELS, caps=True)
    if left_ind: indent(p, left=left_ind)
    spacing(p, bef=0, aft=aft)
    return p


def body(doc, txt, ind_cm=0):
    p = doc.add_paragraph()
    r = p.add_run(txt)
    r.font.name      = FONTE_CORPO
    r.font.size      = Pt(PT_CORPO)
    r.font.color.rgb = hex_to_rgb('1E1E2E')
    p.alignment      = WD_ALIGN_PARAGRAPH.JUSTIFY
    spacing(p, bef=0, aft=4, line=1.15)
    if ind_cm: indent(p, left=ind_cm)
    return p


def page_num_field(run_obj):
    """Insere campo PAGE automático."""
    r = run_obj._r
    begin = OxmlElement('w:fldChar'); begin.set(qn('w:fldCharType'), 'begin')
    instr = OxmlElement('w:instrText')
    instr.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    instr.text = ' PAGE '
    end = OxmlElement('w:fldChar'); end.set(qn('w:fldCharType'), 'end')
    r.append(begin); r.append(instr); r.append(end)


def add_tab_stops(p, *stops):
    """stops = (pos_cm, 'left'|'center'|'right')"""
    pr = p._p.get_or_add_pPr()
    for o in pr.findall(qn('w:tabs')): pr.remove(o)
    tabs = OxmlElement('w:tabs')
    for pos_cm, align in stops:
        t = OxmlElement('w:tab')
        t.set(qn('w:val'), align)
        t.set(qn('w:pos'), str(int(pos_cm * 1440 / 2.54)))
        tabs.append(t)
    pr.append(tabs)


# ============================================================
# CONFIGURAÇÃO DE SEÇÃO
# ============================================================

def cfg_section(sec, top_cm=1.5, bot_cm=1.5, lat_cm=1.5, cols=1):
    sec.top_margin    = Cm(top_cm)
    sec.bottom_margin = Cm(bot_cm)
    sec.left_margin   = Cm(lat_cm)
    sec.right_margin  = Cm(lat_cm)
    sec.page_width    = Cm(21.0)
    sec.page_height   = Cm(29.7)
    sp = sec._sectPr
    for old in sp.findall(qn('w:cols')): sp.remove(old)
    c = OxmlElement('w:cols')
    c.set(qn('w:num'), str(cols))
    c.set(qn('w:equalWidth'), '1')
    if cols > 1:
        c.set(qn('w:space'), str(int(0.5 * 1440 / 2.54)))
    sp.append(c)


def enable_diff_first_page(section):
    sp = section._sectPr
    for o in sp.findall(qn('w:titlePg')): sp.remove(o)
    sp.append(OxmlElement('w:titlePg'))


def set_hf_dist(section, hdr_cm=0.5, ftr_cm=0.7):
    sp = section._sectPr
    pgMar = sp.find(qn('w:pgMar'))
    if pgMar is None:
        pgMar = OxmlElement('w:pgMar'); sp.append(pgMar)
    pgMar.set(qn('w:header'), str(int(hdr_cm * 1440 / 2.54)))
    pgMar.set(qn('w:footer'), str(int(ftr_cm * 1440 / 2.54)))


# ============================================================
# CABEÇALHO E RODAPÉ CORRENTES
# ============================================================

def setup_header(section, licao_num, titulo, pal):
    hdr = section.header
    hdr.is_linked_to_previous = False
    hp = hdr.paragraphs[0]; hp.clear()

    run(hp, f'LIÇÃO {licao_num}', bold=True, pt=PT_HEADER,
        col=hex_to_rgb(pal['acento']), font=FONTE_LABELS, caps=True)
    run(hp, '  ·  ', pt=PT_HEADER,
        col=hex_to_rgb(pal['acento']), font=FONTE_LABELS)
    titulo_curto = titulo if len(titulo) <= 60 else titulo[:60] + '…'
    run(hp, titulo_curto.upper(), bold=True, pt=PT_HEADER,
        col=hex_to_rgb('FFFFFF'), font=FONTE_LABELS)

    shading(hp, pal['principal'])
    border(hp, sides='bottom', sz=4, color=pal['acento'], space=0)
    indent(hp, left=0.3)
    spacing(hp, bef=4, aft=4)


def setup_footer(section, titulo, pal):
    ftr = section.footer
    ftr.is_linked_to_previous = False
    fp = ftr.paragraphs[0]; fp.clear()

    content_w = 18.0  # A4 21cm - 2×1.5cm
    add_tab_stops(fp, (content_w / 2, 'center'), (content_w, 'right'))

    run(fp, SERIE_NOME + '  ·  ' + EDICAO_NOME,
        pt=PT_META, col=hex_to_rgb('888899'), font=FONTE_LABELS)

    fp.add_run('\t')
    r_num = run(fp, '', bold=True, pt=8,
                col=hex_to_rgb(pal['principal']), font=FONTE_LABELS)
    page_num_field(r_num)

    run(fp, '\t' + REVISTA_NOME, pt=PT_META,
        col=hex_to_rgb('888899'), font=FONTE_LABELS)

    border(fp, sides='top', sz=4, color='CCCCCC', space=3)
    spacing(fp, bef=3, aft=3)


# ============================================================
# PARSER DO ARQUIVO DE ENTRADA
# ============================================================

def _uses_heading_styles(doc):
    """Detecta se o .docx usa estilos de Heading em vez de palavras-chave."""
    for p in doc.paragraphs:
        if p.style.name.startswith('Heading'):
            return True
    return False


def _strip_roman(text):
    """Remove prefixo de numeral romano seguido de traço: 'I - texto' → 'texto'."""
    import re
    return re.sub(r'^[IVX]+\s*[-–]\s*', '', text).strip()


def parse_docx_by_styles(doc):
    """Parser para .docx com estilos Heading1/2/3 (formato nativo do Word)."""
    lesson = {
        'licao_num': '', 'titulo': '', 'subtitulo': '',
        'paleta':    '',
        'versiculo': [], 'verdade': [], 'objetivos': [],
        'referencias': '', 'leit_comp': '',
        'introducao': [],
        'topicos': [],
        'conclusao': [],
        'complementares': [],
    }

    section = None
    cur_topic = None
    cur_sub = None
    cur_comp = None
    first_normal_after_h2 = False

    SECS_CAPA = {
        'VERSÍCULO-CHAVE': 'versiculo', 'VERSICULO-CHAVE': 'versiculo',
        'VERSÍCULO CHAVE': 'versiculo', 'VERSICULO CHAVE': 'versiculo',
        'VERDADE NA PRÁTICA': 'verdade', 'VERDADE NA PRATICA': 'verdade',
        'OBJETIVOS DA LIÇÃO': 'objetivos', 'OBJETIVOS DA LICAO': 'objetivos',
        'OBJETIVOS': 'objetivos',
        'TEXTOS DE REFERÊNCIA': 'referencias', 'TEXTOS DE REFERENCIA': 'referencias',
        'REFERÊNCIAS': 'referencias', 'REFERENCIAS': 'referencias',
        'LEITURA COMPLEMENTAR': 'leit_comp',
    }
    SECS_CONTEUDO = {
        'INTRODUÇÃO': 'introducao', 'INTRODUCAO': 'introducao', 'INTRODUÇÃO': 'introducao',
        'CONCLUSÃO': 'conclusao', 'CONCLUSAO': 'conclusao',
    }

    for p in doc.paragraphs:
        style = p.style.name
        txt = p.text.strip()
        if not txt:
            continue
        UP = txt.upper()

        if style == 'Heading 1' or style == 'Heading1':
            first_normal_after_h2 = False
            # Detectar número da lição: "LIÇÃO 1", "LICAO 3" etc.
            import re
            m = re.match(r'LI[ÇC][AÃ]O\s+(\d+)', UP)
            if m:
                lesson['licao_num'] = m.group(1)
                section = None
                continue

            # Tópico: "TÓPICO 1 — TÍTULO" ou "TÓPICO 1 - TÍTULO"
            m = re.match(r'T[ÓO]PICO\s+(\d+)\s*[—–-]\s*(.*)', txt, re.IGNORECASE)
            if m:
                num = m.group(1); titop = m.group(2).strip()
                cur_topic = {'titulo': f'{num} — {titop}', 'texto': [], 'subtopicos': []}
                lesson['topicos'].append(cur_topic)
                cur_sub = cur_comp = None
                section = 'topico'
                continue

            # Seções da capa
            sec = SECS_CAPA.get(UP)
            if sec:
                section = sec
                cur_topic = cur_sub = cur_comp = None
                continue

            # Seções do conteúdo
            sec = SECS_CONTEUDO.get(UP)
            if sec:
                section = sec
                cur_topic = cur_sub = cur_comp = None
                continue

            # Complementar (Desafio, Perguntas etc.)
            cur_comp = {'titulo': txt, 'texto': []}
            lesson['complementares'].append(cur_comp)
            section = 'complementar'
            cur_topic = cur_sub = None

        elif style == 'Heading 2' or style == 'Heading2':
            # Título principal da lição
            lesson['titulo'] = txt
            first_normal_after_h2 = True
            section = None
            cur_topic = cur_sub = cur_comp = None

        elif style == 'Heading 3' or style == 'Heading3':
            first_normal_after_h2 = False
            # Subtópico: "1.1 Título: corpo do texto..."
            import re
            m = re.match(r'(\d+\.\d+)\s+(.*)', txt)
            if m:
                num_s = m.group(1)
                resto = m.group(2)
                # Separar título do corpo (primeira ocorrência de ': ')
                if ': ' in resto:
                    titulo_sub, corpo = resto.split(': ', 1)
                    cur_sub = {'titulo': f'{num_s}  {titulo_sub}', 'texto': [corpo] if corpo else []}
                else:
                    cur_sub = {'titulo': f'{num_s}  {resto}', 'texto': []}
                if cur_topic:
                    cur_topic['subtopicos'].append(cur_sub)
                section = 'subtopico'
            else:
                # Heading3 sem número → texto de tópico ou subtópico genérico
                if cur_topic is not None:
                    cur_topic['texto'].append(txt)

        else:
            # Parágrafo Normal
            if first_normal_after_h2:
                lesson['subtitulo'] = txt
                first_normal_after_h2 = False
                continue

            if section == 'versiculo':
                lesson['versiculo'].append(txt)
            elif section == 'verdade':
                lesson['verdade'].append(txt)
            elif section == 'objetivos':
                lesson['objetivos'].append(_strip_roman(txt))
            elif section == 'referencias':
                if lesson['referencias']:
                    lesson['referencias'] += ' ' + txt
                else:
                    lesson['referencias'] = txt
            elif section == 'leit_comp':
                if lesson['leit_comp']:
                    lesson['leit_comp'] += ' ' + txt
                else:
                    lesson['leit_comp'] = txt
            elif section == 'introducao':
                lesson['introducao'].append(txt)
            elif section == 'topico' and cur_topic is not None:
                cur_topic['texto'].append(txt)
            elif section == 'subtopico' and cur_sub is not None:
                cur_sub['texto'].append(txt)
            elif section == 'conclusao':
                lesson['conclusao'].append(txt)
            elif section == 'complementar' and cur_comp is not None:
                cur_comp['texto'].append(txt)

    return lesson


def parse_file(filepath):
    lesson = {
        'licao_num': '', 'titulo': '', 'subtitulo': '',
        'paleta':    '',
        'versiculo': [], 'verdade': [], 'objetivos': [],
        'referencias': '', 'leit_comp': '',
        'introducao': [],
        'topicos': [],
        'conclusao': [],
        'complementares': [],
    }

    if filepath.lower().endswith('.docx'):
        doc = Document(filepath)
        if _uses_heading_styles(doc):
            return parse_docx_by_styles(doc)
        lines = [p.text for p in doc.paragraphs]
    else:
        with open(filepath, 'r', encoding='utf-8') as f:
            lines = f.readlines()

    lines = [l.rstrip('\n').strip() for l in lines]
    section = None; cur_topic = None; cur_sub = None
    cur_comp = None; in_content = False

    for line in lines:
        if line in ('---CONTEUDO---', '---CONTEÚDO---'):
            in_content = True; section = None; continue

        UP = line.upper()

        if not in_content:
            if   UP.startswith('LICAO:')   or UP.startswith('LIÇÃO:'):
                lesson['licao_num']  = line.split(':',1)[1].strip()
            elif UP.startswith('TITULO:')  or UP.startswith('TÍTULO:'):
                lesson['titulo']     = line.split(':',1)[1].strip()
            elif UP.startswith('SUBTITULO:') or UP.startswith('SUBTÍTULO:'):
                lesson['subtitulo']  = line.split(':',1)[1].strip()
            elif UP.startswith('PALETA:'):
                lesson['paleta']     = line.split(':',1)[1].strip()
            elif UP.startswith('VERSICULO CHAVE:') or UP.startswith('VERSÍCULO CHAVE:'):
                val = line.split(':',1)[1].strip()
                if val: lesson['versiculo'].append(val)
                section = 'versiculo'
            elif UP.startswith('VERDADE NA PRATICA:') or UP.startswith('VERDADE NA PRÁTICA:'):
                val = line.split(':',1)[1].strip()
                if val: lesson['verdade'].append(val)
                section = 'verdade'
            elif UP.startswith('OBJETIVOS:'):
                section = 'objetivos'
            elif UP.startswith('REFERENCIAS:') or UP.startswith('REFERÊNCIAS:'):
                lesson['referencias'] = line.split(':',1)[1].strip()
                section = 'referencias'
            elif UP.startswith('LEITURA COMPLEMENTAR:'):
                lesson['leit_comp']  = line.split(':',1)[1].strip()
                section = 'leit_comp'
            elif line and section:
                if   section == 'versiculo': lesson['versiculo'].append(line)
                elif section == 'verdade':   lesson['verdade'].append(line)
                elif section == 'objetivos':
                    item = line.lstrip('-•').strip()
                    if item: lesson['objetivos'].append(item)
        else:
            if   UP.startswith('INTRODUCAO:') or UP.startswith('INTRODUÇÃO:'):
                section = 'introducao'; cur_topic = cur_sub = cur_comp = None
                val = line.split(':',1)[1].strip()
                if val: lesson['introducao'].append(val)
            elif UP.startswith('TOPICO:') or UP.startswith('TÓPICO:'):
                section = 'topico'; cur_sub = cur_comp = None
                titulo = line.split(':',1)[1].strip()
                cur_topic = {'titulo': titulo, 'texto': [], 'subtopicos': []}
                lesson['topicos'].append(cur_topic)
            elif UP.startswith('SUBTOPICO:') or UP.startswith('SUBTÓPICO:'):
                section = 'subtopico'; cur_comp = None
                titulo = line.split(':',1)[1].strip()
                cur_sub = {'titulo': titulo, 'texto': []}
                if cur_topic: cur_topic['subtopicos'].append(cur_sub)
            elif UP.startswith('CONCLUSAO:') or UP.startswith('CONCLUSÃO:'):
                section = 'conclusao'; cur_topic = cur_sub = cur_comp = None
                val = line.split(':',1)[1].strip()
                if val: lesson['conclusao'].append(val)
            elif UP.startswith('COMPLEMENTAR:'):
                section = 'complementar'; cur_topic = cur_sub = None
                titulo = line.split(':',1)[1].strip()
                cur_comp = {'titulo': titulo, 'texto': []}
                lesson['complementares'].append(cur_comp)
            elif line:
                if   section == 'introducao':                     lesson['introducao'].append(line)
                elif section == 'topico'      and cur_topic:      cur_topic['texto'].append(line)
                elif section == 'subtopico'   and cur_sub:        cur_sub['texto'].append(line)
                elif section == 'conclusao':                      lesson['conclusao'].append(line)
                elif section == 'complementar' and cur_comp:      cur_comp['texto'].append(line)

    return lesson


# ============================================================
# GERADOR DO DOCUMENTO WORD
# ============================================================

def build_document(lesson, output_path):
    pal, pal_nome = get_paleta(lesson['licao_num'], lesson.get('paleta'))

    doc = Document()
    doc.styles['Normal'].font.name = FONTE_CORPO
    doc.styles['Normal'].font.size = Pt(PT_CORPO)

    # ──────────────────────────────────────────────────────────
    # SEÇÃO 1 — CAPA FULL-PAGE (margem zero, cor sangra às bordas)
    # ──────────────────────────────────────────────────────────
    s1 = doc.sections[0]
    s1.top_margin = s1.left_margin = s1.right_margin = Cm(0)
    s1.bottom_margin = Cm(1.0)
    s1.page_width  = Cm(21.0)
    s1.page_height = Cm(29.7)

    sp1 = s1._sectPr
    for old in sp1.findall(qn('w:cols')): sp1.remove(old)
    c = OxmlElement('w:cols'); c.set(qn('w:num'), '1'); sp1.append(c)
    enable_diff_first_page(s1)   # cabeçalho da capa fica vazio

    # ── META STRIP (topo, fundo sólido fino) ──────────────────
    p = doc.add_paragraph()
    run(p, '  ' + REVISTA_NOME, bold=True, pt=PT_META,
        col=hex_to_rgb('FFFFFF'), font=FONTE_LABELS, caps=True)
    run(p, '  ·  ', pt=PT_META, col=hex_to_rgb(pal['acento']), font=FONTE_LABELS)
    run(p, SERIE_NOME.upper(), pt=PT_META,
        col=hex_to_rgb('BBCCDD'), font=FONTE_LABELS)
    run(p, '  ·  ', pt=PT_META, col=hex_to_rgb(pal['acento']), font=FONTE_LABELS)
    run(p, EDICAO_NOME, pt=PT_META, col=hex_to_rgb('BBCCDD'), font=FONTE_LABELS)
    shading(p, pal['principal']); spacing(p, bef=7, aft=7)

    # ── ESPAÇADOR BRANCO ───────────────────────────────────────
    p = doc.add_paragraph(); run(p, '')
    spacing(p, bef=0, aft=0, exact_cm=1.2)

    # ── LINHA GROSSA DECORATIVA (topo do bloco de título) ──────
    p = doc.add_paragraph(); run(p, '')
    border(p, sides='top', sz=24, color=pal['principal'], space=0)
    indent(p, left=1.2, right=1.2)
    spacing(p, bef=0, aft=0, exact_cm=0.15)

    # ── LINHA FINA ACENTO (logo abaixo da grossa) ──────────────
    p = doc.add_paragraph(); run(p, '')
    border(p, sides='top', sz=4, color=pal['acento'], space=0)
    indent(p, left=1.2, right=1.2)
    spacing(p, bef=0, aft=0, exact_cm=0.4)

    # ── NÚMERO DA LIÇÃO (grande, como elemento gráfico) ─────────
    p = doc.add_paragraph()
    run(p, 'LIÇÃO', bold=True, pt=7,
        col=hex_to_rgb(pal['acento']), font=FONTE_LABELS, caps=True)
    run(p, '  ' + lesson['licao_num'], bold=True, pt=28,
        col=hex_to_rgb(pal['principal']), font=FONTE_LABELS)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    indent(p, left=1.2)
    spacing(p, bef=4, aft=0)

    # ── LINHA DIVISÓRIA FINA ENTRE NÚMERO E TÍTULO ──────────────
    p = doc.add_paragraph(); run(p, '')
    border(p, sides='bottom', sz=2, color=pal['acento'], space=0)
    indent(p, left=1.2, right=1.2)
    spacing(p, bef=0, aft=0, exact_cm=0.25)

    # ── TÍTULO PRINCIPAL ────────────────────────────────────────
    p = doc.add_paragraph()
    run(p, lesson['titulo'], bold=True, pt=PT_TITULO,
        col=hex_to_rgb(pal['principal']))
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    indent(p, left=1.2)
    spacing(p, bef=6, aft=3)

    # ── SUBTÍTULO ───────────────────────────────────────────────
    if lesson['subtitulo']:
        p = doc.add_paragraph()
        run(p, lesson['subtitulo'], italic=True,
            pt=PT_SUBTITULO, col=hex_to_rgb(pal['medio']))
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        indent(p, left=1.2)
        spacing(p, bef=0, aft=6)

    # ── LINHA DUPLA SEPARADORA (fecha bloco, abre conteúdo) ─────
    p = doc.add_paragraph(); run(p, '')
    border(p, sides='bottom', sz=4, color=pal['acento'], space=0)
    indent(p, left=1.2, right=1.2)
    spacing(p, bef=0, aft=0, exact_cm=0.15)

    p = doc.add_paragraph(); run(p, '')
    border(p, sides='bottom', sz=16, color=pal['principal'], space=0)
    indent(p, left=1.2, right=1.2)
    spacing(p, bef=0, aft=0, exact_cm=0.5)

    # ── VERSÍCULO CHAVE ────────────────────────────────────────
    label_p(doc, 'Versículo Chave', pal['principal'], aft=2, left_ind=1.2)

    p = doc.add_paragraph()
    versiculo_full = ' '.join(lesson['versiculo'])
    run(p, versiculo_full, italic=True, pt=PT_VERSO,
        col=hex_to_rgb(pal['principal']))
    shading(p, pal['light'])
    border(p, sides='left', sz=20, color=pal['principal'])
    indent(p, left=1.2, right=1.2)
    spacing(p, bef=2, aft=6, line=1.2)

    # ── VERDADE NA PRÁTICA ─────────────────────────────────────
    label_p(doc, 'Verdade na Prática', pal['principal'], aft=2, left_ind=1.2)

    p = doc.add_paragraph()
    run(p, ' '.join(lesson['verdade']), pt=PT_VERSO,
        col=hex_to_rgb('1E1E2E'))
    shading(p, pal['ultra'])
    border(p, sides='left', sz=14, color=pal['medio'])
    indent(p, left=1.2, right=1.2)
    spacing(p, bef=2, aft=6, line=1.2)

    # ── OBJETIVOS DA LIÇÃO ─────────────────────────────────────
    label_p(doc, 'Objetivos da Lição', pal['principal'], aft=3, left_ind=1.2)

    for i, obj in enumerate(lesson['objetivos'], 1):
        p = doc.add_paragraph()
        run(p, f'{i:02d}  ', bold=True, pt=PT_LABEL,
            col=hex_to_rgb(pal['principal']), font=FONTE_LABELS)
        run(p, obj, pt=PT_VERSO, col=hex_to_rgb('1E1E2E'))
        border(p, sides='top', sz=8, color=pal['light'])
        indent(p, left=1.2, right=1.2)
        spacing(p, bef=4, aft=2)

    # ── DIVISÓRIA ──────────────────────────────────────────────
    p = doc.add_paragraph(); run(p, '')
    border(p, sides='bottom', sz=4, color='DDDDDD')
    indent(p, left=1.2, right=1.2)
    spacing(p, bef=6, aft=5)

    # ── TEXTOS DE REFERÊNCIA ───────────────────────────────────
    label_p(doc, 'Textos de Referência', '888899', aft=2, left_ind=1.2)

    refs = lesson['referencias']
    if isinstance(refs, list):
        for ref, texto in refs:
            p = doc.add_paragraph()
            run(p, ref + '  ', bold=True, pt=PT_LABEL,
                col=hex_to_rgb(pal['principal']), font=FONTE_LABELS)
            run(p, texto, pt=PT_REF, col=hex_to_rgb('1E1E2E'))
            indent(p, left=1.2, right=1.2); spacing(p, bef=0, aft=2)
    else:
        p = doc.add_paragraph()
        run(p, refs, pt=PT_REF, col=hex_to_rgb('1E1E2E'))
        indent(p, left=1.2, right=1.2); spacing(p, bef=0, aft=2)

    # ── LEITURA COMPLEMENTAR ───────────────────────────────────
    label_p(doc, 'Leitura Complementar', '888899', aft=2, left_ind=1.2)

    leit = lesson['leit_comp']
    if isinstance(leit, list):
        p = doc.add_paragraph()
        indent(p, left=1.2, right=1.2)
        for dia, ref in leit:
            run(p, dia + ': ', bold=True, pt=PT_REF,
                col=hex_to_rgb(pal['principal']), font=FONTE_LABELS)
            run(p, ref + '    ', pt=PT_REF, col=hex_to_rgb('1E1E2E'))
        spacing(p, bef=0, aft=0)
    else:
        p = doc.add_paragraph()
        run(p, leit, pt=PT_REF, col=hex_to_rgb('1E1E2E'))
        indent(p, left=1.2, right=1.2); spacing(p, bef=0, aft=0)

    # ──────────────────────────────────────────────────────────
    # SEÇÃO 2 — CONTEÚDO (2 colunas · cabeçalho/rodapé correntes)
    # ──────────────────────────────────────────────────────────
    s2 = doc.add_section(WD_SECTION.NEW_PAGE)
    cfg_section(s2, top_cm=1.8, bot_cm=1.8, lat_cm=1.5, cols=2)
    set_hf_dist(s2, hdr_cm=0.5, ftr_cm=0.7)
    setup_header(s2, lesson['licao_num'], lesson['titulo'], pal)
    setup_footer(s2, lesson['titulo'], pal)

    # ── INTRODUÇÃO ─────────────────────────────────────────────
    if lesson['introducao']:
        p = doc.add_paragraph()
        run(p, 'INTRODUÇÃO', bold=True, pt=PT_TOPICO,
            col=hex_to_rgb(pal['principal']), font=FONTE_LABELS, caps=True)
        border(p, sides='bottom', sz=8, color=pal['medio'])
        spacing(p, bef=0, aft=5); keep_together(p)

        for txt in lesson['introducao']:
            body(doc, txt)

    # ── TÓPICOS ────────────────────────────────────────────────
    for topico in lesson['topicos']:
        p = doc.add_paragraph()
        run(p, topico['titulo'].upper(), bold=True, pt=PT_TOPICO,
            col=hex_to_rgb(pal['principal']), font=FONTE_LABELS)
        shading(p, pal['light'])
        border(p, sides='left', sz=20, color=pal['principal'])
        indent(p, left=0.3)
        spacing(p, bef=10, aft=5); keep_together(p)

        for txt in topico['texto']:
            body(doc, txt)

        for sub in topico['subtopicos']:
            # Separa número do título (ex: "1.1  Título")
            partes = sub['titulo'].split('  ', 1)
            num_s  = partes[0].strip() if len(partes) == 2 else ''
            txt_s  = partes[1].strip() if len(partes) == 2 else sub['titulo']

            p = doc.add_paragraph()
            if num_s:
                run(p, num_s + '  ', bold=True, pt=PT_SUB,
                    col=hex_to_rgb(pal['acento']), font=FONTE_LABELS)
            run(p, txt_s, bold=True, italic=True,
                pt=PT_SUB, col=hex_to_rgb(pal['medio']))
            border(p, sides='left', sz=10, color=pal['acento'])
            indent(p, left=0.45)
            spacing(p, bef=8, aft=3); keep_together(p)

            for txt in sub['texto']:
                body(doc, txt, ind_cm=0.45)

    # ── CONCLUSÃO — sem fundo escuro, destaque por borda e cor ───
    if lesson['conclusao']:
        p = doc.add_paragraph()
        run(p, 'CONCLUSÃO', bold=True, pt=PT_LABEL,
            col=hex_to_rgb(pal['principal']), font=FONTE_LABELS, caps=True)
        border(p, sides='top', sz=12, color=pal['principal'], space=4)
        indent(p, left=0.3); spacing(p, bef=12, aft=3); keep_together(p)

        for txt in lesson['conclusao']:
            p = doc.add_paragraph()
            run(p, txt, pt=PT_VERSO, col=hex_to_rgb(pal['principal']))
            border(p, sides='left', sz=20, color=pal['principal'])
            shading(p, pal['light'])
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            indent(p, left=0.3, right=0.2)
            spacing(p, bef=0, aft=5, line=1.2)

    # ── COMPLEMENTARES ─────────────────────────────────────────
    for comp in lesson['complementares']:
        p = doc.add_paragraph()
        run(p, comp['titulo'].upper(), bold=True, pt=PT_TOPICO,
            col=hex_to_rgb(pal['principal']), font=FONTE_LABELS)
        shading(p, pal['ultra'])
        border(p, sides='left', sz=14, color=pal['acento'])
        indent(p, left=0.3)
        spacing(p, bef=8, aft=4); keep_together(p)

        for txt in comp['texto']:
            body(doc, txt, ind_cm=0.3)

    # ── ANOTAÇÕES PESSOAIS ─────────────────────────────────────
    p = doc.add_paragraph()
    run(p, 'ANOTAÇÕES PESSOAIS', bold=True, pt=PT_LABEL,
        col=hex_to_rgb('888899'), font=FONTE_LABELS, caps=True)
    border(p, sides='top', sz=4, color='CCCCCC')
    spacing(p, bef=12, aft=6)
    for _ in range(6):
        p = doc.add_paragraph(); run(p, '')
        border(p, sides='bottom', sz=2, color='DDDDDD')
        spacing(p, bef=0, aft=11)

    doc.save(output_path)
    print(f'  [{pal_nome.upper():8}]  {os.path.basename(output_path)}')


# ============================================================
# MAIN
# ============================================================

def main():
    base    = os.path.dirname(os.path.abspath(__file__))
    entrada = os.path.join(base, '01_ENTRADA')
    saida   = os.path.join(base, '04_SAIDA')
    os.makedirs(saida, exist_ok=True)

    if len(sys.argv) > 1:
        nome      = sys.argv[1]
        filepath  = os.path.join(entrada, nome) if not os.path.isabs(nome) else nome
        if not os.path.exists(filepath):
            print(f'Arquivo não encontrado: {filepath}'); sys.exit(1)
        files   = [os.path.basename(filepath)]
        entrada = os.path.dirname(filepath)
    else:
        files = sorted(
            f for f in os.listdir(entrada)
            if f.lower().endswith(('.txt', '.docx'))
            and not f.upper().startswith('MODELO')
        )

    if not files:
        print('\nNenhum arquivo encontrado em 01_ENTRADA/')
        print('Coloque arquivos .txt ou .docx (exceto MODELO*) e rode novamente.')
        return

    print(f'\nProcessando {len(files)} arquivo(s)...\n')
    erros = 0
    for nome in files:
        filepath    = os.path.join(entrada, nome)
        nome_saida  = os.path.splitext(nome)[0] + '_FORMATADO.docx'
        output_path = os.path.join(saida, nome_saida)
        print(f'  {nome}')
        try:
            lesson = parse_file(filepath)
            build_document(lesson, output_path)
        except Exception as e:
            print(f'  ERRO: {e}'); erros += 1

    print(f'\nConcluído! {len(files) - erros} arquivo(s) em 04_SAIDA/')
    if erros:
        print(f'  {erros} erro(s) — verifique o formato dos arquivos.')


if __name__ == '__main__':
    main()
