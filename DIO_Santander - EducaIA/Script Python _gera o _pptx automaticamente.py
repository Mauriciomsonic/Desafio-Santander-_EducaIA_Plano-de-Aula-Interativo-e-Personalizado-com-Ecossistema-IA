# ============================================================
# Gerador de Apresentação — Frações e Representações Visuais
# [Assistido por IA] — Claude Opus 4.6, Anthropic
# Tema: Dark/Científico
# ============================================================

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# ── Paleta de cores (Dark/Científico) ──
BG_DARK       = RGBColor(0x0F, 0x17, 0x2A)   # Fundo principal (azul-marinho escuro)
BG_CARD       = RGBColor(0x1A, 0x25, 0x3C)   # Cards e caixas internas
BG_ACCENT_BOX = RGBColor(0x14, 0x2D, 0x4A)   # Caixas de destaque
ACCENT_CYAN   = RGBColor(0x00, 0xD4, 0xFF)   # Ciano (títulos, linhas)
ACCENT_GREEN  = RGBColor(0x00, 0xE6, 0x96)   # Verde-menta (destaques positivos)
ACCENT_ORANGE = RGBColor(0xFF, 0x9F, 0x43)   # Laranja (alertas, ênfase)
ACCENT_PURPLE = RGBColor(0xA7, 0x7B, 0xFF)   # Roxo (Perfil B / avançado)
TEXT_WHITE     = RGBColor(0xEC, 0xED, 0xF1)   # Texto principal
TEXT_LIGHT     = RGBColor(0xA0, 0xA8, 0xBD)   # Texto secundário
TEXT_DIM       = RGBColor(0x6B, 0x73, 0x89)   # Texto terciário / notas
LINE_COLOR     = RGBColor(0x2A, 0x3A, 0x5C)   # Linhas separadoras

# ── Configuração da apresentação (16:9) ──
prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)

SLIDE_W = prs.slide_width
SLIDE_H = prs.slide_height

# ============================================================
# FUNÇÕES AUXILIARES
# ============================================================

def set_slide_bg(slide, color=BG_DARK):
    """Define a cor de fundo do slide."""
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_shape_rect(slide, left, top, width, height, fill_color, 
                   border_color=None, border_width=Pt(1)):
    """Adiciona um retângulo com preenchimento e borda opcional."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = border_width
    else:
        shape.line.fill.background()
    # Ajuste de curvatura
    shape.adjustments[0] = 0.03
    return shape


def add_textbox(slide, left, top, width, height, text, 
                font_size=14, color=TEXT_WHITE, bold=False, 
                alignment=PP_ALIGN.LEFT, font_name="Segoe UI"):
    """Adiciona uma caixa de texto simples."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    return txBox


def add_multi_text(slide, left, top, width, height, lines, 
                   default_size=13, default_color=TEXT_LIGHT, 
                   font_name="Segoe UI"):
    """
    Adiciona caixa com múltiplas linhas.
    lines = lista de tuplas: (texto, tamanho, cor, bold, alinhamento)
    Se algum valor for None, usa o default.
    """
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, line_data in enumerate(lines):
        text = line_data[0]
        size = line_data[1] if len(line_data) > 1 and line_data[1] else default_size
        color = line_data[2] if len(line_data) > 2 and line_data[2] else default_color
        bold = line_data[3] if len(line_data) > 3 and line_data[3] else False
        align = line_data[4] if len(line_data) > 4 and line_data[4] else PP_ALIGN.LEFT
        
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = text
        p.font.size = Pt(size)
        p.font.color.rgb = color
        p.font.bold = bold
        p.font.name = font_name
        p.alignment = align
        p.space_after = Pt(4)
    return txBox


def add_line(slide, left, top, width, color=LINE_COLOR, thickness=Pt(1)):
    """Adiciona uma linha horizontal decorativa."""
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, left, top, width, Pt(2)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = color
    line.line.fill.background()
    return line


def add_tag_badge(slide, left, top, text, bg_color=ACCENT_CYAN, 
                  text_color=BG_DARK, font_size=9):
    """Adiciona uma badge/tag pequena."""
    badge = add_shape_rect(slide, left, top, Inches(1.8), Inches(0.3), bg_color)
    badge.text_frame.word_wrap = True
    p = badge.text_frame.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = text_color
    p.font.bold = True
    p.font.name = "Segoe UI"
    p.alignment = PP_ALIGN.CENTER
    return badge


# ============================================================
# SLIDE 1 — CAPA
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])  # Layout em branco
set_slide_bg(slide)

# Linha decorativa superior
add_line(slide, Inches(1), Inches(1.5), Inches(11.3), ACCENT_CYAN, Pt(3))

# Título principal
add_textbox(slide, Inches(1), Inches(1.8), Inches(11.3), Inches(1.5),
            "Frações e Representações Visuais",
            font_size=40, color=TEXT_WHITE, bold=True, 
            alignment=PP_ALIGN.LEFT)

# Subtítulo
add_multi_text(slide, Inches(1), Inches(3.2), Inches(11.3), Inches(1.5), [
    ("Plano de Aula Completo · Materiais Didáticos · Adaptações por Perfil", 
     18, ACCENT_CYAN, False, PP_ALIGN.LEFT),
    ("", 8, TEXT_DIM, False),
    ("Matemática — 6º Ano do Ensino Fundamental | 50 minutos | 32 alunos", 
     14, TEXT_LIGHT, False, PP_ALIGN.LEFT),
    ("Habilidade BNCC: EF06MA07 / EF06MA08", 
     13, TEXT_DIM, False, PP_ALIGN.LEFT),
])

# Linha inferior
add_line(slide, Inches(1), Inches(5.5), Inches(11.3), LINE_COLOR)

# Rodapé
add_multi_text(slide, Inches(1), Inches(5.8), Inches(11.3), Inches(1.2), [
    ("[Assistido por IA] — Claude Opus 4.6 · Anthropic", 
     11, TEXT_DIM, False, PP_ALIGN.LEFT),
    ("Documento requer validação docente antes da aplicação em sala de aula.", 
     10, ACCENT_ORANGE, False, PP_ALIGN.LEFT),
])


# ============================================================
# SLIDE 2 — SUMÁRIO
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide)

add_textbox(slide, Inches(0.8), Inches(0.5), Inches(11), Inches(0.7),
            "Estrutura da Apresentação", font_size=30, 
            color=ACCENT_CYAN, bold=True)
add_line(slide, Inches(0.8), Inches(1.2), Inches(11.5), ACCENT_CYAN, Pt(2))

sumario_items = [
    ("01", "Contexto e Objetivos de Aprendizagem"),
    ("02", "Habilidades BNCC e Conteúdo Programático"),
    ("03", "Metodologia — Passo a Passo (50 min)"),
    ("04", "Texto 1 — Fração como Parte-Todo"),
    ("05", "Texto 2 — Retângulos e Círculos"),
    ("06", "Exercício — 5 Questões + Gabarito"),
    ("07", "Atividade em Grupo — Dominó Visual de Frações"),
    ("08", "Recursos e Papel da IA"),
    ("09", "Avaliação e Rubrica Geral"),
    ("10", "Perfil A — Estudante com Dificuldade de Leitura"),
    ("11", "Perfil B — Estudante Avançado"),
    ("12", "Gestão Simultânea dos Perfis"),
    ("13", "Transparência e Considerações Finais"),
]

y_start = Inches(1.6)
for i, (num, titulo) in enumerate(sumario_items):
    col = 0 if i < 7 else 1
    row = i if i < 7 else i - 7
    left = Inches(0.8) + col * Inches(6)
    top = y_start + row * Inches(0.65)
    
    add_textbox(slide, left, top, Inches(0.6), Inches(0.5),
                num, font_size=16, color=ACCENT_CYAN, bold=True)
    add_textbox(slide, left + Inches(0.6), top, Inches(5), Inches(0.5),
                titulo, font_size=14, color=TEXT_WHITE)


# ============================================================
# SLIDE 3 — CONTEXTO E OBJETIVOS
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide)

add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.6),
            "01 · Contexto e Objetivos de Aprendizagem",
            font_size=26, color=ACCENT_CYAN, bold=True)
add_line(slide, Inches(0.8), Inches(1.0), Inches(11.5), ACCENT_CYAN, Pt(2))
add_tag_badge(slide, Inches(10.5), Inches(0.45), "[Assistido por IA]", 
              ACCENT_CYAN, BG_DARK, 9)

# Card Contexto
add_shape_rect(slide, Inches(0.8), Inches(1.3), Inches(5.5), Inches(5.5), 
               BG_CARD, LINE_COLOR)
add_textbox(slide, Inches(1.1), Inches(1.5), Inches(5), Inches(0.4),
            "CONTEXTO", font_size=14, color=ACCENT_GREEN, bold=True)
add_multi_text(slide, Inches(1.1), Inches(2.0), Inches(5), Inches(4.5), [
    ("Componente: Matemática — 6º ano EF", 12, TEXT_WHITE, True),
    ("Turma: 32 alunos | Duração: 50 min", 12, TEXT_LIGHT, False),
    ("Modalidade: Presencial", 12, TEXT_LIGHT, False),
    ("", 8, TEXT_DIM, False),
    ("Pré-requisitos:", 12, ACCENT_ORANGE, True),
    ("• Noções básicas de divisão", 11, TEXT_LIGHT, False),
    ("• Reconhecimento intuitivo de metade, terço e quarto", 11, TEXT_LIGHT, False),
    ("", 8, TEXT_DIM, False),
    ("Posição na sequência didática:", 12, ACCENT_ORANGE, True),
    ("Aula 1 de 4 — Introdução ao conceito de fração", 11, TEXT_LIGHT, False),
    ("como parte-todo e representações visuais.", 11, TEXT_LIGHT, False),
])

# Card Objetivos
add_shape_rect(slide, Inches(6.8), Inches(1.3), Inches(5.8), Inches(5.5), 
               BG_CARD, LINE_COLOR)
add_textbox(slide, Inches(7.1), Inches(1.5), Inches(5.3), Inches(0.4),
            "OBJETIVOS — O estudante será capaz de:", 
            font_size=14, color=ACCENT_GREEN, bold=True)

objetivos = [
    "❶  Definir fração como partes iguais de um todo, identificando numerador e denominador.",
    "❷  Representar frações próprias em modelos retangulares e circulares.",
    "❸  Interpretar representações visuais, convertendo figuras em notação fracionária a/b.",
    "❹  Avaliar se uma representação visual está correta, justificando.",
    "❺  Comunicar oralmente o significado de uma fração a partir de um modelo visual.",
]
y = Inches(2.1)
for obj in objetivos:
    add_textbox(slide, Inches(7.1), y, Inches(5.3), Inches(0.7),
                obj, font_size=11, color=TEXT_LIGHT)
    y += Inches(0.68)


# ============================================================
# SLIDE 4 — HABILIDADES BNCC E CONTEÚDO
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide)

add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.6),
            "02 · Habilidades BNCC e Conteúdo Programático",
            font_size=26, color=ACCENT_CYAN, bold=True)
add_line(slide, Inches(0.8), Inches(1.0), Inches(11.5), ACCENT_CYAN, Pt(2))
add_tag_badge(slide, Inches(10.5), Inches(0.45), "[Assistido por IA]")

# BNCC
add_shape_rect(slide, Inches(0.8), Inches(1.3), Inches(5.5), Inches(2.8), 
               BG_CARD, LINE_COLOR)
add_textbox(slide, Inches(1.1), Inches(1.5), Inches(5), Inches(0.4),
            "HABILIDADES BNCC", font_size=14, color=ACCENT_GREEN, bold=True)
add_multi_text(slide, Inches(1.1), Inches(2.0), Inches(5), Inches(2.0), [
    ("EF06MA07", 13, ACCENT_CYAN, True),
    ("Compreender, comparar e ordenar frações associadas às ideias de partes de inteiros.", 
     11, TEXT_LIGHT, False),
    ("", 6, TEXT_DIM, False),
    ("EF06MA08", 13, ACCENT_CYAN, True),
    ("Reconhecer que os números racionais positivos podem ser expressos nas formas fracionária e decimal.", 
     11, TEXT_LIGHT, False),
])

# Competências Gerais
add_shape_rect(slide, Inches(6.8), Inches(1.3), Inches(5.8), Inches(2.8), 
               BG_CARD, LINE_COLOR)
add_textbox(slide, Inches(7.1), Inches(1.5), Inches(5.3), Inches(0.4),
            "COMPETÊNCIAS GERAIS", font_size=14, color=ACCENT_GREEN, bold=True)
add_multi_text(slide, Inches(7.1), Inches(2.0), Inches(5.3), Inches(2.0), [
    ("2 — Pensamento científico, crítico e criativo", 11, TEXT_WHITE, True),
    ("4 — Comunicação", 11, TEXT_WHITE, True),
    ("5 — Cultura digital (letramento em IA)", 11, TEXT_WHITE, True),
    ("9 — Empatia e cooperação", 11, TEXT_WHITE, True),
])

# Conteúdo Programático
add_shape_rect(slide, Inches(0.8), Inches(4.4), Inches(11.8), Inches(2.5), 
               BG_CARD, LINE_COLOR)
add_textbox(slide, Inches(1.1), Inches(4.6), Inches(11.3), Inches(0.4),
            "CONTEÚDO PROGRAMÁTICO", font_size=14, color=ACCENT_GREEN, bold=True)
conteudo_items = [
    ("①", "Conceito de fração como parte-todo"),
    ("②", "Terminologia: numerador, denominador, fração própria"),
    ("③", "A condição essencial: partes iguais (congruência)"),
    ("④", "Representação visual em retângulos (modelo linear/área)"),
    ("⑤", "Representação visual em círculos (modelo pizza/radial)"),
    ("⑥", "Leitura e escrita de frações a partir de figuras"),
]
for i, (num, texto) in enumerate(conteudo_items):
    col = i % 3
    row = i // 3
    left = Inches(1.1) + col * Inches(3.9)
    top = Inches(5.15) + row * Inches(0.6)
    add_textbox(slide, left, top, Inches(0.35), Inches(0.4),
                num, font_size=13, color=ACCENT_CYAN, bold=True)
    add_textbox(slide, left + Inches(0.35), top, Inches(3.4), Inches(0.4),
                texto, font_size=11, color=TEXT_LIGHT)


# ============================================================
# SLIDE 5 — METODOLOGIA (MINUTAGEM)
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide)

add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.6),
            "03 · Metodologia — Passo a Passo (50 min)",
            font_size=26, color=ACCENT_CYAN, bold=True)
add_line(slide, Inches(0.8), Inches(1.0), Inches(11.5), ACCENT_CYAN, Pt(2))
add_tag_badge(slide, Inches(10.5), Inches(0.45), "[Assistido por IA]")

fases = [
    ("FASE 1", "0'–8'", "Abertura e Engajamento", ACCENT_CYAN,
     "Provocação com pizzas A e B (partes iguais vs. desiguais)\n"
     "Construção coletiva: numerador, denominador, partes iguais"),
    ("FASE 2", "8'–18'", "Modelagem pelo Professor", ACCENT_GREEN,
     "Demonstração do modelo retangular (papel quadriculado)\n"
     "Demonstração do modelo circular (pizza)\nComparação entre os dois modelos"),
    ("FASE 3", "18'–30'", "Prática Guiada em Duplas", ACCENT_ORANGE,
     "16 duplas representam 3 frações em retângulo e círculo\n"
     "Frases-legenda ao lado de cada representação\nProfessor circula (foco nos alunos com dificuldade)"),
    ("FASE 4", "30'–42'", "Galeria + Avaliação entre Pares", ACCENT_PURPLE,
     "Exposição dos trabalhos nas mesas/parede\n"
     "Duplas visitam e validam trabalhos com checklist\nSocialização de exemplos (1 exemplar + 1 com erro)"),
    ("FASE 5", "42'–50'", "Sistematização e Ticket de Saída", ACCENT_CYAN,
     "Mapa-resumo coletivo no quadro\n"
     "Ticket individual: representar 3/7 + justificativa\nMomento de transparência sobre uso de IA"),
]

for i, (fase, tempo, titulo, color, desc) in enumerate(fases):
    top = Inches(1.3) + i * Inches(1.15)
    
    # Badge de tempo
    badge = add_shape_rect(slide, Inches(0.8), top, Inches(1.2), Inches(0.9), 
                           BG_ACCENT_BOX, color)
    add_multi_text(slide, Inches(0.85), top + Inches(0.05), 
                   Inches(1.1), Inches(0.85), [
        (fase, 10, color, True, PP_ALIGN.CENTER),
        (tempo, 11, TEXT_WHITE, True, PP_ALIGN.CENTER),
    ])
    
    # Título da fase
    add_textbox(slide, Inches(2.2), top + Inches(0.05), Inches(3), Inches(0.4),
                titulo, font_size=13, color=color, bold=True)
    
    # Descrição
    add_textbox(slide, Inches(5.5), top + Inches(0.0), Inches(7), Inches(1.0),
                desc, font_size=10, color=TEXT_LIGHT)


# ============================================================
# SLIDE 6 — TEXTO 1 (FRAÇÃO COMO PARTE-TODO)
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide)

add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.6),
            "04 · Texto 1 — Fração como Parte de um Todo",
            font_size=26, color=ACCENT_CYAN, bold=True)
add_line(slide, Inches(0.8), Inches(1.0), Inches(11.5), ACCENT_CYAN, Pt(2))
add_tag_badge(slide, Inches(10.5), Inches(0.45), "[Assistido por IA]")

add_shape_rect(slide, Inches(0.8), Inches(1.3), Inches(11.7), Inches(5.2), 
               BG_CARD, LINE_COLOR)

texto1 = (
    "Pense em uma barra de cereal dividida em 5 pedaços exatamente iguais. "
    "Se você guarda 2 pedaços para o lanche da tarde, ficou com 2/5 da barra. "
    "Essa escrita — um número sobre o outro, separados por um traço — é o que "
    "chamamos de fração.\n\n"
    "O número de baixo, o denominador, responde à pergunta \"em quantas partes "
    "iguais o todo foi dividido?\". O número de cima, o numerador, responde a "
    "\"quantas dessas partes estou considerando?\". Juntos, eles descrevem com "
    "precisão um pedaço do inteiro.\n\n"
    "Há uma regra que não pode ser esquecida: as partes precisam ter o mesmo "
    "tamanho. Se a barra fosse quebrada em pedaços irregulares, não poderíamos "
    "afirmar que cada um vale 1/5. A igualdade entre as partes é o que dá sentido "
    "à fração.\n\n"
    "Frações aparecem em muitos lugares: no marcador de combustível do carro "
    "(1/4 de tanque), na previsão do tempo (\"3/4 do céu encoberto\") e até no "
    "carregamento do celular. Aprender a lê-las é como ganhar um novo par de "
    "óculos para enxergar o mundo."
)
add_textbox(slide, Inches(1.1), Inches(1.6), Inches(11.2), Inches(4.6),
            texto1, font_size=13, color=TEXT_LIGHT)

# Alerta
add_shape_rect(slide, Inches(0.8), Inches(6.6), Inches(11.7), Inches(0.6), 
               BG_ACCENT_BOX, ACCENT_ORANGE)
add_textbox(slide, Inches(1.1), Inches(6.65), Inches(11.2), Inches(0.5),
            "⚠️  Alerta: Mantenha [Assistido por IA]. Para ilustrações, use desenhos autorais ou licença CC0/CC BY.",
            font_size=10, color=ACCENT_ORANGE)


# ============================================================
# SLIDE 7 — TEXTO 2 (RETÂNGULOS E CÍRCULOS)
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide)

add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.6),
            "05 · Texto 2 — Retângulos e Círculos",
            font_size=26, color=ACCENT_CYAN, bold=True)
add_line(slide, Inches(0.8), Inches(1.0), Inches(11.5), ACCENT_CYAN, Pt(2))
add_tag_badge(slide, Inches(10.5), Inches(0.45), "[Assistido por IA]")

# Card Retângulo
add_shape_rect(slide, Inches(0.8), Inches(1.3), Inches(5.5), Inches(3.5), 
               BG_CARD, ACCENT_GREEN)
add_textbox(slide, Inches(1.1), Inches(1.5), Inches(5), Inches(0.4),
            "▬  MODELO RETANGULAR", font_size=14, color=ACCENT_GREEN, bold=True)
add_multi_text(slide, Inches(1.1), Inches(2.0), Inches(5), Inches(2.5), [
    ("Escolha um retângulo que ocupe 8 quadradinhos", 12, TEXT_LIGHT, False),
    ("em uma fileira. Para mostrar 3/8, pinte 3 desses", 12, TEXT_LIGHT, False),
    ("quadradinhos.", 12, TEXT_LIGHT, False),
    ("", 6, TEXT_DIM, False),
    ("✓ O quadriculado garante partes iguais", 12, ACCENT_GREEN, False),
    ("✓ Fácil de desenhar com precisão", 12, ACCENT_GREEN, False),
    ("✓ Ideal para comparações lado a lado", 12, ACCENT_GREEN, False),
])

# Card Círculo
add_shape_rect(slide, Inches(6.8), Inches(1.3), Inches(5.8), Inches(3.5), 
               BG_CARD, ACCENT_ORANGE)
add_textbox(slide, Inches(7.1), Inches(1.5), Inches(5.3), Inches(0.4),
            "●  MODELO CIRCULAR (PIZZA)", font_size=14, color=ACCENT_ORANGE, bold=True)
add_multi_text(slide, Inches(7.1), Inches(2.0), Inches(5.3), Inches(2.5), [
    ("Trace um círculo, marque o centro e puxe", 12, TEXT_LIGHT, False),
    ("linhas retas até a borda. Para representar", 12, TEXT_LIGHT, False),
    ("3/8, faça 8 fatias iguais e pinte 3.", 12, TEXT_LIGHT, False),
    ("", 6, TEXT_DIM, False),
    ("✓ Conecta ao cotidiano (pizza, relógio)", 12, ACCENT_ORANGE, False),
    ("✓ Bom para visualizar 'quanto falta'", 12, ACCENT_ORANGE, False),
    ("✓ Exige mais cuidado na precisão", 12, ACCENT_ORANGE, False),
])

# Regra de ouro
add_shape_rect(slide, Inches(0.8), Inches(5.1), Inches(11.7), Inches(1.2), 
               BG_ACCENT_BOX, ACCENT_CYAN)
add_multi_text(slide, Inches(1.1), Inches(5.2), Inches(11.2), Inches(1.0), [
    ("REGRA DE OURO", 14, ACCENT_CYAN, True, PP_ALIGN.CENTER),
    ("Ambos os modelos mostram a mesma fração — a fração 3/8 não depende da forma geométrica.", 
     12, TEXT_WHITE, False, PP_ALIGN.CENTER),
    ("Ela depende apenas da relação entre partes iguais pintadas e o total de partes.", 
     12, TEXT_WHITE, False, PP_ALIGN.CENTER),
])


# ============================================================
# SLIDE 8 — EXERCÍCIO (QUESTÕES 1–3)
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide)

add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.6),
            "06 · Exercício — Questões de Múltipla Escolha (1–3)",
            font_size=26, color=ACCENT_CYAN, bold=True)
add_line(slide, Inches(0.8), Inches(1.0), Inches(11.5), ACCENT_CYAN, Pt(2))
add_tag_badge(slide, Inches(10.5), Inches(0.45), "[Assistido por IA]")

# Q1
add_shape_rect(slide, Inches(0.8), Inches(1.3), Inches(11.7), Inches(1.6), 
               BG_CARD, LINE_COLOR)
add_textbox(slide, Inches(1.1), Inches(1.4), Inches(0.5), Inches(0.4),
            "Q1", font_size=14, color=ACCENT_CYAN, bold=True)
add_textbox(slide, Inches(1.6), Inches(1.4), Inches(10.5), Inches(0.4),
            "Uma barra retangular foi dividida em 9 partes iguais. "
            "Um aluno pintou algumas partes e escreveu a fração 5/9. Quantas partes ele pintou?",
            font_size=12, color=TEXT_WHITE)
add_textbox(slide, Inches(1.6), Inches(2.1), Inches(10.5), Inches(0.5),
            "a) 9       b) 4       c) 5  ✓       d) 14",
            font_size=12, color=ACCENT_GREEN)

# Q2
add_shape_rect(slide, Inches(0.8), Inches(3.2), Inches(11.7), Inches(1.6), 
               BG_CARD, LINE_COLOR)
add_textbox(slide, Inches(1.1), Inches(3.3), Inches(0.5), Inches(0.4),
            "Q2", font_size=14, color=ACCENT_CYAN, bold=True)
add_textbox(slide, Inches(1.6), Inches(3.3), Inches(10.5), Inches(0.4),
            "Uma pizza dividida em 10 fatias iguais. Bia comeu 4, João comeu 2. "
            "Que fração ainda está disponível?",
            font_size=12, color=TEXT_WHITE)
add_textbox(slide, Inches(1.6), Inches(4.0), Inches(10.5), Inches(0.5),
            "a) 6/10       b) 2/10       c) 4/10  ✓       d) 8/10",
            font_size=12, color=ACCENT_GREEN)

# Q3
add_shape_rect(slide, Inches(0.8), Inches(5.1), Inches(11.7), Inches(1.8), 
               BG_CARD, LINE_COLOR)
add_textbox(slide, Inches(1.1), Inches(5.2), Inches(0.5), Inches(0.4),
            "Q3", font_size=14, color=ACCENT_CYAN, bold=True)
add_textbox(slide, Inches(1.6), Inches(5.2), Inches(10.5), Inches(0.6),
            "Carlos dividiu um retângulo em 5 partes (uma visivelmente menor). "
            "Pintou 2 e disse ter 2/5. O que há de errado?",
            font_size=12, color=TEXT_WHITE)
add_textbox(slide, Inches(1.6), Inches(5.9), Inches(10.5), Inches(0.7),
            "c) As partes não são iguais, então a fração 2/5 não é válida.  ✓\n"
            "A condição fundamental — partes iguais — não foi atendida.",
            font_size=11, color=ACCENT_GREEN)


# ============================================================
# SLIDE 9 — EXERCÍCIO (QUESTÕES 4–5)
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide)

add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.6),
            "06 · Exercício — Questões Abertas (4–5)",
            font_size=26, color=ACCENT_CYAN, bold=True)
add_line(slide, Inches(0.8), Inches(1.0), Inches(11.5), ACCENT_CYAN, Pt(2))
add_tag_badge(slide, Inches(10.5), Inches(0.45), "[Assistido por IA]")

# Q4
add_shape_rect(slide, Inches(0.8), Inches(1.3), Inches(11.7), Inches(2.5), 
               BG_CARD, LINE_COLOR)
add_textbox(slide, Inches(1.1), Inches(1.4), Inches(0.5), Inches(0.4),
            "Q4", font_size=14, color=ACCENT_CYAN, bold=True)
add_multi_text(slide, Inches(1.6), Inches(1.4), Inches(10.5), Inches(2.2), [
    ("Represente 4/9 em um retângulo. Depois responda:", 12, TEXT_WHITE, True),
    ("a) Quantas partes ficaram sem pintar?", 12, TEXT_LIGHT, False),
    ("b) Escreva a fração que representa a parte não pintada.", 12, TEXT_LIGHT, False),
    ("", 6, TEXT_DIM, False),
    ("GABARITO: Retângulo com 9 colunas, 4 pintadas.", 11, ACCENT_GREEN, True),
    ("a) 9 − 4 = 5 partes sem pintar  |  b) Fração não pintada: 5/9", 11, ACCENT_GREEN, False),
    ("Observação: 4/9 + 5/9 = 9/9 = 1 inteiro (frações complementares)", 11, ACCENT_ORANGE, False),
])

# Q5
add_shape_rect(slide, Inches(0.8), Inches(4.2), Inches(11.7), Inches(3.0), 
               BG_CARD, LINE_COLOR)
add_textbox(slide, Inches(1.1), Inches(4.3), Inches(0.5), Inches(0.4),
            "Q5", font_size=14, color=ACCENT_PURPLE, bold=True)
add_tag_badge(slide, Inches(1.6), Inches(4.35), "DESAFIO", ACCENT_PURPLE, 
              TEXT_WHITE, 9)
add_multi_text(slide, Inches(1.6), Inches(4.7), Inches(10.5), Inches(2.3), [
    ("Ana dividiu barra em 6 partes e comeu 2.  Pedro dividiu em 3 partes e comeu 1.", 
     12, TEXT_WHITE, False),
    ("Ana: \"Eu comi mais!\"  Pedro: \"Comemos igual!\"  — Quem tem razão?", 
     12, TEXT_WHITE, True),
    ("", 6, TEXT_DIM, False),
    ("GABARITO: Pedro tem razão.", 12, ACCENT_GREEN, True),
    ("Ana comeu 2/6 e Pedro comeu 1/3. Desenhando retângulos iguais,", 
     11, ACCENT_GREEN, False),
    ("2 de 6 partes = mesma área que 1 de 3 partes → 2/6 = 1/3 (equivalentes).", 
     11, ACCENT_GREEN, False),
    ("★ Prepara o terreno para frações equivalentes na próxima aula.", 
     11, ACCENT_ORANGE, False),
])


# ============================================================
# SLIDE 10 — ATIVIDADE EM GRUPO
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide)

add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.6),
            "07 · Atividade em Grupo — Dominó Visual de Frações",
            font_size=26, color=ACCENT_CYAN, bold=True)
add_line(slide, Inches(0.8), Inches(1.0), Inches(11.5), ACCENT_CYAN, Pt(2))
add_tag_badge(slide, Inches(10.5), Inches(0.45), "[Assistido por IA]")

# Info geral
add_shape_rect(slide, Inches(0.8), Inches(1.3), Inches(4.0), Inches(2.2), 
               BG_CARD, ACCENT_GREEN)
add_multi_text(slide, Inches(1.1), Inches(1.5), Inches(3.5), Inches(1.9), [
    ("VISÃO GERAL", 13, ACCENT_GREEN, True),
    ("⏱  25–30 minutos", 12, TEXT_WHITE, False),
    ("👥  Grupos de 4 (8 grupos)", 12, TEXT_WHITE, False),
    ("🎯  BNCC: EF06MA07", 12, TEXT_WHITE, False),
    ("🎲  Formato: Jogo de memória", 12, TEXT_WHITE, False),
])

# Materiais
add_shape_rect(slide, Inches(5.2), Inches(1.3), Inches(3.8), Inches(2.2), 
               BG_CARD, ACCENT_ORANGE)
add_multi_text(slide, Inches(5.5), Inches(1.5), Inches(3.3), Inches(1.9), [
    ("MATERIAIS POR GRUPO", 13, ACCENT_ORANGE, True),
    ("• 2 folhas quadriculadas", 11, TEXT_LIGHT, False),
    ("• Régua + canetinhas (4 cores)", 11, TEXT_LIGHT, False),
    ("• Tesoura", 11, TEXT_LIGHT, False),
    ("• 1 objeto circular (copo)", 11, TEXT_LIGHT, False),
    ("• Lápis + borracha", 11, TEXT_LIGHT, False),
])

# Frações
add_shape_rect(slide, Inches(9.4), Inches(1.3), Inches(3.2), Inches(2.2), 
               BG_CARD, ACCENT_PURPLE)
add_multi_text(slide, Inches(9.7), Inches(1.5), Inches(2.7), Inches(1.9), [
    ("6 FRAÇÕES", 13, ACCENT_PURPLE, True),
    ("1/3    2/5    3/4", 14, TEXT_WHITE, True, PP_ALIGN.CENTER),
    ("4/7    5/6    3/8", 14, TEXT_WHITE, True, PP_ALIGN.CENTER),
])

# Etapas
etapas = [
    ("ETAPA 1 — Preparação (10 min)", 
     "Recortar 12 cartões (8×5 cm). Para cada fração: Cartão A (numérico + nome extenso) "
     "e Cartão B (visual: frações 1,3,5 → retângulo; frações 2,4,6 → círculo). "
     "Código de par no verso (★1, ★2...)."),
    ("ETAPA 2 — Jogo de Memória (10 min)", 
     "12 cartões virados na mesa. Em turnos, virar 2 cartões. Se formarem par correto "
     "(numérico + visual), fica com o par e joga novamente. Conferir código no verso."),
    ("ETAPA 3 — Reflexão (5–10 min)", 
     "Grupo responde: a) Fração mais difícil? b) Encontraram erros? c) Completem: "
     "\"Para uma representação estar correta, é preciso que...\" — Compartilhar com a turma."),
]
y = Inches(3.8)
for titulo, desc in etapas:
    add_shape_rect(slide, Inches(0.8), y, Inches(11.7), Inches(1.1), 
                   BG_CARD, LINE_COLOR)
    add_textbox(slide, Inches(1.1), y + Inches(0.05), Inches(11.2), Inches(0.35),
                titulo, font_size=12, color=ACCENT_CYAN, bold=True)
    add_textbox(slide, Inches(1.1), y + Inches(0.4), Inches(11.2), Inches(0.6),
                desc, font_size=10, color=TEXT_LIGHT)
    y += Inches(1.2)


# ============================================================
# SLIDE 11 — RECURSOS E PAPEL DA IA
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide)

add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.6),
            "08 · Recursos e Papel da IA na Aula",
            font_size=26, color=ACCENT_CYAN, bold=True)
add_line(slide, Inches(0.8), Inches(1.0), Inches(11.5), ACCENT_CYAN, Pt(2))
add_tag_badge(slide, Inches(10.5), Inches(0.45), "[Assistido por IA]")

# Recursos físicos
add_shape_rect(slide, Inches(0.8), Inches(1.3), Inches(5.5), Inches(3.0), 
               BG_CARD, LINE_COLOR)
add_textbox(slide, Inches(1.1), Inches(1.5), Inches(5), Inches(0.4),
            "RECURSOS FÍSICOS", font_size=14, color=ACCENT_GREEN, bold=True)
add_multi_text(slide, Inches(1.1), Inches(2.0), Inches(5), Inches(2.0), [
    ("• 20 folhas de papel quadriculado", 11, TEXT_LIGHT, False),
    ("• 16 conjuntos de canetinhas coloridas", 11, TEXT_LIGHT, False),
    ("• 16 réguas de 30 cm", 11, TEXT_LIGHT, False),
    ("• 8 copos plásticos (para contorno circular)", 11, TEXT_LIGHT, False),
    ("• Quadro branco + marcadores", 11, TEXT_LIGHT, False),
    ("• 32 papéis para ticket de saída", 11, TEXT_LIGHT, False),
])

# Mapa de IA
add_shape_rect(slide, Inches(6.8), Inches(1.3), Inches(5.8), Inches(3.0), 
               BG_CARD, ACCENT_CYAN)
add_textbox(slide, Inches(7.1), Inches(1.5), Inches(5.3), Inches(0.4),
            "MAPA DE TRANSPARÊNCIA — IA", font_size=14, color=ACCENT_CYAN, bold=True)
add_multi_text(slide, Inches(7.1), Inches(2.0), Inches(5.3), Inches(2.0), [
    ("PRÉ-AULA:", 11, ACCENT_ORANGE, True),
    ("• Geração de textos, exercícios e plano de aula", 11, TEXT_LIGHT, False),
    ("• Criação de figuras geométricas para projeção", 11, TEXT_LIGHT, False),
    ("DURANTE:", 11, ACCENT_ORANGE, True),
    ("• Banco de frações por nível de dificuldade", 11, TEXT_LIGHT, False),
    ("PÓS-AULA:", 11, ACCENT_ORANGE, True),
    ("• Análise de padrões de erro (se digitalizado)", 11, TEXT_LIGHT, False),
])

# Alerta LGPD
add_shape_rect(slide, Inches(0.8), Inches(4.6), Inches(11.7), Inches(1.0), 
               BG_ACCENT_BOX, ACCENT_ORANGE)
add_multi_text(slide, Inches(1.1), Inches(4.7), Inches(11.2), Inches(0.8), [
    ("⚠️  ALERTA ÉTICO — LGPD + ECA", 12, ACCENT_ORANGE, True),
    ("Nenhum dado pessoal dos alunos (nome, imagem, desempenho) deve ser inserido em ferramentas de IA generativa.",
     11, TEXT_WHITE, False),
    ("Lei 13.709/2018 (LGPD) e Lei 8.069/1990 (ECA) exigem proteção especial a dados de crianças e adolescentes.",
     10, TEXT_LIGHT, False),
])


# ============================================================
# SLIDE 12 — RUBRICA GERAL
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide)

add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.6),
            "09 · Avaliação — Rubrica do Ticket de Saída",
            font_size=26, color=ACCENT_CYAN, bold=True)
add_line(slide, Inches(0.8), Inches(1.0), Inches(11.5), ACCENT_CYAN, Pt(2))
add_tag_badge(slide, Inches(10.5), Inches(0.45), "[Assistido por IA]")

# Cabeçalho da tabela
headers = [("CRITÉRIO", 3.0), ("⭐ EXCELENTE (3)", 2.8), 
           ("✅ BOM (2)", 2.8), ("🔄 A MELHORAR (1)", 2.8)]
x = Inches(0.8)
for header, width in headers:
    add_shape_rect(slide, x, Inches(1.3), Inches(width), Inches(0.5), 
                   BG_ACCENT_BOX, ACCENT_CYAN)
    add_textbox(slide, x + Inches(0.1), Inches(1.33), Inches(width - 0.2), 
                Inches(0.45), header, font_size=10, color=ACCENT_CYAN, 
                bold=True, alignment=PP_ALIGN.CENTER)
    x += Inches(width) + Inches(0.05)

# Linhas da rubrica
rubrica_data = [
    ("Divisão em partes iguais",
     "7 partes iguais, com uso de régua/quadriculado",
     "7 partes, pequenas variações de tamanho",
     "Partes desiguais ou nº incorreto"),
    ("Partes pintadas",
     "Exatamente 3 partes pintadas, claras e destacadas",
     "3 partes, mas marcação ambígua",
     "Nº incorreto de partes pintadas"),
    ("Notação fracionária",
     "3/7 escrita corretamente ao lado do desenho",
     "Presente, mas num./den. trocados (corrigido na frase)",
     "Ausente ou incorreta"),
    ("Justificativa escrita",
     "Menciona partes iguais + numerador + denominador",
     "Menciona 1 ou 2 dos 3 elementos",
     "Ausente ou incoerente"),
]

y = Inches(1.9)
for i, (crit, exc, bom, melh) in enumerate(rubrica_data):
    bg = BG_CARD if i % 2 == 0 else BG_ACCENT_BOX
    x = Inches(0.8)
    for text, width in [(crit, 3.0), (exc, 2.8), (bom, 2.8), (melh, 2.8)]:
        add_shape_rect(slide, x, y, Inches(width), Inches(1.1), bg, LINE_COLOR)
        color = TEXT_WHITE if text == crit else TEXT_LIGHT
        add_textbox(slide, x + Inches(0.1), y + Inches(0.05), 
                    Inches(width - 0.2), Inches(1.0), text, 
                    font_size=9, color=color)
        x += Inches(width) + Inches(0.05)
    y += Inches(1.15)

# Faixas
add_shape_rect(slide, Inches(0.8), Inches(6.5), Inches(11.5), Inches(0.7), 
               BG_CARD, LINE_COLOR)
add_textbox(slide, Inches(1.1), Inches(6.55), Inches(11.0), Inches(0.6),
            "10–12 pts: ⭐ Excelente (desafios extras)  |  7–9 pts: ✅ Bom (reforço pontual)  |  "
            "4–6 pts: 🔄 A Melhorar (retomada)  |  1–3 pts: 🔄 Atenção (intervenção prioritária)",
            font_size=10, color=TEXT_LIGHT)


# ============================================================
# SLIDE 13 — PERFIL A (DIFICULDADE DE LEITURA)
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide)

add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.6),
            "10 · Perfil A — Estudante com Dificuldade de Leitura",
            font_size=26, color=ACCENT_ORANGE, bold=True)
add_line(slide, Inches(0.8), Inches(1.0), Inches(11.5), ACCENT_ORANGE, Pt(2))
add_tag_badge(slide, Inches(10.5), Inches(0.45), "[Assistido por IA]")

# Filosofia
add_shape_rect(slide, Inches(0.8), Inches(1.3), Inches(11.7), Inches(0.8), 
               BG_ACCENT_BOX, ACCENT_ORANGE)
add_textbox(slide, Inches(1.1), Inches(1.4), Inches(11.2), Inches(0.6),
            "FILOSOFIA: Remover barreiras de acesso (leitura/escrita) para revelar a compreensão matemática real.",
            font_size=13, color=ACCENT_ORANGE, bold=True)

# Estratégias
add_shape_rect(slide, Inches(0.8), Inches(2.4), Inches(5.5), Inches(4.6), 
               BG_CARD, LINE_COLOR)
add_textbox(slide, Inches(1.1), Inches(2.5), Inches(5), Inches(0.4),
            "ESTRATÉGIAS PRINCIPAIS", font_size=13, color=ACCENT_GREEN, bold=True)
add_multi_text(slide, Inches(1.1), Inches(3.0), Inches(5), Inches(3.8), [
    ("Linguagem simplificada", 12, ACCENT_CYAN, True),
    ("• Frases curtas (máx. 12 palavras), fonte 16", 11, TEXT_LIGHT, False),
    ("• Carga de leitura reduzida em ~70%", 11, TEXT_LIGHT, False),
    ("", 4, TEXT_DIM, False),
    ("Modelos pré-divididos", 12, ACCENT_CYAN, True),
    ("• Retângulos já traçados no quadriculado", 11, TEXT_LIGHT, False),
    ("• Tarefa: apenas pintar + preencher □/□", 11, TEXT_LIGHT, False),
    ("", 4, TEXT_DIM, False),
    ("Denominadores até 6", 12, ACCENT_CYAN, True),
    ("• Frações: 1/2, 2/3, 3/4", 11, TEXT_LIGHT, False),
    ("• Modelo circular é opcional", 11, TEXT_LIGHT, False),
    ("", 4, TEXT_DIM, False),
    ("Colega-tutor", 12, ACCENT_CYAN, True),
    ("• Lê enunciados em voz alta", 11, TEXT_LIGHT, False),
    ("• Não faz pelo aluno — confirma entendimento", 11, TEXT_LIGHT, False),
])

# Avaliação e tempo
add_shape_rect(slide, Inches(6.8), Inches(2.4), Inches(5.8), Inches(2.5), 
               BG_CARD, LINE_COLOR)
add_textbox(slide, Inches(7.1), Inches(2.5), Inches(5.3), Inches(0.4),
            "AVALIAÇÃO ADAPTADA", font_size=13, color=ACCENT_GREEN, bold=True)
add_multi_text(slide, Inches(7.1), Inches(3.0), Inches(5.3), Inches(1.8), [
    ("Ticket: pintar 2/5 em retângulo pré-desenhado", 11, TEXT_LIGHT, False),
    ("+ completar frase: \"Pintei ___ de ___ partes\"", 11, TEXT_LIGHT, False),
    ("+ escrever fração: ___/___", 11, TEXT_LIGHT, False),
    ("", 4, TEXT_DIM, False),
    ("Rubrica: 3 critérios × 3 níveis = 9 pts", 11, TEXT_WHITE, True),
    ("Erros ortográficos NÃO são penalizados", 11, ACCENT_ORANGE, True),
])

add_shape_rect(slide, Inches(6.8), Inches(5.2), Inches(5.8), Inches(1.8), 
               BG_CARD, LINE_COLOR)
add_textbox(slide, Inches(7.1), Inches(5.3), Inches(5.3), Inches(0.4),
            "TEMPO E CARGA", font_size=13, color=ACCENT_GREEN, bold=True)
add_multi_text(slide, Inches(7.1), Inches(5.8), Inches(5.3), Inches(1.0), [
    ("⏱  +5 min (início da aula seguinte) se necessário", 11, TEXT_LIGHT, False),
    ("✍  Carga de escrita reduzida em ~80%", 11, TEXT_LIGHT, False),
    ("🎨  Carga de desenho reduzida em ~60%", 11, TEXT_LIGHT, False),
    ("🔋  Se fadiga → eliminar Fração 3 da ficha", 11, ACCENT_ORANGE, False),
])


# ============================================================
# SLIDE 14 — PERFIL B (AVANÇADO)
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide)

add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.6),
            "11 · Perfil B — Estudante Avançado",
            font_size=26, color=ACCENT_PURPLE, bold=True)
add_line(slide, Inches(0.8), Inches(1.0), Inches(11.5), ACCENT_PURPLE, Pt(2))
add_tag_badge(slide, Inches(10.5), Inches(0.45), "[Assistido por IA]")

# Filosofia
add_shape_rect(slide, Inches(0.8), Inches(1.3), Inches(11.7), Inches(0.8), 
               BG_ACCENT_BOX, ACCENT_PURPLE)
add_textbox(slide, Inches(1.1), Inches(1.4), Inches(11.2), Inches(0.6),
            "FILOSOFIA: Adicionar camadas de profundidade para manter o desafio e avançar conteúdo.",
            font_size=13, color=ACCENT_PURPLE, bold=True)

# Ferramentas de extensão
add_shape_rect(slide, Inches(0.8), Inches(2.4), Inches(5.5), Inches(4.6), 
               BG_CARD, LINE_COLOR)
add_textbox(slide, Inches(1.1), Inches(2.5), Inches(5), Inches(0.4),
            "FERRAMENTAS DE EXTENSÃO", font_size=13, color=ACCENT_GREEN, bold=True)
add_multi_text(slide, Inches(1.1), Inches(3.0), Inches(5), Inches(3.8), [
    ("Cartões Desafio Relâmpago", 12, ACCENT_PURPLE, True),
    ("• #1: Comparar 4/8 vs 1/2 (equivalência intuitiva)", 11, TEXT_LIGHT, False),
    ("• #2: Simplificar 2/6 → 1/3 visualmente", 11, TEXT_LIGHT, False),
    ("", 4, TEXT_DIM, False),
    ("Ficha de Extensão B (3 tarefas)", 12, ACCENT_PURPLE, True),
    ("• T1: Frações gêmeas (4/5 = 8/10)", 11, TEXT_LIGHT, False),
    ("• T2: Simplificação visual (3/6 → 1/2)", 11, TEXT_LIGHT, False),
    ("• T3: Problema do Campeonato (denominador 24)", 11, TEXT_LIGHT, False),
    ("", 4, TEXT_DIM, False),
    ("Criador de Armadilhas", 12, ACCENT_PURPLE, True),
    ("• Cria 1 cartão com erro sutil proposital", 11, TEXT_LIGHT, False),
    ("• Desafia colegas a encontrar o erro", 11, TEXT_LIGHT, False),
    ("• Desenvolve metacognição", 11, TEXT_LIGHT, False),
])

# Avaliação e tempo
add_shape_rect(slide, Inches(6.8), Inches(2.4), Inches(5.8), Inches(2.8), 
               BG_CARD, LINE_COLOR)
add_textbox(slide, Inches(7.1), Inches(2.5), Inches(5.3), Inches(0.4),
            "TICKET ESTENDIDO", font_size=13, color=ACCENT_GREEN, bold=True)
add_multi_text(slide, Inches(7.1), Inches(3.0), Inches(5.3), Inches(2.0), [
    ("Parte 1: Representar 3/7 + justificativa (= turma)", 11, TEXT_LIGHT, False),
    ("Parte 2: Criar 6/14 (dobro de partes) e explicar", 11, TEXT_LIGHT, False),
    ("         por que 3/7 = 6/14", 11, TEXT_LIGHT, False),
    ("Parte 3: 3/7 pode ser simplificada? (bônus)", 11, ACCENT_ORANGE, False),
    ("", 4, TEXT_DIM, False),
    ("Rubrica: 9 pts + 3 bônus = até 12 pts", 11, TEXT_WHITE, True),
    ("Inclui critério de justificativa de equivalência", 11, TEXT_LIGHT, False),
])

add_shape_rect(slide, Inches(6.8), Inches(5.5), Inches(5.8), Inches(1.5), 
               BG_CARD, LINE_COLOR)
add_textbox(slide, Inches(7.1), Inches(5.6), Inches(5.3), Inches(0.4),
            "GESTÃO DE RISCOS", font_size=13, color=ACCENT_GREEN, bold=True)
add_multi_text(slide, Inches(7.1), Inches(6.1), Inches(5.3), Inches(0.8), [
    ("🧠 Tédio → Cartões Relâmpago preenchem tempo morto", 11, TEXT_LIGHT, False),
    ("👑 Arrogância → Papel de tutor + galeria com pares", 11, TEXT_LIGHT, False),
    ("⏱  Sem tempo extra; extensões preenchem excedente", 11, TEXT_LIGHT, False),
])


# ============================================================
# SLIDE 15 — GESTÃO SIMULTÂNEA
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide)

add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.6),
            "12 · Gestão Simultânea — Dois Perfis em 50 min",
            font_size=26, color=ACCENT_CYAN, bold=True)
add_line(slide, Inches(0.8), Inches(1.0), Inches(11.5), ACCENT_CYAN, Pt(2))
add_tag_badge(slide, Inches(10.5), Inches(0.45), "[Assistido por IA]")

# Tabela de fluxo
fases_gestao = [
    ("FASE 1\n0'–8'", "Turma toda", 
     "Folha das Pizzas\n+ colega-tutor", "Cartão Relâmpago #1\n(autônomo)"),
    ("FASE 2\n8'–18'", "Turma toda", 
     "Roteiro visual A-R2\n(acompanha)", "Cartão Relâmpago #2\n(autônomo)"),
    ("FASE 3\n18'–30'", "→ PERFIL A\n(70% circulação)", 
     "Ficha pré-dividida\n+ colega-tutor", "Ficha de Extensão B\n(autônomo)"),
    ("FASE 4\n30'–42'", "Turma toda\n(mediação)", 
     "Checklist visual\ncom emojis", "Criador de\nArmadilhas"),
    ("FASE 5\n42'–50'", "Turma toda\n+ coleta tickets", 
     "Ticket adaptado\n(+5 min se preciso)", "Ticket estendido\n(com bônus)"),
]

# Cabeçalhos
col_headers = [("FASE", 1.8), ("FOCO PROF.", 2.2), 
               ("PERFIL A", 3.3), ("PERFIL B", 3.3)]
x = Inches(0.8)
for header, width in col_headers:
    color_h = ACCENT_ORANGE if "A" in header else (ACCENT_PURPLE if "B" in header else ACCENT_CYAN)
    add_shape_rect(slide, x, Inches(1.3), Inches(width), Inches(0.5), 
                   BG_ACCENT_BOX, color_h)
    add_textbox(slide, x + Inches(0.1), Inches(1.33), Inches(width - 0.2), 
                Inches(0.45), header, font_size=11, color=color_h, 
                bold=True, alignment=PP_ALIGN.CENTER)
    x += Inches(width) + Inches(0.08)

y = Inches(1.9)
for fase, foco, pa, pb in fases_gestao:
    x = Inches(0.8)
    bg = BG_CARD
    for text, width in [(fase, 1.8), (foco, 2.2), (pa, 3.3), (pb, 3.3)]:
        add_shape_rect(slide, x, y, Inches(width), Inches(0.95), bg, LINE_COLOR)
        add_textbox(slide, x + Inches(0.1), y + Inches(0.05), 
                    Inches(width - 0.2), Inches(0.85), text, 
                    font_size=9, color=TEXT_LIGHT)
        x += Inches(width) + Inches(0.08)
    y += Inches(1.0)

# Nota
add_textbox(slide, Inches(0.8), Inches(7.0), Inches(11.5), Inches(0.4),
            "★ Regra prática: Na Fase 3, dedicar ~70% da circulação ao Perfil A. "
            "Perfil B opera em autonomia estruturada.",
            font_size=10, color=ACCENT_ORANGE, bold=True)


# ============================================================
# SLIDE 16 — TRANSPARÊNCIA E FECHAMENTO
# ============================================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide)

add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.6),
            "13 · Transparência e Considerações Finais",
            font_size=26, color=ACCENT_CYAN, bold=True)
add_line(slide, Inches(0.8), Inches(1.0), Inches(11.5), ACCENT_CYAN, Pt(2))
add_tag_badge(slide, Inches(10.5), Inches(0.45), "[Assistido por IA]")

# Quadro de transparência
add_shape_rect(slide, Inches(0.8), Inches(1.3), Inches(11.7), Inches(3.0), 
               BG_CARD, ACCENT_CYAN)
add_textbox(slide, Inches(1.1), Inches(1.5), Inches(11.2), Inches(0.4),
            "QUADRO DE TRANSPARÊNCIA — USO DE IA", 
            font_size=14, color=ACCENT_CYAN, bold=True)

transp_items = [
    ("Estrutura e minutagem", "✅ IA", "✅ Revisar — adaptar ao ritmo da turma"),
    ("Textos de apoio", "✅ IA", "✅ Revisar — verificar adequação vocabular"),
    ("Exercícios e gabarito", "✅ IA", "✅ Revisar — validar respostas e distratores"),
    ("Atividade prática", "✅ IA", "✅ Revisar — testar viabilidade com materiais"),
    ("Rubricas de avaliação", "✅ IA", "✅ Revisar — ajustar pesos ao PPP"),
    ("Adaptações por perfil", "✅ IA", "✅ Revisar — alinhar com PEI de alunos"),
]
y = Inches(2.1)
for elem, ia, rev in transp_items:
    add_textbox(slide, Inches(1.1), y, Inches(4.0), Inches(0.35),
                elem, font_size=10, color=TEXT_WHITE)
    add_textbox(slide, Inches(5.5), y, Inches(1.5), Inches(0.35),
                ia, font_size=10, color=ACCENT_GREEN)
    add_textbox(slide, Inches(7.2), y, Inches(5.0), Inches(0.35),
                rev, font_size=10, color=ACCENT_ORANGE)
    y += Inches(0.36)

# Declaração final
add_shape_rect(slide, Inches(0.8), Inches(4.6), Inches(11.7), Inches(1.5), 
               BG_ACCENT_BOX, ACCENT_ORANGE)
add_multi_text(slide, Inches(1.3), Inches(4.8), Inches(11.0), Inches(1.2), [
    ("DECLARAÇÃO FINAL", 14, ACCENT_ORANGE, True, PP_ALIGN.CENTER),
    ("Este material foi integralmente estruturado com auxílio de IA (Claude Opus 4.6, Anthropic).", 
     12, TEXT_WHITE, False, PP_ALIGN.CENTER),
    ("Ele NÃO substitui o julgamento profissional do docente.", 
     12, TEXT_WHITE, True, PP_ALIGN.CENTER),
    ("Cabe ao professor revisar, adaptar e validar cada seção antes da aplicação.", 
     11, TEXT_LIGHT, False, PP_ALIGN.CENTER),
])

# Referências
add_shape_rect(slide, Inches(0.8), Inches(6.3), Inches(11.7), Inches(1.0), 
               BG_CARD, LINE_COLOR)
add_multi_text(slide, Inches(1.1), Inches(6.4), Inches(11.2), Inches(0.8), [
    ("REFERÊNCIAS: BNCC (MEC, 2018) · Van de Walle et al. (2009) · Lamon (2012) · "
     "UNESCO — AI in Education (2023)", 9, TEXT_DIM, False),
    ("LEGISLAÇÃO: LGPD — Lei 13.709/2018 · ECA — Lei 8.069/1990", 
     9, TEXT_DIM, False),
])


# ============================================================
# SALVAR ARQUIVO
# ============================================================
output_path = "Fracoes_Representacoes_Visuais_6ano_DARK.pptx"
prs.save(output_path)
print(f"\n✅ Apresentação gerada com sucesso: {output_path}")
print(f"   → 16 slides | Tema: Dark/Científico")
print(f"   → Pronta para abrir no PowerPoint ou Google Slides\n")

