"""
Agent Spec — Live Timeline / Player Live  v1.1
Actualizado con los 6 nodos de Figma extraídos directamente del archivo.
Incluye hallazgos reales, inconsistencias detectadas y decisiones resueltas/nuevas.
"""
from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ── Colores ───────────────────────────────────────────────────────────────────
PURPLE   = RGBColor(0x6B, 0x21, 0xA8)
GRAY_ROW = RGBColor(0xF5, 0xF3, 0xF8)
WHITE    = RGBColor(0xFF, 0xFF, 0xFF)
BLACK    = RGBColor(0x1A, 0x1A, 0x1A)
MUTED    = RGBColor(0x55, 0x55, 0x6A)
RED      = RGBColor(0xEF, 0x44, 0x44)
GREEN    = RGBColor(0x10, 0xB9, 0x81)
AMBER    = RGBColor(0xF5, 0x9E, 0x0B)
BLUE     = RGBColor(0x3B, 0x82, 0xF6)

doc = Document()
for section in doc.sections:
    section.top_margin    = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin   = Cm(3.0)
    section.right_margin  = Cm(2.5)

# ── Helpers ───────────────────────────────────────────────────────────────────

def set_cell_bg(cell, color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), str(color).upper())
    tcPr.append(shd)

def set_cell_borders(cell, color="DDDDDD"):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for b in ['top','left','bottom','right']:
        el = OxmlElement(f'w:{b}')
        el.set(qn('w:val'), 'single')
        el.set(qn('w:sz'), '4')
        el.set(qn('w:color'), color)
        tcBorders.append(el)
    tcPr.append(tcBorders)

def para(text='', bold=False, italic=False, size=11, color=BLACK,
         align=None, space_before=0, space_after=6):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after  = Pt(space_after)
    if align:
        p.alignment = align
    if text:
        run = p.add_run(text)
        run.bold = bold; run.italic = italic
        run.font.size = Pt(size); run.font.color.rgb = color; run.font.name = 'Arial'
    return p

def heading(text, level=1):
    sizes = {1:16, 2:13, 3:12}
    p = para(text, bold=True, size=sizes.get(level,12), color=PURPLE,
             space_before=14 if level==1 else 10, space_after=4)
    if level == 1:
        pPr = p.runs[0]._r.getparent().get_or_add_pPr()
        pBdr = OxmlElement('w:pBdr')
        bot = OxmlElement('w:bottom')
        bot.set(qn('w:val'),'single'); bot.set(qn('w:sz'),'6'); bot.set(qn('w:color'),'6B21A8')
        pBdr.append(bot); pPr.append(pBdr)
    return p

def bullet(text, color=BLACK, bold_prefix=None):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after  = Pt(1)
    p.paragraph_format.left_indent  = Inches(0.25)
    if bold_prefix:
        r = p.add_run(bold_prefix + ' ')
        r.bold = True; r.font.size = Pt(10.5); r.font.name = 'Arial'; r.font.color.rgb = color
    r = p.add_run(text)
    r.font.size = Pt(10.5); r.font.name = 'Arial'; r.font.color.rgb = color
    return p

def tag(text, color=GREEN):
    """Inline colored badge text."""
    return f'[{text}]'

def make_table(headers, rows, col_widths=None):
    t = doc.add_table(rows=1+len(rows), cols=len(headers))
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.LEFT
    hdr = t.rows[0]
    for i, h in enumerate(headers):
        c = hdr.cells[i]; set_cell_bg(c, PURPLE); set_cell_borders(c, '6B21A8')
        p = c.paragraphs[0]; p.clear()
        r = p.add_run(h); r.bold=True; r.font.size=Pt(9.5); r.font.color.rgb=WHITE; r.font.name='Arial'
    for ri, row_data in enumerate(rows):
        row = t.rows[ri+1]
        bg = GRAY_ROW if ri%2==0 else WHITE
        for ci, cell_text in enumerate(row_data):
            c = row.cells[ci]; set_cell_bg(c, bg); set_cell_borders(c, 'DDDDDD')
            p = c.paragraphs[0]; p.clear()
            # Support (text, color) tuples
            if isinstance(cell_text, tuple):
                txt, clr = cell_text[0], cell_text[1] if isinstance(cell_text[1], RGBColor) else BLACK
            else:
                txt, clr = str(cell_text), BLACK
            r = p.add_run(txt); r.font.size=Pt(9.5); r.font.color.rgb=clr; r.font.name='Arial'
    if col_widths:
        for ci, w in enumerate(col_widths):
            for row in t.rows:
                row.cells[ci].width = Inches(w)
    return t

def call_out(text, color=AMBER):
    """Highlighted note box."""
    t = doc.add_table(rows=1, cols=1)
    t.style = 'Table Grid'
    c = t.rows[0].cells[0]
    set_cell_bg(c, RGBColor(0xFF, 0xFB, 0xEB) if color==AMBER else RGBColor(0xF0, 0xFD, 0xF4))
    set_cell_borders(c, 'F59E0B' if color==AMBER else '10B981')
    p = c.paragraphs[0]; p.clear()
    r = p.add_run(text); r.font.size=Pt(9.5); r.font.color.rgb=BLACK; r.font.name='Arial'

def divider():
    p = doc.add_paragraph('─'*90)
    p.runs[0].font.color.rgb = RGBColor(0xDD,0xDD,0xDD)
    p.runs[0].font.size = Pt(7)
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(2)

# ════════════════════════════════════════════════════════════════════════════
# PORTADA
# ════════════════════════════════════════════════════════════════════════════
doc.add_paragraph()
para('DITU 2.0', bold=True, size=11, color=MUTED, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=30)
para('Agent Spec — Especificación de Producto', bold=True, size=22, color=PURPLE,
     align=WD_ALIGN_PARAGRAPH.CENTER, space_before=4, space_after=4)
para('Live Timeline / Player Live', bold=True, size=16, color=BLACK,
     align=WD_ALIGN_PARAGRAPH.CENTER, space_before=2, space_after=16)
divider()
para('Versión: v1.1  ·  Estado: Draft  ·  Plataformas: iOS · Android', size=10.5, color=MUTED,
     align=WD_ALIGN_PARAGRAPH.CENTER)
para('Autor: Producto — DITU 2.0  ·  Fecha: Junio 2026', size=10.5, color=MUTED,
     align=WD_ALIGN_PARAGRAPH.CENTER)
para('Módulo PRD: Player — Reproducción en Vivo · PRD v49', size=10.5, color=MUTED,
     align=WD_ALIGN_PARAGRAPH.CENTER)
doc.add_paragraph()
call_out('⚠ v1.1: Actualizado con los 6 nodos de Figma extraídos directamente. '
         'Se corrigen inconsistencias, se incorporan comportamientos reales y '
         'se documentan 4 nuevas decisiones pendientes.', AMBER)
doc.add_page_break()

# ════════════════════════════════════════════════════════════════════════════
# SECCIÓN 1 — Ficha
# ════════════════════════════════════════════════════════════════════════════
heading('Sección 1 — Ficha del Documento')
make_table(
    ['Campo','Contenido'],
    [
        ['Componente',  'Live Timeline — Player Live'],
        ['Versión',     'v1.1  (actualizado desde Figma nodos: 4058:4920, 4058:5011, 4058:5954, 4058:5679, 4058:8970, 4077:4319)'],
        ['Autor',       'Producto — DITU 2.0'],
        ['Fecha',       'Junio 2026'],
        ['Estado',      'Draft'],
        ['Plataformas', 'iOS · Android'],
        ['Módulo PRD',  'Módulo Player — Reproducción en Vivo · PRD v49'],
    ],
    col_widths=[1.8, 4.5]
)
para('⚠ Estado máximo Draft → hay ítems abiertos en la Sección 10.', italic=True, size=9.5, color=MUTED, space_before=6)

# ════════════════════════════════════════════════════════════════════════════
# SECCIÓN 2 — Contexto
# ════════════════════════════════════════════════════════════════════════════
heading('Sección 2 — Contexto y Propósito')
para('El Live Timeline es el scrubber interactivo del player que permite al usuario controlar '
     'su posición dentro de un stream en vivo con capacidad de buffer de hasta 4 horas.', size=10.5)
para('Problema que resuelve:', bold=True, size=10.5, space_before=8, space_after=2)
para('En una transmisión en vivo el usuario no tiene control sobre el tiempo. Si se distrae, '
     'pausa o quiere rever un momento, el contenido se perdía. El Live Timeline le da hasta '
     '4 horas de buffer sin salir del player.', size=10.5)

para('Comportamiento de metadata (confirmado en Figma):', bold=True, size=10.5, space_before=8, space_after=2)
call_out('📌 REGLA CLAVE: La metadata siempre refleja el programa emitiéndose EN VIVO en ese '
         'instante, SIN IMPORTAR la posición de reproducción del usuario.\n'
         'Ejemplo: el canal emite "Noticias" ahora. El usuario retrocede 1 hora para ver '
         '"La Reina del Flow". La metadata del player sigue mostrando "Noticias".', AMBER)

para('Flujo:', bold=True, size=10.5, space_before=8, space_after=2)
t = doc.add_table(rows=1, cols=1); t.style='Table Grid'
c = t.rows[0].cells[0]; set_cell_bg(c, GRAY_ROW)
p = c.paragraphs[0]; p.clear()
r = p.add_run(
    'Pantalla Home / EPG  →  [Player en Vivo]  →  [Live Timeline activo]\n'
    '                                              ├── Retrocede  → Modo Diferido + contador -HH:MM:SS\n'
    '                                              ├── Pausa      → Buffer crece + contador -HH:MM:SS\n'
    '                                              └── "Ver en vivo" / snap derecho → Punto en Vivo')
r.font.name='Courier New'; r.font.size=Pt(9); r.font.color.rgb=PURPLE

para('Referencia Figma:', bold=True, size=10.5, space_before=8, space_after=2)
para('https://www.figma.com/design/psxGSGtrt7wPGIXnvBizKH/-HND--Player-Mobile-READY-v2.2.0?node-id=5-30',
     size=9.5, color=BLUE)
para('6 pantallas especificadas — última revisión en Figma: 27/04/2026', italic=True, size=9.5, color=MUTED)

# ════════════════════════════════════════════════════════════════════════════
# SECCIÓN 3 — Anatomía
# ════════════════════════════════════════════════════════════════════════════
heading('Sección 3 — Anatomía del Componente')
para('Elementos confirmados directamente desde los 6 nodos de Figma:', italic=True,
     size=9.5, color=MUTED, space_before=2)
make_table(
    ['Elemento','Tipo','Descripción','Figma'],
    [
        ['Player Tool Bar',        'Contenedor',       'Barra inferior que contiene todos los controles del timeline', '✓'],
        ['Progress Bar (track)',   'Visual',           'Línea horizontal del buffer disponible. Color rojo cuando hay retroceso respecto al vivo', '✓'],
        ['Progress fill',         'Visual',           'Segmento desde el inicio del buffer hasta la posición actual del usuario', '✓'],
        ['Thumb (handle)',         'CTA primario',     'Círculo arrastrable. SE EXPANDE visualmente al hacer drag. No puede cruzar el extremo derecho', '✓'],
        ['Live edge marker',      'Visual',           'Extremo derecho del track = punto en vivo actual. El thumb nunca puede superarlo', '✓'],
        ['Badge "EN VIVO"',       'Indicador estado', 'Label rojo visible cuando playback está en el live edge. Desaparece en modo diferido', '✓'],
        ['Botón "Ver en vivo"',   'CTA secundario',   '⚠ Nombre confirmado en Figma: "Ver en vivo" (la v1.0 decía "Retomar En Vivo"). Aparece en modo diferido', '✓'],
        ['Contador de atraso',    'Texto dinámico',   'Aparece al lado izquierdo en modo diferido. Formato: "-HH:MM" (ej. -2:34). Se incrementa en tiempo real mientras el vivo avanza. Desaparece al retomar en vivo', '✓'],
        ['Etiquetas de tiempo',   'Texto',            'Tiempo total del buffer y posición actual', '✓'],
        ['EPGTimeline',           'Contenedor vertical', 'Solo en orientación vertical. Grilla de programación debajo del player', '✓'],
        ['EPGPlayer',             'Contenedor vertical', 'Wrapper del player en vertical que contiene EPGTimeline y EPGMetadata', '✓'],
        ['EPGMetadata',           'Contenedor vertical', 'Muestra metadata del programa actual (siempre el en vivo, no el retrocedido)', '✓'],
        ['Controles reproducción','CTA secundario',   'Play/Pause/Stop dentro del Player Tool Bar. Se ocultan automáticamente a los 5 seg de inactividad', '✓'],
    ],
    col_widths=[1.7, 1.3, 2.9, 0.45]
)
call_out('⚠ INCONSISTENCIA RESUELTA: El botón para retomar el en vivo se llama "Ver en vivo" '
         'en Figma, NO "Retomar En Vivo" como decía la v1.0 del spec. '
         'Todo el documento ha sido actualizado al nombre correcto.', AMBER)

# ════════════════════════════════════════════════════════════════════════════
# SECCIÓN 4 — Casos de Uso
# ════════════════════════════════════════════════════════════════════════════
heading('Sección 4 — Casos de Uso')
para('Casos de uso confirmados y enriquecidos desde los 6 nodos de Figma '
     '(3 use cases × 2 orientaciones: Fullscreen + Vertical).', italic=True, size=9.5, color=MUTED)

# CU-01
heading('CU-01 — Retroceder contenido en vivo (Fullscreen + Vertical)', level=2)
para('Figma: nodos 4058:4920 (Fullscreen) · 4058:5011 (Vertical)', italic=True, size=9.5, color=MUTED)
make_table(['Campo','Descripción'],[
    ['Actor',        'Usuario autenticado viendo stream en vivo'],
    ['Precondición', 'Player activo en punto en vivo. Buffer disponible > 0. Controles visibles (usuario tapó la pantalla)'],
    ['Postcondición','Player en modo diferido. Contador de atraso visible. Badge "EN VIVO" oculto. Botón "Ver en vivo" visible'],
],col_widths=[1.6,4.7])
para('Flujo principal:', bold=True, size=10.5, space_before=8, space_after=2)
for i,s in enumerate([
    'Usuario toca la pantalla → aparecen los controles del Player Tool Bar',
    'Usuario toca el Thumb en el Progress Bar',
    'El sistema expande visualmente el Thumb (estado drag activo)',
    'El contenido PAUSA su avance en tiempo real mientras el usuario arrastra (no solo cambia posición visual)',
    'Usuario arrastra el Thumb hacia la izquierda',
    'La barra de progreso roja se reduce mostrando cuánto se retrocedió respecto al vivo',
    'Usuario suelta el Thumb',
    'El player reproduce desde la posición donde se soltó el Thumb',
    'El Thumb vuelve a su tamaño original',
    'Aparece el Contador de atraso (ej. -2:34) al lado izquierdo — se incrementa en tiempo real',
    'El badge "EN VIVO" desaparece. El botón "Ver en vivo" aparece',
    '5 segundos después de inactividad → los controles se ocultan automáticamente',
],1):
    p=doc.add_paragraph(style='List Number')
    p.paragraph_format.space_before=Pt(1); p.paragraph_format.space_after=Pt(1)
    r=p.add_run(s); r.font.size=Pt(10.5); r.font.name='Arial'; r.font.color.rgb=BLACK
para('⚠ Nota de producto — Buffer máximo: 4 horas (confirmado en Figma). '
     'No se puede retroceder más allá del inicio del buffer.', italic=True, size=9.5, color=MUTED, space_before=4)
para('⚠ Nota de producto — Metadata: Durante todo el retroceso la metadata del player '
     'sigue mostrando el programa que se está emitiendo EN VIVO en ese instante, '
     'no el programa que está viendo el usuario.', italic=True, size=9.5, color=MUTED, space_before=2)

# CU-02
heading('CU-02 — Retomar el punto en vivo ("Ver en vivo") (Fullscreen + Vertical)', level=2)
para('Figma: nodos 4058:5954 (Fullscreen) · 4058:5679 (Vertical)', italic=True, size=9.5, color=MUTED)
make_table(['Campo','Descripción'],[
    ['Actor',        'Usuario en modo diferido (retrocedió o pausó el en vivo)'],
    ['Precondición', 'Badge "EN VIVO" oculto. Botón "Ver en vivo" visible. Contador de atraso visible'],
    ['Postcondición','Player en punto en vivo. Badge "EN VIVO" visible (rojo). Botón "Ver en vivo" oculto. Contador de atraso desaparece'],
],col_widths=[1.6,4.7])
para('Flujo principal — Vía botón:', bold=True, size=10.5, space_before=8, space_after=2)
for i,s in enumerate([
    'Usuario toca la pantalla → aparecen los controles',
    'Usuario toca el botón "Ver en vivo"',
    'El Thumb salta al extremo derecho (live edge)',
    'La reproducción salta al punto en vivo ACTUAL (no al momento donde se inició el retroceso)',
    'La etiqueta cambia nuevamente a "EN VIVO" color rojo',
    'El contador de atraso desaparece',
    'El botón "Ver en vivo" desaparece',
],1):
    p=doc.add_paragraph(style='List Number')
    p.paragraph_format.space_before=Pt(1); p.paragraph_format.space_after=Pt(1)
    r=p.add_run(s); r.font.size=Pt(10.5); r.font.name='Arial'; r.font.color.rgb=BLACK
para('Flujo alternativo — Vía drag al extremo derecho:', bold=True, size=10.5, space_before=6, space_after=2)
for i,s in enumerate([
    'Usuario arrastra el Thumb hacia la derecha hasta el extremo del track',
    'El sistema hace SNAP automático al punto en vivo actual',
    'El estado regresa a "EN VIVO" (mismos pasos 3-7 del flujo vía botón)',
],1):
    p=doc.add_paragraph(style='List Number')
    p.paragraph_format.space_before=Pt(1); p.paragraph_format.space_after=Pt(1)
    r=p.add_run(s); r.font.size=Pt(10.5); r.font.name='Arial'; r.font.color.rgb=BLACK

# CU-03
heading('CU-03 — Pausar el en vivo (Fullscreen + Vertical)', level=2)
para('Figma: nodos 4058:8970 (Fullscreen) · 4077:4319 (Vertical)', italic=True, size=9.5, color=MUTED)
make_table(['Campo','Descripción'],[
    ['Actor',        'Usuario autenticado viendo stream en vivo (badge "EN VIVO" visible)'],
    ['Precondición', 'Player activo en punto en vivo. Controles visibles'],
    ['Postcondición','Player pausado en modo diferido. Buffer sigue creciendo en background. Contador de atraso visible e incrementándose'],
],col_widths=[1.6,4.7])
para('Flujo principal:', bold=True, size=10.5, space_before=8, space_after=2)
for i,s in enumerate([
    'Usuario toca Pause en los controles',
    'El contenido pausa su avance en tiempo real',
    'El backend CONTINÚA recibiendo y almacenando el buffer (el vivo sigue avanzando)',
    'Aparece el Contador de atraso (ej. -0:01) — se incrementa en tiempo real',
    'La etiqueta cambia a botón "Ver en vivo"',
    'Badge "EN VIVO" desaparece',
    'El Thumb permanece fijo en la posición de pausa',
    'Usuario toca Play',
    'El player reanuda desde el punto EXACTO donde se pausó (no desde el punto en vivo actual)',
    'Para retomar el en vivo desde pausa: arrastrar Thumb al extremo derecho O tocar "Ver en vivo"',
],1):
    p=doc.add_paragraph(style='List Number')
    p.paragraph_format.space_before=Pt(1); p.paragraph_format.space_after=Pt(1)
    r=p.add_run(s); r.font.size=Pt(10.5); r.font.name='Arial'; r.font.color.rgb=BLACK
call_out('📌 Distinción clave entre Pausa y Retroceso:\n'
         '- Al PAUSAR: play reanuda desde donde pausaste (modo diferido por pausa)\n'
         '- Al RETROCEDER: play reanuda desde donde soltaste el thumb\n'
         '- En ambos casos: "Ver en vivo" o snap al extremo derecho lleva al punto en vivo actual', GREEN)

# CU-04
heading('CU-04 — Navegar con EPG en orientación vertical (Vertical only)', level=2)
para('Figma: nodos 4058:5679 (Retomar/Vertical) · 4077:4319 (Pausar/Vertical)', italic=True, size=9.5, color=MUTED)
make_table(['Campo','Descripción'],[
    ['Actor',        'Usuario en orientación vertical con stream en vivo'],
    ['Precondición', 'Dispositivo en portrait. Stream en vivo activo. Datos EPG disponibles'],
    ['Postcondición','Player controlable desde el Live Timeline con contexto EPG visible'],
],col_widths=[1.6,4.7])
para('Flujo principal:', bold=True, size=10.5, space_before=8, space_after=2)
for i,s in enumerate([
    'El sistema renderiza EPGPlayer + EPGMetadata + EPGTimeline debajo del área de video',
    'EPGTimeline muestra la grilla de programación con el programa actual en vivo (no el retrocedido)',
    'EPGMetadata muestra metadata del programa EN VIVO actual (regla de metadata aplica)',
    'El usuario interactúa con el Live Timeline igual que en fullscreen (CU-01, CU-02, CU-03)',
    'Los componentes EPG no se actualizan para reflejar la posición del usuario en el buffer',
],1):
    p=doc.add_paragraph(style='List Number')
    p.paragraph_format.space_before=Pt(1); p.paragraph_format.space_after=Pt(1)
    r=p.add_run(s); r.font.size=Pt(10.5); r.font.name='Arial'; r.font.color.rgb=BLACK
para('Si EPG no está disponible: EPGTimeline y EPGMetadata no se renderizan. '
     'El player en vertical funciona sin ellos.', italic=True, size=9.5, color=MUTED, space_before=4)

# CU-05
heading('CU-05 — Intento de retroceso sin buffer disponible', level=2)
make_table(['Campo','Descripción'],[
    ['Actor',        'Usuario autenticado viendo stream en vivo'],
    ['Precondición', 'Player activo. buffer = 0 (stream recién iniciado)'],
    ['Postcondición','Player permanece en punto en vivo. Sin cambio de estado'],
],col_widths=[1.6,4.7])
para('Flujo principal:', bold=True, size=10.5, space_before=8, space_after=2)
for i,s in enumerate([
    'Usuario intenta arrastrar el Thumb hacia la izquierda',
    'El sistema no permite el movimiento (Thumb bloqueado en posición inicial)',
    'El Progress Bar indica visualmente que no hay buffer disponible (ver DV-02 — estado aún no diseñado)',
],1):
    p=doc.add_paragraph(style='List Number')
    p.paragraph_format.space_before=Pt(1); p.paragraph_format.space_after=Pt(1)
    r=p.add_run(s); r.font.size=Pt(10.5); r.font.name='Arial'; r.font.color.rgb=BLACK

# ════════════════════════════════════════════════════════════════════════════
# SECCIÓN 5 — Reglas
# ════════════════════════════════════════════════════════════════════════════
heading('Sección 5 — Comportamiento y Reglas de Negocio')

heading('5.1 Presentación', level=3)
for t in [
    'El Live Timeline aparece únicamente cuando el contenido activo es un stream en vivo.',
    'En contenido VOD se usa el scrubber estándar — el Live Timeline NO aplica.',
    'En fullscreen: Player Tool Bar ocupa el ancho completo en la parte inferior.',
    'En vertical: Player Tool Bar está dentro del componente EPGPlayer.',
    'Los controles se ocultan automáticamente a los 5 SEGUNDOS de inactividad. [Confirmado Figma nodo 4058:4920]',
    'Para volver a mostrar los controles: el usuario toca la pantalla. [DV-09 — gesto exacto pendiente de confirmar]',
]:
    bullet(t)

heading('5.2 Metadata — Regla de negocio crítica', level=3)
call_out('REGLA INMUTABLE: La metadata del player (título del programa, canal, información del contenido) '
         'SIEMPRE refleja el programa que se está emitiendo en vivo en el instante actual, '
         'independientemente de la posición de reproducción del usuario en el buffer.\n\n'
         'Esto aplica en TODOS los estados: retroceso, pausa, modo diferido.\n\n'
         'Esto aplica para los componentes: EPGMetadata, badges de programa, información de canal.\n\n'
         'Confirmado en Figma con el ejemplo: canal emite "Noticias" → usuario retrocede → '
         'player sigue mostrando "Noticias" aunque el usuario vea "La Reina del Flow".', AMBER)

heading('5.3 Acciones del usuario', level=3)
para('Puede:', bold=True, size=10.5, space_before=4, space_after=2)
for t in [
    'Arrastrar el Thumb hacia la izquierda para retroceder.',
    'Soltar el Thumb para reproducir desde esa posición.',
    'Arrastrar el Thumb hacia la derecha hasta el extremo para hacer snap al live edge.',
    'Tocar "Ver en vivo" para saltar al punto en vivo con un toque.',
    'Pausar y reanudar desde cualquier posición dentro del buffer.',
    'Tocar la pantalla para mostrar los controles (cuando están ocultos).',
]:
    bullet(t)
para('No puede:', bold=True, size=10.5, space_before=4, space_after=2)
for t in [
    'Arrastrar el Thumb más allá del live edge marker (bloqueo físico).',
    'Retroceder más de 4 horas. [Confirmado Figma]',
    'Ver en el buffer y tener la metadata del programa retrocedido — la metadata siempre es del vivo.',
    'Guardar, descargar ni compartir el contenido del buffer.',
    'Avanzar rápido (no existe fast forward en contenido en vivo).',
]:
    bullet(t)

heading('5.4 Lógica condicional', level=3)
make_table(
    ['Condición','Comportamiento'],
    [
        ['Playback en live edge',            'Badge "EN VIVO" visible (rojo) · Botón "Ver en vivo" oculto · Contador oculto'],
        ['Playback detrás del live edge',    'Badge "EN VIVO" oculto · Botón "Ver en vivo" visible · Contador visible (-HH:MM)'],
        ['Thumb en drag activo',             'Thumb se expande · contenido pausa avance en tiempo real · scrubbing activo'],
        ['Thumb suelto tras drag',           'Thumb vuelve a tamaño normal · reproducción desde posición del suelto'],
        ['Thumb arrastrado al extremo der.', 'Snap automático al live edge · estado regresa a "EN VIVO"'],
        ['Buffer = 0',                       'Thumb bloqueado en inicio · drag deshabilitado · estado visual pendiente (DV-02)'],
        ['Pausa en vivo',                    'Buffer sigue creciendo · Contador aparece · badge "EN VIVO" desaparece'],
        ['Play desde pausa',                 'Reanuda desde punto de pausa (NO desde live edge)'],
        ['5 seg inactividad',                'Controles se ocultan automáticamente'],
        ['Toque en pantalla',                'Controles reaparecen · DV-09 define gesto exacto'],
        ['EPG no disponible (vertical)',     'EPGTimeline/EPGMetadata no se renderizan · Live Timeline funciona sin ellos'],
    ],
    col_widths=[2.5, 3.8]
)

heading('5.5 Comportamiento con conectividad', level=3)
make_table(
    ['Estado de red','Comportamiento esperado'],
    [
        ['Conexión estable',                   'Funcionamiento normal'],
        ['Pérdida durante retroceso',          'Player muestra buffering · Thumb congelado · drag bloqueado'],
        ['Reconexión tras pérdida',            'DV-04 abierto — ¿retoma desde última posición o salta al live edge?'],
        ['Conexión intermitente',              'Buffer puede reducirse · track refleja el buffer real disponible'],
    ],
    col_widths=[2.5, 3.8]
)

heading('5.6 Restricciones explícitas', level=3)
for t in [
    'El Thumb NO puede cruzar el live edge marker bajo ninguna circunstancia.',
    'El Live Timeline NO se muestra en contenido VOD.',
    'El botón "Ver en vivo" NO se muestra cuando el usuario está en el live edge.',
    'La metadata NO refleja el contenido retrocedido — siempre muestra el programa en vivo actual.',
    'El EPGTimeline NO es obligatorio para que el Live Timeline funcione.',
    'El componente NO expone duración total del stream ni conteo hacia adelante.',
    'NO existe fast forward en contenido en vivo.',
    'El contador de atraso NO aparece cuando el usuario está en el live edge.',
]:
    bullet(t)

# ════════════════════════════════════════════════════════════════════════════
# SECCIÓN 6 — Modelo de Datos
# ════════════════════════════════════════════════════════════════════════════
heading('Sección 6 — Modelo de Datos')
make_table(
    ['Campo','Tipo','Descripción'],
    [
        ['is_live',                 'boolean',   'True si playback_position === buffer_end'],
        ['buffer_start',            'timestamp', 'Inicio del buffer. buffer_end - buffer_start ≤ 4 horas'],
        ['buffer_end',              'timestamp', 'Live edge — se actualiza en tiempo real'],
        ['playback_position',       'timestamp', 'Posición actual en el buffer'],
        ['delay_seconds',           'integer',   'buffer_end - playback_position en segundos. Alimenta el contador "-HH:MM". 0 cuando is_live = true'],
        ['buffer_duration_seconds', 'integer',   'Duración total del buffer. Máximo 14400 (4 horas)'],
        ['is_paused',               'boolean',   'True si el player está pausado'],
        ['current_live_program',    'object',    'Metadata del programa en vivo actual. Se muestra en pantalla independientemente de playback_position'],
        ['epg_available',           'boolean',   'True si hay datos EPG para la vista vertical'],
    ],
    col_widths=[2.0, 1.2, 3.1]
)
para('Reglas del modelo:', bold=True, size=10.5, space_before=8, space_after=2)
for t in [
    'playback_position siempre en rango [buffer_start, buffer_end].',
    'buffer_end se actualiza en tiempo real incluso cuando is_paused = true.',
    'Cuando is_paused = true y el tiempo avanza, delay_seconds se incrementa automáticamente.',
    'El sistema NO persiste playback_position entre sesiones — al reabrir inicia en live edge.',
    'current_live_program se obtiene del stream en vivo, NO de la posición del usuario.',
]:
    bullet(t)

# ════════════════════════════════════════════════════════════════════════════
# SECCIÓN 7 — Referencias Visuales
# ════════════════════════════════════════════════════════════════════════════
heading('Sección 7 — Referencias Visuales')
make_table(
    ['Nodo Figma','Pantalla','Orientación','Enlace'],
    [
        ['4058:4920','1. Retroceder en vivo','Fullscreen',
         'node-id=4058-4920'],
        ['4058:5011','1. Retroceder en vivo','Vertical',
         'node-id=4058-5011'],
        ['4058:5954','2. Retomar En Vivo','Fullscreen',
         'node-id=4058-5954'],
        ['4058:5679','2. Retomar En Vivo','Vertical',
         'node-id=4058-5679'],
        ['4058:8970','3. Pausar el en vivo','Fullscreen',
         'node-id=4058-8970'],
        ['4077:4319','3. Pausar el en vivo','Vertical',
         'node-id=4077-4319'],
    ],
    col_widths=[1.2, 1.8, 1.2, 2.1]
)
para('Base URL: https://www.figma.com/design/psxGSGtrt7wPGIXnvBizKH/-HND--Player-Mobile-READY-v2.2.0?',
     size=9, color=MUTED, space_before=4)

para('Anotaciones de PM (gaps que Figma no cubre):', bold=True, size=10.5, space_before=10, space_after=2)
make_table(
    ['#','Gap','Impacto'],
    [
        ['1','El estado visual del track cuando buffer = 0 no está diseñado (deshabilitado, vacío, mensaje)','Alto — DV-02 abierto'],
        ['2','El estado de reconexión tras pérdida de conectividad no tiene diseño','Alto — DV-04 abierto'],
        ['3','El gesto para mostrar los controles ocultos no está especificado (solo confirma 5 seg)','Medio — DV-09 abierto'],
        ['4','Touch target mínimo del Thumb para accesibilidad no especificado','Bajo'],
        ['5','El audio durante el drag (¿pausa? ¿reproduce en posición actual?) no está descrito','Alto — DV-07 abierto'],
        ['6','¿La regla de metadata aplica también en Web y ATV?','Medio — DV-08 abierto'],
    ],
    col_widths=[0.3, 3.6, 2.4]
)

# ════════════════════════════════════════════════════════════════════════════
# SECCIÓN 8 — Dependencias
# ════════════════════════════════════════════════════════════════════════════
heading('Sección 8 — Dependencias')
make_table(
    ['Dependencia','Tipo','Descripción'],
    [
        ['DVR / Buffer API',       'API interna',     'Provee buffer_start, buffer_end, playback_position en tiempo real. Debe existir antes de desarrollar este componente. Límite: 4 horas.'],
        ['Metadata Live API',      'API interna',     'Provee current_live_program separado de playback_position. Crítico para la regla de metadata.'],
        ['Stream Player SDK',      'Módulo interno',  'SDK de reproducción con seek en buffer de live. Live Timeline es UI sobre este SDK.'],
        ['EPG API',                'API interna',     'Datos de programación para EPGTimeline/EPGMetadata en vertical. Opcional.'],
        ['Player Tool Bar',        'Módulo interno',  'Contenedor padre. Debe construirse antes que el scrubber interactivo.'],
        ['Sistema de orientación', 'Módulo interno',  'Detecta portrait/landscape para renderizar layout correcto.'],
    ],
    col_widths=[1.8, 1.3, 3.2]
)
call_out('⚠ NUEVA DEPENDENCIA vs v1.0: Se añade "Metadata Live API" como dependencia crítica e '
         'independiente del buffer. La metadata debe venir de una fuente separada que siempre '
         'retorne el programa en vivo actual, sin acoplarse a la posición del usuario.', AMBER)

# ════════════════════════════════════════════════════════════════════════════
# SECCIÓN 9 — Criterios de Aceptación
# ════════════════════════════════════════════════════════════════════════════
heading('Sección 9 — Criterios de Aceptación')

criterios = [
    ('CA-01','Scrubber visible solo en contenido en vivo',
     'Player activo.','Usuario accede al player.',
     ['El Live Timeline es visible cuando el contenido es un stream en vivo.',
      'Cuando el contenido es VOD, el Live Timeline NO aparece.']),
    ('CA-02','Badge "EN VIVO" y botón "Ver en vivo" son mutuamente excluyentes',
     'Player activo.','playback_position === buffer_end.',
     ['Badge "EN VIVO" (rojo) visible · Botón "Ver en vivo" oculto · Contador oculto.',
      'Cuando playback_position < buffer_end: badge oculto · "Ver en vivo" visible · Contador visible.']),
    ('CA-03','Bloqueo físico del Thumb en el live edge',
     'Usuario arrastrando Thumb hacia la derecha.',
     'Thumb alcanza el live edge marker.',
     ['El Thumb NO puede avanzar más allá del live edge bajo ninguna circunstancia.']),
    ('CA-04','Snap automático al live edge',
     'Usuario en modo diferido arrastrando el Thumb.',
     'Thumb llega al extremo derecho del track.',
     ['Sistema hace snap al punto en vivo actual.',
      'Badge "EN VIVO" reaparece · "Ver en vivo" desaparece · Contador desaparece.']),
    ('CA-05','Botón "Ver en vivo" lleva al punto actual',
     'Usuario en modo diferido · botón "Ver en vivo" visible.',
     'Usuario toca "Ver en vivo".',
     ['Player salta al punto en vivo ACTUAL (no al momento de inicio del retroceso).',
      'Badge "EN VIVO" reaparece · "Ver en vivo" desaparece · Contador desaparece.']),
    ('CA-06','Thumb se expande durante drag',
     'Usuario tocando el Thumb.',
     'Usuario inicia gesto de drag.',
     ['Thumb aumenta tamaño visualmente.',
      'Contenido PAUSA su avance en tiempo real durante el drag.']),
    ('CA-07','Contador de atraso aparece y se incrementa',
     'Player en modo diferido.',
     'Usuario está fuera del live edge.',
     ['Contador visible al lado izquierdo con formato "-HH:MM".',
      'Contador se incrementa en tiempo real mientras el vivo avanza.',
      'Contador desaparece al retomar el en vivo.']),
    ('CA-08','Pausa: reanuda desde punto de pausa (no desde live edge)',
     'Usuario en el live edge.',
     'Usuario pausa y reanuda después de N segundos.',
     ['Player reanuda desde la posición exacta de pausa.',
      'Si quiere ir al vivo: debe usar "Ver en vivo" o drag al extremo derecho.']),
    ('CA-09','Buffer sigue creciendo mientras el player está pausado',
     'Player pausado.',
     'Pasan N segundos con el player pausado.',
     ['delay_seconds sigue incrementándose.',
      'Cuando el usuario retoma, el vivo está más adelante que cuando pausó.']),
    ('CA-10','Metadata siempre muestra el programa en vivo actual',
     'Player en modo diferido (retrocedido o pausado).',
     'Se verifica el contenido de EPGMetadata y badges de programa.',
     ['La metadata muestra el programa que se emite EN VIVO en ese instante.',
      'NO muestra el programa que corresponde a la posición de reproducción del usuario.']),
    ('CA-11','Controles se ocultan a los 5 segundos',
     'Controles visibles.',
     'Pasan 5 segundos sin interacción del usuario.',
     ['Los controles del Player Tool Bar se ocultan automáticamente.']),
    ('CA-12','EPGTimeline solo en vertical con datos EPG',
     'Player activo.',
     'Dispositivo en portrait AND datos EPG disponibles.',
     ['EPGTimeline y EPGMetadata son visibles debajo del player.',
      'Sin datos EPG: player en vertical funciona sin EPGTimeline/EPGMetadata.']),
]

for ca_id, nombre, dado, cuando, entonces_list in criterios:
    heading(f'{ca_id} — {nombre}', level=2)
    make_table(['Campo','Descripción'],[
        ['Dado',   dado],
        ['Cuando', cuando],
    ],col_widths=[1.2,5.1])
    para('Entonces:', bold=True, size=10.5, space_before=4, space_after=2)
    for e in entonces_list:
        bullet(e)

# ════════════════════════════════════════════════════════════════════════════
# SECCIÓN 10 — Decisiones y Validaciones Pendientes
# ════════════════════════════════════════════════════════════════════════════
heading('Sección 10 — Decisiones y Validaciones Pendientes')
call_out('v1.1: DV-01 RESUELTO por Figma. DV-03 PARCIALMENTE resuelto (5 seg confirmados, '
         'gesto pendiente → dividido). 4 nuevas decisiones añadidas (DV-07 a DV-09 + '
         'corrección de nomenclatura). Estado: 8 ítems abiertos.', AMBER)

make_table(
    ['ID','Hallazgo','Tipo','Owner','Estado'],
    [
        [(('DV-01 ✅', GREEN)),
         'Buffer máximo confirmado en 4 horas por Figma (texto explícito en nodo 4058:4920). Engineering debe confirmar que la infraestructura lo soporta.',
         'Decisión técnica','Engineering',(('✅ Cerrado — 4h por Figma', GREEN))],
        ['DV-02',
         'No existe diseño para el estado del track cuando buffer = 0. ¿Thumb deshabilitado, track vacío, mensaje? Nodo 4058:4920 no lo especifica.',
         'Decisión UX','UX Design',(('🔴 Abierto', RED))],
        [(('DV-03 ⚡', AMBER)),
         '5 segundos de timeout CONFIRMADO por Figma (nodo 4058:4920: "5 seg después → Se ocultan los controles"). PENDIENTE: el gesto para volver a mostrarlos (solo se sabe que es tocar la pantalla, DV-09 lo detalla).',
         'Decisión UX','UX Design',(('🟡 Parcial', AMBER))],
        ['DV-04',
         '¿Qué pasa tras reconexión cuando el usuario estaba en modo diferido? ¿Retoma desde última posición conocida o salta al live edge?',
         'Decisión de producto','PM',(('🔴 Abierto', RED))],
        ['DV-05',
         'Las etiquetas de tiempo del scrubber: ¿tiempo relativo (ej. -1:23:00) o tiempo absoluto (ej. 14:32)? El contador de atraso usa formato relativo (-HH:MM) — ¿las etiquetas del track siguen el mismo patrón?',
         'Decisión UX','UX Design',(('🔴 Abierto', RED))],
        [(('DV-06 ✅', GREEN)),
         'Nombre del botón de retorno al vivo: CONFIRMADO como "Ver en vivo" (Figma nodos 4058:5954, 4058:8970). La v1.0 del spec lo llamaba incorrectamente "Retomar En Vivo". CORREGIDO en este documento.',
         'Decisión UX','—',(('✅ Cerrado', GREEN))],
        ['DV-07',
         'Durante el drag del Thumb: ¿el audio se silencia, se reproduce desde la posición actual o hace fast-forward? Figma confirma que el contenido pausa su avance pero no especifica el audio.',
         'Decisión técnica','Engineering / UX',(('🔴 Abierto', RED))],
        ['DV-08',
         'La regla de metadata (siempre mostrar el programa en vivo actual) está confirmada para mobile. ¿Aplica también en Web y ATV? Figma solo especifica mobile.',
         'Decisión de producto','PM / UX',(('🔴 Abierto', RED))],
        ['DV-09',
         'El gesto para volver a mostrar los controles ocultos: Figma indica "al tapear aparecen los controles" (nodo 4058:4920) pero no especifica si es un tap simple, doble, en zona específica, o si hay un botón permanente visible.',
         'Decisión UX','UX Design',(('🔴 Abierto', RED))],
        ['DV-10',
         'El badge "EN VIVO" desaparece al pausar: ¿es inmediato o hay un estado transitorio? ¿Hay animación de fade? Figma no lo muestra.',
         'Decisión UX','UX Design',(('🔴 Abierto', RED))],
    ],
    col_widths=[0.9, 3.1, 1.2, 1.0, 0.9]
)

para('Resumen ejecutivo del estado:', bold=True, size=10.5, space_before=12, space_after=4)
make_table(
    ['Estado','Cantidad','IDs'],
    [
        [(('✅ Cerrado', GREEN)),  '2', 'DV-01, DV-06'],
        [(('🟡 Parcial', AMBER)),  '1', 'DV-03'],
        [(('🔴 Abierto', RED)),    '7', 'DV-02, DV-04, DV-05, DV-07, DV-08, DV-09, DV-10'],
    ],
    col_widths=[1.5, 1.0, 3.8]
)
para('⚠ El documento NO puede pasar a Aprobado hasta resolver los 7 ítems abiertos.',
     bold=True, size=10.5, color=RED, space_before=6)

# ── Pie de página ─────────────────────────────────────────────────────────────
doc.add_paragraph()
divider()
para('DITU 2.0 — Caracol Televisión  ·  v1.1 generado con 6 nodos de Figma  ·  DITU Product Hub',
     size=8.5, color=MUTED, align=WD_ALIGN_PARAGRAPH.CENTER)

output = '/Users/nbmanriq/Downloads/AgentSpec_LiveTimeline_PlayerLive_v1.1.docx'
doc.save(output)
print(f'✓ Documento guardado: {output}')
