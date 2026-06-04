"""
Genera el Agent Spec — Live Timeline / Player Live
como documento Word (.docx) con el formato corporativo DITU 2.0.
"""
from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

# ── Colores corporativos ─────────────────────────────────────────────────────
PURPLE   = RGBColor(0x6B, 0x21, 0xA8)
GRAY_ROW = RGBColor(0xF5, 0xF3, 0xF8)   # filas alternas tablas
GRAY_HDR = RGBColor(0x6B, 0x21, 0xA8)   # cabecera tabla
WHITE    = RGBColor(0xFF, 0xFF, 0xFF)
BLACK    = RGBColor(0x1A, 0x1A, 0x1A)
MUTED    = RGBColor(0x55, 0x55, 0x6A)

doc = Document()

# ── Márgenes ─────────────────────────────────────────────────────────────────
for section in doc.sections:
    section.top_margin    = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin   = Cm(3.0)
    section.right_margin  = Cm(2.5)

# ── Helpers ───────────────────────────────────────────────────────────────────

def set_cell_bg(cell, color: RGBColor):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    hex_color = str(color).upper()  # RGBColor.__str__ returns e.g. '6B21A8'
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color)
    tcPr.append(shd)

def set_cell_borders(cell, color="DDDDDD"):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for border_name in ['top', 'left', 'bottom', 'right']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'single')
        border.set(qn('w:sz'), '4')
        border.set(qn('w:color'), color)
        tcBorders.append(border)
    tcPr.append(tcBorders)

def para(text='', bold=False, italic=False, size=11, color=BLACK, align=None, space_before=0, space_after=6):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after  = Pt(space_after)
    if align:
        p.alignment = align
    if text:
        run = p.add_run(text)
        run.bold   = bold
        run.italic = italic
        run.font.size  = Pt(size)
        run.font.color.rgb = color
        run.font.name  = 'Arial'
    return p

def heading(text, level=1):
    """Encabezado en morado corporativo."""
    sizes = {1: 16, 2: 13, 3: 12}
    p = para(text, bold=True, size=sizes.get(level, 12), color=PURPLE,
             space_before=14 if level == 1 else 10, space_after=4)
    if level == 1:
        # línea inferior morada
        pPr = p.runs[0]._r.getparent().get_or_add_pPr()
        pBdr = OxmlElement('w:pBdr')
        bottom = OxmlElement('w:bottom')
        bottom.set(qn('w:val'), 'single')
        bottom.set(qn('w:sz'), '6')
        bottom.set(qn('w:color'), '6B21A8')
        pBdr.append(bottom)
        pPr.append(pBdr)
    return p

def bullet(text, level=0):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after  = Pt(1)
    p.paragraph_format.left_indent  = Inches(0.25 * (level + 1))
    run = p.add_run(text)
    run.font.size  = Pt(10.5)
    run.font.color.rgb = BLACK
    run.font.name  = 'Arial'
    return p

def make_table(headers, rows, col_widths=None):
    """Tabla con cabecera morada y filas alternas."""
    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.LEFT

    # Cabecera
    hdr_row = t.rows[0]
    for i, h in enumerate(headers):
        cell = hdr_row.cells[i]
        set_cell_bg(cell, GRAY_HDR)
        set_cell_borders(cell, '6B21A8')
        p = cell.paragraphs[0]
        p.clear()
        run = p.add_run(h)
        run.bold = True
        run.font.size  = Pt(9.5)
        run.font.color.rgb = WHITE
        run.font.name  = 'Arial'

    # Filas
    for r_idx, row_data in enumerate(rows):
        row = t.rows[r_idx + 1]
        bg = GRAY_ROW if r_idx % 2 == 0 else WHITE
        for c_idx, cell_text in enumerate(row_data):
            cell = row.cells[c_idx]
            set_cell_bg(cell, bg)
            set_cell_borders(cell, 'DDDDDD')
            p = cell.paragraphs[0]
            p.clear()
            run = p.add_run(str(cell_text))
            run.font.size  = Pt(9.5)
            run.font.color.rgb = BLACK
            run.font.name  = 'Arial'

    # Anchos de columna opcionales
    if col_widths:
        for col_i, width in enumerate(col_widths):
            for row in t.rows:
                row.cells[col_i].width = Inches(width)
    return t

def divider():
    p = doc.add_paragraph('─' * 90)
    p.runs[0].font.color.rgb = RGBColor(0xDD, 0xDD, 0xDD)
    p.runs[0].font.size = Pt(7)
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(2)

# ════════════════════════════════════════════════════════════════════════════
# PORTADA
# ════════════════════════════════════════════════════════════════════════════

doc.add_paragraph()
p = para('DITU 2.0', bold=True, size=11, color=MUTED, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=40)
para('Agent Spec — Especificación de Producto', bold=True, size=22, color=PURPLE,
     align=WD_ALIGN_PARAGRAPH.CENTER, space_before=4, space_after=4)
para('Live Timeline / Player Live', bold=True, size=16, color=BLACK,
     align=WD_ALIGN_PARAGRAPH.CENTER, space_before=2, space_after=20)
divider()
para('Componente: Live Timeline — Player Live', size=10.5, color=MUTED,
     align=WD_ALIGN_PARAGRAPH.CENTER)
para('Versión: v1.0  ·  Estado: Draft  ·  Plataformas: iOS · Android', size=10.5, color=MUTED,
     align=WD_ALIGN_PARAGRAPH.CENTER)
para('Autor: Producto — DITU 2.0  ·  Fecha: Junio 2026', size=10.5, color=MUTED,
     align=WD_ALIGN_PARAGRAPH.CENTER)
para('Módulo PRD: Player — Reproducción en Vivo · PRD v49', size=10.5, color=MUTED,
     align=WD_ALIGN_PARAGRAPH.CENTER)
doc.add_page_break()

# ════════════════════════════════════════════════════════════════════════════
# SECCIÓN 1 — Ficha del Documento
# ════════════════════════════════════════════════════════════════════════════

heading('Sección 1 — Ficha del Documento')
make_table(
    ['Campo', 'Contenido'],
    [
        ['Componente',    'Live Timeline — Player Live'],
        ['Versión',       'v1.0'],
        ['Autor',         'Producto — DITU 2.0'],
        ['Fecha',         'Junio 2026'],
        ['Estado',        'Draft'],
        ['Plataformas',   'iOS · Android'],
        ['Módulo PRD',    'Módulo Player — Reproducción en Vivo · PRD v49'],
    ],
    col_widths=[1.8, 4.5]
)
para('⚠ Estado máximo Draft → hay ítems abiertos en la Sección 10.', italic=True, size=9.5,
     color=MUTED, space_before=6)

# ════════════════════════════════════════════════════════════════════════════
# SECCIÓN 2 — Contexto y Propósito
# ════════════════════════════════════════════════════════════════════════════

heading('Sección 2 — Contexto y Propósito')
para('El Live Timeline es el scrubber interactivo del player que permite al usuario controlar su '
     'posición dentro de un stream en vivo con capacidad de buffer.', size=10.5)
para('Problema que resuelve:', bold=True, size=10.5, space_before=8, space_after=2)
para('En una transmisión en vivo el usuario no tiene control sobre el tiempo. Si se distrae, '
     'pausa o quiere rever un momento, el contenido se perdía. El Live Timeline resuelve esto '
     'dándole al usuario un rango de retroceso de hasta N horas sobre el stream activo, sin '
     'salir del player ni interrumpir la transmisión.', size=10.5)
para('Flujo:', bold=True, size=10.5, space_before=8, space_after=2)

# Diagrama de flujo como tabla de texto
flow = doc.add_table(rows=1, cols=1)
flow.style = 'Table Grid'
cell = flow.rows[0].cells[0]
set_cell_bg(cell, RGBColor(0xF5, 0xF3, 0xF8))
p = cell.paragraphs[0]
p.clear()
run = p.add_run(
    'Pantalla Home / EPG  →  [Player en Vivo]  →  [Live Timeline activo]\n'
    '                                              ├── Retrocede  → Modo Diferido\n'
    '                                              ├── Pausa      → Buffer activo\n'
    '                                              └── Retoma     → Punto en Vivo'
)
run.font.name = 'Courier New'
run.font.size = Pt(9)
run.font.color.rgb = PURPLE

para('Contexto de usuario: El usuario debe estar autenticado y con un stream en vivo activo '
     'para que el componente aparezca. No aplica a contenido VOD.', italic=True, size=10, color=MUTED,
     space_before=8)

# Figma reference
para('Referencia Figma:', bold=True, size=10.5, space_before=8, space_after=2)
para('https://www.figma.com/design/psxGSGtrt7wPGIXnvBizKH/-HND--Player-Mobile-READY-v2.2.0?node-id=5-30',
     size=9.5, color=RGBColor(0x3B, 0x82, 0xF6))
para('Nodo 5:30 — "2. Live Timeline - 27/04/26 - REVIEW"', italic=True, size=9.5, color=MUTED)

# ════════════════════════════════════════════════════════════════════════════
# SECCIÓN 3 — Anatomía del Componente
# ════════════════════════════════════════════════════════════════════════════

heading('Sección 3 — Anatomía del Componente')
make_table(
    ['Elemento', 'Tipo', 'Descripción'],
    [
        ['Player Tool Bar',      'Contenedor',    'Barra inferior del player que contiene todos los controles del timeline'],
        ['Progress Bar (track)', 'Visual',        'Línea horizontal que representa el rango total del buffer disponible'],
        ['Progress fill',        'Visual',        'Segmento coloreado desde el inicio del buffer hasta la posición actual del usuario'],
        ['Thumb (handle)',        'CTA primario',  'Círculo arrastrable que indica la posición actual; se expande visualmente durante el drag'],
        ['Live edge marker',     'Visual',        'Punto fijo en el extremo derecho que representa el momento presente del stream'],
        ['Badge "En vivo"',      'Indicador',     'Label con punto rojo visible solo cuando playback está en el live edge; desaparece en modo diferido'],
        ['Botón "Retomar En Vivo"', 'CTA secundario', 'Aparece cuando el usuario está en modo diferido; toca para regresar al live edge con snap'],
        ['Etiquetas de tiempo',  'Texto',         'Muestran el tiempo total del buffer y la posición actual'],
        ['EPGTimeline',          'Contenedor (vertical)', 'Solo en orientación vertical; muestra la grilla de programación debajo del player'],
        ['EPGPlayer',            'Contenedor (vertical)', 'Wrapper del player en vertical que incluye EPGTimeline como hijo'],
        ['Controles reproducción', 'CTA secundario', 'Play / Pause / Stop embebidos dentro del Player Tool Bar'],
    ],
    col_widths=[1.8, 1.5, 3.0]
)

# ════════════════════════════════════════════════════════════════════════════
# SECCIÓN 4 — Casos de Uso
# ════════════════════════════════════════════════════════════════════════════

heading('Sección 4 — Casos de Uso')

casos = [
    {
        'id': 'CU-01', 'nombre': 'Retroceder contenido en vivo',
        'actor': 'Usuario autenticado viendo stream en vivo',
        'pre': 'Player activo en punto en vivo; buffer disponible mayor a 0',
        'flujo': [
            'Usuario toca el thumb en el Progress Bar',
            'El sistema expande visualmente el thumb (estado drag activo)',
            'Usuario arrastra el thumb hacia la izquierda',
            'El player inicia reproducción desde la posición del thumb (scrubbing)',
            'El badge "En vivo" desaparece',
            'El botón "Retomar En Vivo" aparece',
            'Usuario suelta el thumb',
            'El player reproduce desde la posición seleccionada',
        ],
        'post': 'Player en modo diferido; badge "En vivo" oculto',
        'nota': 'El límite izquierdo del thumb es el inicio del buffer (máx N horas — ver DV-01). El usuario no puede retroceder más allá.'
    },
    {
        'id': 'CU-02', 'nombre': 'Retomar el punto en vivo desde modo diferido',
        'actor': 'Usuario en modo diferido',
        'pre': 'Usuario retrocedió el stream; badge "En vivo" oculto; botón "Retomar En Vivo" visible',
        'flujo': [
            'Usuario toca el botón "Retomar En Vivo", O',
            'Usuario arrastra el thumb hasta el extremo derecho del track',
            'El sistema hace snap automático al punto en vivo actual',
            'El player reanuda reproducción en tiempo real',
            'El badge "En vivo" reaparece',
            'El botón "Retomar En Vivo" desaparece',
            'El thumb se reposiciona en el live edge marker',
        ],
        'post': 'Player en punto en vivo; badge "En vivo" visible; modo diferido desactivado',
        'nota': None
    },
    {
        'id': 'CU-03', 'nombre': 'Pausar el contenido en vivo',
        'actor': 'Usuario autenticado viendo stream en vivo o en modo diferido',
        'pre': 'Player activo en reproducción',
        'flujo': [
            'Usuario toca el botón Pause en los controles',
            'El stream se pausa visualmente',
            'El backend continúa recibiendo y almacenando el buffer',
            'El thumb permanece fijo en la posición de pausa',
            'Usuario toca Play',
            'El player reanuda desde la posición de pausa (no desde el punto en vivo actual)',
        ],
        'post': 'Player en modo diferido desde la posición de pausa',
        'nota': 'Pausar en vivo automáticamente pone al usuario en modo diferido.'
    },
    {
        'id': 'CU-04', 'nombre': 'Navegar el timeline en orientación vertical con EPG',
        'actor': 'Usuario en orientación vertical con stream en vivo',
        'pre': 'Dispositivo en orientación portrait; stream en vivo activo; datos EPG disponibles',
        'flujo': [
            'El sistema renderiza EPGPlayer + EPGTimeline debajo del área de video',
            'EPGTimeline muestra la grilla de programación con el programa actual resaltado',
            'Usuario interactúa con el Live Timeline igual que en fullscreen (CU-01, CU-02, CU-03)',
            'EPGTimeline se actualiza reflejando la posición actual en la programación',
        ],
        'post': 'Usuario ve contexto de programación mientras controla el timeline',
        'nota': 'Si no hay datos EPG disponibles, EPGTimeline no se renderiza. El player en vertical funciona sin EPG.'
    },
    {
        'id': 'CU-05', 'nombre': 'Intento de retroceso sin buffer disponible',
        'actor': 'Usuario autenticado viendo stream en vivo',
        'pre': 'Player activo; buffer = 0 (stream recién iniciado o buffer no disponible)',
        'flujo': [
            'Usuario intenta arrastrar el thumb hacia la izquierda',
            'El sistema no permite el movimiento (thumb bloqueado)',
            'El Progress Bar indica visualmente que no hay buffer disponible',
        ],
        'post': 'Player permanece en punto en vivo; sin cambio de estado',
        'nota': 'Ver DV-02 para definición del estado visual del track sin buffer.'
    },
]

for cu in casos:
    heading(f"{cu['id']} — {cu['nombre']}", level=2)
    make_table(
        ['Campo', 'Descripción'],
        [
            ['Actor',        cu['actor']],
            ['Precondición', cu['pre']],
            ['Postcondición', cu['post']],
        ],
        col_widths=[1.6, 4.7]
    )
    para('Flujo principal:', bold=True, size=10.5, space_before=8, space_after=2)
    for i, paso in enumerate(cu['flujo'], 1):
        p = doc.add_paragraph(style='List Number')
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after  = Pt(1)
        run = p.add_run(paso)
        run.font.size  = Pt(10.5)
        run.font.name  = 'Arial'
        run.font.color.rgb = BLACK
    if cu['nota']:
        para(f'📌 Nota de producto: {cu["nota"]}', italic=True, size=9.5, color=MUTED, space_before=6)

# ════════════════════════════════════════════════════════════════════════════
# SECCIÓN 5 — Comportamiento y Reglas de Negocio
# ════════════════════════════════════════════════════════════════════════════

heading('Sección 5 — Comportamiento y Reglas de Negocio')

heading('5.1 Presentación', level=3)
for txt in [
    'El Live Timeline aparece únicamente cuando el contenido activo es un stream en vivo.',
    'En contenido VOD se usa el scrubber estándar — el Live Timeline no aplica.',
    'En fullscreen, el Player Tool Bar ocupa el ancho completo de la pantalla en la parte inferior.',
    'En vertical, el Player Tool Bar está contenido dentro del componente EPGPlayer.',
    'Los controles se ocultan automáticamente tras N segundos de inactividad (ver DV-03).',
]:
    bullet(txt)

heading('5.2 Acciones del usuario', level=3)
para('Puede:', bold=True, size=10.5, space_before=4, space_after=2)
for txt in [
    'Arrastrar el thumb hacia la izquierda (retroceder).',
    'Arrastrar el thumb hacia la derecha hasta el live edge.',
    'Tocar "Retomar En Vivo" para ir al punto en vivo con un toque.',
    'Pausar y reanudar desde cualquier posición dentro del buffer.',
]:
    bullet(txt)
para('No puede:', bold=True, size=10.5, space_before=4, space_after=2)
for txt in [
    'Arrastrar el thumb más allá del live edge marker (bloqueo físico).',
    'Acceder a contenido previo al inicio del buffer disponible.',
    'Guardar, descargar ni compartir el contenido del buffer.',
]:
    bullet(txt)

heading('5.3 Lógica condicional', level=3)
make_table(
    ['Condición', 'Comportamiento'],
    [
        ['Playback en live edge',          'Badge "En vivo" visible · Botón "Retomar En Vivo" oculto'],
        ['Playback detrás del live edge',  'Badge "En vivo" oculto · Botón "Retomar En Vivo" visible'],
        ['Thumb en drag',                  'Thumb expande visualmente · scrubbing activo'],
        ['Thumb arrastrado al extremo der.', 'Snap automático al live edge · activa modo en vivo'],
        ['Buffer = 0',                     'Thumb bloqueado en posición inicial · drag deshabilitado'],
        ['Pausa mientras en vivo',         'Al reanudar: modo diferido · badge oculto si hay gap'],
        ['EPG no disponible (vertical)',   'EPGTimeline no se renderiza · player funciona sin EPG'],
    ],
    col_widths=[2.5, 3.8]
)

heading('5.4 Comportamiento con conectividad', level=3)
make_table(
    ['Estado de red', 'Comportamiento esperado'],
    [
        ['Conexión estable',                   'Funcionamiento normal'],
        ['Pérdida de conexión durante retroceso', 'Player muestra buffering · thumb congelado · drag bloqueado'],
        ['Reconexión tras pérdida',            'Player retoma desde última posición o va al live edge (ver DV-04)'],
        ['Conexión intermitente',              'El buffer puede reducirse; el track refleja el buffer real disponible'],
    ],
    col_widths=[2.5, 3.8]
)

heading('5.5 Restricciones explícitas', level=3)
for txt in [
    'El thumb NO puede cruzar el live edge marker bajo ninguna circunstancia.',
    'El Live Timeline NO se muestra en contenido VOD.',
    'El botón "Retomar En Vivo" NO se muestra cuando el usuario ya está en el live edge.',
    'El EPGTimeline NO es obligatorio para que el Live Timeline funcione.',
    'El componente NO debe exponer la duración total del stream ni conteo hacia adelante.',
    'NO existe función de avance rápido (fast forward) en contenido en vivo.',
]:
    bullet(txt)

# ════════════════════════════════════════════════════════════════════════════
# SECCIÓN 6 — Modelo de Datos
# ════════════════════════════════════════════════════════════════════════════

heading('Sección 6 — Modelo de Datos')
make_table(
    ['Campo', 'Tipo', 'Descripción'],
    [
        ['is_live',                  'boolean',   'True si el playback está en el punto en vivo actual'],
        ['buffer_start',             'timestamp', 'Inicio del buffer disponible para retroceso'],
        ['buffer_end',               'timestamp', 'Punto en vivo actual (live edge)'],
        ['playback_position',        'timestamp', 'Posición actual del usuario dentro del buffer'],
        ['buffer_duration_seconds',  'integer',   'Duración total del buffer en segundos'],
        ['is_paused',                'boolean',   'True si el player está en estado pausado'],
        ['epg_available',            'boolean',   'True si hay datos EPG disponibles para orientación vertical'],
    ],
    col_widths=[2.0, 1.2, 3.1]
)
para('Reglas del modelo:', bold=True, size=10.5, space_before=8, space_after=2)
for txt in [
    'playback_position siempre debe estar dentro del rango [buffer_start, buffer_end].',
    'buffer_end se actualiza en tiempo real mientras el stream está activo.',
    'Cuando playback_position === buffer_end, is_live debe ser true.',
    'El sistema NO persiste la posición del buffer entre sesiones — al reabrir el player inicia en el live edge.',
]:
    bullet(txt)

# ════════════════════════════════════════════════════════════════════════════
# SECCIÓN 7 — Referencias Visuales
# ════════════════════════════════════════════════════════════════════════════

heading('Sección 7 — Referencias Visuales')
para('Figma (fuente de verdad visual):', bold=True, size=10.5, space_before=4, space_after=2)
para('https://www.figma.com/design/psxGSGtrt7wPGIXnvBizKH/-HND--Player-Mobile-READY-v2.2.0?node-id=5-30',
     size=9.5, color=RGBColor(0x3B, 0x82, 0xF6))
para('Archivo: -HND- Player | Mobile | READY v2.2.0  ·  Nodo 5:30  ·  Última revisión: 27/04/2026',
     italic=True, size=9.5, color=MUTED)
para('Componentes clave en Figma:', bold=True, size=10.5, space_before=8, space_after=2)
for txt in [
    'Player Tool Bar > Progress Bar > Thumb (ellipse)',
    'Badge "En vivo" — frame independiente con punto rojo',
    'EPGTimeline y EPGPlayer — solo en orientación vertical',
    '6 pantallas especificadas: 3 casos de uso × 2 orientaciones (Fullscreen + Vertical)',
]:
    bullet(txt)

para('Anotaciones de PM:', bold=True, size=10.5, space_before=8, space_after=2)
make_table(
    ['#', 'Anotación'],
    [
        ['1', 'Figma no especifica el estado visual del track cuando buffer = 0 — se debe diseñar el estado deshabilitado (ver DV-02).'],
        ['2', 'Figma no muestra el estado de reconexión tras pérdida de conexión (ver DV-04).'],
        ['3', 'Figma no define el timeout de ocultamiento de controles ni el gesto para volver a mostrarlos (ver DV-03).'],
        ['4', 'Figma no especifica el touch target mínimo del thumb para accesibilidad.'],
        ['5', 'El estado de pausa en vivo no tiene diseño explícito para el badge (ver DV-06).'],
    ],
    col_widths=[0.3, 5.9]
)

# ════════════════════════════════════════════════════════════════════════════
# SECCIÓN 8 — Dependencias
# ════════════════════════════════════════════════════════════════════════════

heading('Sección 8 — Dependencias')
make_table(
    ['Dependencia', 'Tipo', 'Descripción'],
    [
        ['DVR / Buffer API',         'API interna',      'Provee buffer_start, buffer_end y playback_position en tiempo real. Debe existir antes de que este componente pueda desarrollarse.'],
        ['Stream Player SDK',        'Módulo interno',   'SDK de reproducción que soporta seek dentro del buffer de live. Live Timeline es una capa UI sobre este SDK.'],
        ['EPG API',                  'API interna',      'Provee datos de programación para EPGTimeline en orientación vertical. Opcional — Live Timeline funciona sin ella.'],
        ['Player Tool Bar',          'Módulo interno',   'Contenedor padre del Live Timeline. Debe construirse antes que el scrubber interactivo.'],
        ['Sistema de orientación',   'Módulo interno',   'El componente tiene dos layouts (fullscreen / vertical) — depende del sistema que detecta y maneja la orientación.'],
        ['Buffer máximo',            'Decisión técnica', 'Engineering debe confirmar el tiempo máximo de retroceso soportado por la infraestructura (ver DV-01).'],
    ],
    col_widths=[1.8, 1.4, 3.1]
)

# ════════════════════════════════════════════════════════════════════════════
# SECCIÓN 9 — Criterios de Aceptación
# ════════════════════════════════════════════════════════════════════════════

heading('Sección 9 — Criterios de Aceptación')

criterios = [
    ('CA-01', 'Scrubber visible solo en contenido en vivo',
     'Player activo con contenido en vivo.',
     'El usuario accede al player.',
     ['El Live Timeline (Player Tool Bar con scrubber) es visible.',
      'Cuando el contenido es VOD, el Live Timeline NO aparece.']),
    ('CA-02', 'Badge "En vivo" refleja la posición del playback',
     'Player en vivo activo.',
     'playback_position === buffer_end.',
     ['El badge "En vivo" es visible.',
      'Cuando playback_position < buffer_end, el badge está oculto.']),
    ('CA-03', 'Botón "Retomar En Vivo" según el modo',
     'Player activo.',
     'El usuario está en modo diferido (playback_position < buffer_end).',
     ['El botón "Retomar En Vivo" es visible.',
      'Cuando el usuario está en el live edge, el botón está oculto.']),
    ('CA-04', 'Bloqueo del thumb en el live edge',
     'Usuario arrastrando el thumb hacia la derecha.',
     'El thumb alcanza el live edge marker.',
     ['El thumb no puede avanzar más allá del live edge bajo ninguna circunstancia.']),
    ('CA-05', 'Snap al live edge por drag',
     'Usuario en modo diferido arrastrando el thumb.',
     'El thumb es arrastrado hasta el extremo derecho del track.',
     ['El sistema hace snap automático al punto en vivo actual.',
      'El badge "En vivo" reaparece.',
      'El botón "Retomar En Vivo" desaparece.']),
    ('CA-06', 'Retomar en vivo por botón',
     'Usuario en modo diferido; botón "Retomar En Vivo" visible.',
     'El usuario toca "Retomar En Vivo".',
     ['El player salta al punto en vivo actual (no a la posición antes del retroceso).',
      'El badge "En vivo" reaparece.',
      'El botón "Retomar En Vivo" desaparece.']),
    ('CA-07', 'Thumb se expande durante drag',
     'Usuario tocando el thumb.',
     'El usuario inicia el gesto de drag.',
     ['El thumb aumenta su tamaño visualmente indicando estado activo.']),
    ('CA-08', 'Pausa pone al usuario en modo diferido',
     'Usuario en el live edge viendo en vivo.',
     'El usuario pausa y reanuda después de N segundos.',
     ['El player reanuda desde la posición de pausa (no desde el live edge).',
      'El badge "En vivo" está oculto porque hay un gap.']),
    ('CA-09', 'EPGTimeline solo en vertical con datos EPG',
     'Player activo.',
     'Dispositivo en orientación vertical Y datos EPG disponibles.',
     ['El EPGTimeline es visible debajo del player.',
      'Cuando EPG no está disponible, el player funciona sin EPGTimeline.']),
    ('CA-10', 'Buffer bloqueado sin contenido disponible',
     'Player en vivo con buffer = 0.',
     'El usuario intenta arrastrar el thumb hacia la izquierda.',
     ['El thumb no se mueve — drag deshabilitado hasta que haya buffer disponible.']),
]

for ca_id, nombre, dado, cuando, entonces_list in criterios:
    heading(f'{ca_id} — {nombre}', level=2)
    make_table(
        ['Campo', 'Descripción'],
        [
            ['Dado',   dado],
            ['Cuando', cuando],
        ],
        col_widths=[1.2, 5.1]
    )
    para('Entonces:', bold=True, size=10.5, space_before=4, space_after=2)
    for e in entonces_list:
        bullet(e)

# ════════════════════════════════════════════════════════════════════════════
# SECCIÓN 10 — Decisiones y Validaciones Pendientes
# ════════════════════════════════════════════════════════════════════════════

heading('Sección 10 — Decisiones y Validaciones Pendientes')
para('Estado del documento: DRAFT — 6 ítems abiertos. No sale a desarrollo hasta resolver '
     'DV-01 a DV-06 y pasar a estado Aprobado.', bold=True, size=10.5,
     color=RGBColor(0xEF, 0x44, 0x44), space_before=4)
make_table(
    ['ID', 'Hallazgo', 'Tipo', 'Owner', 'Estado'],
    [
        ['DV-01', '¿Cuál es el tiempo máximo de retroceso soportado por la infraestructura? El diseño sugiere 4 horas pero no está confirmado por Engineering.',
         'Decisión técnica', 'Engineering / Backend', '🔴 Abierto'],
        ['DV-02', 'No existe diseño para el estado del track cuando buffer = 0. ¿El thumb aparece deshabilitado, el track se ve vacío, aparece un mensaje?',
         'Decisión UX', 'UX Design', '🔴 Abierto'],
        ['DV-03', 'No está definido el timeout de ocultamiento de controles ni el gesto para volver a mostrarlos.',
         'Decisión UX', 'UX Design', '🔴 Abierto'],
        ['DV-04', '¿Qué pasa tras reconexión cuando el usuario estaba en modo diferido? ¿Retoma desde la última posición o salta al live edge?',
         'Decisión de producto', 'PM', '🔴 Abierto'],
        ['DV-05', 'El scrubber muestra etiquetas de tiempo — ¿es tiempo relativo (ej: -1:23:00) o tiempo absoluto (ej: 14:32)?',
         'Decisión UX', 'UX Design', '🔴 Abierto'],
        ['DV-06', '¿El badge "En vivo" desaparece inmediatamente al pausar o tiene un estado transitorio antes de confirmar el gap?',
         'Decisión UX', 'UX Design', '🔴 Abierto'],
    ],
    col_widths=[0.55, 2.8, 1.35, 1.3, 0.85]
)

# ════════════════════════════════════════════════════════════════════════════
# PIE DE PÁGINA
# ════════════════════════════════════════════════════════════════════════════

doc.add_paragraph()
divider()
para('DITU 2.0 — Caracol Televisión  ·  Documento generado automáticamente desde DITU Product Hub',
     size=8.5, color=MUTED, align=WD_ALIGN_PARAGRAPH.CENTER)

# ── Guardar ───────────────────────────────────────────────────────────────────
output = '/Users/nbmanriq/Downloads/AgentSpec_LiveTimeline_PlayerLive_v1.0.docx'
doc.save(output)
print(f'✓ Documento guardado en: {output}')
