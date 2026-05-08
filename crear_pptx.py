# -*- coding: utf-8 -*-
"""
Genera presentacion PPTX del Avance 1 - Proyecto de Titulo UBB
Sistema Integral de Gestion y Optimizacion de Espacios Fisicos
Departamento de Artes, Cultura y Comunicacion - DDE
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# ─── Colores ─────────────────────────────────────────
UBB_BLUE   = RGBColor(0x00, 0x3B, 0x5C)
UBB_DARK   = RGBColor(0x00, 0x22, 0x38)
ACCENT     = RGBColor(0x00, 0x7A, 0x87)
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_BG   = RGBColor(0xF0, 0xF4, 0xF8)
BLACK      = RGBColor(0x00, 0x00, 0x00)
GRAY       = RGBColor(0x66, 0x66, 0x66)
LIGHT_GRAY = RGBColor(0xCC, 0xCC, 0xCC)
GREEN      = RGBColor(0x2E, 0x7D, 0x32)
RED        = RGBColor(0xC6, 0x28, 0x28)

W = Inches(13.333)  # 16:9
H = Inches(7.5)

prs = Presentation()
prs.slide_width  = W
prs.slide_height = H

# ─── Helpers ─────────────────────────────────────────
def add_blank_slide():
    layout = prs.slide_layouts[6]  # blank
    return prs.slides.add_slide(layout)

def add_bg(slide, color=WHITE):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_rect(slide, left, top, width, height, color, border=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    if border:
        shape.line.color.rgb = border
        shape.line.width = Pt(1)
    else:
        shape.line.fill.background()
    return shape

def add_textbox(slide, left, top, width, height, text, font_size=18, color=BLACK,
                bold=False, alignment=PP_ALIGN.LEFT, font_name='Calibri', anchor=MSO_ANCHOR.TOP):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    txBox.word_wrap = True
    tf = txBox.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    return txBox

def add_bullet_frame(slide, left, top, width, height, items, font_size=14, color=BLACK,
                     bold_first=False, spacing=Pt(6)):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    txBox.word_wrap = True
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = item
        p.font.size = Pt(font_size)
        p.font.color.rgb = color
        p.font.name = 'Calibri'
        p.space_after = spacing
        p.level = 0
        p.bullet = True
        if bold_first and i == 0:
            p.font.bold = True
    return txBox

def add_title_bar(slide, text, subtitle=None):
    """Barra azul superior con titulo"""
    add_rect(slide, Inches(0), Inches(0), W, Inches(1.1), UBB_BLUE)
    add_textbox(slide, Inches(0.7), Inches(0.15), Inches(11), Inches(0.5),
                text, font_size=28, color=WHITE, bold=True)
    if subtitle:
        add_textbox(slide, Inches(0.7), Inches(0.6), Inches(11), Inches(0.35),
                    subtitle, font_size=14, color=RGBColor(0xBB, 0xCC, 0xDD))
    # Thin accent line
    add_rect(slide, Inches(0), Inches(1.1), W, Inches(0.04), ACCENT)

def add_footer(slide, num):
    add_textbox(slide, Inches(0.5), Inches(7.0), Inches(2), Inches(0.3),
                f'Avance 1 — Proyecto de Titulo', font_size=9, color=GRAY)
    add_textbox(slide, Inches(11.5), Inches(7.0), Inches(1.5), Inches(0.3),
                str(num), font_size=9, color=GRAY, alignment=PP_ALIGN.RIGHT)

def add_table(slide, left, top, width, height, rows, data, col_widths=None, header_color=UBB_BLUE):
    """data = list of lists"""
    table_shape = slide.shapes.add_table(len(data), len(data[0]), left, top, width, height)
    table = table_shape.table
    if col_widths:
        for i, w in enumerate(col_widths):
            table.columns[i].width = w
    for r, row_data in enumerate(data):
        for c, cell_text in enumerate(row_data):
            cell = table.cell(r, c)
            cell.text = str(cell_text)
            for paragraph in cell.text_frame.paragraphs:
                paragraph.font.size = Pt(11)
                paragraph.font.name = 'Calibri'
                if r == 0:
                    paragraph.font.bold = True
                    paragraph.font.color.rgb = WHITE
                    paragraph.alignment = PP_ALIGN.CENTER
                else:
                    paragraph.font.color.rgb = BLACK
                    paragraph.alignment = PP_ALIGN.CENTER
            if r == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = header_color
            elif r % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = LIGHT_BG
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = WHITE
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    return table_shape

# ═══════════════════════════════════════════════════════
# SLIDE 1: PORTADA
# ═══════════════════════════════════════════════════════
slide = add_blank_slide()
add_bg(slide, UBB_BLUE)
add_textbox(slide, Inches(1), Inches(1.0), Inches(11), Inches(0.6),
            'UNIVERSIDAD DEL BIO-BIO', font_size=16, color=RGBColor(0xAA, 0xCC, 0xDD),
            bold=True, alignment=PP_ALIGN.CENTER)
add_textbox(slide, Inches(1), Inches(1.5), Inches(11), Inches(0.5),
            'Facultad de Ciencias Empresariales — Ingenieria Civil en Informatica',
            font_size=12, color=RGBColor(0x99, 0xBB, 0xCC), alignment=PP_ALIGN.CENTER)
add_rect(slide, Inches(4), Inches(2.3), Inches(5), Inches(0.03), ACCENT)
add_textbox(slide, Inches(0.8), Inches(2.6), Inches(11.5), Inches(1.2),
            'Sistema Integral de Gestion y Optimizacion\nde Espacios Fisicos para el Departamento\nde Artes, Cultura y Comunicacion UBB',
            font_size=34, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)

add_textbox(slide, Inches(1), Inches(4.2), Inches(11), Inches(0.5),
            'Avance 1 — Proyecto de Titulacion', font_size=22, color=ACCENT,
            bold=True, alignment=PP_ALIGN.CENTER)
add_textbox(slide, Inches(1), Inches(5.0), Inches(11), Inches(0.5),
            'Carlos Cadiz Zapata  •  Juan Pablo Villagra Munoz',
            font_size=16, color=WHITE, alignment=PP_ALIGN.CENTER)
add_textbox(slide, Inches(1), Inches(5.5), Inches(11), Inches(0.5),
            'Profesor Guia: Luis Cabrera Crot', font_size=14, color=RGBColor(0x99, 0xBB, 0xCC),
            alignment=PP_ALIGN.CENTER)
add_textbox(slide, Inches(1), Inches(6.3), Inches(11), Inches(0.4),
            '07 de Mayo de 2026', font_size=12, color=GRAY, alignment=PP_ALIGN.CENTER)

# ═══════════════════════════════════════════════════════
# SLIDE 2: INDICE
# ═══════════════════════════════════════════════════════
slide = add_blank_slide()
add_bg(slide, WHITE)
add_title_bar(slide, 'Contenidos del Avance 1')
add_footer(slide, 2)

temas = [
    '1. Introduccion — Contexto, Proceso Actual, Problematica, Propuesta, Objetivos',
    '2. Proyecto — Objetivos del Software, Metodologia, Estandares, Stack Tecnologico',
    '3. Especificacion de Requerimientos — Limites, Usuarios, RF, RNF, Interfaces',
    '4. Factibilidad — Viabilidad Tecnica, Operativa y Economica (VAN)',
]
add_bullet_frame(slide, Inches(1.5), Inches(1.8), Inches(10), Inches(4.5),
                 temas, font_size=18, color=BLACK, spacing=Pt(16))

# ═══════════════════════════════════════════════════════
# SLIDE 3: CAP 1 - CONTEXTO INSTITUCIONAL
# ═══════════════════════════════════════════════════════
slide = add_blank_slide()
add_bg(slide, WHITE)
add_title_bar(slide, 'Capitulo 1 | Introduccion', 'Contexto Institucional y Area de Estudio')
add_footer(slide, 3)

items = [
    'Universidad del Bio-Bio (UBB): entidad estatal y publica de educacion superior, con sedes en Biobio y Nuble.',
    'Direccion de Desarrollo Estudiantil (DDE): promueve el desarrollo integral de los estudiantes.',
    'Departamento de Artes, Cultura y Comunicacion: administra salas especializadas (ensayo, grabacion, expresion corporal, multitareas).',
    'Mision del Depto.: fomentar actividades artisticas, culturales y formativas para la comunidad universitaria.',
    'La correcta gestion de estos espacios es fundamental para asegurar su disponibilidad y uso equitativo.',
]
add_bullet_frame(slide, Inches(0.7), Inches(1.6), Inches(11.5), Inches(5),
                 items, font_size=16, color=BLACK, spacing=Pt(12))

# ── Resaltado ──
add_rect(slide, Inches(0.7), Inches(5.8), Inches(11.5), Inches(0.9), RGBColor(0xE8, 0xF0, 0xF8))
add_textbox(slide, Inches(1.0), Inches(5.9), Inches(11), Inches(0.7),
            'El proyecto se desarrolla dentro del Depto. de Artes, Cultura y Comunicacion de la DDE-UBB.\nEl area actualmente gestiona las reservas de forma manual y presencial.',
            font_size=14, color=UBB_DARK, bold=True)

# ═══════════════════════════════════════════════════════
# SLIDE 4: CAP 1 - PROCESO ACTUAL
# ═══════════════════════════════════════════════════════
slide = add_blank_slide()
add_bg(slide, WHITE)
add_title_bar(slide, 'Capitulo 1 | Proceso Actual de Reservas', 'Los 7 pasos del flujo manual/presencial')
add_footer(slide, 4)

pasos = [
    '1. Solicitud de reserva: el usuario acude presencialmente a la oficina de la encargada.',
    '2. Registro de la solicitud: la encargada registra manualmente y luego ingresa en Google Calendar.',
    '3. Verificacion de disponibilidad: revision manual del calendario por parte de la encargada.',
    '4. Confirmacion: si hay cupo → reserva confirmada. Si no → se solicita modificar.',
    '5. Modificacion o cancelacion: requiere nueva visita presencial del solicitante.',
    '6. Uso de la sala: sin mecanismo automatizado de control ni seguimiento.',
    '7. Registro historico: no existe un sistema centralizado de historial de reservas.',
]
add_bullet_frame(slide, Inches(0.5), Inches(1.5), Inches(12), Inches(5.2),
                 pasos, font_size=15, color=BLACK, spacing=Pt(8))

# Actores
add_rect(slide, Inches(0.5), Inches(6.2), Inches(12), Inches(0.6), RGBColor(0xFD, 0xF0, 0xE0))
add_textbox(slide, Inches(0.8), Inches(6.25), Inches(11.5), Inches(0.5),
            'Actores: Solicitante (Estudiante/Docente) → Encargada de Salas → Encargado del Departamento',
            font_size=14, color=RGBColor(0x8B, 0x45, 0x13), bold=True)

# ═══════════════════════════════════════════════════════
# SLIDE 5: CAP 1 - PROBLEMATICA
# ═══════════════════════════════════════════════════════
slide = add_blank_slide()
add_bg(slide, WHITE)
add_title_bar(slide, 'Capitulo 1 | Problematica Identificada', 'Tres ejes criticos que motivan el proyecto')
add_footer(slide, 5)

# 3 columnas
problemas = [
    ('Ineficiencia\nOperativa', RED,
     ['Proceso manual y presencial',
      'Dependencia total del personal administrativo',
      'Consume tiempo innecesario',
      'Propenso a errores de registro',
      'Google Calendar como unica ayuda parcial']),
    ('Falta de\nControl', RGBColor(0xE6, 0x7E, 0x00),
     ['Concentracion de espacios por ciertos grupos',
      'Uso de multiples RUT para acaparar salas',
      'Sin validaciones de frecuencia o cantidad de reservas',
      'Distribucion inequitativa de recursos',
      'Sin limites por usuario']),
    ('Sin Monitoreo\nni Trazabilidad', UBB_BLUE,
     ['Sin visibilidad en tiempo real de disponibilidad',
      'Sin historial de registros',
      'Imposibilidad de generar reportes',
      'Dificulta la toma de decisiones',
      'Sin auditoria de uso de espacios']),
]

for i, (titulo, color, bullets) in enumerate(problemas):
    x = Inches(0.5 + i * 4.2)
    add_rect(slide, x, Inches(1.5), Inches(3.9), Inches(0.7), color)
    add_textbox(slide, x + Inches(0.2), Inches(1.55), Inches(3.5), Inches(0.6),
                titulo, font_size=20, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER,
                anchor=MSO_ANCHOR.MIDDLE)
    add_bullet_frame(slide, x + Inches(0.1), Inches(2.5), Inches(3.7), Inches(4.2),
                     bullets, font_size=13, color=BLACK, spacing=Pt(8))

# ═══════════════════════════════════════════════════════
# SLIDE 6: CAP 1 - PROPUESTA
# ═══════════════════════════════════════════════════════
slide = add_blank_slide()
add_bg(slide, WHITE)
add_title_bar(slide, 'Capitulo 1 | Propuesta de Solucion', 'Sistema Integral de Gestion de Reservas de Salas')
add_footer(slide, 6)

items = [
    'Aplicacion web centralizada para la gestion de reservas de salas del Departamento.',
    'Visualizacion en tiempo real de la disponibilidad de espacios.',
    'Gestion remota de solicitudes: elimina la necesidad de tramites presenciales.',
    'Autenticacion basada en credenciales institucionales UBB (@alumnos.ubiobio.cl / @ubiobio.cl).',
    'Despliegue sobre infraestructura de hosting de la DDE.',
    'Flujo de validacion hibrido:',
    '    - Solicitudes regulares: aprobacion automatica inmediata.',
    '    - Solicitudes excepcionales (eventos masivos, fuera de horario): derivadas a revision del Encargado.',
    'Integracion con Google Calendar corporativo para sincronizacion automatica de reservas aprobadas.',
    'Controles de equidad: limite de 2 reservas semanales por estudiante, deteccion de acaparamiento.',
    'Implementacion en entorno de produccion real, no solo prototipo.',
    'Generacion de reportes y estadisticas de uso historico.',
]
add_bullet_frame(slide, Inches(0.5), Inches(1.5), Inches(12), Inches(5.2),
                 items, font_size=14, color=BLACK, spacing=Pt(6))

# ═══════════════════════════════════════════════════════
# SLIDE 7: CAP 1 - OBJETIVOS
# ═══════════════════════════════════════════════════════
slide = add_blank_slide()
add_bg(slide, WHITE)
add_title_bar(slide, 'Capitulo 1 | Objetivos del Proyecto')
add_footer(slide, 7)

add_textbox(slide, Inches(0.5), Inches(1.5), Inches(12), Inches(0.5),
            'OBJETIVO GENERAL', font_size=20, color=UBB_BLUE, bold=True)

add_rect(slide, Inches(0.5), Inches(2.0), Inches(12), Inches(0.65), RGBColor(0xE8, 0xF0, 0xF8))
add_textbox(slide, Inches(0.8), Inches(2.05), Inches(11.4), Inches(0.55),
            'Desarrollar un sistema de informacion web para la gestion de reservas de salas del Departamento de Artes,\nCultura y Comunicacion UBB, que optimice la asignacion de espacios, mejore la eficiencia operativa y garantice una distribucion equitativa.',
            font_size=14, color=UBB_DARK)

add_textbox(slide, Inches(0.5), Inches(3.1), Inches(12), Inches(0.5),
            'OBJETIVOS ESPECIFICOS', font_size=18, color=ACCENT, bold=True)

oes = [
    'OE1: Analizar el proceso actual de gestion de reservas e identificar deficiencias.',
    'OE2: Investigar soluciones existentes y evaluar sus caracteristicas.',
    'OE3: Definir requerimientos funcionales y no funcionales del sistema.',
    'OE4: Disenar la solucion: estructura, modelo de datos e interfaces.',
    'OE5: Desarrollar el sistema con validacion automatica, control de uso y gestion de solicitudes.',
    'OE6: Implementar mecanismos de control de acceso (limites por usuario, deteccion de uso indebido).',
    'OE7: Evaluar el sistema en el entorno de produccion institucional (DDE).',
]
add_bullet_frame(slide, Inches(0.5), Inches(3.7), Inches(12), Inches(3.0),
                 oes, font_size=14, color=BLACK, spacing=Pt(8))

# ═══════════════════════════════════════════════════════
# SLIDE 8: CAP 2 - OBJETIVOS DEL SOFTWARE
# ═══════════════════════════════════════════════════════
slide = add_blank_slide()
add_bg(slide, WHITE)
add_title_bar(slide, 'Capitulo 2 | Proyecto', 'Objetivos del Software y Metodologia')
add_footer(slide, 8)

add_textbox(slide, Inches(0.5), Inches(1.5), Inches(6), Inches(0.4),
            'Objetivos Especificos del Software', font_size=18, color=UBB_BLUE, bold=True)

sw_objs = [
    'SO1: Autenticacion institucional UBB',
    'SO2: Gestion del ciclo de vida de reservas (CRUD)',
    'SO3: Validacion automatica de solicitudes',
    'SO4: Derivacion a revision administrativa de excepciones',
    'SO5: Sincronizacion con Google Calendar',
    'SO6: Prevencion de uso indebido (acaparamiento)',
    'SO7: Generacion de reportes historicos',
]
add_bullet_frame(slide, Inches(0.5), Inches(2.0), Inches(6), Inches(4.5),
                 sw_objs, font_size=14, color=BLACK, spacing=Pt(10))

add_textbox(slide, Inches(7.0), Inches(1.5), Inches(5.5), Inches(0.4),
            'Metodologia de Desarrollo', font_size=18, color=UBB_BLUE, bold=True)

met_items = [
    'Iterativa e incremental',
    'Desarrollo en ciclos sucesivos con incrementos funcionales',
    'Validacion temprana con usuarios reales (encargada, Depto.)',
    'Cada iteracion: analisis, diseno, implementacion y pruebas',
    'Mitiga riesgos de cambios tardios',
    'Convergencia progresiva hacia la solucion',
]
add_bullet_frame(slide, Inches(7.0), Inches(2.0), Inches(5.5), Inches(3.5),
                 met_items, font_size=13, color=BLACK, spacing=Pt(8))

# Estandares
add_rect(slide, Inches(7.0), Inches(5.5), Inches(5.5), Inches(1.0), RGBColor(0xE8, 0xF0, 0xF8))
add_textbox(slide, Inches(7.2), Inches(5.6), Inches(5.2), Inches(0.8),
            'Estandares: IEEE Std 830-1998 (SRS)\nIEEE Std 829-1998 (Pruebas)\nNotaciones: BPMN, UML 2.0, MER',
            font_size=13, color=UBB_DARK)

# ═══════════════════════════════════════════════════════
# SLIDE 9: CAP 2 - STACK TECNOLOGICO
# ═══════════════════════════════════════════════════════
slide = add_blank_slide()
add_bg(slide, WHITE)
add_title_bar(slide, 'Capitulo 2 | Stack Tecnologico PERN', 'PostgreSQL • Express • React • Node.js + TypeScript')
add_footer(slide, 9)

stack_data = [
    ['Tecnologia', 'Categoria', 'Rol en el sistema'],
    ['PostgreSQL', 'Base de datos', 'Persistencia, integridad referencial, reglas de negocio'],
    ['Node.js', 'Entorno backend', 'Ejecucion asincrona, perfil I/O bound'],
    ['Express.js', 'Framework web', 'Pipeline de middlewares, ruteo HTTP'],
    ['React', 'Libreria frontend', 'Interfaz de usuario por componentes, renderizado declarativo'],
    ['TypeScript', 'Lenguaje', 'Tipado estatico en frontend y backend'],
    ['Sequelize', 'ORM', 'Mapeo objeto-relacional, migraciones versionadas'],
    ['Tailwind CSS', 'Estilos', 'Sistema de diseno utility-first'],
    ['JWT + Bcrypt', 'Autenticacion', 'Sesiones sin estado, cifrado de contrasenas'],
    ['Google Calendar API', 'Integracion', 'Sincronizacion automatica de reservas'],
    ['Git + GitHub + Vite', 'Herramientas', 'Control de versiones, build tool'],
]

add_table(slide, Inches(0.5), Inches(1.5), Inches(12.3), Inches(5.5),
          len(stack_data), stack_data,
          col_widths=[Inches(2.2), Inches(2.2), Inches(7.9)])

# ═══════════════════════════════════════════════════════
# SLIDE 10: CAP 3 - LIMITES Y RESTRICCIONES
# ═══════════════════════════════════════════════════════
slide = add_blank_slide()
add_bg(slide, WHITE)
add_title_bar(slide, 'Capitulo 3 | Requerimientos', 'Limites del Proyecto y Restricciones Tecnicas')
add_footer(slide, 10)

add_textbox(slide, Inches(0.5), Inches(1.5), Inches(6), Inches(0.4),
            'Fuera del alcance', font_size=18, color=RED, bold=True)

limites = [
    'No gestiona reservas de otras unidades de la UBB',
    'No procesa pagos ni transacciones economicas',
    'No se integra con sistemas academicos centrales',
    'No gestiona inventario ni mantenimiento de equipamiento',
    'No permite registro autonomo de usuarios externos',
    'No incluye apps nativas moviles (solo web responsive)',
    'Solo sincroniza con Google Calendar (no Outlook, etc.)',
]
add_bullet_frame(slide, Inches(0.5), Inches(2.0), Inches(5.8), Inches(4.5),
                 limites, font_size=12, color=BLACK, spacing=Pt(6))

add_textbox(slide, Inches(7.0), Inches(1.5), Inches(5.5), Inches(0.4),
            'Restricciones Tecnicas', font_size=18, color=UBB_BLUE, bold=True)

restricciones = [
    'Despliegue exclusivo en hosting DDE',
    'Stack: PostgreSQL, Express, React, Node.js + TypeScript',
    'Autenticacion: correo UBB + JWT + Bcrypt',
    'Sincronizacion via Google Calendar API oficial',
    'Navegadores: Chrome, Firefox, Edge, Safari',
    'Seguridad: HTTPS (TLS 1.2+), cifrado de contrasenas',
]
add_bullet_frame(slide, Inches(7.0), Inches(2.0), Inches(5.5), Inches(4.5),
                 restricciones, font_size=12, color=BLACK, spacing=Pt(8))

# ═══════════════════════════════════════════════════════
# SLIDE 11: CAP 3 - USUARIOS
# ═══════════════════════════════════════════════════════
slide = add_blank_slide()
add_bg(slide, WHITE)
add_title_bar(slide, 'Capitulo 3 | Usuarios del Sistema', '5 roles identificados')
add_footer(slide, 11)

users_data = [
    ['Rol', 'Perfil', 'Funciones principales'],
    ['Estudiante', 'Solicitante', 'Consultar disponibilidad, reservar (max 2/sem), modificar, cancelar'],
    ['Docente', 'Solicitante', 'Mismas funciones que estudiante; sus reservas no descuentan cupo semanal'],
    ['Encargada de Salas', 'Administrativa', 'Visualizar estado global, gestionar solicitudes en revision, administrar catalogo'],
    ['Encargado del Depto.', 'Validador', 'Aprobar o rechazar solicitudes excepcionales (eventos masivos, fuera de horario)'],
    ['Administrador', 'Tecnico', 'Configuracion global, parametros de validacion, roles, auditoria (TI-DDE)'],
]

add_table(slide, Inches(0.5), Inches(1.6), Inches(12.3), Inches(3.5),
          len(users_data), users_data,
          col_widths=[Inches(2.2), Inches(2.0), Inches(8.1)])

add_textbox(slide, Inches(0.5), Inches(5.5), Inches(12), Inches(1.0),
            'Todos los usuarios acceden mediante autenticacion con correo institucional UBB.\nLas sesiones se gestionan con identificadores temporales (JWT) y sin almacenar estado en el servidor.',
            font_size=14, color=GRAY)

# ═══════════════════════════════════════════════════════
# SLIDE 12: CAP 3 - REQUERIMIENTOS FUNCIONALES
# ═══════════════════════════════════════════════════════
slide = add_blank_slide()
add_bg(slide, WHITE)
add_title_bar(slide, 'Capitulo 3 | Requerimientos Funcionales (17 RF)', 'Agrupados por modulo')
add_footer(slide, 12)

rf_groups = [
    ('Autenticacion', '(RF_01, RF_02)', [
        'Registro y autenticacion con correo UBB',
        'Cierre de sesion e invalidacion de token',
    ]),
    ('Gestion de Reservas', '(RF_03, RF_04, RF_11)', [
        'Visualizacion en tiempo real de disponibilidad',
        'Registro de solicitud de reserva (sala, fecha, horario, motivo)',
        'Modificacion y cancelacion (hasta 24h antes)',
    ]),
    ('Validacion', '(RF_05, RF_06, RF_07)', [
        'Deteccion automatica de colisiones horarias',
        'Limite de 2 reservas semanales por estudiante (RUT)',
        'Registro de RUT de participantes para prevenir acaparamiento',
    ]),
    ('Aprobacion', '(RF_08, RF_09, RF_10)', [
        'Aprobacion automatica de solicitudes regulares',
        'Derivacion a revision de solicitudes excepcionales',
        'Aprobar/rechazar por el Encargado del Departamento',
    ]),
    ('Integracion', '(RF_12, RF_17)', [
        'Sincronizacion automatica con Google Calendar',
        'Notificaciones por correo institucional UBB',
    ]),
    ('Administracion', '(RF_13, RF_14, RF_15, RF_16)', [
        'Gestion del catalogo de salas (CRUD)',
        'Configuracion de parametros de validacion',
        'Historial completo de reservas (trazabilidad)',
        'Generacion de reportes exportables (XLS, PDF)',
    ]),
]

y = Inches(1.5)
for grupo, ids, bullets in rf_groups:
    add_textbox(slide, Inches(0.5), y, Inches(4), Inches(0.3),
                f'{grupo} {ids}', font_size=14, color=UBB_BLUE, bold=True)
    add_bullet_frame(slide, Inches(0.7), y + Inches(0.3), Inches(12), Inches(0.5),
                     bullets, font_size=11, color=BLACK, spacing=Pt(2))
    y += Inches(0.85)

# ═══════════════════════════════════════════════════════
# SLIDE 13: CAP 3 - REQUERIMIENTOS NO FUNCIONALES
# ═══════════════════════════════════════════════════════
slide = add_blank_slide()
add_bg(slide, WHITE)
add_title_bar(slide, 'Capitulo 3 | Requerimientos No Funcionales (12 RNF)', 'Calidad del sistema')
add_footer(slide, 13)

rnf_data = [
    ['Categoria', 'Requerimientos'],
    ['Usabilidad',
     'Interfaz responsive (escritorio y movil)\nMensajes de retroalimentacion claros en espanol'],
    ['Rendimiento',
     'Respuesta ≤ 2 segundos en consultas de disponibilidad\nSoporte de 20-50 usuarios simultaneos'],
    ['Seguridad',
     'HTTPS (TLS 1.2+) para toda comunicacion\nContrasenas protegidas con Bcrypt\nSesiones con JWT y tiempo de expiracion\nBitacora de auditoria de acciones administrativas'],
    ['Disponibilidad',
     'Operativo L-V 8:00-22:00 hrs\nMantenimientos programados fuera de horario'],
    ['Mantenibilidad',
     'Arquitectura por capas (controladores, servicios, repositorios)\nVerificacion de tipos en desarrollo (TypeScript)\nMigraciones versionadas de base de datos'],
    ['Compatibilidad',
     'Chrome, Firefox, Edge, Safari (versiones recientes)\nInterfaz en espanol'],
]

add_table(slide, Inches(0.3), Inches(1.5), Inches(12.7), Inches(5.2),
          len(rnf_data), rnf_data,
          col_widths=[Inches(2.2), Inches(10.5)])

# ═══════════════════════════════════════════════════════
# SLIDE 14: CAP 4 - FACTIBILIDAD TECNICA
# ═══════════════════════════════════════════════════════
slide = add_blank_slide()
add_bg(slide, WHITE)
add_title_bar(slide, 'Capitulo 4 | Factibilidad Tecnica', 'Recursos humanos, software y hardware')
add_footer(slide, 14)

add_textbox(slide, Inches(0.5), Inches(1.5), Inches(6), Inches(0.4),
            'Recursos Humanos', font_size=18, color=UBB_BLUE, bold=True)
rh = [
    '2 estudiantes de Ingenieria Civil en Informatica UBB',
    'Experiencia previa en stack PERN + TypeScript',
    'Profesor guia del Depto. de Sistemas de Informacion',
    'Competencias tecnicas suficientes para el stack definido',
]
add_bullet_frame(slide, Inches(0.5), Inches(2.0), Inches(5.5), Inches(2.5),
                 rh, font_size=14, color=BLACK, spacing=Pt(8))

add_textbox(slide, Inches(7.0), Inches(1.5), Inches(5.5), Inches(0.4),
            'Software y Hardware', font_size=18, color=UBB_BLUE, bold=True)
shw = [
    '100% herramientas open-source (costo $0)',
    'Comunidades activas y abundante documentacion',
    'Equipos personales: i5/Ryzen 5, 8-16 GB RAM, SSD',
    'Servidor DDE: Ubuntu Server, 4 GB RAM, 20 GB SSD',
    'Subdominio institucional ubiobio.cl + TLS',
]
add_bullet_frame(slide, Inches(7.0), Inches(2.0), Inches(5.5), Inches(2.5),
                 shw, font_size=14, color=BLACK, spacing=Pt(8))

add_rect(slide, Inches(0.5), Inches(5.0), Inches(12), Inches(1.0), RGBColor(0xE8, 0xF5, 0xE9))
add_textbox(slide, Inches(0.8), Inches(5.1), Inches(11.4), Inches(0.8),
            'CONCLUSION: Proyecto TECNICAMENTE FACTIBLE.\nStack open-source, hardware disponible, equipo con competencias necesarias y respaldo institucional.',
            font_size=16, color=GREEN, bold=True)

# ═══════════════════════════════════════════════════════
# SLIDE 15: CAP 4 - FACTIBILIDAD OPERATIVA
# ═══════════════════════════════════════════════════════
slide = add_blank_slide()
add_bg(slide, WHITE)
add_title_bar(slide, 'Capitulo 4 | Factibilidad Operativa', 'Disposicion del cliente y usuarios')
add_footer(slide, 15)

# Cliente
add_textbox(slide, Inches(0.5), Inches(1.5), Inches(5.5), Inches(0.4),
            'Perspectiva del Cliente', font_size=18, color=UBB_BLUE, bold=True)

cliente = [
    'El Depto. de Artes, Cultura y Comunicacion reconoce la necesidad operativa.',
    'Colaboracion activa: entrega de informacion de procesos actuales.',
    'Compromiso de proveer infraestructura de hosting (DDE).',
    'Respaldo institucional explicito para la implementacion.',
]
add_bullet_frame(slide, Inches(0.5), Inches(2.0), Inches(5.5), Inches(3.0),
                 cliente, font_size=14, color=BLACK, spacing=Pt(10))

# Usuarios
add_textbox(slide, Inches(7.0), Inches(1.5), Inches(5.5), Inches(0.4),
            'Perspectiva de los Usuarios', font_size=18, color=UBB_BLUE, bold=True)

usuarios = [
    'Comunidad universitaria habituada a herramientas digitales.',
    'Uso frecuente de correo institucional, intranet, Google Calendar.',
    'Competencias minimas para app web responsive.',
    'No se requieren capacitaciones extensas.',
    'Canal directo de retroalimentacion con la encargada de salas.',
]
add_bullet_frame(slide, Inches(7.0), Inches(2.0), Inches(5.5), Inches(3.0),
                 usuarios, font_size=14, color=BLACK, spacing=Pt(10))

add_rect(slide, Inches(0.5), Inches(5.5), Inches(12), Inches(1.0), RGBColor(0xE8, 0xF5, 0xE9))
add_textbox(slide, Inches(0.8), Inches(5.6), Inches(11.4), Inches(0.8),
            'CONCLUSION: Proyecto OPERATIVAMENTE FACTIBLE.\nRespaldo institucional, usuarios con competencias digitales y canal de retroalimentacion activo.',
            font_size=16, color=GREEN, bold=True)

# ═══════════════════════════════════════════════════════
# SLIDE 16: CAP 4 - FACTIBILIDAD ECONOMICA (FLUJO)
# ═══════════════════════════════════════════════════════
slide = add_blank_slide()
add_bg(slide, WHITE)
add_title_bar(slide, 'Capitulo 4 | Factibilidad Economica', 'Flujo de Caja Proyectado a 5 Anos')
add_footer(slide, 16)

add_textbox(slide, Inches(0.5), Inches(1.4), Inches(12), Inches(0.6),
            'Ahorro anual = $1.215.161 x 12 x (5/44) = $1.657.038 CLP/ano  (5 h/sem liberadas de la encargada, jornada 44 h)',
            font_size=14, color=GRAY)

flujo_data = [
    ['Concepto', 'Ano 0', 'Ano 1', 'Ano 2', 'Ano 3', 'Ano 4', 'Ano 5'],
    ['(+) Ahorro horas admin.', '0', '$1.657.038', '$1.657.038', '$1.657.038', '$1.657.038', '$1.657.038'],
    ['Total Ingresos', '0', '$1.657.038', '$1.657.038', '$1.657.038', '$1.657.038', '$1.657.038'],
    ['(-) Desarrollo (RRHH)', '$10.800.000', '0', '0', '0', '0', '0'],
    ['(-) Hosting / Licencias', '0', '$0', '$0', '$0', '$0', '$0'],
    ['(-) Soporte y mant.', '0', '$0', '$0', '$0', '$0', '$0'],
    ['Total Costos', '$10.800.000', '$0', '$0', '$0', '$0', '$0'],
    ['Flujo Neto Ft', '-$10.800.000', '$1.657.038', '$1.657.038', '$1.657.038', '$1.657.038', '$1.657.038'],
]

add_table(slide, Inches(0.3), Inches(2.2), Inches(12.7), Inches(4.0),
          len(flujo_data), flujo_data,
          col_widths=[Inches(2.8), Inches(1.6), Inches(1.65), Inches(1.65), Inches(1.65), Inches(1.65), Inches(1.65)])

add_textbox(slide, Inches(0.5), Inches(6.4), Inches(12), Inches(0.5),
            'Fuente: Portal de Transparencia UBB (Ley N°20.285). Sueldo bruto encargada: $1.215.161/mes.  Inversion en desarrollo: valorizacion teorica (no es desembolso real).',
            font_size=11, color=GRAY)

# ═══════════════════════════════════════════════════════
# SLIDE 17: CAP 4 - CALCULO VAN
# ═══════════════════════════════════════════════════════
slide = add_blank_slide()
add_bg(slide, WHITE)
add_title_bar(slide, 'Capitulo 4 | Calculo del VAN', 'Valor Actual Neto — Tasa de descuento K = 10%')
add_footer(slide, 17)

add_textbox(slide, Inches(0.5), Inches(1.4), Inches(12), Inches(0.8),
            'VAN = -I0 + Sumatoria Ft / (1+K)^t    |    I0 = $10.800.000 (valorizacion teorica)    |    K = 10%    |    n = 5 anos',
            font_size=14, color=GRAY)

van_data = [
    ['Ano', 'Flujo descontado', 'Formula'],
    ['Ano 0', '-$10.800.000', '-$10.800.000 / (1.10)^0'],
    ['Ano 1', '$1.506.398', '$1.657.038 / (1.10)^1'],
    ['Ano 2', '$1.369.452', '$1.657.038 / (1.10)^2'],
    ['Ano 3', '$1.244.957', '$1.657.038 / (1.10)^3'],
    ['Ano 4', '$1.131.779', '$1.657.038 / (1.10)^4'],
    ['Ano 5', '$1.028.890', '$1.657.038 / (1.10)^5'],
    ['VAN (teorico)', '-$4.518.524', ''],
]

add_table(slide, Inches(0.5), Inches(2.5), Inches(7.5), Inches(4.0),
          len(van_data), van_data,
          col_widths=[Inches(1.8), Inches(2.2), Inches(3.5)])

# Explicacion lado derecho
add_rect(slide, Inches(8.5), Inches(2.5), Inches(4.5), Inches(3.5), RGBColor(0xE8, 0xF5, 0xE9))
add_textbox(slide, Inches(8.8), Inches(2.7), Inches(4.0), Inches(3.0),
            'La inversion de $10.800.000\nNO es un desembolso real.\n\n'
            'Es una valorizacion teorica\ndel esfuerzo de 2 tesistas\n'
            '(sin relacion contractual).\n\n'
            'VAN EFECTIVO (Io = $0):\n\n'
            '+ $6.281.476',
            font_size=14, color=BLACK, bold=False)

add_textbox(slide, Inches(8.8), Inches(5.1), Inches(4.0), Inches(0.8),
            '+ $6.281.476', font_size=28, color=GREEN, bold=True)

add_rect(slide, Inches(0.5), Inches(6.8), Inches(12), Inches(0.6), RGBColor(0xE8, 0xF5, 0xE9))
add_textbox(slide, Inches(0.8), Inches(6.85), Inches(11.4), Inches(0.5),
            'CONCLUSION: Proyecto ECONOMICAMENTE FACTIBLE.  VAN efectivo = $6.281.476 (positivo).  El ahorro justifica con creces la implementacion.',
            font_size=15, color=GREEN, bold=True)

# ═══════════════════════════════════════════════════════
# SLIDE 18: CAP 4 - CONCLUSION FACTIBILIDAD
# ═══════════════════════════════════════════════════════
slide = add_blank_slide()
add_bg(slide, WHITE)
add_title_bar(slide, 'Capitulo 4 | Conclusion de Factibilidad', 'Evaluacion integral en tres dimensiones')
add_footer(slide, 18)

dimensiones = [
    ('TECNICA',
     ['Equipo con experiencia en stack PERN + TypeScript',
      '100% herramientas open-source ($0 en licencias)',
      'Hardware de desarrollo y servidor disponibles',
      'Despliegue en infraestructura DDE'],
     GREEN),
    ('OPERATIVA',
     ['Respaldo institucional explicito del Depto.',
      'Usuarios habituados a herramientas digitales',
      'No se requieren capacitaciones extensas',
      'Canal directo de retroalimentacion activo'],
     GREEN),
    ('ECONOMICA',
     ['Licencias, hosting, dominio y soporte: $0',
      'Ahorro anual institucional: $1.657.038',
      'VAN efectivo (sin desembolso real): +$6.281.476',
      'Inversion en desarrollo no es costo real para la UBB'],
     GREEN),
]

for i, (titulo, bullets, color) in enumerate(dimensiones):
    x = Inches(0.5 + i * 4.2)
    add_rect(slide, x, Inches(1.5), Inches(3.9), Inches(0.7), color)
    add_textbox(slide, x + Inches(0.2), Inches(1.55), Inches(3.5), Inches(0.6),
                titulo, font_size=20, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER,
                anchor=MSO_ANCHOR.MIDDLE)
    add_bullet_frame(slide, x + Inches(0.1), Inches(2.5), Inches(3.7), Inches(3.5),
                     bullets, font_size=13, color=BLACK, spacing=Pt(10))

add_rect(slide, Inches(0.5), Inches(6.2), Inches(12), Inches(0.8), RGBColor(0xE8, 0xF5, 0xE9))
add_textbox(slide, Inches(0.8), Inches(6.3), Inches(11.4), Inches(0.6),
            'FACTIBLE EN SUS TRES DIMENSIONES.  Se recomienda continuar con el desarrollo del proyecto.',
            font_size=18, color=GREEN, bold=True, alignment=PP_ALIGN.CENTER)

# ═══════════════════════════════════════════════════════
# SLIDE 19: RESUMEN Y PROXIMOS PASOS
# ═══════════════════════════════════════════════════════
slide = add_blank_slide()
add_bg(slide, WHITE)
add_title_bar(slide, 'Resumen y Proximos Pasos', 'Avance 1 completado')
add_footer(slide, 19)

add_textbox(slide, Inches(0.5), Inches(1.5), Inches(12), Inches(0.5),
            'LOGROS DEL AVANCE 1', font_size=20, color=UBB_BLUE, bold=True)

logros = [
    'Contexto organizacional y proceso actual modelado con BPMN',
    'Problematica identificada y propuesta de solucion definida',
    'Objetivos generales y especificos formalizados',
    'Stack tecnologico PERN seleccionado y justificado',
    'Metodologia iterativa incremental definida',
    '17 requerimientos funcionales y 12 no funcionales especificados (IEEE 830)',
    '5 roles de usuario identificados y caracterizados',
    'Factibilidad tecnica, operativa y economica confirmada',
    'VAN efectivo calculado: +$6.281.476',
]
add_bullet_frame(slide, Inches(0.5), Inches(2.1), Inches(12), Inches(3.0),
                 logros, font_size=14, color=BLACK, spacing=Pt(6))

add_textbox(slide, Inches(0.5), Inches(5.0), Inches(12), Inches(0.5),
            'PROXIMOS PASOS', font_size=20, color=ACCENT, bold=True)

proximos = [
    'Capitulo 5: Diseno — Arquitectura del sistema, modelo de datos, interfaces',
    'Capitulo 6: Desarrollo — Implementacion iterativa, pruebas, resultados',
    'Capitulo 7: Implantacion — Despliegue en produccion DDE, marcha blanca',
    'Capitulo 8: Conclusiones — Cumplimiento de objetivos, trabajo futuro',
    'Anexos: Pruebas de aceptacion, diccionario de datos, gestion de proyecto',
]
add_bullet_frame(slide, Inches(0.5), Inches(5.6), Inches(12), Inches(1.5),
                 proximos, font_size=13, color=GRAY, spacing=Pt(4))

# ═══════════════════════════════════════════════════════
# SLIDE 20: CIERRE
# ═══════════════════════════════════════════════════════
slide = add_blank_slide()
add_bg(slide, UBB_BLUE)

add_textbox(slide, Inches(1), Inches(2.0), Inches(11), Inches(1.0),
            'Gracias', font_size=48, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)
add_rect(slide, Inches(5), Inches(3.2), Inches(3), Inches(0.03), ACCENT)
add_textbox(slide, Inches(1), Inches(3.5), Inches(11), Inches(1.0),
            'Sistema Integral de Gestion y Optimizacion\nde Espacios Fisicos — DDE UBB',
            font_size=20, color=RGBColor(0xAA, 0xCC, 0xDD), alignment=PP_ALIGN.CENTER)
add_textbox(slide, Inches(1), Inches(5.0), Inches(11), Inches(0.5),
            'Carlos Cadiz Zapata  •  Juan Pablo Villagra Munoz',
            font_size=16, color=WHITE, alignment=PP_ALIGN.CENTER)
add_textbox(slide, Inches(1), Inches(5.5), Inches(11), Inches(0.5),
            'Ingenieria Civil en Informatica — Universidad del Bio-Bio',
            font_size=14, color=RGBColor(0x99, 0xBB, 0xCC), alignment=PP_ALIGN.CENTER)

# ─── Guardar ─────────────────────────────────────────
output = r'C:\Users\Juanp\Desktop\Avance1\Avance1_Presentacion.pptx'
prs.save(output)
print(f'PPTX creado: {output}')
print(f'Slides: {len(prs.slides)}')
