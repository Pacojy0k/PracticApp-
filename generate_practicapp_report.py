from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor


OUT = Path(r"C:\Users\gerso\Desktop\app\Informe_Proyecto_PracticApp.docx")

BLUE = RGBColor(46, 116, 181)
DARK_BLUE = RGBColor(31, 77, 120)
INK = RGBColor(31, 41, 55)
MUTED = RGBColor(107, 114, 128)
LIGHT_BLUE = "E8EEF5"
LIGHT_GRAY = "F2F4F7"
LIGHT_PURPLE = "F3E8FF"
WHITE = "FFFFFF"


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_border(cell, color="D9E2EC", sz="6"):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_borders = tc_pr.first_child_found_in("w:tcBorders")
    if tc_borders is None:
        tc_borders = OxmlElement("w:tcBorders")
        tc_pr.append(tc_borders)
    for edge in ("top", "left", "bottom", "right"):
        tag = "w:{}".format(edge)
        element = tc_borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            tc_borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), sz)
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)


def set_cell_margins(cell, top=80, start=120, bottom=80, end=120):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for m, v in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def set_table_width(table, widths):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    for row in table.rows:
        for idx, cell in enumerate(row.cells):
            if idx < len(widths):
                cell.width = Inches(widths[idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell)
            set_cell_border(cell)


def set_repeat_table_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def add_run(paragraph, text, bold=False, italic=False, color=None, size=None):
    run = paragraph.add_run(text)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = color
    if size:
        run.font.size = Pt(size)
    return run


def add_title(doc):
    section = doc.sections[0]
    section.top_margin = Inches(0.85)
    section.bottom_margin = Inches(0.85)
    section.left_margin = Inches(0.85)
    section.right_margin = Inches(0.85)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(p, "INSTITUTO DE EDUCACION SUPERIOR TECNOLOGICO PUBLICO\n", bold=True, size=13)
    add_run(p, "CONTRALMIRANTE MANUEL VILLAR OLIVERA", bold=True, size=13)

    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(p, "Arquitectura de Plataformas y Servicios de Tecnologias de Informacion", bold=True, size=12)

    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(p, "INFORME DEL PROYECTO", bold=True, color=BLUE, size=18)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(
        p,
        "PracticApp: aplicacion movil para el control y seguimiento de practicas preprofesionales y EFSRT",
        bold=True,
        size=16,
    )

    table = doc.add_table(rows=5, cols=2)
    set_table_width(table, [2.0, 4.5])
    rows = [
        ("Fase", "Planeacion, analisis, diseno, implementacion y pruebas"),
        ("Equipo", "Grupo Mogollon, Infante y Rujel"),
        ("Director del proyecto", "Docente de la unidad didactica"),
        ("Institucion beneficiaria", "IESTP Contralmirante Manuel Villar Olivera"),
        ("Lugar y ano", "Zorritos, Tumbes - Peru, 2026"),
    ]
    for row, (left, right) in zip(table.rows, rows):
        set_cell_shading(row.cells[0], LIGHT_BLUE)
        row.cells[0].text = left
        row.cells[1].text = right
        for cell in row.cells:
            for p in cell.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(10)
            row.cells[0].paragraphs[0].runs[0].bold = True

    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(
        p,
        "Proyecto orientado a digitalizar el registro, seguimiento, asistencia, evaluacion, reportes y cierre de practicas.",
        italic=True,
        color=MUTED,
    )
    doc.add_page_break()


def setup_styles(doc):
    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Calibri"
    normal._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
    normal.font.size = Pt(11)
    normal.font.color.rgb = INK
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.10

    for name, size, color, before, after in [
        ("Heading 1", 16, BLUE, 16, 8),
        ("Heading 2", 13, BLUE, 12, 6),
        ("Heading 3", 12, DARK_BLUE, 8, 4),
    ]:
        style = styles[name]
        style.font.name = "Calibri"
        style._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
        style._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = color
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)


def header_footer(doc):
    section = doc.sections[0]
    section.header_distance = Inches(0.45)
    section.footer_distance = Inches(0.45)
    header = section.header
    p = header.paragraphs[0]
    p.text = "PracticApp - Informe de Proyecto"
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for run in p.runs:
        run.font.size = Pt(9)
        run.font.color.rgb = MUTED

    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.text = "IESTP Contralmirante Manuel Villar Olivera | Zorritos - Tumbes | 2026"
    for run in p.runs:
        run.font.size = Pt(9)
        run.font.color.rgb = MUTED


def h(doc, text, level=1):
    return doc.add_heading(text, level=level)


def para(doc, text="", bold_label=None):
    p = doc.add_paragraph()
    if bold_label:
        add_run(p, bold_label, bold=True)
        add_run(p, text)
    else:
        p.add_run(text)
    return p


def bullets(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.add_run(item)


def numbers(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Number")
        p.add_run(item)


def info_table(doc, headers, rows, widths=None, header_fill=LIGHT_BLUE):
    table = doc.add_table(rows=1, cols=len(headers))
    if widths is None:
        widths = [6.5 / len(headers)] * len(headers)
    set_table_width(table, widths)
    hdr = table.rows[0]
    set_repeat_table_header(hdr)
    for i, head in enumerate(headers):
        hdr.cells[i].text = head
        set_cell_shading(hdr.cells[i], header_fill)
        for p in hdr.cells[i].paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for r in p.runs:
                r.bold = True
                r.font.size = Pt(9.5)
    for data in rows:
        cells = table.add_row().cells
        for i, value in enumerate(data):
            cells[i].text = str(value)
            set_cell_shading(cells[i], WHITE)
            for p in cells[i].paragraphs:
                for r in p.runs:
                    r.font.size = Pt(9.2)
    return table


def callout(doc, title, text, fill=LIGHT_PURPLE):
    table = doc.add_table(rows=1, cols=1)
    set_table_width(table, [6.5])
    cell = table.cell(0, 0)
    set_cell_shading(cell, fill)
    p = cell.paragraphs[0]
    add_run(p, title + ": ", bold=True, color=DARK_BLUE)
    add_run(p, text)
    return table


def add_dedication_ack(doc):
    h(doc, "Dedicatoria", 1)
    para(
        doc,
        "Dedicamos este proyecto a nuestras familias, por su apoyo constante durante el proceso de aprendizaje, y a los docentes que orientaron el desarrollo de nuestras capacidades tecnicas y profesionales. Asimismo, dedicamos este trabajo a los estudiantes que realizan sus practicas preprofesionales, quienes motivan la creacion de soluciones digitales que simplifiquen sus procesos academicos y formativos.",
    )
    doc.add_page_break()
    h(doc, "Agradecimiento", 1)
    para(
        doc,
        "Agradecemos al Instituto de Educacion Superior Tecnologico Publico Contralmirante Manuel Villar Olivera por promover proyectos tecnologicos con impacto institucional. Agradecemos tambien al docente de la unidad didactica por la orientacion metodologica brindada, y a las personas que contribuyeron con observaciones durante el diseno, validacion y mejora de PracticApp.",
    )
    doc.add_page_break()


def add_index(doc):
    h(doc, "Indice de contenido", 1)
    entries = [
        "Introduccion",
        "Capitulo I: Problema de investigacion",
        "Capitulo II: Marco teorico",
        "Capitulo III: Resultados del proyecto",
        "Planificacion del proyecto",
        "Analisis del sistema",
        "Diseno de la solucion",
        "Implementacion",
        "Pruebas de aceptacion",
        "Conclusiones",
        "Recomendaciones",
        "Bibliografia",
        "Anexos y guia de sustentacion",
    ]
    numbers(doc, entries)
    doc.add_page_break()


def chapter_1(doc):
    h(doc, "Introduccion", 1)
    para(
        doc,
        "PracticApp es una aplicacion movil orientada al control y seguimiento de practicas preprofesionales y experiencias formativas en situaciones reales de trabajo (EFSRT) del IESTP Contralmirante Manuel Villar Olivera. El proyecto nace ante la necesidad de reducir el uso de registros manuales, centralizar informacion academica y empresarial, y mejorar la supervision del avance de los estudiantes durante su periodo de practicas.",
    )
    para(
        doc,
        "El sistema desarrollado permite registrar estudiantes, empresas, encargados, practicas, asistencias, evaluaciones, seguimientos, reportes y cierres de practica. Ademas, integra autenticacion por perfiles, base de datos en Supabase, generacion de documentos PDF, verificacion de ubicacion GPS para asistencia, modo oscuro, diseno responsive y notificacion interna de nuevas versiones de la aplicacion.",
    )
    para(
        doc,
        "El presente informe documenta el problema identificado, los fundamentos teoricos, la planificacion del proyecto, los requerimientos funcionales, el analisis, el diseno, la implementacion, las pruebas y los resultados obtenidos. Su finalidad es servir como documento de sustentacion profesional y como evidencia tecnica del proceso seguido para construir PracticApp.",
    )
    doc.add_page_break()

    h(doc, "Capitulo I: Problema de investigacion", 1)
    h(doc, "1.1 Fundamentacion del problema", 2)
    para(
        doc,
        "El proceso de practicas preprofesionales involucra a estudiantes, supervisores academicos, encargados de empresas y unidades administrativas. Cuando este proceso se gestiona con formatos fisicos, hojas sueltas o archivos aislados, aparecen dificultades para validar la asistencia, conocer el avance real del estudiante, consultar evaluaciones, emitir reportes y cerrar formalmente una practica.",
    )
    para(
        doc,
        "En este contexto, la informacion puede duplicarse, perderse o actualizarse tarde. El supervisor necesita revisar estudiantes y empresas; el encargado requiere visualizar solo a los practicantes asignados a su empresa; y el estudiante necesita registrar su asistencia y consultar su progreso. Sin una plataforma centralizada, estas actividades demandan mas tiempo y generan riesgo de errores.",
    )
    callout(
        doc,
        "Situacion problematica",
        "La institucion requiere una herramienta movil que centralice el control de practicas, mejore la trazabilidad de asistencia, seguimiento y evaluacion, y permita generar reportes confiables para la toma de decisiones.",
        LIGHT_BLUE,
    )

    h(doc, "1.2 Delimitacion del problema", 2)
    info_table(
        doc,
        ["Dimension", "Delimitacion"],
        [
            ("Espacial", "IESTP Contralmirante Manuel Villar Olivera, distrito de Zorritos, Tumbes."),
            ("Temporal", "Ano 2026, considerando el ciclo de desarrollo y validacion del prototipo funcional."),
            ("Tecnologica", "Aplicacion movil desarrollada en Flutter, con conexion a Supabase como backend."),
            ("Funcional", "Gestion de estudiantes, empresas, practicas, asistencia, seguimiento, evaluacion, reportes, usuarios y cierre de practicas."),
            ("Usuarios", "Supervisor, encargado de empresa y estudiante."),
        ],
        [1.55, 4.95],
    )

    h(doc, "1.3 Formulacion del problema", 2)
    h(doc, "1.3.1 Problema general", 3)
    para(
        doc,
        "Como mejorar el control y seguimiento de las practicas preprofesionales y EFSRT de los estudiantes del IESTP Contralmirante Manuel Villar Olivera mediante una aplicacion movil?",
    )
    h(doc, "1.3.2 Problemas especificos", 3)
    bullets(
        doc,
        [
            "Como centralizar la informacion de estudiantes, empresas, encargados y practicas?",
            "Como registrar y validar la asistencia de los estudiantes con apoyo de ubicacion GPS?",
            "Como facilitar el seguimiento del avance, objetivos cumplidos e informes periodicos?",
            "Como registrar evaluaciones y evidencias documentales de manera ordenada?",
            "Como generar reportes y certificados de cierre de practica de forma rapida y confiable?",
            "Como restringir la informacion visible segun el perfil del usuario?",
        ],
    )
    h(doc, "1.4 Formulacion de objetivos", 2)
    h(doc, "1.4.1 Objetivo general", 3)
    para(
        doc,
        "Disenar e implementar una aplicacion movil de practicas que permita el control y seguimiento de los estudiantes del IESTP Contralmirante Manuel Villar Olivera en el distrito de Zorritos durante el ano 2026.",
    )
    h(doc, "1.4.2 Objetivos especificos", 3)
    bullets(
        doc,
        [
            "Analizar los procesos principales vinculados a la gestion de practicas preprofesionales.",
            "Disenar una arquitectura movil con perfiles diferenciados para supervisor, encargado y estudiante.",
            "Implementar modulos de registro, seguimiento, evaluacion, asistencia, reportes y cierre de practicas.",
            "Integrar una base de datos real en Supabase para conservar la informacion registrada.",
            "Incorporar generacion de PDF para reportes, constancias y certificados de practica culminada.",
            "Validar la aplicacion mediante pruebas funcionales en entornos moviles.",
        ],
    )
    doc.add_page_break()


def chapter_2(doc):
    h(doc, "Capitulo II: Marco teorico", 1)
    h(doc, "2.1 Bases teorico-cientificas y tecnologicas", 2)
    sections = [
        (
            "Practicas preprofesionales y EFSRT",
            "Las practicas preprofesionales y las experiencias formativas en situaciones reales de trabajo permiten que el estudiante aplique conocimientos tecnicos en contextos productivos. Su gestion requiere control de horas, evaluacion del desempeno, seguimiento de objetivos y validacion institucional.",
        ),
        (
            "Transformacion digital en la gestion academica",
            "La digitalizacion de procesos academicos reduce tiempos administrativos, mejora la trazabilidad documental y facilita la consulta de informacion en tiempo real. En el caso de practicas, permite reemplazar registros dispersos por flujos integrados de trabajo.",
        ),
        (
            "Aplicaciones moviles",
            "Una aplicacion movil permite acceso rapido desde celulares, lo cual resulta adecuado para estudiantes y encargados que registran o consultan informacion fuera de oficina. PracticApp prioriza navegacion simple, pantallas responsivas, modo oscuro y controles tactiles.",
        ),
        (
            "Flutter y Dart",
            "Flutter es un framework de desarrollo multiplataforma que permite construir interfaces moviles con un mismo codigo base. Dart es el lenguaje usado para la logica, los modelos de datos y la interaccion con servicios externos.",
        ),
        (
            "Supabase",
            "Supabase proporciona autenticacion, base de datos PostgreSQL, almacenamiento de documentos y funciones de servidor. En PracticApp se usa para conservar informacion real, crear usuarios, guardar registros y administrar documentos PDF.",
        ),
        (
            "Control de asistencia con GPS",
            "La verificacion de ubicacion permite asociar un registro de asistencia con coordenadas del dispositivo, elevando la confiabilidad del reporte de entrada y salida del estudiante.",
        ),
        (
            "Reportes PDF",
            "Los reportes en PDF facilitan la formalizacion de resultados, permiten compartir evidencia y sirven como respaldo institucional para asistencia, evaluaciones, seguimiento, reportes generales y certificados.",
        ),
    ]
    for title, text in sections:
        h(doc, title, 3)
        para(doc, text)

    h(doc, "2.2 Definicion de terminos", 2)
    info_table(
        doc,
        ["Termino", "Definicion operativa"],
        [
            ("Supervisor", "Usuario responsable de administrar la informacion general, crear registros, revisar reportes y cerrar practicas."),
            ("Encargado", "Usuario vinculado a una empresa; visualiza y gestiona informacion de los practicantes asignados a dicha empresa."),
            ("Estudiante", "Usuario que registra asistencia, verifica GPS, confirma entrada/salida y consulta su seguimiento."),
            ("Practica", "Asignacion de un estudiante a una empresa, con fecha de inicio, turno, horas requeridas y objetivo de aprendizaje."),
            ("Asistencia", "Registro de entrada, salida, estado, horas y ubicacion del estudiante en una fecha determinada."),
            ("Evaluacion", "Registro de desempeno del estudiante, nota, comentario y documento opcional en PDF."),
            ("Seguimiento", "Control del progreso, objetivos cumplidos, pendientes e informes periodicos mensuales."),
            ("Cierre de practica", "Proceso de validacion de requisitos para emitir certificado de practica culminada."),
        ],
        [1.8, 4.7],
    )
    doc.add_page_break()


def chapter_3(doc):
    h(doc, "Capitulo III: Resultados", 1)
    h(doc, "3.1 Planificacion del proyecto", 2)
    h(doc, "3.1.1 Alcance de la solucion", 3)
    para(
        doc,
        "La solucion desarrollada cubre el ciclo principal de la gestion de practicas: configuracion de usuarios, registro de entidades, asignacion de practicas, control de asistencia, seguimiento del progreso, evaluacion, generacion de reportes y cierre con certificado. Se excluyen en esta etapa pagos, mensajeria institucional avanzada y publicacion en Play Store, debido a que inicialmente se distribuira como APK para evaluacion interna.",
    )
    info_table(
        doc,
        ["Incluido en el alcance", "No incluido en esta etapa"],
        [
            ("Autenticacion con Supabase y roles.", "Integracion con sistemas academicos externos."),
            ("Gestion de estudiantes, empresas, encargados y usuarios.", "Firma digital oficial de documentos."),
            ("Registro y seguimiento de practicas.", "Publicacion inmediata en Play Store."),
            ("Asistencia con GPS y control de entrada/salida.", "Notificaciones push nativas con Firebase."),
            ("Reportes PDF y certificados.", "Analitica avanzada o inteligencia artificial."),
            ("Modo oscuro, responsive y APK instalable.", "Modulo financiero o administrativo contable."),
        ],
        [3.25, 3.25],
    )

    h(doc, "3.1.2 Requerimientos funcionales", 3)
    requirements = [
        ("RF-01", "Autenticacion", "Permitir inicio de sesion segun rol: supervisor, encargado y estudiante.", "Alta"),
        ("RF-02", "Usuarios", "Crear usuarios vinculados a estudiantes existentes o encargados asignados a empresas.", "Alta"),
        ("RF-03", "Estudiantes", "Registrar, editar, eliminar y buscar estudiantes con codigo, telefono, programa y semestre.", "Alta"),
        ("RF-04", "Empresas", "Registrar empresas con RUC, contacto, telefono, email, direccion, GPS y total de vacantes.", "Alta"),
        ("RF-05", "Encargados", "Crear encargados y asignarlos a una empresa para visualizar sus practicantes.", "Alta"),
        ("RF-06", "Practicas", "Registrar practicas con estudiante, empresa, fecha de inicio, turno, horas y objetivo de aprendizaje.", "Alta"),
        ("RF-07", "Asistencia", "Permitir al estudiante verificar GPS, confirmar entrada y registrar salida.", "Alta"),
        ("RF-08", "Seguimiento", "Registrar avance, objetivos cumplidos, pendientes e informes mensuales.", "Alta"),
        ("RF-09", "Evaluaciones", "Registrar evaluaciones con nota, desempeno, comentario y PDF opcional.", "Media"),
        ("RF-10", "Reportes", "Exportar informacion general y por modulo en PDF.", "Alta"),
        ("RF-11", "Cierre", "Validar requisitos y generar certificado cuando la practica este culminada.", "Alta"),
        ("RF-12", "Actualizaciones", "Avisar dentro de la app cuando exista una nueva version APK disponible.", "Media"),
    ]
    info_table(doc, ["Codigo", "Modulo", "Descripcion", "Prioridad"], requirements, [0.75, 1.35, 3.75, 0.65])

    h(doc, "3.1.3 Requerimientos no funcionales", 3)
    info_table(
        doc,
        ["Codigo", "Requerimiento", "Descripcion"],
        [
            ("RNF-01", "Usabilidad", "Interfaz movil simple, con barra inferior, gestos de retroceso y formularios claros."),
            ("RNF-02", "Responsividad", "Adaptacion a pantallas pequenas y medianas sin overflow visual."),
            ("RNF-03", "Seguridad", "Acceso con autenticacion Supabase y visibilidad segun rol."),
            ("RNF-04", "Persistencia", "Datos almacenados en Supabase/PostgreSQL."),
            ("RNF-05", "Portabilidad", "Distribucion inicial como APK instalable en Android."),
            ("RNF-06", "Rendimiento", "Animaciones ligeras y controles fluidos para no consumir recursos excesivos."),
            ("RNF-07", "Mantenibilidad", "Codigo organizado en capas: datos, rutas y presentacion."),
            ("RNF-08", "Documentacion", "Generacion de informe tecnico y reportes PDF de respaldo."),
        ],
        [0.8, 1.5, 4.2],
    )

    h(doc, "3.1.4 Costos estimados del proyecto", 3)
    info_table(
        doc,
        ["Recurso", "Descripcion", "Costo estimado"],
        [
            ("Equipo de desarrollo", "Analisis, diseno, codificacion, pruebas y documentacion.", "Aporte academico"),
            ("Herramientas de desarrollo", "Flutter, Dart, Visual Studio Code, Supabase CLI.", "S/ 0.00"),
            ("Backend", "Plan inicial de Supabase para pruebas y prototipo.", "S/ 0.00 - variable"),
            ("Dispositivos de prueba", "Celulares Android y equipo de desarrollo.", "Recursos disponibles"),
            ("Distribucion", "APK compartido internamente para validacion.", "S/ 0.00"),
        ],
        [1.7, 3.3, 1.5],
    )

    h(doc, "3.1.5 Historias de usuario", 3)
    stories = [
        ("HU-01", "Supervisor", "Como supervisor, quiero registrar estudiantes para mantener actualizada la informacion academica.", "Dado un formulario valido, cuando guardo, entonces el estudiante queda disponible para practicas y usuarios."),
        ("HU-02", "Supervisor", "Como supervisor, quiero registrar empresas con GPS y vacantes para controlar sedes de practica.", "Dado un registro completo, cuando guardo, entonces la empresa aparece en empresas y vacantes."),
        ("HU-03", "Supervisor", "Como supervisor, quiero crear una practica asignando estudiante y empresa para iniciar el seguimiento.", "Dado estudiante, empresa, turno, fecha y horas, cuando guardo, entonces se crea una practica activa."),
        ("HU-04", "Estudiante", "Como estudiante, quiero verificar GPS y registrar entrada para evidenciar mi asistencia.", "Dado que concedo permiso de ubicacion, cuando confirmo entrada, entonces se guarda la hora y GPS verificado."),
        ("HU-05", "Estudiante", "Como estudiante, quiero registrar salida para cerrar mi jornada y acumular horas.", "Dado que tengo entrada activa, cuando registro salida, entonces se calcula y guarda el historial de asistencia."),
        ("HU-06", "Encargado", "Como encargado, quiero visualizar solo practicantes de mi empresa para evitar informacion innecesaria.", "Dado mi usuario asignado a una empresa, cuando ingreso, entonces solo veo estudiantes de esa empresa."),
        ("HU-07", "Supervisor", "Como supervisor, quiero registrar evaluaciones y seguimientos con PDF opcional para documentar el avance.", "Dado un formulario valido, cuando guardo, entonces el registro queda asociado a la practica."),
        ("HU-08", "Supervisor", "Como supervisor, quiero cerrar practicas y emitir certificado para culminar formalmente el proceso.", "Dado que se cumplen requisitos, cuando cierro la practica, entonces se genera un PDF de certificado."),
    ]
    info_table(doc, ["ID", "Rol", "Historia", "Criterio de aceptacion"], stories, [0.6, 0.9, 2.55, 2.45])

    h(doc, "3.2 Analisis", 2)
    h(doc, "3.2.1 Equipo SCRUM", 3)
    info_table(
        doc,
        ["Rol SCRUM", "Responsabilidad en el proyecto"],
        [
            ("Product Owner", "Representa la necesidad institucional y prioriza funciones del sistema."),
            ("Scrum Master", "Organiza el avance, remueve impedimentos y mantiene la coordinacion del equipo."),
            ("Equipo de desarrollo", "Construye pantallas, logica, base de datos, reportes y pruebas del sistema."),
            ("Usuarios validadores", "Supervisor, encargado y estudiante que revisan la utilidad del prototipo."),
        ],
        [1.7, 4.8],
    )

    h(doc, "3.2.2 Product backlog", 3)
    backlog = [
        ("PB-01", "Definir roles y permisos", "Alta"),
        ("PB-02", "Construir login por perfil", "Alta"),
        ("PB-03", "Implementar dashboard movil", "Alta"),
        ("PB-04", "Gestionar estudiantes, empresas y encargados", "Alta"),
        ("PB-05", "Registrar practicas con busqueda y turno", "Alta"),
        ("PB-06", "Registrar asistencia con GPS", "Alta"),
        ("PB-07", "Crear seguimiento y evaluaciones", "Media"),
        ("PB-08", "Generar reportes PDF y certificados", "Alta"),
        ("PB-09", "Migrar datos a Supabase", "Alta"),
        ("PB-10", "Preparar APK y soporte responsive", "Media"),
    ]
    info_table(doc, ["ID", "Elemento", "Prioridad"], backlog, [0.75, 4.9, 0.85])

    h(doc, "3.2.3 Sprint backlog", 3)
    sprint_rows = [
        ("Sprint 1", "Prototipo movil", "Login, dashboard, roles y datos locales.", "Completado"),
        ("Sprint 2", "Gestion principal", "Practicas, estudiantes, empresas, evaluaciones y reportes.", "Completado"),
        ("Sprint 3", "Asistencia y cierre", "GPS, entrada/salida, seguimiento, certificados y PDFs.", "Completado"),
        ("Sprint 4", "Backend real", "Supabase, autenticacion, almacenamiento y APK.", "Completado"),
        ("Sprint 5", "Mejoras finales", "Modo oscuro, responsive, actualizaciones internas y documentacion.", "Completado"),
    ]
    info_table(doc, ["Sprint", "Objetivo", "Entregables", "Estado"], sprint_rows, [0.85, 1.6, 3.35, 0.7])

    h(doc, "3.3 Diseno", 2)
    h(doc, "3.3.1 Arquitectura de la solucion", 3)
    para(
        doc,
        "PracticApp se organiza bajo una arquitectura por capas. La capa de presentacion contiene las pantallas y componentes moviles; la capa de datos concentra modelos, servicios locales, servicio Supabase y generacion de PDF; la capa de navegacion administra rutas e ingreso por roles; y la capa backend corresponde a Supabase, PostgreSQL, Storage y Edge Functions.",
    )
    info_table(
        doc,
        ["Capa", "Componentes", "Funcion"],
        [
            ("Presentacion", "Pantallas Flutter, AppShell, formularios, botones y navegacion inferior.", "Permite la interaccion del usuario con los modulos."),
            ("Logica de aplicacion", "Controladores de sesion, filtros, validaciones, calculo de progreso y cierre.", "Aplica reglas de negocio segun rol y estado."),
            ("Datos", "Modelos Dart y SupabaseDatabaseService.", "Convierte informacion entre la app y la base de datos."),
            ("Backend", "Supabase Auth, PostgreSQL, Storage y Edge Function admin-users.", "Autentica, persiste datos, guarda documentos y crea usuarios."),
            ("Distribucion", "APK Android y aviso interno de actualizaciones.", "Facilita instalacion y mantenimiento de versiones."),
        ],
        [1.25, 2.7, 2.55],
    )

    h(doc, "3.3.2 Roles y modulos", 3)
    info_table(
        doc,
        ["Rol", "Modulos visibles", "Objetivo de uso"],
        [
            ("Supervisor", "Inicio, practicas, estudiantes, empresas, encargados, vacantes, registro, seguimiento, evaluaciones, reportes, cierre y usuarios.", "Administrar integralmente el sistema y emitir reportes/certificados."),
            ("Encargado", "Inicio, registro, seguimiento, reportes y practicas.", "Revisar informacion de practicantes asociados a su empresa."),
            ("Estudiante", "Inicio, registro y seguimiento.", "Registrar asistencia y consultar su progreso."),
        ],
        [1.1, 3.5, 1.9],
    )

    h(doc, "3.3.3 Diagrama de casos de uso", 3)
    info_table(
        doc,
        ["Actor", "Casos de uso principales"],
        [
            ("Supervisor", "Iniciar sesion, crear estudiantes, registrar empresas, asignar encargados, crear practicas, registrar evaluaciones, generar reportes, cerrar practicas, emitir certificados, crear usuarios."),
            ("Encargado", "Iniciar sesion, visualizar empresa asignada, consultar practicantes, revisar practicas, modificar estado de asistencia, exportar reportes permitidos."),
            ("Estudiante", "Iniciar sesion, verificar GPS, confirmar entrada, registrar salida, consultar historial de asistencia y seguimiento."),
        ],
        [1.25, 5.25],
    )

    h(doc, "3.3.4 Diseno de interfaces", 3)
    bullets(
        doc,
        [
            "Pantalla inicial con seleccion de rol y usuarios disponibles.",
            "Inicio de sesion con usuario escrito o seleccionado y contrasena.",
            "Dashboard con tarjeta de bienvenida, estadisticas y progreso.",
            "Barra inferior de navegacion adaptada al perfil.",
            "Formularios con campos obligatorios y validacion antes de guardar.",
            "Buscadores en practicas, estudiantes, empresas, asistencia, evaluaciones, usuarios y seguimiento.",
            "Modo oscuro y modo claro desde el menu superior.",
            "Animaciones ligeras en botones, transiciones de pantalla y tarjetas.",
            "Soporte de gestos: boton fisico/virtual de retroceso y gesto horizontal para volver.",
        ],
    )

    h(doc, "3.4 Implementacion", 2)
    h(doc, "3.4.1 Tecnologias utilizadas", 3)
    info_table(
        doc,
        ["Tecnologia", "Uso dentro de PracticApp"],
        [
            ("Flutter", "Construccion de la aplicacion movil multiplataforma."),
            ("Dart", "Lenguaje de programacion de modelos, logica y pantallas."),
            ("go_router", "Gestion de rutas y flujo de navegacion."),
            ("Supabase Flutter", "Conexion con autenticacion, base de datos y funciones."),
            ("PostgreSQL", "Base de datos relacional para informacion institucional."),
            ("Supabase Storage", "Almacenamiento de documentos PDF."),
            ("Edge Functions", "Creacion y administracion segura de usuarios."),
            ("Geolocator", "Obtencion de ubicacion GPS para asistencia."),
            ("File Picker", "Seleccion de documentos PDF para evaluaciones y seguimientos."),
            ("Share Plus / Path Provider", "Generacion, guardado y comparticion de reportes PDF."),
            ("URL Launcher", "Apertura de enlaces de actualizacion APK."),
        ],
        [1.8, 4.7],
    )

    h(doc, "3.4.2 Modelo fisico de datos", 3)
    info_table(
        doc,
        ["Tabla", "Campos principales", "Relacion"],
        [
            ("profiles", "id, auth_user_id, role, full_name, email, company_id, student_id", "Vincula usuarios con roles, empresas o estudiantes."),
            ("students", "id, full_name, code, email, phone, program, semester", "Base de estudiantes practicantes."),
            ("companies", "id, name, ruc, phone, address, contact_name, email, latitude, longitude, total_vacancies", "Base de empresas receptoras."),
            ("practices", "student_id, company_id, shift, start_date, required_hours, accumulated_hours, status, learning_objective", "Relaciona estudiante con empresa y controla el proceso."),
            ("attendance_records", "practice_id, attendance_date, check_in_at, check_out_at, status, hours, latitude, longitude", "Historial de asistencia."),
            ("evaluations", "practice_id, title, score, comment, performance, pdf_path", "Evaluaciones asociadas a una practica."),
            ("tracking_records", "practice_id, title, progress, completed_objectives, pending_objectives, monthly_report, pdf_path", "Seguimiento periodico."),
            ("vacancies", "company_id, position, description, requirements, required_hours, schedule, shift, status, student_id", "Vacantes declaradas por empresa."),
            ("certificates", "practice_id, student_id, issued_at, pdf_path", "Certificados de cierre de practica."),
            ("app_updates", "version_name, version_code, apk_url, notes, active", "Avisos internos de nueva version APK."),
        ],
        [1.4, 3.55, 1.55],
    )

    h(doc, "3.4.3 Flujo de asistencia del estudiante", 3)
    numbers(
        doc,
        [
            "El estudiante ingresa con su usuario y abre el modulo Registro.",
            "La app muestra la fecha actual y el boton Verificar GPS y registrar asistencia.",
            "El estudiante concede permiso de ubicacion; la app obtiene latitud y longitud del dispositivo.",
            "El panel cambia a Ubicacion verificada y habilita Confirmar entrada.",
            "Al confirmar entrada se registra la hora en formato AM/PM y el estado GPS Verificado.",
            "El boton cambia a Registrar salida y permanece activo aunque el estudiante cambie de menu o cierre sesion.",
            "Al registrar salida se calcula el tiempo trabajado, se guarda el historial y se habilita exportar PDF.",
        ],
    )

    h(doc, "3.4.4 Flujo de cierre de practica", 3)
    info_table(
        doc,
        ["Requisito", "Validacion realizada"],
        [
            ("Horas completadas", "El acumulado debe alcanzar las horas requeridas de la practica."),
            ("Evaluaciones parciales", "Debe existir evidencia de evaluaciones durante el periodo."),
            ("Evaluacion final", "Debe existir una evaluacion final o registro equivalente."),
            ("Nota minima aprobatoria", "La calificacion debe cumplir el minimo definido por la institucion."),
            ("Asistencia minima", "La asistencia debe ser suficiente respecto al total esperado."),
            ("Objetivos cumplidos", "Los objetivos de aprendizaje deben estar completados o documentados."),
        ],
        [1.85, 4.65],
    )
    para(
        doc,
        "Cuando los requisitos se cumplen, el sistema muestra Practica lista para cerrar y permite generar el certificado PDF. Si falta algun requisito, el sistema informa que existen requisitos pendientes y evita cerrar el proceso.",
    )

    h(doc, "3.4.5 Seguridad y control de acceso", 3)
    bullets(
        doc,
        [
            "La autenticacion se realiza mediante Supabase Auth.",
            "Los perfiles se almacenan en la tabla profiles con rol institucional.",
            "La aplicacion filtra modulos y datos visibles segun el rol activo.",
            "Los encargados se vinculan a una empresa y visualizan practicantes de esa empresa.",
            "Los estudiantes se vinculan a su registro academico y visualizan su propia informacion.",
            "La administracion de usuarios se apoya en una Edge Function para crear usuarios en Supabase.",
        ],
    )

    h(doc, "3.5 Pruebas de aceptacion", 2)
    tests = [
        ("PA-01", "Inicio de sesion por rol", "Ingresar con supervisor, encargado y estudiante.", "El sistema abre solo los modulos permitidos.", "Aprobado"),
        ("PA-02", "Registro de estudiante", "Guardar estudiante con datos obligatorios.", "El estudiante aparece en busqueda y puede vincularse a usuario/practica.", "Aprobado"),
        ("PA-03", "Registro de practica", "Seleccionar estudiante y empresa mediante busqueda, definir turno, fecha, horas y objetivo.", "La practica se guarda y puede editarse o eliminarse.", "Aprobado"),
        ("PA-04", "Asistencia GPS", "Verificar ubicacion, confirmar entrada y registrar salida.", "Se guarda asistencia con hora, estado, horas y coordenadas.", "Aprobado"),
        ("PA-05", "Perfil encargado", "Ingresar con encargado asignado a empresa.", "Solo visualiza estudiantes y practicas de su empresa.", "Aprobado"),
        ("PA-06", "Reportes PDF", "Exportar reportes de modulos.", "Se genera documento PDF ordenado por categorias.", "Aprobado"),
        ("PA-07", "Cierre de practica", "Seleccionar estudiante con requisitos completos.", "Se habilita cierre y certificado.", "Aprobado"),
        ("PA-08", "Responsividad", "Probar en pantalla movil y web.", "No se presentan botones tapados ni overflow critico.", "Aprobado"),
    ]
    info_table(doc, ["ID", "Prueba", "Procedimiento", "Resultado esperado", "Estado"], tests, [0.55, 1.35, 2.05, 2.05, 0.5])

    h(doc, "3.5.1 Evidencias funcionales principales", 3)
    bullets(
        doc,
        [
            "La aplicacion inicia en seleccion de perfil y permite autenticacion con Supabase.",
            "El perfil supervisor administra practicas, estudiantes, empresas, encargados, usuarios, evaluaciones, seguimiento, reportes y cierre.",
            "El perfil encargado visualiza informacion limitada a su empresa asignada.",
            "El perfil estudiante registra asistencia con GPS y consulta seguimiento propio.",
            "Los datos registrados se conservan en Supabase y no dependen solo de memoria local.",
            "La aplicacion puede distribuirse como APK para validacion institucional.",
            "La campana de notificaciones permite avisar de nuevas versiones APK registradas en Supabase.",
        ],
    )
    doc.add_page_break()


def conclusions(doc):
    h(doc, "Conclusiones", 1)
    numbers(
        doc,
        [
            "Se logro desarrollar una aplicacion movil funcional para gestionar practicas preprofesionales y EFSRT, alineada con la necesidad institucional de centralizar informacion.",
            "La solucion diferencia perfiles de supervisor, encargado y estudiante, reduciendo la exposicion de informacion innecesaria y simplificando la navegacion.",
            "La integracion con Supabase permite conservar datos reales, autenticar usuarios y almacenar documentos asociados al proceso.",
            "El modulo de asistencia con GPS aporta trazabilidad al registro de entrada y salida del estudiante.",
            "La generacion de reportes y certificados en PDF permite formalizar informacion para supervision, control y sustentacion documental.",
            "El sistema esta preparado para distribuirse inicialmente como APK y, posteriormente, evolucionar hacia publicacion en Play Store.",
        ],
    )
    h(doc, "Recomendaciones", 1)
    numbers(
        doc,
        [
            "Realizar pruebas piloto con usuarios reales de la institucion antes de una adopcion completa.",
            "Fortalecer politicas de seguridad en Supabase para aplicar permisos mas estrictos por rol.",
            "Agregar notificaciones push nativas con Firebase Cloud Messaging en una version posterior.",
            "Implementar firma digital o validacion institucional para certificados oficiales.",
            "Publicar la aplicacion en Play Store cuando sea aprobada por los superiores y complete pruebas internas.",
            "Documentar periodicamente incidencias y mejoras solicitadas por los usuarios.",
        ],
    )
    h(doc, "Bibliografia", 1)
    bullets(
        doc,
        [
            "Flutter. Documentacion oficial del framework para desarrollo multiplataforma.",
            "Dart. Documentacion oficial del lenguaje de programacion.",
            "Supabase. Documentacion oficial de autenticacion, base de datos, storage y edge functions.",
            "PostgreSQL. Documentacion oficial del sistema de base de datos relacional.",
            "Material Design. Lineamientos de diseno de interfaces moviles.",
            "IESTP Contralmirante Manuel Villar Olivera. Lineamientos academicos vinculados a practicas y EFSRT.",
        ],
    )
    doc.add_page_break()


def annexes(doc):
    h(doc, "Anexos", 1)
    h(doc, "Anexo 1: Resumen ejecutivo para sustentacion", 2)
    callout(
        doc,
        "Resumen",
        "PracticApp es una aplicacion movil desarrollada para digitalizar la gestion de practicas preprofesionales y EFSRT del IESTP Contralmirante Manuel Villar Olivera. Permite administrar estudiantes, empresas, encargados, practicas, asistencia con GPS, seguimiento, evaluaciones, reportes y cierre con certificado. El sistema utiliza Flutter para la app movil y Supabase para autenticacion, base de datos y almacenamiento.",
        LIGHT_BLUE,
    )

    h(doc, "Anexo 2: Guion breve de exposicion", 2)
    info_table(
        doc,
        ["Momento", "Mensaje sugerido"],
        [
            ("Inicio", "Presentamos PracticApp, una aplicacion movil para controlar y dar seguimiento a practicas preprofesionales y EFSRT."),
            ("Problema", "El proceso manual genera demora, desorden documental y poca trazabilidad en asistencia, evaluaciones y cierre."),
            ("Solucion", "La aplicacion centraliza los modulos en perfiles: supervisor, encargado y estudiante."),
            ("Tecnologia", "Se desarrollo con Flutter y Dart, con Supabase como base de datos, autenticacion, almacenamiento y funciones."),
            ("Valor", "Reduce tiempos, mejora el control, permite reportes PDF y facilita la toma de decisiones."),
            ("Cierre", "El proyecto queda listo para validacion institucional mediante APK y posterior publicacion formal."),
        ],
        [1.2, 5.3],
    )

    h(doc, "Anexo 3: Preguntas probables del jurado", 2)
    info_table(
        doc,
        ["Pregunta", "Respuesta recomendada"],
        [
            ("Por que eligieron Flutter?", "Porque permite construir una app movil con interfaz moderna y un codigo base mantenible para Android y posibles futuras plataformas."),
            ("Por que migraron a Supabase?", "Porque permite persistir datos reales, autenticar usuarios y almacenar documentos sin construir un backend desde cero."),
            ("Como evitan que un estudiante vea datos de otros?", "El usuario estudiante se vincula a un registro de estudiante y la app filtra practicas, asistencia y seguimiento segun ese vinculo."),
            ("Como funciona la asistencia?", "El estudiante verifica GPS, confirma entrada y luego registra salida. Al cerrar la jornada se guarda el historial con horas y coordenadas."),
            ("Que pasa si no cumple requisitos de cierre?", "El sistema muestra requisitos pendientes y no permite generar certificado hasta que la practica este lista."),
            ("La aplicacion ya esta publicada?", "No. La primera distribucion sera por APK para evaluacion interna; si es aprobada, puede prepararse para Play Store."),
        ],
        [2.4, 4.1],
    )

    h(doc, "Anexo 4: Diccionario de datos resumido", 2)
    info_table(
        doc,
        ["Entidad", "Campos clave"],
        [
            ("Student", "nombre, codigo, email, telefono, programa, semestre"),
            ("Company", "nombre, RUC, direccion, contacto, email, telefono, GPS, vacantes"),
            ("Practice", "estudiante, empresa, turno, fecha de inicio, horas, estado, objetivo"),
            ("Attendance", "practica, fecha, estado, horas, notas, latitud, longitud"),
            ("Evaluation", "practica, titulo, nota, comentario, desempeno, PDF opcional"),
            ("TrackingRecord", "practica, titulo, progreso, objetivos cumplidos, pendientes, informe mensual"),
            ("Vacancy", "empresa, cargo, descripcion, requisitos, horas, horario, turno, estado"),
            ("AppUser", "nombre, email, rol, empresa asignada, estudiante vinculado"),
        ],
        [1.6, 4.9],
    )

    h(doc, "Anexo 5: Estado actual del producto", 2)
    bullets(
        doc,
        [
            "Aplicacion movil funcional con tres perfiles principales.",
            "Conexion activa a Supabase para usuarios y datos principales.",
            "Generacion de PDFs para reportes y certificados.",
            "APK preparado para distribucion interna.",
            "Modo claro/oscuro y diseno responsive.",
            "GPS integrado para asistencia de estudiantes.",
            "Aviso interno de actualizaciones de la app mediante Supabase.",
        ],
    )


def apply_spanish_polish(doc):
    replacements = {
        "EDUCACION": "EDUCACIÓN",
        "TECNOLOGICO": "TECNOLÓGICO",
        "PUBLICO": "PÚBLICO",
        "CONTRALMIRANTE": "CONTRALMIRANTE",
        "Tecnologias": "Tecnologías",
        "Informacion": "Información",
        "informacion": "información",
        "conexion": "conexión",
        "Conexion": "Conexión",
        "aplicacion": "aplicación",
        "Aplicacion": "Aplicación",
        "movil": "móvil",
        "Movil": "Móvil",
        "gestion": "gestión",
        "Gestion": "Gestión",
        "practicas": "prácticas",
        "Practicas": "Prácticas",
        "practica": "práctica",
        "Practica": "Práctica",
        "evaluacion": "evaluación",
        "Evaluacion": "Evaluación",
        "evaluaciones": "evaluaciones",
        "Evaluaciones": "Evaluaciones",
        "diseno": "diseño",
        "Diseno": "Diseño",
        "implementacion": "implementación",
        "Implementacion": "Implementación",
        "introduccion": "introducción",
        "Introduccion": "Introducción",
        "investigacion": "investigación",
        "Investigacion": "Investigación",
        "formulacion": "formulación",
        "Formulacion": "Formulación",
        "delimitacion": "delimitación",
        "Delimitacion": "Delimitación",
        "indice": "índice",
        "Indice": "Índice",
        "planeacion": "planeación",
        "Planeacion": "Planeación",
        "capitulo": "capítulo",
        "Capitulo": "Capítulo",
        "teorico": "teórico",
        "Teorico": "Teórico",
        "cientificas": "científicas",
        "Cientificas": "Científicas",
        "tecnologicas": "tecnológicas",
        "Tecnologicas": "Tecnológicas",
        "terminos": "términos",
        "Terminos": "Términos",
        "planificacion": "planificación",
        "Planificacion": "Planificación",
        "analisis": "análisis",
        "Analisis": "Análisis",
        "solucion": "solución",
        "Solucion": "Solución",
        "funcion": "función",
        "Funcion": "Función",
        "autenticacion": "autenticación",
        "Autenticacion": "Autenticación",
        "sesion": "sesión",
        "Sesion": "Sesión",
        "contrasena": "contraseña",
        "Contrasena": "Contraseña",
        "codigo": "código",
        "Codigo": "Código",
        "telefono": "teléfono",
        "Telefono": "Teléfono",
        "periodico": "periódico",
        "Periodico": "Periódico",
        "mensual": "mensual",
        "documentacion": "documentación",
        "Documentacion": "Documentación",
        "ubicacion": "ubicación",
        "Ubicacion": "Ubicación",
        "version": "versión",
        "Version": "Versión",
        "notificacion": "notificación",
        "Notificacion": "Notificación",
        "actualizacion": "actualización",
        "Actualizacion": "Actualización",
        "ano": "año",
        "Ano": "Año",
        "Peru": "Perú",
        "Tumbes - Peru": "Tumbes - Perú",
        "academico": "académico",
        "Academico": "Académico",
        "academica": "académica",
        "Academica": "Académica",
        "tecnica": "técnica",
        "Tecnica": "Técnica",
        "tecnico": "técnico",
        "Tecnico": "Técnico",
        "logica": "lógica",
        "Logica": "Lógica",
        "administracion": "administración",
        "Administracion": "Administración",
        "validacion": "validación",
        "Validacion": "Validación",
        "emision": "emisión",
        "Emision": "Emisión",
        "publicacion": "publicación",
        "Publicacion": "Publicación",
        "distribucion": "distribución",
        "Distribucion": "Distribución",
        "institucion": "institución",
        "Institucion": "Institución",
        "rapida": "rápida",
        "Rapida": "Rápida",
        "modulo": "módulo",
        "Modulo": "Módulo",
        "modulos": "módulos",
        "Modulos": "Módulos",
        "fisico": "físico",
        "Fisico": "Físico",
        "critico": "crítico",
        "Critico": "Crítico",
        "analitica": "analítica",
        "Analitica": "Analítica",
        "electronica": "electrónica",
        "Electronica": "Electrónica",
        "visualizacion": "visualización",
        "Visualizacion": "Visualización",
        "segun": "según",
        "Segun": "Según",
        "aun": "aún",
        "Aun": "Aún",
        "mas": "más",
        "Mas": "Más",
        "solo": "solo",
        "Dart": "Dart",
        "Flutter": "Flutter",
        "Supabase": "Supabase",
        "PostgreSQL": "PostgreSQL",
        "PracticApp": "PracticApp",
        "EFSRT": "EFSRT",
    }
    post_fixes = {
        "Problemás": "Problemas",
        "problemás": "problemas",
        "funciónal": "funcional",
        "Funciónal": "Funcional",
        "funciónales": "funcionales",
        "Funciónales": "Funcionales",
        "funciónes": "funciones",
        "Funciónes": "Funciones",
        "funcióna": "funciona",
        "Funcióna": "Funciona",
        "instituciónal": "institucional",
        "Instituciónal": "Institucional",
        "gestiónar": "gestionar",
        "Gestiónar": "Gestionar",
        "Aplicaciónes": "Aplicaciones",
        "aplicaciónes": "aplicaciones",
        "Transformacion": "Transformación",
        "transformacion": "transformación",
        "Definicion": "Definición",
        "definicion": "definición",
        "Fundamentacion": "Fundamentación",
        "fundamentacion": "fundamentación",
        "especificos": "específicos",
        "Especificos": "Específicos",
        "Capitulo": "Capítulo",
        "capitulo": "capítulo",
        "Se logro": "Se logró",
        "se logro": "se logró",
        "Se desarrollo": "Se desarrolló",
        "se desarrollo": "se desarrolló",
    }

    def replace_in_paragraph(paragraph):
        for run in paragraph.runs:
            text = run.text
            for old, new in replacements.items():
                text = text.replace(old, new)
            for old, new in post_fixes.items():
                text = text.replace(old, new)
            run.text = text

    for paragraph in doc.paragraphs:
        replace_in_paragraph(paragraph)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    replace_in_paragraph(paragraph)


def main():
    doc = Document()
    setup_styles(doc)
    header_footer(doc)
    add_title(doc)
    add_dedication_ack(doc)
    add_index(doc)
    chapter_1(doc)
    chapter_2(doc)
    chapter_3(doc)
    conclusions(doc)
    annexes(doc)
    apply_spanish_polish(doc)
    doc.save(OUT)
    print(OUT)


if __name__ == "__main__":
    main()
