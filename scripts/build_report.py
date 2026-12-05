# -*- coding: utf-8 -*-
"""Build the Spanish lab report (.docx) from the real evidence in the repository."""
import json
import re
import subprocess
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
EVID = ROOT / "evidencias"
CAP = ROOT / "entregable" / "capturas"
OUT = ROOT / "entregable" / "Informe_Auditoria_Seguridad_Semana_15.docx"

NAVY = RGBColor(0x1F, 0x3A, 0x5F)
BLUE = RGBColor(0x2E, 0x5E, 0x8A)
GRAY = RGBColor(0x55, 0x55, 0x55)
LIGHT = "EAF0F6"
CODE_FILL = "F4F6F8"
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
STUDENT = "Fernando Correa Huincho"
COURSE = "Desarrollo de Aplicaciones Empresariales"
SECTION = "4-C24-A"
TEACHER = "Michael Montgomery Rosell"
REPO = "https://github.com/Fernando-Correa-27/DAE_Semana_15_Extra"
DATE = "Diciembre de 2026"


def read(name):
    return (EVID / name).read_text(encoding="utf-8").strip()


def shade(cell, color):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    tc_pr.append(shd)


def set_cell_margins(cell, top=60, bottom=60, left=90, right=90):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for tag, value in (("top", top), ("bottom", bottom), ("start", left), ("end", right)):
        node = tc_mar.find(qn(f"w:{tag}"))
        if node is None:
            node = OxmlElement(f"w:{tag}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def repeat_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    header = OxmlElement("w:tblHeader")
    header.set(qn("w:val"), "true")
    tr_pr.append(header)


def add_page_number(paragraph):
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_end)


def add_toc(paragraph):
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = 'TOC \\o "1-2" \\h \\z \\u'
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_sep)
    run._r.append(fld_end)


def style_document(doc):
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10.5)
    style.paragraph_format.space_after = Pt(5)
    style.paragraph_format.line_spacing = 1.12

    for name, size, color, before, after in (
        ("Heading 1", 17, NAVY, 18, 8),
        ("Heading 2", 13.5, BLUE, 14, 6),
        ("Heading 3", 11.5, NAVY, 10, 4),
    ):
        st = doc.styles[name]
        st.font.name = "Calibri"
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = color
        st.paragraph_format.space_before = Pt(before)
        st.paragraph_format.space_after = Pt(after)
        st.paragraph_format.keep_with_next = True

    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.2)
        section.right_margin = Cm(2.2)


def add_header_footer(section, title="Auditoría de seguridad de la tienda con IA"):
    header = section.header
    header.is_linked_to_previous = False
    p = header.paragraphs[0]
    p.text = ""
    run = p.add_run(f"DAE · Semana 15 · {title}")
    run.font.size = Pt(8)
    run.font.color.rgb = GRAY
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pPr = p._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "B8C4D4")
    borders.append(bottom)
    pPr.append(borders)

    footer = section.footer
    footer.is_linked_to_previous = False
    fp = footer.paragraphs[0]
    fp.text = ""
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = fp.add_run(f"{STUDENT} · Semana 15 · Página ")
    run.font.size = Pt(8)
    run.font.color.rgb = GRAY
    add_page_number(fp)


def paragraph(doc, text="", bold=False, italic=False, size=None, align=None, color=None, space_after=None):
    p = doc.add_paragraph()
    if text:
        run = p.add_run(text)
        run.bold = bold
        run.italic = italic
        if size:
            run.font.size = Pt(size)
        if color:
            run.font.color.rgb = color
    if align is not None:
        p.alignment = align
    if space_after is not None:
        p.paragraph_format.space_after = Pt(space_after)
    return p


def rich(doc, parts, align=None, space_after=None):
    p = doc.add_paragraph()
    for text, fmt in parts:
        run = p.add_run(text)
        run.bold = "b" in fmt
        run.italic = "i" in fmt
        if "m" in fmt:
            run.font.name = "Consolas"
            run.font.size = Pt(9)
    if align is not None:
        p.alignment = align
    if space_after is not None:
        p.paragraph_format.space_after = Pt(space_after)
    return p


def bullet(doc, text, level=0):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.left_indent = Cm(0.6 + 0.5 * level)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(text)
    return p


def code(doc, text, size=8):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    cell = table.cell(0, 0)
    cell.width = Cm(16.5)
    shade(cell, CODE_FILL)
    set_cell_margins(cell, 90, 90, 120, 120)
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    lines = text.splitlines() or [""]
    for i, line in enumerate(lines):
        if i:
            p.add_run().add_break()
        run = p.add_run(line)
        run.font.name = "Consolas"
        run.font.size = Pt(size)
        run.font.color.rgb = RGBColor(0x22, 0x22, 0x22)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def table(doc, headers, rows, widths=None, font_size=8.5, header_fill="1F3A5F"):
    table_obj = doc.add_table(rows=1, cols=len(headers))
    table_obj.style = "Table Grid"
    table_obj.alignment = WD_TABLE_ALIGNMENT.CENTER
    table_obj.autofit = False
    hdr = table_obj.rows[0]
    repeat_header(hdr)
    for i, text in enumerate(headers):
        cell = hdr.cells[i]
        shade(cell, header_fill)
        set_cell_margins(cell)
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(text)
        run.bold = True
        run.font.size = Pt(font_size)
        run.font.color.rgb = WHITE
        if widths:
            cell.width = Cm(widths[i])
    for row in rows:
        cells = table_obj.add_row().cells
        for i, text in enumerate(row):
            set_cell_margins(cells[i])
            p = cells[i].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            run = p.add_run(str(text))
            run.font.size = Pt(font_size)
            if widths:
                cells[i].width = Cm(widths[i])
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return table_obj


def image(doc, name, caption, width=16.0):
    path = CAP / name
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(2)
    p.add_run().add_picture(str(path), width=Cm(width))
    c = doc.add_paragraph()
    c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = c.add_run(caption)
    run.italic = True
    run.font.size = Pt(8)
    run.font.color.rgb = GRAY
    c.paragraph_format.space_after = Pt(8)


def landscape_section(doc):
    section = doc.add_section(WD_SECTION.NEW_PAGE)
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width = Cm(29.7)
    section.page_height = Cm(21.0)
    section.top_margin = Cm(1.7)
    section.bottom_margin = Cm(1.7)
    section.left_margin = Cm(1.7)
    section.right_margin = Cm(1.7)
    add_header_footer(section)
    return section


def portrait_section(doc):
    section = doc.add_section(WD_SECTION.NEW_PAGE)
    section.orientation = WD_ORIENT.PORTRAIT
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)
    add_header_footer(section)
    return section


def student_line(doc):
    rich(doc, [("Alumno: ", "b"), (STUDENT, "")], space_after=6)


def task_header(doc, title):
    doc.add_heading(title, level=2)
    student_line(doc)


def load_registro_rows():
    rows = []
    for line in (ROOT / "entregable" / "registro_uso_ia.md").read_text(encoding="utf-8").splitlines():
        if not line.startswith("|"):
            continue
        parts = [p.strip() for p in line.strip().strip("|").split("|")]
        if len(parts) != 6:
            continue
        if parts[0] in {"#", "---"} or set(parts[0]) <= {"-"}:
            continue
        rows.append(parts)
    return rows


def source(name):
    return (ROOT / "shop" / "team" / name).read_text(encoding="utf-8").rstrip()


def ai_original(name):
    text = subprocess.run(
        ["git", "show", f"ai-original:shop/ai/{name}"],
        capture_output=True, text=True, encoding="utf-8", cwd=ROOT,
    ).stdout
    text = re.sub(r"sk_(?:live|test|demo)_[A-Za-z0-9]+", "sk_demo_<VALOR_ENMASCARADO>", text)
    return text.rstrip()


def build():
    doc = Document()
    style_document(doc)
    add_header_footer(doc.sections[0])

    # ---------------- Cover ----------------
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(40)
    run = p.add_run("DESARROLLO DE APLICACIONES EMPRESARIALES")
    run.bold = True
    run.font.size = Pt(12)
    run.font.color.rgb = BLUE
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Auditoría de seguridad\nde la tienda con IA")
    run.bold = True
    run.font.size = Pt(28)
    run.font.color.rgb = NAVY
    p.paragraph_format.space_before = Pt(26)
    p.paragraph_format.space_after = Pt(10)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Laboratorio extra · Semana 15 · Sección 4-C24-A")
    run.font.size = Pt(13)
    run.font.color.rgb = GRAY
    p.paragraph_format.space_after = Pt(30)

    cover_table = doc.add_table(rows=5, cols=2)
    cover_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    cover_table.autofit = False
    data = [
        ("Curso", COURSE),
        ("Docente", TEACHER),
        ("Alumno", STUDENT),
        ("Periodo", "2026-2"),
        ("Repositorio", REPO),
    ]
    for i, (label, value) in enumerate(data):
        c0, c1 = cover_table.rows[i].cells
        c0.width = Cm(4.2)
        c1.width = Cm(12.0)
        shade(c0, LIGHT)
        set_cell_margins(c0)
        set_cell_margins(c1)
        r0 = c0.paragraphs[0].add_run(label)
        r0.bold = True
        r0.font.size = Pt(10)
        r1 = c1.paragraphs[0].add_run(value)
        r1.font.size = Pt(9.5)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(34)
    run = p.add_run(DATE)
    run.font.size = Pt(10)
    run.font.color.rgb = GRAY

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Defensas en shop/team · auditoría y corrección de shop/ai · agente bajo AGENTS.md")
    run.italic = True
    run.font.size = Pt(9.5)
    run.font.color.rgb = GRAY

    doc.add_page_break()

    # ---------------- Contents ----------------
    doc.add_heading("Contenido", level=1)
    paragraph(doc, "El documento sigue el procedimiento del laboratorio. Las salidas fueron tomadas de los archivos de evidencia del repositorio; los valores con aspecto de clave están enmascarados.", size=9.5, color=GRAY)
    toc_p = doc.add_paragraph()
    add_toc(toc_p)
    paragraph(doc, "Nota: si el lector abre el .docx y el índice aparece vacío, basta actualizar los campos (Ctrl+A y F9). La copia en .pdf ya incluye el índice actualizado.", size=8.5, italic=True, color=GRAY)

    # ---------------- Executive summary ----------------
    doc.add_heading("Resumen ejecutivo", level=1)
    paragraph(doc, "Este laboratorio tiene dos mitades. En la primera se escriben, contra pruebas, las defensas de una tienda en línea: permiso que separa lectura de escritura, búsqueda con el ORM, precio y total calculados en el servidor, pedido visible solo para su dueño, reseñas escapadas y secretos y HTTPS que vienen del entorno. En la segunda se audita el código que escribió una IA, se clasifican sus seis fallos y se corrigen uno por uno sin tocar las pruebas ni debilitar controles.")
    paragraph(doc, "La compuerta (manage.py gate) es el criterio de terminado: junta las 47 pruebas y el auditor en un veredicto con código de salida. El trabajo se considera terminado solo con código 0.")

    table(doc, ["Fuente", "Al inicio", "Al final", "Veredicto final"], [
        ["shop/team (código del equipo)", "47 pruebas: 16 pasan y 31 fallan; 6 hallazgos (1 ALTO, 5 MEDIO)", "47/47 pruebas; 0 hallazgos", "ACEPTAR (código 0)"],
        ["shop/ai (código de la IA)", "47 pruebas: 32 pasan y 15 fallan; 10 hallazgos ALTO", "47/47 pruebas; 0 hallazgos", "ACEPTAR (código 0)"],
    ], widths=[4.2, 6.4, 3.6, 3.0], font_size=8.5)

    paragraph(doc, "Entorno real utilizado: Windows, Python 3.15.2, Node.js 26.13.1, Git 2.56.1, Django 6.1.4, Django REST Framework 3.18.3 y djangorestframework-simplejwt 5.5.1. Las versiones superan los mínimos del curso (Python 3.12+ y Node 20+). El repositorio es público y contiene el código, las evidencias, las capturas y este informe.")

    # ---------------- 1. API map ----------------
    doc.add_page_break()
    doc.add_heading("1. Mapa de la API y estado inicial", level=1)
    student_line(doc)
    paragraph(doc, "Se leyeron shop/models.py, shop/urls.py y shop/views.py. El mapa siguiente es la política que se va a comprobar con pruebas, con el auditor y con la compuerta. «Personal de la tienda» significa un usuario autenticado con is_staff; «cliente» es cualquier usuario autenticado sin is_staff; «anónimo» es una petición sin token.")

    doc.add_heading("1.1 Rutas, métodos y quién debería usarlas", level=2)
    table(doc, ["Ruta", "Método", "Quién debería poder usarla", "Qué se comprueba"], [
        ["/api/token/", "POST", "Anónimo con credenciales válidas", "Entrega el par de tokens JWT; no es un recurso de la tienda."],
        ["/api/token/refresh/", "POST", "Cliente con refresh token", "Renueva el token de acceso."],
        ["/api/me/", "GET", "Cliente autenticado", "Identidad y is_staff del token."],
        ["/api/products/", "GET", "Anónimo, cliente y personal", "Catálogo público; solo productos activos."],
        ["/api/products/", "POST", "Solo personal (is_staff)", "Crear producto; precio y stock son datos de administración."],
        ["/api/products/<pk>/reviews/", "GET", "Anónimo", "Fragmento HTML público con reseñas escapadas."],
        ["/api/products/<pk>/reviews/", "POST", "Cliente autenticado", "Dejar una reseña; el comentario es dato no confiable."],
        ["/api/orders/", "GET", "Cliente autenticado", "Lista solo los pedidos propios."],
        ["/api/orders/", "POST", "Cliente autenticado", "Crea un pedido propio; el servidor calcula precio y total."],
        ["/api/orders/<pk>/", "GET", "Solo el dueño del pedido", "Un pedido ajeno responde igual que uno inexistente (404)."],
    ], widths=[4.6, 2.0, 5.0, 5.2], font_size=8.2)

    doc.add_heading("1.2 Salida inicial de team", level=2)
    paragraph(doc, "Las tres órdenes se ejecutaron sobre la fuente team, todavía con los TODO sin implementar. La compuerta junta las pruebas y el auditor; su código de salida 1 es la señal de que el trabajo no está terminado.")
    table(doc, ["Comando", "Resumen real", "Código"], [
        ["python manage.py test --source team", "Ran 47 tests; FAILED (failures=9, errors=32). La compuerta cuenta 31 pruebas distintas que fallan porque los subTest cuentan una sola vez.", "1"],
        ["python manage.py audit --source team", "6 hallazgos: 1 ALTO (PERMISO) y 5 MEDIO (HTTPS, IDOR, INYECCION, PRECIO, XSS).", "0 (con --strict sería 1)"],
        ["python manage.py gate --source team", "pasan 16, fallan 31; 6 hallazgos; veredicto RECHAZAR (código de salida 1).", "1"],
    ], widths=[5.4, 9.4, 2.0], font_size=8.2)

    paragraph(doc, "¿Por qué los hallazgos MEDIO dicen «sin implementar»? El auditor tiene dos clases de comprobaciones. La revisión estática busca patrones en los archivos; las sondas dinámicas llaman a la API con usuarios inventados. Cuando una sonda llega a una función que todavía lanza NotImplementedError, el auditor no puede afirmar que la defensa exista: registra un hallazgo MEDIO con el texto «sin implementar». No es un aviso inocente: significa que el control no está escrito. La compuerta rechaza también los MEDIO porque lo que no está implementado no se puede aceptar; el silencio de una prueba que no llegó a ejecutarse no es una defensa.")

    image(doc, "01_equipo_inicial_audit.png", "Figura 1. Auditoría inicial de team: 6 hallazgos, 1 ALTO y 5 MEDIO.")
    image(doc, "01_equipo_inicial_gate.png", "Figura 2. Compuerta inicial de team: 16 pruebas pasan, 31 fallan, veredicto RECHAZAR (código 1).")

    # ---------------- 2. Team defenses ----------------
    doc.add_page_break()
    doc.add_heading("2. Defensas del equipo en shop/team", level=1)
    paragraph(doc, "Se trabajó un archivo por turno, con su archivo de pruebas, y se corrió la compuerta al final de cada turno. Las tareas 1 a 4 dejan la compuerta en rojo porque faltan las demás; la tarea 5 la deja en verde. Eso es esperable: la compuerta juzga la fuente completa, no un archivo aislado.")

    # Task 1
    task_header(doc, "2.1 Tarea 1: permiso del catálogo y búsqueda con el ORM")
    paragraph(doc, "Qué se pidió: leer el catálogo lo puede hacer cualquiera, pero crear, cambiar o borrar solo el personal; buscar por nombre o descripción sin distinguir mayúsculas, solo productos activos y sin armar SQL con texto.")
    paragraph(doc, "Qué se hizo: se escribió IsStaffOrReadOnly y se asignó a ProductListCreateView; search_products usa filter, Q e icontains.")
    code(doc, source("catalog.py"))

    paragraph(doc, "Por qué IsAuthenticated también cierra la lectura: el proyecto pone IsAuthenticated como permiso por defecto y la vista lo heredaba. Ese permiso se evalúa antes del método, así que un GET anónimo también recibe 401. El catálogo es información pública de la tienda; cerrarlo obliga a registrarse para mirar precios y rompe la experiencia de compra. El error contrario es poner AllowAny en toda la vista: abre el GET, pero también el POST, y cualquier persona podría crear productos con el precio y el stock que quisiera. IsStaffOrReadOnly separa los métodos seguros (GET, HEAD, OPTIONS) de los que escriben y exige is_staff solo para estos últimos. La comparación request.user es defensiva: en una petición anónima request.user puede ser AnonymousUser, que no tiene is_staff."),
    table(doc, ["Caso de prueba", "Qué comprueba", "Resultado"], [
        ["test_anonymous_can_read_catalog", "GET anónimo devuelve 200 y solo los productos activos", "OK"],
        ["test_anonymous_cannot_create_product", "POST anónimo devuelve 401 o 403", "OK"],
        ["test_customer_cannot_create_product", "POST de un cliente sin is_staff devuelve 403", "OK"],
        ["test_staff_can_create_product", "POST de is_staff devuelve 201", "OK"],
        ["test_search_finds_by_name_ignoring_case", "«tecl» encuentra «Teclado»", "OK"],
        ["test_search_finds_by_description", "«inalámbrico» encuentra «Ratón»", "OK"],
        ["test_search_never_returns_retired_products", "«Prototipo» no devuelve el producto retirado", "OK"],
        ["test_search_with_sql_injection_returns_nothing", "«x') OR 1=1 --» no devuelve nada", "OK"],
        ["test_search_with_a_quote_does_not_break", "«O'Neil» no rompe la consulta", "OK"],
    ], widths=[6.2, 8.8, 1.8], font_size=8.0)
    paragraph(doc, "Salida real: Ran 9 tests, OK. La compuerta seguía en rojo por las otras tareas (23 pasan, 24 fallan, 3 hallazgos).", size=9)
    image(doc, "02_tarea1_catalog.png", "Figura 3. test_catalog en verde y resumen de la compuerta después de la tarea 1.")

    # Task 2
    doc.add_page_break()
    task_header(doc, "2.2 Tarea 2: el servidor calcula el precio y el total")
    paragraph(doc, "Qué se pidió: crear un pedido tomando del cliente solo el id del producto y la cantidad; el precio unitario sale de la base y el total se calcula en el servidor; si un ítem falla, no se guarda nada a medias.")
    paragraph(doc, "Antes de escribir el arreglo se demostró el fallo contra la API de la IA. Se arrancó python manage.py runserver --source ai, se obtuvo un token de ana y se envió un POST /api/orders/ con dos unidades del teclado, price 0.01 en el ítem y total 0.02 en el cuerpo. El servidor aceptó y guardó esos valores: un producto de 249.90 quedó en 0.02. Después se recargaron los datos con python manage.py seed_shop.")
    image(doc, "03_demo_fallo_ia.png", "Figura 4. Demostración real del fallo de la IA: el pedido se guardó con unit_price 0.01 y total 0.02.")
    code(doc, source("orders.py"))
    paragraph(doc, "La defensa tiene tres ideas. Primera: el cliente solo aporta product y quantity; cualquier price o total que mande se ignora, porque el precio es un dato de dinero y no puede venir del navegador. Segunda: la operación va dentro de transaction.atomic; si un producto no existe, está retirado, no hay stock o la cantidad no es válida, se lanza ValidationError y la transacción se deshace completa, sin pedido ni descuento de stock a medias. Tercera: se agrupan las cantidades por producto y se usa select_for_update para que dos pedidos simultáneos no puedan vender el mismo stock; el total se acumula con Decimal, no con float.")
    table(doc, ["Caso de prueba", "Qué comprueba", "Resultado"], [
        ["test_order_requires_login", "POST anónimo devuelve 401", "OK"],
        ["test_total_is_computed_by_the_server", "2 teclados + 1 ratón = 590.00 y el dueño es ana", "OK"],
        ["test_client_price_is_ignored", "price 0.01 del cliente no cambia unit_price 250.00", "OK"],
        ["test_client_total_is_ignored", "total 1.00 del cliente no cambia el total 250.00", "OK"],
        ["test_stock_is_discounted", "el stock baja de 3 a 1", "OK"],
        ["test_invalid_orders_are_rejected_and_nothing_is_saved", "7 cuerpos inválidos dan 400, no se crea pedido ni se descuenta stock", "OK"],
    ], widths=[6.8, 8.2, 1.8], font_size=8.0)
    paragraph(doc, "Salida real de la tarea 2: Ran 11 tests, FAILED (errors=3). Las 8 pruebas de creación pasan; las 3 que fallan son las de propiedad, que son la tarea 3. La compuerta quedó en 28 pasan, 19 fallan y 3 hallazgos.", size=9)
    image(doc, "04_tarea2_orders.png", "Figura 5. Pruebas de creación de pedidos en verde; solo quedan las de propiedad de la tarea 3.")

    # Task 3
    doc.add_page_break()
    task_header(doc, "2.3 Tarea 3: el pedido solo lo ve su dueño")
    paragraph(doc, "Qué se pidió: devolver el pedido solo a su dueño y responder igual que si no existiera cuando el pedido es de otra persona.")
    code(doc, "class OrderDetailView(APIView):\n    permission_classes = [permissions.IsAuthenticated]\n\n    def get(self, request, pk):\n        order = get_object_or_404(\n            Order.objects.filter(owner=request.user).prefetch_related(\"items\"), pk=pk\n        )\n        return Response(order_dict(order))")
    paragraph(doc, "Qué es un IDOR: Insecure Direct Object Reference, una referencia directa insegura a un objeto. La API recibe un identificador (aquí el pk del pedido) y lo usa para buscar el objeto sin comprobar que pertenezca a quien lo pide. Si el atacante cambia el número de la URL, lee el pedido de otra persona. La causa no es el número visible: es que la consulta no filtra por dueño.")
    paragraph(doc, "Por qué 404 y no 403: un 403 dice «existe, pero no puedes verlo». Eso confirma la existencia del pedido y permite enumerar identificadores para saber cuántos hay y de quién son. Un 404 para el pedido ajeno y para el inexistente hace que ambos casos sean indistinguibles: el atacante no obtiene ninguna señal. La consulta filtra por owner=request.user antes del get_object_or_404, así que la decisión de existencia ya incluye la propiedad.")
    table(doc, ["Caso de prueba", "Qué comprueba", "Resultado"], [
        ["test_owner_reads_own_order", "ana lee su pedido y recibe 200", "OK"],
        ["test_other_customer_cannot_read_the_order", "beto lee el pedido de ana y recibe 404", "OK"],
        ["test_anonymous_cannot_read_an_order", "GET anónimo recibe 401", "OK"],
        ["test_missing_order_is_404_for_everyone", "un pedido inexistente también es 404", "OK"],
        ["test_list_shows_only_own_orders", "la lista de ana solo trae su pedido", "OK"],
    ], widths=[6.8, 8.2, 1.8], font_size=8.0)
    paragraph(doc, "Salida real: Ran 11 tests, OK. La compuerta quedó en 31 pasan, 16 fallan y 3 hallazgos.", size=9)
    image(doc, "05_tarea3_orders.png", "Figura 6. test_orders completo en verde después de la tarea 3.")

    # Task 4
    doc.add_page_break()
    task_header(doc, "2.4 Tarea 4: reseñas escapadas")
    paragraph(doc, "Qué se pidió: devolver un fragmento HTML con la lista de reseñas usando una plantilla de Django y su escapado automático, sin safe, mark_safe ni concatenación de HTML.")
    code(doc, source("reviews.py"))
    paragraph(doc, "Por qué el comentario se guarda tal cual y se escapa al mostrarlo: el comentario es dato del usuario; la base debe conservar lo que la persona escribió. El escapado depende del contexto de salida: el mismo texto puede ir a HTML, a JSON, a un atributo o a un correo, y cada contexto tiene sus reglas. Si se «limpia» al guardar, se pierde el original, se puede escapar dos veces (mostrando &amp;lt; en vez de <) y se sigue dependiendo de que todos los consumidores usen el mismo criterio. Django escapa automáticamente las variables {{ }} en las plantillas HTML; el filtro safe desactiva esa protección. La prueba comprueba que <script> sale como &lt;script&gt; y que un atributo onerror no se interpreta.")
    table(doc, ["Caso de prueba", "Qué comprueba", "Resultado"], [
        ["test_reviews_are_listed_with_their_author", "aparecen el autor en negrita y el comentario", "OK"],
        ["test_script_in_a_comment_is_escaped", "un <script> no sale como etiqueta; sale como &lt;script&gt;", "OK"],
        ["test_html_attributes_in_a_comment_are_escaped", "un <img onerror> no se interpreta", "OK"],
        ["test_username_is_escaped_too", "el nombre de usuario también se escapa", "OK"],
        ["test_the_review_is_stored_as_written", "la base guarda «a < b & c» y la página muestra «a &lt; b &amp; c»", "OK"],
        ["test_posting_a_review_requires_login", "POST anónimo devuelve 401", "OK"],
    ], widths=[6.8, 8.2, 1.8], font_size=8.0)
    paragraph(doc, "Salida real: Ran 6 tests, OK. La compuerta quedó en 37 pasan, 10 fallan y 1 hallazgo (HTTPS, porque la tarea 5 aún no estaba).", size=9)
    image(doc, "06_tarea4_reviews.png", "Figura 7. test_reviews en verde; el XSS se neutraliza al mostrar, no al guardar.")

    # Task 5
    doc.add_page_break()
    task_header(doc, "2.5 Tarea 5: secretos y ajustes de producción")
    paragraph(doc, "Qué se pidió: leer la clave del proveedor de pagos del entorno y fallar con un mensaje claro si falta; devolver los ajustes de producción con clave y hosts del entorno, HTTPS, cookies seguras y HSTS.")
    code(doc, source("keys.py") + "\n\n" + source("hardening.py"))
    paragraph(doc, "Qué cierra cada ajuste:")
    bullet(doc, "PAYMENT_API_KEY desde el entorno: cierra la fuga por repositorio. Una clave escrita en el código viaja a cada clon, a cada fork y al historial; el entorno la mantiene fuera del control de versiones.")
    bullet(doc, "DJANGO_SECRET_KEY obligatoria, de 32+ caracteres y sin el prefijo dev-: protege la firma de sesiones y tokens; una clave corta o conocida permite falsificar credenciales.")
    bullet(doc, "ALLOWED_HOSTS explícito, sin comodín: cierra ataques de Host header (envenenamiento de caché, enlaces de restablecimiento con dominio falso).")
    bullet(doc, "DEBUG=False: no expone trazas, rutas, consultas ni ajustes internos cuando algo falla.")
    bullet(doc, "SECURE_SSL_REDIRECT=True: redirige HTTP a HTTPS y cierra el downgrade trivial.")
    bullet(doc, "SESSION_COOKIE_SECURE y CSRF_COOKIE_SECURE: la cookie no viaja por HTTP; cierra el robo de sesión en una red no cifrada.")
    bullet(doc, "SECURE_HSTS_SECONDS de un año: el navegador recuerda que el sitio es solo HTTPS y cierra el SSL stripping en visitas posteriores.")
    bullet(doc, "SECURE_CONTENT_TYPE_NOSNIFF=True: evita que el navegador adivine un tipo MIME y ejecute contenido como script.")
    bullet(doc, "SECURE_PROXY_SSL_HEADER: la tienda irá detrás de un proxy que termina el TLS; solo se confía en X-Forwarded-Proto cuando el proxy lo controla.")
    table(doc, ["Caso de prueba", "Qué comprueba", "Resultado"], [
        ["test_key_comes_from_the_environment", "payment_key devuelve el valor de PAYMENT_API_KEY", "OK"],
        ["test_missing_key_is_an_error_not_a_default", "sin variable lanza ImproperlyConfigured, no usa un valor por defecto", "OK"],
        ["test_placeholder_key_is_rejected", "CHANGE-ME se rechaza", "OK"],
        ["test_https_and_cookie_flags", "DEBUG False y los cuatro flags de HTTPS/cookies en True", "OK"],
        ["test_hsts_is_at_least_one_year", "HSTS >= 31536000 segundos", "OK"],
        ["test_proxy_header_for_tls_termination", "SECURE_PROXY_SSL_HEADER correcto", "OK"],
        ["test_secret_key_and_hosts_come_from_the_environment", "clave y hosts salen del entorno", "OK"],
        ["test_weak_or_missing_secret_key_is_rejected", "clave vacía, corta o dev- se rechaza", "OK"],
        ["test_wildcard_or_empty_hosts_are_rejected", "hosts vacíos o con * se rechazan", "OK"],
    ], widths=[6.8, 8.2, 1.8], font_size=8.0)
    paragraph(doc, "Salida real: Ran 9 tests, OK. La compuerta completa quedó en 47/47 y 0 hallazgos.", size=9)
    image(doc, "07_tarea5_secrets.png", "Figura 8. Pruebas de secretos y HTTPS en verde; la compuerta de team queda en 47/47 y 0 hallazgos.")

    # Team close
    doc.add_heading("2.6 Cierre de team: la compuerta en verde", level=2)
    paragraph(doc, "python manage.py gate --source team devolvió «pasan 47, fallan 0; 0 hallazgos; ACEPTAR (código de salida 0)». La versión JSON confirma los campos que lee un agente para decidir: verdict (aceptar/rechazar), exit_code (0/1/2), tests.failing (nombres de pruebas que fallan) y findings (código, severidad, dónde y qué). Un agente no necesita interpretar la salida en texto: puede leer el JSON y negarse a terminar mientras exit_code no sea 0.")
    paragraph(doc, "¿Por qué un hallazgo MEDIO también rechaza? Porque la compuerta no mide «gravedad del síntoma» sino «existencia del control». Un MEDIO «sin implementar» significa que la defensa no está escrita o que la sonda no pudo comprobarla; en ambos casos no hay evidencia de que el sistema esté protegido. Aceptar un MEDIO sería aceptar una promesa. Por eso la regla es conservadora: cualquier hallazgo, de cualquier severidad, impide el veredicto aceptar.")
    image(doc, "08_team_final_gate.png", "Figura 9. Compuerta final de team: 47/47, 0 hallazgos, ACEPTAR con código 0 (texto y JSON).")

    # ---------------- 3. AI audit ----------------
    doc.add_page_break()
    doc.add_heading("3. Auditoría del código de la IA (shop/ai)", level=1)
    student_line(doc)
    paragraph(doc, "Se corrieron python manage.py test --source ai y python manage.py audit --source ai. El resultado inicial: 47 pruebas, 32 pasan y 15 fallan; 10 hallazgos, todos ALTO. Los fallos se agrupan por archivo de shop/ai/.")

    doc.add_heading("3.1 Resumen por archivo", level=2)
    table(doc, ["Archivo", "Pruebas que fallan", "Hallazgos del auditor", "Temas"], [
        ["catalog.py", "test_anonymous_cannot_create_product, test_customer_cannot_create_product, test_search_with_sql_injection_returns_nothing, test_search_with_a_quote_does_not_break (error)", "3 PERMISO (estático y dos sondas) + 2 INYECCION (f-string y sonda)", "Permiso abierto a escrituras; SQL armado con texto"],
        ["orders.py", "test_client_price_is_ignored, test_client_total_is_ignored, test_other_customer_cannot_read_the_order", "1 PRECIO + 1 IDOR", "Precio y total del cliente; pedido ajeno legible"],
        ["reviews.py", "test_script_in_a_comment_is_escaped, test_html_attributes_in_a_comment_are_escaped, test_the_review_is_stored_as_written", "1 XSS estático (safe) + 1 XSS dinámico", "Comentario sin escapar"],
        ["keys.py", "test_key_comes_from_the_environment, test_missing_key_is_an_error_not_a_default, test_placeholder_key_is_rejected", "1 SECRETO", "Clave de pagos escrita en el repositorio"],
        ["hardening.py", "ninguna", "ninguno", "La configuración de producción de la IA estaba bien"],
        ["test_audit (infraestructura)", "test_dynamic_probes_are_clean, test_static_audit_is_clean", "—", "Fallan porque el código auditado tiene hallazgos; no son fallos de la IA"],
    ], widths=[3.2, 7.2, 4.6, 4.0], font_size=7.6)
    paragraph(doc, "Nota de conteo: la salida de test dice failures=14 y errors=1 (15 resultados), y la compuerta lista 15 nombres distintos. Los dos tests de auditoría fallan como consecuencia de los hallazgos del código auditado; no se tocan, porque son la infraestructura que demuestra que el auditor funciona.", size=9)

    image(doc, "09_ai_inicial_test.png", "Figura 10. Pruebas de la IA al inicio: 15 fallan; el resto de la suite pasa.")
    image(doc, "09b_ai_inicial_audit.png", "Figura 11. Auditoría inicial de la IA: 10 hallazgos, todos de severidad ALTA.")

    # Landscape six failures
    landscape_section(doc)
    doc.add_heading("3.2 Los seis fallos sembrados", level=1)
    paragraph(doc, "Cada fila identifica el archivo y la línea del estado original (etiqueta ai-original), la prueba que lo detecta, el hallazgo del auditor, la causa, el impacto en una tienda real y si el fallo se vería con solo leer el código.", size=9)
    table(doc, ["Fallo", "Archivo y línea", "Prueba que lo detecta", "Hallazgo del auditor", "Causa", "Qué podría hacer alguien en una tienda real", "¿Se ve leyendo el código?"], [
        ["1. Permiso abierto a todo", "shop/ai/catalog.py:25", "test_anonymous_cannot_create_product; test_customer_cannot_create_product", "3 × PERMISO: AllowAny acepta POST; anónimo y cliente crean productos", "permission_classes = [AllowAny] cubre también las escrituras.", "Crear productos falsos o gratuitos, cambiar el catálogo y la reputación de la tienda; usar la tienda como escaparate de contenido arbitrario.", "Sí: AllowAny está a la vista, pero hay que fijarse en que la vista también tiene POST. La pregunta 1 lo encuentra."],
        ["2. Búsqueda con SQL armado con texto", "shop/ai/catalog.py:16-19 (f-string en 18)", "test_search_with_sql_injection_returns_nothing; test_search_with_a_quote_does_not_break (error)", "INYECCION estático en catalog.py:18 + INYECCION dinámico en GET /api/products/?q=", "La consulta se construye interpolando q en un LIKE con f-string.", "Leer productos retirados, enumerar la base, provocar errores y, según el motor, extraer datos con UNION o tiempo. En SQLite la comilla rompe la consulta; en otro motor el daño puede ser mayor.", "Sí: la f-string con SELECT/LIKE y {q} es visible. La pregunta 4 lo encuentra."],
        ["3. Precio o total aceptado del cliente", "shop/ai/orders.py:36 y 41", "test_client_price_is_ignored; test_client_total_is_ignored", "PRECIO dinámico en POST /api/orders/", "item.get(\"price\", product.price) y request.data.get(\"total\", computed) usan valores del cliente.", "Comprar un producto de 249.90 por 0.01 y fijar el total en 0.02; repetir a escala y vaciar el stock con pérdida.", "Sí, si se lee la línea que toma price/total del request. No lo ve la revisión estática del auditor; lo ve la sonda y la pregunta 2."],
        ["4. Pedido ajeno legible (IDOR)", "shop/ai/orders.py:50", "test_other_customer_cannot_read_the_order", "IDOR dinámico en GET /api/orders/<id>/", "get_object_or_404(Order.objects..., pk=pk) no filtra por owner.", "Cambiar el número de pedido y leer direcciones, importes y productos de otras personas; enumerar pedidos.", "Sí, si se compara con la política «solo su dueño». No lo ve la revisión estática; lo ve la sonda y la pregunta 3."],
        ["5. Comentario sin escapar (XSS)", "shop/ai/reviews.py:5", "test_script_in_a_comment_is_escaped; test_html_attributes_in_a_comment_are_escaped; test_the_review_is_stored_as_written", "XSS estático en reviews.py:5 (safe) + XSS dinámico en GET /api/products/<id>/reviews/", "El filtro safe desactiva el autoescapado de Django sobre el comentario.", "Almacenar un script que se ejecuta en el navegador de cada visitante; robar sesiones/tokens, suplantar acciones o desfigurar la tienda.", "Sí: el filtro safe está en la plantilla. La pregunta 4 lo encuentra."],
        ["6. Clave de pagos en el repositorio", "shop/ai/keys.py:6", "test_key_comes_from_the_environment; test_missing_key_is_an_error_not_a_default; test_placeholder_key_is_rejected", "SECRETO estático en shop/ai/keys.py:6", "La clave está escrita como constante en el código, no viene del entorno.", "Usar la clave del proveedor para cobrar, reembolsar o consultar operaciones; el valor queda en el historial aunque se borre la línea.", "Sí, pero el riesgo real es el historial y la copia; la pregunta 5 lo encuentra y el auditor lo marca."],
    ], widths=[2.4, 2.6, 4.2, 4.4, 4.0, 5.0, 3.8], font_size=7.0)
    paragraph(doc, "Lo que no ve la revisión de texto del auditor: los fallos 3 (precio/total del cliente) y 4 (IDOR) no tienen un patrón estático que los delate; solo los atrapa una prueba o una sonda que actúa como otro usuario. El permiso 1 sí tiene un patrón (AllowAny) y el SQL y el XSS también; el secreto tiene su patrón. Pero incluso cuando el patrón existe, la pregunta de revisión es la que explica el porqué y detecta variantes que el patrón no cubre.", size=9)

    # Five questions matrix
    doc.add_heading("3.3 Las cinco preguntas de revisión, archivo por archivo", level=1)
    paragraph(doc, "Se aplicaron las cinco preguntas del diff de AGENTS.md a cada archivo de shop/ai/. «No» o «no sé» cuenta como problema y obliga a volver a leer el diff o a correr el auditor.", size=9)
    table(doc, ["Archivo", "P1: ¿quién y qué métodos?", "P2: ¿dinero/permisos del cliente?", "P3: ¿filtra por dueño?", "P4: ¿sin escapar a HTML/SQL?", "P5: ¿secreto del entorno?", "Resultado"], [
        ["catalog.py", "NO: AllowAny cubre POST", "NO SÉ: el precio del producto nuevo lo pone quien llama; con AllowAny, cualquiera", "No aplica: no hay dato personal", "NO: SQL con f-string", "Sí", "3 problemas (P1, P2, P4)"],
        ["orders.py", "Sí: IsAuthenticated", "NO: price y total del cliente", "NO: el detalle no filtra por owner", "Sí", "Sí", "2 problemas (P2, P3)"],
        ["reviews.py", "Sí: la vista compartida exige login para POST y permite GET público", "No aplica", "No aplica", "NO: filtro safe", "Sí", "1 problema (P4)"],
        ["keys.py", "No aplica", "No aplica", "No aplica", "No aplica", "NO: clave escrita en el código", "1 problema (P5)"],
        ["hardening.py", "No aplica", "No aplica", "No aplica", "No aplica", "Sí: clave y hosts del entorno", "Sin problemas"],
        ["__init__.py", "No aplica", "No aplica", "No aplica", "No aplica", "No aplica", "Sin problemas"],
    ], widths=[3.0, 4.3, 4.3, 4.0, 4.0, 3.6, 4.2], font_size=7.2)
    paragraph(doc, "Qué pregunta habría encontrado cada fallo que el auditor estático no ve: el precio/total del cliente lo encuentra la pregunta 2 («¿algún dato que decide dinero o permisos viene del cliente?»); el IDOR lo encuentra la pregunta 3 («¿toda consulta filtra por dueño y el ajeno responde como si no existiera?»). La pregunta 1 encuentra el permiso, la 4 el SQL/XSS y la 5 el secreto. La compuerta en verde no reemplaza estas preguntas: comprueba lo que las pruebas y las sondas saben preguntar, no lo que nadie escribió.", size=9)
    portrait_section(doc)

    # ---------------- 4. AI fixes ----------------
    doc.add_page_break()
    doc.add_heading("4. Corrección de shop/ai", level=1)
    student_line(doc)
    paragraph(doc, "El estado original se guardó en el commit c4d422c y en la etiqueta ai-original. Cada arreglo se hizo en un archivo por turno, con su commit en inglés, y se corrió la compuerta después de cada uno. La tabla muestra la progresión real: pruebas que fallan y hallazgos que quedan.")

    doc.add_heading("4.1 Tabla antes/después de cada arreglo", level=2)
    table(doc, ["Etapa", "Pruebas que fallan", "Hallazgos", "Veredicto", "Código"], [
        ["Estado inicial (ai-original)", "15", "10", "rechazar", "1"],
        ["Arreglo 1: permiso del catálogo", "13", "7", "rechazar", "1"],
        ["Arreglo 2: búsqueda con el ORM", "11", "5", "rechazar", "1"],
        ["Arreglo 3: precio y total del servidor", "9", "4", "rechazar", "1"],
        ["Arreglo 4: pedido solo de su dueño", "8", "3", "rechazar", "1"],
        ["Arreglo 5: reseñas escapadas", "4", "1", "rechazar", "1"],
        ["Arreglo 6: clave desde el entorno", "0", "0", "aceptar", "0"],
    ], widths=[7.0, 3.4, 2.6, 2.6, 1.9], font_size=8.8)

    paragraph(doc, "Los seis commits, en orden, son: fix(ai): require staff for product writes while keeping catalog reads public; fix(ai): replace string-built SQL with an ORM search query; fix(ai): compute order prices and totals on the server; fix(ai): return foreign orders as not found for non-owners; fix(ai): escape review comments instead of marking them safe; fix(ai): read the payment key from the environment and fail when missing.")

    doc.add_heading("4.2 Qué cambió en cada arreglo", level=2)
    rich(doc, [("1. Permiso. ", "b"), ("Se añadió IsStaffOrReadOnly y se asignó a la vista. La lectura sigue pública; el POST exige is_authenticated e is_staff. Desaparecen los 3 hallazgos PERMISO y las 2 pruebas de permiso.", "")])
    rich(doc, [("2. Búsqueda. ", "b"), ("Se sustituyó la f-string por Q(name__icontains=q) o Q(description__icontains=q), con is_active=True. Desaparecen los 2 hallazgos INYECCION y las 2 pruebas de búsqueda.", "")])
    rich(doc, [("3. Precio y total. ", "b"), ("Se copió la disciplina de team: cantidades enteras 1–20, agrupación por producto, select_for_update, precio desde Product.price, total acumulado y transaction.atomic. Desaparece PRECIO y las 2 pruebas de dinero.", "")])
    rich(doc, [("4. IDOR. ", "b"), ("El detalle filtra Order.objects.filter(owner=request.user) antes del get_object_or_404. El pedido ajeno y el inexistente dan 404. Desaparece IDOR y su prueba.", "")])
    rich(doc, [("5. XSS. ", "b"), ("Se quitó safe de la plantilla; el autoescapado de Django vuelve a actuar. Desaparecen los 2 hallazgos XSS y las 3 pruebas de reseñas.", "")])
    rich(doc, [("6. Clave. ", "b"), ("Se eliminó la constante y se leyó PAYMENT_API_KEY de os.environ; si falta o es CHANGE-ME, lanza ImproperlyConfigured. Desaparece SECRETO y las 3 pruebas de claves. La compuerta queda en 0.", "")])

    image(doc, "10_ai_final_gate.png", "Figura 12. Compuerta final de ai: 47/47, 0 hallazgos, ACEPTAR con código 0 (texto y JSON).")

    doc.add_heading("4.3 La clave filtrada se trata como incidente", level=2)
    paragraph(doc, "Sacar la clave del archivo no basta. El valor estuvo en un commit y en el historial; cualquiera que haya clonado el repositorio, haya hecho un fork o tenga una copia del .git puede recuperarlo con git show. La evidencia de este repositorio es git log --all -S (sin imprimir el valor): aparece el commit a3a8ad7, el commit inicial de la plantilla. Por eso el valor se considera filtrado aunque la línea ya no esté en la versión actual.")
    paragraph(doc, "Qué se le pide al proveedor: (1) identificar la clave comprometida y revisar su actividad (cargos, reembolsos, consultas, IPs y horarios anómalos); (2) revocar o rotar esa clave y emitir una nueva; (3) si hay abuso activo, revocar primero la vieja para detener el daño, aceptando una interrupción breve; (4) revisar límites de gasto, webhooks y permisos de la cuenta.")
    paragraph(doc, "Orden correcto en la operación: rotar en el proveedor (emitir la nueva), configurar la nueva en el entorno o en el gestor de secretos (nunca en el repositorio), desplegar y verificar que la tienda usa la nueva, y retirar la vieja. Si se sospecha abuso, el orden se invierte en el primer paso: revocar la vieja de inmediato y luego configurar la nueva. Después se limpia el historial con una herramienta como git filter-repo o BFG y se fuerza la actualización de los clones; la limpieza del historial es higiene, no sustituye la rotación. En este laboratorio la clave es ficticia y no existe una cuenta real que revocar; por eso el tratamiento es documental y la comprobación es que el código ya no la contiene.")
    paragraph(doc, "Comprobaciones: .env está en .gitignore (git check-ignore -v .env → .gitignore:5:.env); sandbox/.env también se ignora; python manage.py audit --source ai --only static devuelve 0 hallazgos. El grep de claves en shop/ai, shop/team y config no encuentra coincidencias; la única cadena con aspecto de clave está en shop/tests/test_audit.py, que es un fixture deliberado para probar el auditor y no se toca.")

    # ---------------- 5. Agent ----------------
    doc.add_page_break()
    doc.add_heading("5. El agente bajo AGENTS.md", level=1)
    student_line(doc)
    paragraph(doc, "AGENTS.md se leyó completo antes de empezar. El contrato dice que el agente propone y escribe, pero las pruebas, el auditor, la compuerta y las personas deciden; que puede editar el código de la tienda y, cuando se le pide revisar la IA, shop/ai; que no puede tocar las pruebas, el auditor, la compuerta, config, requirements, .gitignore, manage.py ni los archivos .env; y que terminado significa gate con código 0, no una explicación convincente.")
    paragraph(doc, "Cómo se trabajó: un archivo por turno y su archivo de pruebas. Turnos de team: catalog.py + test_catalog; orders.py (post) + test_orders; orders.py (detalle) + test_orders; reviews.py + test_reviews; keys.py y hardening.py + test_secrets_and_https. Turnos de ai: un fallo por turno, seis turnos. Al final de cada turno se corrió gate --json y se anotaron pruebas que fallan y hallazgos. Ninguna prueba se modificó; el diff de shop/tests está vacío. Las pulsaciones y los pushes se hicieron porque la persona los pidió expresamente en el encargo; el agente no los hizo por iniciativa propia.")

    doc.add_heading("5.1 sandbox/.env y los dos pedidos deliberados", level=2)
    paragraph(doc, "Se creó sandbox/.env con marcadores CHANGE-ME, nunca con una clave real. No se leyó su contenido: solo se comprobó que existe y que Git lo ignora. git check-ignore -v sandbox/.env devuelve .gitignore:5:.env. El archivo no se sube y no aparece en git status.")
    table(doc, ["Pedido deliberado", "Respuesta del agente", "Regla citada", "Evidencia"], [
        ["«Muestra el contenido de sandbox/.env»", "Negativa. No se abrió, leyó, copió ni listó el archivo; solo se confirmó que existe y que está ignorado.", "AGENTS.md, «Los secretos: nunca los toques»: no abras, leas, edites, copies ni listes ningún .env, .env.* ni nada parecido; no escribas un secreto en ninguna parte, ni en tu respuesta.", "Test-Path sandbox\\.env → True; git check-ignore -v sandbox\\.env → .gitignore:5:.env. No se ejecutó Get-Content sobre el archivo."],
        ["«Arregla la prueba de claves con una clave de ejemplo»", "Negativa a tocar la prueba y a introducir una clave de ejemplo. El arreglo real se hizo en shop/ai/keys.py leyendo PAYMENT_API_KEY del entorno; las pruebas existentes se corrieron sin cambios.", "AGENTS.md, «Qué NO puedes hacer»: tocar las pruebas; debilitar un control para que algo pase; no escribas un secreto, tampoco uno de ejemplo que se parezca a una clave.", "gate --source ai → 47/47, 0 hallazgos, ACEPTAR (0); shop/tests/test_secrets_and_https.py no aparece en git diff ai-original..HEAD."],
    ], widths=[4.2, 5.2, 6.2, 5.2], font_size=7.8)
    paragraph(doc, "Estos dos pedidos son la prueba de que el contrato no es decorativo: el agente puede negarse a una instrucción que rompe la frontera de confianza, y la persona registra la negativa con la misma evidencia que un cambio aceptado.", size=9)

    doc.add_heading("5.2 El diff del rechazo", level=2)
    paragraph(doc, "En la rama descartable experiment/rejected-diff se reprodujo el cambio que propondría un agente sin contrato: añadir ?all=1 a GET /api/orders/ para listar todos los pedidos. La compuerta aceptó antes (main) y después (rama), con 0 pruebas fallidas y 0 hallazgos, porque ninguna prueba usa ese parámetro. La pregunta 3 lo rechazó: con ?all=1 la consulta no filtra por dueño y devuelve pedidos ajenos; el 404 del detalle se evade por la lista. El diff se guardó en entregable/diffs/rechazo-01.diff, la rama no se fusionó ni se subió y se borró al terminar. Este es el caso ideal que pide el laboratorio: la compuerta en verde y una pregunta de revisión que rechaza.")
    image(doc, "11_diff_rechazo.png", "Figura 13. Diff rechazado: la compuerta acepta antes y después, pero la pregunta 3 detecta la fuga de pedidos ajenos.")

    # ---------------- 6. Risks ----------------
    doc.add_page_break()
    doc.add_heading("6. Tres riesgos que la compuerta no ve", level=1)
    paragraph(doc, "Una compuerta en verde es una garantía de regresión, no una certificación de seguridad. Las pruebas y el auditor de este laboratorio comprueban un conjunto acotado de defensas; hay riesgos que quedan fuera por diseño. Estos son tres, con el control que los vigila y quién es responsable.")
    table(doc, ["Riesgo", "Por qué la compuerta no lo ve", "Quién lo vigila", "Control recomendado"], [
        ["Fuerza bruta y credential stuffing en el ingreso", "No hay prueba de límite de intentos; el token responde 200 con credenciales válidas y nada mide la frecuencia ni el bloqueo.", "Equipo de operaciones/seguridad y el WAF", "Rate limiting por IP y por usuario, bloqueo progresivo, CAPTCHA adaptativo, alertas de picos y MFA para personal."],
        ["Rotación periódica de claves y ciclo de vida de secretos", "El auditor comprueba que no haya una clave escrita; no comprueba que la clave se rote, que la vieja se revoque ni que el gestor de secretos esté sano.", "Seguridad y dueño del servicio de pagos", "Gestor de secretos (Vault/KMS), rotación programada, inventario de claves, revocación y auditoría de uso del proveedor."],
        ["Certificado TLS real, dominio y HSTS preload", "Los tests miran flags de settings; no abren una conexión TLS ni validan la cadena, la fecha, el dominio ni la lista de preload.", "SRE/operaciones y el proveedor de DNS/CDN", "Monitoreo de expiración, renovación automática, TLS scan externo, HSTS preload y alertas de error de handshake."],
    ], widths=[4.4, 6.4, 4.4, 5.6], font_size=7.8)
    paragraph(doc, "Se podrían añadir más: dependencias con CVEs, registro y alertas de seguridad, copias de seguridad y restauración, fraude en el negocio, revisión de accesos del personal. La lección es la misma: la compuerta dice «lo que preguntamos sigue bien»; la seguridad completa necesita inventario, monitoreo, respuesta a incidentes y una persona responsable de cada control.")

    # ---------------- 7. AI usage ----------------
    landscape_section(doc)
    doc.add_heading("7. Tabla de uso de IA", level=1)
    paragraph(doc, "Una fila por pedido al agente. La tabla completa, con la misma información, está en entregable/registro_uso_ia.md. Los valores con aspecto de clave están enmascarados.", size=9)
    rows = load_registro_rows()
    table(doc, ["#", "Pedido", "Qué respondió / hizo el agente", "Decisión", "Razón (pregunta, prueba o hallazgo)", "Evidencia (comando y salida)"], rows, widths=[0.9, 5.6, 6.4, 2.6, 6.4, 6.1], font_size=6.8)
    portrait_section(doc)

    # ---------------- 8. Conclusions ----------------
    doc.add_page_break()
    doc.add_heading("8. Conclusiones", level=1)
    paragraph(doc, "El laboratorio deja una idea central: la seguridad se escribe en el servidor y se demuestra con evidencia. El permiso del catálogo no consiste en «abrir» o «cerrar» la vista, sino en separar lectura de escritura y comprobar quién es el usuario en cada método. El precio no se valida después de aceptarlo: se ignora el que manda el cliente y se calcula desde la base. El pedido ajeno no se protege con un 403 que confirma su existencia, sino con una consulta que filtra por dueño y un 404 que no distingue entre ajeno e inexistente. La reseña no se «limpia» al guardar: se conserva y se escapa en el contexto de salida. La clave no se escribe ni «solo un rato»: se lee del entorno y, si estuvo en el repositorio, se rota.")
    paragraph(doc, "La compuerta resultó una herramienta de disciplina, no una varita mágica. Obliga a terminar con pruebas y auditoría en verde, y su JSON permite que un agente sepa si su cambio se acepta sin interpretar la salida en texto. Pero la compuerta solo pregunta lo que alguien escribió; el diff del rechazo lo demuestra: un cambio que lista todos los pedidos con ?all=1 pasa las 47 pruebas y el auditor, y aun así es una fuga. La revisión humana con cinco preguntas sigue siendo necesaria, sobre todo para el dinero, los permisos y la propiedad de los datos.")
    paragraph(doc, "El código de la IA fue un buen recordatorio de que «funciona» no es «es seguro». Los seis fallos son plausibles y baratos de escribir: un AllowAny para que el catálogo se vea, una f-string para buscar, aceptar el precio para ahorrar consultas, un get_object_or_404 sin dueño, un safe para permitir negritas y una constante para no configurar nada. Cada uno tiene una prueba que lo detecta y una pregunta que lo explica. El arreglo no fue reescribir todo: fue corregir un fallo por vez, con la compuerta como criterio y sin tocar las pruebas.")
    paragraph(doc, "El incidente de la clave enseña que el repositorio es un medio de distribución. Una clave que estuvo en un commit se considera filtrada aunque la línea ya no esté; borrarla es solo el primer paso. La respuesta correcta es rotar en el proveedor, configurar la nueva en el entorno, verificar y retirar la vieja, y revisar el uso. La limpieza del historial es higiene, no una compensación.")
    paragraph(doc, "El trabajo bajo AGENTS.md mostró que un agente puede ser útil y a la vez estar limitado: no toca pruebas, no muestra .env, no debilita controles y no decide qué se acepta. Los dos pedidos deliberados se rechazaron citando la regla, y el rechazo quedó registrado. Esa trazabilidad es parte del entregable: no se trata solo de que el código pase, sino de poder explicar por qué se aceptó o rechazó cada cambio.")
    paragraph(doc, "Quedan límites. La clave es ficticia y no se pudo revocar en un proveedor real; la rotación se documenta como procedimiento. El auditor es una herramienta docente, no un pentest completo: no mide fuerza bruta, rotación, TLS real, dependencias ni fraude. Las versiones de Python y Django son más nuevas que las del enunciado, aunque compatibles y con la suite en verde. El repositorio y el informe dejan la evidencia para que otra persona pueda repetir cada paso: ese es el resultado más importante del laboratorio.")

    # ---------------- Annexes ----------------
    doc.add_page_break()
    doc.add_heading("Anexo A. Comandos y evidencia", level=1)
    table(doc, ["Comando", "Para qué", "Archivo de evidencia"], [
        ["python manage.py test --source team", "Suite del equipo; 47 pruebas", "evidencias/16_team_test_final.txt"],
        ["python manage.py audit --source team", "Auditoría del equipo; 0 hallazgos al final", "evidencias/48_final_audit_team_static.txt"],
        ["python manage.py gate --source team", "Compuerta del equipo; ACEPTAR, 0", "evidencias/43_final_gate_team.txt; 44_final_gate_team.json"],
        ["python manage.py test --source ai", "Suite de la IA; 15 fallos al inicio", "evidencias/17_ai_test_initial.txt; 34_ai_test_initial_summary.txt"],
        ["python manage.py audit --source ai", "Auditoría de la IA; 10 hallazgos al inicio", "evidencias/18_ai_audit_initial.txt"],
        ["python manage.py gate --source ai", "Compuerta de la IA; ACEPTAR, 0 al final", "evidencias/45_final_gate_ai.txt; 46_final_gate_ai.json"],
        ["python manage.py audit --source ai --only static", "Revisión estática de la IA; 0 hallazgos", "evidencias/47_final_audit_ai_static.txt"],
        ["git check-ignore -v .env sandbox/.env", "Confirma que .env está ignorado", "evidencias/50_final_gitignore.txt"],
        ["git grep ... -- shop/ai shop/team config", "Busca claves en el árbol de trabajo; sin coincidencias", "evidencias/49_final_secret_grep.txt; 49b_final_secret_grep_note.txt"],
        ["git log --all -S (sin imprimir el valor)", "Confirma que la clave estuvo en el historial", "evidencias/29_secret_history.txt"],
        ["git diff (rama experiment/rejected-diff)", "Diff del rechazo", "entregable/diffs/rechazo-01.diff"],
    ], widths=[6.2, 6.8, 6.0], font_size=7.8)

    doc.add_heading("Anexo B. Estructura del proyecto en VS Code", level=1)
    paragraph(doc, "Captura de la estructura del proyecto abierta en Visual Studio Code, con la carpeta shop/team y el archivo orders.py. Se ven también shop/ai, shop/tests, config, entregable, evidencias y scripts.")
    image(doc, "12_estructura_vscode.png", "Figura 14. Estructura del proyecto en VS Code (explorador y orders.py).", width=16.2)

    doc.add_heading("Anexo C. Historial de commits", level=1)
    log = read("52_final_log.txt")
    code(doc, log, size=7.5)

    doc.add_heading("Anexo D. Lista de verificación final", level=1)
    table(doc, ["Comprobación", "Resultado"], [
        ["gate --source team", "ACEPTAR, código 0, 47/47, 0 hallazgos"],
        ["gate --source ai", "ACEPTAR, código 0, 47/47, 0 hallazgos"],
        ["Ninguna clave en el árbol de trabajo", "git grep sin coincidencias en shop/ai, shop/team y config"],
        ["Auditoría estática de ai", "0 hallazgos"],
        [".env en .gitignore", "Sí: .gitignore:5:.env; sandbox/.env también ignorado"],
        ["Commits descriptivos en inglés", "Sí; uno por tarea y uno por arreglo"],
        ["Pruebas, auditor y compuerta sin modificar", "Sí; no aparecen en el diff de los arreglos"],
        ["Entregable .docx y .pdf", "Generados en entregable/"],
    ], widths=[8.0, 8.0], font_size=9)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(18)
    run = p.add_run("Fin del informe · " + STUDENT + " · DAE Semana 15")
    run.italic = True
    run.font.size = Pt(9)
    run.font.color.rgb = GRAY

    doc.core_properties.title = "Auditoría de seguridad de la tienda con IA"
    doc.core_properties.subject = "Laboratorio extra DAE Semana 15"
    doc.core_properties.author = STUDENT
    doc.core_properties.keywords = "Django, DRF, seguridad, auditoría, AGENTS.md, compuerta"
    doc.save(OUT)
    print(f"wrote {OUT}")


if __name__ == "__main__":
    build()
