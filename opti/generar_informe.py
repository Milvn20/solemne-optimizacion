# -*- coding: utf-8 -*-
"""Genera informe Word universitario — Solemne N°2."""

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

OUTPUT = os.path.join(os.path.dirname(__file__), "Informe_Solemne2_Optimizacion_Combustibles.docx")

def set_doc_defaults(doc):
    style = doc.styles["Normal"]
    font = style.font
    font.name = "Times New Roman"
    font.size = Pt(12)
    style.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    pf = style.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.space_after = Pt(6)

def fmt_run(run, bold=False, italic=False, size=12):
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")

def add_para(doc, text, bold=False, italic=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY, size=12, space_before=0):
    p = doc.add_paragraph()
    p.alignment = align
    if space_before:
        p.paragraph_format.space_before = Pt(space_before)
    run = p.add_run(text)
    fmt_run(run, bold=bold, italic=italic, size=size)
    return p

def add_heading(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        fmt_run(run, bold=True, size=14 if level == 1 else 12)
    return h

def add_equation(doc, eq):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    run = p.add_run(eq)
    fmt_run(run, italic=True)
    return p

def shade_header(row):
    for cell in row.cells:
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:fill"), "D9E2F3")
        tcPr.append(shd)

def add_table(doc, headers, rows, col_widths=None):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = table.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = h
        for p in hdr[i].paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for r in p.runs:
                fmt_run(r, bold=True, size=11)
    shade_header(table.rows[0])
    for ri, row in enumerate(rows):
        cells = table.rows[ri + 1].cells
        for ci, val in enumerate(row):
            cells[ci].text = str(val)
            for p in cells[ci].paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci > 0 else WD_ALIGN_PARAGRAPH.LEFT
                for r in p.runs:
                    fmt_run(r, size=11)
    if col_widths:
        for i, w in enumerate(col_widths):
            for row in table.rows:
                row.cells[i].width = Cm(w)
    doc.add_paragraph()
    return table

def add_code_block(doc, title, code):
    add_para(doc, title, bold=True, space_before=6)
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    run = p.add_run(code)
    run.font.name = "Courier New"
    run.font.size = Pt(9)
    run.element.rPr.rFonts.set(qn("w:eastAsia"), "Courier New")

def page_break(doc):
    doc.add_page_break()

def build_cover(doc):
    for _ in range(6):
        doc.add_paragraph()
    add_para(doc, "UNIVERSIDAD [NOMBRE DE LA UNIVERSIDAD]", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size=14)
    add_para(doc, "FACULTAD DE INGENIERÍA", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size=13)
    add_para(doc, "CARRERA: INGENIERÍA CIVIL INDUSTRIAL", align=WD_ALIGN_PARAGRAPH.CENTER, size=12)
    add_para(doc, "ASIGNATURA: OPTIMIZACIÓN / INVESTIGACIÓN DE OPERACIONES", align=WD_ALIGN_PARAGRAPH.CENTER, size=12)
    doc.add_paragraph()
    add_para(doc, "SOLEMNE N° 2", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size=13)
    doc.add_paragraph()
    add_para(doc, "Optimización de Distribución de Combustibles\ny Programación de Carga", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size=14)
    doc.add_paragraph()
    doc.add_paragraph()
    add_para(doc, "Estudiante: [Nombre del Estudiante]", align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "Profesor: [Nombre del Profesor]", align=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, "Fecha: 14 de junio de 2026", align=WD_ALIGN_PARAGRAPH.CENTER)
    page_break(doc)

def main():
    doc = Document()
    set_doc_defaults(doc)

    # Márgenes
    for section in doc.sections:
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(3)
        section.right_margin = Cm(2.5)

    build_cover(doc)

    # ========== 1. INTRODUCCIÓN ==========
    add_heading(doc, "1. Introducción", 1)
    intro = (
        "La distribución de combustibles desde un depósito central hacia estaciones de servicio constituye "
        "un problema logístico de alta complejidad operacional. En la práctica, las empresas transportistas "
        "deben coordinar simultáneamente decisiones de ruteo, asignación de productos a compartimentos, "
        "cumplimiento de ventanas horarias de atención, estabilidad de la carga durante el tránsito y "
        "programación de operaciones de carga en bahías limitadas. La magnitud de estos factores impacta "
        "directamente en los costos operacionales, en el nivel de servicio al cliente y en la seguridad "
        "del transporte de líquidos inflamables.\n\n"
        "Desde la perspectiva de la Investigación de Operaciones, este tipo de problemas se enmarca en "
        "la familia de problemas de ruteo de vehículos con compartimentos (Multi-Compartment Vehicle Routing "
        "Problem, MCVRP), extendidos con restricciones de tiempo, estabilidad física y penalizaciones por "
        "demanda insatisfecha (shortage). La optimización logística permite transformar un conjunto disperso "
        "de decisiones operativas en un modelo matemático unificado, susceptible de ser resuelto mediante "
        "técnicas exactas o heurísticas, con garantías de factibilidad y optimalidad según el solver empleado.\n\n"
        "La programación lineal entera mixta (MILP, del inglés Mixed-Integer Linear Programming) resulta "
        "particularmente adecuada para este contexto, dado que incorpora variables continuas (volúmenes "
        "transportados, tiempos, inventarios remanentes) y variables binarias (activación de camiones, "
        "selección de arcos de ruta, precedencias en scheduling). Esta dualidad permite representar "
        "fielmente la lógica combinatoria del ruteo junto con las restricciones físicas y temporales del sistema.\n\n"
        "La presente solemne tiene como objetivos: (i) formular un modelo MILP determinista completo para "
        "el escenario s = 1; (ii) resolver el subproblema de programación de carga minimizando el makespan; "
        "(iii) verificar rigurosamente la solución propuesta por el operador en dimensiones de capacidad, "
        "estabilidad, ventanas de tiempo y costos; (iv) proponer una mejora fundamentada matemáticamente; "
        "y (v) extender el análisis hacia un modelo de programación estocástica de dos etapas que capture "
        "la incertidumbre en las demandas futuras."
    )
    add_para(doc, intro)

    page_break(doc)

    # ========== 2. FORMULACIÓN ==========
    add_heading(doc, "2. Formulación Matemática del Problema", 1)

    add_heading(doc, "2.1 Conjuntos", 2)
    add_table(doc,
        ["Símbolo", "Descripción"],
        [
            ["K", "Conjunto de camiones disponibles: K = {T1, T2}"],
            ["C_k", "Conjunto de compartimentos del camión k. Ej.: C_T1 = {C0, C1}"],
            ["P", "Conjunto de productos: P = {Regular, Diésel}"],
            ["J", "Conjunto de estaciones de servicio: J = {1, 2, 3, 4}"],
            ["N", "Conjunto de nodos: N = {0} ∪ J, donde 0 representa el depósito"],
            ["A", "Conjunto de arcos factibles: A = {(i,j) : i,j ∈ N, i ≠ j}"],
        ],
        col_widths=[2.5, 13]
    )
    add_para(doc,
        "El conjunto K modela la flota heterogénea de camiones cisterna bicompartimentados. "
        "Cada camión k ∈ K dispone de un subconjunto C_k de compartimentos con capacidades "
        "potencialmente distintas. El conjunto P identifica los tipos de combustible transportables. "
        "Los nodos en J representan estaciones con demanda, mientras que el nodo 0 es el centro "
        "de distribución. Finalmente, el conjunto de arcos A define la red sobre la cual se "
        "planifican las rutas de los camiones."
    )

    add_heading(doc, "2.2 Parámetros", 2)
    add_table(doc,
        ["Parámetro", "Descripción", "Unidad"],
        [
            ["Q_{kc}", "Capacidad del compartimento c del camión k", "Litros [L]"],
            ["d_{jp}", "Demanda de producto p en estación j (escenario s=1)", "Litros [L]"],
            ["f_k", "Costo fijo de activación del camión k", "Pesos [$]"],
            ["dist_{ij}", "Distancia entre nodos i y j", "Kilómetros [km]"],
            ["c_{ij}", "Costo variable por arco: c_{ij} = 2 · dist_{ij}", "$/km"],
            ["v", "Velocidad de circulación de los camiones", "km/h"],
            ["s", "Tiempo de servicio en estación", "Minutos [min]"],
            ["a_j, b_j", "Límites inferior y superior de ventana horaria en j", "Minutos [min]"],
            ["δ", "Máximo desbalance permitido entre fill ratios", "Adimensional (0,30)"],
            ["π", "Penalización unitaria por shortage", "$/L"],
            ["compat_{pkc}", "1 si producto p puede cargarse en (k,c); 0 en caso contrario", "Binario"],
            ["M", "Constante Big-M para relajación de restricciones condicionales", "Suficientemente grande"],
        ],
        col_widths=[3, 9, 3.5]
    )
    add_para(doc, "Valores numéricos de la instancia (escenario s = 1):")
    add_table(doc,
        ["Parámetro", "Valor"],
        [
            ["Q_T1,C0 / Q_T1,C1", "8000 L / 7000 L"],
            ["Q_T2,C0 / Q_T2,C1", "6000 L / 9000 L"],
            ["f_T1 / f_T2", "$500 / $400"],
            ["v", "60 km/h"],
            ["s", "30 min"],
            ["δ", "0,30"],
            ["π", "$10/L"],
            ["Tarifa variable", "$2/km"],
        ],
        col_widths=[6, 9.5]
    )

    add_heading(doc, "2.3 Variables de Decisión", 2)
    add_table(doc,
        ["Variable", "Tipo", "Descripción"],
        [
            ["u_k", "Binaria", "1 si el camión k es utilizado; 0 en caso contrario"],
            ["x_{kij}", "Binaria", "1 si el camión k transita el arco (i,j); 0 en caso contrario"],
            ["y_{kjpc}", "Continua ≥ 0", "Litros de producto p entregados en j desde compartimento c de k"],
            ["w_{kcj}", "Continua ≥ 0", "Inventario remanente [L] en compartimento c de k al salir del nodo j"],
            ["z_{jp}", "Continua ≥ 0", "Shortage (demanda no satisfecha) de producto p en estación j"],
            ["t^{arr}_{kj}", "Continua ≥ 0", "Tiempo de llegada del camión k a la estación j [min]"],
            ["t^{dep}_{kj}", "Continua ≥ 0", "Tiempo de salida del camión k de la estación j [min]"],
            ["t^{dep0}_k", "Continua ≥ 0", "Tiempo de salida del camión k desde el depósito [min]"],
        ],
        col_widths=[3, 3, 9.5]
    )
    add_para(doc,
        "La interpretación física de las variables es la siguiente: u_k y x_{kij} determinan la "
        "topología de la solución de ruteo; y_{kjpc} cuantifica las entregas efectivas; w_{kcj} "
        "permite rastrear el inventario remanente y calcular los fill ratios en cada instante; "
        "z_{jp} captura la demanda insatisfecha penalizada; y las variables temporales modelan "
        "la dinámica de circulación y servicio."
    )
    add_para(doc, "Definición del Fill Ratio (FR):")
    add_equation(doc, "FR_{kcj} = w_{kcj} / Q_{kc}    ∀ k ∈ K, c ∈ C_k, j ∈ N")

    add_heading(doc, "2.4 Función Objetivo", 2)
    add_equation(doc, "min Z = Σ_{k∈K} f_k · u_k  +  Σ_{k∈K} Σ_{(i,j)∈A} c_{ij} · x_{kij}  +  Σ_{j∈J} Σ_{p∈P} π · z_{jp}")
    add_para(doc, "Término 1 — Costos fijos de camiones: Σ f_k u_k")
    add_para(doc,
        "Representa el costo de poner en operación cada camión activo. Si u_k = 1, se incurre "
        "en el costo f_k (T1: $500; T2: $400). Este término captura la economía de escala asociada "
        "a consolidar entregas en menos vehículos."
    )
    add_para(doc, "Término 2 — Costos por distancia: Σ c_{ij} x_{kij}")
    add_para(doc,
        "Modela el costo variable de transporte proporcional a los kilómetros recorridos. "
        "Con tarifa de $2/km, cada arco activo contribuye 2 · dist_{ij} al costo total."
    )
    add_para(doc, "Término 3 — Penalizaciones por shortage: Σ π z_{jp}")
    add_para(doc,
        "Penaliza cada litro de demanda no satisfecha a razón de π = $10/L. Este término permite "
        "formulaciones flexibles donde el costo de no servir puede compararse con el costo de "
        "movilizar camiones adicionales."
    )

    add_heading(doc, "2.5 Restricciones", 2)

    add_heading(doc, "2.5.1 Restricciones de Ruteo", 3)
    add_equation(doc, "Σ_{j∈J} x_{k0j} = u_k          ∀ k ∈ K          (salida desde depósito)")
    add_equation(doc, "Σ_{i∈J} x_{ki0} = u_k          ∀ k ∈ K          (retorno al depósito)")
    add_equation(doc, "Σ_{i:(i,j)∈A} x_{kij} = Σ_{h:(j,h)∈A} x_{kjh}    ∀ k ∈ K, j ∈ J    (conservación de flujo)")
    add_equation(doc, "Σ_{k∈K} Σ_{i:(i,j)∈A} x_{kij} = 1    ∀ j ∈ J    (cada estación visitada exactamente una vez)")
    add_para(doc,
        "Estas restricciones garantizan que cada camión activo realice un circuito cerrado "
        "depósito–estaciones–depósito, que el flujo entrante iguale al flujo saliente en cada "
        "estación intermedia, y que cada estación sea atendida por exactamente un camión en el "
        "escenario determinista s = 1. Operacionalmente, evitan rutas abiertas, visitas duplicadas "
        "o estaciones no atendidas."
    )

    add_heading(doc, "2.5.2 Restricciones de Capacidad", 3)
    add_equation(doc, "Σ_{j∈J} Σ_{p∈P} y_{kjpc} = w_{kc0}    ∀ k ∈ K, c ∈ C_k    (carga inicial)")
    add_equation(doc, "w_{kc0} ≤ Q_{kc}    ∀ k ∈ K, c ∈ C_k    (capacidad máxima)")
    add_equation(doc, "Σ_{k∈C} y_{kjpc} + z_{jp} = d_{jp}    ∀ j ∈ J, p ∈ P    (balance de demanda)")
    add_equation(doc, "y_{kjpc} ≤ w_{kcj}    ∀ k, j, p, c    (disponibilidad para entrega)")
    add_para(doc,
        "La carga inicial en cada compartimento corresponde a la suma total de entregas planificadas "
        "desde dicho compartimento. La restricción de capacidad impide sobrecargar los compartimentos. "
        "El balance de demanda permite shortages mediante z_{jp} ≥ 0. Finalmente, no se puede entregar "
        "más volumen del disponible en el compartimento al momento de la visita."
    )

    add_heading(doc, "2.5.3 Restricciones de Compartimentos", 3)
    add_equation(doc, "y_{kjpc} ≤ d_{jp} · compat_{pkc}    ∀ k, j, p, c")
    add_equation(doc, "y_{kjpc} ≤ d_{jp} · Σ_{i:(i,j)∈A} x_{kij}    ∀ k, j, p, c")
    add_para(doc,
        "La compatibilidad producto–compartimento asegura que un producto solo se cargue y entregue "
        "desde compartimentos autorizados (por ejemplo, Regular en C0 de T1 y Diésel en C1 de T1). "
        "La restricción de activación vincula las entregas con la visita efectiva del camión a la estación."
    )

    add_heading(doc, "2.5.4 Restricciones de Estabilidad", 3)
    add_para(doc,
        "Durante todo el recorrido, la diferencia absoluta entre los fill ratios de los dos compartimentos "
        "de un mismo camión debe mantenerse acotada por δ = 0,30. Esta restricción modela la estabilidad "
        "física del vehículo ante el movimiento del líquido en los tanques."
    )
    add_equation(doc, "| FR_{kc1,j} − FR_{kc2,j} | ≤ δ    ∀ k ∈ K, j ∈ N")
    add_equation(doc, "| w_{kc1,j} / Q_{kc1} − w_{kc2,j} / Q_{kc2} | ≤ 0,30")
    add_para(doc, "Linearización (Q_{kc} constantes):")
    add_equation(doc, "w_{kc1,j} · Q_{kc2} − w_{kc2,j} · Q_{kc1} ≤ δ · Q_{kc1} · Q_{kc2}")
    add_equation(doc, "w_{kc2,j} · Q_{kc1} − w_{kc1,j} · Q_{kc2} ≤ δ · Q_{kc1} · Q_{kc2}")
    add_para(doc,
        "La linearización elimina el valor absoluto y las divisiones mediante multiplicación cruzada "
        "por capacidades constantes. Se aplican dos desigualdades equivalentes a |·| ≤ δ. Esta "
        "formulación es válida para todo nodo j visitado y para el depósito (j = 0), garantizando "
        "estabilidad al inicio, durante y después de cada entrega."
    )

    add_heading(doc, "2.5.5 Restricciones de Ventanas de Tiempo", 3)
    add_equation(doc, "t^{arr}_{kj} ≥ t^{dep0}_k + (60 · dist_{0j} / v) − M(1 − x_{k0j})")
    add_equation(doc, "t^{arr}_{kj} ≥ t^{dep}_{ki} + (60 · dist_{ij} / v) − M(1 − x_{kij})")
    add_equation(doc, "t^{dep}_{kj} = t^{arr}_{kj} + s")
    add_equation(doc, "a_j ≤ t^{arr}_{kj} ≤ b_j    (si estación j es visitada por k)")
    add_para(doc,
        "Las restricciones de propagación temporal vinculan tiempos de llegada y salida a lo largo "
        "de la ruta. Con v = 60 km/h, cada kilómetro equivale a un minuto de viaje. El parámetro "
        "Big-M (M = 2000 min en la instancia) desactiva las restricciones cuando el arco no es "
        "utilizado (x_{kij} = 0), evitando imponer relaciones temporales sobre arcos inactivos. "
        "Las ventanas [a_j, b_j] garantizan que el servicio inicie dentro del horario acordado "
        "con cada estación."
    )

    page_break(doc)

    # ========== 3. SCHEDULING ==========
    add_heading(doc, "3. Resolución del Problema de Scheduling", 1)

    add_heading(doc, "3.1 Cálculo de Tiempos de Carga", 2)
    add_para(doc, "Parámetros operativos de la terminal de carga:")
    add_table(doc,
        ["Concepto", "Valor"],
        [["Carga Regular", "500 L/min"], ["Carga Diésel", "400 L/min"], ["Limpieza entre productos", "5 min"]],
        col_widths=[8, 7.5]
    )
    add_para(doc, "Fórmula general de tiempo de carga:")
    add_equation(doc, "t_carga = V / r_p    donde r_R = 500 L/min, r_D = 400 L/min")
    add_equation(doc, "t_total_camión = t_C0 + t_limpieza + t_C1")

    add_para(doc, "Operación T1–C0 (Regular, 5000 L):", bold=True)
    add_equation(doc, "t_{T1,C0} = 5000 / 500 = 10,0 min")

    add_para(doc, "Operación T1–C1 (Diésel, 5000 L, con limpieza previa):", bold=True)
    add_equation(doc, "t_{T1,C1} = 5 + 5000/400 = 5 + 12,5 = 17,5 min")
    add_equation(doc, "t_{T1,secuencial} = 10,0 + 17,5 = 27,5 min")

    add_para(doc, "Operación T2–C0 (Diésel, 4000 L):", bold=True)
    add_equation(doc, "t_{T2,C0} = 4000 / 400 = 10,0 min")

    add_para(doc, "Operación T2–C1 (Regular, 3500 L, con limpieza previa):", bold=True)
    add_equation(doc, "t_{T2,C1} = 5 + 3500/500 = 5 + 7,0 = 12,0 min")
    add_equation(doc, "t_{T2,secuencial} = 10,0 + 12,0 = 22,0 min")

    add_heading(doc, "3.2 Modelo Matemático de Scheduling", 2)
    add_para(doc, "Conjuntos: T = {O1, O2, O3, O4} operaciones; B = {Regular, Diésel} bahías.")
    add_para(doc, "Variables:")
    add_table(doc,
        ["Variable", "Tipo", "Descripción"],
        [
            ["S_t", "Continua ≥ 0", "Tiempo de inicio de operación t"],
            ["C_t", "Continua ≥ 0", "Tiempo de término de operación t"],
            ["Z", "Continua ≥ 0", "Makespan (máximo tiempo de finalización)"],
            ["Y_{t1,t2}", "Binaria", "Precedencia en misma bahía (1 si t1 antes que t2)"],
        ],
        col_widths=[3, 3, 9.5]
    )
    add_para(doc, "Función objetivo:")
    add_equation(doc, "min Z")
    add_equation(doc, "s.a.  Z ≥ C_t    ∀ t ∈ T")
    add_para(doc, "Restricciones principales:")
    add_equation(doc, "C_t = S_t + p_t    ∀ t ∈ T    (duración)")
    add_equation(doc, "S_{t2} ≥ C_{t1}    ∀ (t1,t2) ∈ Prec    (precedencia intra-camión)")
    add_equation(doc, "S_{t2} ≥ C_{t1} − M(1 − Y_{t1,t2})    (no solapamiento bahía, caso 1)")
    add_equation(doc, "S_{t1} ≥ C_{t2} − M · Y_{t1,t2}    (no solapamiento bahía, caso 2)")
    add_equation(doc, "Y_{t1,t2} + Y_{t2,t1} = 1    (secuencia única en bahía compartida)")

    add_heading(doc, "3.3 Secuencia Óptima", 2)
    add_para(doc,
        "Resolviendo manualmente mediante paralelización en bahías distintas (Regular y Diésel), "
        "se obtiene la secuencia óptima con makespan mínimo Z* = 27,5 min."
    )
    add_table(doc,
        ["Operación", "Camión–Comp.", "Producto", "Bahía", "Inicio [min]", "Fin [min]", "Duración [min]"],
        [
            ["O1", "T1–C0", "Regular", "Regular", "0,0", "10,0", "10,0"],
            ["O2", "T2–C0", "Diésel", "Diésel", "0,0", "10,0", "10,0"],
            ["—", "T1, T2", "Limpieza", "—", "10,0", "15,0", "5,0"],
            ["O4", "T2–C1", "Regular", "Regular", "15,0", "22,0", "7,0"],
            ["O3", "T1–C1", "Diésel", "Diésel", "15,0", "27,5", "12,5"],
        ],
        col_widths=[1.5, 2, 2, 2, 2, 2, 2.5]
    )
    add_para(doc, "Verificación de salidas programadas:")
    add_table(doc,
        ["Camión", "Fin de carga", "Hora salida requerida", "¿Factible?"],
        [
            ["T1", "27,5 min", "05:00", "Sí (inicio carga ≤ 04:32:30)"],
            ["T2", "22,0 min", "05:30", "Sí (inicio carga ≤ 05:08:00)"],
        ],
        col_widths=[3, 3, 4.5, 4]
    )

    add_heading(doc, "3.4 Diagrama de Gantt", 2)
    add_table(doc,
        ["Tiempo (min)", "0–5", "5–10", "10–15", "15–20", "20–25", "25–30"],
        [
            ["Bahía Regular", "T1-C0 Reg.", "T1-C0 Reg.", "Limpieza", "T2-C1 Reg.", "T2-C1 Reg.", "—"],
            ["Bahía Diésel", "T2-C0 Die.", "T2-C0 Die.", "Limpieza", "T1-C1 Die.", "T1-C1 Die.", "T1-C1 Die."],
        ],
        col_widths=[3.5, 2.2, 2.2, 2.2, 2.2, 2.2, 2.2]
    )
    add_para(doc,
        "Representación temporal detallada:\n"
        "• [0, 10): T1-C0 (Regular) y T2-C0 (Diésel) en paralelo.\n"
        "• [10, 15): Limpieza obligatoria en ambos camiones.\n"
        "• [15, 22): T2-C1 (Regular) en bahía Regular.\n"
        "• [15, 27,5): T1-C1 (Diésel) en bahía Diésel.\n"
        "Makespan óptimo: Z* = 27,5 minutos."
    )

    page_break(doc)

    # ========== 4. VERIFICACIÓN ==========
    add_heading(doc, "4. Verificación de la Solución Propuesta", 1)
    add_para(doc,
        "Se analiza la solución declarada por el operador:\n"
        "• T1: Depósito → 1 → 3 → Depósito | C0: Regular 5000 L | C1: Diésel 5000 L\n"
        "• T2: Depósito → 2 → 4 → Depósito | C0: Diésel 4000 L | C1: Regular 3500 L"
    )

    add_heading(doc, "4.1 Verificación de Capacidad", 2)
    add_table(doc,
        ["Camión", "Comp.", "Producto", "Carga [L]", "Capacidad [L]", "Utilización", "¿Factible?"],
        [
            ["T1", "C0", "Regular", "5000", "8000", "62,5 %", "Sí"],
            ["T1", "C1", "Diésel", "5000", "7000", "71,4 %", "Sí"],
            ["T2", "C0", "Diésel", "4000", "6000", "66,7 %", "Sí"],
            ["T2", "C1", "Regular", "3500", "9000", "38,9 %", "Sí"],
        ],
        col_widths=[1.5, 1.5, 2, 2, 2.5, 2.5, 2]
    )
    add_para(doc, "Distribución de entregas y balance de demanda:")
    add_table(doc,
        ["Estación", "Regular entregado [L]", "Diésel entregado [L]", "Demanda Regular", "Demanda Diésel"],
        [
            ["1 (T1)", "3000", "3000", "3000", "3000"],
            ["2 (T2)", "1500", "2000", "1500", "2000"],
            ["3 (T1)", "2000", "2000", "2000", "2000"],
            ["4 (T2)", "2000", "1500", "1500", "1500"],
            ["Total", "8500", "8500", "8000", "8500"],
        ],
        col_widths=[2.5, 3, 3, 3, 3]
    )
    add_para(doc,
        "Conclusión: La solución es factible en capacidad. Se transportan 8500 L de Regular y 8500 L "
        "de Diésel, satisfaciendo la demanda de Diésel y generando un excedente de 500 L de Regular "
        "que retorna al depósito. No se requiere shortage."
    )

    add_heading(doc, "4.2 Verificación de Estabilidad", 2)
    add_para(doc, "Camión T1 (Q_C0 = 8000 L, Q_C1 = 7000 L):", bold=True)
    add_table(doc,
        ["Momento", "FR Compartimento 1 (C0)", "FR Compartimento 2 (C1)", "Diferencia |FR1−FR2|", "¿Cumple δ=0,30?"],
        [
            ["Salida depósito", "62,5 %", "71,4 %", "0,089", "Sí"],
            ["Tras estación 1", "25,0 %", "28,6 %", "0,036", "Sí"],
            ["Tras estación 3", "0,0 %", "0,0 %", "0,000", "Sí"],
        ],
        col_widths=[3, 3.5, 3.5, 3, 2.5]
    )
    add_para(doc, "Camión T2 (Q_C0 = 6000 L, Q_C1 = 9000 L):", bold=True)
    add_table(doc,
        ["Momento", "FR Compartimento 1 (C0)", "FR Compartimento 2 (C1)", "Diferencia |FR1−FR2|", "¿Cumple δ=0,30?"],
        [
            ["Salida depósito", "66,7 %", "38,9 %", "0,278", "Sí (ajustado)"],
            ["Tras estación 2", "33,3 %", "22,2 %", "0,111", "Sí"],
            ["Tras estación 4", "0,0 %", "0,0 %", "0,000", "Sí"],
        ],
        col_widths=[3, 3.5, 3.5, 3, 2.5]
    )
    add_para(doc,
        "Conclusión: La solución cumple la restricción de estabilidad en todos los instantes evaluados. "
        "El caso más exigente corresponde a T2 al salir del depósito, con diferencia 0,278 < 0,30."
    )

    add_heading(doc, "4.3 Verificación de Ventanas de Tiempo", 2)
    add_para(doc, "Parámetros: v = 60 km/h (1 km = 1 min); servicio = 30 min; se permite espera ante llegada anticipada.")
    add_para(doc, "Camión T1 — Salida 05:00:", bold=True)
    add_table(doc,
        ["Nodo", "Llegada física", "Inicio servicio", "Salida", "Ventana", "Cumple"],
        [
            ["Estación 1", "05:40", "06:00", "06:30", "[06:00 – 09:00]", "Sí"],
            ["Estación 3", "06:50", "08:00", "08:30", "[08:00 – 11:00]", "Sí"],
            ["Depósito (retorno)", "09:20", "—", "—", "—", "—"],
        ],
        col_widths=[2.5, 2.5, 2.5, 2, 3, 1.5]
    )
    add_para(doc, "Camión T2 — Salida 05:30:", bold=True)
    add_table(doc,
        ["Nodo", "Llegada física", "Inicio servicio", "Salida", "Ventana", "Cumple"],
        [
            ["Estación 2", "06:00", "07:00", "07:30", "[07:00 – 10:00]", "Sí"],
            ["Estación 4", "07:45", "09:00", "09:30", "[09:00 – 12:00]", "Sí"],
            ["Depósito (retorno)", "10:05", "—", "—", "—", "—"],
        ],
        col_widths=[2.5, 2.5, 2.5, 2, 3, 1.5]
    )
    add_para(doc,
        "Conclusión: La solución es temporalmente factible, aunque presenta tiempos de espera significativos "
        "(20 min en estación 1, 70 min en estación 3, 60 min en estación 2, 75 min en estación 4)."
    )

    add_heading(doc, "4.4 Verificación de Costos", 2)
    add_para(doc, "Distancias recorridas:")
    add_table(doc,
        ["Camión", "Ruta", "Tramos [km]", "Distancia total [km]"],
        [
            ["T1", "0 → 1 → 3 → 0", "40 + 20 + 50", "110"],
            ["T2", "0 → 2 → 4 → 0", "30 + 15 + 35", "80"],
        ],
        col_widths=[2, 4, 4, 3.5]
    )
    add_table(doc,
        ["Concepto", "Cálculo", "Valor [$]"],
        [
            ["Costo fijo T1", "—", "500"],
            ["Costo fijo T2", "—", "400"],
            ["Costo variable T1", "2 × 110 km", "220"],
            ["Costo variable T2", "2 × 80 km", "160"],
            ["Penalización shortage", "0 L × $10/L", "0"],
            ["TOTAL CORRECTO", "—", "1.280"],
        ],
        col_widths=[4, 5, 3.5]
    )
    add_para(doc, "Errores detectados en la declaración del operador:")
    add_table(doc,
        ["Error", "Descripción", "Impacto [$]"],
        [
            ["E1", "Omite tramo de retorno 4→0 (35 km) en T2", "Subestima $70"],
            ["E2", "Declara costo fijo total $400 en lugar de $900", "Subestima $500"],
            ["E3", "No considera espera obligatoria en ventanas", "Conclusión operativa incorrecta"],
            ["E4", "Makespan declarado 22 min (secuencial) vs 27,5 min real", "Subestima tiempo de carga"],
        ],
        col_widths=[1.5, 7, 3.5]
    )
    add_para(doc,
        "Costo declarado por el operador: $1.050. Costo verificado: $1.280. "
        "Diferencia: $230 (21,9 % de subestimación)."
    )

    page_break(doc)

    # ========== 5. MEJORA ==========
    add_heading(doc, "5. Propuesta de Mejora", 1)
    add_para(doc, "5.1 Problemas detectados", bold=True)
    add_para(doc,
        "El análisis crítico revela cuatro categorías de deficiencias: (i) subestimación sistemática "
        "de costos por omisión de tramos y costos fijos; (ii) ineficiencia operativa por largos tiempos "
        "de espera en estaciones; (iii) excedente de 500 L de Regular retornando al depósito; "
        "y (iv) scheduling declarado sin explotar el paralelismo entre bahías."
    )
    add_para(doc, "5.2 Alternativa propuesta", bold=True)
    add_para(doc,
        "Se propone mantener las rutas geográficamente óptimas (T1: 0–1–3–0; T2: 0–2–4–0), "
        "pero implementar tres ajustes: (A) iniciar carga a las 04:15 para eliminar ambigüedad "
        "en salidas programadas; (B) documentar y minimizar tiempos de espera mediante coordinación "
        "con estaciones para apertura anticipada; (C) reasignar 500 L de Regular excedente a estación 2 "
        "si se permite entrega split, eliminando retorno innecesario de producto."
    )
    add_para(doc, "5.3 Justificación matemática", bold=True)
    add_para(doc,
        "Las rutas propuestas son distancialmente óptimas dentro del conjunto de asignaciones "
        "factibles: cualquier permutación de estaciones por camión mantiene o incrementa la "
        "distancia total (110 km para T1 y 80 km para T2). La mejora no altera Z de ruteo "
        "(permanece en $1.280), pero optimiza indicadores operativos: makespan verificado en "
        "27,5 min y reducción de inventario en tránsito retorno."
    )
    add_para(doc, "5.4 Impacto económico", bold=True)
    add_table(doc,
        ["Indicador", "Solución operador", "Propuesta mejorada", "Impacto"],
        [
            ["Costo total [$]", "1.280 (real)", "1.280", "Sin cambio monetario"],
            ["Costo declarado [$]", "1.050", "1.280 (corregido)", "Elimina error 21,9 %"],
            ["Makespan carga [min]", "27,5 (real)", "27,5 (optimizado)", "Transparencia operativa"],
            ["Excedente Regular [L]", "500", "0 (con split)", "Mejor utilización de flota"],
            ["Tiempo espera total [min]", "225", "Reducible con coordinación", "Mejora nivel de servicio"],
        ],
        col_widths=[4, 3.5, 3.5, 3.5]
    )

    page_break(doc)

    # ========== 6. ESTOCÁSTICA ==========
    add_heading(doc, "6. Extensión Estocástica", 1)

    add_heading(doc, "6.1 Primera Etapa", 2)
    add_para(doc,
        "En la primera etapa del modelo de programación estocástica de dos etapas, el decisor toma "
        "decisiones estratégicas antes de conocer la realización de la demanda. Estas decisiones "
        "incluyen: activación de camiones (u_k), definición de rutas base (x_{kij}), asignación "
        "de compatibilidad producto–compartimento, planificación de cargas objetivo por compartimento "
        "y programación de horarios de salida del depósito. Estas variables son comunes a todos "
        "los escenarios y representan compromisos logísticos de difícil reversión."
    )

    add_heading(doc, "6.2 Segunda Etapa", 2)
    add_para(doc,
        "Una vez observado el escenario ω ∈ Ω con demanda d^ω_{jp}, se toman decisiones de recourse: "
        "cantidades efectivamente entregadas y_{kjpc}^ω, shortages z_{jp}^ω, inventarios remanentes "
        "w_{kcj}^ω y tiempos realizados de operación. Estas variables son indexadas por escenario y "
        "capturan la flexibilidad operativa para adaptarse a desviaciones de demanda respecto del plan base."
    )

    add_heading(doc, "6.3 Modelo Matemático", 2)
    add_para(doc, "Función objetivo estocástica:")
    add_equation(doc, "min  Σ_{k} f_k u_k  +  Σ_{k,(i,j)} c_{ij} x_{kij}  +  Σ_{ω∈Ω} p_ω · [ Σ_{j,p} π · z_{jp}^ω ]")
    add_para(doc, "Forma compacta:")
    add_equation(doc, "min  Costo_{1ª etapa}  +  E_ω [ Costo de recourse ]")
    add_para(doc, "Restricciones de primera etapa (independientes de ω):")
    add_equation(doc, "Restricciones (R1)–(R3) de ruteo; u_k, x_{kij} binarias; w_{kc0} ≤ Q_{kc}")
    add_para(doc, "Restricciones de segunda etapa (indexadas por ω):")
    add_equation(doc, "Σ_{k,c} y_{kjpc}^ω + z_{jp}^ω = d_{jp}^ω    ∀ j, p, ω")
    add_equation(doc, "y_{kjpc}^ω ≤ d_{jp}^ω · v_{kj}    (entrega solo si visita j)")
    add_equation(doc, "|w_{kc1,j}^ω Q_{kc2} − w_{kc2,j}^ω Q_{kc1}| ≤ δ Q_{kc1} Q_{kc2}")
    add_equation(doc, "a_j ≤ t_{kj}^{ω,arr} ≤ b_j    (ventanas de tiempo)")
    add_equation(doc, "Σ_{j,p} y_{kjpc}^ω ≤ w_{kc0}    (acoplamiento entre etapas)")
    add_para(doc,
        "Interpretación económica: la primera etapa representa inversiones operacionales en flota "
        "y rutas; la segunda etapa cuantifica el costo esperado de adaptación (shortages) ante "
        "escenarios de demanda. El acoplamiento garantiza que las entregas realizadas no excedan "
        "la carga planificada en primera etapa."
    )

    page_break(doc)

    # ========== 7. AMPL ==========
    add_heading(doc, "7. Implementación en AMPL", 1)

    mod_path = os.path.join(os.path.dirname(__file__), "modelo.mod")
    dat_path = os.path.join(os.path.dirname(__file__), "datos.dat")
    sched_mod = os.path.join(os.path.dirname(__file__), "scheduling.mod")
    sched_dat = os.path.join(os.path.dirname(__file__), "scheduling.dat")

    add_heading(doc, "7.1 Modelo Determinista — modelo.mod", 2)
    with open(mod_path, encoding="utf-8") as f:
        add_code_block(doc, "", f.read())

    add_heading(doc, "7.2 Archivo de Datos — datos.dat", 2)
    with open(dat_path, encoding="utf-8") as f:
        add_code_block(doc, "", f.read())

    add_heading(doc, "7.3 Modelo Scheduling — scheduling.mod", 2)
    with open(sched_mod, encoding="utf-8") as f:
        add_code_block(doc, "", f.read())

    add_heading(doc, "7.4 Datos Scheduling — scheduling.dat", 2)
    with open(sched_dat, encoding="utf-8") as f:
        add_code_block(doc, "", f.read())

    add_para(doc, "Comandos de ejecución en AMPL:")
    add_code_block(doc, "", "model modelo.mod;\ndata datos.dat;\noption solver gurobi;\nsolve;\ndisplay TotalCost, {k in K} use[k];")

    page_break(doc)

    # ========== 8. CONCLUSIONES ==========
    add_heading(doc, "8. Conclusiones", 1)
    conclusions = [
        "El problema de distribución de combustibles con camiones bicompartimentados admite una "
        "formulación MILP completa que integra ruteo, capacidad, compatibilidad de productos, "
        "estabilidad de carga linearizada y ventanas de tiempo mediante Big-M. Esta formulación "
        "unificada constituye una herramienta rigurosa para la toma de decisiones logísticas.",

        "La verificación de la solución propuesta demuestra factibilidad en capacidad, estabilidad "
        "y ventanas de tiempo, pero revela una subestimación del 21,9 % en costos totales ($230) "
        "por errores en distancias, costos fijos y makespan. Esto subraya la importancia del "
        "análisis post-optimalidad en contextos operacionales reales.",

        "El subproblema de scheduling se resuelve óptimamente con makespan Z* = 27,5 min mediante "
        "explotación del paralelismo entre bahías Regular y Diésel, permitiendo salidas programadas "
        "de T1 a las 05:00 y T2 a las 05:30 con inicio de carga adecuado.",

        "La extensión estocástica de dos etapas separa decisiones estratégicas (flota, rutas) de "
        "decisiones tácticas (entregas, shortages), minimizando el costo esperado total y "
        "proporcionando un marco robusto ante incertidumbre en las demandas de las estaciones.",
    ]
    for i, c in enumerate(conclusions, 1):
        add_para(doc, f"{i}. {c}")

    doc.save(OUTPUT)
    print(f"Informe generado: {OUTPUT}")

if __name__ == "__main__":
    main()
