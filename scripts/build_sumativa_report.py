from __future__ import annotations

from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor


PROJECT_ROOT = Path("/Users/felipe/Documents/Ciencia de Datos/Proyecto-estudiantes-2")
OUTPUT_PATH = PROJECT_ROOT / "Informe_Sumativa1_Ciencia_de_Datos.docx"
FIG_DIR = PROJECT_ROOT / "reports" / "figures"


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_text(cell, text: str, bold: bool = False) -> None:
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(str(text))
    run.bold = bold
    run.font.name = "Arial"
    run.font.size = Pt(8.5)


def set_table_borders(table, color: str = "D9E2EC") -> None:
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = f"w:{edge}"
        element = borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), "4")
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)


def add_table(doc: Document, headers: list[str], rows: list[list[object]], widths: list[float] | None = None) -> None:
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    table.autofit = True
    set_table_borders(table)
    tr_pr = table.rows[0]._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)
    hdr_cells = table.rows[0].cells
    for i, header in enumerate(headers):
        set_cell_text(hdr_cells[i], header, bold=True)
        set_cell_shading(hdr_cells[i], "EAF2F8")
        hdr_cells[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        if widths:
            hdr_cells[i].width = Cm(widths[i])
    for row in rows:
        cells = table.add_row().cells
        for i, value in enumerate(row):
            set_cell_text(cells[i], value)
            cells[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if widths:
                cells[i].width = Cm(widths[i])
    doc.add_paragraph()


def add_bullets(doc: Document, items: list[str]) -> None:
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.add_run(item)


def add_numbered(doc: Document, items: list[str]) -> None:
    for item in items:
        p = doc.add_paragraph(style="List Number")
        p.add_run(item)


def add_caption(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.italic = True
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(80, 80, 80)


def add_figure(doc: Document, image_name: str, caption: str, width_inches: float = 6.2) -> None:
    image_path = FIG_DIR / image_name
    if image_path.exists():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(str(image_path), width=Inches(width_inches))
        add_caption(doc, caption)


def fmt_pct(value: float) -> str:
    return f"{value * 100:.1f}%"


def fmt_num(value: float) -> str:
    return f"{value:.3f}"


def setup_document() -> Document:
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)

    styles = doc.styles
    styles["Normal"].font.name = "Arial"
    styles["Normal"].font.size = Pt(10.5)
    styles["Normal"].paragraph_format.space_after = Pt(6)
    styles["Normal"].paragraph_format.line_spacing = 1.08

    styles["Title"].font.name = "Arial"
    styles["Title"].font.size = Pt(20)
    styles["Title"].font.bold = True
    styles["Title"].font.color.rgb = RGBColor(31, 78, 121)

    for name, size, before in [
        ("Heading 1", 15, 12),
        ("Heading 2", 13, 8),
        ("Heading 3", 11, 6),
    ]:
        style = styles[name]
        style.font.name = "Arial"
        style.font.bold = True
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor(31, 78, 121)
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(4)

    header = section.header.paragraphs[0]
    header.text = "Proyecto de Ciencia de Datos - Predicción de deserción estudiantil"
    header.alignment = WD_ALIGN_PARAGRAPH.CENTER
    header.runs[0].font.name = "Arial"
    header.runs[0].font.size = Pt(8)
    header.runs[0].font.color.rgb = RGBColor(100, 100, 100)

    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    footer.text = "Informe Sumativa 1"
    footer.runs[0].font.name = "Arial"
    footer.runs[0].font.size = Pt(8)
    footer.runs[0].font.color.rgb = RGBColor(100, 100, 100)
    return doc


def add_cover(doc: Document) -> None:
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Informe Sumativa 1")
    run.font.name = "Arial"
    run.font.size = Pt(24)
    run.font.bold = True
    run.font.color.rgb = RGBColor(31, 78, 121)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Predicción de deserción y éxito académico estudiantil")
    run.font.name = "Arial"
    run.font.size = Pt(16)
    run.font.bold = True

    doc.add_paragraph()
    meta_rows = [
        ["Asignatura", "Ciencia de Datos"],
        ["Proyecto", "Modelo de clasificación para detectar estudiantes en riesgo de abandono"],
        ["Metodología", "CRISP-DM"],
        ["Artefactos", "Notebooks 02-05, datasets procesados, modelos .joblib y reportes CSV"],
        ["Fecha", "Mayo de 2026"],
    ]
    add_table(doc, ["Campo", "Detalle"], meta_rows, widths=[4, 11])
    doc.add_page_break()


def main() -> None:
    raw = pd.read_csv(PROJECT_ROOT / "data" / "raw" / "data.csv", sep=";", encoding="utf-8-sig")
    raw.columns = raw.columns.str.strip()
    modeling = pd.read_csv(PROJECT_ROOT / "reports" / "modeling_results.csv")
    cv = pd.read_csv(PROJECT_ROOT / "reports" / "cv_results.csv")
    best = pd.read_csv(PROJECT_ROOT / "reports" / "best_models.csv")
    evaluation = pd.read_csv(PROJECT_ROOT / "reports" / "evaluation_summary.csv")
    errors = pd.read_csv(PROJECT_ROOT / "reports" / "error_summary.csv")
    importance = pd.read_csv(PROJECT_ROOT / "reports" / "permutation_importance.csv")

    doc = setup_document()
    add_cover(doc)

    doc.add_heading("I. Introducción", level=1)
    doc.add_paragraph(
        "La deserción estudiantil en educación superior representa un problema académico, social y "
        "económico, ya que afecta la continuidad formativa de los estudiantes y dificulta la gestión "
        "preventiva de las instituciones. Este proyecto aplica técnicas de ciencia de datos y aprendizaje "
        "automático para estimar el riesgo de abandono a partir de información académica, socioeconómica "
        "y de trayectoria previa."
    )
    doc.add_paragraph(
        "El trabajo se desarrolló con un enfoque CRISP-DM: comprensión del problema, comprensión de los "
        "datos, preparación, modelado, evaluación e interpretación. El resultado principal es un conjunto "
        "de pipelines reproducibles que comparan modelos clásicos de machine learning y permiten seleccionar "
        "un modelo adecuado para dos escenarios: predicción temprana y predicción tardía."
    )

    doc.add_heading("II. Problema, Objetivos y KPIs", level=1)
    doc.add_heading("2.1 Descripción del Problema", level=2)
    doc.add_paragraph(
        "El problema central consiste en identificar estudiantes con riesgo de deserción antes de que el "
        "abandono se concrete. La detección tardía reduce el margen de acción institucional, por lo que un "
        "modelo predictivo puede apoyar estrategias de acompañamiento académico, financiero y psicosocial."
    )
    doc.add_heading("2.2 Objetivo General", level=2)
    doc.add_paragraph(
        "Desarrollar y evaluar modelos de clasificación que permitan predecir la deserción estudiantil, "
        "comparando técnicas de aprendizaje automático y seleccionando la alternativa más adecuada según "
        "desempeño, interpretabilidad y reproducibilidad."
    )
    doc.add_heading("2.3 Objetivos Específicos", level=2)
    add_bullets(
        doc,
        [
            "Explorar la estructura, calidad y patrones principales del dataset.",
            "Preparar datasets procesados para escenarios de predicción temprana y tardía.",
            "Entrenar y comparar al menos cinco técnicas de clasificación.",
            "Evaluar los mejores modelos con métricas enfocadas en la clase Dropout.",
            "Interpretar las variables más influyentes y documentar el pipeline reproducible.",
        ],
    )
    doc.add_heading("2.4 KPIs e Indicadores de Éxito", level=2)
    add_table(
        doc,
        ["KPI", "Propósito", "Criterio usado en el proyecto"],
        [
            ["Recall Dropout", "Medir cuántos desertores reales son detectados.", "Prioritario para reducir falsos negativos."],
            ["F1 Dropout", "Equilibrar precision y recall en la clase de riesgo.", "Métrica principal de selección."],
            ["F1 Macro", "Evaluar desempeño balanceado entre clases.", "Métrica complementaria."],
            ["Accuracy", "Medir proporción general de aciertos.", "Indicador secundario por el desbalance."],
            ["Tiempo total", "Comparar costo computacional.", "Entrenamiento + predicción."],
        ],
        widths=[3, 6, 6],
    )

    doc.add_heading("III. Antecedentes y Fuentes", level=1)
    doc.add_paragraph(
        "El dataset utilizado proviene del UCI Machine Learning Repository y fue creado para estudiar la "
        "predicción de deserción y éxito académico en educación superior. La fuente reporta 4.424 instancias, "
        "36 características predictoras y una variable objetivo categórica con las clases Dropout, Enrolled "
        "y Graduate (Realinho et al., 2021)."
    )
    doc.add_paragraph(
        "El proyecto sigue CRISP-DM como marco metodológico, ya que organiza el trabajo en fases trazables "
        "y evita comenzar directamente por el modelado sin comprender los datos. Para la implementación se "
        "utilizó scikit-learn, que ofrece pipelines, validación cruzada y herramientas de interpretabilidad "
        "como permutation importance (Pedregosa et al., 2011; scikit-learn developers, 2026a, 2026b)."
    )

    doc.add_heading("IV. Requisitos del Proyecto", level=1)
    doc.add_heading("4.1 Requisitos Funcionales", level=2)
    add_bullets(
        doc,
        [
            "Cargar el dataset original y validar estructura, nulos y duplicados.",
            "Generar datasets procesados para escenarios early y late.",
            "Entrenar Logistic Regression, KNN, SVM, Decision Tree y Random Forest.",
            "Comparar métricas por modelo y escenario, incluyendo tiempos.",
            "Aplicar validación cruzada estratificada.",
            "Exportar modelos entrenados e inventario de artefactos.",
            "Evaluar los mejores modelos e interpretar variables relevantes.",
        ],
    )
    doc.add_heading("4.2 Requisitos No Funcionales", level=2)
    add_bullets(
        doc,
        [
            "Reproducibilidad mediante notebooks, semillas fijas y archivos CSV de salida.",
            "Interpretabilidad mediante análisis de errores y permutation importance.",
            "Eficiencia suficiente para ejecutar modelos clásicos con bajo tiempo de entrenamiento.",
            "Separación clara entre preparación, modelado y evaluación.",
            "Evitar fuga de información al encapsular transformaciones dentro de pipelines.",
        ],
    )

    doc.add_heading("V. Dataset", level=1)
    doc.add_heading("5.1 Descripción del Dataset", level=2)
    target_counts = raw["Target"].value_counts()
    add_table(
        doc,
        ["Elemento", "Valor"],
        [
            ["Registros", f"{raw.shape[0]}"],
            ["Columnas locales", f"{raw.shape[1]} incluyendo Target"],
            ["Variables predictoras reportadas por UCI", "36"],
            ["Tipo de tarea", "Clasificación"],
            ["Clases objetivo", ", ".join(target_counts.index.tolist())],
            ["Valores nulos detectados", f"{int(raw.isna().sum().sum())}"],
            ["Duplicados exactos", f"{int(raw.duplicated().sum())}"],
        ],
        widths=[6, 9],
    )
    add_figure(doc, "target_distribution.png", "Figura 1. Distribución de la variable objetivo en el dataset original.", 5.8)
    doc.add_heading("5.2 Fuente de los Datos", level=2)
    doc.add_paragraph(
        "La fuente corresponde al dataset Predict Students' Dropout and Academic Success, publicado en el "
        "UCI Machine Learning Repository con DOI 10.24432/C5MC89 y licencia CC BY 4.0."
    )
    doc.add_heading("5.3 Justificación del Dataset", level=2)
    doc.add_paragraph(
        "El dataset es pertinente porque incluye variables conocidas al ingreso, condiciones socioeconómicas "
        "e indicadores académicos de primer y segundo semestre, lo que permite construir escenarios de "
        "predicción temprana y tardía. Además, su tamaño permite aplicar validación experimental con modelos "
        "clásicos sin requerir infraestructura especializada."
    )

    doc.add_heading("VI. Metodología", level=1)
    doc.add_heading("6.1 Enfoque Metodológico", level=2)
    doc.add_paragraph(
        "Se utilizó CRISP-DM como guía general. Este enfoque permitió separar el análisis del problema, la "
        "preparación de datos, el modelado y la evaluación, manteniendo trazabilidad entre requisitos, "
        "artefactos y resultados."
    )
    doc.add_heading("6.2 Fases del Proyecto", level=2)
    add_table(
        doc,
        ["Fase", "Actividad principal", "Artefacto"],
        [
            ["Comprensión de datos", "EDA, distribución de Target y análisis de variables.", "02_data_understanding.ipynb"],
            ["Preparación", "Agrupación, limpieza y exportación de datasets.", "03_data_preparation.ipynb"],
            ["Modelado", "Entrenamiento, comparación, cross-validation y exportación.", "04_modeling.ipynb"],
            ["Evaluación", "Métricas finales, errores, interpretabilidad y ejemplo de pipeline.", "05_evaluation.ipynb"],
        ],
        widths=[4, 7, 5],
    )
    doc.add_heading("6.3 Planificación", level=2)
    doc.add_paragraph(
        "La planificación se organizó de manera incremental: primero se aseguró la calidad de datos, luego se "
        "construyeron datasets procesados reproducibles, posteriormente se compararon modelos y finalmente se "
        "profundizó la evaluación sobre los modelos seleccionados."
    )

    doc.add_heading("VII. Análisis Exploratorio de Datos (EDA) y Visualización", level=1)
    doc.add_heading("7.1 Análisis Descriptivo", level=2)
    doc.add_paragraph(
        f"El dataset contiene {raw.shape[0]} registros y {raw.shape[1]} columnas. No se detectaron valores "
        f"nulos ni filas duplicadas exactas. La variable objetivo está distribuida en Graduate "
        f"({target_counts['Graduate']} casos), Dropout ({target_counts['Dropout']} casos) y Enrolled "
        f"({target_counts['Enrolled']} casos), lo que evidencia un desbalance moderado."
    )
    doc.add_heading("7.2 Visualizaciones", level=2)
    doc.add_paragraph(
        "El EDA incluyó conteos de la variable objetivo, histogramas de variables numéricas, boxplots de "
        "rendimiento académico por clase, gráficos de variables financieras y matriz de correlación."
    )
    doc.add_heading("7.3 Hallazgos e Interpretación", level=2)
    add_bullets(
        doc,
        [
            "Los estudiantes Graduate presentan mayor rendimiento académico en aprobación y notas semestrales.",
            "Los estudiantes Dropout concentran más casos de bajo rendimiento y mayor proporción de deuda.",
            "Tuition fees up to date, Scholarship holder y Debtor aparecen como señales financieras relevantes.",
            "Las variables curriculares de primer y segundo semestre aportan información fuerte para el escenario late.",
        ],
    )

    doc.add_heading("VIII. Preprocesamiento y Calidad de Datos", level=1)
    doc.add_heading("8.1 Limpieza de Datos", level=2)
    doc.add_paragraph(
        "Se limpiaron nombres de columnas, se revisaron duplicados y se validó que el dataset original no "
        "presentara valores faltantes. No fue necesario eliminar filas por nulos."
    )
    doc.add_heading("8.2 Tratamiento de Valores Nulos", level=2)
    doc.add_paragraph(
        "Aunque el dataset procesado no contiene nulos, los pipelines de modelado incorporan imputación: "
        "mediana para variables numéricas y moda para variables categóricas. Esto hace el sistema más robusto "
        "ante futuros datos incompletos."
    )
    doc.add_heading("8.3 Transformaciones", level=2)
    doc.add_paragraph(
        "Se agruparon categorías de alta granularidad en variables educativas, ocupacionales, estado civil y "
        "vía de ingreso. En modelado, las variables categóricas se codifican con One-Hot Encoding dentro del "
        "pipeline y las variables numéricas se estandarizan solo para modelos sensibles a escala."
    )
    doc.add_heading("8.4 Evaluación de Calidad", level=2)
    processed_rows = []
    for path in sorted((PROJECT_ROOT / "data" / "processed").glob("*.csv")):
        df = pd.read_csv(path)
        processed_rows.append([path.name, df.shape[0], df.shape[1], int(df.isna().sum().sum()), int(df.duplicated().sum())])
    add_table(doc, ["Dataset", "Filas", "Columnas", "Nulos", "Duplicados"], processed_rows, widths=[6, 2, 2, 2, 2])

    doc.add_heading("IX. Comparación de Técnicas", level=1)
    doc.add_heading("9.1 Modelos Evaluados", level=2)
    doc.add_paragraph(
        "Se evaluaron cinco modelos: Logistic Regression, KNN, SVM, Decision Tree y Random Forest. La selección "
        "permite comparar modelos lineales, basados en distancia, margen máximo, árboles simples y ensambles."
    )
    doc.add_heading("9.2 Resultados Comparativos", level=2)
    model_rows = []
    for _, row in modeling.iterrows():
        scenario = row["dataset"].replace("dropout_graduate_", "")
        model_rows.append(
            [
                scenario,
                row["model"],
                fmt_num(row["accuracy"]),
                fmt_num(row["recall_dropout"]),
                fmt_num(row["f1_dropout"]),
                fmt_num(row["f1_macro"]),
                f"{row['total_time_seconds']:.3f}s",
            ]
        )
    add_table(
        doc,
        ["Esc.", "Modelo", "Acc.", "Recall D.", "F1 D.", "F1 Macro", "Tiempo"],
        model_rows,
        widths=[1.6, 4.2, 1.6, 2, 1.7, 2, 1.7],
    )
    add_figure(doc, "f1_dropout_comparison.png", "Figura 2. Comparación del F1 para la clase Dropout.", 6.2)
    doc.add_heading("9.3 Justificación de Selección", level=2)
    doc.add_paragraph(
        "Para el escenario early se seleccionó Logistic Regression, porque obtuvo el mayor F1 Dropout en test "
        "(0,715) y mantiene un tiempo de ejecución muy bajo. Para el escenario late se seleccionó SVM, porque "
        "alcanzó el mayor F1 Dropout en test (0,886) y un recall alto para la clase de abandono."
    )

    doc.add_heading("X. Arquitectura del Modelo", level=1)
    doc.add_heading("10.1 Modelo Seleccionado", level=2)
    best_rows = [
        [row["dataset"].replace("dropout_graduate_", ""), row["model"], fmt_num(row["accuracy"]), fmt_num(row["recall_dropout"]), fmt_num(row["f1_dropout"])]
        for _, row in best.iterrows()
    ]
    add_table(doc, ["Escenario", "Modelo seleccionado", "Accuracy", "Recall Dropout", "F1 Dropout"], best_rows, widths=[3, 5, 2, 3, 2.5])
    doc.add_heading("10.2 Parámetros e Hiperparámetros", level=2)
    add_table(
        doc,
        ["Modelo", "Configuración principal"],
        [
            ["Logistic Regression", "max_iter=2000, class_weight='balanced', random_state=42"],
            ["KNN", "n_neighbors=15"],
            ["SVM", "kernel='rbf', class_weight='balanced', random_state=42"],
            ["Decision Tree", "class_weight='balanced', random_state=42"],
            ["Random Forest", "n_estimators=300, class_weight='balanced', random_state=42, n_jobs=1"],
        ],
        widths=[5, 10],
    )
    doc.add_heading("10.3 Justificación Técnica", level=2)
    doc.add_paragraph(
        "La arquitectura se implementó con pipelines de scikit-learn: un ColumnTransformer separa variables "
        "numéricas y categóricas, aplica imputación, estandarización cuando corresponde y One-Hot Encoding. "
        "Este diseño reduce fuga de información, facilita validación cruzada y permite guardar el flujo completo "
        "como artefacto .joblib."
    )

    doc.add_heading("XI. Validación Experimental", level=1)
    doc.add_heading("11.1 División de Datos", level=2)
    doc.add_paragraph(
        "Se utilizó una partición train/test estratificada con 80% de entrenamiento y 20% de prueba, usando "
        "random_state=42. En los datasets binarios quedaron 2.904 registros de entrenamiento y 726 de prueba."
    )
    doc.add_heading("11.2 Cross-Validation", level=2)
    cv_rows = []
    for _, row in cv.iterrows():
        cv_rows.append(
            [
                row["dataset"].replace("dropout_graduate_", ""),
                row["model"],
                fmt_num(row["cv_f1_dropout_mean"]),
                fmt_num(row["cv_f1_dropout_std"]),
                fmt_num(row["cv_recall_dropout_mean"]),
                fmt_num(row["cv_f1_macro_mean"]),
            ]
        )
    add_table(doc, ["Esc.", "Modelo", "CV F1 D.", "Std", "CV Recall D.", "CV F1 Macro"], cv_rows, widths=[1.5, 4, 2, 1.5, 2.5, 2.5])
    doc.add_heading("11.3 Estrategia de Validación", level=2)
    doc.add_paragraph(
        "La validación cruzada estratificada de 5 folds se usó para estimar estabilidad de resultados y conservar "
        "proporciones de clases en cada fold. La selección final consideró tanto test como validación cruzada, "
        "manteniendo foco en la detección de Dropout."
    )

    doc.add_heading("XII. Evaluación e Interpretabilidad", level=1)
    doc.add_heading("12.1 Métricas de Evaluación", level=2)
    eval_rows = [
        [row["dataset"].replace("dropout_graduate_", ""), row["model"], fmt_num(row["accuracy"]), fmt_num(row["precision_dropout"]), fmt_num(row["recall_dropout"]), fmt_num(row["f1_dropout"])]
        for _, row in evaluation.iterrows()
    ]
    add_table(doc, ["Esc.", "Modelo", "Accuracy", "Precision D.", "Recall D.", "F1 D."], eval_rows, widths=[2, 4.5, 2, 2.5, 2.5, 2])
    doc.add_page_break()
    doc.add_heading("12.2 Análisis de Resultados", level=2)
    error_labels = {
        "correct": "Correctos",
        "false_negative_dropout": "Falsos negativos Dropout",
        "false_positive_dropout": "Falsos positivos Dropout",
    }
    err_rows = [
        [
            row["dataset"].replace("dropout_graduate_", ""),
            error_labels.get(row["error_type"], row["error_type"]),
            int(row["count"]),
            f"{row['percentage']:.1f}%",
        ]
        for _, row in errors.iterrows()
    ]
    add_table(doc, ["Escenario", "Tipo de resultado", "Casos", "Porcentaje"], err_rows, widths=[3, 6, 2, 3])
    add_figure(doc, "error_summary.png", "Figura 3. Resultados correctos y errores relevantes en el conjunto de prueba.", 5.8)
    doc.add_paragraph(
        "El escenario late reduce los falsos negativos de Dropout de 78 a 42 casos y los falsos positivos de "
        "86 a 20 casos. Esto confirma que las variables académicas iniciales aportan valor predictivo. Sin embargo, "
        "para acciones preventivas antes de observar el rendimiento universitario, el escenario early sigue siendo "
        "operativamente relevante."
    )
    doc.add_heading("12.3 Interpretabilidad del Modelo", level=2)
    top_imp = importance.groupby("dataset").head(5)
    imp_rows = [
        [row["dataset"].replace("dropout_graduate_", ""), row["feature"], fmt_num(row["importance_mean"])]
        for _, row in top_imp.iterrows()
    ]
    add_table(doc, ["Esc.", "Variable", "Importancia media"], imp_rows, widths=[2, 9, 3])
    add_figure(doc, "importance_dropout_graduate_early.png", "Figura 4. Variables más relevantes en el modelo early.", 5.8)
    add_figure(doc, "importance_dropout_graduate_late.png", "Figura 5. Variables más relevantes en el modelo late.", 5.8)
    doc.add_paragraph(
        "En el escenario early predominan variables financieras y de ingreso, como Tuition fees up to date, "
        "Scholarship holder y Application mode grouped. En el escenario late adquieren mayor peso variables "
        "curriculares, coherente con el aumento de desempeño observado."
    )

    doc.add_heading("XIII. Sistema y Pipeline", level=1)
    doc.add_heading("13.1 Arquitectura del Sistema", level=2)
    add_numbered(
        doc,
        [
            "Carga de data.csv desde data/raw.",
            "Preparación y exportación de datasets procesados en data/processed.",
            "Entrenamiento y comparación en 04_modeling.ipynb.",
            "Exportación de modelos completos en models/*.joblib.",
            "Evaluación, interpretabilidad y ejemplo de predicción en 05_evaluation.ipynb.",
        ],
    )
    doc.add_heading("13.2 Pipeline del Modelo", level=2)
    doc.add_paragraph(
        "El pipeline recibe datos con las mismas columnas del dataset procesado, imputa valores, codifica "
        "categorías, escala variables numéricas si el algoritmo lo requiere y genera la predicción final. "
        "Los mejores pipelines quedaron guardados como best_dropout_graduate_early.joblib y "
        "best_dropout_graduate_late.joblib."
    )

    doc.add_heading("XIV. Repositorio", level=1)
    doc.add_heading("14.1 Estructura del Proyecto", level=2)
    add_table(
        doc,
        ["Carpeta/archivo", "Contenido"],
        [
            ["data/raw", "Dataset original."],
            ["data/processed", "Datasets procesados early/late y multiclass/binarios."],
            ["notebooks", "EDA, preparación, modelado y evaluación."],
            ["models", "Pipelines entrenados en formato .joblib."],
            ["reports", "Métricas, validación cruzada, errores e interpretabilidad."],
            ["README.md", "Documentación de estructura y artefactos."],
        ],
        widths=[5, 10],
    )
    doc.add_heading("14.2 Documentación (README)", level=2)
    doc.add_paragraph(
        "El README describe la estructura del proyecto, los datasets procesados, modelos exportados y reportes "
        "generados, lo que facilita la revisión externa."
    )
    doc.add_heading("14.3 Reproducibilidad", level=2)
    add_bullets(
        doc,
        [
            "Ejecutar 02_data_understanding.ipynb para revisar EDA.",
            "Ejecutar 03_data_preparation.ipynb para regenerar datasets procesados.",
            "Ejecutar 04_modeling.ipynb para entrenar, validar y exportar modelos.",
            "Ejecutar 05_evaluation.ipynb para generar evaluación final e interpretabilidad.",
        ],
    )

    doc.add_heading("XV. Mejoras y Limitaciones", level=1)
    doc.add_heading("15.1 Limitaciones del Proyecto", level=2)
    add_bullets(
        doc,
        [
            "El dataset proviene de una institución específica, por lo que la generalización a otras realidades requiere validación externa.",
            "El escenario late obtiene mejor desempeño, pero usa información académica posterior al ingreso.",
            "No se realizó optimización exhaustiva de hiperparámetros mediante grid search o random search.",
            "La interpretabilidad por permutación depende del modelo entrenado y de las correlaciones entre variables.",
        ],
    )
    doc.add_heading("15.2 Propuestas de Mejora", level=2)
    add_bullets(
        doc,
        [
            "Incorporar búsqueda sistemática de hiperparámetros.",
            "Evaluar calibración de probabilidades para priorizar intervenciones.",
            "Agregar explicación local por estudiante, por ejemplo con SHAP o LIME.",
            "Validar el modelo con datos de otro periodo o institución.",
            "Diseñar un tablero simple para seguimiento de estudiantes en riesgo.",
        ],
    )

    doc.add_heading("XVI. Conclusiones", level=1)
    doc.add_paragraph(
        "El proyecto logró construir una solución reproducible para predicción de deserción estudiantil, "
        "cubriendo EDA, preprocesamiento, comparación de cinco modelos, validación cruzada, evaluación final, "
        "interpretabilidad y exportación de pipelines. Los resultados muestran que el escenario late tiene el "
        "mejor desempeño predictivo, especialmente con SVM, alcanzando F1 Dropout de 0,886 y recall de 0,852. "
        "No obstante, el escenario early con Logistic Regression es valioso para intervención preventiva, ya que "
        "usa información disponible antes de observar desempeño académico universitario."
    )
    doc.add_paragraph(
        "La solución propuesta no reemplaza el juicio institucional, pero ofrece una base analítica para priorizar "
        "acompañamiento y reducir riesgo de abandono. Su valor principal está en combinar métricas, interpretabilidad "
        "y reproducibilidad para apoyar decisiones informadas."
    )

    doc.add_heading("XVII. Referencias (APA 7)", level=1)
    refs = [
        "Pedregosa, F., Varoquaux, G., Gramfort, A., Michel, V., Thirion, B., Grisel, O., Blondel, M., Prettenhofer, P., Weiss, R., Dubourg, V., Vanderplas, J., Passos, A., Cournapeau, D., Brucher, M., Perrot, M., & Duchesnay, E. (2011). Scikit-learn: Machine learning in Python. Journal of Machine Learning Research, 12, 2825-2830.",
        "Realinho, V., Vieira Martins, M., Machado, J., & Baptista, L. (2021). Predict Students' Dropout and Academic Success [Dataset]. UCI Machine Learning Repository. https://doi.org/10.24432/C5MC89",
        "scikit-learn developers. (2026a). Cross-validation: evaluating estimator performance. scikit-learn documentation. https://scikit-learn.org/stable/modules/cross_validation.html",
        "scikit-learn developers. (2026b). Permutation feature importance. scikit-learn documentation. https://scikit-learn.org/stable/modules/permutation_importance.html",
        "Wirth, R., & Hipp, J. (2000). CRISP-DM: Towards a standard process model for data mining. Proceedings of the 4th International Conference on the Practical Applications of Knowledge Discovery and Data Mining.",
    ]
    for ref in refs:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.left_indent = Cm(0.7)
        p.paragraph_format.first_line_indent = Cm(-0.7)
        p.add_run(ref)

    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUTPUT_PATH)
    print(OUTPUT_PATH)


if __name__ == "__main__":
    main()
