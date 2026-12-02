"""Build an editable DOCX report from REPORT.md."""

from __future__ import annotations

from pathlib import Path
import csv
import json

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import markdown
from bs4 import BeautifulSoup, NavigableString, Tag
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "REPORT.md"
OUTPUT = ROOT / "reports" / "REPORT.docx"
GENERATED = ROOT / "reports" / "generated"
FIGURES = ROOT / "reports" / "figures"
COLORS = ["#47ccb0", "#f4755d", "#d5e672"]


def read_csv(filename: str) -> list[dict[str, str]]:
    with (GENERATED / filename).open(encoding="utf-8", newline="") as source:
        return list(csv.DictReader(source))


def generate_figures() -> None:
    summary = json.loads((GENERATED / "experiment_summary.json").read_text(encoding="utf-8"))
    FIGURES.mkdir(parents=True, exist_ok=True)
    plt.rcParams.update({"font.size": 10, "axes.titlesize": 12, "figure.facecolor": "white"})

    class_counts = summary["class_counts"]
    fig, axis = plt.subplots(figsize=(7.4, 3.2))
    bars = axis.bar(["Benign", "Malicious"], [class_counts["benign"], class_counts["malicious"]], color=COLORS[:2])
    axis.set_title("Классы в стратифицированной выборке BODMAS")
    axis.set_ylabel("Число записей")
    axis.grid(axis="y", alpha=0.2)
    axis.bar_label(bars, padding=3, fmt="%d")
    fig.tight_layout()
    fig.savefig(FIGURES / "class_distribution.png", dpi=170)
    plt.close(fig)

    rows = read_csv("test_metrics.csv")
    model_names = [row["Модель"] for row in rows]
    metric_names = ["Accuracy", "Precision", "Recall", "F1", "ROC-AUC"]
    fig, axes = plt.subplots(1, 2, figsize=(10.5, 4.0), gridspec_kw={"width_ratios": [1.65, 1]})
    width = 0.14
    offsets = [(index - 2) * width for index in range(len(model_names))]
    for model_index, row in enumerate(rows):
        values = [float(row[name]) for name in metric_names]
        axes[0].bar([index + offsets[model_index] for index in range(len(metric_names))], values, width=width, label=model_names[model_index], color=COLORS[model_index])
    axes[0].set_xticks(range(len(metric_names)), metric_names, rotation=20, ha="right")
    axes[0].set_ylim(0.9, 1.005)
    axes[0].set_title("Test-метрики моделей")
    axes[0].grid(axis="y", alpha=0.2)
    axes[0].legend(fontsize=7)
    matrix = summary["confusion_matrix"]["values"]
    axes[1].imshow(matrix, cmap="GnBu")
    axes[1].set_xticks([0, 1], ["benign", "malicious"])
    axes[1].set_yticks([0, 1], ["benign", "malicious"])
    axes[1].set_xlabel("Предсказано")
    axes[1].set_ylabel("Фактически")
    axes[1].set_title("Confusion matrix · Random Forest")
    for row_index in range(2):
        for column_index in range(2):
            axes[1].text(column_index, row_index, str(matrix[row_index][column_index]), ha="center", va="center", fontsize=12, color="#102525")
    fig.tight_layout()
    fig.savefig(FIGURES / "test_metrics_and_confusion.png", dpi=170)
    plt.close(fig)

    importance = read_csv("permutation_importance.csv")[:5]
    importance.reverse()
    fig, axis = plt.subplots(figsize=(7.4, 3.4))
    axis.barh([row["признак"] for row in importance], [float(row["среднее_падение_F1"]) for row in importance], color=COLORS[0])
    axis.set_title("Permutation importance · top-5 из выбранного top-30")
    axis.set_xlabel("Среднее падение F1")
    axis.grid(axis="x", alpha=0.2)
    fig.tight_layout()
    fig.savefig(FIGURES / "permutation_importance.png", dpi=170)
    plt.close(fig)

    stress = read_csv("stress_test_metrics.csv")
    fig, axis = plt.subplots(figsize=(7.4, 3.4))
    x_values = list(range(len(stress)))
    axis.plot(x_values, [float(row["Recall"]) for row in stress], marker="o", linewidth=2.5, color=COLORS[1], label="Recall")
    axis.plot(x_values, [float(row["F1"]) for row in stress], marker="o", linewidth=2.5, color=COLORS[0], label="F1")
    axis.set_xticks(x_values, [row["Сценарий"] for row in stress], rotation=12, ha="right")
    axis.set_ylim(0, 1.05)
    axis.set_title("Метрики при контролируемом искажении признаков")
    axis.grid(axis="y", alpha=0.2)
    axis.legend()
    fig.tight_layout()
    fig.savefig(FIGURES / "stress_test.png", dpi=170)
    plt.close(fig)


def add_page_number(paragraph) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    placeholder = OxmlElement("w:t")
    placeholder.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.extend([begin, instruction, separate, placeholder, end])
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(92, 111, 111)


def shade_cell(cell, fill: str) -> None:
    properties = cell._tc.get_or_add_tcPr()
    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), fill)
    properties.append(shading)


def add_inline(paragraph, node, bold: bool = False, italic: bool = False, code: bool = False) -> None:
    if isinstance(node, NavigableString):
        run = paragraph.add_run(str(node))
        run.bold = bold
        run.italic = italic
        if code:
            run.font.name = "Consolas"
            run.font.size = Pt(9)
        return
    if not isinstance(node, Tag):
        return

    next_bold = bold or node.name in {"strong", "b"}
    next_italic = italic or node.name in {"em", "i"}
    next_code = code or node.name == "code"
    if node.name == "a":
        for child in node.children:
            add_inline(paragraph, child, next_bold, next_italic, next_code)
        url = node.get("href", "")
        if url:
            run = paragraph.add_run(f" ({url})")
            run.font.size = Pt(8)
            run.font.color.rgb = RGBColor(54, 117, 112)
        return
    if node.name == "img":
        image_path = (ROOT / node.get("src", "")).resolve()
        if image_path.is_file():
            paragraph.add_run().add_picture(str(image_path), width=Inches(6.1))
        return
    for child in node.children:
        add_inline(paragraph, child, next_bold, next_italic, next_code)


def fill_table(document: Document, table_tag: Tag) -> None:
    rows = table_tag.find_all("tr")
    if not rows:
        return
    column_count = max(len(row.find_all(["th", "td"], recursive=False)) for row in rows)
    table = document.add_table(rows=0, cols=column_count)
    table.style = "Table Grid"
    for row_index, html_row in enumerate(rows):
        cells = html_row.find_all(["th", "td"], recursive=False)
        word_cells = table.add_row().cells
        for column_index, html_cell in enumerate(cells):
            word_cell = word_cells[column_index]
            word_cell.text = ""
            paragraph = word_cell.paragraphs[0]
            for child in html_cell.children:
                add_inline(paragraph, child)
            for run in paragraph.runs:
                run.font.size = Pt(8.5)
                if row_index == 0:
                    run.bold = True
                    run.font.color.rgb = RGBColor(255, 255, 255)
            if row_index == 0:
                shade_cell(word_cell, "174D4A")


def add_list(document: Document, list_tag: Tag, ordered: bool = False) -> None:
    style = "List Number" if ordered else "List Bullet"
    for item in list_tag.find_all("li", recursive=False):
        paragraph = document.add_paragraph(style=style)
        for child in item.children:
            if isinstance(child, Tag) and child.name in {"ul", "ol"}:
                continue
            add_inline(paragraph, child)


def main() -> None:
    generate_figures()
    source_text = SOURCE.read_text(encoding="utf-8")
    body_text = source_text[source_text.index("## Аннотация"):]
    html = markdown.markdown(body_text, extensions=["tables", "fenced_code"])
    soup = BeautifulSoup(html, "html.parser")

    document = Document()
    section = document.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(2.4)
    section.right_margin = Cm(2.0)

    normal = document.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)
    normal.paragraph_format.line_spacing = 1.25
    normal.paragraph_format.space_after = Pt(6)
    for style_name, size, color in [("Heading 1", 16, "174D4A"), ("Heading 2", 12, "246B65")]:
        style = document.styles[style_name]
        style.font.name = "Calibri"
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor.from_string(color)

    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_before = Pt(90)
    title.paragraph_format.space_after = Pt(20)
    title_run = title.add_run("КЛАССИФИКАЦИЯ ВРЕДОНОСНЫХ\nИ ЛЕГИТИМНЫХ PE-ФАЙЛОВ")
    title_run.bold = True
    title_run.font.name = "Georgia"
    title_run.font.size = Pt(24)
    title_run.font.color.rgb = RGBColor(23, 77, 74)

    subtitle = document.add_paragraph("по статическим признакам")
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.runs[0].font.name = "Georgia"
    subtitle.runs[0].font.size = Pt(16)
    subtitle.runs[0].italic = True

    course = document.add_paragraph("Командный проект по курсу «Основы ИИ в кибербезопасности»")
    course.alignment = WD_ALIGN_PARAGRAPH.CENTER
    course.paragraph_format.space_before = Pt(28)

    team = document.add_paragraph("Команда из четырёх участников · 2 декабря 2026 года")
    team.alignment = WD_ALIGN_PARAGRAPH.CENTER
    team.paragraph_format.space_before = Pt(8)

    roster = document.add_table(rows=1, cols=2)
    roster.style = "Table Grid"
    roster.rows[0].cells[0].text = "Участник"
    roster.rows[0].cells[1].text = "Роль"
    for cell in roster.rows[0].cells:
        shade_cell(cell, "174D4A")
        for run in cell.paragraphs[0].runs:
            run.bold = True
            run.font.color.rgb = RGBColor(255, 255, 255)
    for name, role in [
        ("Абдуллаев Рустам", "Data engineer"),
        ("Ахметов Омар", "ML engineer"),
        ("Нурмолда Нурмухаммед", "Evaluation & XAI analyst"),
        ("Хан Дмитрий", "Security analyst / team lead"),
    ]:
        cells = roster.add_row().cells
        cells[0].text = name
        cells[1].text = role
        for cell in cells:
            for run in cell.paragraphs[0].runs:
                run.font.size = Pt(10)

    note = document.add_paragraph("Эксперимент: BODMAS NPZ · выборка 10 000 из 134 435 · random_state=42")
    note.alignment = WD_ALIGN_PARAGRAPH.CENTER
    note.paragraph_format.space_before = Pt(18)
    note.runs[0].font.size = Pt(10)
    note.runs[0].font.color.rgb = RGBColor(92, 111, 111)
    document.add_page_break()

    footer = section.footer.paragraphs[0]
    add_page_number(footer)

    for element in soup.contents:
        if not isinstance(element, Tag):
            continue
        if element.name == "h2":
            document.add_heading(element.get_text(" ", strip=True), level=1)
        elif element.name == "h3":
            document.add_heading(element.get_text(" ", strip=True), level=2)
        elif element.name == "p":
            paragraph = document.add_paragraph()
            for child in element.children:
                if isinstance(child, Tag) and child.name == "img":
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                add_inline(paragraph, child)
        elif element.name == "table":
            fill_table(document, element)
            document.add_paragraph()
        elif element.name == "ul":
            add_list(document, element)
        elif element.name == "ol":
            add_list(document, element, ordered=True)
        elif element.name == "blockquote":
            paragraph = document.add_paragraph(style="Quote")
            paragraph.paragraph_format.left_indent = Cm(0.7)
            for child in element.children:
                if isinstance(child, Tag):
                    for nested in child.children:
                        add_inline(paragraph, nested, italic=True)

    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    document.save(OUTPUT)
    print(f"DOCX saved: {OUTPUT.relative_to(ROOT)}")


if __name__ == "__main__":
    main()