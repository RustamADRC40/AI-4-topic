"""Build the editable 10-slide defense deck from generated experiment metrics."""

from __future__ import annotations

import csv
import json
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


ROOT = Path(__file__).resolve().parents[1]
GENERATED = ROOT / "reports" / "generated"
SUMMARY_PATH = GENERATED / "experiment_summary.json"
OUTPUT = ROOT / "presentation.pptx"

INK = RGBColor(17, 29, 30)
SURFACE = RGBColor(28, 44, 44)
SURFACE_ALT = RGBColor(36, 55, 54)
PAPER = RGBColor(244, 244, 235)
MUTED = RGBColor(170, 186, 180)
TEAL = RGBColor(71, 204, 176)
LIME = RGBColor(213, 230, 114)
CORAL = RGBColor(244, 117, 93)
LINE = RGBColor(65, 85, 82)
FONT_HEAD = "Georgia"
FONT_BODY = "Aptos"


def load_csv(filename: str) -> list[dict[str, str]]:
    with (GENERATED / filename).open(encoding="utf-8", newline="") as source:
        return list(csv.DictReader(source))


def add_box(slide, x, y, width, height, fill, line=None):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.color.rgb = line or fill
    return shape


def add_text(
    slide,
    text: str,
    x: float,
    y: float,
    width: float,
    height: float,
    size: float = 18,
    color=PAPER,
    bold: bool = False,
    font: str = FONT_BODY,
    align=PP_ALIGN.LEFT,
):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(width), Inches(height))
    frame = shape.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.margin_left = Inches(0.02)
    frame.margin_right = Inches(0.02)
    frame.margin_top = Inches(0.02)
    frame.margin_bottom = Inches(0.02)
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    paragraph = frame.paragraphs[0]
    paragraph.text = text
    paragraph.alignment = align
    paragraph.font.name = font
    paragraph.font.size = Pt(size)
    paragraph.font.bold = bold
    paragraph.font.color.rgb = color
    return shape


def add_base(prs: Presentation, number: int, kicker: str, title: str):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = INK
    add_box(slide, 0.48, 0.48, 0.12, 0.35, TEAL)
    add_text(slide, kicker.upper(), 0.78, 0.43, 7.5, 0.34, 10, TEAL, True)
    add_text(slide, title, 0.75, 0.92, 11.85, 0.65, 27, PAPER, True, FONT_HEAD)
    add_box(slide, 0.75, 7.05, 11.85, 0.012, LINE)
    add_text(slide, "AI × CYBERSECURITY  /  BODMAS", 0.78, 7.12, 7.0, 0.2, 8, MUTED)
    add_text(slide, f"{number:02d} / 10", 11.2, 7.1, 1.4, 0.22, 9, MUTED, align=PP_ALIGN.RIGHT)
    return slide


def add_metric_card(slide, x, y, label, value, note, accent=TEAL):
    add_box(slide, x, y, 2.82, 1.3, SURFACE)
    add_box(slide, x, y, 0.06, 1.3, accent)
    add_text(slide, label.upper(), x + 0.2, y + 0.15, 2.4, 0.2, 9, MUTED, True)
    add_text(slide, value, x + 0.2, y + 0.4, 2.4, 0.45, 25, PAPER, True, FONT_HEAD)
    add_text(slide, note, x + 0.2, y + 0.94, 2.4, 0.2, 9, MUTED)


def add_bar(slide, x, y, label, value, max_value, color=TEAL, width=5.0, display=None):
    add_text(slide, label, x, y - 0.02, 2.4, 0.28, 12, PAPER, True)
    add_box(slide, x + 2.5, y + 0.04, width, 0.2, SURFACE_ALT)
    fill_width = max(0.02, width * float(value) / max_value)
    add_box(slide, x + 2.5, y + 0.04, fill_width, 0.2, color)
    add_text(slide, display or f"{float(value):.4f}", x + 2.5 + width + 0.15, y - 0.04, 0.9, 0.3, 10, PAPER)


def add_bullet(slide, text, x, y, width, color=PAPER, size=15, accent=TEAL):
    add_box(slide, x, y + 0.08, 0.07, 0.07, accent)
    add_text(slide, text, x + 0.22, y, width - 0.22, 0.6, size, color)


def build_deck() -> None:
    summary = json.loads(SUMMARY_PATH.read_text(encoding="utf-8"))
    validation = load_csv("validation_metrics.csv")
    tests = load_csv("test_metrics.csv")
    stress = load_csv("stress_test_metrics.csv")
    importance = load_csv("permutation_importance.csv")

    if summary.get("data_mode") != "real_dataset":
        raise ValueError("Refusing to build a final defense deck from synthetic metrics.")

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "Классификация PE-файлов по статическим признакам"
    prs.core_properties.subject = "Защита командного проекта по основам ИИ в кибербезопасности"
    prs.core_properties.author = "Команда проекта"

    winner = summary["selection"]["model"]
    metrics = summary["test_metrics"]
    benign = summary["class_counts"]["benign"]
    malicious = summary["class_counts"]["malicious"]
    cm = summary["confusion_matrix"]["values"]

    # 1. Opening
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = INK
    add_box(slide, 0, 0, 0.2, 7.5, TEAL)
    add_text(slide, "КОМАНДНЫЙ ПРОЕКТ · ИИ В КИБЕРБЕЗОПАСНОСТИ", 0.85, 0.75, 9.7, 0.35, 11, TEAL, True)
    add_text(slide, "Классификация\nвредоносных и легитимных\nPE-файлов", 0.82, 1.55, 8.6, 2.65, 31, PAPER, True, FONT_HEAD)
    add_text(slide, "Статические признаки · BODMAS · human-in-the-loop triage", 0.88, 4.52, 8.0, 0.55, 16, MUTED)
    add_box(slide, 9.75, 1.7, 2.65, 2.7, SURFACE)
    add_text(slide, "TEST F1", 10.05, 2.05, 2.0, 0.28, 11, MUTED, True)
    add_text(slide, f"{metrics['F1']:.3f}", 10.03, 2.42, 2.0, 0.9, 38, LIME, True, FONT_HEAD)
    add_text(slide, "Random Forest\n10 000 / 134 435 строк", 10.05, 3.45, 2.05, 0.7, 12, PAPER)
    add_text(slide, "Абдуллаев Рустам · Ахметов Омар · Нурмолда Нурмухаммед · Хан Дмитрий", 0.88, 6.55, 10.7, 0.35, 11, PAPER)
    add_text(slide, "01 / 10", 11.2, 7.1, 1.4, 0.22, 9, MUTED, align=PP_ALIGN.RIGHT)

    # 2. Problem and boundary
    slide = add_base(prs, 2, "01 · Постановка задачи", "Модель помогает сортировать очередь, не блокирует файлы")
    add_box(slide, 0.82, 1.9, 5.45, 3.7, SURFACE)
    add_text(slide, "ЧТО ДЕЛАЕМ", 1.1, 2.15, 4.6, 0.3, 12, TEAL, True)
    add_bullet(slide, "Классифицируем заранее извлечённые PE-признаки", 1.1, 2.75, 4.8)
    add_bullet(slide, "Сравниваем baseline, ансамбль деревьев и MLP", 1.1, 3.55, 4.8)
    add_bullet(slide, "Оцениваем ошибки и устойчивость входной таблицы", 1.1, 4.35, 4.8)
    add_box(slide, 6.55, 1.9, 5.75, 3.7, SURFACE)
    add_text(slide, "ЧЕГО НЕ ДЕЛАЕМ", 6.85, 2.15, 4.8, 0.3, 12, CORAL, True)
    add_bullet(slide, "Не скачиваем и не запускаем PE-образцы", 6.85, 2.75, 4.95, accent=CORAL)
    add_bullet(slide, "Не используем модель для автономной блокировки", 6.85, 3.55, 4.95, accent=CORAL)
    add_bullet(slide, "Не заявляем production-качество по benchmark split", 6.85, 4.35, 4.95, accent=CORAL)
    add_text(slide, "Выход модели — сигнал для ручного triage, а не вердикт о безопасности файла.", 1.05, 6.0, 11.0, 0.45, 17, LIME, True)

    # 3. Dataset
    slide = add_base(prs, 3, "02 · Данные", "BODMAS: открытые признаки, без исполняемых образцов")
    add_metric_card(slide, 0.85, 1.9, "Исходный набор", f"{summary['source_rows']:,}".replace(",", " "), "строк в NPZ")
    add_metric_card(slide, 3.85, 1.9, "Выборка", f"{summary['loaded_rows']:,}".replace(",", " "), "стратифицировано · seed 42", LIME)
    add_metric_card(slide, 6.85, 1.9, "После очистки", f"{summary['feature_count']:,}".replace(",", " "), "признаков")
    add_metric_card(slide, 9.85, 1.9, "Test", f"{summary['split_sizes']['test']:,}".replace(",", " "), "строк", CORAL)
    add_text(slide, "Распределение классов в выбранных 10 000 строках", 0.9, 3.75, 6.0, 0.35, 15, PAPER, True)
    total = benign + malicious
    bar_x, bar_y, bar_width = 1.0, 4.45, 10.7
    add_box(slide, bar_x, bar_y, bar_width * benign / total, 0.55, TEAL)
    add_box(slide, bar_x + bar_width * benign / total, bar_y, bar_width * malicious / total, 0.55, CORAL)
    add_text(slide, f"Benign  {benign:,}".replace(",", " "), 1.0, 5.2, 4.5, 0.35, 14, TEAL, True)
    add_text(slide, f"Malicious  {malicious:,}".replace(",", " "), 6.6, 5.2, 4.5, 0.35, 14, CORAL, True)
    add_text(slide, "Metadata с датами/семействами отсутствует → временной split и family-анализ не выполнены.", 0.95, 6.05, 11.5, 0.55, 13, MUTED)

    # 4. Method
    slide = add_base(prs, 4, "03 · Протокол", "Разбиение сохраняет доли классов")
    split = [("TRAIN", 6400, TEAL), ("VALIDATION", 1600, LIME), ("TEST", 2000, CORAL)]
    x = 1.0
    for label, count, color in split:
        width = 10.8 * count / 10000
        add_box(slide, x, 2.05, width, 0.82, color)
        add_text(slide, f"{label}\n{count:,}".replace(",", " "), x + 0.1, 2.13, width - 0.2, 0.55, 15, INK, True, align=PP_ALIGN.CENTER)
        x += width
    add_text(slide, "Очистка", 1.0, 3.45, 2.3, 0.35, 17, TEAL, True)
    add_text(slide, "Фильтр бинарных меток · конечные числовые значения · удаление 68 константных признаков · пропусков в выборке нет", 1.0, 3.9, 10.9, 0.8, 15, PAPER)
    add_text(slide, "Защита от утечки", 1.0, 4.95, 2.8, 0.35, 17, LIME, True)
    add_text(slide, "Импутация и масштабирование обучаются внутри Pipeline только на train. Кандидат выбирается по validation F1; test остаётся для итоговой оценки.", 1.0, 5.4, 10.9, 0.8, 15, PAPER)

    # 5. Validation
    slide = add_base(prs, 5, "04 · Сравнение моделей", "Random Forest выбран по validation F1")
    validation_f1 = {row["Модель"]: float(row["F1"]) for row in validation}
    validation_labels = ["Logistic Regression", "Random Forest", "MLP (нейросеть)"]
    for index, label in enumerate(validation_labels):
        color = LIME if label == winner else TEAL
        add_bar(slide, 1.0, 2.0 + index * 0.85, label, validation_f1[label], 1.0, color, 6.0, f"{validation_f1[label]:.4f}")
    add_box(slide, 1.0, 5.0, 10.8, 0.95, SURFACE)
    add_text(slide, "Критерий выбора: F1 на validation · порог 0,5 · гиперпараметры на test не подбирались", 1.28, 5.23, 10.2, 0.42, 15, PAPER)

    # 6. Test results and confusion matrix
    slide = add_base(prs, 6, "05 · Test", "Качество высокое на сэмпле; ошибки всё равно остаются")
    headers = ["Модель", "Accuracy", "Precision", "Recall", "F1", "ROC-AUC"]
    x0, y0 = 0.85, 1.9
    widths = [3.0, 1.55, 1.55, 1.45, 1.25, 1.55]
    x = x0
    for header, width in zip(headers, widths):
        add_box(slide, x, y0, width, 0.48, SURFACE_ALT)
        add_text(slide, header, x + 0.05, y0 + 0.05, width - 0.1, 0.32, 10, TEAL, True, align=PP_ALIGN.CENTER)
        x += width
    for row_index, label in enumerate(validation_labels):
        row = next(item for item in tests if item["Модель"] == label)
        y = y0 + 0.48 + row_index * 0.55
        values = [label, *[f"{float(row[key]):.4f}" for key in ["Accuracy", "Precision", "Recall", "F1", "ROC-AUC"]]]
        x = x0
        fill = SURFACE if row_index % 2 == 0 else INK
        for value, width in zip(values, widths):
            add_box(slide, x, y, width, 0.52, fill, LINE)
            add_text(slide, value, x + 0.05, y + 0.05, width - 0.1, 0.34, 10, PAPER, value == winner, align=PP_ALIGN.CENTER)
            x += width
    add_text(slide, "Confusion matrix · строки: факт · столбцы: предсказание", 0.9, 4.55, 6.0, 0.35, 13, MUTED, True)
    labels = [["1 132", "16 FP"], ["26 FN", "826"]]
    colors = [[SURFACE_ALT, CORAL], [CORAL, TEAL]]
    for r in range(2):
        for c in range(2):
            add_box(slide, 7.6 + c * 1.65, 4.0 + r * 0.92, 1.55, 0.82, colors[r][c])
            add_text(slide, labels[r][c], 7.7 + c * 1.65, 4.18 + r * 0.92, 1.35, 0.35, 15, PAPER, True, align=PP_ALIGN.CENTER)
    add_text(slide, f"F1 {metrics['F1']:.4f}  ·  precision {metrics['Precision']:.4f}  ·  recall {metrics['Recall']:.4f}  ·  ROC-AUC {metrics['ROC-AUC']:.4f}", 0.92, 5.7, 11.5, 0.4, 14, LIME, True)

    # 7. Explainability
    slide = add_base(prs, 7, "06 · XAI", "Важность помогает исследовать модель, но не доказывает причинность")
    top = importance[:5]
    max_importance = max(float(row["среднее_падение_F1"]) for row in top)
    for index, row in enumerate(top):
        value = float(row["среднее_падение_F1"])
        add_bar(slide, 1.0, 1.9 + index * 0.68, row["признак"], value, max_importance, TEAL, 6.0, f"{value:.5f}")
    add_box(slide, 1.0, 5.75, 10.8, 0.72, SURFACE)
    add_text(slide, "Top-30 предварительно ранжированы Random Forest; permutation F1 рассчитан на 2 000 test-строках, 3 повтора.", 1.22, 5.91, 10.3, 0.35, 12, MUTED)
    add_text(slide, "Индексы признаков не имеют подключённых семантических имён в текущей копии BODMAS.", 1.0, 6.55, 10.8, 0.3, 11, LIME)

    # 8. Stress results
    slide = add_base(prs, 8, "07 · Стресс-тест", "Случайный шум резко снижает обнаружение malicious")
    stress_rows = stress
    start_y = 1.9
    cols = [("Сценарий", 0.9, 4.5), ("Recall", 5.65, 1.5), ("F1", 7.35, 1.5), ("FN", 9.2, 1.3)]
    for label, x, width in cols:
        add_text(slide, label, x, start_y, width, 0.35, 12, TEAL, True)
    for index, row in enumerate(stress_rows):
        y = start_y + 0.58 + index * 0.76
        add_box(slide, 0.82, y - 0.06, 11.0, 0.58, SURFACE if index % 2 == 0 else INK)
        color = CORAL if "шум" in row["Сценарий"].lower() else PAPER
        add_text(slide, row["Сценарий"], 0.98, y, 4.35, 0.33, 12, color, index == 2)
        add_text(slide, f"{float(row['Recall']):.4f}", 5.75, y, 1.25, 0.33, 13, color, True)
        add_text(slide, f"{float(row['F1']):.4f}", 7.45, y, 1.25, 0.33, 13, color, True)
        add_text(slide, row["FN"], 9.28, y, 1.0, 0.33, 13, color, True)
    add_text(slide, "Это контролируемое искажение таблицы признаков, не тест конкретной adversarial-атаки и не сертификат защиты.", 0.95, 5.95, 11.0, 0.6, 13, MUTED)

    # 9. SOC use
    slide = add_base(prs, 9, "08 · Применимость", "Только human-in-the-loop triage до независимой проверки")
    cards = [
        ("01", "Оценка", "Модель ранжирует записи по риску; аналитик принимает решение."),
        ("02", "Подтверждение", "Порог согласуется по стоимости FP/FN на рабочем потоке."),
        ("03", "Контроль", "Мониторинг дрейфа, аудит версии, процедура отключения/отката."),
    ]
    for index, (number, heading, body) in enumerate(cards):
        x = 0.85 + index * 3.95
        add_box(slide, x, 2.0, 3.55, 2.4, SURFACE)
        add_text(slide, number, x + 0.22, 2.25, 0.75, 0.55, 23, LIME, True, FONT_HEAD)
        add_text(slide, heading, x + 0.22, 2.95, 3.0, 0.35, 16, PAPER, True)
        add_text(slide, body, x + 0.22, 3.42, 3.05, 0.72, 12, MUTED)
    add_text(slide, "Перед пилотом: временной holdout · проверка дублей и семейств · калибровка порога · измерение нагрузки аналитиков", 0.95, 5.2, 11.1, 0.8, 14, TEAL, True)
    add_text(slide, "Случайный split benchmark ≠ качество на текущем SOC-потоке.", 0.95, 6.15, 10.8, 0.35, 13, CORAL, True)

    # 10. Conclusion and team
    slide = add_base(prs, 10, "09 · Итог", "Результат перспективен для эксперимента, но не готов к автономному решению")
    add_box(slide, 0.85, 1.9, 4.75, 3.75, SURFACE)
    add_text(slide, "ВЫВОД", 1.12, 2.18, 3.8, 0.3, 12, TEAL, True)
    add_text(slide, "Random Forest\nF1 0,9752\nна test-сэмпле 2 000 строк", 1.12, 2.8, 3.95, 1.5, 22, PAPER, True, FONT_HEAD)
    add_text(slide, "Следующий шаг — временная и независимая проверка.", 1.12, 4.75, 3.9, 0.56, 13, LIME)
    add_text(slide, "КОМАНДА", 6.0, 2.0, 4.5, 0.3, 12, TEAL, True)
    team = [
        ("Абдуллаев Рустам", "Data engineer"),
        ("Ахметов Омар", "ML engineer"),
        ("Нурмолда Нурмухаммед", "Evaluation & XAI"),
        ("Хан Дмитрий", "Security analyst / lead"),
    ]
    for index, (name, role) in enumerate(team):
        y = 2.65 + index * 0.7
        add_text(slide, name, 6.0, y, 3.8, 0.32, 14, PAPER, True)
        add_text(slide, role, 9.35, y, 2.5, 0.32, 11, MUTED)
    add_text(slide, "Спасибо. Вопросы?", 6.0, 5.7, 5.2, 0.6, 24, LIME, True, FONT_HEAD)

    prs.save(OUTPUT)
    print(f"PPTX saved: {OUTPUT.relative_to(ROOT)} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    build_deck()