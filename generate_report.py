from pathlib import Path
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

ROOT = Path(r"C:\Users\admin\Documents\GitHub\AiSD_lab4")
OUT = ROOT / "Отчёт_ЛР4_Власенко_Захарова_Меркулова.docx"
RUN = ROOT / "runs" / "detect" / "yolov8s_orange_cone-2"
PRED = ROOT / "runs" / "detect" / "runs" / "predict" / "orange_cone_test"


def set_font(run, size=14, bold=False):
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(size)
    run.bold = bold


def fmt_paragraph(paragraph, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line=True, after=0):
    paragraph.alignment = align
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_after = Pt(after)
    if first_line:
        paragraph.paragraph_format.first_line_indent = Cm(1.25)


def add_text(doc, text, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line=True, after=0):
    p = doc.add_paragraph()
    fmt_paragraph(p, align, first_line, after)
    r = p.add_run(text)
    set_font(r)
    return p


def add_heading(doc, text):
    p = doc.add_paragraph()
    fmt_paragraph(p, WD_ALIGN_PARAGRAPH.LEFT, False, 6)
    r = p.add_run(text)
    set_font(r, 14, True)
    return p


def set_cell_text(cell, text, bold=False):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.0
    r = p.add_run(text)
    set_font(r, 12, bold)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def set_repeat_table_header(row):
    trPr = row._tr.get_or_add_trPr()
    tblHeader = OxmlElement("w:tblHeader")
    tblHeader.set(qn("w:val"), "true")
    trPr.append(tblHeader)


def add_caption(doc, text):
    p = doc.add_paragraph()
    fmt_paragraph(p, WD_ALIGN_PARAGRAPH.CENTER, False, 6)
    r = p.add_run(text)
    set_font(r, 12)


def add_figure(doc, path, caption, width_cm=15.5):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(0)
    p.add_run().add_picture(str(path), width=Cm(width_cm))
    add_caption(doc, caption)


def page_break(doc):
    doc.add_page_break()


doc = Document()
section = doc.sections[0]
section.top_margin = Cm(2)
section.bottom_margin = Cm(2)
section.left_margin = Cm(3)
section.right_margin = Cm(1.5)

styles = doc.styles
styles["Normal"].font.name = "Times New Roman"
styles["Normal"]._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
styles["Normal"].font.size = Pt(14)

# Title page
for text in [
    "Министерство науки и высшего образования Российской Федерации",
    "Ульяновский государственный технический университет",
    "Факультет информационных систем и технологий",
    "Кафедра «Информационные системы»",
]:
    add_text(doc, text, WD_ALIGN_PARAGRAPH.CENTER, False)

for _ in range(4):
    add_text(doc, "", WD_ALIGN_PARAGRAPH.CENTER, False)

p = add_text(doc, "ОТЧЁТ", WD_ALIGN_PARAGRAPH.CENTER, False)
set_font(p.runs[0], 16, True)
p = add_text(doc, "по лабораторной работе № 4", WD_ALIGN_PARAGRAPH.CENTER, False)
set_font(p.runs[0], 14, True)
add_text(doc, "по дисциплине «Алгоритмы и структуры данных»", WD_ALIGN_PARAGRAPH.CENTER, False)
add_text(doc, "Тема: «Дообучение YOLOv8s для детекции объектов»", WD_ALIGN_PARAGRAPH.CENTER, False)
add_text(doc, "Задача 1, вариант 5: дорожный конус (оранжевый)", WD_ALIGN_PARAGRAPH.CENTER, False)

for _ in range(5):
    add_text(doc, "", WD_ALIGN_PARAGRAPH.CENTER, False)

for text in [
    "Выполнили: студенты группы ПИбд-22",
    "Власенко Иван",
    "Захарова Дарья",
    "Меркулова Мария",
    "",
    "Проверил: ____________________",
]:
    add_text(doc, text, WD_ALIGN_PARAGRAPH.LEFT, False)

for _ in range(3):
    add_text(doc, "", WD_ALIGN_PARAGRAPH.CENTER, False)
add_text(doc, "Ульяновск, 2026", WD_ALIGN_PARAGRAPH.CENTER, False)
page_break(doc)

add_heading(doc, "1. Цель работы")
add_text(doc, "Освоить процесс дообучения предварительно обученной модели YOLOv8s для задачи детекции оранжевых дорожных конусов: подготовить конфигурацию набора данных, выполнить обучение, оценить качество детектора по метрикам Precision, Recall и mAP, а также проверить работу модели на тестовых изображениях.")

add_heading(doc, "2. Постановка задачи")
add_text(doc, "Необходимо было решить задачу 1, вариант 5 — обнаружение оранжевого дорожного конуса на изображениях. В качестве базовой модели использовалась YOLOv8s с весами yolov8s.pt, предварительно обученными на наборе COCO. Результатом работы должны быть обученные веса, скрипт инференса, файл конфигурации data.yaml, ссылка на размеченный набор данных и визуализация предсказаний на тестовых изображениях.")

add_heading(doc, "3. Использованные средства и данные")
add_text(doc, "Для выполнения работы использовались Python, библиотека Ultralytics, модель YOLOv8s и формат разметки YOLO. Модель решает задачу детекции объектов: для каждого найденного объекта формируются координаты ограничивающей рамки, метка класса и оценка уверенности.")
add_text(doc, "Исходные изображения и разметка в формате YOLO получены из Roboflow Universe: https://universe.roboflow.com/conedetection-6g6uc/cone-detection-6ltmn/dataset/3. Из исходного набора был сформирован итоговый одно-классовый набор из 150 изображений с целевым объектом «оранжевый дорожный конус».")
add_text(doc, "Для обучения использовалось 120 изображений, для валидации — 15, для тестирования — 15. В итоговой конфигурации data.yaml задан один класс traffic_cone и пути к подготовленным выборкам. Все целевые объекты представлены в формате разметки YOLO с идентификатором класса 0.")

add_heading(doc, "4. Порядок выполнения")
add_text(doc, "Дообучение запускалось на основе весов yolov8s.pt. Размер входного изображения составлял 640×640 пикселей, размер пакета — 8 изображений, число эпох — 50. Обучение выполнялось на CPU. Для воспроизводимости использовались seed=0 и детерминированный режим.")
add_text(doc, "В процессе обучения применялись аугментации: изменение тона, насыщенности и яркости (HSV), поворот до 5°, сдвиг, масштабирование, горизонтальное отражение и Mosaic. Ранняя остановка задавалась параметром patience=15. После обучения выполнялась валидация лучших весов best.pt.")
add_text(doc, "Для запуска инференса разработан скрипт inference.py. Он загружает обученные веса, обрабатывает изображение или каталог изображений с порогом уверенности 0,4 и сохраняет визуализации с предсказанными рамками.")

add_heading(doc, "5. Метрики качества и результаты обучения")
add_text(doc, "Качество детектора оценивалось следующими показателями. Precision характеризует долю верных детекций среди всех срабатываний модели. Recall показывает долю найденных объектов среди всех объектов разметки. mAP@50 — средняя точность при пороге IoU 0,5. mAP@50–95 усредняет среднюю точность для порогов IoU от 0,5 до 0,95, поэтому является более строгой метрикой.")

metrics = [
    ("Precision", "0,8448", "84,48 %"),
    ("Recall", "0,6494", "64,94 %"),
    ("mAP@50", "0,6829", "68,29 %"),
    ("mAP@50–95", "0,3318", "33,18 %"),
]
table = doc.add_table(rows=1, cols=3)
table.alignment = WD_TABLE_ALIGNMENT.CENTER
table.style = "Table Grid"
headers = ["Метрика", "Значение", "В процентах"]
for i, h in enumerate(headers):
    set_cell_text(table.rows[0].cells[i], h, True)
set_repeat_table_header(table.rows[0])
for name, value, percent in metrics:
    cells = table.add_row().cells
    set_cell_text(cells[0], name)
    set_cell_text(cells[1], value)
    set_cell_text(cells[2], percent)
add_caption(doc, "Таблица 1 — Итоговые метрики на валидационной выборке (50-я эпоха)")
add_text(doc, "По итогам обучения модель достигла mAP@50 = 0,6829. Значение Precision = 0,8448 показывает, что большинство срабатываний модели корректны. Recall = 0,6494 указывает, что детектор обнаруживает заметную часть размеченных объектов. Разница между mAP@50 и mAP@50–95 объясняется более строгими требованиями к точности положения рамки при повышении порога IoU.")
add_figure(doc, RUN / "results.png", "Рисунок 1 — Динамика функций потерь и метрик в ходе обучения", 15.5)

add_heading(doc, "6. Визуализация результатов инференса")
add_text(doc, "Ниже приведены примеры работы обученного детектора на тестовых изображениях. На визуализациях отображаются ограничивающие рамки, название распознанного класса и значение уверенности модели.")
images = [
    "amz_01365_png.rf.20e68f19424a0dd1459cd68965e4b8cd.jpg",
    "amz_01670_png.rf.0a2365cb16078837c663c5cbcf9761a4.jpg",
    "amz_02032_png.rf.63bd7f19a06b5ccc3e359a2065ec76f0.jpg",
    "amz_02354_png.rf.b9ca76240fcbc023a9a4cd9e2973596c.jpg",
    "amz_03682_png.rf.6ea1c243472a4460215f5da1e9b02107.jpg",
]
for i, filename in enumerate(images, start=2):
    add_figure(doc, PRED / filename, f"Рисунок {i} — Результат детекции на тестовом изображении", 14.5)

add_heading(doc, "7. Краткое описание программной реализации")
add_text(doc, "Файл train.py содержит параметры командной строки и выполняет дообучение YOLOv8s. В программе задаются модель yolov8s.pt, конфигурация data.yaml, число эпох, размер изображения, размер пакета и устройство вычислений. После окончания обучения программа загружает best.pt и выводит итоговые значения mAP@50, mAP@50–95, Precision и Recall.")
add_text(doc, "Файл inference.py выполняет предсказание на входном изображении, каталоге изображений или видеопотоке. В качестве параметров задаются путь к весам, источник данных, порог confidence, размер изображения и устройство. Результаты сохраняются в каталоге runs/predict в виде изображений с нанесёнными ограничивающими рамками.")

add_heading(doc, "8. Выводы")
add_text(doc, "В ходе лабораторной работы выполнено дообучение YOLOv8s для обнаружения дорожных конусов. Были использованы предварительно обученные веса, подготовлена конфигурация данных, выполнено обучение в течение 50 эпох и реализован инференс на тестовых изображениях. На валидационной выборке получены показатели Precision 84,48 %, Recall 64,94 % и mAP@50 68,29 %. Визуализации подтверждают, что модель способна обнаруживать дорожные конусы на тестовых изображениях. Для дальнейшего повышения полноты и точности локализации возможно уточнить состав и баланс разметки целевого класса, а также провести подбор параметров обучения.")

doc.save(OUT)
print(OUT)
