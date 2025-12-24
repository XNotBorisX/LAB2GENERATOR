"""
Класс для генерации Word-документов
Требует установки: pip install python-docx
"""

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
import os
from datetime import datetime


class WordGenerator:
    """
    Класс для генерации Word-документов
    """

    def __init__(self, title="Документ"):
        """
        Инициализация документа

        Args:
            title (str): Заголовок документа
        """
        self.document = Document()
        self.title = title
        self._setup_styles()

    def _setup_styles(self):
        """Настройка стилей документа"""
        # Стиль для заголовков
        styles = self.document.styles

        # Основной стиль текста
        if 'Normal' not in styles:
            style = self.document.styles.add_style('Normal', WD_STYLE_TYPE.PARAGRAPH)
            font = style.font
            font.name = 'Times New Roman'
            font.size = Pt(12)

        # Стиль заголовка 1
        if 'Heading 1' not in styles:
            style = self.document.styles.add_style('Heading 1', WD_STYLE_TYPE.PARAGRAPH)
            font = style.font
            font.name = 'Arial'
            font.size = Pt(16)
            font.bold = True
            font.color.rgb = RGBColor(0, 0, 0)

        # Стиль заголовка 2
        if 'Heading 2' not in styles:
            style = self.document.styles.add_style('Heading 2', WD_STYLE_TYPE.PARAGRAPH)
            font = style.font
            font.name = 'Arial'
            font.size = Pt(14)
            font.bold = True
            font.color.rgb = RGBColor(50, 50, 50)

    def add_title_page(self, title=None, subtitle=None, author=None):
        """
        Добавить титульную страницу

        Args:
            title (str): Основной заголовок
            subtitle (str): Подзаголовок
            author (str): Автор документа
        """
        if title is None:
            title = self.title

        # Пустые строки перед заголовком
        for _ in range(5):
            self.document.add_paragraph()

        # Основной заголовок
        title_para = self.document.add_paragraph()
        title_run = title_para.add_run(title)
        title_run.font.size = Pt(24)
        title_run.font.bold = True
        title_run.font.name = 'Arial'
        title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Подзаголовок
        if subtitle:
            subtitle_para = self.document.add_paragraph()
            subtitle_run = subtitle_para.add_run(subtitle)
            subtitle_run.font.size = Pt(14)
            subtitle_run.italic = True
            subtitle_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Пустые строки
        for _ in range(10):
            self.document.add_paragraph()

        # Автор и дата
        if author:
            author_para = self.document.add_paragraph()
            author_run = author_para.add_run(f"Автор: {author}")
            author_run.font.size = Pt(12)
            author_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT

        date_para = self.document.add_paragraph()
        date_run = date_para.add_run(f"Дата создания: {datetime.now().strftime('%d.%m.%Y')}")
        date_run.font.size = Pt(12)
        date_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT

        # Разрыв страницы
        self.document.add_page_break()

    def add_heading(self, text, level=1):
        """
        Добавить заголовок

        Args:
            text (str): Текст заголовка
            level (int): Уровень заголовка (1-3)
        """
        if level == 1:
            self.document.add_heading(text, level=0).style = 'Heading 1'
        elif level == 2:
            self.document.add_heading(text, level=1).style = 'Heading 2'
        else:
            self.document.add_heading(text, level=2)

    def add_paragraph(self, text, bold=False, italic=False,
                      underline=False, font_size=12, font_name='Times New Roman',
                      alignment='left'):
        """
        Добавить параграф текста

        Args:
            text (str): Текст параграфа
            bold (bool): Жирный текст
            italic (bool): Курсив
            underline (bool): Подчеркивание
            font_size (int): Размер шрифта
            font_name (str): Название шрифта
            alignment (str): Выравнивание (left, center, right, justify)
        """
        paragraph = self.document.add_paragraph()

        # Настройка выравнивания
        align_dict = {
            'left': WD_ALIGN_PARAGRAPH.LEFT,
            'center': WD_ALIGN_PARAGRAPH.CENTER,
            'right': WD_ALIGN_PARAGRAPH.RIGHT,
            'justify': WD_ALIGN_PARAGRAPH.JUSTIFY
        }
        paragraph.alignment = align_dict.get(alignment, WD_ALIGN_PARAGRAPH.LEFT)

        # Добавление текста с форматированием
        run = paragraph.add_run(text)
        run.bold = bold
        run.italic = italic
        run.underline = underline
        run.font.size = Pt(font_size)
        run.font.name = font_name

    def add_list(self, items, numbered=False):
        """
        Добавить список

        Args:
            items (list): Элементы списка
            numbered (bool): Нумерованный список (False для маркированного)
        """
        for item in items:
            if numbered:
                self.document.add_paragraph(item, style='List Number')
            else:
                self.document.add_paragraph(item, style='List Bullet')

    def add_table(self, data, headers=None):
        """
        Добавить таблицу

        Args:
            data (list of lists): Данные таблицы
            headers (list): Заголовки столбцов
        """
        if headers:
            # Добавляем заголовки как первую строку
            data = [headers] + data

        rows = len(data)
        cols = len(data[0]) if data else 0

        if rows > 0 and cols > 0:
            table = self.document.add_table(rows=rows, cols=cols)
            table.style = 'Table Grid'

            for i, row_data in enumerate(data):
                row = table.rows[i]
                for j, cell_data in enumerate(row_data):
                    cell = row.cells[j]
                    # Очищаем ячейку от стандартного параграфа
                    cell.text = ''
                    # Добавляем текст
                    cell.add_paragraph(str(cell_data))

    def add_image(self, image_path, width=Inches(6)):
        """
        Добавить изображение

        Args:
            image_path (str): Путь к файлу изображения
            width: Ширина изображения (по умолчанию 6 дюймов)
        """
        if os.path.exists(image_path):
            self.document.add_picture(image_path, width=width)
            # Добавляем пустую строку после изображения
            self.document.add_paragraph()
        else:
            self.add_paragraph(f"[Изображение не найдено: {image_path}]", italic=True)

    def add_page_break(self):
        """Добавить разрыв страницы"""
        self.document.add_page_break()

    def add_section(self, title, content, level=2):
        """
        Добавить раздел документа

        Args:
            title (str): Заголовок раздела
            content (str): Содержание раздела
            level (int): Уровень заголовка
        """
        self.add_heading(title, level)
        self.add_paragraph(content)

    def save(self, filename=None):
        """
        Сохранить документ

        Args:
            filename (str): Имя файла для сохранения

        Returns:
            str: Путь к сохраненному файлу
        """
        if filename is None:
            filename = f"{self.title}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"

        # Добавляем расширение, если его нет
        if not filename.endswith('.docx'):
            filename += '.docx'

        self.document.save(filename)
        return os.path.abspath(filename)


# Функция для создания примера документа
def create_example_document():
    """Создание примера документа"""
    generator = WordGenerator(title="Пример отчета")

    generator.add_title_page(
        title="Технический отчет",
        subtitle="Генерация Word-документов на Python",
        author="Осовицкий Борис"
    )

    generator.add_heading("Содержание", level=1)
    generator.add_paragraph("1. Введение")
    generator.add_paragraph("2. Основная часть")
    generator.add_paragraph("3. Заключение")
    generator.add_page_break()

    generator.add_heading("1. Введение", level=1)
    generator.add_paragraph(
        "Данный документ был сгенерирован с помощью Python-скрипта. "
        "Это демонстрация возможностей генератора Word-файлов."
    )

    generator.add_heading("2. Основная часть", level=1)
    generator.add_heading("2.1. Особенности генератора", level=2)

    features = [
        "Создание заголовков разных уровней",
        "Форматирование текста (жирный, курсив, подчеркивание)",
        "Добавление списков (маркированных и нумерованных)",
        "Вставка таблиц с данными",
        "Добавление изображений",
        "Контроль разрывов страниц",
        "Настройка стилей документа"
    ]
    generator.add_list(features)

    generator.add_heading("2.2. Пример таблицы", level=2)

    table_data = [
        ["Python", "3.9", "Высокоуровневый"],
        ["Java", "17", "Объектно-ориентированный"],
        ["C++", "20", "Компилируемый"],
        ["JavaScript", "ES2022", "Интерпретируемый"]
    ]
    headers = ["Язык", "Версия", "Тип"]
    generator.add_table(table_data, headers)

    generator.add_paragraph("Таблица 1: Сравнение языков программирования",
                            italic=True, alignment='center')

    generator.add_heading("3. Заключение", level=1)
    generator.add_paragraph(
        "Генератор Word-файлов на Python предоставляет удобный способ "
        "автоматического создания структурированных документов."
    )

    filepath = generator.save("example_report.docx")
    print(f"Пример документа сохранен: {filepath}")
    return filepath