"""
Графический интерфейс для генератора Word-файлов
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import os
from word_generator import WordGenerator


class WordGeneratorGUI:
    """Графический интерфейс для генератора Word-файлов"""

    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Генератор Word-документов")
        self.root.geometry("900x700")

        # Инициализация генератора
        self.generator = None
        self.document_content = []

        # Настройка стилей
        self.setup_styles()

        # Создание интерфейса
        self.create_widgets()

    def setup_styles(self):
        """Настройка стилей для интерфейса"""
        style = ttk.Style()
        style.theme_use('clam')
        self.root.configure(bg='#f0f0f0')

    def create_widgets(self):
        """Создание виджетов интерфейса"""

        # Заголовок
        title_frame = tk.Frame(self.root, bg='#2c3e50', height=60)
        title_frame.pack(fill=tk.X)
        title_frame.pack_propagate(False)

        title_label = tk.Label(
            title_frame,
            text="ГЕНЕРАТОР WORD-ДОКУМЕНТОВ",
            font=('Arial', 18, 'bold'),
            fg='white',
            bg='#2c3e50'
        )
        title_label.pack(expand=True)

        # Основной контейнер
        main_container = tk.Frame(self.root, bg='#f0f0f0')
        main_container.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)

        # Левая панель - параметры документа
        left_panel = tk.Frame(main_container, bg='white', relief=tk.RAISED, bd=2)
        left_panel.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))

        # Правая панель - предпросмотр и управление
        right_panel = tk.Frame(main_container, bg='white', relief=tk.RAISED, bd=2)
        right_panel.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        # ========== ЛЕВАЯ ПАНЕЛЬ ==========

        # Заголовок левой панели
        left_title = tk.Label(
            left_panel,
            text="Параметры документа",
            font=('Arial', 12, 'bold'),
            bg='#3498db',
            fg='white',
            width=25
        )
        left_title.pack(pady=10)

        # Поля для ввода
        input_frame = tk.Frame(left_panel, bg='white')
        input_frame.pack(padx=15, pady=10, fill=tk.X)

        # Название документа
        tk.Label(input_frame, text="Название документа:",
                 bg='white', font=('Arial', 10)).grid(row=0, column=0, sticky=tk.W, pady=5)
        self.title_entry = tk.Entry(input_frame, width=30, font=('Arial', 10))
        self.title_entry.grid(row=0, column=1, pady=5, padx=(5, 0))
        self.title_entry.insert(0, "Мой документ")

        # Автор
        tk.Label(input_frame, text="Автор:",
                 bg='white', font=('Arial', 10)).grid(row=1, column=0, sticky=tk.W, pady=5)
        self.author_entry = tk.Entry(input_frame, width=30, font=('Arial', 10))
        self.author_entry.grid(row=1, column=1, pady=5, padx=(5, 0))
        self.author_entry.insert(0, "Аноним")

        # Подзаголовок
        tk.Label(input_frame, text="Подзаголовок:",
                 bg='white', font=('Arial', 10)).grid(row=2, column=0, sticky=tk.W, pady=5)
        self.subtitle_entry = tk.Entry(input_frame, width=30, font=('Arial', 10))
        self.subtitle_entry.grid(row=2, column=1, pady=5, padx=(5, 0))

        # Кнопки добавления элементов
        buttons_frame = tk.Frame(left_panel, bg='white')
        buttons_frame.pack(pady=20)

        # Кнопки в две колонки
        button_configs = [
            ("Заголовок", self.add_heading_dialog),
            ("Текст", self.add_text_dialog),
            ("Список", self.add_list_dialog),
            ("Таблица", self.add_table_dialog),
            ("Изображение", self.add_image_dialog),
            ("Разрыв страницы", self.add_page_break)
        ]

        for i, (text, command) in enumerate(button_configs):
            row = i // 2
            col = i % 2

            btn = tk.Button(
                buttons_frame,
                text=text,
                command=command,
                bg='#3498db',
                fg='white',
                font=('Arial', 10, 'bold'),
                width=12,
                height=2,
                relief=tk.RAISED,
                bd=2
            )
            btn.grid(row=row, column=col, padx=5, pady=5)

        # Кнопка очистки
        clear_btn = tk.Button(
            left_panel,
            text="Очистить всё",
            command=self.clear_all,
            bg='#e74c3c',
            fg='white',
            font=('Arial', 10, 'bold'),
            width=20,
            height=2
        )
        clear_btn.pack(pady=10)

        # Информация о документе
        info_frame = tk.Frame(left_panel, bg='white', relief=tk.GROOVE, bd=1)
        info_frame.pack(pady=20, padx=10, fill=tk.X)

        info_label = tk.Label(
            info_frame,
            text="Информация о документе:",
            font=('Arial', 10, 'bold'),
            bg='white'
        )
        info_label.pack(pady=5)

        self.info_text = tk.Text(info_frame, height=5, width=30, font=('Arial', 9))
        self.info_text.pack(padx=5, pady=5)
        self.info_text.config(state=tk.DISABLED)

        # ========== ПРАВАЯ ПАНЕЛЬ ==========

        # Заголовок правой панели
        right_title = tk.Label(
            right_panel,
            text="Содержание документа",
            font=('Arial', 12, 'bold'),
            bg='#2ecc71',
            fg='white'
        )
        right_title.pack(fill=tk.X, pady=10)

        # Область предпросмотра
        preview_frame = tk.Frame(right_panel, bg='white')
        preview_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # Полоса прокрутки
        scrollbar = tk.Scrollbar(preview_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # Текстовая область для предпросмотра
        self.preview_text = scrolledtext.ScrolledText(
            preview_frame,
            wrap=tk.WORD,
            font=('Courier New', 10),
            height=20,
            yscrollcommand=scrollbar.set
        )
        self.preview_text.pack(fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.preview_text.yview)

        # Панель управления внизу
        control_frame = tk.Frame(right_panel, bg='white')
        control_frame.pack(fill=tk.X, pady=10, padx=10)

        # Кнопка создания документа
        create_btn = tk.Button(
            control_frame,
            text="СОЗДАТЬ ДОКУМЕНТ",
            command=self.create_document,
            bg='#27ae60',
            fg='white',
            font=('Arial', 12, 'bold'),
            height=2,
            width=20
        )
        create_btn.pack(side=tk.LEFT, padx=(0, 10))

        # Кнопка сохранения
        save_btn = tk.Button(
            control_frame,
            text="СОХРАНИТЬ КАК...",
            command=self.save_document,
            bg='#f39c12',
            fg='white',
            font=('Arial', 12, 'bold'),
            height=2,
            width=15
        )
        save_btn.pack(side=tk.LEFT, padx=(0, 10))

        # Кнопка примера
        example_btn = tk.Button(
            control_frame,
            text="ПРИМЕР",
            command=self.create_example,
            bg='#9b59b6',
            fg='white',
            font=('Arial', 12, 'bold'),
            height=2,
            width=10
        )
        example_btn.pack(side=tk.LEFT)

        # Статусная строка
        self.status_label = tk.Label(
            right_panel,
            text="Готов к работе",
            bg='#34495e',
            fg='white',
            font=('Arial', 10),
            anchor=tk.W
        )
        self.status_label.pack(fill=tk.X, side=tk.BOTTOM)

    # ========== ДИАЛОГОВЫЕ ОКНА ==========

    def add_heading_dialog(self):
        """Диалоговое окно для добавления заголовка"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Добавить заголовок")
        dialog.geometry("400x250")
        dialog.resizable(False, False)
        dialog.configure(bg='white')

        # Центрирование окна
        dialog.transient(self.root)
        dialog.grab_set()

        # Заголовок окна
        tk.Label(dialog, text="Добавить заголовок",
                 font=('Arial', 14, 'bold'), bg='white').pack(pady=10)

        # Текст заголовка
        tk.Label(dialog, text="Текст заголовка:",
                 font=('Arial', 10), bg='white').pack(pady=5)

        heading_text = tk.Text(dialog, height=3, width=40, font=('Arial', 10))
        heading_text.pack(pady=5)

        # Уровень заголовка
        tk.Label(dialog, text="Уровень заголовка:",
                 font=('Arial', 10), bg='white').pack(pady=5)

        level_var = tk.IntVar(value=1)

        level_frame = tk.Frame(dialog, bg='white')
        level_frame.pack(pady=5)

        for i in range(1, 4):
            rb = tk.Radiobutton(
                level_frame,
                text=f"Уровень {i}",
                variable=level_var,
                value=i,
                bg='white',
                font=('Arial', 10)
            )
            rb.pack(side=tk.LEFT, padx=10)

        # Кнопки
        button_frame = tk.Frame(dialog, bg='white')
        button_frame.pack(pady=20)

        def add_heading():
            text = heading_text.get("1.0", tk.END).strip()
            if text:
                self.document_content.append({
                    'type': 'heading',
                    'text': text,
                    'level': level_var.get()
                })
                self.update_preview()
                dialog.destroy()
            else:
                messagebox.showwarning("Внимание", "Введите текст заголовка")

        tk.Button(
            button_frame,
            text="Добавить",
            command=add_heading,
            bg='#3498db',
            fg='white',
            font=('Arial', 10, 'bold'),
            width=10
        ).pack(side=tk.LEFT, padx=5)

        tk.Button(
            button_frame,
            text="Отмена",
            command=dialog.destroy,
            bg='#95a5a6',
            fg='white',
            font=('Arial', 10),
            width=10
        ).pack(side=tk.LEFT, padx=5)

    def add_text_dialog(self):
        """Диалоговое окно для добавления текста"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Добавить текст")
        dialog.geometry("500x400")
        dialog.configure(bg='white')

        dialog.transient(self.root)
        dialog.grab_set()

        tk.Label(dialog, text="Добавить текст",
                 font=('Arial', 14, 'bold'), bg='white').pack(pady=10)

        # Область для текста
        tk.Label(dialog, text="Текст:", font=('Arial', 10), bg='white').pack(pady=5)

        text_widget = scrolledtext.ScrolledText(dialog, height=10, width=50, font=('Arial', 10))
        text_widget.pack(pady=5, padx=10)

        # Параметры форматирования
        format_frame = tk.Frame(dialog, bg='white')
        format_frame.pack(pady=10)

        bold_var = tk.BooleanVar()
        italic_var = tk.BooleanVar()

        tk.Checkbutton(format_frame, text="Жирный", variable=bold_var,
                       bg='white', font=('Arial', 10)).pack(side=tk.LEFT, padx=10)
        tk.Checkbutton(format_frame, text="Курсив", variable=italic_var,
                       bg='white', font=('Arial', 10)).pack(side=tk.LEFT, padx=10)

        # Кнопки
        button_frame = tk.Frame(dialog, bg='white')
        button_frame.pack(pady=20)

        def add_text():
            text = text_widget.get("1.0", tk.END).strip()
            if text:
                self.document_content.append({
                    'type': 'paragraph',
                    'text': text,
                    'bold': bold_var.get(),
                    'italic': italic_var.get()
                })
                self.update_preview()
                dialog.destroy()
            else:
                messagebox.showwarning("Внимание", "Введите текст")

        tk.Button(
            button_frame,
            text="Добавить",
            command=add_text,
            bg='#3498db',
            fg='white',
            font=('Arial', 10, 'bold'),
            width=10
        ).pack(side=tk.LEFT, padx=5)

        tk.Button(
            button_frame,
            text="Отмена",
            command=dialog.destroy,
            bg='#95a5a6',
            fg='white',
            font=('Arial', 10),
            width=10
        ).pack(side=tk.LEFT, padx=5)

    def add_list_dialog(self):
        """Диалоговое окно для добавления списка"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Добавить список")
        dialog.geometry("500x450")
        dialog.configure(bg='white')

        dialog.transient(self.root)
        dialog.grab_set()

        tk.Label(dialog, text="Добавить список",
                 font=('Arial', 14, 'bold'), bg='white').pack(pady=10)

        # Тип списка
        type_frame = tk.Frame(dialog, bg='white')
        type_frame.pack(pady=10)

        list_type = tk.StringVar(value="bullet")

        tk.Radiobutton(type_frame, text="Маркированный", variable=list_type,
                       value="bullet", bg='white', font=('Arial', 10)).pack(side=tk.LEFT, padx=10)
        tk.Radiobutton(type_frame, text="Нумерованный", variable=list_type,
                       value="number", bg='white', font=('Arial', 10)).pack(side=tk.LEFT, padx=10)

        # Элементы списка
        tk.Label(dialog, text="Элементы списка (по одному на строку):",
                 font=('Arial', 10), bg='white').pack(pady=5)

        list_text = scrolledtext.ScrolledText(dialog, height=12, width=50, font=('Arial', 10))
        list_text.pack(pady=5, padx=10)

        # Кнопки
        button_frame = tk.Frame(dialog, bg='white')
        button_frame.pack(pady=20)

        def add_list():
            items_text = list_text.get("1.0", tk.END).strip()
            if items_text:
                items = [item.strip() for item in items_text.split('\n') if item.strip()]
                if items:
                    self.document_content.append({
                        'type': 'list',
                        'items': items,
                        'numbered': list_type.get() == 'number'
                    })
                    self.update_preview()
                    dialog.destroy()
                else:
                    messagebox.showwarning("Внимание", "Введите элементы списка")
            else:
                messagebox.showwarning("Внимание", "Введите элементы списка")

        tk.Button(
            button_frame,
            text="Добавить",
            command=add_list,
            bg='#3498db',
            fg='white',
            font=('Arial', 10, 'bold'),
            width=10
        ).pack(side=tk.LEFT, padx=5)

        tk.Button(
            button_frame,
            text="Отмена",
            command=dialog.destroy,
            bg='#95a5a6',
            fg='white',
            font=('Arial', 10),
            width=10
        ).pack(side=tk.LEFT, padx=5)

    def add_table_dialog(self):
        """Диалоговое окно для добавления таблицы"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Добавить таблицу")
        dialog.geometry("600x500")
        dialog.configure(bg='white')

        dialog.transient(self.root)
        dialog.grab_set()

        tk.Label(dialog, text="Добавить таблицу",
                 font=('Arial', 14, 'bold'), bg='white').pack(pady=10)

        # Ввод размеров таблицы
        size_frame = tk.Frame(dialog, bg='white')
        size_frame.pack(pady=10)

        tk.Label(size_frame, text="Строки:", font=('Arial', 10), bg='white').pack(side=tk.LEFT, padx=5)
        rows_spinbox = tk.Spinbox(size_frame, from_=1, to=20, width=5, font=('Arial', 10))
        rows_spinbox.pack(side=tk.LEFT, padx=5)
        rows_spinbox.delete(0, tk.END)
        rows_spinbox.insert(0, "3")

        tk.Label(size_frame, text="Столбцы:", font=('Arial', 10), bg='white').pack(side=tk.LEFT, padx=5)
        cols_spinbox = tk.Spinbox(size_frame, from_=1, to=10, width=5, font=('Arial', 10))
        cols_spinbox.pack(side=tk.LEFT, padx=5)
        cols_spinbox.delete(0, tk.END)
        cols_spinbox.insert(0, "3")

        # Заголовки
        tk.Label(dialog, text="Заголовки столбцов (через запятую, необязательно):",
                 font=('Arial', 10), bg='white').pack(pady=5)

        headers_entry = tk.Entry(dialog, width=60, font=('Arial', 10))
        headers_entry.pack(pady=5)

        # Область для ввода данных таблицы
        tk.Label(dialog, text="Данные таблицы (вводите построчно, ячейки через запятую):",
                 font=('Arial', 10), bg='white').pack(pady=5)

        table_text = scrolledtext.ScrolledText(dialog, height=10, width=65, font=('Courier New', 10))
        table_text.pack(pady=5, padx=10)

        # Кнопки
        button_frame = tk.Frame(dialog, bg='white')
        button_frame.pack(pady=20)

        def add_table():
            try:
                rows = int(rows_spinbox.get())
                cols = int(cols_spinbox.get())

                headers_text = headers_entry.get().strip()
                headers = [h.strip() for h in headers_text.split(',')] if headers_text else None

                data_text = table_text.get("1.0", tk.END).strip()
                if data_text:
                    data_lines = [line.strip() for line in data_text.split('\n') if line.strip()]
                    data = []

                    for line in data_lines:
                        cells = [cell.strip() for cell in line.split(',')]
                        # Обрезаем или дополняем до нужного количества столбцов
                        if len(cells) > cols:
                            cells = cells[:cols]
                        elif len(cells) < cols:
                            cells += [''] * (cols - len(cells))
                        data.append(cells)

                    self.document_content.append({
                        'type': 'table',
                        'data': data,
                        'headers': headers
                    })
                    self.update_preview()
                    dialog.destroy()
                else:
                    # Создаем пустую таблицу
                    empty_data = [['' for _ in range(cols)] for _ in range(rows)]
                    self.document_content.append({
                        'type': 'table',
                        'data': empty_data,
                        'headers': headers
                    })
                    self.update_preview()
                    dialog.destroy()

            except ValueError:
                messagebox.showerror("Ошибка", "Введите корректные числа для строк и столбцов")

        tk.Button(
            button_frame,
            text="Добавить",
            command=add_table,
            bg='#3498db',
            fg='white',
            font=('Arial', 10, 'bold'),
            width=10
        ).pack(side=tk.LEFT, padx=5)

        tk.Button(
            button_frame,
            text="Отмена",
            command=dialog.destroy,
            bg='#95a5a6',
            fg='white',
            font=('Arial', 10),
            width=10
        ).pack(side=tk.LEFT, padx=5)

    def add_image_dialog(self):
        """Диалоговое окно для добавления изображения"""
        file_path = filedialog.askopenfilename(
            title="Выберите изображение",
            filetypes=[
                ("Изображения", "*.jpg *.jpeg *.png *.bmp *.gif"),
                ("Все файлы", "*.*")
            ]
        )

        if file_path:
            self.document_content.append({
                'type': 'image',
                'path': file_path
            })
            self.update_preview()

    def add_page_break(self):
        """Добавить разрыв страницы"""
        self.document_content.append({
            'type': 'page_break'
        })
        self.update_preview()

    # ========== ОСНОВНЫЕ ФУНКЦИИ ==========

    def update_preview(self):
        """Обновить предпросмотр документа"""
        self.preview_text.delete(1.0, tk.END)

        for i, item in enumerate(self.document_content):
            self.preview_text.insert(tk.END, f"[{i + 1}] ")

            if item['type'] == 'heading':
                level = item.get('level', 1)
                self.preview_text.insert(tk.END, f"Заголовок (Уровень {level}): {item['text']}\n")

            elif item['type'] == 'paragraph':
                text_preview = item['text'][:50] + "..." if len(item['text']) > 50 else item['text']
                bold = "Ж" if item.get('bold') else ""
                italic = "К" if item.get('italic') else ""
                format_str = f"[{bold}{italic}]" if bold or italic else ""
                self.preview_text.insert(tk.END, f"Текст{format_str}: {text_preview}\n")

            elif item['type'] == 'list':
                list_type = "Нумерованный" if item.get('numbered') else "Маркированный"
                items_count = len(item.get('items', []))
                self.preview_text.insert(tk.END, f"Список ({list_type}, {items_count} элементов)\n")

            elif item['type'] == 'table':
                rows = len(item.get('data', []))
                cols = len(item.get('data', [0])) if rows > 0 else 0
                self.preview_text.insert(tk.END, f"Таблица ({rows}x{cols})\n")

            elif item['type'] == 'image':
                path = item.get('path', '')
                filename = os.path.basename(path)
                self.preview_text.insert(tk.END, f"Изображение: {filename}\n")

            elif item['type'] == 'page_break':
                self.preview_text.insert(tk.END, "--- РАЗРЫВ СТРАНИЦЫ ---\n")

            self.preview_text.insert(tk.END, "\n")

        # Обновить информацию о документе
        self.update_document_info()

    def update_document_info(self):
        """Обновить информацию о документе"""
        counts = {
            'headings': 0,
            'paragraphs': 0,
            'lists': 0,
            'tables': 0,
            'images': 0,
            'page_breaks': 0
        }

        for item in self.document_content:
            counts[f"{item['type']}s"] = counts.get(f"{item['type']}s", 0) + 1

        info_text = f"Элементов: {len(self.document_content)}\n"
        info_text += f"Заголовков: {counts['headings']}\n"
        info_text += f"Параграфов: {counts['paragraphs']}\n"
        info_text += f"Списков: {counts['lists']}\n"
        info_text += f"Таблиц: {counts['tables']}\n"
        info_text += f"Изображений: {counts['images']}\n"
        info_text += f"Разрывов: {counts['page_breaks']}"

        self.info_text.config(state=tk.NORMAL)
        self.info_text.delete(1.0, tk.END)
        self.info_text.insert(1.0, info_text)
        self.info_text.config(state=tk.DISABLED)

    def create_generator(self):
        """Создать генератор с текущими параметрами"""
        title = self.title_entry.get().strip() or "Мой документ"
        self.generator = WordGenerator(title=title)

        # Добавить титульную страницу
        subtitle = self.subtitle_entry.get().strip() or None
        author = self.author_entry.get().strip() or None
        self.generator.add_title_page(title=title, subtitle=subtitle, author=author)

    def create_document(self):
        """Создать документ из добавленных элементов"""
        if not self.document_content:
            messagebox.showwarning("Внимание", "Добавьте элементы в документ")
            return

        try:
            self.create_generator()

            # Добавить все элементы
            for item in self.document_content:
                if item['type'] == 'heading':
                    self.generator.add_heading(
                        text=item['text'],
                        level=item.get('level', 1)
                    )

                elif item['type'] == 'paragraph':
                    self.generator.add_paragraph(
                        text=item['text'],
                        bold=item.get('bold', False),
                        italic=item.get('italic', False)
                    )

                elif item['type'] == 'list':
                    self.generator.add_list(
                        items=item['items'],
                        numbered=item.get('numbered', False)
                    )

                elif item['type'] == 'table':
                    self.generator.add_table(
                        data=item['data'],
                        headers=item.get('headers')
                    )

                elif item['type'] == 'image':
                    self.generator.add_image(item['path'])

                elif item['type'] == 'page_break':
                    self.generator.add_page_break()

            self.status_label.config(text="Документ создан в памяти. Нажмите 'Сохранить как...'")
            messagebox.showinfo("Успех", "Документ создан в памяти!\nТеперь сохраните его.")

        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка при создании документа:\n{str(e)}")

    def save_document(self):
        """Сохранить документ в файл"""
        if not self.generator:
            messagebox.showwarning("Внимание", "Сначала создайте документ")
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word документы", "*.docx"), ("Все файлы", "*.*")],
            initialfile=f"{self.title_entry.get()}.docx"
        )

        if file_path:
            try:
                saved_path = self.generator.save(file_path)
                self.status_label.config(text=f"Документ сохранен: {saved_path}")
                messagebox.showinfo("Успех", f"Документ сохранен:\n{saved_path}")

                # Предложить открыть документ
                if messagebox.askyesno("Открыть", "Хотите открыть сохраненный документ?"):
                    os.startfile(saved_path) if os.name == 'nt' else os.system(f'open "{saved_path}"')

            except Exception as e:
                messagebox.showerror("Ошибка", f"Ошибка при сохранении:\n{str(e)}")

    def create_example(self):
        """Создать пример документа"""
        # Очистить текущий документ
        self.document_content.clear()

        # Добавить примеры элементов
        self.document_content.extend([
            {
                'type': 'heading',
                'text': 'Пример документа',
                'level': 1
            },
            {
                'type': 'paragraph',
                'text': 'Это пример документа, созданного с помощью генератора Word-файлов. Документ демонстрирует различные возможности форматирования.',
                'bold': False,
                'italic': False
            },
            {
                'type': 'heading',
                'text': 'Основные функции',
                'level': 2
            },
            {
                'type': 'list',
                'items': [
                    'Создание заголовков разных уровней',
                    'Форматирование текста',
                    'Добавление таблиц и списков',
                    'Вставка изображений',
                    'Контроль разрывов страниц'
                ],
                'numbered': False
            },
            {
                'type': 'heading',
                'text': 'Пример таблицы',
                'level': 2
            },
            {
                'type': 'table',
                'data': [
                    ['Python', '3.9', 'Высокоуровневый'],
                    ['Java', '17', 'Объектно-ориентированный'],
                    ['C++', '20', 'Компилируемый']
                ],
                'headers': ['Язык', 'Версия', 'Тип']
            },
            {
                'type': 'paragraph',
                'text': 'Это пример обычного текста с курсивом.',
                'bold': False,
                'italic': True
            }
        ])

        self.update_preview()
        self.status_label.config(text="Пример документа загружен. Нажмите 'Создать документ'")

    def clear_all(self):
        """Очистить весь документ"""
        if self.document_content:
            if messagebox.askyesno("Подтверждение", "Очистить весь документ?"):
                self.document_content.clear()
                self.update_preview()
                self.generator = None
                self.status_label.config(text="Документ очищен")
        else:
            messagebox.showinfo("Информация", "Документ уже пуст")

    def run(self):
        """Запустить приложение"""
        self.root.mainloop()