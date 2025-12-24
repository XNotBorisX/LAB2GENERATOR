"""
Главный файл для запуска генератора Word-документов
"""

import tkinter as tk
from interface import WordGeneratorGUI


def main():
    """Основная функция запуска программы"""
    try:
        # Проверка наличия необходимых библиотек
        try:
            from docx import Document
            print("Библиотека python-docx найдена. Запуск программы...")
        except ImportError:
            print("Библиотека python-docx не установлена.")
            print("Установите её командой: pip install python-docx")

            # Создаем окно с ошибкой
            root = tk.Tk()
            root.title("Ошибка установки")
            root.geometry("400x200")
            root.configure(bg='white')

            tk.Label(root, text="ОШИБКА УСТАНОВКИ",
                     font=('Arial', 14, 'bold'), fg='red', bg='white').pack(pady=20)

            tk.Label(root, text="Библиотека python-docx не установлена!",
                     font=('Arial', 12), bg='white').pack(pady=10)

            tk.Label(root, text="Установите её командой:",
                     font=('Arial', 10), bg='white').pack(pady=5)

            tk.Label(root, text="pip install python-docx",
                     font=('Courier New', 10, 'bold'), bg='black',
                     fg='white', padx=10, pady=5).pack(pady=10)

            tk.Button(root, text="Выход", command=root.quit,
                      bg='red', fg='white', font=('Arial', 10, 'bold'),
                      width=10, height=2).pack(pady=20)

            root.mainloop()
            return

        # Запуск основного GUI
        app = WordGeneratorGUI()
        app.run()

    except Exception as e:
        print(f"Произошла ошибка: {e}")
        import traceback
        traceback.print_exc()


if __name__ == "__main__":
    # Приветственное сообщение
    print("=" * 50)
    print("ГЕНЕРАТОР WORD-ДОКУМЕНТОВ")
    print("=" * 50)
    print("Версия: 2.0")
    print("Автор: Boris -1")
    print("=" * 50)

    # Запуск программы
    main()