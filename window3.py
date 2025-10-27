import sys
import tkinter as tk
from tkinter import ttk, messagebox
import json
import os
from docx import Document
import graf_exe
from datetime import datetime

class Application:
    def __init__(self, root):
        self.root = root
        self.root.title("Анкета")

        # Загрузка сохранённых данных
        self.saved_params_file = 'saved_params.json'
        self.data = {}
        if os.path.exists(self.saved_params_file):
            with open(self.saved_params_file, 'r', encoding='utf-8') as f:
                try:
                    self.saved_profiles = json.load(f)
                except json.JSONDecodeError:
                    self.saved_profiles = []
        else:
            self.saved_profiles = []

        # Создаем основной контейнер
        self.frame = ttk.Frame(root, padding=10)
        self.frame.pack(fill='both', expand=True)

        # Переключатель режимов
        self.mode = 'auto' if self.saved_profiles else 'manual'

        # Запускаем
        if self.mode == 'auto' and self.saved_profiles:
            # Используем последний профиль
            self.data = self.saved_profiles[-1]
            self.create_step1(auto=True)
        else:
            self.create_profile_selection()

    def create_profile_selection(self):
        self.clear_frame()
        ttk.Label(self.frame, text="Выберите профиль или создайте новый").pack(pady=10)
        ttk.Button(self.frame, text="Создать новый профиль", command=self.create_new_profile).pack(pady=5)
        ttk.Label(self.frame, text="или выберите из сохранённых профилей:").pack(pady=5)

        for idx, profile in enumerate(self.saved_profiles):
            btn = ttk.Button(self.frame, text=f"Профиль {idx+1}", command=lambda p=profile: self.load_profile(p))
            btn.pack(pady=2)

    def create_new_profile(self):
        self.data = {}
        self.create_step1()

    def load_profile(self, profile):
        self.data = profile
        self.create_step1(auto=True)

    def clear_frame(self):
        for widget in self.frame.winfo_children():
            widget.destroy()

    def create_step1(self, auto=False):
        self.clear_frame()
        ttk.Label(self.frame, text="Шаг 1: Введите номер протокола").pack()
        self.entry_protocol = ttk.Entry(self.frame)
        self.entry_protocol.pack(pady=5)
        if auto:
            self.entry_protocol.insert(0, self.data.get('Номер протокола', ''))
        ttk.Button(self.frame, text="Далее", command=self.next_step1).pack(pady=10)

    def next_step1(self):
        self.data['Номер протокола'] = self.entry_protocol.get()
        self.create_step2()

    def create_step2(self):
        self.clear_frame()
        ttk.Label(self.frame, text="Шаг 2: Введите номер Опросного листа").pack()
        self.entry_opl = ttk.Entry(self.frame)
        self.entry_opl.pack(pady=5)
        if 'Номер Опросного листа' in self.data:
            self.entry_opl.insert(0, self.data['Номер Опросного листа'])
        ttk.Button(self.frame, text="Далее", command=self.next_step2).pack(pady=10)

    def next_step2(self):
        self.data['Номер Опросного листа'] = self.entry_opl.get()
        self.create_step3()

    def create_step3(self):
        self.clear_frame()
        ttk.Label(self.frame, text="Шаг 3: Введите номер ТЗ").pack()
        self.entry_tz = ttk.Entry(self.frame)
        self.entry_tz.pack(pady=5)
        if 'Номер ТЗ' in self.data:
            self.entry_tz.insert(0, self.data['Номер ТЗ'])
        ttk.Button(self.frame, text="Далее", command=self.next_step3).pack(pady=10)

    def next_step3(self):
        self.data['Номер ТЗ'] = self.entry_tz.get()
        self.create_step4()

    def create_step4(self):
        self.clear_frame()
        ttk.Label(self.frame, text="Шаг 4: Введите Имя Заказчика").pack()
        self.entry_name = ttk.Entry(self.frame)
        self.entry_name.pack(pady=5)
        if 'Имя Заказчика' in self.data:
            self.entry_name.insert(0, self.data['Имя Заказчика'])
        ttk.Button(self.frame, text="Далее", command=self.next_step4).pack(pady=10)

    def next_step4(self):
        self.data['Имя Заказчика'] = self.entry_name.get()
        self.create_step6()

    def create_step6(self):
        self.clear_frame()
        ttk.Label(self.frame, text="Шаг 6: Введите Входное Давление").pack()
        self.entry_upper_pressure = ttk.Entry(self.frame)
        self.entry_upper_pressure.pack(pady=5)
        if 'Входное Давление' in self.data:
            self.entry_upper_pressure.insert(0, self.data['Входное Давление'])

        ttk.Label(self.frame, text="Введите Выходное Давление").pack()
        self.entry_lower_pressure = ttk.Entry(self.frame)
        self.entry_lower_pressure.pack(pady=5)
        if 'Выходное Давление' in self.data:
            self.entry_lower_pressure.insert(0, self.data['Выходное Давление'])

        ttk.Button(self.frame, text="Завершить", command=self.finish_input).pack(pady=10)

    def finish_input(self):
        # Сохраняем параметры
        self.data['Входное Давление'] = self.entry_upper_pressure.get()
        self.data['Выходное Давление'] = self.entry_lower_pressure.get()

        # Добавляем или обновляем профиль
        if self.data not in self.saved_profiles:
            self.saved_profiles.append(self.data)

        # Сохраняем в файл
        with open(self.saved_params_file, 'w', encoding='utf-8') as f:
            json.dump(self.saved_profiles, f, ensure_ascii=False, indent=4)

        # Создаём Word-документ
        self.data['Дата'] = datetime.now().strftime("%d.%m.%Y")
        self.create_word_document()

        messagebox.showinfo("Готово", "Анкета заполнена и сохранена. Документ создан.")
        self.root.quit()

    def create_word_document(self):
        doc = Document()
        # Текущая дата и время
        current_datetime = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        doc.add_heading("Анкета", level=1)
        # Добавляем дату и время
        doc.add_paragraph(f"Дата создания: {current_datetime}")
        # Заполняем остальную информацию
        for key, value in self.data.items():
            doc.add_paragraph(f"{key}: {value}")
        # Название файла по имени заказчика
        filename = f"{self.data.get('Имя Заказчика', 'Заказчик')}.docx"
        # Очистка имени файла от недопустимых символов
        filename = "".join(c for c in filename if c.isalnum() or c in (' ', '.', '_')).rstrip()
        doc.save(filename)

if __name__ == "__main__":
    root = tk.Tk()
    app = Application(root)
    root.mainloop()
    app1 = graf_exe.QApplication(sys.argv)
    window = graf_exe.MainWindow()
    window.show()
    sys.exit(app1.exec_())