import sys
import threading
import time
import random
from datetime import datetime

import psycopg2
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QPushButton, QVBoxLayout, QWidget,
    QFileDialog, QMessageBox, QLabel
)
from PyQt5.QtCore import QThread, pyqtSignal, Qt, QTimer
import pyqtgraph as pg
from PyQt5 import QtGui
from pyqtgraph.exporters import ImageExporter
from docx import Document
import openpyxl

# --- Работа с БД ---

def get_db_connection():
    try:
        return psycopg2.connect(
            user='postgres', password='postgres',
            host='localhost', port='5432', database='mydb'
        )
    except Exception as e:
        print(f"Ошибка подключения: {e}")
        return None

def init_db():
    conn = get_db_connection()
    if conn:
        try:
            with conn:
                cursor = conn.cursor()
                cursor.execute("""
                    CREATE TABLE IF NOT EXISTS data_points1 (
                        id SERIAL PRIMARY KEY,
                        time TIMESTAMP,
                        value FLOAT
                    )
                """)
                cursor.close()
                conn.commit()
        except Exception as e:
            print(f"Ошибка инициализации базы данных: {e}")
        finally:
            conn.close()

def insert_random_value(value):
    conn = get_db_connection()
    if conn:
        try:
            with conn:
                cursor = conn.cursor()
                cursor.execute(
                    "INSERT INTO data_points1 (time, value) VALUES (%s, %s)",
                    (datetime.now(), value)
                )
                cursor.close()
                conn.commit()
        except Exception as e:
            print(f"Ошибка вставки данных: {e}")
        finally:
            conn.close()

def get_all_values():
    conn = get_db_connection()
    if conn:
        try:
            cursor = conn.cursor()
            cursor.execute("SELECT time, value FROM data_points1 ORDER BY time")
            data = cursor.fetchall()
            cursor.close()
            return data
        except Exception as e:
            print(f"Ошибка получения данных: {e}")
            return []
        finally:
            conn.close()
    return []

# --- Поток генерации данных ---

class InsertRandomDataThread(QThread):
    def __init__(self):
        super().__init__()
        self._stop_event = threading.Event()

    def run(self):
        while not self._stop_event.is_set():
            value = random.uniform(0, 10)
            insert_random_value(value)
            self.msleep(1000)

    def stop(self):
        self._stop_event.set()

# --- Главное окно ---

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("PyQtGraph PostgreSQL Demo")
        self.resize(1000, 700)
        self.debug_mode = False
        init_db()
        self.imported_time = []
        self.imported_value = []

        self.widget = QWidget()
        self.layout = QVBoxLayout()

        self.time_label = QLabel("Текущее время: --:--:--")
        self.layout.addWidget(self.time_label)

        # Графики
        self.top_plot = pg.PlotWidget(title="График данных")
        self.bottom_plot = pg.PlotWidget(title="Обзор данных")
        self.top_plot.setBackground((230, 230, 230))
        self.bottom_plot.setBackground((230, 230, 230))
        self.layout.addWidget(self.top_plot)
        self.layout.addWidget(self.bottom_plot)

        # Кнопки управления
        self.pushButton_naladki = QPushButton("Режим наладки")
        self.layout.addWidget(self.pushButton_naladki)
        self.pushButton_naladki.clicked.connect(self.toggle_debug_mode)
        self.btn_start_stop = QPushButton("Start/Stop Вставки данных")
        self.btn_export_graph = QPushButton("Экспорт графика в Word")
        self.btn_export_excel = QPushButton("Экспорт данных в Excel")
        self.btn_import_excel = QPushButton("Импортировать из Excel")
        self.layout.addWidget(self.btn_import_excel)
        self.btn_import_excel.clicked.connect(self.import_data_from_excel)
        self.btn_exit = QPushButton("Выход")

        self.btn_clear_top = QPushButton("Очистить верхний")
        self.btn_clear_bottom = QPushButton("Очистить нижний")
        self.btn_clear_both = QPushButton("Очистить оба")
        self.layout.addWidget(self.btn_start_stop)
        self.layout.addWidget(self.btn_export_graph)
        self.layout.addWidget(self.btn_export_excel)
        self.layout.addWidget(self.btn_exit)

        # Для очистки графиков
        self.layout.addWidget(self.btn_clear_top)
        self.layout.addWidget(self.btn_clear_bottom)
        self.layout.addWidget(self.btn_clear_both)

        self.widget.setLayout(self.layout)
        self.setCentralWidget(self.widget)

        # Связи
        self.btn_start_stop.clicked.connect(self.toggle_insertion)
        self.btn_export_graph.clicked.connect(self.export_graph_to_word)
        self.btn_export_excel.clicked.connect(self.export_data_to_excel)
        self.btn_exit.clicked.connect(self.close)
        self.btn_clear_top.clicked.connect(self.clear_top_graph)
        self.btn_clear_bottom.clicked.connect(self.clear_bottom_graph)
        self.btn_clear_both.clicked.connect(self.clear_both_graph)

        # Поток вставки данных
        self.insert_thread = None

        # Таймер для обновления UI
        self.timer = QTimer()
        self.timer.timeout.connect(self.update_ui)
        self.timer.start(1000)

        self.update_ui()

    def clear_top_graph(self):
        self.top_plot.clear()
        self.top_plot.setBackground('w')

    def clear_bottom_graph(self):
        self.bottom_plot.clear()
        self.bottom_plot.setBackground('w')

    def plot_data(self, times, values, graph):
        """
        Отображает данные на указанном графике.
        times: список времени (timestamp)
        values: список значений
        graph: объект графика (pyqtgraph PlotItem)
        """
        try:
            graph.clear()
            if len(times) > 0 and len(values) > 0:
                # Можно преобразовать times в массив для построения
                x = np.array(times)
                y = np.array(values)
                graph.plot(x, y, pen='b')
                # Настроить оси, если нужно
                # Например, для отображения времени
        except Exception as e:
            print(f"Ошибка при отображении данных: {e}")

    def clear_both_graph(self):
        self.top_plot.clear()
        self.bottom_plot.clear()
        self.top_plot.setBackground('w')
        self.bottom_plot.setBackground('w')

    def toggle_insertion(self):
        if self.insert_thread and self.insert_thread.isRunning():
            self.insert_thread.stop()
            self.insert_thread.wait()
            self.insert_thread = None
            self.btn_start_stop.setText("Start/Stop Вставки данных")
        else:
            self.insert_thread = InsertRandomDataThread()
            self.insert_thread.start()
            self.btn_start_stop.setText("Остановить вставку")

    def toggle_debug_mode(self):
        self.debug_mode = not self.debug_mode
        mode_text = "Режим наладки" if self.debug_mode else "Обычный режим"
        self.pushButton_naladki.setText(mode_text)
        print(f"Текущий режим: {mode_text}")

        # Обновление графиков
        self.clear_top_graph()
        self.clear_bottom_graph()
        if hasattr(self, 'imported_time') and hasattr(self, 'imported_value'):
            self.plot_data(self.imported_time, self.imported_value, self.top_graph)
            self.plot_data(self.imported_time, self.imported_value, self.bottom_graph)

    def update_ui(self):
        # Обновление времени
        current_time = datetime.now().strftime("%H:%M:%S")
        self.time_label.setText(f"Текущее время: {current_time}")

        data = get_all_values()
        if not data:
            return

        # Разделение данных для графиков
        data_all = data
        data_top = data[-100:] if len(data) >= 100 else data

        # Формируем списки для графика
        times_all = [dt[0] for dt in data_all]
        values_all = [dt[1] for dt in data_all]
        timestamps_all = [dt.timestamp() for dt in times_all]

        times_top = [dt[0] for dt in data_top]
        values_top = [dt[1] for dt in data_top]
        timestamps_top = [dt.timestamp() for dt in times_top]

        # Очищаем графики
        self.top_plot.clear()
        self.bottom_plot.clear()

        # Построение графиков
        if timestamps_top:
            self.top_plot.plot(timestamps_top, values_top, pen='r', symbol='o', symbolPen='r', symbolBrush='r')
        if timestamps_all:
            self.bottom_plot.plot(timestamps_all, values_all, pen='b', symbol='o', symbolPen='b', symbolBrush='b')

        # Настраиваем оси
        for plot, timestamps in zip([self.top_plot, self.bottom_plot], [timestamps_top, timestamps_all]):
            plot.setLabel('left', 'Значения')
            plot.setLabel('bottom', 'Время')
            axis = plot.getAxis('bottom')

            # Формируем деления по времени
            if len(timestamps) > 1:
                step = max(1, len(timestamps) // 10)
                ticks = [
                    (ts, datetime.fromtimestamp(ts).strftime("%H:%M:%S"))
                    for ts in timestamps[::step]
                ]
                axis.setTicks([ticks])

    def export_graph_to_word(self):
        try:
            exporter = ImageExporter(self.top_plot.plotItem)
            filename, _ = QFileDialog.getSaveFileName(
                self, "Сохранить график как изображение", "", "PNG Files (*.png)"
            )
            if filename:
                exporter.export(filename)
                doc = Document()
                doc.add_heading('График данных', level=1)
                doc.add_picture(filename)
                word_filename, _ = QFileDialog.getSaveFileName(
                    self, "Сохранить файл Word", "", "Word Files (*.docx)"
                )
                if word_filename:
                    doc.save(word_filename)
                    QMessageBox.information(self, "Успех", "График успешно экспортирован в Word.")
        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Ошибка при экспорте: {e}")

    def export_data_to_excel(self):
        try:
            filename, _ = QFileDialog.getSaveFileName(
                self, "Сохранить данные в Excel", "", "Excel Files (*.xlsx)"
            )
            if filename:
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "Данные"
                ws.append(["Время", "Значение"])

                data = get_all_values()
                for row in data:
                    # форматируем время
                    ws.append([row[0].strftime("%Y-%m-%d %H:%M:%S"), row[1]])

                wb.save(filename)
                QMessageBox.information(self, "Успех", "Данные успешно экспортированы в Excel.")
        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Ошибка при экспорте: {e}")

    def import_data_from_excel(self):
        filename, _ = QFileDialog.getOpenFileName(
            self, "Выберите Excel-файл для импорта", "", "Excel Files (*.xlsx *.xls)"
        )
        if filename:
            try:
                wb = openpyxl.load_workbook(filename)
                sheet = wb.active
                # Предполагается, что данные в Excel в формате:
                # Время (строка или дата) | Значение
                # Начинаем со второй строки, пропуская заголовки
                for row in sheet.iter_rows(min_row=2, values_only=True):
                    time_cell, value_cell = row
                    # Обработка даты/времени
                    if isinstance(time_cell, datetime):
                        dt = time_cell
                    elif isinstance(time_cell, str):
                        try:
                            dt = datetime.strptime(time_cell, "%Y-%m-%d %H:%M:%S")
                        except:
                            continue  # пропускаем некорректные строки
                    else:
                        continue
                    # Обработка значения
                    try:
                        value = float(value_cell)
                    except:
                        continue
                    # Вставляем в базу данных
                    if not hasattr(self, 'imported_time'):
                        self.imported_time = []
                        self.imported_value = []
                        # [код чтения из файла]
                        # добавление данных:
                    self.imported_time.extend(parsed_times)
                    self.imported_value.extend(parsed_values)

                    # Обновление графика
                    self.clear_top_graph()
                    self.clear_bottom_graph()
                    self.plot_data(self.imported_time, self.imported_value, self.top_graph)
                    self.plot_data(self.imported_time, self.imported_value, self.bottom_graph)

                    # Если в режиме наладки — не добавляем в базу, не вызываем insert_data()
                    if not self.debug_mode:
                        # В обычном режиме — дополнительно записывать в бд
                        for t, v in zip(parsed_times, parsed_values):
                            # добавьте сохранение в бд
                            pass
                QMessageBox.information(self, "Импорт завершен", "Данные успешно импортированы из Excel.")
                self.imported_time = parsed_times
                self.imported_value = parsed_values
                self.clear_top_graph()
                self.clear_bottom_graph()
                self.plot_data(self.imported_time, self.imported_value, self.top_graph)
                self.plot_data(self.imported_time, self.imported_value, self.bottom_graph)
            except Exception as e:
                QMessageBox.warning(self, "Ошибка импорта", f"Не удалось импортировать данные: {e}")

    def closeEvent(self, event):
        if self.insert_thread and self.insert_thread.isRunning():
            self.insert_thread.stop()
            self.insert_thread.wait()
        event.accept()

# --- запуск ---
if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec_())