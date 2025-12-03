import sys
import threading
import time
import random
from datetime import datetime
from datetime import timedelta
from io import BytesIO
import psycopg2
from psycopg2 import extras
import contextlib
import tkinter as tk
from tkinter import ttk, messagebox
import json
import os
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QPushButton, QVBoxLayout, QWidget,
    QFileDialog, QMessageBox, QLabel, QSizePolicy, QHBoxLayout, QGridLayout, QSizePolicy
)
from PyQt5.QtWidgets import QMenuBar, QMenu, QAction
from PyQt5.QtWidgets import QTableWidget
from PyQt5.QtCore import QThread, pyqtSignal, Qt, QTimer, QBuffer, QByteArray
from PyQt5.QtWidgets import QTableWidgetItem
import pyqtgraph as pg
from PyQt5 import QtGui
from PyQt5.QtGui import QFont, QColor, QPen
from pyqtgraph.exporters import ImageExporter
from docx import Document
import openpyxl
from openpyxl import load_workbook
from PIL import Image
import io
import uuid
import tempfile
import numpy as np
from pymodbus.client.serial import ModbusSerialClient as ModbusClient
# --- Работа с БД ---

BASE_PATH = 'C:\\Users\\wwwde\\PyCharmMiscProject\\.venv\\sessions_data'

client1 = ModbusClient(
    framer='rtu',  # RTU протокол
    port='COM5',  # Замените на ваш порт, например '/dev/ttyUSB0' в Linux
    baudrate=9600,  # Скорость передачи
    parity='E',  # parity: 'N' - None, 'E' - Even, 'O' - Odd
    stopbits=1,
    bytesize=8,
    timeout=1  # таймаут в секундах
)
client1.connect()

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
    try:
        with conn:
            cursor = conn.cursor()
            # Обновленная структура таблицы с новыми столбцами
            cursor.execute("""
            CREATE TABLE IF NOT EXISTS sessions (
                session_id VARCHAR PRIMARY KEY,
                start_time TIMESTAMP,
                end_time TIMESTAMP,
                file_path TEXT,
                file_content JSONB,
                customer_name TEXT,
                tz_text TEXT,
                active BOOLEAN DEFAULT TRUE
            )
            """)
            # Проверка и добавление столбца customer_name, если его нет
            cursor.execute("""
                SELECT column_name
                FROM information_schema.columns
                WHERE table_name='sessions' AND column_name='customer_name';
            """)
            if cursor.fetchone() is None:
                cursor.execute("ALTER TABLE sessions ADD COLUMN customer_name TEXT;")

            # Проверка и добавление столбца tz_text, если его нет
            cursor.execute("""
                SELECT column_name
                FROM information_schema.columns
                WHERE table_name='sessions' AND column_name='tz_text';
            """)
            if cursor.fetchone() is None:
                cursor.execute("ALTER TABLE sessions ADD COLUMN tz_text TEXT;")

            cursor.close()
    finally:
        conn.close()

def create_session(duration_minutes=6, customer_name=None, tz_text=None, profile_id=None):
    session_id = str(uuid.uuid4())
    start_time = datetime.now()
    end_time = start_time + timedelta(minutes=duration_minutes)
    filename = f"{session_id}.json"
    file_path = os.path.join(BASE_PATH, filename)

    conn = get_db_connection()
    try:
        with conn:
            cursor = conn.cursor()
            cursor.execute(
                """
                INSERT INTO sessions (
                    session_id, start_time, end_time, file_path, active,
                    customer_name, tz_text
                ) VALUES (%s, %s, %s, %s, %s, %s, %s)
                """,
                (session_id, start_time, end_time, file_path, True, customer_name, tz_text)
            )
            cursor.close()
    finally:
        conn.close()

    with open(file_path, 'w', encoding='utf-8') as f:
        json.dump([], f)

    return session_id, file_path

def get_session_data(session_id, file_path):
    if not os.path.exists(file_path):
        print(f"Файл не найден: {file_path}")
        return [], [], []

    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            data = json.load(f)
    except json.JSONDecodeError as e:
        print(f"Ошибка при чтении файла: {e}")
        return [], [], []

    # Фильтрация данных по session_id
    session_data = [entry for entry in data if entry.get('session_id') == session_id]

    times = []
    values1 = []
    values2 = []

    for entry in session_data:
        # Преобразуем время из строки в timestamp
        time_str = entry.get('time')
        try:
            dt = datetime.fromisoformat(time_str)
            timestamp = dt.timestamp()
        except ValueError:
            # В случае неправильного формата
            print(f"Некорректный формат времени: {time_str}")
            continue

        # Взяты значения из списка value
        value_list = entry.get('value', [0, 0, 0])
        if len(value_list) >= 2:
            val1 = value_list[0]
            val2 = value_list[1]
        else:
            val1 = 0
            val2 = 0

        times.append(timestamp)
        values1.append(val1)
        values2.append(val2)

    return times, values1, values2

def stop_session(session_id):
    conn = get_db_connection()
    try:
        with conn:
            cursor = conn.cursor()
            cursor.execute("UPDATE sessions SET active=FALSE WHERE session_id=%s", (session_id,))
            cursor.close()
    finally:
        conn.close()

def start_session(session_id):
    conn = get_db_connection()
    try:
        with conn:
            cursor = conn.cursor()
            cursor.execute("UPDATE sessions SET active=TRUE WHERE session_id=%s", (session_id,))
            cursor.close()
    finally:
        conn.close()

def get_all_sessions():
    conn = get_db_connection()
    sessions = []
    try:
        with conn:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT session_id, start_time, end_time, active, customer_name, tz_text
                FROM sessions
                ORDER BY start_time DESC
            """)
            rows = cursor.fetchall()
            for row in rows:
                sessions.append({
                    'session_id': row[0],
                    'start_time': row[1],
                    'end_time': row[2],
                    'active': row[3],
                    'customer_name': row[4],
                    'tz_text': row[5]
                })
            cursor.close()
    finally:
        conn.close()
    return sessions

def get_active_session():
    conn = get_db_connection()
    session = None
    try:
        with conn:
            cursor = conn.cursor()
            now = datetime.now()
            cursor.execute("""
                SELECT session_id, start_time, end_time, file_path, customer_name, tz_text
                FROM sessions
                WHERE active=TRUE AND end_time > %s
                ORDER BY start_time DESC
                LIMIT 1
            """, (now,))
            row = cursor.fetchone()
            if row:
                session = {
                    'session_id': row[0],
                    'start_time': row[1],
                    'end_time': row[2],
                    'file_path': row[3],
                    'customer_name': row[4],
                    'tz_text': row[5]
                }
            cursor.close()
    finally:
        conn.close()
    return session

def append_data(session):
    file_path = session['file_path']
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            data = json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        data = []

    num1 = client1.read_holding_registers(address=5207, count=1, device_id=5)
    num2 = client1.read_holding_registers(address=5209, count=1, device_id=5)
    num3 = client1.read_holding_registers(address=5208, count=1, device_id=5)
    value = num1.registers[0]
    value2 = num2.registers[0]
    value3 = num3.registers[0]
    # value = random.randint(0, 100)
    # value2 = random.randint(0, 100)
    # value3 = random.randint(0, 100)
    data.append({
        "time": datetime.now().isoformat(),
        "value": [value, value2, value3],
        "session_id": session['session_id']
    })
    client1.close()
    with open(file_path, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=4)

def data_generator(stop_event, update_ui_callback):
    while not stop_event.is_set():
        session = get_active_session()
        if session:
            append_data(session)
            update_ui_callback()
        time.sleep(1)


def load_session_file_content(session_id: str):
    """
    Читает файл по path из sessions.file_path и сохраняет его содержимое в sessions.file_content (JSONB).
    Если файл содержит валидный JSON, сохраняем как JSONB.
    Если файл не является валидным JSON, сохраняем как TEXT (строку).
    """
    conn = get_db_connection()
    try:
        with conn:
            with conn.cursor() as cur:
                # Получаем путь к файлу для сессии
                cur.execute("SELECT file_path FROM sessions WHERE session_id = %s;", (session_id,))
                row = cur.fetchone()
                if not row or not row[0]:
                    return False  # Нет файла
                path = row[0]

                if not os.path.exists(path):
                    return False  # Файл не найден

                try:
                    with open(path, 'r', encoding='utf-8') as f:
                        content = json.load(f)
                    # Сохраняем как JSONB
                    cur.execute(
                        "UPDATE sessions SET file_content = %s WHERE session_id = %s;",
                        (extras.Json(content), session_id)
                    )
                except json.JSONDecodeError:
                    # Файл не JSON, читаем как текст
                    with open(path, 'r', encoding='utf-8') as f:
                        text = f.read()
                    # Сохраняем как TEXT (конвертируем в строку)
                    cur.execute(
                        "UPDATE sessions SET file_content = %s WHERE session_id = %s;",
                        (text, session_id)
                    )
                return True
    finally:
        conn.close()

def update_all_sessions_file_content():
    """
    Обновляет file_content для всех сессий в таблице.
    """
    conn = get_db_connection()
    try:
        with conn:
            with conn.cursor() as cur:
                cur.execute("SELECT session_id FROM sessions;")
                ids = [row[0] for row in cur.fetchall()]

        # Обновляем контент по каждому session_id (вне транзакции последовательно)
        for sid in ids:
            load_session_file_content(sid)

    finally:
        conn.close()

class SessionManagerController:
    def __init__(self):
        self.app = None

    def start_session(self):
        if self.app is None:
            self.app = SessionManagerApp()
            self.app.start_session()
        else:
            # Возможно, просто активировать существующий
            pass

    def stop_session(self):
        if self.app:
            self.app = SessionManagerApp()
            self.app.stop_selected_session()
            self.app = None


class ButtonManager(QMainWindow):
    closed = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.app = None
        self.is_running = False
        self.thread = None

        self.setWindowTitle("Кнопки управления регулятором")
        self.setFixedSize(550, 250)

        self._setup_ui()

    def _setup_ui(self):
        # Центральный виджет и сеточная раскладка
        central_widget = QWidget()
        self.setCentralWidget(central_widget)

        grid = QGridLayout()
        central_widget.setLayout(grid)

        # Создаём 6 кнопок через методы button_of_one/..../button_of_six
        btn1 = self.button_of_one()
        btn2 = self.button_of_two()
        btn3 = self.button_of_three()
        btn4 = self.button_of_four()
        btn5 = self.button_of_five()
        btn6 = self.button_of_six()

        # Расположим кнопки в сетке 2x3
        grid.addWidget(btn1, 0, 0)
        grid.addWidget(btn2, 0, 1)
        grid.addWidget(btn3, 0, 2)
        grid.addWidget(btn4, 1, 0)
        grid.addWidget(btn5, 1, 1)
        grid.addWidget(btn6, 1, 2)

        # Равномерное заполнение площади
        for r in range(2):
            grid.setRowStretch(r, 1)
        for c in range(3):
            grid.setColumnStretch(c, 1)

    def button_of_one(self):
        btn = QPushButton("Кнопка1")
        btn.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        btn.clicked.connect(lambda checked, idx=1: self.button_clicked(idx))
        return btn

    def button_of_two(self):
        btn = QPushButton("Кнопка2")
        btn.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        btn.clicked.connect(lambda checked, idx=2: self.button_clicked(idx))
        return btn

    def button_of_three(self):
        btn = QPushButton("Кнопка3")
        btn.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        btn.clicked.connect(lambda checked, idx=3: self.button_clicked(idx))
        return btn

    def button_of_four(self):
        btn = QPushButton("Кнопка4")
        btn.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        btn.clicked.connect(lambda checked, idx=4: self.button_clicked(idx))
        return btn

    def button_of_five(self):
        btn = QPushButton("Кнопка5")
        btn.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        btn.clicked.connect(lambda checked, idx=5: self.button_clicked(idx))
        return btn

    def button_of_six(self):
        btn = QPushButton("Кнопка6")
        btn.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        btn.clicked.connect(lambda checked, idx=6: self.button_clicked(idx))
        return btn

    def button_clicked(self, idx):
        print(f"Была нажата {idx} кнопка. Нажатие успешно")

    def closeEvent(self, event):
        self.closed.emit()
        super().closeEvent(event)

# -------------------- Новые утилиты для общего файла --------------------

COMMON_FILE_PATH = os.path.join(BASE_PATH, 'common.json')
_COMMON_WRITE_LOCK = threading.Lock()

def ensure_common_file():
    """Гарантирует существование общего JSON-файла и директории BASE_PATH."""
    os.makedirs(BASE_PATH, exist_ok=True)
    if not os.path.exists(COMMON_FILE_PATH):
        with open(COMMON_FILE_PATH, 'w', encoding='utf-8') as f:
            json.dump([], f, ensure_ascii=False, indent=4)

def clear_common_file():
    """Полностью очищает общий JSON-файл."""
    with _COMMON_WRITE_LOCK:
        ensure_common_file()
        with open(COMMON_FILE_PATH, 'w', encoding='utf-8') as f:
            json.dump([], f, ensure_ascii=False, indent=4)

def copy_entries_to_common(stop_event):
    """
    Постоянно копирует новые записи из активной сессии в общий JSON в реальном времени.
    Работает только для одной активной сессии (get_active_session).
    """
    ensure_common_file()
    last_index = 0

    while not stop_event.is_set():
        session = get_active_session()
        if session and session.get('file_path'):
            src_path = session['file_path']
            try:
                with open(src_path, 'r', encoding='utf-8') as f:
                    data = json.load(f)
            except (FileNotFoundError, json.JSONDecodeError):
                data = []

            if len(data) > last_index:
                new_entries = data[last_index:]
                with _COMMON_WRITE_LOCK:
                    # Загружаем текущий общий файл
                    try:
                        with open(COMMON_FILE_PATH, 'r', encoding='utf-8') as cf:
                            common = json.load(cf)
                    except (FileNotFoundError, json.JSONDecodeError):
                        common = []
                    # Добавляем новые записи
                    common.extend(new_entries)
                    with open(COMMON_FILE_PATH, 'w', encoding='utf-8') as cf:
                        json.dump(common, cf, ensure_ascii=False, indent=4)

                last_index = len(data)

        time.sleep(0.2)  # небольшая задержка для минимальной нагрузки

# -------------------- Интеграция в вашу текущую логику --------------------

COMMON_FILE_PATH2 = os.path.join(BASE_PATH, 'saved_params.json')
ACTIVE_PROFILE_PATH = os.path.join(BASE_PATH, 'active_profile.json')

class SessionManagerApp(QMainWindow):
    closed = pyqtSignal()
    content_updated = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.content_updated.connect(self.refresh_sessions)
        self.is_running = False
        self.thread = None
        self.setWindowTitle("Настройка сессий ООО НПП АГРЕГАТ")
        self.setFixedSize(1500, 650)
        self.sessions = []
        self._session_active = False
        self.data_timer = None
        self.active_profile = self._load_profile_from_path(ACTIVE_PROFILE_PATH)
        if isinstance(self.active_profile, dict) and self.active_profile:
            self.current_profile = self.active_profile
        else:
            self.current_profile = self._load_profile_from_path(COMMON_FILE_PATH2)
        # Инициализация элементов интерфейса
        self.create_widgets()

        # Установка путей и переменных для мониторинга файла
        self.json_file_path = ''  # задайте путь к вашему JSON файлу
        self.last_read_index = 0
        self.sessions_id = 0

        # Запуск фонового потока данных (пример)
        self.stop_event = threading.Event()
        self.data_thread = threading.Thread(target=data_generator, args=(self.stop_event, self.refresh_sessions), daemon=True)
        self.data_thread.start()

        # Мониторинг файла

        # Запуск периодического обновления списков с помощью QTimer
        self.refresh_timer = QTimer(self)
        self.refresh_timer.timeout.connect(self.refresh_sessions)
        self.refresh_timer.start(5000)  # каждые 5000 мс

        # Вызов первой проверки и обновления
        self.refresh_sessions()

        #self.start_monitoring()
        self.show()

        self._content_updater_stop = threading.Event()
        self._content_updater_thread = threading.Thread(
            target=self._active_session_content_updater, daemon=True
        )
        self._content_updater_thread.start()

        # Запуск мониторинга новых записей

        # ---------------- Новые элементы: копирование в общий файл ----------------
        # Замечание: копирование осуществляется в отдельном потоке и относится к одному активному файлу сессии
        self._copy_stop_event = threading.Event()
        self._copy_thread = threading.Thread(target=copy_entries_to_common, args=(self._copy_stop_event,), daemon=True)
        self._copy_thread.start()

    # ---------------- UI элементы ----------------
    def create_widgets(self):
        # Центральный виджет и основной лэйаут
        central_widget = QWidget()
        layout = QVBoxLayout()

        # Кнопка "Начать сессию"
        self.btn_start = QPushButton("Начать сессию")
        self.btn_start.clicked.connect(self.start_session)
        layout.addWidget(self.btn_start, alignment=Qt.AlignTop)

        # Таблица сессий
        self.sessions_list = QTableWidget()
        self.sessions_list.setColumnCount(6)
        self.sessions_list.setHorizontalHeaderLabels(['ID', 'Время начала', 'Время окончания', 'Статус', 'Имя заказчика', 'Номер ТЗ'])
        self.sessions_list.setSelectionBehavior(QTableWidget.SelectRows)
        self.sessions_list.setSelectionMode(QTableWidget.SingleSelection)
        self.sessions_list.horizontalHeader().setStretchLastSection(True)
        layout.addWidget(self.sessions_list)

        # Кнопка "Остановить выбранную"
        self.btn_stop = QPushButton("Остановить выбранную")
        self.btn_stop.clicked.connect(self.stop_selected_session)
        layout.addWidget(self.btn_stop, alignment=Qt.AlignTop)

        # Кнопка очистки общего JSON
        self.btn_clear_common = QPushButton("Очистить общий JSON")
        self.btn_clear_common.clicked.connect(self.clear_common_file_action)
        layout.addWidget(self.btn_clear_common, alignment=Qt.AlignTop)

        central_widget.setLayout(layout)
        self.setCentralWidget(central_widget)

    # ---------------- Дополнительные методы ----------------
    def start_periodic_refresh(self):
        self.timer = QTimer()
        self.timer.timeout.connect(self.refresh_sessions)
        self.timer.start(5000)  # каждые 5000 мс

    def _load_profile_from_path(self, path):
        try:
            with open(path, 'r', encoding='utf-8') as f:
                data = json.load(f)
        except (FileNotFoundError, json.JSONDecodeError):
            return {}
        profile = {}
        if isinstance(data, dict):
            profile = data
        elif isinstance(data, list) and len(data) > 0 and isinstance(data[0], dict):
            profile = data[0]
        else:
            profile = {}

        # Нормализация ключей под ваши ожидания
        if "Имя Заказчика" not in profile:
            profile["Имя Заказчика"] = profile.get("customer_name", "")
        if "Номер ТЗ" not in profile:
            profile["Номер ТЗ"] = profile.get("tz_text", "")

        return profile

    def _sessions_changed(self, old, new):
        if old is None:
            return True
        if len(old) != len(new):
            return True
        for a, b in zip(old, new):
            if (a.get('session_id') != b.get('session_id') or a.get('start_time') != b.get('start_time') or
                    a.get('end_time') != b.get('end_time') or a.get('active') != b.get('active')):
                return True
        return False

    def refresh_sessions(self):
        new_sessions = get_all_sessions()
        if not self._sessions_changed(self.sessions, new_sessions):
            return

        self.sessions = new_sessions
        self.sessions_list.blockSignals(True)
        self.sessions_list.setUpdatesEnabled(False)
        self.sessions_list.setRowCount(0)

        for session in self.sessions:
            start = session['start_time'].strftime('%Y-%m-%d %H:%M:%S')
            end = session['end_time'].strftime('%Y-%m-%d %H:%M:%S')
            status = 'Активна' if session['active'] else 'Завершена'
            customer = session.get('customer_name') or ''
            tz = session.get('tz_text') or ''

            row_position = self.sessions_list.rowCount()
            self.sessions_list.insertRow(row_position)
            self.sessions_list.setItem(row_position, 0, QTableWidgetItem(str(session['session_id'])))
            self.sessions_list.setItem(row_position, 1, QTableWidgetItem(start))
            self.sessions_list.setItem(row_position, 2, QTableWidgetItem(end))
            self.sessions_list.setItem(row_position, 3, QTableWidgetItem(status))
            self.sessions_list.setItem(row_position, 4, QTableWidgetItem(customer))
            self.sessions_list.setItem(row_position, 5, QTableWidgetItem(tz))


        # Восстановление выбора (если было)
        selected_rows = self.sessions_list.selectionModel().selectedRows()
        if selected_rows:
            for index in selected_rows:
                self.sessions_list.selectRow(index.row())
        elif self.sessions_list.rowCount() > 0:
            self.sessions_list.selectRow(0)

        # Возвращаем доступность обновления
        self.sessions_list.blockSignals(False)
        self.sessions_list.setUpdatesEnabled(True)

    def start_session(self):
        profile = self.current_profile or {}
        if not isinstance(profile, dict): profile = {}
        customer_name = profile.get("Имя Заказчика") or profile.get("customer_name") or ""
        tz_text = profile.get("Номер ТЗ") or profile.get("tz_text") or ""

        session_id, file_path = create_session(customer_name=customer_name, tz_text=tz_text)
        self.json_file_path = file_path
        self.sessions_id = session_id
        QMessageBox.information(self, "Создана сессия", "Новая сессия создана.")
        self.refresh_sessions()

    def data_all_bd(self):
        return self.json_file_path, self.sessions_id

    def stop_selected_session(self):
        selected_rows = self.sessions_list.selectionModel().selectedRows()
        if not selected_rows:
            QMessageBox.warning(self, "Не выбрана", "Выберите сессию для остановки.")
            return
        row = selected_rows[0].row()
        session_id_item = self.sessions_list.item(row, 0)
        session_id = session_id_item.text()
        # Поиск и остановка сессии
        for session in self.sessions:
            if session['session_id'] == session_id:
                if not session['active']:
                    QMessageBox.information(self, "Готово", "Эта сессия уже завершена.")
                else:
                    stop_session(session_id)
                    QMessageBox.information(self, "Остановка", f"Сессия {session_id} остановлена.")
                break
        self.refresh_sessions()


    def _get_active_session_file(self):
        """Возвращает (session_id, file_path) активной сессии из БД."""
        try:
            conn = get_db_connection()
            with conn:
                with conn.cursor() as cur:
                    cur.execute("""
                        SELECT session_id, file_path
                        FROM sessions
                        WHERE active = TRUE
                        ORDER BY start_time DESC
                        LIMIT 1;
                    """)
                    row = cur.fetchone()
                    if row:
                        return row[0], row[1]
        except Exception as e:
            print(f"Ошибка получения активной сессии: {e}")
        finally:
            try:
                conn.close()
            except Exception:
                pass
        return None, None

    def _read_file_content(self, path):
        """Читает файл и возвращает JSON-объект или текст в виде JSON-структуры."""
        if not path or not os.path.exists(path):
            return None
        try:
            with open(path, 'r', encoding='utf-8') as f:
                raw = f.read()
            try:
                return json.loads(raw)
            except json.JSONDecodeError:
                # не JSON: сохраняем как JSON-объект с текстом
                return {"text": raw}
        except Exception as e:
            print(f"Ошибка чтения файла {path}: {e}")
            return None

    def _store_session_content(self, session_id, content):
        """Сохраняет content в sessions.file_content (JSONB) и обновляет customer_name и tz_text из первого элемента списка."""
        if not session_id or content is None:
            return
        try:
            conn = get_db_connection()
            with conn:
                with conn.cursor() as cur:
                    customer_name = None
                    tz_text = None

                    # Проверяем, что content - список с элементами-словами
                    if isinstance(content, list) and len(content) > 0 and isinstance(content[0], dict):
                        first_entry = content[0]
                        customer_name = first_entry.get("Имя Заказчика")
                        tz_text = first_entry.get("Номер ТЗ")

                        if customer_name is not None or tz_text is not None:
                            cur.execute(
                                """
                                UPDATE sessions
                                SET customer_name = %s, tz_text = %s
                                WHERE session_id = %s;
                                """,
                                (customer_name, tz_text, session_id)
                            )

                    # Сохраняем в file_content как JSONB
                    cur.execute(
                        "UPDATE sessions SET file_content = %s WHERE session_id = %s;",
                        (extras.Json(content), session_id)
                    )
        except Exception as e:
            print(f"Ошибка сохранения содержимого файла для сессии {session_id}: {e}")
        finally:
            try:
                if conn:
                    conn.close()
            except Exception:
                pass

    def _active_session_content_updater(self, poll_interval=1.0):
        last_session_id = None
        last_path = None
        last_mtime = None
        last_size = None

        while not self._content_updater_stop.is_set():
            session_id, file_path = self._get_active_session_file()
            if session_id and file_path:
                try:
                    current_mtime = os.path.getmtime(file_path)
                    current_size = os.path.getsize(file_path)
                except OSError:
                    current_mtime = None
                    current_size = None

                if (session_id != last_session_id) or (file_path != last_path) or \
                        (last_mtime != current_mtime) or (last_size != current_size):
                    content = self._read_file_content(file_path)
                    if content is not None:
                        self._store_session_content(session_id, content)
                    self.content_updated.emit()
                    last_session_id = session_id
                    last_path = file_path
                    last_mtime = current_mtime
                    last_size = current_size

            time.sleep(poll_interval)

    def on_close(self):
        # Остановить существующие потоки
        self.stop_monitoring()
        self.stop_event.set()

        # Остановить динамическое заполнение содержимого активной сессии
        if hasattr(self, '_content_updater_stop'):
            self._content_updater_stop.set()
        if hasattr(self, '_content_updater_thread') and self._content_updater_thread.is_alive():
            self._content_updater_thread.join(timeout=1)

        # Остановка копирования и закрытие окна
        self._copy_stop_event.set()
        if self._copy_thread.is_alive():
            self._copy_thread.join(timeout=1)
        self.close()

    # При необходимости переопределите closeEvent аналогично
    def closeEvent(self, event):
        self.on_close()
        event.accept()

    # -----------------action для общего файла ----------------
    def clear_common_file_action(self):
        """Обработчик кнопки очистки общего файла."""
        clear_common_file()
        QMessageBox.information(self, "Готово", "Общий JSON очищен.")


    # ---------------------------- Мониторинг новых записей ----------------------------
    #
    # def start_monitoring(self):
    #     self._stop_monitor = threading.Event()
    #     self.monitoring_thread = threading.Thread(target=self._monitor_new_entries, daemon=True)
    #     self.monitoring_thread.start()
    #
    # def _monitor_new_entries(self):
    #     print('Starting new monitoring thread')
    #     while not self._stop_monitor.is_set():
    #         if os.path.exists(self.json_file_path):
    #             try:
    #                 with open(self.json_file_path, 'r', encoding='utf-8') as f:
    #                     data = json.load(f)
    #                 new_entries = data[self.last_read_index:]
    #                 for entry in new_entries:
    #                     time_str = entry['time']
    #                     dt = datetime.strptime(time_str, '%Y-%m-%dT%H:%M:%S.%f')
    #                     readable_time = dt.strftime('%Y-%m-%d %H:%M:%S')
    #                     value_list = entry['value']
    #                     second_value = value_list[1] if len(value_list) > 1 else "Нет второго значения"
    #                     therd_value = value_list[0] if len(value_list) > 0 else "Нет первого значения"
    #                     four_value = value_list[2] if len(value_list) > 2 else "<Нет третьего значения"
    #                     print(f"Время события: {readable_time} | Второе значение value: {second_value} | Первое значение value: {therd_value} | Третье значение value: {four_value}")
    #                 self.last_read_index += len(new_entries)
    #             except json.JSONDecodeError:
    #                 print(f'Ошибка декодировки JSON файла: {self.json_file_path}')
    #             except (KeyError, IndexError) as e:
    #                 print(f"Ошибка при обработке данных: {e}")
    #         time.sleep(1)
    #
    # def stop_monitoring(self):
    #     if hasattr(self, '_stop_monitor'):
    #         self._stop_monitor.set()

def insert_random_value(value, value2):
    conn = get_db_connection()
    if conn:
        try:
            with conn:
                cursor = conn.cursor()
                cursor.execute(
                    "INSERT INTO data_points2 (time, value, value2) VALUES (%s, %s, %s)",
                    (datetime.now(), value, value2)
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
            cursor.execute("SELECT time, value, value2 FROM data_points2 ORDER BY time")
            data = cursor.fetchall()
            cursor.close()
            return data
        except Exception as e:
            print(f"Ошибка получения данных: {e}")
            return []
        finally:
            conn.close()
    return []


saved_param_json = os.path.join(BASE_PATH, 'saved_params.json')
ACTIVE_PROFILE_FILE = os.path.join(BASE_PATH, 'active_profile.json')

class Application:
    def __init__(self, root):
        self.root = root
        self.root.title("Информация об испытаниях")
        width = 1000
        height = 400
        self.root.update_idletasks()
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        x = (screen_width - width) // 2
        y = (screen_height - height) // 2
        self.root.geometry(f"{width}x{height}+{x}+{y}")

        # Загрузка сохранённых данных
        self.saved_params_file = 'C:\\Users\\wwwde\\PyCharmMiscProject\\.venv\\sessions_data\\saved_params.json'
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
        # self.mode = 'auto' if self.saved_profiles else 'manual'

        # Виджеты для выбора профиля (новый элемент)
        # Эти атрибуты будут использоваться в методах
        self.profile_combobox = None
        self.btn_load_profile = None
        self.lbl_profile_hint = None
        self.btn_create_new_profile = None

        self.create_profile_selection()

        # Запускаем
        # if self.mode == 'auto' and self.saved_profiles:
        #     # Используем последний профиль
        #     self.data = self.saved_profiles[-1]
        #     self.create_step1(auto=True)
        # else:
        #     self.create_profile_selection()

    def create_profile_selection(self):
        self.clear_frame()
        ttk.Label(self.frame, text="Выберите профиль или создайте новый").pack(pady=10)

        if self.saved_profiles:
            # Формируем подписи для профилей по вашему формату
            def build_label(profile):
                customer = profile.get("Имя Заказчика") or profile.get("Имя заказчика") or ""
                tz = profile.get("Номер ТЗ") or profile.get("Номер TZ") or ""
                return f"Заказчик: {customer}, ТЗ: {tz}"

            labels = [build_label(p) for p in self.saved_profiles]

            # Расчёт ширины Combobox по самой длинной подписи
            max_len = max((len(l) for l in labels), default=0)
            width_chars = max(min(max_len + 2, 120), 20)  # не менее 20 символов, не более 120

            self.profile_combobox = ttk.Combobox(
                self.frame,
                state='readonly',
                values=labels,
                width=width_chars
            )
            self.profile_combobox.current(0)
            self.profile_combobox.pack(pady=5)

            self.btn_load_profile = ttk.Button(
                self.frame,
                text="Загрузить профиль",
                command=self.load_profile_from_selection
            )
            self.btn_load_profile.pack(pady=5, padx=5)
        else:
            ttk.Label(self.frame, text="Нет сохранённых профилей").pack(pady=5, padx=5)

        ttk.Button(self.frame, text="Создать новый профиль", command=self.create_new_profile).pack(pady=5, padx=5)

    def load_profile_from_selection(self):
        if not self.saved_profiles:
            return
        index = self.profile_combobox.current()
        if index < 0:
            return
        profile = self.saved_profiles[index]
        self.load_profile(profile)

    def create_new_profile(self):
        self.data = {}
        self.create_step1()

    def load_profile(self, profile):
        self.data = profile
        # Сохраняем активный профиль
        # with open(ACTIVE_PROFILE_FILE, 'w', encoding='utf-8') as f:
        #     json.dump(self.data, f, ensure_ascii=False, indent=4)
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
        #self.create_word_document()

        # Сохраняем активный профиль
        with open(ACTIVE_PROFILE_FILE, 'w', encoding='utf-8') as f:
            json.dump(self.data, f, ensure_ascii=False, indent=4)

        messagebox.showinfo("Готово", "Информация заполнена и сохранена.")
        self.root.quit()
        self.root.withdraw()

    def create_word_document(self):
        doc = Document()
        # Текущая дата и время
        current_datetime = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        doc.add_heading("Информация об испытаниях", level=1)
        # Добавляем дату и время
        doc.add_paragraph(f"Дата создания: {current_datetime}")
        # Заполняем остальную информацию
        for key, value in self.data.items():
            doc.add_paragraph(f"{key}: {value}")
        # Название файла по имени заказчика
        filename = f"{self.data.get('Имя Заказчика', 'Заказчик')}.docx"
        filename = "".join(c for c in filename if c.isalnum() or c in (' ', '.', '_')).rstrip()
        doc.save(filename)



# Класс для потока генерации чисел
class NumberGeneratorThread(QThread):
    new_number = pyqtSignal(int, int)  # индекс окна, число
    def __init__(self, index):
        super().__init__()
        self.index = index
        self.running = True

    def run(self):
        while self.running:
            num = random.randint(0, 10000)
            self.new_number.emit(self.index, num)
            time.sleep(random.uniform(0.5, 2))

    def stop(self):
        self.running = False

# --- Поток генерации данных ---

class InsertRandomDataThread(QThread):
    def __init__(self):
        super().__init__()
        self._stop_event = threading.Event()

    def run(self):
        while not self._stop_event.is_set():
            num1 = client1.read_holding_registers(address=4127, count=1, device_id=5)
            num2 = client1.read_holding_registers(address=5209, count=1, device_id=5)
            num_res1 = num1.registers[0]
            num_res2 = num2.registers[0]
            value = round(num_res1, 1)
            value2 = round(num_res2, 1)
            # value = random.randint(0, 10000)
            # value2 = random.randint(0, 10000)
            insert_random_value(value, value2)
            self.msleep(1000)
            client1.close()

    def stop(self):
        self._stop_event.set()


class NumbersWindow(QWidget):
    closed = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.connection_active = True
        self.setWindowTitle("Настройка параметров ООО НПП АГРЕГАТ")
        self.setFixedSize(1500, 650)  # фиксированный размер окна
        self.labels = []
        self.threads = []

        self.standard_style = "border: 2px solid black; font-size: 40px; font-family: Arial; background-color: none;"
        self.active_style = "border: 2px solid black; font-size: 40px; font-family: Arial; background-color: green;"
        self.inactive_style = "border: 2px solid black; font-size: 40px; font-family: Arial; background-color: red;"

        self.pressure_labels = [
            "D31",
            "D1111",
            "4316",
            "D1113"
        ]


        self.init_ui()
        # Таймер для опроса
        self.poll_timer = QTimer()
        self.poll_timer.timeout.connect(self.poll_modbus)
        self.poll_timer.start(1000)  # каждые 1 секунда

        # Начальное выделение первого числа
        self.update_number(0, 0)

        #self.start_threads()


    def set_active_number(self, index):
        for i, label in enumerate(self.labels):
            if i == index:
                label.setStyleSheet(self.active_style)
            else:
                label.setStyleSheet(self.standard_style)

    def init_ui(self):
        main_layout = QVBoxLayout()

        # Верхний layout с кнопкой
        top_layout = QHBoxLayout()
        self.btn_close = QPushButton("Закрыть")
        self.btn_close.setFixedSize(60, 50)
        self.btn_close.setStyleSheet("background-color: red; color: white; font-weight: bold;")
        self.btn_close.clicked.connect(self.close_and_notify)
        top_layout.addStretch()
        top_layout.addWidget(self.btn_close)

        main_layout.addLayout(top_layout)

        # Размещение чисел по сетке
        grid_layout = QGridLayout()

        # Предположим, что у вас 4 блока (по 2 в ряд и 2 по столбцам)
        for i in range(4):
            row = i // 2  # 0 или 1
            col = i % 2  # 0 или 1

            v_layout = QVBoxLayout()  # Навесной layout для каждого блока

            label_title = QLabel(self.pressure_labels[i])
            label_title.setFixedSize(350, 50)
            label_title.setAlignment(Qt.AlignCenter)
            label_title.setStyleSheet("font-size: 24px; font-weight: bold;")
            label_title.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)

            label_value = QLabel("0")
            label_value.setMinimumSize(350, 160)
            # label_value.setFixedSize(350, 160)
            label_value.setAlignment(Qt.AlignCenter)
            label_value.setStyleSheet("border: 2px solid black; font-size: 100px; font-family: Arial;")
            label_value.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)

            v_layout.addWidget(label_title)
            v_layout.addWidget(label_value)

            # Добавляем layout в сетку
            container_widget = QWidget()
            container_widget.setLayout(v_layout)

            # Распределяем по сетке
            grid_layout.addWidget(container_widget, row, col)

            self.labels.append(label_value)

        # Устанавливаем растяжки для равномерного заполнения
        main_layout.addStretch()
        main_layout.addLayout(grid_layout)
        main_layout.addStretch()

        self.setLayout(main_layout)

    def start_threads(self):
        # Запуск потоков
        for i in range(0, 4):
            thread = NumberGeneratorThread(i)
            thread.new_number.connect(self.update_number)
            self.threads.append(thread)
            thread.start()

    def update_number(self, index, value):
        # Обновление значения в QLabel
        label = self.labels[index]
        label.setText(str(value))
        if index < 4:
            # Активный
            label.setStyleSheet(self.active_style)
            # выделяем только активный
            for i in range(4):
                if i != index:
                    self.labels[i].setStyleSheet(self.inactive_style)
        else:
            # остальные постоянные красные
            label.setStyleSheet(self.inactive_style)

    def poll_modbus(self):
        addresses = [4127, 5207, 4316, 5209]
        for i, addr in enumerate(addresses):
            try:
                result = client1.read_holding_registers(addr, count=1, device_id=5)
                result1 = result.registers[0]
                if i == 0:
                    regD31 = result1
                    D1 = regD31
                    D2 = D1 - 800
                    regD542 = 1000  # 100 kg max
                    D3 = regD542 * 1000
                    D4 = D3 / 3200
                    D5 = D2 * D4
                    D6 = D5 / 1000
                    value = round(round(D6) / 10 + 0.2)
                if i == 1:
                    regD1111 = result1
                    D1 = regD1111
                    D2 = D1 - 200
                    regD538 = 600  # 60 kg max
                    D3 = regD538 * 1000
                    D4 = D3 / 800
                    D5 = D2 * D4
                    D6 = D5 / 1000
                    value = round(round(D6) / 10 + 0.2)
                if i == 3:
                    regD1113 = result1
                    D1 = regD1113
                    D2 = D1 - 800
                    regD542 = 600  # 60 kg max
                    D3 = regD542 * 1000
                    D4 = D3 / 3200
                    D5 = D2 * D4
                    D6 = D5 / 1000
                    value = round(round(D6) / 10 + 0.2)
            except:
                value = 0
            # Обновление значения и выделение активного
        self.update_number(i, value)


    def close_and_notify(self, event):
        # Перед закрытием эмитируем сигнал
        global client1
        self.closed.emit()
        self.connection_active = False
        if hasattr(self, 'client1') and client1:
            client1.close()
            client1 = None
        # Остановим потоки и вызовем родительский обработчик
        for thread in getattr(self, 'threads', []):
            thread.stop()
        for thread in getattr(self, 'threads', []):
            thread.wait()
        super().close()


    def closeEvent(self, event):
        global client1
        self.closed.emit()
        if hasattr(self, 'client1') and client1:
            client1.close()
            client1 = None
        # Остановим потоки и вызовем родительский обработчик
        for thread in getattr(self, 'threads', []):
            thread.stop()
        for thread in getattr(self, 'threads', []):
            thread.wait()
        super().close()
        event.accept()


# --- Главное окно ---

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Программа анализа данных и визуализации")
        self.resize(1000, 700)
        self.debug_mode = False
        init_db()
        self.imported_time = []
        self.imported_value = []

        self.numbers_window = None  # переменная для окна
        self.numbers_window2 = None
        self.current_session_id = None
        self.btn_manager = None
        self.data_file_path = 'common.json'
        self.session_manager = SessionManagerController()
        self.session_active = False
        self.widget = QWidget()
        self.layout = QVBoxLayout()

        self.time_label = QLabel("Текущее время: --:--:--")
        self.layout.addWidget(self.time_label)

        # Графики
        self.top_plot = pg.PlotWidget(title="График данных")
        self.bottom_plot = pg.PlotWidget(title="Обзор данных и визуализация")
        self.top_plot.setTitle('<span style="color: green;">График данных</span>')
        self.bottom_plot.setTitle(
            'Обзор <span style="color: blue;">данных</span> и <span style="color: red;">визуализации</span>'
        )
        self.top_plot.setBackground((230, 230, 230))
        self.bottom_plot.setBackground((230, 230, 230))
        self.layout.addWidget(self.top_plot)
        self.layout.addWidget(self.bottom_plot)


        menubar = self.menuBar()
        file_menu = menubar.addMenu("File")

        self.action_clear_table = QAction("Очистить таблицу базы данных")
        file_menu.addAction(self.action_clear_table)
        self.action_clear_table.triggered.connect(self.clear_data_points2_table)

        self.action_open_numbers = QAction("Открыть числа")
        file_menu.addAction(self.action_open_numbers)
        self.action_open_numbers.triggered.connect(self.open_numbers_window)

        self.action_open_session = QAction("Открыть список сессий")
        file_menu.addAction(self.action_open_session)
        self.action_open_session.triggered.connect(self.open_session_window)

        self.action_naladki = QAction("Режим наладки")
        file_menu.addAction(self.action_naladki)
        self.action_naladki.triggered.connect(self.toggle_debug_mode)

        self.action_start_stop = QAction("Start/Stop Вставки данных")
        file_menu.addAction(self.action_start_stop)
        self.action_start_stop.triggered.connect(self.toggle_insertion)

        self.action_export_graph = QAction("Экспорт графика в Word")
        file_menu.addAction(self.action_export_graph)
        self.action_export_graph.triggered.connect(self.export_graph_to_word)

        self.action_export_excel = QAction("Экспорт данных в Excel")
        file_menu.addAction(self.action_export_excel)
        self.action_export_excel.triggered.connect(self.export_data_to_excel)

        self.action_import_excel = QAction("Импортировать из Excel")
        file_menu.addAction(self.action_import_excel)
        self.action_import_excel.triggered.connect(self.import_data_from_excel)

        self.action_exit = QAction("Выход")
        file_menu.addAction(self.action_exit)
        self.action_exit.triggered.connect(self.close)


        self.btn_clear_table = QPushButton("Очистить таблицу базы данных")
        self.layout.insertWidget(0, self.btn_clear_table)  # вставляем в верхнюю часть макета

        # Кнопки управления
        self.btn_open_numbers = QPushButton("Открыть числа")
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



        pg.setConfigOptions(antialias=True)

        # 2. Для хранения состояния видимости линии
        self.layout.insertWidget(1, self.btn_open_numbers)  # разместите там, где удобно
        self.btn_open_numbers.clicked.connect(self.open_numbers_window)
        self.btn_toggle_line = QPushButton("Скрыть линию", self)
        self.layout.insertWidget(2, self.btn_toggle_line)
        self.btn_toggle_line.clicked.connect(self.toggle_bottom_line)
        self.open_manager_btn = QPushButton("Открыть менеджер кнопок", self)
        self.layout.insertWidget(3, self.open_manager_btn)
        self.open_manager_btn.clicked.connect(self.show_button_manager)
        self.bottom_line_visible = True
        self.layout.addWidget(self.btn_start_stop)
        self.layout.addWidget(self.btn_export_graph)
        self.layout.addWidget(self.btn_export_excel)
        self.layout.addWidget(self.btn_exit)

        self.setup_graph(self.top_plot)
        self.setup_graph(self.bottom_plot)
        self.setup_lines_and_styles()

        # Для очистки графиков

        self.widget.setLayout(self.layout)
        self.setCentralWidget(self.widget)

        # Связи
        self.btn_start_stop.clicked.connect(self.toggle_insertion)
        self.btn_export_graph.clicked.connect(self.export_graph_to_word)
        self.btn_export_excel.clicked.connect(self.export_data_to_excel)
        self.btn_exit.clicked.connect(self.close)
        self.btn_clear_table.clicked.connect(self.clear_data_points2_table)


        # Поток вставки данных
        self.insert_thread = None

        # Таймер для обновления UI
        self.timer = QTimer()
        self.timer.timeout.connect(self.update_ui)
        self.timer.start(1000)

        #self.update_ui()


    def setup_graph(self, graph):
        """Настраиваем шрифты и подписи осей один раз при инициализации."""
        font = QFont()
        font.setPointSize(16)
        font.setBold(True)

        # Настройка боковой оси (Y)
        axis_y = graph.getAxis('left')
        axis_y.setLabel('Значение', font=font, color='black')
        axis_y.setTickFont(font)

        # Настройка нижней оси (X)
        axis_x = graph.getAxis('bottom')
        axis_x.setLabel('Время', font=font, color='black')
        axis_x.setTickFont(font)

    def start_new_session(self, duration_minutes=6):
        session_id, file_path = create_session(duration_minutes)
        self.current_session_id = session_id
        self.data_file_path = file_path
        print(f"Новая сессия: {session_id}, файл: {file_path}")

        # Инициализация менеджера
        if self.session_manager is None:
            self.session_manager = SessionManagerApp()
        self.session_manager.start_session()
        self.session_active = True
        self.btn_start_stop.setText("Остановить вставку")

    def load_current_session_data(self):
        if self.current_session_id and self.data_file_path:
            times, val1, val2 = get_session_data(self.current_session_id, self.data_file_path)
            return times, val1, val2
        else:
            return [], [], []

    def clear_top_graph(self):
        self.top_line.setData([], [])

    def clear_bottom_graph(self):
        self.bottom_line1.setData([], [])
        self.bottom_line2.setData([], [])

    def show_button_manager(self):
        if self.btn_manager is None:
            self.btn_manager = ButtonManager(self)
            self.btn_manager.closed.connect(self.on_button_manager_closed)
        self.btn_manager.show()

    def on_button_manager_closed(self):
        self.btn_manager = None

    def toggle_bottom_line(self):
        """Переключение видимости линии на bottom_plot и смена текста кнопки."""
        line = getattr(self, 'bottom_line1', None)
        if line:
            self.bottom_line_visible = not self.bottom_line_visible
            line.setVisible(self.bottom_line_visible)
            # Можно также изменить цвет, если нужно выделение цветом
            if self.bottom_line_visible:
                line.setPen(pg.mkPen(color='r', width=4))  # вернуть синий цвет
                self.btn_toggle_line.setText("Скрыть линию")
            else:
                line.setPen(None)  # скрыть линию (или установить прозрачной)
                self.btn_toggle_line.setText("Показать линию")


    def open_numbers_window(self):
        if self.numbers_window is None or not self.numbers_window.isVisible():
            self.block_insertion()
            self.numbers_window = NumbersWindow()
            # Подключение сигнала закрытия
            self.numbers_window.closed.connect(self.restore_after_numbers_window)
            self.numbers_window.show()


    def open_session_window(self):
        if self.numbers_window2 is None or not self.numbers_window2.isVisible():
            # self.block_insertion()
            self.numbers_window2 = SessionManagerApp()
            self.numbers_window2.closed.connect(self.restore_after_numbers_window)
            self.numbers_window2.show()


    def restore_after_numbers_window(self):
        # Восстанавливаем интерфейс и вставки
        self.unblock_insertion()

    def on_numbers_window_closed(self):
        # Разблокируем интерфейс и вставку
        self.unblock_insertion()

    def block_insertion(self):
        """Останавливает поток вставки, если он запущен, и блокирует интерфейс."""
        if hasattr(self, 'insert_thread') and self.insert_thread and self.insert_thread.isRunning():
            self.insert_thread.stop()
            self.insert_thread.wait()
            self.insert_thread = None
            self.btn_start_stop.setText("Start/Stop Вставки данных")
        self.setEnabled(False)  # блокируем весь интерфейс

    def unblock_insertion(self):
        """Разблокирует интерфейс и запускает вставку, если она должна быть активна."""
        self.setEnabled(True)
        # По желанию, можно автоматически запускать вставку:
        # self.toggle_insertion()

    def clear_both_graph(self):
        self.top_plot.clear()
        self.bottom_plot.clear()
        self.top_plot.setBackground('w')
        self.bottom_plot.setBackground('w')

    def toggle_insertion(self):
        if self.session_active:
            # Остановить
            self.session_manager.stop_session()
            self.session_active = False
            self.btn_start_stop.setText("Start/Stop Вставки")
        else:
            # Запустить
            self.session_manager.start_session()
            self.session_active = True
            self.btn_start_stop.setText("Остановить вставку")

    def toggle_debug_mode(self):
        self.debug_mode = not self.debug_mode
        mode_text = "Режим наладки" if self.debug_mode else "Обычный режим"
        self.pushButton_naladki.setText(mode_text)
        print(f"Текущий режим: {mode_text}")

        # Обновление графиков в режиме наладке
        self.clear_top_graph()
        self.clear_bottom_graph()
        if hasattr(self, 'imported_time') and hasattr(self, 'imported_value') and hasattr(self, 'imported_value2'):
            self.plot_data(self.imported_time, self.imported_value, self.top_plot)
            self.plot_data(self.imported_time, self.imported_value, self.bottom_plot)

    def clear_data_points2_table(self):
        import psycopg2  # убедитесь, что импорт есть
        try:
            conn = psycopg2.connect(
                user='postgres',
                password='postgres',
                host='localhost',
                port='5432',
                database='mydb'
            )
            cursor = conn.cursor()
            cursor.execute('TRUNCATE TABLE ONLY data_points2 RESTART IDENTITY')
            conn.commit()
            cursor.close()
            conn.close()
            print("Таблица data_points2 очищена.")
            self.top_line.setData([], [])
            self.bottom_line1.setData([], [])
            self.bottom_line2.setData([], [])
        except Exception as e:
            print(f"Ошибка при очистке таблицы: {e}")


    def setup_lines_and_styles(self):
        """
        Создаем линии, которые позже будем обновлять.
        """
        self.top_line = self.top_plot.plot([], [], pen=pg.mkPen(color='b', width=4))
        self.bottom_line1 = self.bottom_plot.plot([], [], pen=pg.mkPen(color='r', width=4))
        self.bottom_line2 = self.bottom_plot.plot([], [], pen=pg.mkPen(color='b', width=4))
        self.bottom_line3 = self.bottom_plot.plot([], [], pen=pg.mkPen(color='y', width=4))

    def plot_data(self, times, values, graph):
        """
        Обновляет линию Graph, которая уже создана в setup_lines_and_styles().
        """
        try:
            if hasattr(graph, 'setData'):
                if len(times) > 0 and len(values) > 0:
                    x = np.array(times)
                    y = np.array(values)
                    graph.setData(x, y)
                else:
                    # Очистка линии (убираем линию)
                    graph.setData([], [])
            else:
                print("Переданный объект графика не имеет метода setData")
        except Exception as e:
            print(f"Ошибка при отображении данных: {e}")

    def plot_bottom_data(self, times, val1, val2, val3):
        """
        Обновляем существующие линии на нижнем графике.
        """
        try:
            if hasattr(self, 'bottom_line1'):
                self.bottom_line1.setData(times, val1)
            if hasattr(self, 'bottom_line2'):
                self.bottom_line2.setData(times, val2)
            if hasattr(self, 'bottom_line3'):
                self.bottom_line3.setData(times, val3)
        except Exception as e:
            print(f"Ошибка при отображении нижних линий: {e}")

    def update_ui(self):
        common_path = os.path.join(BASE_PATH, 'common.json')

        # Читаем данные из общего файла безопасно (с замком)
        data = []
        try:
            with _COMMON_WRITE_LOCK:
                with open(common_path, 'r', encoding='utf-8') as f:
                    data = json.load(f)
        except (FileNotFoundError, json.JSONDecodeError):
            data = []

        # Преобразование в нужные списки (собираем пары (time, v1, v2, v3))
        items = []
        for entry in data:
            time_str = entry.get('time')
            if not time_str:
                continue
            try:
                t = datetime.fromisoformat(time_str).timestamp()
            except ValueError:
                continue

            v = entry.get('value', [0, 0, 0])
            if isinstance(v, list) and len(v) >= 3:
                a, b, c = v[0], v[1], v[2]
            else:
                a, b, c = 0, 0, 0
            items.append((t, a, b, c))

        # Сортировка по времени
        items.sort(key=lambda x: x[0])

        times = [it[0] for it in items]
        val1 = [it[1] for it in items]
        val2 = [it[2] for it in items]
        val3 = [it[3] for it in items]

        # Сохраняем в объекте для возможного использования где-то ещё
        self.times = times
        self.val1 = val1
        self.val2 = val2
        self.val3 = val3

        # Обновление графиков
        # Верхний график: последние 100 точек
        data_top_slice = slice(-100, None)
        times_top = np.array(times)[data_top_slice] if times else np.array([])
        values_top = np.array(val1)[data_top_slice] if val1 else np.array([])

        if hasattr(self, 'top_line'):
            self.plot_data(times_top, values_top, self.top_line)

        # Нижний график: все данные
        if hasattr(self, 'bottom_line1') and hasattr(self, 'bottom_line2') and hasattr(self, 'bottom_line3'):
            self.plot_bottom_data(times, val1, val2, val3)

                # Обновление подписи осей и осей-тикеров
        def timestamp_to_str(ts):
            try:
                return datetime.fromtimestamp(ts).strftime("%H:%M:%S")
            except Exception:
                return str(ts)

        axis_bottom = self.bottom_plot.getPlotItem().getAxis('bottom')
        axis_top = self.top_plot.getPlotItem().getAxis('bottom')

        def make_ticks_from(ts_array):
            if len(ts_array) <= 1:
                return []
            step = max(1, len(ts_array) // 10)
            tick_times = ts_array[::step]
            tick_labels = [timestamp_to_str(ts) for ts in tick_times]
            return list(zip(tick_times, tick_labels))

        bottom_ticks = make_ticks_from(np.array(times))
        top_ticks = make_ticks_from(np.array(times_top))

        axis_bottom.setTicks([bottom_ticks])
        axis_top.setTicks([top_ticks])

        self.top_plot.setLabel('left', 'Значения')
        self.top_plot.setLabel('bottom', 'Время')
        self.bottom_plot.setLabel('left', 'Значения')
        self.bottom_plot.setLabel('bottom', 'Время')

    def export_graph_to_word(self):
        try:
            with open('saved_params.json', 'r', encoding='utf-8') as f:
                profiles = json.load(f)  # предполагается, что файл содержит список словарей
        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Не удалось загрузить saved_params.json: {e}")
            return

        filename, _ = QFileDialog.getSaveFileName(self, "Сохранить файл Word", "", "Word Files (*.docx)")
        if not filename:
            return
        try:
            last_profile = profiles[-1]

            # Захватываем изображение графика
            pixmap = self.bottom_plot.grab()

            # Создаем QBuffer для получения байтов
            buffer = QBuffer()
            buffer.open(QBuffer.ReadWrite)
            pixmap.save(buffer, 'PNG')
            byte_array = buffer.data()

            # Временный файл для вставки
            import os
            with tempfile.NamedTemporaryFile(delete=False, suffix='.png') as tmp_file:
                tmp_path = tmp_file.name
                # Записываем изображение во временный файл
                tmp_file.write(byte_array)

            # Создаем документ Word
            doc = Document()

            current_datetime = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            doc.add_heading("График и профили", level=1)
            doc.add_paragraph(f"Дата: {current_datetime}")

            # --- Вставляем таблицу профилей ---
            if isinstance(last_profile, dict):
                headers = list(last_profile.keys())
                values = list(last_profile.values())

                table = doc.add_table(rows=1, cols=len(headers))
                hdr_cells = table.rows[0].cells
                for i, header in enumerate(headers):
                    hdr_cells[i].text = header

                row_cells = table.add_row().cells
                for i, value in enumerate(values):
                    row_cells[i].text = str(value)
            else:
                # Если профиль не словарь, вставляем как текст
                doc.add_paragraph("Последний профиль не содержит данных.")

            # Получаем размеры изображения через PIL
            from PIL import Image
            with Image.open(tmp_path) as img:
                img_width, img_height = img.size  # в пикселях

            # Размеры страницы A4 в пунктах (1 дюйм = 72 пункта)
            page_width_pt = 595
            page_height_pt = 842
            margin_pt = 72  # 1 дюйм

            max_width_pt = page_width_pt - 2 * margin_pt
            max_height_pt = page_height_pt - 2 * margin_pt

            # Рассчитываем масштаб
            img_aspect = img_width / img_height
            page_aspect = max_width_pt / max_height_pt

            if img_width > max_width_pt or img_height > max_height_pt:
                if img_aspect > page_aspect:
                    scale_ratio = max_width_pt / img_width
                else:
                    scale_ratio = max_height_pt / img_height
            else:
                scale_ratio = 1

            # Рассчитываем размеры в пунктах
            display_width_pt = int(img_width * scale_ratio)
            display_height_pt = int(img_height * scale_ratio)

            # Обратите внимание: в add_picture лучше передавать параметры в единицах,
            # поддерживаемых `python-docx` (Points, Inches и т.д.)
            # Тут используют Inches, так как ширина/высота в пунктах, а 1 дюйм=72 пункта
            from docx.shared import Inches, Pt

            # Переводим в Inches
            def pts_to_inches(pt):
                return pt / 72

            width_in = pts_to_inches(display_width_pt)
            height_in = pts_to_inches(display_height_pt)

            # Вставляем изображение
            doc.add_picture(tmp_path, width=Inches(width_in), height=Inches(height_in))

            from PyQt5.QtWidgets import QInputDialog

            user_text, ok = QInputDialog.getMultiLineText(self, "Введите Комментарий",
                                                          "Введите комментарий для вставки в документ:")
            if ok and user_text.strip():
                doc.add_heading("Комментарий от испытывающего", level=2)
                doc.add_paragraph(user_text)

            # Сохраняем документ
            doc.save(filename)

            # Удаляем временный файл
            os.remove(tmp_path)

            QMessageBox.information(self, "Успех", "График успешно экспортирован в Word.")

        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Произошла ошибка при экспорте: {e}")

    def export_data_to_excel(self):
        """
        Экспорт данных в Excel (текущие все)
        """
        try:
            filename, _ = QFileDialog.getSaveFileName(self, "Сохранить данные в Excel", "", "Excel Files (*.xlsx)")
            if filename:
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "Данные"
                ws.append(["Время", "Значение 1", "Значение 2"])

                data = get_all_values()  # Эта функция для получения всех значений из базы данных postgreSQL
                for row in data:
                    ws.append([row[0].strftime("%Y-%m-%d %H:%M:%S"), row[1], row[2]])

                wb.save(filename)
                QMessageBox.information(self, "Успех", "Данные успешно экспортированы в Excel.")
        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Ошибка при экспорте: {e}")

    def import_data_from_excel(self):
        filename, _ = QFileDialog.getOpenFileName(
            self, "Выберите Excel-файл для импорта", "", "Excel Files (*.xlsx *.xls)"
        )
        if not filename:
            return

        try:
            # Открытие Excel файла
            wb = load_workbook(filename)
            sheet = wb.active

            parsed_times = []
            parsed_values = []
            parsed_values2 = []

            # Парсинг данных из Excel
            for row in sheet.iter_rows(min_row=3, values_only=True):
                time_cell, value_cell, value2_cell = row

                # Обработка времени
                if isinstance(time_cell, datetime):
                    dt = time_cell
                elif isinstance(time_cell, str):
                    try:
                        dt = datetime.strptime(time_cell, "%Y-%m-%d %H:%M:%S")
                    except ValueError:
                        continue  # пропускаем строки с некорректным форматом времени
                else:
                    continue  # пропускаем, если формат не распознан

                # Обработка значения
                try:
                    value = float(value_cell)
                    value2 = value2_cell
                except (TypeError, ValueError):
                    continue  # пропускаем некорректные значения

                parsed_times.append(dt)
                parsed_values.append(value)
                parsed_values2.append(value2)

            times_unix = []
            for dt in parsed_times:
                if isinstance(dt, datetime):
                    times_unix.append(dt.timestamp())
                else:
                    print(f"Неизвестный тип: {type(dt)}, значение: {dt}")

            # Конвертация времени в float (timestamp) для графика
            times_unix = [dt.timestamp() for dt in parsed_times]

            # Подключение к PostgreSQL
            conn = psycopg2.connect(
                user='postgres',
                password='postgres',
                host='localhost',
                port='5432',
                database='mydb'
            )
            cursor = conn.cursor()

            # Очистка таблицы
            cursor.execute("DELETE FROM data_points2")
            conn.commit()

            # Вставка новых данных
            data_to_insert = [(dt, v, c) for dt, v, c in zip(parsed_times, parsed_values, parsed_values2)]  # сохраняем как datetime
            insert_query = "INSERT INTO data_points2 (time, value, value2) VALUES (%s, %s, %s)"
            cursor.executemany(insert_query, data_to_insert)
            conn.commit()

            # Загрузка всех данных для отображения
            cursor.execute("SELECT time, value, value2 FROM data_points2 ORDER BY time")
            rows = cursor.fetchall()

            # Преобразование времени из базы (может быть datetime или строка)
            times = []
            for row in rows:
                time_obj = row[0]
                if isinstance(time_obj, datetime):
                    times.append(time_obj.timestamp())
                elif isinstance(time_obj, str):
                    try:
                        dt = datetime.strptime(time_obj, "%Y-%m-%d %H:%M:%S")
                        times.append(dt.timestamp())
                    except:
                        continue
                else:
                    continue

            values = [row[1] for row in rows]
            values2 = [row[2] for row in rows]
            cursor.close()
            conn.close()

            # Обновление графика
            self.top_line.setData([], [])
            self.bottom_line1.setData([], [])
            self.bottom_line2.setData([], [])

            # Передача данных в графики
            self.plot_data(times, values, self.top_line)
            self.plot_bottom_data(times, values2, self.bottom_line1)

            QMessageBox.information(self, "Импорт завершен", "Данные успешно импортированы из Excel.")

        except Exception as e:
            QMessageBox.warning(self, "Ошибка импорта", f"Не удалось импортировать данные:\n{e}")

    def closeEvent(self, event):
        if self.insert_thread and self.insert_thread.isRunning():
            self.insert_thread.stop()
            self.insert_thread.wait()
        event.accept()

# --- запуск ---
if __name__ == "__main__":
    root = tk.Tk()
    app1 = Application(root)
    root.mainloop()
    app = QApplication(sys.argv)
    # master = tk.Tk()
    # app2 = SessionManagerApp(master)
    # master.mainloop()
    window = MainWindow()
    window.show()
    sys.exit(app.exec_())