import sys
import sqlite3
import hashlib
import os
from datetime import datetime
from PyQt6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                             QHBoxLayout, QLabel, QLineEdit, QPushButton, 
                             QMessageBox, QFrame, QTableWidget, QTableWidgetItem, 
                             QDialog, QFormLayout, QTextEdit, QHeaderView, QTabWidget,
                             QDateEdit, QDoubleSpinBox, QComboBox, QFileDialog, QSpinBox,
                             QGroupBox, QScrollArea)
from PyQt6.QtCore import Qt, QDate
import openpyxl
from openpyxl.styles import Font

DB_NAME = "snt_database.db"

# --- БАЗА ДАННЫХ ---
def init_db():
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    
    # Базовые таблицы
    cursor.execute('''CREATE TABLE IF NOT EXISTS Admins (
                        id INTEGER PRIMARY KEY AUTOINCREMENT, login TEXT UNIQUE,
                        password_hash TEXT, salt TEXT)''')
    
    cursor.execute('''CREATE TABLE IF NOT EXISTS Owners (
                        id INTEGER PRIMARY KEY AUTOINCREMENT, fio TEXT, inn TEXT, 
                        passport TEXT, email TEXT, phone TEXT, address TEXT, comments TEXT)''')
    
    cursor.execute('''CREATE TABLE IF NOT EXISTS Plots (
                        id INTEGER PRIMARY KEY AUTOINCREMENT, owner_id INTEGER,
                        plot_number TEXT, street TEXT, cadastral_number TEXT)''')
    
    cursor.execute('''CREATE TABLE IF NOT EXISTS Accruals (
                        id INTEGER PRIMARY KEY AUTOINCREMENT, owner_id INTEGER,
                        year INTEGER, amount REAL, description TEXT)''')
    
    cursor.execute('''CREATE TABLE IF NOT EXISTS Payments (
                        id INTEGER PRIMARY KEY AUTOINCREMENT, owner_id INTEGER,
                        pay_date TEXT, amount REAL, bank TEXT, method TEXT, comment TEXT)''')
    
    cursor.execute('''CREATE TABLE IF NOT EXISTS Ownership_History (
                        id INTEGER PRIMARY KEY AUTOINCREMENT, plot_id INTEGER,
                        old_fio TEXT, start_date TEXT, end_date TEXT)''')
                        
    # Таблица настроек (для годового взноса)
    cursor.execute('''CREATE TABLE IF NOT EXISTS Settings (
                        key TEXT PRIMARY KEY, value TEXT)''')

    # --- МИГРАЦИЯ (ДОБАВЛЕНИЕ НОВЫХ ПОЛЕЙ В OWNERS) ---
    new_columns = {
        "reg_address": "TEXT",
        "phone2": "TEXT",
        "cert_number": "TEXT"
    }
    for col, col_type in new_columns.items():
        try:
            cursor.execute(f"ALTER TABLE Owners ADD COLUMN {col} {col_type}")
        except sqlite3.OperationalError:
            pass # Колонка уже существует

    # Проверяем админа
    cursor.execute("SELECT * FROM Admins")
    if not cursor.fetchone():
        salt = os.urandom(16).hex()
        pwd_hash = hashlib.pbkdf2_hmac('sha256', "admin123".encode(), salt.encode(), 100000).hex()
        cursor.execute("INSERT INTO Admins (login, password_hash, salt) VALUES (?, ?, ?)", ("admin", pwd_hash, salt))
        
    # Задаем дефолтный годовой взнос, если его нет
    cursor.execute("SELECT * FROM Settings WHERE key = 'annual_fee'")
    if not cursor.fetchone():
        cursor.execute("INSERT INTO Settings (key, value) VALUES ('annual_fee', '5000')")
    
    # Тестовые данные при первой установке
    cursor.execute("SELECT * FROM Owners")
    if not cursor.fetchone():
        cursor.execute("INSERT INTO Owners (fio, inn, passport, email, phone, address, comments) VALUES (?, ?, ?, ?, ?, ?, ?)", ("Иванов Иван Иванович", "1234567890", "1234 567890", "ivanov@mail.ru", "+79991234567", "ул. Садовая, д. 5", "Льготник"))
        cursor.execute("INSERT INTO Plots (owner_id, plot_number, street, cadastral_number) VALUES (?, ?, ?, ?)", (1, "12", "Центральная", "77:01:0001001:123"))
        cursor.execute("INSERT INTO Accruals (owner_id, year, amount, description) VALUES (?, ?, ?, ?)", (1, 2024, 5000.0, "Ежегодный взнос 2024"))
    conn.commit()
    conn.close()

def check_login(login, password):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("SELECT password_hash, salt FROM Admins WHERE login = ?", (login,))
    row = cursor.fetchone()
    conn.close()
    if row:
        db_hash, salt = row
        input_hash = hashlib.pbkdf2_hmac('sha256', password.encode(), salt.encode(), 100000).hex()
        return input_hash == db_hash
    return False

def get_setting(key, default=""):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("SELECT value FROM Settings WHERE key = ?", (key,))
    row = cursor.fetchone()
    conn.close()
    return row[0] if row else default

def save_setting(key, value):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("INSERT OR REPLACE INTO Settings (key, value) VALUES (?, ?)", (key, value))
    conn.commit()
    conn.close()

def search_owners(query):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    sql = """SELECT o.id, o.fio, p.plot_number, p.cadastral_number 
             FROM Owners o LEFT JOIN Plots p ON o.id = p.owner_id
             WHERE o.fio LIKE ? OR o.id = ? OR p.plot_number LIKE ? OR p.cadastral_number LIKE ?"""
    search_pattern = f"%{query}%"
    cursor.execute(sql, (search_pattern, query, search_pattern, search_pattern))
    results = cursor.fetchall()
    conn.close()
    return results


# --- ДИАЛОГ НАСТРОЕК ---
class SettingsDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Настройки СНТ")
        self.setFixedSize(400, 200)
        layout = QVBoxLayout(self)
        form = QFormLayout()
        
        self.fee_input = QDoubleSpinBox()
        self.fee_input.setMaximum(9999999.99)
        self.fee_input.setSuffix(" руб.")
        self.fee_input.setValue(float(get_setting("annual_fee", "5000")))
        
        form.addRow("Годовой взнос (по умолчанию):", self.fee_input)
        
        btn_save = QPushButton("Сохранить настройки")
        btn_save.setStyleSheet("background-color: #4CAF50; color: white; padding: 10px;")
        btn_save.clicked.connect(self.save)
        
        layout.addLayout(form)
        layout.addStretch()
        layout.addWidget(btn_save)

    def save(self):
        save_setting("annual_fee", str(self.fee_input.value()))
        QMessageBox.information(self, "Успех", "Настройки сохранены!")
        self.accept()


# --- ДИАЛОГИ ВВОДА ---
class PaymentDialog(QDialog):
    def __init__(self, owner_id, parent=None):
        super().__init__(parent)
        self.owner_id = owner_id
        self.setWindowTitle("Добавить платеж")
        self.setFixedSize(400, 300)
        layout = QVBoxLayout(self)
        form = QFormLayout()
        
        self.date_edit = QDateEdit()
        self.date_edit.setDate(QDate.currentDate())
        self.date_edit.setCalendarPopup(True)
        self.amount_input = QDoubleSpinBox()
        self.amount_input.setMaximum(9999999.99)
        self.amount_input.setSuffix(" руб.")
        self.bank_input = QLineEdit()
        self.method_combo = QComboBox()
        self.method_combo.addItems(["Перевод", "Наличные", "Карта", "Квитанция"])
        self.comment_input = QLineEdit()
        
        form.addRow("Дата:", self.date_edit)
        form.addRow("Сумма:", self.amount_input)
        form.addRow("Банк:", self.bank_input)
        form.addRow("Способ:", self.method_combo)
        form.addRow("Комментарий:", self.comment_input)
        
        btn_save = QPushButton("Сохранить платеж")
        btn_save.setStyleSheet("background-color: #4CAF50; color: white; padding: 10px;")
        btn_save.clicked.connect(self.save)
        layout.addLayout(form)
        layout.addWidget(btn_save)

    def save(self):
        conn = sqlite3.connect(DB_NAME)
        cursor = conn.cursor()
        cursor.execute("""INSERT INTO Payments (owner_id, pay_date, amount, bank, method, comment) 
                          VALUES (?, ?, ?, ?, ?, ?)""", 
                       (self.owner_id, self.date_edit.date().toString("dd.MM.yyyy"), self.amount_input.value(), 
                        self.bank_input.text(), self.method_combo.currentText(), self.comment_input.text()))
        conn.commit()
        conn.close()
        self.accept()

class AccrualDialog(QDialog):
    def __init__(self, owner_id, parent=None):
        super().__init__(parent)
        self.owner_id = owner_id
        self.setWindowTitle("Добавить начисление (взнос)")
        self.setFixedSize(400, 250)
        layout = QVBoxLayout(self)
        form = QFormLayout()
        
        self.year_input = QSpinBox()
        self.year_input.setRange(2000, 2100)
        self.year_input.setValue(datetime.now().year)
        
        # Берем годовой взнос из настроек!
        default_fee = float(get_setting("annual_fee", "5000"))
        
        self.amount_input = QDoubleSpinBox()
        self.amount_input.setMaximum(9999999.99)
        self.amount_input.setSuffix(" руб.")
        self.amount_input.setValue(default_fee) # Подставляем автоматически
        
        self.desc_input = QLineEdit("Ежегодный взнос")
        
        form.addRow("Год:", self.year_input)
        form.addRow("Сумма:", self.amount_input)
        form.addRow("Описание:", self.desc_input)
        
        btn_save = QPushButton("Сохранить начисление")
        btn_save.setStyleSheet("background-color: #ff9800; color: white; padding: 10px;")
        btn_save.clicked.connect(self.save)
        layout.addLayout(form)
        layout.addWidget(btn_save)

    def save(self):
        conn = sqlite3.connect(DB_NAME)
        cursor = conn.cursor()
        cursor.execute("""INSERT INTO Accruals (owner_id, year, amount, description) 
                          VALUES (?, ?, ?, ?)""", 
                       (self.owner_id, self.year_input.value(), self.amount_input.value(), self.desc_input.text()))
        conn.commit()
        conn.close()
        self.accept()

# --- ОКНО ПРОФИЛЯ ---
class OwnerProfileWindow(QDialog):
    def __init__(self, owner_id, parent=None):
        super().__init__(parent)
        self.owner_id = owner_id
        self.setWindowTitle("Профиль собственника")
        self.resize(850, 750)
        self.current_accrued = 0.0
        self.current_paid = 0.0
        
        main_layout = QVBoxLayout(self)
        self.tabs = QTabWidget()
        
        # ВКЛАДКА 1: ОБЩАЯ ИНФОРМАЦИЯ (С прокруткой)
        self.general_tab = QWidget()
        gen_scroll = QScrollArea()
        gen_scroll.setWidgetResizable(True)
        gen_content = QWidget()
        gen_layout = QVBoxLayout(gen_content)
        
        # --- Группа: Личные данные ---
        group_personal = QGroupBox("Личные данные")
        form_personal = QFormLayout()
        self.fio_input = QLineEdit()
        self.inn_input = QLineEdit()
        self.passport_input = QLineEdit()
        self.cert_input = QLineEdit() # НОВОЕ
        form_personal.addRow("ФИО:", self.fio_input)
        form_personal.addRow("ИНН:", self.inn_input)
        form_personal.addRow("Паспорт:", self.passport_input)
        form_personal.addRow("Свидетельство о праве собств.:", self.cert_input) # НОВОЕ
        group_personal.setLayout(form_personal)
        
        # --- Группа: Контакты ---
        group_contacts = QGroupBox("Контактная информация")
        form_contacts = QFormLayout()
        self.phone_input = QLineEdit()
        self.phone2_input = QLineEdit() # НОВОЕ
        self.email_input = QLineEdit()
        form_contacts.addRow("Телефон 1:", self.phone_input)
        form_contacts.addRow("Телефон 2:", self.phone2_input) # НОВОЕ
        form_contacts.addRow("Email:", self.email_input)
        group_contacts.setLayout(form_contacts)
        
        # --- Группа: Адреса ---
        group_address = QGroupBox("Адреса")
        form_address = QFormLayout()
        self.reg_address_input = QLineEdit() # НОВОЕ
        self.postal_address_input = QLineEdit() 
        form_address.addRow("Адрес прописки:", self.reg_address_input) # НОВОЕ
        form_address.addRow("Почтовый адрес:", self.postal_address_input)
        group_address.setLayout(form_address)
        
        # --- Группа: Участок ---
        group_plot = QGroupBox("Данные участка")
        form_plot = QFormLayout()
        self.plot_number_input = QLineEdit() # НОВОЕ
        self.cadastral_input = QLineEdit() # НОВОЕ
        self.street_input = QLineEdit()
        form_plot.addRow("Номер участка:", self.plot_number_input)
        form_plot.addRow("Улица:", self.street_input)
        form_plot.addRow("Кадастровый номер:", self.cadastral_input)
        group_plot.setLayout(form_plot)
        
        # --- Группа: Дополнительно ---
        group_extra = QGroupBox("Дополнительно")
        form_extra = QFormLayout()
        self.comments_input = QTextEdit()
        self.comments_input.setFixedHeight(60)
        form_extra.addRow("Комментарий:", self.comments_input)
        group_extra.setLayout(form_extra)
        
        btn_save_info = QPushButton("Сохранить все изменения")
        btn_save_info.setStyleSheet("background-color: #2196F3; color: white; padding: 10px; font-weight: bold;")
        btn_save_info.clicked.connect(self.save_general_data)
        
        gen_layout.addWidget(group_personal)
        gen_layout.addWidget(group_contacts)
        gen_layout.addWidget(group_address)
        gen_layout.addWidget(group_plot)
        gen_layout.addWidget(group_extra)
        gen_layout.addWidget(btn_save_info)
        gen_layout.addStretch()
        gen_scroll.setWidget(gen_content)
        
        scroll_layout = QVBoxLayout(self.general_tab)
        scroll_layout.addWidget(gen_scroll)
        
        # ВКЛАДКА 2: ФИНАНСЫ
        self.finance_tab = QWidget()
        fin_layout = QVBoxLayout(self.finance_tab)
        
        self.balance_label = QLabel("Загрузка...")
        self.balance_label.setStyleSheet("font-size: 18px; font-weight: bold; margin-bottom: 10px;")
        
        self.transactions_table = QTableWidget()
        self.transactions_table.setColumnCount(4)
        self.transactions_table.setHorizontalHeaderLabels(["Дата / Год", "Тип операции", "Сумма", "Детали"])
        self.transactions_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.transactions_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        
        btn_layout = QHBoxLayout()
        btn_add_pay = QPushButton("Добавить платеж")
        btn_add_pay.clicked.connect(self.add_payment)
        btn_add_accrual = QPushButton("Начислить взнос")
        btn_add_accrual.setStyleSheet("background-color: #ff9800; color: white;")
        btn_add_accrual.clicked.connect(self.add_accrual)
        btn_export = QPushButton("Экспорт в Excel")
        btn_export.setStyleSheet("background-color: #4CAF50; color: white;")
        btn_export.clicked.connect(self.export_to_excel)
        btn_layout.addWidget(btn_add_accrual)
        btn_layout.addWidget(btn_add_pay)
        btn_layout.addWidget(btn_export)
        
        fin_layout.addWidget(self.balance_label)
        fin_layout.addWidget(self.transactions_table)
        fin_layout.addLayout(btn_layout)
        
        # ВКЛАДКА 3: ИСТОРИЯ
        self.history_tab = QWidget()
        hist_layout = QVBoxLayout(self.history_tab)
        self.history_table = QTableWidget()
        self.history_table.setColumnCount(3)
        self.history_table.setHorizontalHeaderLabels(["ФИО предыдущего", "Начало владения", "Конец владения"])
        self.history_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        hist_layout.addWidget(QLabel("Данные о предыдущих собственниках участка:"))
        hist_layout.addWidget(self.history_table)
        
        self.tabs.addTab(self.general_tab, "Общая информация")
        self.tabs.addTab(self.finance_tab, "Финансы и платежи")
        self.tabs.addTab(self.history_tab, "История владения")
        main_layout.addWidget(self.tabs)
        
        self.load_data()
        self.load_finances()
        self.load_history()

    def load_data(self):
        conn = sqlite3.connect(DB_NAME)
        cursor = conn.cursor()
        # Объединяем данные из Owners и Plots
        sql = """
            SELECT o.fio, o.inn, o.passport, o.email, o.phone, o.phone2, o.reg_address, o.address, 
                   o.cert_number, o.comments, p.plot_number, p.street, p.cadastral_number
            FROM Owners o 
            LEFT JOIN Plots p ON o.id = p.owner_id 
            WHERE o.id = ?
        """
        cursor.execute(sql, (self.owner_id,))
        data = cursor.fetchone()
        
        if data:
            self.fio_input.setText(data[0] or "")
            self.inn_input.setText(data[1] or "")
            self.passport_input.setText(data[2] or "")
            self.email_input.setText(data[3] or "")
            self.phone_input.setText(data[4] or "")
            self.phone2_input.setText(data[5] or "")
            self.reg_address_input.setText(data[6] or "")
            self.postal_address_input.setText(data[7] or "")
            self.cert_input.setText(data[8] or "")
            self.comments_input.setPlainText(data[9] or "")
            
            # Данные участка
            self.plot_number_input.setText(data[10] or "")
            self.street_input.setText(data[11] or "")
            self.cadastral_input.setText(data[12] or "")
        conn.close()

    def save_general_data(self):
        conn = sqlite3.connect(DB_NAME)
        cursor = conn.cursor()
        
        # 1. Обновляем Owners
        cursor.execute("""UPDATE Owners 
                          SET fio=?, inn=?, passport=?, email=?, phone=?, phone2=?, reg_address=?, address=?, cert_number=?, comments=? 
                          WHERE id=?""", 
                       (self.fio_input.text(), self.inn_input.text(), self.passport_input.text(),
                        self.email_input.text(), self.phone_input.text(), self.phone2_input.text(),
                        self.reg_address_input.text(), self.postal_address_input.text(),
                        self.cert_input.text(), self.comments_input.toPlainText(), self.owner_id))
        
        # 2. Обновляем Plots (или создаем, если вдруг нет)
        cursor.execute("SELECT id FROM Plots WHERE owner_id = ?", (self.owner_id,))
        plot_row = cursor.fetchone()
        if plot_row:
            cursor.execute("""UPDATE Plots SET plot_number=?, street=?, cadastral_number=? WHERE owner_id=?""",
                           (self.plot_number_input.text(), self.street_input.text(), self.cadastral_input.text(), self.owner_id))
        else:
            cursor.execute("""INSERT INTO Plots (plot_number, street, cadastral_number, owner_id) VALUES (?, ?, ?, ?)""",
                           (self.plot_number_input.text(), self.street_input.text(), self.cadastral_input.text(), self.owner_id))
                           
        conn.commit()
        conn.close()
        QMessageBox.information(self, "Успех", "Все данные сохранены!")

    def load_finances(self):
        conn = sqlite3.connect(DB_NAME)
        cursor = conn.cursor()
        
        cursor.execute("SELECT year, amount, description FROM Accruals WHERE owner_id = ?", (self.owner_id,))
        accruals = cursor.fetchall()
        self.current_accrued = sum(a[1] for a in accruals)
        
        cursor.execute("SELECT pay_date, amount, bank, method, comment FROM Payments WHERE owner_id = ?", (self.owner_id,))
        payments = cursor.fetchall()
        self.current_paid = sum(p[1] for p in payments)
        conn.close()
        
        balance = self.current_accrued - self.current_paid
        if balance > 0:
            self.balance_label.setText(f"Начислено: {self.current_accrued:.2f} руб. | Оплачено: {self.current_paid:.2f} руб. | ДОЛГ: {balance:.2f} руб.")
            self.balance_label.setStyleSheet("font-size: 18px; font-weight: bold; color: #d32f2f;")
        elif balance < 0:
            self.balance_label.setText(f"Начислено: {self.current_accrued:.2f} руб. | Оплачено: {self.current_paid:.2f} руб. | ПЕРЕПЛАТА: {abs(balance):.2f} руб.")
            self.balance_label.setStyleSheet("font-size: 18px; font-weight: bold; color: #388e3c;")
        else:
            self.balance_label.setText(f"Начислено: {self.current_accrued:.2f} руб. | Оплачено: {self.current_paid:.2f} руб. | Долгов нет.")
            self.balance_label.setStyleSheet("font-size: 18px; font-weight: bold; color: #333;")
            
        all_ops = []
        for a in accruals:
            all_ops.append((f"01.01.{a[0]}", "Начисление", a[1], a[2]))
        for p in payments:
            all_ops.append((p[0], "Оплата", p[1], f"{p[2]} | {p[3]} | {p[4]}"))
            
        def parse_date(d_str):
            try: return datetime.strptime(d_str, "%d.%m.%Y")
            except: return datetime.min
        all_ops.sort(key=lambda x: parse_date(x[0]), reverse=True)
        
        self.transactions_table.setRowCount(0)
        for row_idx, row_data in enumerate(all_ops):
            self.transactions_table.insertRow(row_idx)
            for col_idx, value in enumerate(row_data):
                item_text = f"{value:.2f}" if col_idx == 2 else str(value)
                item = QTableWidgetItem(item_text)
                if col_idx == 1:
                    if value == "Начисление": item.setForeground(Qt.GlobalColor.red)
                    else: item.setForeground(Qt.GlobalColor.darkGreen)
                self.transactions_table.setItem(row_idx, col_idx, item)

    def add_payment(self):
        if PaymentDialog(self.owner_id, self).exec(): self.load_finances()

    def add_accrual(self):
        if AccrualDialog(self.owner_id, self).exec(): self.load_finances()

    def load_history(self):
        conn = sqlite3.connect(DB_NAME)
        cursor = conn.cursor()
        cursor.execute("SELECT id FROM Plots WHERE owner_id = ?", (self.owner_id,))
        plot_row = cursor.fetchone()
        if plot_row:
            cursor.execute("SELECT old_fio, start_date, end_date FROM Ownership_History WHERE plot_id = ?", (plot_row[0],))
            history = cursor.fetchall()
            self.history_table.setRowCount(0)
            for row_idx, row_data in enumerate(history):
                self.history_table.insertRow(row_idx)
                for col_idx, value in enumerate(row_data):
                    self.history_table.setItem(row_idx, col_idx, QTableWidgetItem(str(value)))
        conn.close()

    def export_to_excel(self):
        file_path, _ = QFileDialog.getSaveFileName(self, "Сохранить отчет", f"Лицевой_счет_{self.fio_input.text()}.xlsx", "Excel Files (*.xlsx)")
        if not file_path: return
            
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Финансовый отчет"
            
            ws["A1"] = f"Финансовый отчет: {self.fio_input.text()}"
            ws["A1"].font = Font(bold=True, size=14)
            ws["A3"] = "Всего начислено:"; ws["B3"] = self.current_accrued
            ws["A4"] = "Всего оплачено:"; ws["B4"] = self.current_paid
            ws["A5"] = "Текущий баланс (Долг/Переплата):"; ws["B5"] = self.current_accrued - self.current_paid
            
            balance = self.current_accrued - self.current_paid
            if balance > 0:
                ws["A6"] = "Статус: ДОЛГ"; ws["A6"].font = Font(bold=True, color="FF0000")
            elif balance < 0:
                ws["A6"] = "Статус: ПЕРЕПЛАТА"; ws["A6"].font = Font(bold=True, color="008000")
            else:
                ws["A6"] = "Статус: Долгов нет"
                
            ws.append([])
            headers = ["Дата / Год", "Тип операции", "Сумма", "Детали"]
            ws.append(headers)
            header_row = ws.max_row
            for col in range(1, 5):
                ws.cell(row=header_row, column=col).font = Font(bold=True)
                
            for row in range(self.transactions_table.rowCount()):
                row_data = []
                for col in range(self.transactions_table.columnCount()):
                    item = self.transactions_table.item(row, col)
                    if col == 2 and item:
                        try: row_data.append(float(item.text()))
                        except: row_data.append(item.text())
                    else: row_data.append(item.text() if item else "")
                ws.append(row_data)
                
            for col in ws.columns:
                max_length = 0
                column = col[0].column_letter
                for cell in col:
                    try:
                        if len(str(cell.value)) > max_length: max_length = len(str(cell.value))
                    except: pass
                ws.column_dimensions[column].width = max_length + 2
                
            wb.save(file_path)
            QMessageBox.information(self, "Успех", f"Отчет сохранен:\n{file_path}")
        except Exception as e:
            QMessageBox.critical(self, "Ошибка", f"Не удалось сохранить файл:\n{e}")


# --- ГЛАВНОЕ ОКНО ---
class LoginWindow(QWidget):
    def __init__(self, on_login_success):
        super().__init__()
        self.on_login_success = on_login_success
        self.setWindowTitle("Авторизация")
        self.setFixedSize(400, 300)
        self.setStyleSheet("background-color: #f0f0f0; font-family: Arial;")
        layout = QVBoxLayout()
        layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        title = QLabel("Вход в систему")
        title.setStyleSheet("font-size: 20px; font-weight: bold; margin-bottom: 20px;")
        self.login_input = QLineEdit(placeholderText="Логин")
        self.login_input.setStyleSheet("padding: 10px; font-size: 14px; border: 1px solid #ccc; border-radius: 5px;")
        self.password_input = QLineEdit(placeholderText="Пароль")
        self.password_input.setEchoMode(QLineEdit.EchoMode.Password)
        self.password_input.setStyleSheet("padding: 10px; font-size: 14px; border: 1px solid #ccc; border-radius: 5px; margin-top: 10px;")
        self.password_input.returnPressed.connect(self.attempt_login)
        btn_login = QPushButton("Войти")
        btn_login.setStyleSheet("background-color: #4CAF50; color: white; padding: 10px; font-size: 14px; border-radius: 5px; margin-top: 20px;")
        btn_login.clicked.connect(self.attempt_login)
        layout.addWidget(title)
        layout.addWidget(self.login_input)
        layout.addWidget(self.password_input)
        layout.addWidget(btn_login)
        self.setLayout(layout)

    def attempt_login(self):
        if check_login(self.login_input.text(), self.password_input.text()):
            self.on_login_success()
            self.close()
        else:
            QMessageBox.warning(self, "Ошибка", "Неверный логин или пароль!")

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Реестр собственников СНТ")
        self.resize(1200, 700)
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QHBoxLayout(central_widget)
        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.setSpacing(0)

        sidebar = QFrame()
        sidebar.setFixedWidth(250)
        sidebar.setStyleSheet("background-color: #2c3e50; color: white;")
        sidebar_layout = QVBoxLayout(sidebar)
        sidebar_layout.setAlignment(Qt.AlignmentFlag.AlignTop)
        menu_title = QLabel("МЕНЮ")
        menu_title.setStyleSheet("font-size: 18px; font-weight: bold; padding: 20px 10px;")
        btn_owners = QPushButton("Полный список собственников")
        btn_changes = QPushButton("Последние изменения")
        btn_settings = QPushButton("Настройки") # Кнопка настроек
        for btn in [btn_owners, btn_changes, btn_settings]:
            btn.setStyleSheet("QPushButton { text-align: left; padding: 15px; font-size: 14px; background-color: transparent; border: none; color: white; } QPushButton:hover { background-color: #34495e; }")
            sidebar_layout.addWidget(btn)
        sidebar_layout.addWidget(menu_title)
        sidebar_layout.addWidget(btn_owners)
        sidebar_layout.addWidget(btn_changes)
        sidebar_layout.addWidget(btn_settings)
        
        btn_owners.clicked.connect(self.load_all_owners)
        btn_settings.clicked.connect(self.open_settings) # Привязка кнопки

        content_area = QWidget()
        content_layout = QVBoxLayout(content_area)
        content_layout.setContentsMargins(40, 40, 40, 40)
        welcome_label = QLabel("Приветствую вас...\nКого хотите найти?")
        welcome_label.setStyleSheet("font-size: 28px; font-weight: normal; margin-bottom: 20px;")
        search_layout = QHBoxLayout()
        self.search_input = QLineEdit(placeholderText="Введите ФИО, ID или номер участка...")
        self.search_input.setStyleSheet("padding: 15px; font-size: 16px; border: 2px solid #ccc; border-radius: 5px;")
        self.search_input.returnPressed.connect(self.perform_search)
        btn_search = QPushButton("Найти")
        btn_search.setFixedSize(100, 50)
        btn_search.setStyleSheet("font-size: 16px; background-color: #4CAF50; color: white; border-radius: 5px;")
        btn_search.clicked.connect(self.perform_search)
        search_layout.addWidget(self.search_input)
        search_layout.addWidget(btn_search)

        self.results_table = QTableWidget()
        self.results_table.setColumnCount(4)
        self.results_table.setHorizontalHeaderLabels(["ID", "ФИО", "Участок №", "Кадастровый номер"])
        self.results_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.results_table.setStyleSheet("QTableWidget { font-size: 14px; }")
        self.results_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.results_table.cellDoubleClicked.connect(self.open_profile)

        content_layout.addWidget(welcome_label)
        content_layout.addLayout(search_layout)
        content_layout.addWidget(self.results_table)
        main_layout.addWidget(sidebar)
        main_layout.addWidget(content_area)

    def open_settings(self):
        SettingsDialog(self).exec()

    def load_all_owners(self):
        self.search_input.clear()
        self.perform_search(load_all=True)

    def perform_search(self, load_all=False):
        query = "" if load_all else self.search_input.text().strip()
        if not query and not load_all: return
        results = search_owners(query)
        self.results_table.setRowCount(0)
        for row_idx, row_data in enumerate(results):
            self.results_table.insertRow(row_idx)
            for col_idx, value in enumerate(row_data):
                self.results_table.setItem(row_idx, col_idx, QTableWidgetItem(str(value) if value else ""))

    def open_profile(self, row, column):
        owner_id_item = self.results_table.item(row, 0)
        if owner_id_item:
            profile_window = OwnerProfileWindow(int(owner_id_item.text()), self)
            profile_window.exec()
            self.perform_search()

if __name__ == '__main__':
    init_db()
    app = QApplication(sys.argv)
    def show_main_window():
        global main_window
        main_window = MainWindow()
        main_window.show()
        main_window.load_all_owners()
    login_window = LoginWindow(on_login_success=show_main_window)
    login_window.show()
    sys.exit(app.exec())