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
                             QGroupBox, QScrollArea, QMenu, QStackedWidget, QSizePolicy, QCheckBox)
from PyQt6.QtCore import Qt, QDate, QMarginsF
from PyQt6.QtGui import QTextDocument, QPageSize, QPageLayout
from PyQt6.QtPrintSupport import QPrinter, QPrintPreviewDialog
import openpyxl
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter

DB_NAME = "snt_database.db"

# --- БАЗА ДАННЫХ ---
def init_db():
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute('''CREATE TABLE IF NOT EXISTS Admins (id INTEGER PRIMARY KEY AUTOINCREMENT, login TEXT UNIQUE, password_hash TEXT, salt TEXT)''')
    cursor.execute('''CREATE TABLE IF NOT EXISTS Owners (id INTEGER PRIMARY KEY AUTOINCREMENT, fio TEXT, inn TEXT, passport TEXT, email TEXT, phone TEXT, address TEXT, comments TEXT)''')
    cursor.execute('''CREATE TABLE IF NOT EXISTS Plots (id INTEGER PRIMARY KEY AUTOINCREMENT, owner_id INTEGER, plot_number TEXT, street TEXT, cadastral_number TEXT)''')
    cursor.execute('''CREATE TABLE IF NOT EXISTS Accruals (id INTEGER PRIMARY KEY AUTOINCREMENT, owner_id INTEGER, year INTEGER, amount REAL, description TEXT)''')
    cursor.execute('''CREATE TABLE IF NOT EXISTS Payments (id INTEGER PRIMARY KEY AUTOINCREMENT, owner_id INTEGER, pay_date TEXT, amount REAL, bank TEXT, method TEXT, comment TEXT)''')
    cursor.execute('''CREATE TABLE IF NOT EXISTS Ownership_History (id INTEGER PRIMARY KEY AUTOINCREMENT, plot_id INTEGER, old_owner_id INTEGER, old_fio TEXT, start_date TEXT, end_date TEXT)''')
    cursor.execute('''CREATE TABLE IF NOT EXISTS Settings (key TEXT PRIMARY KEY, value TEXT)''')
    cursor.execute('''CREATE TABLE IF NOT EXISTS Audit_Log (id INTEGER PRIMARY KEY AUTOINCREMENT, admin_login TEXT, action_type TEXT, description TEXT, action_time TEXT)''')

    try: cursor.execute("ALTER TABLE Ownership_History ADD COLUMN old_owner_id INTEGER")
    except sqlite3.OperationalError: pass

    new_columns = {"reg_address": "TEXT", "phone2": "TEXT", "cert_number": "TEXT"}
    for col, col_type in new_columns.items():
        try: cursor.execute(f"ALTER TABLE Owners ADD COLUMN {col} {col_type}")
        except sqlite3.OperationalError: pass

    cursor.execute("SELECT * FROM Admins")
    if not cursor.fetchone():
        salt = os.urandom(16).hex()
        pwd_hash = hashlib.pbkdf2_hmac('sha256', "admin123".encode(), salt.encode(), 100000).hex()
        cursor.execute("INSERT INTO Admins (login, password_hash, salt) VALUES (?, ?, ?)", ("admin", pwd_hash, salt))
        
    cursor.execute("SELECT * FROM Settings WHERE key = 'annual_fee'")
    if not cursor.fetchone(): cursor.execute("INSERT INTO Settings (key, value) VALUES ('annual_fee', '5000')")
    cursor.execute("SELECT * FROM Settings WHERE key = 'theme'")
    if not cursor.fetchone(): cursor.execute("INSERT INTO Settings (key, value) VALUES ('theme', 'light')")
    cursor.execute("SELECT * FROM Settings WHERE key = 'fullscreen'")
    if not cursor.fetchone(): cursor.execute("INSERT INTO Settings (key, value) VALUES ('fullscreen', '0')")
    
    cursor.execute("SELECT * FROM Owners")
    if not cursor.fetchone():
        cursor.execute("INSERT INTO Owners (fio, inn, passport, email, phone, address, comments) VALUES (?, ?, ?, ?, ?, ?, ?)", ("Иванов Иван Иванович", "1234567890", "1234 567890", "ivanov@mail.ru", "+79991234567", "ул. Садовая, д. 5", "Льготник"))
        cursor.execute("INSERT INTO Plots (owner_id, plot_number, street, cadastral_number) VALUES (?, ?, ?, ?)", (1, "12", "Центральная", "77:01:0001001:123"))
        cursor.execute("INSERT INTO Accruals (owner_id, year, amount, description) VALUES (?, ?, ?, ?)", (1, 2024, 5000.0, "Ежегодный взнос 2024"))
    conn.commit()
    conn.close()

def get_admin_login():
    conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
    cursor.execute("SELECT login FROM Admins LIMIT 1")
    row = cursor.fetchone(); conn.close()
    return row[0] if row else "admin"

def log_action(action_type, description):
    conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
    now = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
    current_login = get_admin_login()
    cursor.execute("INSERT INTO Audit_Log (admin_login, action_type, description, action_time) VALUES (?, ?, ?, ?)", 
                   (current_login, action_type, description, now))
    conn.commit(); conn.close()

def check_login(login, password):
    conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
    cursor.execute("SELECT password_hash, salt FROM Admins WHERE login = ?", (login,))
    row = cursor.fetchone(); conn.close()
    if row:
        db_hash, salt = row
        input_hash = hashlib.pbkdf2_hmac('sha256', password.encode(), salt.encode(), 100000).hex()
        return input_hash == db_hash
    return False

def get_setting(key, default=""):
    conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
    cursor.execute("SELECT value FROM Settings WHERE key = ?", (key,))
    row = cursor.fetchone(); conn.close()
    return row[0] if row else default

def save_setting(key, value):
    conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
    cursor.execute("INSERT OR REPLACE INTO Settings (key, value) VALUES (?, ?)", (key, value))
    conn.commit(); conn.close()

def search_owners(query):
    conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
    sql = """SELECT o.id, o.fio, p.plot_number, p.cadastral_number 
             FROM Owners o INNER JOIN Plots p ON o.id = p.owner_id
             WHERE o.fio LIKE ? OR o.id = ? OR p.plot_number LIKE ? OR p.cadastral_number LIKE ?"""
    search_pattern = f"%{query}%"
    cursor.execute(sql, (search_pattern, query, search_pattern, search_pattern))
    results = cursor.fetchall(); conn.close()
    return results

# --- ДИАЛОГИ ---
class AddOwnerDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Добавить нового собственника")
        self.setFixedSize(450, 300)
        layout = QVBoxLayout(self)
        form = QFormLayout()
        self.fio_input = QLineEdit()
        self.phone_input = QLineEdit()
        self.plot_number_input = QLineEdit()
        self.cadastral_input = QLineEdit()
        self.street_input = QLineEdit()
        
        form.addRow("ФИО (Обязательно):", self.fio_input)
        form.addRow("Телефон:", self.phone_input)
        form.addRow("Номер участка:", self.plot_number_input)
        form.addRow("Улица:", self.street_input)
        form.addRow("Кадастровый номер:", self.cadastral_input)
        
        btn_save = QPushButton("Добавить в базу")
        btn_save.setStyleSheet("background-color: #3B82F6; color: white; padding: 10px; font-weight: bold; border-radius: 5px;")
        btn_save.clicked.connect(self.save)
        layout.addLayout(form); layout.addWidget(btn_save)

    def save(self):
        fio = self.fio_input.text().strip()
        if not fio:
            QMessageBox.warning(self, "Ошибка", "Поле ФИО обязательно для заполнения!")
            return
        conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
        cursor.execute("INSERT INTO Owners (fio, phone) VALUES (?, ?)", (fio, self.phone_input.text()))
        owner_id = cursor.lastrowid
        cursor.execute("INSERT INTO Plots (owner_id, plot_number, street, cadastral_number) VALUES (?, ?, ?, ?)", 
                       (owner_id, self.plot_number_input.text(), self.street_input.text(), self.cadastral_input.text()))
        conn.commit(); conn.close()
        log_action("ДОБАВЛЕНИЕ", f"Добавлен собственник: {fio}")
        self.accept()

class PaymentDialog(QDialog):
    def __init__(self, owner_id, parent=None):
        super().__init__(parent)
        self.owner_id = owner_id
        self.setWindowTitle("Добавить платеж")
        self.setFixedSize(400, 300)
        layout = QVBoxLayout(self)
        form = QFormLayout()
        self.date_edit = QDateEdit(); self.date_edit.setDate(QDate.currentDate()); self.date_edit.setCalendarPopup(True)
        self.amount_input = QDoubleSpinBox(); self.amount_input.setMaximum(9999999.99); self.amount_input.setSuffix(" руб.")
        self.bank_input = QLineEdit()
        self.method_combo = QComboBox(); self.method_combo.addItems(["Перевод", "Наличные", "Карта", "Квитанция"])
        self.comment_input = QLineEdit()
        form.addRow("Дата:", self.date_edit); form.addRow("Сумма:", self.amount_input); form.addRow("Банк:", self.bank_input); form.addRow("Способ:", self.method_combo); form.addRow("Комментарий:", self.comment_input)
        btn_save = QPushButton("Сохранить платеж"); btn_save.setStyleSheet("background-color: #3B82F6; color: white; padding: 10px; border-radius: 5px;"); btn_save.clicked.connect(self.save)
        layout.addLayout(form); layout.addWidget(btn_save)

    def save(self):
        conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
        cursor.execute("INSERT INTO Payments (owner_id, pay_date, amount, bank, method, comment) VALUES (?, ?, ?, ?, ?, ?)", 
                       (self.owner_id, self.date_edit.date().toString("dd.MM.yyyy"), self.amount_input.value(), self.bank_input.text(), self.method_combo.currentText(), self.comment_input.text()))
        conn.commit(); conn.close()
        log_action("ПЛАТЕЖ", f"Добавлен платеж {self.amount_input.value()} руб.")
        self.accept()

class AccrualDialog(QDialog):
    def __init__(self, owner_id, parent=None):
        super().__init__(parent)
        self.owner_id = owner_id
        self.setWindowTitle("Добавить начисление")
        self.setFixedSize(400, 250)
        layout = QVBoxLayout(self)
        form = QFormLayout()
        self.year_input = QSpinBox(); self.year_input.setRange(2000, 2100); self.year_input.setValue(datetime.now().year)
        self.amount_input = QDoubleSpinBox(); self.amount_input.setMaximum(9999999.99); self.amount_input.setSuffix(" руб."); self.amount_input.setValue(float(get_setting("annual_fee", "5000")))
        self.desc_input = QLineEdit("Ежегодный взнос")
        form.addRow("Год:", self.year_input); form.addRow("Сумма:", self.amount_input); form.addRow("Описание:", self.desc_input)
        btn_save = QPushButton("Сохранить начисление"); btn_save.setStyleSheet("background-color: #F59E0B; color: white; padding: 10px; border-radius: 5px;"); btn_save.clicked.connect(self.save)
        layout.addLayout(form); layout.addWidget(btn_save)

    def save(self):
        conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
        cursor.execute("INSERT INTO Accruals (owner_id, year, amount, description) VALUES (?, ?, ?, ?)", (self.owner_id, self.year_input.value(), self.amount_input.value(), self.desc_input.text()))
        conn.commit(); conn.close()
        log_action("НАЧИСЛЕНИЕ", f"Начислен взнос {self.amount_input.value()} руб.")
        self.accept()

class ChangeOwnerDialog(QDialog):
    def __init__(self, old_fio, parent=None):
        super().__init__(parent)
        self.old_fio = old_fio
        self.setWindowTitle("Смена владельца участка")
        self.setFixedSize(400, 250)
        layout = QVBoxLayout(self)
        info_label = QLabel(f"Текущий владелец: {self.old_fio}\nбудет перенесен в архив истории.")
        info_label.setStyleSheet("color: #EF4444; font-weight: bold; margin-bottom: 10px;")
        form = QFormLayout()
        self.new_fio_input = QLineEdit()
        self.start_date_input = QLineEdit(datetime.now().strftime("%d.%m.%Y"))
        self.end_date_input = QLineEdit(datetime.now().strftime("%d.%m.%Y"))
        form.addRow("ФИО нового владельца:", self.new_fio_input)
        form.addRow("Дата начала (старого):", self.start_date_input)
        form.addRow("Дата окончания (старого):", self.end_date_input)
        btn_save = QPushButton("Сменить владельца"); btn_save.setStyleSheet("background-color: #EF4444; color: white; padding: 10px; font-weight: bold; border-radius: 5px;"); btn_save.clicked.connect(self.save)
        layout.addWidget(info_label); layout.addLayout(form); layout.addWidget(btn_save)

    def save(self):
        if not self.new_fio_input.text().strip():
            QMessageBox.warning(self, "Ошибка", "Введите ФИО нового владельца!")
            return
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
        self.print_doc = None 
        
        main_layout = QVBoxLayout(self)
        self.tabs = QTabWidget()
        
        # ВКЛАДКА 1: ОБЩАЯ ИНФОРМАЦИЯ
        self.general_tab = QWidget()
        gen_scroll = QScrollArea(); gen_scroll.setWidgetResizable(True)
        gen_content = QWidget(); gen_layout = QVBoxLayout(gen_content)
        
        group_personal = QGroupBox("Личные данные")
        form_personal = QFormLayout()
        self.fio_input = QLineEdit(); self.inn_input = QLineEdit(); self.passport_input = QLineEdit(); self.cert_input = QLineEdit()
        form_personal.addRow("ФИО:", self.fio_input); form_personal.addRow("ИНН:", self.inn_input); form_personal.addRow("Паспорт:", self.passport_input)
        lbl_cert = QLabel("Свидетельство о праве\nсобственности:"); lbl_cert.setWordWrap(True)
        form_personal.addRow(lbl_cert, self.cert_input)
        group_personal.setLayout(form_personal)
        
        group_contacts = QGroupBox("Контактная информация")
        form_contacts = QFormLayout()
        self.phone_input = QLineEdit(); self.phone2_input = QLineEdit(); self.email_input = QLineEdit()
        form_contacts.addRow("Телефон 1:", self.phone_input); form_contacts.addRow("Телефон 2:", self.phone2_input); form_contacts.addRow("Email:", self.email_input)
        group_contacts.setLayout(form_contacts)
        
        group_address = QGroupBox("Адреса")
        form_address = QFormLayout()
        self.reg_address_input = QLineEdit(); self.postal_address_input = QLineEdit() 
        form_address.addRow("Адрес прописки:", self.reg_address_input); form_address.addRow("Почтовый адрес:", self.postal_address_input)
        group_address.setLayout(form_address)
        
        group_plot = QGroupBox("Данные участка")
        form_plot = QFormLayout()
        self.plot_number_input = QLineEdit(); self.cadastral_input = QLineEdit(); self.street_input = QLineEdit()
        form_plot.addRow("Номер участка:", self.plot_number_input); form_plot.addRow("Улица:", self.street_input); form_plot.addRow("Кадастровый номер:", self.cadastral_input)
        group_plot.setLayout(form_plot)
        
        group_extra = QGroupBox("Дополнительно")
        form_extra = QFormLayout()
        self.comments_input = QTextEdit(); self.comments_input.setFixedHeight(60)
        form_extra.addRow("Комментарий:", self.comments_input)
        group_extra.setLayout(form_extra)
        
        btn_layout = QHBoxLayout()
        btn_save_info = QPushButton("Сохранить изменения")
        btn_save_info.setStyleSheet("background-color: #3B82F6; color: white; padding: 10px; font-weight: bold; border-radius: 5px;")
        btn_save_info.clicked.connect(self.save_general_data)
        
        btn_change_owner = QPushButton("Сменить владельца")
        btn_change_owner.setStyleSheet("background-color: #F59E0B; color: white; padding: 10px; font-weight: bold; border-radius: 5px;")
        btn_change_owner.clicked.connect(self.change_owner)
        
        btn_delete_owner = QPushButton("Удалить собственника")
        btn_delete_owner.setStyleSheet("background-color: #B91C1C; color: white; padding: 10px; font-weight: bold; border-radius: 5px;")
        btn_delete_owner.clicked.connect(self.delete_owner)
        
        btn_layout.addWidget(btn_save_info); btn_layout.addWidget(btn_change_owner); btn_layout.addWidget(btn_delete_owner)
        
        gen_layout.addWidget(group_personal); gen_layout.addWidget(group_contacts); gen_layout.addWidget(group_address); gen_layout.addWidget(group_plot); gen_layout.addWidget(group_extra); gen_layout.addLayout(btn_layout); gen_layout.addStretch()
        gen_scroll.setWidget(gen_content)
        scroll_layout = QVBoxLayout(self.general_tab); scroll_layout.addWidget(gen_scroll)
        
        # ВКЛАДКА 2: ФИНАНСЫ
        self.finance_tab = QWidget()
        fin_layout = QVBoxLayout(self.finance_tab)
        self.balance_label = QLabel("Загрузка..."); self.balance_label.setStyleSheet("font-size: 18px; font-weight: bold; margin-bottom: 10px;")
        
        self.transactions_table = QTableWidget(); self.transactions_table.setColumnCount(4)
        self.transactions_table.setHorizontalHeaderLabels(["Дата / Год", "Тип операции", "Сумма", "Детали"])
        self.transactions_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.transactions_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.transactions_table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.transactions_table.customContextMenuRequested.connect(self.show_finance_menu)
        
        btn_fin_layout = QHBoxLayout()
        btn_add_pay = QPushButton("Добавить платеж"); btn_add_pay.setMinimumHeight(45); btn_add_pay.clicked.connect(self.add_payment)
        btn_add_accrual = QPushButton("Начислить взнос"); btn_add_accrual.setMinimumHeight(45); btn_add_accrual.setStyleSheet("background-color: #F59E0B; color: white; border-radius: 5px; font-weight: bold;"); btn_add_accrual.clicked.connect(self.add_accrual)
        btn_print = QPushButton("🖨 Печать квитанции"); btn_print.setMinimumHeight(45); btn_print.setStyleSheet("background-color: #8B5CF6; color: white; border-radius: 5px; font-weight: bold;"); btn_print.clicked.connect(self.print_receipt)
        btn_export = QPushButton("Экспорт в Excel"); btn_export.setMinimumHeight(45); btn_export.setStyleSheet("background-color: #10B981; color: white; border-radius: 5px; font-weight: bold;"); btn_export.clicked.connect(self.export_to_excel)
        
        btn_fin_layout.addWidget(btn_add_accrual); btn_fin_layout.addWidget(btn_add_pay); btn_fin_layout.addWidget(btn_print); btn_fin_layout.addWidget(btn_export)
        fin_layout.addWidget(self.balance_label); fin_layout.addWidget(self.transactions_table); fin_layout.addLayout(btn_fin_layout)
        
        # ВКЛАДКА 3: ИСТОРИЯ
        self.history_tab = QWidget()
        hist_layout = QVBoxLayout(self.history_tab)
        hist_layout.addWidget(QLabel("Данные о предыдущих собственниках участка (двойной клик для просмотра, правый клик для удаления):"))
        self.history_table = QTableWidget(); self.history_table.setColumnCount(3)
        self.history_table.setHorizontalHeaderLabels(["ФИО предыдущего", "Начало владения", "Конец владения"])
        self.history_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.history_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.history_table.cellDoubleClicked.connect(self.open_old_owner_profile)
        self.history_table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.history_table.customContextMenuRequested.connect(self.show_history_menu)
        hist_layout.addWidget(self.history_table)
        
        self.tabs.addTab(self.general_tab, "Общая информация"); self.tabs.addTab(self.finance_tab, "Финансы и платежи"); self.tabs.addTab(self.history_tab, "История владения")
        main_layout.addWidget(self.tabs)
        
        self.load_data(); self.load_finances(); self.load_history()

    def load_data(self):
        conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
        sql = """SELECT o.fio, o.inn, o.passport, o.email, o.phone, o.phone2, o.reg_address, o.address, o.cert_number, o.comments, p.plot_number, p.street, p.cadastral_number FROM Owners o LEFT JOIN Plots p ON o.id = p.owner_id WHERE o.id = ?"""
        cursor.execute(sql, (self.owner_id,)); data = cursor.fetchone()
        if data:
            self.fio_input.setText(data[0] or ""); self.inn_input.setText(data[1] or ""); self.passport_input.setText(data[2] or ""); self.email_input.setText(data[3] or "")
            self.phone_input.setText(data[4] or ""); self.phone2_input.setText(data[5] or ""); self.reg_address_input.setText(data[6] or ""); self.postal_address_input.setText(data[7] or "")
            self.cert_input.setText(data[8] or ""); self.comments_input.setPlainText(data[9] or "")
            self.plot_number_input.setText(data[10] or ""); self.street_input.setText(data[11] or ""); self.cadastral_input.setText(data[12] or "")
        conn.close()

    def save_general_data(self):
        conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
        cursor.execute("""UPDATE Owners SET fio=?, inn=?, passport=?, email=?, phone=?, phone2=?, reg_address=?, address=?, cert_number=?, comments=? WHERE id=?""", 
                       (self.fio_input.text(), self.inn_input.text(), self.passport_input.text(), self.email_input.text(), self.phone_input.text(), self.phone2_input.text(), self.reg_address_input.text(), self.postal_address_input.text(), self.cert_input.text(), self.comments_input.toPlainText(), self.owner_id))
        cursor.execute("SELECT id FROM Plots WHERE owner_id = ?", (self.owner_id,)); plot_row = cursor.fetchone()
        if plot_row:
            cursor.execute("UPDATE Plots SET plot_number=?, street=?, cadastral_number=? WHERE owner_id=?", (self.plot_number_input.text(), self.street_input.text(), self.cadastral_input.text(), self.owner_id))
        else:
            cursor.execute("INSERT INTO Plots (plot_number, street, cadastral_number, owner_id) VALUES (?, ?, ?, ?)", (self.plot_number_input.text(), self.street_input.text(), self.cadastral_input.text(), self.owner_id))
        conn.commit(); conn.close()
        log_action("РЕДАКТИРОВАНИЕ", f"Изменены данные: {self.fio_input.text()}")
        QMessageBox.information(self, "Успех", "Данные сохранены!")

    def change_owner(self):
        old_fio = self.fio_input.text()
        dialog = ChangeOwnerDialog(old_fio, self)
        if dialog.exec():
            new_fio = dialog.new_fio_input.text()
            conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
            cursor.execute("SELECT id FROM Plots WHERE owner_id = ?", (self.owner_id,)); plot_row = cursor.fetchone()
            if not plot_row:
                QMessageBox.warning(self, "Ошибка", "У собственника нет привязанного участка!"); return
            plot_id = plot_row[0]
            cursor.execute("INSERT INTO Owners (fio) VALUES (?)", (new_fio,)); new_owner_id = cursor.lastrowid
            cursor.execute("UPDATE Plots SET owner_id=? WHERE id=?", (new_owner_id, plot_id))
            cursor.execute("INSERT INTO Ownership_History (plot_id, old_owner_id, old_fio, start_date, end_date) VALUES (?, ?, ?, ?, ?)",
                           (plot_id, self.owner_id, old_fio, dialog.start_date_input.text(), dialog.end_date_input.text()))
            conn.commit(); conn.close()
            log_action("СМЕНА ВЛАДЕЛЬЦА", f"Участок передан от {old_fio} к {new_fio}")
            QMessageBox.information(self, "Успех", "Владелец изменен. Данные старого сохранены в истории.")
            self.accept()

    def delete_owner(self):
        reply = QMessageBox.question(self, 'Удаление', 'Вы уверены, что хотите удалить этого собственника?\nВсе его данные, участок, платежи и история будут удалены!', 
                                     QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
        if reply == QMessageBox.StandardButton.Yes:
            conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
            cursor.execute("SELECT id FROM Plots WHERE owner_id = ?", (self.owner_id,))
            plot_row = cursor.fetchone()
            if plot_row:
                plot_id = plot_row[0]
                cursor.execute("DELETE FROM Ownership_History WHERE plot_id = ?", (plot_id,))
            
            cursor.execute("DELETE FROM Plots WHERE owner_id = ?", (self.owner_id,))
            cursor.execute("DELETE FROM Accruals WHERE owner_id = ?", (self.owner_id,))
            cursor.execute("DELETE FROM Payments WHERE owner_id = ?", (self.owner_id,))
            cursor.execute("DELETE FROM Owners WHERE id = ?", (self.owner_id,))
            
            conn.commit(); conn.close()
            log_action("УДАЛЕНИЕ", f"Удален собственник ID {self.owner_id} ({self.fio_input.text()})")
            QMessageBox.information(self, "Успех", "Собственник удален.")
            self.accept()

    def load_finances(self):
        conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
        cursor.execute("SELECT id, year, amount, description FROM Accruals WHERE owner_id = ?", (self.owner_id,)); accruals = cursor.fetchall()
        self.current_accrued = sum(a[2] for a in accruals)
        cursor.execute("SELECT id, pay_date, amount, bank, method, comment FROM Payments WHERE owner_id = ?", (self.owner_id,)); payments = cursor.fetchall()
        self.current_paid = sum(p[2] for p in payments)
        conn.close()
        
        balance = self.current_accrued - self.current_paid
        if balance > 0: self.balance_label.setText(f"Начислено: {self.current_accrued:.2f} | Оплачено: {self.current_paid:.2f} | ДОЛГ: {balance:.2f}"); self.balance_label.setStyleSheet("font-size: 18px; font-weight: bold; color: #EF4444;")
        elif balance < 0: self.balance_label.setText(f"Начислено: {self.current_accrued:.2f} | Оплачено: {self.current_paid:.2f} | ПЕРЕПЛАТА: {abs(balance):.2f}"); self.balance_label.setStyleSheet("font-size: 18px; font-weight: bold; color: #10B981;")
        else: self.balance_label.setText(f"Начислено: {self.current_accrued:.2f} | Оплачено: {self.current_paid:.2f} | Долгов нет."); self.balance_label.setStyleSheet("font-size: 18px; font-weight: bold; color: #6B7280;")
            
        all_ops = []
        for a in accruals: all_ops.append((f"01.01.{a[1]}", "Начисление", a[2], a[3], f"acc_{a[0]}"))
        for p in payments: all_ops.append((p[1], "Оплата", p[2], f"{p[3]} | {p[4]} | {p[5]}", f"pay_{p[0]}"))
        def parse_date(d_str):
            try: return datetime.strptime(d_str, "%d.%m.%Y")
            except: return datetime.min
        all_ops.sort(key=lambda x: parse_date(x[0]), reverse=True)
        
        self.transactions_table.setRowCount(0)
        for row_idx, row_data in enumerate(all_ops):
            self.transactions_table.insertRow(row_idx)
            for col_idx in range(4):
                value = row_data[col_idx]
                item = QTableWidgetItem(f"{value:.2f}" if col_idx == 2 else str(value))
                if col_idx == 0: item.setData(Qt.ItemDataRole.UserRole, row_data[4])
                if col_idx == 1: item.setForeground(Qt.GlobalColor.red if value == "Начисление" else Qt.GlobalColor.darkGreen)
                self.transactions_table.setItem(row_idx, col_idx, item)

    def print_receipt(self):
        try:
            debt = self.current_accrued - self.current_paid
            if debt <= 0:
                QMessageBox.information(self, "Информация", "У собственника нет задолженности. Квитанция не требуется.")
                return

            conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
            cursor.execute("""SELECT o.fio, p.plot_number, p.street, p.cadastral_number, o.phone 
                              FROM Owners o LEFT JOIN Plots p ON o.id = p.owner_id WHERE o.id=?""", (self.owner_id,))
            data = cursor.fetchone()
            conn.close()
            
            if not data: return
            fio, plot_num, street, cadastral, phone = data

            html = f"""
            <html>
            <head>
            <style>
                body {{ font-family: Arial, sans-serif; margin: 20px; font-size: 16pt; color: #000; }}
                .header {{ text-align: center; margin-bottom: 30px; }}
                .header h1 {{ margin: 0; font-size: 24pt; font-weight: bold; }}
                .header p {{ margin: 10px 0; font-size: 14pt; color: #333; }}
                .table {{ width: 100%; border-collapse: collapse; margin-top: 20px; }}
                .table td, .table th {{ border: 1px solid #000; padding: 12px; text-align: left; font-size: 16pt; }}
                .table th {{ background-color: #f0f0f0; width: 40%; }}
                .total {{ font-size: 22pt; font-weight: bold; text-align: right; margin-top: 30px; }}
                .footer {{ margin-top: 50px; text-align: center; font-size: 14pt; color: #555; }}
            </style>
            </head>
            <body>
                <div class="header">
                    <h1>КВИТАНЦИЯ НА ОПЛАТУ ВЗНОСОВ СНТ</h1>
                    <p>Сформирована: {datetime.now().strftime('%d.%m.%Y')}</p>
                </div>
                <table class="table">
                    <tr><th>Собственник (ФИО)</th><td>{fio}</td></tr>
                    <tr><th>Номер участка</th><td>{plot_num} ({street})</td></tr>
                    <tr><th>Кадастровый номер</th><td>{cadastral}</td></tr>
                    <tr><th>Телефон</th><td>{phone if phone else '-'}</td></tr>
                </table>
                <table class="table" style="margin-top: 20px;">
                    <tr><th>Назначение платежа</th><th>Сумма (руб.)</th></tr>
                    <tr><td>Погашение задолженности по взносам СНТ</td><td>{debt:.2f}</td></tr>
                </table>
                <div class="total">ИТОГО К ОПЛАТЕ: {debt:.2f} руб.</div>
                <div class="footer">
                    Оплату необходимо произвести в течение 10 дней.<br>
                    Назначение платежа: Членский взнос.
                </div>
            </body>
            </html>
            """

            self.print_doc = QTextDocument()
            self.print_doc.setHtml(html)
            
            printer = QPrinter(QPrinter.PrinterMode.HighResolution)
            printer.setPageSize(QPageSize(QPageSize.PageSizeId.A4))
            printer.setPageMargins(QMarginsF(15, 15, 15, 15), QPageLayout.Unit.Millimeter)
            
            preview = QPrintPreviewDialog(printer, self)
            preview.paintRequested.connect(self.print_doc.print)
            preview.exec()
            
        except Exception as e:
            QMessageBox.critical(self, "Ошибка печати", f"Не удалось открыть окно печати:\n{str(e)}")

    def show_finance_menu(self, pos):
        item = self.transactions_table.itemAt(pos)
        if not item: return
        menu = QMenu()
        delete_action = menu.addAction("Удалить операцию")
        if menu.exec(self.transactions_table.mapToGlobal(pos)) == delete_action:
            row = item.row()
            op_id_data = self.transactions_table.item(row, 0).data(Qt.ItemDataRole.UserRole)
            if QMessageBox.question(self, 'Удаление', 'Удалить?', QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) == QMessageBox.StandardButton.Yes:
                conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
                action_desc = ""
                if op_id_data.startswith("acc_"):
                    real_id = op_id_data.split("_")[1]
                    cursor.execute("DELETE FROM Accruals WHERE id = ?", (real_id,))
                    action_desc = f"Удалено начисление ID {real_id}"
                elif op_id_data.startswith("pay_"):
                    real_id = op_id_data.split("_")[1]
                    cursor.execute("DELETE FROM Payments WHERE id = ?", (real_id,))
                    action_desc = f"Удален платеж ID {real_id}"
                conn.commit(); conn.close()
                
                if action_desc:
                    log_action("УДАЛЕНИЕ", action_desc)
                self.load_finances()

    def add_payment(self):
        if PaymentDialog(self.owner_id, self).exec(): self.load_finances()
    def add_accrual(self):
        if AccrualDialog(self.owner_id, self).exec(): self.load_finances()

    def load_history(self):
        conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
        cursor.execute("SELECT id FROM Plots WHERE owner_id = ?", (self.owner_id,)); plot_row = cursor.fetchone()
        if plot_row:
            cursor.execute("SELECT id, old_fio, start_date, end_date, old_owner_id FROM Ownership_History WHERE plot_id = ?", (plot_row[0],)); history = cursor.fetchall()
            self.history_table.setRowCount(0)
            for row_idx, row_data in enumerate(history):
                self.history_table.insertRow(row_idx)
                for col_idx in range(3):
                    item = QTableWidgetItem(str(row_data[col_idx+1]))
                    if col_idx == 0: 
                        item.setData(Qt.ItemDataRole.UserRole, row_data[4])
                        item.setData(Qt.ItemDataRole.UserRole + 1, row_data[0])
                    self.history_table.setItem(row_idx, col_idx, item)
        conn.close()

    def open_old_owner_profile(self, row, column):
        item = self.history_table.item(row, 0)
        if item:
            old_owner_id = item.data(Qt.ItemDataRole.UserRole)
            if old_owner_id:
                OwnerProfileWindow(int(old_owner_id), self).exec()
                self.load_history()

    def show_history_menu(self, pos):
        item = self.history_table.itemAt(pos)
        if not item: return
        menu = QMenu()
        delete_action = menu.addAction("Удалить из истории")
        if menu.exec(self.history_table.mapToGlobal(pos)) == delete_action:
            row = item.row()
            hist_id = self.history_table.item(row, 0).data(Qt.ItemDataRole.UserRole + 1)
            if QMessageBox.question(self, 'Удаление', 'Удалить запись из истории владения?', QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) == QMessageBox.StandardButton.Yes:
                conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
                cursor.execute("DELETE FROM Ownership_History WHERE id = ?", (hist_id,))
                conn.commit(); conn.close()
                log_action("УДАЛЕНИЕ", f"Удалена запись из истории владения ID {hist_id}")
                self.load_history()

    def export_to_excel(self):
        file_path, _ = QFileDialog.getSaveFileName(self, "Сохранить отчет", f"Счет_{self.fio_input.text()}.xlsx", "Excel Files (*.xlsx)")
        if not file_path: return
        try:
            wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Финансовый отчет"
            ws["A1"] = f"Финансовый отчет: {self.fio_input.text()}"; ws["A1"].font = Font(bold=True, size=14)
            ws["A3"] = "Всего начислено:"; ws["B3"] = self.current_accrued
            ws["A4"] = "Всего оплачено:"; ws["B4"] = self.current_paid
            ws["A5"] = "Текущий баланс:"; ws["B5"] = self.current_accrued - self.current_paid
            ws.append([]); ws.append(["Дата / Год", "Тип операции", "Сумма", "Детали"])
            for col in range(1, 5): ws.cell(row=ws.max_row, column=col).font = Font(bold=True)
            for row in range(self.transactions_table.rowCount()):
                row_data = [self.transactions_table.item(row, col).text() if self.transactions_table.item(row, col) else "" for col in range(4)]
                ws.append(row_data)
            for col_idx, col in enumerate(ws.columns, 1):
                max_length = max((len(str(cell.value)) for cell in col if cell.value), default=0)
                ws.column_dimensions[get_column_letter(col_idx)].width = max_length + 2
            wb.save(file_path); QMessageBox.information(self, "Успех", "Отчет сохранен!")
        except Exception as e: QMessageBox.critical(self, "Ошибка", str(e))


# --- ГЛАВНОЕ ОКНО ---
class LoginWindow(QWidget):
    def __init__(self, on_login_success):
        super().__init__()
        self.on_login_success = on_login_success
        self.setWindowTitle("Авторизация")
        self.setFixedSize(400, 300)
        self.setStyleSheet("background-color: #F3F4F6; font-family: 'Segoe UI', Arial;")
        layout = QVBoxLayout(self); layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        title = QLabel("Вход в систему"); title.setStyleSheet("font-size: 24px; font-weight: bold; margin-bottom: 20px; color: #111827;")
        self.login_input = QLineEdit(placeholderText="Логин"); self.login_input.setStyleSheet("padding: 10px; border: 1px solid #D1D5DB; border-radius: 5px; font-size: 14px;")
        self.password_input = QLineEdit(placeholderText="Пароль"); self.password_input.setEchoMode(QLineEdit.EchoMode.Password); self.password_input.setStyleSheet("padding: 10px; border: 1px solid #D1D5DB; border-radius: 5px; margin-top: 10px; font-size: 14px;")
        self.password_input.returnPressed.connect(self.attempt_login)
        btn_login = QPushButton("Войти"); btn_login.setStyleSheet("background-color: #3B82F6; color: white; padding: 10px; border-radius: 5px; margin-top: 20px; font-weight: bold; font-size: 14px;"); btn_login.clicked.connect(self.attempt_login)
        layout.addWidget(title); layout.addWidget(self.login_input); layout.addWidget(self.password_input); layout.addWidget(btn_login)

    def attempt_login(self):
        if check_login(self.login_input.text(), self.password_input.text()):
            self.on_login_success(); self.close()
        else: QMessageBox.warning(self, "Ошибка", "Неверный логин или пароль!")

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Реестр собственников СНТ")
        self.resize(1280, 800)
        self.apply_theme()
        
        if get_setting("fullscreen", "0") == "1": self.showFullScreen()

        central_widget = QWidget(); self.setCentralWidget(central_widget)
        main_layout = QHBoxLayout(central_widget); main_layout.setContentsMargins(0, 0, 0, 0); main_layout.setSpacing(0)

        # --- ЛЕВОЕ МЕНЮ ---
        self.sidebar = QFrame(); self.sidebar.setFixedWidth(250); self.sidebar.setObjectName("sidebar")
        sidebar_layout = QVBoxLayout(self.sidebar); sidebar_layout.setAlignment(Qt.AlignmentFlag.AlignTop); sidebar_layout.setContentsMargins(0, 0, 0, 0)
        
        menu_title = QLabel("  МЕНЮ"); menu_title.setObjectName("menuTitle")
        menu_title.setContentsMargins(10, 20, 10, 20)
        sidebar_layout.addWidget(menu_title)
        
        self.btn_home = QPushButton("Главная")
        self.btn_list = QPushButton("Полный список")
        self.btn_log = QPushButton("Журнал изменений")
        self.btn_settings = QPushButton("Настройки")
        
        self.menu_buttons = [self.btn_home, self.btn_list, self.btn_log, self.btn_settings]
        for btn in self.menu_buttons:
            btn.setObjectName("menuBtn"); btn.setCursor(Qt.CursorShape.PointingHandCursor); sidebar_layout.addWidget(btn)
        
        self.btn_home.clicked.connect(lambda: self.switch_page(0, self.btn_home))
        self.btn_list.clicked.connect(lambda: self.switch_page(1, self.btn_list))
        self.btn_log.clicked.connect(lambda: self.switch_page(2, self.btn_log))
        self.btn_settings.clicked.connect(lambda: self.switch_page(3, self.btn_settings))

        # --- ПРАВАЯ ЧАСТЬ (Контент + Верхняя панель) ---
        right_content = QWidget()
        right_layout = QVBoxLayout(right_content)
        right_layout.setContentsMargins(0, 0, 0, 0)
        right_layout.setSpacing(0)

        # Верхняя панель (Header) с крестиком
        header_panel = QWidget()
        header_layout = QHBoxLayout(header_panel)
        header_layout.setContentsMargins(0, 10, 15, 0)
        
        btn_exit = QPushButton("✕")
        btn_exit.setObjectName("exitBtn")
        btn_exit.setFixedSize(35, 35)
        btn_exit.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_exit.clicked.connect(self.close)
        
        header_layout.addStretch()
        header_layout.addWidget(btn_exit)
        
        right_layout.addWidget(header_panel)

        # --- ОБЛАСТЬ КОНТЕНТА (QStackedWidget) ---
        self.stacked_widget = QStackedWidget()
        
        # Страница 0: Главная (Поиск)
        self.page_home = QWidget()
        home_layout = QVBoxLayout(self.page_home); home_layout.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignHCenter); home_layout.setContentsMargins(50, 60, 50, 50)
        
        welcome_label = QLabel("Приветствую вас...\nКого хотите найти?"); welcome_label.setAlignment(Qt.AlignmentFlag.AlignCenter); welcome_label.setObjectName("welcomeLabel")
        
        search_layout = QHBoxLayout(); search_layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.search_input = QLineEdit(placeholderText="Введите ФИО, ID или номер участка..."); self.search_input.setFixedSize(600, 60); self.search_input.setObjectName("searchInput"); self.search_input.returnPressed.connect(self.perform_search_home)
        btn_search = QPushButton("Найти"); btn_search.setFixedSize(120, 60); btn_search.setObjectName("searchBtn"); btn_search.setCursor(Qt.CursorShape.PointingHandCursor); btn_search.clicked.connect(self.perform_search_home)
        search_layout.addWidget(self.search_input); search_layout.addWidget(btn_search)
        
        self.home_results_table = QTableWidget(); self.home_results_table.setColumnCount(4); self.home_results_table.setHorizontalHeaderLabels(["ID", "ФИО", "Участок №", "Кадастровый номер"])
        self.home_results_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.home_results_table.setMinimumWidth(800); self.home_results_table.setMinimumHeight(300); self.home_results_table.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        self.home_results_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers); self.home_results_table.cellDoubleClicked.connect(self.open_profile_from_home); self.home_results_table.hide() 
        
        home_layout.addWidget(welcome_label); home_layout.addSpacing(30); home_layout.addLayout(search_layout); home_layout.addSpacing(40); home_layout.addWidget(self.home_results_table, alignment=Qt.AlignmentFlag.AlignHCenter)
        
        # Страница 1: Список
        self.page_list = QWidget()
        list_layout = QVBoxLayout(self.page_list); list_layout.setContentsMargins(40, 40, 40, 40)
        
        top_panel = QHBoxLayout()
        lbl_list = QLabel("Полный список собственников"); lbl_list.setObjectName("pageTitle")
        btn_export_debtors = QPushButton("Экспорт должников"); btn_export_debtors.setObjectName("debtorsBtn"); btn_export_debtors.setCursor(Qt.CursorShape.PointingHandCursor); btn_export_debtors.clicked.connect(self.export_debtors)
        btn_add = QPushButton("+ Добавить собственника"); btn_add.setObjectName("addBtn"); btn_add.setCursor(Qt.CursorShape.PointingHandCursor); btn_add.clicked.connect(self.open_add_owner)
        
        top_panel.addWidget(lbl_list); top_panel.addStretch(); top_panel.addWidget(btn_export_debtors); top_panel.addWidget(btn_add)
        
        self.list_table = QTableWidget(); self.list_table.setColumnCount(4); self.list_table.setHorizontalHeaderLabels(["ID", "ФИО", "Участок №", "Кадастровый номер"])
        self.list_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch); self.list_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers); self.list_table.cellDoubleClicked.connect(self.open_profile_from_list)
        list_layout.addLayout(top_panel); list_layout.addWidget(self.list_table, 1)
        
        # Страница 2: Журнал
        self.page_log = QWidget()
        log_layout = QVBoxLayout(self.page_log); log_layout.setContentsMargins(40, 40, 40, 40)
        
        top_log_panel = QHBoxLayout()
        lbl_log = QLabel("Последние изменения (Журнал действий)"); lbl_log.setObjectName("pageTitle")
        btn_clear_log = QPushButton("Очистить историю")
        btn_clear_log.setStyleSheet("background-color: #EF4444; color: white; padding: 10px 20px; border-radius: 5px; font-weight: bold;")
        btn_clear_log.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_clear_log.clicked.connect(self.clear_logs)
        top_log_panel.addWidget(lbl_log)
        top_log_panel.addStretch()
        top_log_panel.addWidget(btn_clear_log)
        
        self.log_table = QTableWidget(); self.log_table.setColumnCount(4); self.log_table.setHorizontalHeaderLabels(["Дата и время", "Пользователь", "Тип действия", "Описание"])
        self.log_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch); self.log_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        
        log_layout.addLayout(top_log_panel); log_layout.addWidget(self.log_table)
        
        # Страница 3: Настройки
        self.page_settings = QWidget()
        settings_layout = QVBoxLayout(self.page_settings); settings_layout.setContentsMargins(40, 40, 40, 40)
        lbl_settings = QLabel("Настройки"); lbl_settings.setObjectName("pageTitle")
        self.settings_tabs = QTabWidget()
        
        tab_general = QWidget(); gen_form = QFormLayout(tab_general)
        self.fee_input = QDoubleSpinBox(); self.fee_input.setMaximum(9999999.99); self.fee_input.setSuffix(" руб."); self.fee_input.setValue(float(get_setting("annual_fee", "5000")))
        btn_save_fee = QPushButton("Сохранить взнос"); btn_save_fee.clicked.connect(self.save_fee)
        gen_form.addRow("Годовой взнос (по умолчанию):", self.fee_input); gen_form.addRow(btn_save_fee)
        
        tab_theme = QWidget(); theme_layout = QVBoxLayout(tab_theme)
        self.theme_combo = QComboBox(); self.theme_combo.addItems(["Светлая", "Темная"]); self.theme_combo.setCurrentText("Темная" if get_setting("theme") == "dark" else "Светлая")
        self.fullscreen_check = QCheckBox("Полноэкранный режим"); self.fullscreen_check.setChecked(get_setting("fullscreen", "0") == "1")
        btn_save_theme = QPushButton("Применить настройки"); btn_save_theme.clicked.connect(self.save_theme)
        theme_layout.addWidget(QLabel("Цветовая тема:")); theme_layout.addWidget(self.theme_combo); theme_layout.addWidget(self.fullscreen_check); theme_layout.addWidget(btn_save_theme); theme_layout.addStretch()
        
        tab_security = QWidget(); sec_layout = QFormLayout(tab_security)
        self.old_pass = QLineEdit(); self.old_pass.setEchoMode(QLineEdit.EchoMode.Password)
        self.new_pass = QLineEdit(); self.new_pass.setEchoMode(QLineEdit.EchoMode.Password)
        btn_change_pass = QPushButton("Сменить пароль"); btn_change_pass.clicked.connect(self.change_password)
        self.new_login = QLineEdit(); btn_change_login = QPushButton("Сменить логин"); btn_change_login.clicked.connect(self.change_login)
        sec_layout.addRow("Старый пароль:", self.old_pass); sec_layout.addRow("Новый пароль:", self.new_pass); sec_layout.addRow(btn_change_pass)
        sec_layout.addRow(QLabel("")) 
        sec_layout.addRow("Новый логин:", self.new_login); sec_layout.addRow(btn_change_login)

        self.settings_tabs.addTab(tab_general, "Общие"); self.settings_tabs.addTab(tab_theme, "Внешний вид"); self.settings_tabs.addTab(tab_security, "Безопасность")
        settings_layout.addWidget(lbl_settings); settings_layout.addWidget(self.settings_tabs)
        
        self.stacked_widget.addWidget(self.page_home); self.stacked_widget.addWidget(self.page_list); self.stacked_widget.addWidget(self.page_log); self.stacked_widget.addWidget(self.page_settings)
        
        right_layout.addWidget(self.stacked_widget)
        
        main_layout.addWidget(self.sidebar)
        main_layout.addWidget(right_content)
        
        self.switch_page(0, self.btn_home)
        
    def apply_theme(self):
        theme = get_setting("theme", "light")
        if theme == "dark":
            self.setStyleSheet("""
                QMainWindow, QDialog, QWidget { background-color: #111827; color: #F9FAFB; font-family: 'Segoe UI', Arial; }
                QLineEdit, QTextEdit, QComboBox, QSpinBox, QDoubleSpinBox, QDateEdit { background-color: #1F2937; color: white; border: 1px solid #374151; padding: 5px; border-radius: 4px; }
                QTableWidget { background-color: #1F2937; color: white; gridline-color: #374151; alternate-background-color: #111827; border: 1px solid #374151; }
                QHeaderView::section { background-color: #374151; color: white; padding: 5px; border: 1px solid #4B5563; font-weight: bold; }
                QTableCornerButton::section { background-color: #374151; border: none; }
                QTableWidget QHeaderView::section:vertical { background-color: #374151; color: white; border: none; }
                QTabWidget::pane { border: 1px solid #374151; }
                QTabBar::tab { background-color: #1F2937; color: #9CA3AF; padding: 8px 15px; }
                QTabBar::tab:selected { background-color: #374151; color: white; font-weight: bold; }
                QGroupBox { border: 1px solid #374151; margin-top: 10px; padding-top: 15px; border-radius: 5px; }
                QGroupBox::title { subcontrol-origin: margin; subcontrol-position: top left; padding: 0 5px; color: #9CA3AF; }
                #sidebar { background-color: #0F172A; border-right: 1px solid #1F2937; }
                #menuTitle { color: #9CA3AF; font-size: 14px; font-weight: bold; padding: 0px; letter-spacing: 1px; }
                #exitBtn { background-color: transparent; color: #6B7280; font-size: 20px; font-weight: bold; border: none; border-radius: 5px; }
                #exitBtn:hover { background-color: #EF4444; color: white; }
                #menuBtn { text-align: left; padding: 15px; font-size: 15px; background-color: transparent; border: none; color: #D1D5DB; border-left: 4px solid transparent; }
                #menuBtn:hover { background-color: #1E293B; color: white; }
                #menuBtn[active="true"] { background-color: #1E293B; border-left: 4px solid #3B82F6; color: white; font-weight: bold; }
                #welcomeLabel { font-size: 36px; font-weight: bold; color: #F9FAFB; }
                #pageTitle { font-size: 26px; font-weight: bold; color: #F9FAFB; }
                #searchInput { padding: 15px; font-size: 18px; border-radius: 30px; border: 2px solid #374151; background-color: #1F2937; color: white; }
                #searchBtn { font-size: 18px; background-color: #3B82F6; color: white; border-radius: 30px; font-weight: bold; }
                #addBtn { background-color: #3B82F6; color: white; padding: 10px 20px; border-radius: 5px; font-weight: bold; }
                #debtorsBtn { background-color: #EF4444; color: white; padding: 10px 20px; border-radius: 5px; font-weight: bold; margin-right: 10px; }
                QScrollBar:vertical { background: #1F2937; width: 10px; } QScrollBar::handle:vertical { background: #4B5563; border-radius: 5px; }
                QScrollBar:horizontal { background: #1F2937; height: 10px; } QScrollBar::handle:horizontal { background: #4B5563; border-radius: 5px; }
                QScrollArea { border: none; }
            """)
        else:
            self.setStyleSheet("""
                QMainWindow, QDialog, QWidget { background-color: #F3F4F6; color: #111827; font-family: 'Segoe UI', Arial; }
                QLineEdit, QTextEdit, QComboBox, QSpinBox, QDoubleSpinBox, QDateEdit { background-color: white; color: black; border: 1px solid #D1D5DB; padding: 5px; border-radius: 4px; }
                QTableWidget { background-color: white; color: black; gridline-color: #E5E7EB; alternate-background-color: #F9FAFB; border: 1px solid #D1D5DB; }
                QHeaderView::section { background-color: #E5E7EB; color: #374151; padding: 5px; border: 1px solid #D1D5DB; font-weight: bold; }
                QTableCornerButton::section { background-color: #E5E7EB; border: none; }
                QTableWidget QHeaderView::section:vertical { background-color: #E5E7EB; color: #374151; border: none; }
                QTabWidget::pane { border: 1px solid #D1D5DB; background-color: white; border-radius: 5px; }
                QTabBar::tab { background-color: #E5E7EB; color: #4B5563; padding: 8px 15px; border-top-left-radius: 5px; border-top-right-radius: 5px;}
                QTabBar::tab:selected { background-color: white; color: #111827; font-weight: bold; }
                QGroupBox { border: 1px solid #D1D5DB; margin-top: 10px; padding-top: 15px; background-color: white; border-radius: 8px; }
                QGroupBox::title { subcontrol-origin: margin; subcontrol-position: top left; padding: 0 5px; color: #6B7280; font-weight: bold;}
                #sidebar { background-color: #1F2937; border-right: none; }
                #menuTitle { color: #374151; font-size: 14px; font-weight: bold; padding: 0px; letter-spacing: 1px; }
                #exitBtn { background-color: transparent; color: #6B7280; font-size: 20px; font-weight: bold; border: none; border-radius: 5px; }
                #exitBtn:hover { background-color: #EF4444; color: white; }
                #menuBtn { text-align: left; padding: 15px; font-size: 15px; background-color: transparent; border: none; color: #D1D5DB; border-left: 4px solid transparent; }
                #menuBtn:hover { background-color: #374151; color: white; }
                #menuBtn[active="true"] { background-color: #374151; border-left: 4px solid #3B82F6; color: white; font-weight: bold; }
                #welcomeLabel { font-size: 36px; font-weight: bold; color: #1F2937; }
                #pageTitle { font-size: 26px; font-weight: bold; color: #1F2937; }
                #searchInput { padding: 15px; font-size: 18px; border-radius: 30px; border: 2px solid #D1D5DB; background-color: white; color: black; }
                #searchInput:focus { border: 2px solid #3B82F6; }
                #searchBtn { font-size: 18px; background-color: #10B981; color: white; border-radius: 30px; font-weight: bold; }
                #addBtn { background-color: #3B82F6; color: white; padding: 10px 20px; border-radius: 5px; font-weight: bold; }
                #debtorsBtn { background-color: #EF4444; color: white; padding: 10px 20px; border-radius: 5px; font-weight: bold; margin-right: 10px; }
                QScrollArea { border: none; background-color: transparent; }
            """)

    def switch_page(self, index, active_btn):
        self.stacked_widget.setCurrentIndex(index)
        for btn in self.menu_buttons:
            btn.setProperty("active", "false"); btn.style().unpolish(btn); btn.style().polish(btn)
        active_btn.setProperty("active", "true"); active_btn.style().unpolish(active_btn); active_btn.style().polish(active_btn)
        
        if index == 1: self.load_all_list()
        elif index == 2: self.load_logs()

    def open_add_owner(self):
        if AddOwnerDialog(self).exec():
            self.load_all_list()
            QMessageBox.information(self, "Успех", "Новый собственник добавлен!")

    def load_all_list(self):
        results = search_owners("") 
        self.list_table.setRowCount(0)
        for row_idx, row_data in enumerate(results):
            self.list_table.insertRow(row_idx)
            for col_idx, value in enumerate(row_data):
                self.list_table.setItem(row_idx, col_idx, QTableWidgetItem(str(value) if value else ""))

    def export_debtors(self):
        conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
        sql = """
            SELECT o.fio, p.plot_number, p.cadastral_number, o.phone,
                   COALESCE((SELECT SUM(amount) FROM Accruals WHERE owner_id = o.id), 0) as total_accrued,
                   COALESCE((SELECT SUM(amount) FROM Payments WHERE owner_id = o.id), 0) as total_paid
            FROM Owners o INNER JOIN Plots p ON o.id = p.owner_id
        """
        cursor.execute(sql)
        all_owners = cursor.fetchall()
        conn.close()
        
        debtors = []
        for row in all_owners:
            debt = row[4] - row[5]
            if debt > 0:
                debtors.append((row[0], row[1], row[2], row[3], debt))
                
        if not debtors:
            QMessageBox.information(self, "Информация", "Отлично! Должников не найдено.")
            return
            
        file_path, _ = QFileDialog.getSaveFileName(self, "Сохранить список должников", "Должники_СНТ.xlsx", "Excel Files (*.xlsx)")
        if not file_path: return
        
        try:
            wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Должники"
            ws["A1"] = "СПИСОК ДОЛЖНИКОВ СНТ"; ws["A1"].font = Font(bold=True, size=14)
            ws.merge_cells('A1:E1'); ws['A1'].alignment = Alignment(horizontal='center')
            
            ws.append(["ФИО", "Участок №", "Кадастровый номер", "Телефон", "Сумма долга"])
            for col in range(1, 6): ws.cell(row=2, column=col).font = Font(bold=True)
            
            for d in debtors:
                ws.append([d[0], d[1], d[2], d[3], d[4]])
                
            for col_idx, col in enumerate(ws.columns, 1):
                max_length = max((len(str(cell.value)) for cell in col if cell.value), default=0)
                ws.column_dimensions[get_column_letter(col_idx)].width = max_length + 2
                
            wb.save(file_path)
            log_action("ЭКСПОРТ", "Сформирован список должников")
            QMessageBox.information(self, "Успех", f"Список должников сохранен!\nНайдено должников: {len(debtors)}")
        except Exception as e:
            QMessageBox.critical(self, "Ошибка", str(e))

    def clear_logs(self):
        if QMessageBox.question(self, 'Очистка', 'Вы уверены, что хотите полностью очистить журнал действий?', 
                                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) == QMessageBox.StandardButton.Yes:
            conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
            cursor.execute("DELETE FROM Audit_Log")
            conn.commit(); conn.close()
            self.load_logs()

    def load_logs(self):
        conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
        cursor.execute("SELECT action_time, admin_login, action_type, description FROM Audit_Log ORDER BY id DESC LIMIT 200")
        logs = cursor.fetchall(); conn.close()
        self.log_table.setRowCount(0)
        for row_idx, row_data in enumerate(logs):
            self.log_table.insertRow(row_idx)
            for col_idx, value in enumerate(row_data):
                item = QTableWidgetItem(str(value))
                if col_idx == 2:
                    if "ДОБАВЛЕНИЕ" in value or "СМЕНА" in value: item.setForeground(Qt.GlobalColor.darkGreen)
                    elif "УДАЛЕНИЕ" in value: item.setForeground(Qt.GlobalColor.red)
                self.log_table.setItem(row_idx, col_idx, item)

    def perform_search_home(self):
        query = self.search_input.text().strip()
        if not query:
            self.home_results_table.hide(); return
        results = search_owners(query)
        self.home_results_table.setRowCount(0)
        for row_idx, row_data in enumerate(results):
            self.home_results_table.insertRow(row_idx)
            for col_idx, value in enumerate(row_data):
                self.home_results_table.setItem(row_idx, col_idx, QTableWidgetItem(str(value) if value else ""))
        self.home_results_table.show()

    def open_profile_from_home(self, row, column):
        item = self.home_results_table.item(row, 0)
        if item: OwnerProfileWindow(int(item.text()), self).exec()

    def open_profile_from_list(self, row, column):
        item = self.list_table.item(row, 0)
        if item: 
            OwnerProfileWindow(int(item.text()), self).exec()
            self.load_all_list() 

    def save_fee(self):
        save_setting("annual_fee", str(self.fee_input.value()))
        log_action("НАСТРОЙКИ", f"Изменен годовой взнос на {self.fee_input.value()}")
        QMessageBox.information(self, "Успех", "Настройки сохранены!")

    def save_theme(self):
        theme_val = "dark" if self.theme_combo.currentText() == "Темная" else "light"
        save_setting("theme", theme_val)
        is_fullscreen = "1" if self.fullscreen_check.isChecked() else "0"
        save_setting("fullscreen", is_fullscreen)
        self.apply_theme()
        if self.fullscreen_check.isChecked(): self.showFullScreen()
        else: self.showNormal()

    def change_password(self):
        old = self.old_pass.text(); new = self.new_pass.text()
        if not old or not new:
            QMessageBox.warning(self, "Ошибка", "Заполните оба поля!"); return
        current_login = get_admin_login()
        if check_login(current_login, old):
            conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
            salt = os.urandom(16).hex()
            pwd_hash = hashlib.pbkdf2_hmac('sha256', new.encode(), salt.encode(), 100000).hex()
            cursor.execute("UPDATE Admins SET password_hash=?, salt=? WHERE login=?", (pwd_hash, salt, current_login))
            conn.commit(); conn.close()
            log_action("БЕЗОПАСНОСТЬ", "Изменен пароль администратора")
            QMessageBox.information(self, "Успех", "Пароль изменен!")
            self.old_pass.clear(); self.new_pass.clear()
        else:
            QMessageBox.warning(self, "Ошибка", "Неверный старый пароль!")

    def change_login(self):
        new_login = self.new_login.text().strip()
        if not new_login:
            QMessageBox.warning(self, "Ошибка", "Введите новый логин!"); return
        current_login = get_admin_login()
        conn = sqlite3.connect(DB_NAME); cursor = conn.cursor()
        cursor.execute("UPDATE Admins SET login=? WHERE login=?", (new_login, current_login))
        conn.commit(); conn.close()
        log_action("БЕЗОПАСНОСТЬ", f"Изменен логин администратора на {new_login}")
        QMessageBox.information(self, "Успех", "Логин изменен!")
        self.new_login.clear()

if __name__ == '__main__':
    init_db()
    app = QApplication(sys.argv)
    def show_main_window():
        global main_window
        main_window = MainWindow(); main_window.show()
    login_window = LoginWindow(on_login_success=show_main_window)
    login_window.show()
    sys.exit(app.exec())
