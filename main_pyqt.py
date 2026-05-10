import sys
import os
from datetime import datetime
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QPushButton, QStackedWidget, QTableWidget, QTableWidgetItem,
    QHeaderView, QLineEdit, QTextEdit, QCheckBox, QComboBox, QDialog,
    QDialogButtonBox, QFormLayout, QMessageBox, QFrame, QGroupBox, QFileDialog
)
from PyQt6.QtCore import Qt, QRegularExpression
from PyQt6.QtGui import QRegularExpressionValidator
import database as db
from openpyxl import Workbook
from openpyxl.styles import Font
from firebase_sync import sync_all_to_firebase   # <-- добавлено

# ================== ЭКСПОРТ ==================



def export_table_to_excel(parent_widget, data, headers, default_filename):
    path, _ = QFileDialog.getSaveFileName(parent_widget, "Сохранить Excel", default_filename, "Excel files (*.xlsx)")
    if not path:
        return
    wb = Workbook()
    ws = wb.active
    ws.title = "Данные"
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True)
    for row_idx, row_data in enumerate(data, 2):
        for col_idx, value in enumerate(row_data, 1):
            ws.cell(row=row_idx, column=col_idx, value=value)
    wb.save(path)
    QMessageBox.information(parent_widget, "Успех", f"Экспортировано в {path}")

# ================== SIDEBAR ==================
class SideBar(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("sidebar")
        layout = QVBoxLayout()
        layout.setContentsMargins(0, 20, 0, 20)
        layout.setSpacing(5)
        self.logo = QLabel("AMK Декоративные покрытия")
        self.logo.setObjectName("logo")
        self.logo.setWordWrap(True)
        layout.addWidget(self.logo)
        self.nav_buttons = []
        nav_items = [
            (" Dashboard", 0),
            (" Клиенты", 1),
            (" Заказы", 2),
            (" Бригады", 3),
            (" История заказов", 4),
        ]
        for text, index in nav_items:
            btn = QPushButton(text)
            btn.setProperty("nav", True)
            btn.setCheckable(True)
            btn.clicked.connect(lambda checked, idx=index: parent.switch_page(idx))
            layout.addWidget(btn)
            self.nav_buttons.append(btn)
        layout.addStretch()
        self.setLayout(layout)
        self.setFixedWidth(280)
        # Кнопка выхода (красная)
        self.logout_btn = QPushButton("🚪 Выход")
        self.logout_btn.setProperty("nav", True)
        self.logout_btn.setStyleSheet("""
            QPushButton {
                text-align: left;
                padding: 12px 20px;
                background-color: transparent;
                color: #ef4444;
                font-size: 14px;
                border-radius: 0px;
            }
            QPushButton:hover {
                background-color: #fee2e2;
                color: #dc2626;
            }
        """)
        self.logout_btn.clicked.connect(parent.logout)
        layout.addWidget(self.logout_btn)

# ================== DASHBOARD ==================
class DashboardPage(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        layout = QVBoxLayout()
        layout.setContentsMargins(30, 30, 30, 30)
        title = QLabel("Dashboard")
        title.setStyleSheet("font-size: 28px; font-weight: bold; color: #0f172a; margin-bottom: 20px;")
        layout.addWidget(title)

        cards_layout = QHBoxLayout()
        self.cards = []
        card_data = [
            ("Всего заказов", "#dbeafe", "#1e3a8a"),
            ("Активных заказов", "#dcfce7", "#166534"),
            ("Требуют монтажа", "#ffedd5", "#9a3412"),
            ("Бригад сегодня", "#f3e8ff", "#6b21a5")
        ]
        for title_text, bg_color, text_color in card_data:
            card = QFrame()
            card.setStyleSheet(f"background-color: {bg_color}; border-radius: 16px; padding: 16px; border: none;")
            card_layout = QVBoxLayout()
            card_title = QLabel(title_text)
            card_title.setStyleSheet(f"font-size: 14px; color: {text_color}; font-weight: 500;")
            card_value = QLabel("0")
            card_value.setStyleSheet(f"font-size: 32px; font-weight: bold; color: {text_color};")
            card_layout.addWidget(card_title)
            card_layout.addWidget(card_value)
            card.setLayout(card_layout)
            cards_layout.addWidget(card)
            self.cards.append(card_value)
        layout.addLayout(cards_layout)

        recent_label = QLabel("Последние заказы")
        recent_label.setStyleSheet("font-size: 18px; font-weight: bold; margin-top: 30px; margin-bottom: 10px;")
        layout.addWidget(recent_label)

        self.recent_table = QTableWidget()
        self.recent_table.setColumnCount(4)
        self.recent_table.setHorizontalHeaderLabels(["ID", "КЛИЕНТ", "СТАТУС", "ДАТА"])
        self.recent_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.recent_table.setAlternatingRowColors(True)
        self.recent_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        layout.addWidget(self.recent_table)

        self.setLayout(layout)
        self.refresh()

    def refresh(self):
        self.cards[0].setText(str(db.get_total_orders()))
        self.cards[1].setText(str(db.get_active_orders()))
        self.cards[2].setText(str(db.get_requires_installation()))
        self.cards[3].setText(str(db.get_today_teams()))
        orders = db.get_recent_orders(5)
        self.recent_table.setRowCount(len(orders))
        for i, order in enumerate(orders):
            for j, val in enumerate(order):
                self.recent_table.setItem(i, j, QTableWidgetItem(str(val)))

# ================== КЛИЕНТЫ ==================
class ClientsPage(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.parent = parent
        layout = QVBoxLayout()
        layout.setContentsMargins(30, 30, 30, 30)

        header_layout = QHBoxLayout()
        title = QLabel("Клиенты")
        title.setStyleSheet("font-size: 28px; font-weight: bold; color: #0f172a;")
        header_layout.addWidget(title)
        add_btn = QPushButton("+ Добавить клиента")
        add_btn.setProperty("color", "green")
        add_btn.clicked.connect(self.add_client)
        header_layout.addWidget(add_btn)
        export_btn = QPushButton("📎 Экспорт в Excel")
        export_btn.setProperty("color", "blue")
        export_btn.clicked.connect(self.export_to_excel)
        header_layout.addWidget(export_btn)
        layout.addLayout(header_layout)

        self.table = QTableWidget()
        self.table.setColumnCount(4)
        self.table.setHorizontalHeaderLabels(["КЛИЕНТ", "ТЕЛЕФОН", "АДРЕС", "ЗАКАЗЫ"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.table.setAlternatingRowColors(True)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table.doubleClicked.connect(self.on_double_click)
        layout.addWidget(self.table)

        self.setLayout(layout)
        self.refresh()

    def refresh(self):
        clients = db.get_clients_with_order_count()
        self.table.setRowCount(len(clients))
        for i, client in enumerate(clients):
            self.table.setItem(i, 0, QTableWidgetItem(client[1]))
            self.table.setItem(i, 1, QTableWidgetItem(client[2] or ""))
            self.table.setItem(i, 2, QTableWidgetItem(client[3] or ""))
            self.table.setItem(i, 3, QTableWidgetItem(str(client[4])))
            self.table.item(i, 0).setData(Qt.ItemDataRole.UserRole, client[0])

    def add_client(self):
        dialog = AddClientDialog(self)
        if dialog.exec():
            self.refresh()

    def on_double_click(self, index):
        row = index.row()
        client_id = self.table.item(row, 0).data(Qt.ItemDataRole.UserRole)
        dialog = EditClientDialog(client_id, self)
        if dialog.exec():
            self.refresh()

    def export_to_excel(self):
        clients = db.get_clients_with_order_count()
        headers = ["ID", "Клиент", "Телефон", "Адрес", "Кол-во заказов"]
        data = [[c[0], c[1], c[2], c[3], c[4]] for c in clients]
        export_table_to_excel(self, data, headers, "clients.xlsx")

class AddClientDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Добавить клиента")
        self.setModal(True)
        self.resize(400, 300)
        layout = QVBoxLayout()
        form = QFormLayout()

        self.name_edit = QLineEdit()
        name_regex = QRegularExpression(r"^[A-Za-zА-Яа-яЁё\s\-']+$")
        self.name_edit.setValidator(QRegularExpressionValidator(name_regex))
        self.phone_edit = QLineEdit()
        phone_regex = QRegularExpression(r"^[\d\s\+\(\)\-]+$")
        self.phone_edit.setValidator(QRegularExpressionValidator(phone_regex))
        self.address_edit = QLineEdit()

        form.addRow("ФИО:", self.name_edit)
        form.addRow("Телефон:", self.phone_edit)
        form.addRow("Адрес:", self.address_edit)
        layout.addLayout(form)

        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        self.setLayout(layout)

    def accept(self):
        name = self.name_edit.text().strip()
        if not name:
            QMessageBox.warning(self, "Ошибка", "Введите ФИО клиента")
            return
        db.add_client(name, self.phone_edit.text().strip(), self.address_edit.text().strip())
        sync_all_to_firebase()   # <-- добавлено
        super().accept()

class EditClientDialog(QDialog):
    def __init__(self, client_id, parent=None):
        super().__init__(parent)
        self.client_id = client_id
        client = db.get_client_by_id(client_id)
        self.setWindowTitle(f"Редактировать клиента: {client[1]}")
        self.resize(400, 300)
        layout = QVBoxLayout()
        form = QFormLayout()

        self.name_edit = QLineEdit()
        self.name_edit.setText(client[1])
        name_regex = QRegularExpression(r"^[A-Za-zА-Яа-яЁё\s\-']+$")
        self.name_edit.setValidator(QRegularExpressionValidator(name_regex))
        self.phone_edit = QLineEdit()
        self.phone_edit.setText(client[2] or "")
        phone_regex = QRegularExpression(r"^[\d\s\+\(\)\-]+$")
        self.phone_edit.setValidator(QRegularExpressionValidator(phone_regex))
        self.address_edit = QLineEdit()
        self.address_edit.setText(client[3] or "")

        form.addRow("ФИО:", self.name_edit)
        form.addRow("Телефон:", self.phone_edit)
        form.addRow("Адрес:", self.address_edit)
        layout.addLayout(form)

        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(self.save)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        self.setLayout(layout)

    def save(self):
        name = self.name_edit.text().strip()
        if not name:
            QMessageBox.warning(self, "Ошибка", "Введите ФИО клиента")
            return
        db.update_client(self.client_id, name, self.phone_edit.text().strip(), self.address_edit.text().strip())
        sync_all_to_firebase()   # <-- добавлено
        QMessageBox.information(self, "Успех", "Клиент обновлён")
        self.accept()

class ClientOrdersDialog(QDialog):
    def __init__(self, client_id, parent=None):
        super().__init__(parent)
        self.client_id = client_id
        self.client = db.get_client_by_id(client_id)
        self.setWindowTitle(f"Заказы клиента: {self.client[1]}")
        self.resize(800, 500)
        layout = QVBoxLayout()
        title = QLabel(f"Заказы клиента: {self.client[1]}")
        title.setStyleSheet("font-size: 18px; font-weight: bold;")
        layout.addWidget(title)
        self.table = QTableWidget()
        self.table.setColumnCount(4)
        self.table.setHorizontalHeaderLabels(["№", "СТАТУС", "ДАТА СОЗДАНИЯ", "ДАТА ВЫЕЗДА"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.table.setAlternatingRowColors(True)
        layout.addWidget(self.table)
        self.setLayout(layout)
        self.refresh()

    def refresh(self):
        orders = db.get_orders_by_client(self.client_id)
        self.table.setRowCount(len(orders))
        for i, order in enumerate(orders):
            self.table.setItem(i, 0, QTableWidgetItem(str(order[0])))
            self.table.setItem(i, 1, QTableWidgetItem(order[1]))
            self.table.setItem(i, 2, QTableWidgetItem(order[2]))
            self.table.setItem(i, 3, QTableWidgetItem(order[3] if order[3] else "—"))

# ================== ЗАКАЗЫ ==================
class OrdersPage(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.parent = parent
        layout = QVBoxLayout()
        layout.setContentsMargins(30, 30, 30, 30)

        search_layout = QHBoxLayout()
        search_label = QLabel("Поиск по клиенту, телефону или номеру заказа:")
        self.search_edit = QLineEdit()
        search_btn = QPushButton("Поиск")
        search_btn.setProperty("color", "blue")
        clear_btn = QPushButton("Сброс")
        clear_btn.setProperty("color", "gray")
        search_btn.clicked.connect(self.search)
        clear_btn.clicked.connect(self.clear_search)
        search_layout.addWidget(search_label)
        search_layout.addWidget(self.search_edit)
        search_layout.addWidget(search_btn)
        search_layout.addWidget(clear_btn)
        layout.addLayout(search_layout)

        action_layout = QHBoxLayout()
        to_work_btn = QPushButton("Перевести в работу")
        to_work_btn.setProperty("color", "blue")
        close_btn = QPushButton("Закрыть заказ")
        close_btn.setProperty("color", "green")
        refresh_btn = QPushButton("Обновить")
        add_order_btn = QPushButton("+ Добавить заказ")
        add_order_btn.setProperty("color", "green")
        export_btn = QPushButton("📎 Экспорт в Excel")
        export_btn.setProperty("color", "blue")
        to_work_btn.clicked.connect(self.move_to_work)
        close_btn.clicked.connect(self.close_order)
        refresh_btn.clicked.connect(self.refresh)
        add_order_btn.clicked.connect(self.add_order)
        export_btn.clicked.connect(self.export_to_excel)
        action_layout.addWidget(to_work_btn)
        action_layout.addWidget(close_btn)
        action_layout.addWidget(refresh_btn)
        action_layout.addStretch()
        action_layout.addWidget(add_order_btn)
        action_layout.addWidget(export_btn)
        layout.addLayout(action_layout)

        self.table = QTableWidget()
        self.table.setColumnCount(8)
        self.table.setHorizontalHeaderLabels(["№", "КЛИЕНТ", "ТЕЛЕФОН", "АДРЕС", "МОНТАЖ", "СТАТУС", "БРИГАДА", "ДАТА ВЫЕЗДА"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.table.setAlternatingRowColors(True)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table.doubleClicked.connect(self.on_double_click)
        layout.addWidget(self.table)

        self.setLayout(layout)
        self.refresh()

    def refresh(self):
        orders = db.get_all_orders_with_details()
        self.table.setRowCount(len(orders))
        for i, order in enumerate(orders):
            for j, val in enumerate(order):
                self.table.setItem(i, j, QTableWidgetItem(str(val)))
            self.table.item(i, 0).setData(Qt.ItemDataRole.UserRole, order[0])

    def search(self):
        text = self.search_edit.text().strip()
        if not text:
            self.refresh()
            return
        results = db.search_orders(text)
        self.table.setRowCount(len(results))
        for i, order in enumerate(results):
            for j, val in enumerate(order):
                self.table.setItem(i, j, QTableWidgetItem(str(val)))
            self.table.item(i, 0).setData(Qt.ItemDataRole.UserRole, order[0])

    def clear_search(self):
        self.search_edit.clear()
        self.refresh()

    def move_to_work(self):
        row = self.table.currentRow()
        if row < 0:
            QMessageBox.warning(self, "Предупреждение", "Выберите заказ")
            return
        order_id = self.table.item(row, 0).data(Qt.ItemDataRole.UserRole)
        db.update_order_status(order_id, "В работе")
        sync_all_to_firebase()   # <-- добавлено
        self.refresh()
        QMessageBox.information(self, "Успех", f"Заказ #{order_id} переведён в работу")

    def close_order(self):
        row = self.table.currentRow()
        if row < 0:
            QMessageBox.warning(self, "Предупреждение", "Выберите заказ")
            return
        order_id = self.table.item(row, 0).data(Qt.ItemDataRole.UserRole)
        db.update_order_status(order_id, "Выполнен")
        sync_all_to_firebase()   # <-- добавлено
        self.refresh()
        if hasattr(self.parent, 'dashboard_page'):
            self.parent.dashboard_page.refresh()
        if hasattr(self.parent, 'history_page'):
            self.parent.history_page.refresh()
        QMessageBox.information(self, "Успех", f"Заказ #{order_id} закрыт")

    def add_order(self):
        dialog = AddOrderDialog(self)
        if dialog.exec():
            self.refresh()
            if hasattr(self.parent, 'dashboard_page'):
                self.parent.dashboard_page.refresh()

    def on_double_click(self, index):
        row = index.row()
        order_id = self.table.item(row, 0).data(Qt.ItemDataRole.UserRole)
        dialog = OrderDetailsDialog(order_id, self)
        if dialog.exec():
            self.refresh()
            if hasattr(self.parent, 'dashboard_page'):
                self.parent.dashboard_page.refresh()

    def export_to_excel(self):
        orders = db.get_all_orders_with_details()
        headers = ["№", "КЛИЕНТ", "ТЕЛЕФОН", "АДРЕС", "МОНТАЖ", "СТАТУС", "БРИГАДА", "ДАТА ВЫЕЗДА"]
        data = [list(o) for o in orders]
        export_table_to_excel(self, data, headers, "orders.xlsx")

class AddOrderDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Добавить заказ")
        self.resize(500, 450)
        layout = QVBoxLayout()
        form = QFormLayout()

        self.client_combo = QComboBox()
        self.clients = db.get_all_clients_simple()
        for c in self.clients:
            self.client_combo.addItem(c[1], c[0])
        self.client_combo.currentIndexChanged.connect(self.on_client_changed)
        form.addRow("Клиент:", self.client_combo)

        self.phone_edit = QLineEdit()
        self.phone_edit.setReadOnly(True)
        form.addRow("Телефон:", self.phone_edit)

        self.address_edit = QLineEdit()
        self.address_edit.setReadOnly(True)
        form.addRow("Адрес:", self.address_edit)

        self.install_check = QCheckBox("Требуется монтаж")
        form.addRow("", self.install_check)

        self.notes_edit = QTextEdit()
        self.notes_edit.setMaximumHeight(100)
        form.addRow("Заметки:", self.notes_edit)

        layout.addLayout(form)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        self.setLayout(layout)
        self.on_client_changed(0)

    def on_client_changed(self, index):
        if index >= 0:
            client_id = self.client_combo.itemData(index)
            client = db.get_client_by_id(client_id)
            if client:
                self.phone_edit.setText(client[2] or "")
                self.address_edit.setText(client[3] or "")

    def accept(self):
        client_id = self.client_combo.currentData()
        if not client_id:
            QMessageBox.warning(self, "Ошибка", "Выберите клиента")
            return
        requires_installation = 1 if self.install_check.isChecked() else 0
        notes = self.notes_edit.toPlainText()
        db.create_order(client_id, "Новый", requires_installation, notes)
        sync_all_to_firebase()   # <-- добавлено
        super().accept()

class OrderDetailsDialog(QDialog):
    def __init__(self, order_id, parent=None):
        super().__init__(parent)
        self.order_id = order_id
        self.order = db.get_order_by_id(order_id)
        self.setWindowTitle(f"Редактирование заказа #{order_id}")
        self.resize(500, 700)
        layout = QVBoxLayout()

        client_group = QGroupBox("Клиент")
        client_layout = QFormLayout()
        self.client_combo = QComboBox()
        self.clients = db.get_all_clients_simple()
        for c in self.clients:
            self.client_combo.addItem(c[1], c[0])
        current_client_id = self.order[1]
        idx = self.client_combo.findData(current_client_id)
        if idx >= 0:
            self.client_combo.setCurrentIndex(idx)
        self.client_combo.currentIndexChanged.connect(self.on_client_changed)
        client_layout.addRow("Клиент:", self.client_combo)

        self.phone_edit = QLineEdit()
        self.phone_edit.setReadOnly(False)
        client_layout.addRow("Телефон:", self.phone_edit)

        self.address_edit = QLineEdit()
        self.address_edit.setReadOnly(False)
        client_layout.addRow("Адрес:", self.address_edit)

        self.update_client_fields(current_client_id)
        client_group.setLayout(client_layout)
        layout.addWidget(client_group)

        self.install_check = QCheckBox("Требуется монтаж")
        self.install_check.setChecked(bool(self.order[6]))
        layout.addWidget(self.install_check)

        status_layout = QHBoxLayout()
        status_layout.addWidget(QLabel("Статус:"))
        self.status_combo = QComboBox()
        self.status_combo.addItems(["Новый", "В работе", "Выполнен"])
        self.status_combo.setCurrentText(self.order[5])
        status_layout.addWidget(self.status_combo)
        layout.addLayout(status_layout)

        team_group = QGroupBox("Назначение бригады")
        team_layout = QFormLayout()
        self.team_combo = QComboBox()
        teams = db.get_brigades_short()
        for t in teams:
            self.team_combo.addItem(t[1], t[0])
        if self.order[7]:
            idx = self.team_combo.findData(self.order[7])
            if idx >= 0:
                self.team_combo.setCurrentIndex(idx)
        team_layout.addRow("Бригада:", self.team_combo)

        self.visit_date_edit = QLineEdit()
        self.visit_date_edit.setText(self.order[8] or "")
        team_layout.addRow("Дата выезда (ГГГГ-ММ-ДД):", self.visit_date_edit)
        team_group.setLayout(team_layout)
        layout.addWidget(team_group)

        notes_group = QGroupBox("Заметки")
        notes_layout = QVBoxLayout()
        self.notes_edit = QTextEdit()
        self.notes_edit.setText(self.order[9] or "")
        notes_layout.addWidget(self.notes_edit)
        notes_group.setLayout(notes_layout)
        layout.addWidget(notes_group)

        btn_layout = QHBoxLayout()
        save_btn = QPushButton("Сохранить изменения")
        save_btn.setProperty("color", "green")
        save_btn.clicked.connect(self.save_changes)
        cancel_btn = QPushButton("Отмена")
        cancel_btn.setProperty("color", "gray")
        cancel_btn.clicked.connect(self.reject)
        btn_layout.addWidget(save_btn)
        btn_layout.addWidget(cancel_btn)
        layout.addLayout(btn_layout)

        self.setLayout(layout)

    def on_client_changed(self, index):
        client_id = self.client_combo.currentData()
        if client_id:
            self.update_client_fields(client_id)

    def update_client_fields(self, client_id):
        client = db.get_client_by_id(client_id)
        if client:
            self.phone_edit.setText(client[2] or "")
            self.address_edit.setText(client[3] or "")

    def save_changes(self):
        client_id = self.client_combo.currentData()
        if not client_id:
            QMessageBox.warning(self, "Ошибка", "Выберите клиента")
            return
        requires_installation = 1 if self.install_check.isChecked() else 0
        notes = self.notes_edit.toPlainText()
        visit_date = self.visit_date_edit.text().strip()
        if visit_date:
            try:
                datetime.strptime(visit_date, "%Y-%m-%d")
            except:
                QMessageBox.warning(self, "Ошибка", "Неверный формат даты (ГГГГ-ММ-ДД)")
                return
        team_id = self.team_combo.currentData()
        status = self.status_combo.currentText()
        db.update_order_full(self.order_id, client_id, requires_installation, notes, visit_date, team_id, status)
        sync_all_to_firebase()   # <-- добавлено
        QMessageBox.information(self, "Успех", "Заказ обновлён")
        self.accept()

# ================== БРИГАДЫ ==================
class BrigadesPage(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        layout = QVBoxLayout()
        layout.setContentsMargins(30, 30, 30, 30)

        header_layout = QHBoxLayout()
        title = QLabel("Бригады")
        title.setStyleSheet("font-size: 28px; font-weight: bold; color: #0f172a;")
        header_layout.addWidget(title)

        add_btn = QPushButton("+ Добавить бригаду")
        add_btn.setProperty("color", "green")
        add_btn.clicked.connect(self.add_brigade)
        header_layout.addWidget(add_btn)

        delete_btn = QPushButton("Удалить бригаду")
        delete_btn.setProperty("color", "gray")
        delete_btn.clicked.connect(self.delete_brigade)
        header_layout.addWidget(delete_btn)

        export_btn = QPushButton("📎 Экспорт в Excel")
        export_btn.setProperty("color", "blue")
        export_btn.clicked.connect(self.export_to_excel)
        header_layout.addWidget(export_btn)

        layout.addLayout(header_layout)

        self.table = QTableWidget()
        self.table.setColumnCount(3)
        self.table.setHorizontalHeaderLabels(["НАЗВАНИЕ", "МАСТЕР", "ТЕЛЕФОН"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.table.setAlternatingRowColors(True)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table.doubleClicked.connect(self.on_double_click)
        layout.addWidget(self.table)

        self.setLayout(layout)
        self.refresh()

    def refresh(self):
        brigades = db.get_all_brigades()
        self.table.setRowCount(len(brigades))
        for i, b in enumerate(brigades):
            self.table.setItem(i, 0, QTableWidgetItem(b[1]))
            self.table.item(i, 0).setData(Qt.ItemDataRole.UserRole, b[0])
            self.table.setItem(i, 1, QTableWidgetItem(b[2] or ""))
            self.table.setItem(i, 2, QTableWidgetItem(b[3] or ""))

    def add_brigade(self):
        dialog = AddBrigadeDialog(self)
        if dialog.exec():
            self.refresh()

    def delete_brigade(self):
        row = self.table.currentRow()
        if row < 0:
            QMessageBox.warning(self, "Предупреждение", "Выберите бригаду для удаления")
            return
        brigade_id = self.table.item(row, 0).data(Qt.ItemDataRole.UserRole)
        brigade_name = self.table.item(row, 0).text()
        if db.is_brigade_used(brigade_id):
            QMessageBox.warning(self, "Ошибка", f"Бригада '{brigade_name}' назначена на заказы. Удаление невозможно.")
            return
        reply = QMessageBox.question(self, "Подтверждение", f"Вы уверены, что хотите удалить бригаду '{brigade_name}'?",
                                     QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
        if reply == QMessageBox.StandardButton.Yes:
            db.delete_brigade(brigade_id)
            sync_all_to_firebase()   # <-- добавлено
            self.refresh()
            QMessageBox.information(self, "Успех", "Бригада удалена")

    def on_double_click(self, index):
        row = index.row()
        brigade_id = self.table.item(row, 0).data(Qt.ItemDataRole.UserRole)
        dialog = EditBrigadeDialog(brigade_id, self)
        if dialog.exec():
            self.refresh()

    def export_to_excel(self):
        brigades = db.get_all_brigades()
        headers = ["ID", "Название", "Мастер", "Телефон"]
        data = [[b[0], b[1], b[2], b[3]] for b in brigades]
        export_table_to_excel(self, data, headers, "brigades.xlsx")

class AddBrigadeDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Добавить бригаду")
        self.resize(400, 300)
        layout = QVBoxLayout()
        form = QFormLayout()

        self.name_edit = QLineEdit()
        name_regex = QRegularExpression(r"^[A-Za-zА-Яа-яЁё0-9\s\-]+$")
        self.name_edit.setValidator(QRegularExpressionValidator(name_regex))
        self.master_edit = QLineEdit()
        master_regex = QRegularExpression(r"^[A-Za-zА-Яа-яЁё\s\-']+$")
        self.master_edit.setValidator(QRegularExpressionValidator(master_regex))
        self.phone_edit = QLineEdit()
        phone_regex = QRegularExpression(r"^[\d\s\+\(\)\-]+$")
        self.phone_edit.setValidator(QRegularExpressionValidator(phone_regex))

        form.addRow("Название бригады:", self.name_edit)
        form.addRow("ФИО мастера:", self.master_edit)
        form.addRow("Телефон:", self.phone_edit)
        layout.addLayout(form)

        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        self.setLayout(layout)

    def accept(self):
        name = self.name_edit.text().strip()
        if not name:
            QMessageBox.warning(self, "Ошибка", "Введите название бригады")
            return
        db.add_brigade(name, self.master_edit.text().strip(), self.phone_edit.text().strip())
        sync_all_to_firebase()   # <-- добавлено
        super().accept()

class EditBrigadeDialog(QDialog):
    def __init__(self, brigade_id, parent=None):
        super().__init__(parent)
        self.brigade_id = brigade_id
        brigade = db.get_brigade_by_id(brigade_id)
        if not brigade:
            self.reject()
            return
        self.setWindowTitle(f"Редактировать бригаду: {brigade[1]}")
        self.resize(400, 300)
        layout = QVBoxLayout()
        form = QFormLayout()

        self.name_edit = QLineEdit()
        self.name_edit.setText(brigade[1])
        name_regex = QRegularExpression(r"^[A-Za-zА-Яа-яЁё0-9\s\-]+$")
        self.name_edit.setValidator(QRegularExpressionValidator(name_regex))
        self.master_edit = QLineEdit()
        self.master_edit.setText(brigade[2] or "")
        master_regex = QRegularExpression(r"^[A-Za-zА-Яа-яЁё\s\-']+$")
        self.master_edit.setValidator(QRegularExpressionValidator(master_regex))
        self.phone_edit = QLineEdit()
        self.phone_edit.setText(brigade[3] or "")
        phone_regex = QRegularExpression(r"^[\d\s\+\(\)\-]+$")
        self.phone_edit.setValidator(QRegularExpressionValidator(phone_regex))

        form.addRow("Название бригады:", self.name_edit)
        form.addRow("ФИО мастера:", self.master_edit)
        form.addRow("Телефон:", self.phone_edit)
        layout.addLayout(form)

        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(self.save)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        self.setLayout(layout)

    def save(self):
        name = self.name_edit.text().strip()
        if not name:
            QMessageBox.warning(self, "Ошибка", "Введите название бригады")
            return
        db.update_brigade(self.brigade_id, name, self.master_edit.text().strip(), self.phone_edit.text().strip())
        sync_all_to_firebase()   # <-- добавлено
        QMessageBox.information(self, "Успех", "Бригада обновлена")
        self.accept()

# ================== ИСТОРИЯ ЗАКАЗОВ ==================
class HistoryPage(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        layout = QVBoxLayout()
        layout.setContentsMargins(30, 30, 30, 30)

        search_layout = QHBoxLayout()
        search_label = QLabel("Поиск по №, клиенту или телефону:")
        self.search_edit = QLineEdit()
        search_btn = QPushButton("Поиск")
        search_btn.setProperty("color", "blue")
        clear_btn = QPushButton("Сброс")
        clear_btn.setProperty("color", "gray")
        search_btn.clicked.connect(self.search)
        clear_btn.clicked.connect(self.clear_search)
        search_layout.addWidget(search_label)
        search_layout.addWidget(self.search_edit)
        search_layout.addWidget(search_btn)
        search_layout.addWidget(clear_btn)

        export_btn = QPushButton("📎 Экспорт в Excel")
        export_btn.setProperty("color", "blue")
        export_btn.clicked.connect(self.export_to_excel)
        search_layout.addWidget(export_btn)

        layout.addLayout(search_layout)

        self.table = QTableWidget()
        self.table.setColumnCount(5)
        self.table.setHorizontalHeaderLabels(["№", "КЛИЕНТ", "ТЕЛЕФОН", "ДАТА СОЗДАНИЯ", "ДАТА ЗАКРЫТИЯ"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.table.setAlternatingRowColors(True)
        layout.addWidget(self.table)

        self.setLayout(layout)
        self.refresh()

    def refresh(self):
        orders = db.get_closed_orders()
        self.table.setRowCount(len(orders))
        for i, order in enumerate(orders):
            for j, val in enumerate(order):
                self.table.setItem(i, j, QTableWidgetItem(str(val)))

    def search(self):
        text = self.search_edit.text().strip()
        if not text:
            self.refresh()
            return
        results = db.search_closed_orders(text)
        self.table.setRowCount(len(results))
        for i, order in enumerate(results):
            for j, val in enumerate(order):
                self.table.setItem(i, j, QTableWidgetItem(str(val)))

    def clear_search(self):
        self.search_edit.clear()
        self.refresh()

    def export_to_excel(self):
        orders = db.get_closed_orders()
        headers = ["№", "КЛИЕНТ", "ТЕЛЕФОН", "ДАТА СОЗДАНИЯ", "ДАТА ЗАКРЫТИЯ"]
        data = [list(o) for o in orders]
        export_table_to_excel(self, data, headers, "history.xlsx")

# ================== MAIN WINDOW ==================
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("AMK Декоративные покрытия")
        self.resize(1300, 800)
        central_widget = QWidget()
        main_layout = QHBoxLayout()
        main_layout.setContentsMargins(0, 0, 0, 0)
        self.sidebar = SideBar(self)
        main_layout.addWidget(self.sidebar)
        self.stacked = QStackedWidget()
        self.dashboard_page = DashboardPage()
        self.clients_page = ClientsPage()
        self.orders_page = OrdersPage(self)
        self.brigades_page = BrigadesPage()
        self.history_page = HistoryPage()
        self.stacked.addWidget(self.dashboard_page)
        self.stacked.addWidget(self.clients_page)
        self.stacked.addWidget(self.orders_page)
        self.stacked.addWidget(self.brigades_page)
        self.stacked.addWidget(self.history_page)
        main_layout.addWidget(self.stacked, 1)
        central_widget.setLayout(main_layout)
        self.setCentralWidget(central_widget)
        self.sidebar.nav_buttons[0].setChecked(True)
        

    def logout(self):
        self.close()
        login = LoginDialog()
        if login.exec() == QDialog.DialogCode.Accepted:
            self.new_window = MainWindow()
            self.new_window.show()
        else:
            QApplication.quit()

    def switch_page(self, index):
        self.stacked.setCurrentIndex(index)
        if index == 0:
            self.dashboard_page.refresh()
        elif index == 1:
            self.clients_page.refresh()
        elif index == 2:
            self.orders_page.refresh()
        elif index == 3:
            self.brigades_page.refresh()
        elif index == 4:
            self.history_page.refresh()

class LoginDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Авторизация - AMK CRM")
        self.setModal(True)
        self.resize(450, 400)  # Увеличен размер
        self.setMinimumSize(400, 350)
        self.setStyleSheet("""
            QDialog {
                background-color: #f8fafc;
            }
            QLabel#logo {
                font-size: 28px;
                font-weight: bold;
                color: #0f172a;
                padding: 20px 0 10px 0;
            }
            QLabel#subtitle {
                font-size: 14px;
                color: #64748b;
                padding-bottom: 20px;
            }
            QLabel {
                font-size: 13px;
                color: #334155;
            }
            QLineEdit {
                padding: 12px;
                border: 1px solid #cbd5e1;
                border-radius: 10px;
                background-color: white;
                font-size: 14px;
                min-height: 20px;
            }
            QLineEdit:focus {
                border: 2px solid #3b82f6;
            }
            QPushButton {
                background-color: #3b82f6;
                color: white;
                border: none;
                padding: 12px;
                border-radius: 10px;
                font-weight: bold;
                font-size: 15px;
                min-height: 20px;
            }
            QPushButton:hover {
                background-color: #2563eb;
            }
        """)
        layout = QVBoxLayout()
        layout.setSpacing(15)
        layout.setContentsMargins(40, 40, 40, 40)

        # Логотип или название
        logo = QLabel("🏢 AMK Декоративные покрытия")
        logo.setObjectName("logo")
        logo.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(logo)

        subtitle = QLabel("Войдите в систему управления заказами")
        subtitle.setObjectName("subtitle")
        subtitle.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(subtitle)

        # Поля ввода
        form = QFormLayout()
        form.setSpacing(20)
        form.setLabelAlignment(Qt.AlignmentFlag.AlignLeft)

        self.username_edit = QLineEdit()
        self.username_edit.setPlaceholderText("admin")
        self.username_edit.setMinimumHeight(40)
        form.addRow("Логин:", self.username_edit)

        self.password_edit = QLineEdit()
        self.password_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.password_edit.setPlaceholderText("••••••")
        self.password_edit.setMinimumHeight(40)
        form.addRow("Пароль:", self.password_edit)

        layout.addLayout(form)

        # Кнопка входа
        btn_login = QPushButton("Войти в систему")
        btn_login.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_login.setMinimumHeight(45)
        btn_login.clicked.connect(self.accept)
        layout.addWidget(btn_login)

        # Добавим пустую растяжку, чтобы элементы не прилипали к низу
        layout.addStretch()

        self.setLayout(layout)

    def accept(self):
        username = self.username_edit.text().strip()
        password = self.password_edit.text().strip()
        if not username or not password:
            QMessageBox.warning(self, "Ошибка", "Введите логин и пароль")
            return
        if db.authenticate_user(username, password):
            super().accept()
        else:
            QMessageBox.warning(self, "Ошибка", "Неверный логин или пароль")


if __name__ == "__main__":
    # Функция для получения пути к ресурсам (работает в обычном режиме и в exe)
    def resource_path(relative_path):
        try:
            base_path = sys._MEIPASS
        except AttributeError:
            base_path = os.path.abspath(".")
        return os.path.join(base_path, relative_path)

    db.init_db()

    # Опционально: загрузить данные из Firebase, если локальная БД пуста
    try:
        from firebase_sync import load_initial_data
        load_initial_data()
    except ImportError:
        pass

    app = QApplication(sys.argv)

    # Загрузка стилей (стиль встроен в exe через --add-data)
    style_path = resource_path("style.qss")
    if os.path.exists(style_path):
        with open(style_path, "r", encoding="utf-8") as f:
            app.setStyleSheet(f.read())
    else:
        print("style.qss не найден, работаем без стилей")

    login = LoginDialog()
    if login.exec() == QDialog.DialogCode.Accepted:
        window = MainWindow()
        window.show()
        sys.exit(app.exec())
    else:
        sys.exit()