import os
import sys
import re
import subprocess
import sqlite3
from pathlib import Path
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QFormLayout, QLineEdit, QTextEdit, QPushButton, QTabWidget, QMessageBox,
    QGroupBox, QFileDialog, QDialog, QScrollArea, QLabel, QDialogButtonBox,
    QTreeWidget, QTreeWidgetItem, QSplitter, QCheckBox, QFrame
)
from PyQt6.QtCore import Qt
from docxtpl import DocxTemplate, Listing
from docx import Document
from docx.shared import Cm
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


# ================================================================
#  РЕЕСТР (диалог)
# ================================================================
class RegistryDialog(QDialog):
    """Диалог реестра строительных конструкций и дефектов."""
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Реестр строительных конструкций и дефектов")
        self.resize(900, 600)

        self.selected_description = None
        self.selected_title = None

        self.init_db()
        self.init_ui()
        self.load_tree_data()

    def init_db(self):
        self.conn = sqlite3.connect("building_registry.db")
        self.cursor = self.conn.cursor()
        self.cursor.execute('''
            CREATE TABLE IF NOT EXISTS registry (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                category TEXT,
                element TEXT,
                title TEXT,
                description TEXT,
                recommendation TEXT,
                source_file TEXT
            )
        ''')
        self.cursor.execute("PRAGMA table_info(registry)")
        columns = [col[1] for col in self.cursor.fetchall()]
        if "source_file" not in columns:
            self.cursor.execute("ALTER TABLE registry ADD COLUMN source_file TEXT")
        self.conn.commit()

    def init_ui(self):
        layout = QVBoxLayout(self)

        top_layout = QHBoxLayout()
        top_layout.addWidget(QLabel("Поиск:"))
        self.search_input = QLineEdit()
        self.search_input.setPlaceholderText("Введите текст для поиска...")
        self.search_input.textChanged.connect(self.on_search)
        top_layout.addWidget(self.search_input)

        self.import_file_btn = QPushButton("Импорт .docx")
        self.import_file_btn.clicked.connect(self.import_from_word_file)
        top_layout.addWidget(self.import_file_btn)

        self.import_folder_btn = QPushButton("Импорт папки")
        self.import_folder_btn.clicked.connect(self.import_from_word_folder)
        top_layout.addWidget(self.import_folder_btn)

        self.clear_btn = QPushButton("Очистить базу")
        self.clear_btn.clicked.connect(self.clear_database)
        top_layout.addWidget(self.clear_btn)

        layout.addLayout(top_layout)

        splitter = QSplitter(Qt.Orientation.Horizontal)

        self.tree = QTreeWidget()
        self.tree.setHeaderLabel("Конструкции и Дефекты")
        self.tree.itemClicked.connect(self.on_item_selected)
        self.tree.itemDoubleClicked.connect(self.on_item_double_click)
        splitter.addWidget(self.tree)

        right_widget = QWidget()
        right_layout = QVBoxLayout(right_widget)

        self.title_label = QLabel("Выберите элемент из дерева")
        self.title_label.setStyleSheet("font-weight: bold; font-size: 14px;")
        right_layout.addWidget(self.title_label)

        right_layout.addWidget(QLabel("Описание:"))
        self.desc_edit = QTextEdit()
        right_layout.addWidget(self.desc_edit)

        right_layout.addWidget(QLabel("Рекомендации:"))
        self.rec_edit = QTextEdit()
        right_layout.addWidget(self.rec_edit)

        btn_layout = QHBoxLayout()
        self.save_btn = QPushButton("Сохранить изменения")
        self.save_btn.clicked.connect(self.save_current_item)
        btn_layout.addWidget(self.save_btn)

        self.delete_btn = QPushButton("Удалить выбранный")
        self.delete_btn.setStyleSheet("background-color: #f44336; color: white;")
        self.delete_btn.clicked.connect(self.delete_selected_item)
        btn_layout.addWidget(self.delete_btn)

        self.select_btn = QPushButton("Выбрать это описание")
        self.select_btn.setStyleSheet("background-color: #4CAF50; color: white; font-weight: bold;")
        self.select_btn.clicked.connect(self.select_current_item)
        btn_layout.addWidget(self.select_btn)

        right_layout.addLayout(btn_layout)

        splitter.addWidget(right_widget)
        splitter.setSizes([350, 550])
        layout.addWidget(splitter)

        self.current_item_id = None

    def get_expanded_paths(self):
        expanded = []
        def traverse(item, current_path):
            path = current_path + [item.text(0)]
            if item.isExpanded():
                expanded.append(path)
            for i in range(item.childCount()):
                traverse(item.child(i), path)
        for i in range(self.tree.topLevelItemCount()):
            traverse(self.tree.topLevelItem(i), [])
        return expanded

    def restore_expanded_paths(self, expanded_paths):
        def traverse(item, current_path):
            path = current_path + [item.text(0)]
            if path in expanded_paths:
                item.setExpanded(True)
            for i in range(item.childCount()):
                traverse(item.child(i), path)
        for i in range(self.tree.topLevelItemCount()):
            traverse(self.tree.topLevelItem(i), [])

    def load_tree_data(self, search_query=""):
        expanded_paths = self.get_expanded_paths()
        self.tree.clear()

        if search_query:
            query = """
                SELECT id, category, element, title
                FROM registry
                WHERE title LIKE ? OR description LIKE ? OR recommendation LIKE ?
            """
            pattern = f"%{search_query}%"
            self.cursor.execute(query, (pattern, pattern, pattern))
            rows = self.cursor.fetchall()
            results_root = QTreeWidgetItem(self.tree, [f"Результаты поиска ('{search_query}')"])
            for item_id, cat, elem, title in rows:
                node = QTreeWidgetItem(results_root, [f"[{cat} -> {elem}] {title}"])
                node.setData(0, Qt.ItemDataRole.UserRole, item_id)
            self.tree.expandAll()
        else:
            self.cursor.execute("SELECT DISTINCT category FROM registry")
            categories = [r[0] for r in self.cursor.fetchall()]
            for cat in categories:
                cat_item = QTreeWidgetItem(self.tree, [cat])
                self.cursor.execute("SELECT DISTINCT element FROM registry WHERE category=?", (cat,))
                elements = [r[0] for r in self.cursor.fetchall()]
                for elem in elements:
                    elem_item = QTreeWidgetItem(cat_item, [elem])
                    self.cursor.execute("SELECT id, title FROM registry WHERE category=? AND element=?", (cat, elem))
                    items = self.cursor.fetchall()
                    for item_id, title in items:
                        item_node = QTreeWidgetItem(elem_item, [title])
                        item_node.setData(0, Qt.ItemDataRole.UserRole, item_id)
            self.restore_expanded_paths(expanded_paths)

    def parse_single_docx(self, file_path):
        strict_structures = [
            "конструктивная схема",
            "фундаменты", "стены", "перегородки", "перекрытия",
            "покрытие", "кровля", "полы", "окна", "двери",
            "лестница", "лестницы", "фасады", "балконы"
        ]
        doc = Document(file_path)
        file_name = os.path.basename(file_path)
        count = 0
        for table in doc.tables:
            for row in table.rows:
                cells = row.cells
                if len(cells) < 2:
                    continue
                cell_texts = [c.text.strip() for c in cells if c.text.strip()]
                if len(cell_texts) >= 2:
                    candidate_name = cell_texts[0]
                    if candidate_name.isdigit() and len(cell_texts) > 2:
                        candidate_name = cell_texts[1]
                    description = cell_texts[-1]
                    clean_desc = " ".join(description.split())
                    if not clean_desc or clean_desc in ["-", "—", "–", "нет", "отсутствует"] or len(clean_desc) < 3:
                        continue
                    clean_name = " ".join(candidate_name.split())
                    name_lower = clean_name.lower()
                    if any(struct == name_lower for struct in strict_structures) or name_lower in strict_structures:
                        self.cursor.execute(
                            "SELECT id FROM registry WHERE element=? AND description=?",
                            (clean_name, clean_desc)
                        )
                        if self.cursor.fetchone() is not None:
                            continue
                        subgroup_title = self.analyze_subgroup_title(clean_name, clean_desc)
                        self.cursor.execute(
                            """INSERT INTO registry (category, element, title, description, recommendation, source_file)
                               VALUES (?, ?, ?, ?, ?, ?)""",
                            ("Строительные конструкции", clean_name, subgroup_title, clean_desc, "", file_name)
                        )
                        count += 1
        return count

    def analyze_subgroup_title(self, elem_name, description):
        desc_lower = description.lower()
        elem_lower = elem_name.lower()
        if "стена" in elem_lower or "стены" in elem_lower:
            if "кирпич" in desc_lower or "камн" in desc_lower:
                return "Стены кирпичные / каменные"
            elif "блок" in desc_lower or "газосиликат" in desc_lower:
                return "Стены из блоков"
            elif "бревн" in desc_lower or "брус" in desc_lower:
                return "Стены деревянные / брус"
            else:
                return "Стены"
        elif "фундамент" in elem_lower:
            if "ленточн" in desc_lower:
                return "Фундаменты ленточные"
            elif "столбчат" in desc_lower:
                return "Фундаменты столбчатые"
            else:
                return "Фундаменты"
        elif "перекрыти" in elem_lower:
            if "дерев" in desc_lower:
                return "Перекрытие по деревянным балкам"
            else:
                return "Перекрытия"
        elif "конструктивная схема" in elem_lower:
            return "Конструктивная схема"
        else:
            return f"{elem_name}"

    def import_from_word_file(self):
        file_path, _ = QFileDialog.getOpenFileName(self, "Выберите файл Word", "", "Word Documents (*.docx)")
        if not file_path:
            return
        try:
            count = self.parse_single_docx(file_path)
            self.conn.commit()
            self.load_tree_data()
            QMessageBox.information(self, "Успех", f"Импортировано элементов: {count}")
        except Exception as e:
            QMessageBox.critical(self, "Ошибка", str(e))

    def import_from_word_folder(self):
        folder_path = QFileDialog.getExistingDirectory(self, "Выберите папку с отчетами (.docx)")
        if not folder_path:
            return
        total_files = 0
        total_records = 0
        for root, _, files in os.walk(folder_path):
            for file in files:
                if file.endswith(".docx") and not file.startswith("~$"):
                    file_path = os.path.join(root, file)
                    try:
                        records = self.parse_single_docx(file_path)
                        if records > 0:
                            total_records += records
                            total_files += 1
                    except Exception as e:
                        print(f"Ошибка в {file}: {e}")
        self.conn.commit()
        self.load_tree_data()
        QMessageBox.information(
            self, "Успех",
            f"Обработано файлов: {total_files}\nДобавлено элементов: {total_records}"
        )

    def clear_database(self):
        reply = QMessageBox.question(
            self, 'Очистка базы',
            'Вы уверены, что хотите полностью очистить базу?',
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.Yes:
            self.cursor.execute("DELETE FROM registry")
            self.conn.commit()
            self.load_tree_data()
            self.desc_edit.clear()
            self.rec_edit.clear()
            self.title_label.setText("Выберите элемент из дерева")

    def delete_selected_item(self):
        if self.current_item_id is None:
            QMessageBox.warning(self, "Предупреждение", "Выберите элемент для удаления.")
            return
        reply = QMessageBox.question(
            self, 'Удаление',
            'Удалить выбранный элемент?',
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.Yes:
            self.cursor.execute("DELETE FROM registry WHERE id=?", (self.current_item_id,))
            self.conn.commit()
            self.current_item_id = None
            self.load_tree_data()
            self.desc_edit.clear()
            self.rec_edit.clear()
            self.title_label.setText("Выберите элемент из дерева")

    def on_item_selected(self, item, column=0):
        item_id = item.data(0, Qt.ItemDataRole.UserRole)
        if item_id is not None:
            self.current_item_id = item_id
            self.cursor.execute("SELECT title, description, recommendation FROM registry WHERE id=?", (item_id,))
            row = self.cursor.fetchone()
            if row:
                self.title_label.setText(row[0])
                self.desc_edit.setText(row[1] or "")
                self.rec_edit.setText(row[2] or "")

    def on_item_double_click(self, item, column):
        self.on_item_selected(item, column)
        self.select_current_item()

    def on_search(self, text):
        self.load_tree_data(text.strip())

    def save_current_item(self):
        if self.current_item_id is not None:
            new_desc = self.desc_edit.toPlainText()
            new_rec = self.rec_edit.toPlainText()
            self.cursor.execute(
                "UPDATE registry SET description=?, recommendation=? WHERE id=?",
                (new_desc, new_rec, self.current_item_id)
            )
            self.conn.commit()
            QMessageBox.information(self, "Успешно", "Данные сохранены!")

    def select_current_item(self):
        if self.current_item_id is None:
            QMessageBox.warning(self, "Предупреждение", "Сначала выберите элемент в дереве.")
            return
        desc = self.desc_edit.toPlainText().strip()
        if not desc:
            QMessageBox.warning(self, "Предупреждение", "Описание пустое.")
            return
        self.selected_description = desc
        self.selected_title = self.title_label.text()
        self.accept()

    def closeEvent(self, event):
        self.selected_description = None
        self.selected_title = None
        event.accept()


# ================================================================
#  ДИАЛОГ РЕДАКТИРОВАНИЯ ОПИСАНИЙ ТАБЛИЦЫ 3.2
# ================================================================
class DescriptionsDialog(QDialog):
    def __init__(self, rows, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Редактирование описаний таблицы 3.2")
        self.resize(820, 560)

        self.rows = [dict(r) for r in rows] if rows else self.get_default_rows()
        self.row_widgets = []

        layout = QVBoxLayout(self)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll_widget = QWidget()
        self.form_layout = QVBoxLayout(scroll_widget)
        self.form_layout.setSpacing(5)

        header_layout = QHBoxLayout()
        header_layout.addWidget(QLabel("Название"), stretch=2)
        header_layout.addWidget(QLabel("Описание"), stretch=3)
        header_layout.addWidget(QLabel(""), stretch=1)
        header_layout.addWidget(QLabel(""), stretch=0)
        self.form_layout.addLayout(header_layout)

        self.rows_container = QWidget()
        self.rows_layout = QVBoxLayout(self.rows_container)
        self.rows_layout.setSpacing(5)
        self.form_layout.addWidget(self.rows_container)

        add_btn = QPushButton("➕ Добавить строку")
        add_btn.clicked.connect(self.add_row)
        self.form_layout.addWidget(add_btn)

        scroll.setWidget(scroll_widget)
        layout.addWidget(scroll)

        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)

        self.rebuild_rows()

    def get_default_rows(self):
        return [
            {"label": "Конструктивная схема", "description": ""},
            {"label": "Фундаменты", "description": ""},
            {"label": "Стены", "description": ""},
            {"label": "Перегородки", "description": ""},
            {"label": "Перекрытия", "description": ""},
            {"label": "Покрытие", "description": ""},
            {"label": "Кровля", "description": ""},
            {"label": "Лестница", "description": ""},
            {"label": "Полы", "description": ""},
            {"label": "Окна", "description": ""},
            {"label": "Двери, ворота", "description": ""},
        ]

    def sync_rows_from_widgets(self):
        if not self.row_widgets:
            return
        updated = []
        for label_edit, desc_edit, _, _ in self.row_widgets:
            updated.append({
                "label": label_edit.text(),
                "description": desc_edit.toPlainText()
            })
        self.rows = updated

    def rebuild_rows(self):
        while self.rows_layout.count():
            child = self.rows_layout.takeAt(0)
            if child.widget():
                child.widget().deleteLater()
        self.row_widgets.clear()

        for idx, row in enumerate(self.rows):
            row_widget = QWidget()
            row_layout = QHBoxLayout(row_widget)
            row_layout.setContentsMargins(0, 0, 0, 0)

            label_edit = QLineEdit(row["label"])
            label_edit.setPlaceholderText("Название конструкции")
            row_layout.addWidget(label_edit, stretch=2)

            desc_edit = QTextEdit()
            desc_edit.setPlaceholderText("Введите описание...")
            desc_edit.setMaximumHeight(65)
            desc_edit.setPlainText(row["description"])
            row_layout.addWidget(desc_edit, stretch=3)

            select_btn = QPushButton("Выбрать из реестра")
            select_btn.setFixedWidth(150)
            select_btn.clicked.connect(lambda checked, i=idx: self.select_from_registry(i))
            row_layout.addWidget(select_btn, stretch=0)

            del_btn = QPushButton("✕")
            del_btn.setFixedWidth(30)
            del_btn.setStyleSheet("color: red; font-weight: bold;")
            del_btn.clicked.connect(lambda checked, i=idx: self.delete_row(i))
            row_layout.addWidget(del_btn, stretch=0)

            self.rows_layout.addWidget(row_widget)
            self.row_widgets.append((label_edit, desc_edit, select_btn, del_btn))

    def add_row(self):
        self.sync_rows_from_widgets()
        self.rows.append({"label": "", "description": ""})
        self.rebuild_rows()

    def delete_row(self, index):
        self.sync_rows_from_widgets()
        if len(self.rows) <= 1:
            QMessageBox.warning(self, "Предупреждение", "Нельзя удалить последнюю строку.")
            return
        row_name = self.rows[index]["label"].strip() or f"Строка №{index + 1}"
        reply = QMessageBox.question(
            self, 'Удаление строки',
            f'Удалить строку "{row_name}"?',
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.Yes:
            del self.rows[index]
            self.rebuild_rows()

    def select_from_registry(self, row_index):
        registry_dlg = RegistryDialog(self)
        if registry_dlg.exec() == QDialog.DialogCode.Accepted:
            desc = registry_dlg.selected_description
            if desc is not None:
                _, desc_edit, _, _ = self.row_widgets[row_index]
                desc_edit.setPlainText(desc)

    def get_rows(self):
        new_rows = []
        for label_edit, desc_edit, _, _ in self.row_widgets:
            label_text = label_edit.text().strip()
            desc_text = desc_edit.toPlainText().strip()
            if not label_text and not desc_text:
                continue
            new_rows.append({
                "label": label_text or "Без названия",
                "description": desc_text
            })
        return new_rows


# ================================================================
#  ТИПОВЫЕ НАБОРЫ ДАННЫХ ПО УМОЛЧАНИЮ
# ================================================================
def get_default_table_3_3_groups():
    """Типовые данные таблицы 3.3 по умолчанию."""
    return [
        {
            "group": "Железобетонные плиты",
            "note": "Производились в соответствии с СТБ 2264-2012",
            "rows": [
                {"element": "Многопустотные плиты перекрытия", "strength": "24,5…24,8", "grade": "С16/20"},
                {"element": "Многопустотные плиты перекрытия", "strength": "24,2…24,6", "grade": "С16/20"},
                {"element": "Многопустотные плиты покрытия", "strength": "24,3…24,5", "grade": "С16/20"},
                {"element": "Многопустотные плиты покрытия", "strength": "24,4…24,6", "grade": "С16/20"},
            ],
        },
        {
            "group": "Железобетонные ригели",
            "note": "Производились в соответствии с СТБ 2264-2012",
            "rows": [
                {"element": "Железобетонные ригели длиной 5,56м", "strength": "28,1…28,3", "grade": "С20/25"},
                {"element": "Железобетонные ригели длиной 5,56м", "strength": "28,2…28,5", "grade": "С20/25"},
                {"element": "Железобетонные ригели длиной 5,56м", "strength": "28,3…28,6", "grade": "С20/25"},
                {"element": "Железобетонные ригели длиной 2,56м", "strength": "28,2…28,4", "grade": "С20/25"},
            ],
        },
        {
            "group": "Железобетонные колонны и диафрагмы",
            "note": "Производились в соответствии с СТБ 2264-2012",
            "rows": [
                {"element": "Железобетонные колонны", "strength": "30,2…30,4", "grade": "С22/27,5"},
                {"element": "Железобетонные колонны", "strength": "30,0…30,3", "grade": "С22/27,5"},
            ],
        },
        {
            "group": "Стены",
            "note": "",
            "rows": [
                {"element": "Кирпич керамический", "strength": "106,1…106,3", "grade": "М100"},
                {"element": "Кладочный раствор", "strength": "5,1…5,8", "grade": "М50"},
            ],
        },
    ]


def get_default_sec_4_1_rows():
    """Типовые строки таблицы зафиксированных изменений для п. 4.1."""
    return [
        {
            "floor": "подвал",
            "changes": (
                "– возведение кирпичной перегородки между помещениями №94 и 95;\n"
                "– изменение функционального назначения помещения №94, 95 (склад)."
            ),
        },
        {
            "floor": "1 этаж",
            "changes": (
                "– возведение перегородки в деревянных конструкциях между помещениями №39 и 37, "
                "3 и 4 из кирпича между помещениями 21 и 22;\n"
                "– изменение функционального назначения помещения №39 (учебный класс), "
                "№37 (бытовое помещение), №21 (душевая), №22 (коридор), №31 (тренажерный зал), "
                "№14 (рукавная база), №16 (бытовое помещение), №3 (гардеробная), №4 (спальня)."
            ),
        },
        {
            "floor": "2 этаж",
            "changes": (
                "– возведение перегородки из кирпича между помещениями №49 и 50;\n"
                "– изменение функционального назначения помещения №45, 46, 47, 48, 49, 50 "
                "(кабинет), 61 (склад)."
            ),
        },
        {
            "floor": "4 этаж",
            "changes": (
                "– возведение перегородки в деревянных конструкциях между помещениями №6-4 и 6-5;\n"
                "– изменение функционального назначения помещения №6-4, 6-5 (жилая)."
            ),
        },
    ]


def get_default_defects_groups():
    """Типовые группы дефектов по умолчанию (элемент конструкции -> список дефектов)."""
    return [
        {
            "element": "Стены",
            "rows": [
                {
                    "name": "Отслоение участка ремонта штукатурки стен",
                    "defect_class": "3",
                    "spread": "1",
                    "location": "На отдельных участках фасадов",
                },
                {
                    "name": "Следы замокания, сырости",
                    "defect_class": "2",
                    "spread": "1",
                    "location": (
                        "На отдельных участках стен помещений подвала, со стороны фасадов "
                        "(в нижней зоне, в карнизной зоне, в местах прохождения водосточных труб)"
                    ),
                },
                {
                    "name": "Трещины вертикального и наклонного направления шириной раскрытия до 1мм в кладке наружных стен",
                    "defect_class": "2",
                    "spread": "1",
                    "location": "На отдельных участках фасадов",
                },
            ],
        },
        {
            "element": "Перекрытия",
            "rows": [
                {
                    "name": "Следы залитий на потолках из-за протечек кровли",
                    "defect_class": "2",
                    "spread": "1",
                    "location": "Отдельные помещения 2-го этажа",
                },
            ],
        },
        {
            "element": "Окна",
            "rows": [
                {
                    "name": (
                        "Неплотности в притворах, загнивания снаружи в нижней части, дефекты запорной "
                        "арматуры деревянных окон, разрегулировка при открывании, механические повреждения отливов"
                    ),
                    "defect_class": "2",
                    "spread": "3",
                    "location": "Окна в деревянных переплетах",
                },
            ],
        },
        {
            "element": "Планировка",
            "rows": [
                {
                    "name": "Контруклоны к стенам здания, способствующие скоплению атмосферных осадков у стен здания",
                    "defect_class": "2",
                    "spread": "2",
                    "location": "По отдельным фасадам",
                },
            ],
        },
    ]


def get_default_sec_6_2_meta():
    """Стандартные названия и формулировки по категориям технического состояния (СН 1.04.01-2020)."""
    return {
        "I": {
            "title": "исправное (хорошее)",
            "summary": (
                "Малозначительные дефекты устраняют в процессе установленного регламента "
                "технического обслуживания; эксплуатация при фактических нагрузках допускается без ограничений."
            ),
        },
        "II": {
            "title": "работоспособное (удовлетворительное)",
            "summary": (
                "Имеющиеся дефекты не приводят к нарушению работоспособности конструкции в данных конкретных "
                "условиях эксплуатации, но в перспективе могут снизить её долговечность; дефекты устраняют "
                "в процессе технического обслуживания и текущего ремонта."
            ),
        },
        "III": {
            "title": "ограниченно работоспособное (не вполне удовлетворительное)",
            "summary": (
                "Имеющиеся дефекты оказывают некоторое влияние на несущую способность конструкции, "
                "требуется детальное обследование; эксплуатация при фактических нагрузках допускается "
                "при периодическом контроле её состояния."
            ),
        },
        "IV": {
            "title": "неработоспособное (неудовлетворительное)",
            "summary": (
                "Значительная степень повреждённости конструкции или её перегрузка; требуется усиление "
                "либо замена после проведения детального обследования."
            ),
        },
        "V": {
            "title": "предельное (предаварийное)",
            "summary": (
                "Выявлены признаки утраты несущей способности конструкции, высокая вероятность обрушения; "
                "эксплуатация опасной зоны запрещается до разгрузки, усиления или замены."
            ),
        },
    }


def get_default_sec_6_1_reasons():
    """Типовой перечень причин возникновения дефектов (таблица 6.1) с ключевыми словами для автопривязки."""
    return [
        {
            "reason": (
                "В результате увлажнения грунтов основания техногенной влагой из дефектных трубопроводов, "
                "атмосферных осадков из-за дефектов прилегающей территории"
            ),
            "keywords": ("грунт", "основан", "трубопровод", "контруклон", "отмостк", "прилегающ", "цокол", "подвал"),
        },
        {
            "reason": (
                "Периодическое увлажнение конструкций по причине неудовлетворительного состояния кровли, "
                "горизонтальных водосточных желобов, дефектов прилегающей территории"
            ),
            "keywords": ("залит", "протеч", "замокан", "сырост", "увлажн", "водосточ", "кровл", "потолк"),
        },
        {
            "reason": (
                "Разрушение под воздействием климатических факторов (увлажнение, размораживание "
                "увлажнённых участков материала конструкций в холодный период года)"
            ),
            "keywords": ("размораж", "мороз", "выветрив", "шелушен", "климатич", "перепад"),
        },
        {
            "reason": "Разрушение антикоррозионной защиты",
            "keywords": ("корроз", "ржав", "окрас", "антикор"),
        },
        {
            "reason": "Механическое воздействие",
            "keywords": ("механическ", "удар", "скол", "выбоин", "пролом", "вмятин"),
        },
        {
            "reason": "Некачественно выполненные строительные работы, ошибки проектирования",
            "keywords": ("некачеств", "монтаж", "отклонен", "перекос", "неплотност", "разрегулиров", "уклон"),
        },
        {
            "reason": "Длительная эксплуатация без проведения ремонтов",
            "keywords": ("отслоен", "трещин", "загниван", "износ", "старен", "разрушен"),
        },
    ]


def format_marks_ranges(numbers):
    """Преобразует отсортированный список номеров марок [1, 2, 3, 5, 7, 8] в строку '1-3, 5, 7-8'."""
    if not numbers:
        return "–"
    nums = sorted(set(numbers))
    ranges = []
    start = prev = nums[0]
    for n in nums[1:]:
        if n == prev + 1:
            prev = n
        else:
            ranges.append(f"{start}-{prev}" if start != prev else str(start))
            start = prev = n
    ranges.append(f"{start}-{prev}" if start != prev else str(start))
    return ", ".join(ranges)


# ================================================================
#  ДИАЛОГ РЕДАКТИРОВАНИЯ ТАБЛИЦЫ 3.3 (группы и строки элементов)
# ================================================================
class Table33Dialog(QDialog):
    """Редактор групп конструкций и строк измерений прочности для таблицы 3.3."""
    def __init__(self, groups, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Редактирование таблицы 3.3 (прочность материалов)")
        self.resize(980, 680)

        self.groups = self._clone_groups(groups) if groups is not None else get_default_table_3_3_groups()
        self.group_blocks = []

        layout = QVBoxLayout(self)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll_widget = QWidget()
        self.main_form_layout = QVBoxLayout(scroll_widget)
        self.main_form_layout.setSpacing(10)

        self.groups_container = QWidget()
        self.groups_layout = QVBoxLayout(self.groups_container)
        self.groups_layout.setSpacing(10)
        self.main_form_layout.addWidget(self.groups_container)

        bottom_actions = QHBoxLayout()
        add_group_btn = QPushButton("➕ Добавить группу конструкций")
        add_group_btn.setStyleSheet("font-weight: bold; padding: 6px;")
        add_group_btn.clicked.connect(self.add_group)
        bottom_actions.addWidget(add_group_btn)

        reset_btn = QPushButton("Сбросить к типовым")
        reset_btn.setStyleSheet("padding: 6px;")
        reset_btn.clicked.connect(self.reset_to_defaults)
        bottom_actions.addWidget(reset_btn)

        self.main_form_layout.addLayout(bottom_actions)

        scroll.setWidget(scroll_widget)
        layout.addWidget(scroll)

        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)

        self.rebuild_ui()

    def _clone_groups(self, groups):
        return [
            {
                "group": g.get("group", ""),
                "note": g.get("note", ""),
                "rows": [dict(it) for it in g.get("rows", g.get("items", []))]
            }
            for g in groups
        ]

    def reset_to_defaults(self):
        reply = QMessageBox.question(
            self, "Сброс к типовым данным",
            "Заменить текущие данные таблицы 3.3 на типовые значения по умолчанию?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.Yes:
            self.groups = get_default_table_3_3_groups()
            self.rebuild_ui()

    def sync_from_widgets(self):
        if not self.group_blocks:
            return
        updated = []
        for block in self.group_blocks:
            g_name = block["group_edit"].text()
            g_note = block["note_edit"].text()
            rows = []
            for row_w in block["row_widgets"]:
                rows.append({
                    "element": row_w["element"].text(),
                    "strength": row_w["strength"].text(),
                    "grade": row_w["grade"].text(),
                })
            updated.append({
                "group": g_name,
                "note": g_note,
                "rows": rows
            })
        self.groups = updated

    def rebuild_ui(self):
        while self.groups_layout.count():
            child = self.groups_layout.takeAt(0)
            if child.widget():
                child.widget().deleteLater()
        self.group_blocks.clear()

        for g_idx, grp in enumerate(self.groups):
            frame = QFrame()
            frame.setFrameShape(QFrame.Shape.StyledPanel)
            frame.setStyleSheet("QFrame.groupBox { border: 1px solid #bbb; border-radius: 5px; padding: 6px; }")
            frame.setProperty("class", "groupBox")
            f_layout = QVBoxLayout(frame)
            f_layout.setSpacing(5)

            top_row = QHBoxLayout()
            group_edit = QLineEdit(grp.get("group", ""))
            group_edit.setPlaceholderText("Группа конструкций")
            top_row.addWidget(QLabel("Группа:"), stretch=0)
            top_row.addWidget(group_edit, stretch=2)

            note_edit = QLineEdit(grp.get("note", ""))
            note_edit.setPlaceholderText("Примечание")
            top_row.addWidget(QLabel("Примечание:"), stretch=0)
            top_row.addWidget(note_edit, stretch=2)

            del_group_btn = QPushButton("Удалить группу")
            del_group_btn.setStyleSheet("color: #c0392b;")
            del_group_btn.clicked.connect(lambda checked, gi=g_idx: self.delete_group(gi))
            top_row.addWidget(del_group_btn, stretch=0)
            f_layout.addLayout(top_row)

            col_hdr = QHBoxLayout()
            col_hdr.setContentsMargins(0, 2, 0, 0)
            lbl_el = QLabel("Элемент / материал")
            lbl_st = QLabel("Прочность, МПа")
            lbl_gr = QLabel("Класс (марка)")
            for lbl in (lbl_el, lbl_st, lbl_gr):
                lbl.setMaximumHeight(20)
                lbl.setStyleSheet("font-weight: bold; color: #333; border: none; padding: 0;")
            col_hdr.addWidget(lbl_el, stretch=3)
            col_hdr.addWidget(lbl_st, stretch=1)
            col_hdr.addWidget(lbl_gr, stretch=1)
            spacer_lbl = QLabel("")
            spacer_lbl.setFixedWidth(28)
            spacer_lbl.setStyleSheet("border: none;")
            col_hdr.addWidget(spacer_lbl, stretch=0)
            f_layout.addLayout(col_hdr)

            rows_container = QWidget()
            rows_layout = QVBoxLayout(rows_container)
            rows_layout.setContentsMargins(0, 0, 0, 0)
            rows_layout.setSpacing(3)

            row_widgets = []
            for r_idx, it in enumerate(grp.get("rows", [])):
                w = QWidget()
                i_row = QHBoxLayout(w)
                i_row.setContentsMargins(0, 0, 0, 0)

                el_edit = QLineEdit(it.get("element", ""))
                el_edit.setPlaceholderText("Наименование элемента / материала")
                i_row.addWidget(el_edit, stretch=3)

                st_edit = QLineEdit(it.get("strength", ""))
                st_edit.setPlaceholderText("Напр.: 24,5…24,8")
                i_row.addWidget(st_edit, stretch=1)

                gr_edit = QLineEdit(it.get("grade", ""))
                gr_edit.setPlaceholderText("Напр.: С16/20 или М100")
                i_row.addWidget(gr_edit, stretch=1)

                del_item_btn = QPushButton("✕")
                del_item_btn.setFixedWidth(28)
                del_item_btn.setStyleSheet("color: red; font-weight: bold;")
                del_item_btn.clicked.connect(
                    lambda checked, gi=g_idx, ri=r_idx: self.delete_item(gi, ri)
                )
                i_row.addWidget(del_item_btn, stretch=0)

                rows_layout.addWidget(w)

                row_widgets.append({
                    "element": el_edit,
                    "strength": st_edit,
                    "grade": gr_edit,
                })

            f_layout.addWidget(rows_container)

            add_item_btn = QPushButton("➕ Добавить строку в группу")
            add_item_btn.clicked.connect(lambda checked, gi=g_idx: self.add_item(gi))
            f_layout.addWidget(add_item_btn)

            self.groups_layout.addWidget(frame)
            self.group_blocks.append({
                "group_edit": group_edit,
                "note_edit": note_edit,
                "row_widgets": row_widgets,
            })

    def add_group(self):
        self.sync_from_widgets()
        self.groups.append({
            "group": "",
            "note": "",
            "rows": [{"element": "", "strength": "", "grade": ""}]
        })
        self.rebuild_ui()

    def delete_group(self, g_idx):
        self.sync_from_widgets()
        if len(self.groups) <= 1:
            QMessageBox.warning(self, "Предупреждение", "Должна остаться хотя бы одна группа.")
            return
        name = self.groups[g_idx]["group"].strip() or f"Группа №{g_idx + 1}"
        reply = QMessageBox.question(
            self, "Удаление группы",
            f'Удалить группу "{name}"?',
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.Yes:
            del self.groups[g_idx]
            self.rebuild_ui()

    def add_item(self, g_idx):
        self.sync_from_widgets()
        self.groups[g_idx]["rows"].append({"element": "", "strength": "", "grade": ""})
        self.rebuild_ui()

    def delete_item(self, g_idx, r_idx):
        self.sync_from_widgets()
        rows = self.groups[g_idx]["rows"]
        if len(rows) <= 1:
            QMessageBox.warning(self, "Предупреждение", "В группе должна остаться хотя бы одна строка.")
            return
        del rows[r_idx]
        self.rebuild_ui()

    def get_groups(self):
        self.sync_from_widgets()
        cleaned = []
        for grp in self.groups:
            g_name = grp.get("group", "").strip()
            g_note = grp.get("note", "").strip()
            valid_rows = []
            for it in grp.get("rows", []):
                el = it.get("element", "").strip()
                st = it.get("strength", "").strip()
                gr = it.get("grade", "").strip()
                if el or st or gr:
                    valid_rows.append({
                        "element": el or "—",
                        "strength": st or "—",
                        "grade": gr or "—",
                    })
            if g_name or valid_rows:
                cleaned.append({
                    "group": g_name or "—",
                    "note": g_note,
                    "rows": valid_rows if valid_rows else [{"element": "—", "strength": "—", "grade": "—"}],
                })
        return cleaned


# ================================================================
#  ДИАЛОГ РЕДАКТИРОВАНИЯ ПУНКТА 4.1 (Этаж | Зафиксированные изменения)
# ================================================================
class Section41Dialog(QDialog):
    """Редактор строк таблицы зафиксированных изменений для пункта 4.1."""
    def __init__(self, rows, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Редактирование пункта 4.1 (зафиксированные изменения)")
        self.resize(900, 620)

        self.rows = [dict(r) for r in rows] if rows is not None else get_default_sec_4_1_rows()
        self.row_widgets = []

        layout = QVBoxLayout(self)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll_widget = QWidget()
        self.form_layout = QVBoxLayout(scroll_widget)
        self.form_layout.setSpacing(6)

        hdr = QHBoxLayout()
        hdr.addWidget(QLabel("Этаж"), stretch=1)
        hdr.addWidget(QLabel("Зафиксированные изменения"), stretch=4)
        hdr.addWidget(QLabel(""), stretch=0)
        self.form_layout.addLayout(hdr)

        self.rows_container = QWidget()
        self.rows_layout = QVBoxLayout(self.rows_container)
        self.rows_layout.setSpacing(6)
        self.form_layout.addWidget(self.rows_container)

        actions = QHBoxLayout()
        add_btn = QPushButton("➕ Добавить строку (этаж)")
        add_btn.clicked.connect(self.add_row)
        actions.addWidget(add_btn)

        reset_btn = QPushButton("Сбросить к типовым")
        reset_btn.clicked.connect(self.reset_to_defaults)
        actions.addWidget(reset_btn)
        self.form_layout.addLayout(actions)

        scroll.setWidget(scroll_widget)
        layout.addWidget(scroll)

        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)

        self.rebuild_rows()

    def sync_from_widgets(self):
        if not self.row_widgets:
            return
        updated = []
        for floor_edit, changes_edit, _ in self.row_widgets:
            updated.append({
                "floor": floor_edit.text(),
                "changes": changes_edit.toPlainText(),
            })
        self.rows = updated

    def reset_to_defaults(self):
        reply = QMessageBox.question(
            self, "Сброс к типовым данным",
            "Заменить текущие строки п. 4.1 на типовые значения?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.Yes:
            self.rows = get_default_sec_4_1_rows()
            self.rebuild_rows()

    def rebuild_rows(self):
        while self.rows_layout.count():
            child = self.rows_layout.takeAt(0)
            if child.widget():
                child.widget().deleteLater()
        self.row_widgets.clear()

        for idx, r in enumerate(self.rows):
            w = QWidget()
            row_l = QHBoxLayout(w)
            row_l.setContentsMargins(0, 0, 0, 0)

            floor_edit = QLineEdit(r.get("floor", ""))
            floor_edit.setPlaceholderText("Напр.: 1 этаж или подвал")
            row_l.addWidget(floor_edit, stretch=1)

            changes_edit = QTextEdit()
            changes_edit.setPlaceholderText("Введите перечень изменений...")
            changes_edit.setMaximumHeight(95)
            changes_edit.setPlainText(r.get("changes", ""))
            row_l.addWidget(changes_edit, stretch=4)

            del_btn = QPushButton("✕")
            del_btn.setFixedWidth(30)
            del_btn.setStyleSheet("color: red; font-weight: bold;")
            del_btn.clicked.connect(lambda checked, i=idx: self.delete_row(i))
            row_l.addWidget(del_btn, stretch=0)

            self.rows_layout.addWidget(w)
            self.row_widgets.append((floor_edit, changes_edit, del_btn))

    def add_row(self):
        self.sync_from_widgets()
        self.rows.append({"floor": "", "changes": ""})
        self.rebuild_rows()

    def delete_row(self, index):
        self.sync_from_widgets()
        if len(self.rows) <= 1:
            QMessageBox.warning(self, "Предупреждение", "Должна остаться хотя бы одна строка.")
            return
        del self.rows[index]
        self.rebuild_rows()

    def get_rows(self):
        self.sync_from_widgets()
        cleaned = []
        for r in self.rows:
            fl = r.get("floor", "").strip()
            ch = r.get("changes", "").strip()
            if fl or ch:
                cleaned.append({
                    "floor": fl or "—",
                    "changes": ch or "—",
                })
        return cleaned


# ================================================================
#  ДИАЛОГ РЕДАКТИРОВАНИЯ ТАБЛИЦЫ 4.2 (Группы элементов + автонумерация МД)
# ================================================================
class DefectsTableDialog(QDialog):
    """Групповой редактор ведомости дефектов (таблица 4.2) с автонумерацией марок."""
    def __init__(self, groups, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Редактирование таблицы 4.2 (ведомость дефектов)")
        self.resize(1040, 680)

        self.groups = self._clone_groups(groups) if groups is not None else get_default_defects_groups()
        self.group_blocks = []

        layout = QVBoxLayout(self)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll_widget = QWidget()
        self.main_form_layout = QVBoxLayout(scroll_widget)
        self.main_form_layout.setSpacing(10)

        self.groups_container = QWidget()
        self.groups_layout = QVBoxLayout(self.groups_container)
        self.groups_layout.setSpacing(10)
        self.main_form_layout.addWidget(self.groups_container)

        bottom_actions = QHBoxLayout()
        add_group_btn = QPushButton("➕ Добавить элемент конструкции")
        add_group_btn.setStyleSheet("font-weight: bold; padding: 6px;")
        add_group_btn.clicked.connect(self.add_group)
        bottom_actions.addWidget(add_group_btn)

        reset_btn = QPushButton("Сбросить к типовым")
        reset_btn.setStyleSheet("padding: 6px;")
        reset_btn.clicked.connect(self.reset_to_defaults)
        bottom_actions.addWidget(reset_btn)

        self.main_form_layout.addLayout(bottom_actions)

        scroll.setWidget(scroll_widget)
        layout.addWidget(scroll)

        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)

        self.rebuild_ui()

    def _clone_groups(self, groups):
        return [
            {
                "element": g.get("element", ""),
                "rows": [dict(it) for it in g.get("rows", [])]
            }
            for g in groups
        ]

    def reset_to_defaults(self):
        reply = QMessageBox.question(
            self, "Сброс к типовым данным",
            "Заменить текущие данные таблицы 4.2 на типовые значения по умолчанию?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.Yes:
            self.groups = get_default_defects_groups()
            self.rebuild_ui()

    def sync_from_widgets(self):
        if not self.group_blocks:
            return
        updated = []
        for block in self.group_blocks:
            el_name = block["element_edit"].text()
            rows = []
            for row_w in block["row_widgets"]:
                rows.append({
                    "name": row_w["name"].toPlainText(),
                    "defect_class": row_w["defect_class"].text(),
                    "spread": row_w["spread"].text(),
                    "location": row_w["location"].toPlainText(),
                })
            updated.append({
                "element": el_name,
                "rows": rows
            })
        self.groups = updated

    def rebuild_ui(self):
        while self.groups_layout.count():
            child = self.groups_layout.takeAt(0)
            if child.widget():
                child.widget().deleteLater()
        self.group_blocks.clear()

        mark_counter = 1

        for g_idx, grp in enumerate(self.groups):
            frame = QFrame()
            frame.setFrameShape(QFrame.Shape.StyledPanel)
            frame.setStyleSheet("QFrame.groupBox { border: 1px solid #bbb; border-radius: 5px; padding: 6px; }")
            frame.setProperty("class", "groupBox")
            f_layout = QVBoxLayout(frame)
            f_layout.setSpacing(5)

            top_row = QHBoxLayout()
            el_edit = QLineEdit(grp.get("element", ""))
            el_edit.setPlaceholderText("Элемент конструкций (например: Стены, Перекрытия, Окна)")
            lbl_title = QLabel("Элемент конструкций:")
            lbl_title.setStyleSheet("font-weight: bold; border: none;")
            top_row.addWidget(lbl_title, stretch=0)
            top_row.addWidget(el_edit, stretch=1)

            del_group_btn = QPushButton("Удалить элемент")
            del_group_btn.setStyleSheet("color: #c0392b;")
            del_group_btn.clicked.connect(lambda checked, gi=g_idx: self.delete_group(gi))
            top_row.addWidget(del_group_btn, stretch=0)
            f_layout.addLayout(top_row)

            col_hdr = QHBoxLayout()
            col_hdr.setContentsMargins(0, 2, 0, 0)
            lbl_mk = QLabel("МД")
            lbl_nm = QLabel("Наименование дефекта")
            lbl_cl = QLabel("Класс")
            lbl_sp = QLabel("Степень распр.")
            lbl_lc = QLabel("Местоположение")
            for lbl in (lbl_mk, lbl_nm, lbl_cl, lbl_sp, lbl_lc):
                lbl.setMaximumHeight(20)
                lbl.setStyleSheet("font-weight: bold; color: #333; border: none; padding: 0;")
            lbl_mk.setFixedWidth(34)
            col_hdr.addWidget(lbl_mk, stretch=0)
            col_hdr.addWidget(lbl_nm, stretch=4)
            col_hdr.addWidget(lbl_cl, stretch=1)
            col_hdr.addWidget(lbl_sp, stretch=1)
            col_hdr.addWidget(lbl_lc, stretch=3)
            spacer_lbl = QLabel("")
            spacer_lbl.setFixedWidth(28)
            spacer_lbl.setStyleSheet("border: none;")
            col_hdr.addWidget(spacer_lbl, stretch=0)
            f_layout.addLayout(col_hdr)

            rows_container = QWidget()
            rows_layout = QVBoxLayout(rows_container)
            rows_layout.setContentsMargins(0, 0, 0, 0)
            rows_layout.setSpacing(4)

            row_widgets = []
            for r_idx, it in enumerate(grp.get("rows", [])):
                w = QWidget()
                i_row = QHBoxLayout(w)
                i_row.setContentsMargins(0, 0, 0, 0)

                mk_label = QLabel(str(mark_counter))
                mk_label.setFixedWidth(34)
                mk_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
                mk_label.setStyleSheet("font-weight: bold; color: #2b5b84; border: none;")
                i_row.addWidget(mk_label, stretch=0)
                mark_counter += 1

                nm_edit = QTextEdit()
                nm_edit.setPlaceholderText("Наименование дефекта...")
                nm_edit.setMaximumHeight(68)
                nm_edit.setPlainText(it.get("name", ""))
                i_row.addWidget(nm_edit, stretch=4)

                cl_edit = QLineEdit(it.get("defect_class", ""))
                cl_edit.setPlaceholderText("1, 2, 3")
                i_row.addWidget(cl_edit, stretch=1)

                sp_edit = QLineEdit(it.get("spread", ""))
                sp_edit.setPlaceholderText("1, 2, 3")
                i_row.addWidget(sp_edit, stretch=1)

                lc_edit = QTextEdit()
                lc_edit.setPlaceholderText("Местоположение...")
                lc_edit.setMaximumHeight(68)
                lc_edit.setPlainText(it.get("location", ""))
                i_row.addWidget(lc_edit, stretch=3)

                del_item_btn = QPushButton("✕")
                del_item_btn.setFixedWidth(28)
                del_item_btn.setStyleSheet("color: red; font-weight: bold;")
                del_item_btn.clicked.connect(
                    lambda checked, gi=g_idx, ri=r_idx: self.delete_item(gi, ri)
                )
                i_row.addWidget(del_item_btn, stretch=0)

                rows_layout.addWidget(w)

                row_widgets.append({
                    "name": nm_edit,
                    "defect_class": cl_edit,
                    "spread": sp_edit,
                    "location": lc_edit,
                })

            f_layout.addWidget(rows_container)

            add_item_btn = QPushButton("➕ Добавить дефект для элемента")
            add_item_btn.clicked.connect(lambda checked, gi=g_idx: self.add_item(gi))
            f_layout.addWidget(add_item_btn)

            self.groups_layout.addWidget(frame)
            self.group_blocks.append({
                "element_edit": el_edit,
                "row_widgets": row_widgets,
            })

    def add_group(self):
        self.sync_from_widgets()
        self.groups.append({
            "element": "",
            "rows": [{"name": "", "defect_class": "", "spread": "", "location": ""}]
        })
        self.rebuild_ui()

    def delete_group(self, g_idx):
        self.sync_from_widgets()
        if len(self.groups) <= 1:
            QMessageBox.warning(self, "Предупреждение", "Должен остаться хотя бы один элемент конструкции.")
            return
        name = self.groups[g_idx]["element"].strip() or f"Элемент №{g_idx + 1}"
        reply = QMessageBox.question(
            self, "Удаление элемента",
            f'Удалить элемент "{name}" со всеми его дефектами?',
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.Yes:
            del self.groups[g_idx]
            self.rebuild_ui()

    def add_item(self, g_idx):
        self.sync_from_widgets()
        self.groups[g_idx]["rows"].append({
            "name": "",
            "defect_class": "",
            "spread": "",
            "location": "",
        })
        self.rebuild_ui()

    def delete_item(self, g_idx, r_idx):
        self.sync_from_widgets()
        rows = self.groups[g_idx]["rows"]
        if len(rows) <= 1:
            QMessageBox.warning(self, "Предупреждение", "У элемента должен остаться хотя бы один дефект.")
            return
        del rows[r_idx]
        self.rebuild_ui()

    def get_groups(self):
        self.sync_from_widgets()
        cleaned = []
        for grp in self.groups:
            el_name = grp.get("element", "").strip()
            valid_rows = []
            for it in grp.get("rows", []):
                nm = it.get("name", "").strip()
                dc = it.get("defect_class", "").strip()
                sp = it.get("spread", "").strip()
                lc = it.get("location", "").strip()
                if nm or dc or sp or lc:
                    valid_rows.append({
                        "name": nm or "—",
                        "defect_class": dc or "—",
                        "spread": sp or "—",
                        "location": lc or "—",
                    })
            if el_name or valid_rows:
                cleaned.append({
                    "element": el_name or "—",
                    "rows": valid_rows if valid_rows else [{
                        "name": "—", "defect_class": "—", "spread": "—", "location": "—"
                    }],
                })
        return cleaned


# ================================================================
#  ДИАЛОГ РЕДАКТИРОВАНИЯ ТАБЛИЦЫ 5.1 (Оценка технического состояния и износа)
# ================================================================
class Table51Dialog(QDialog):
    """Редактор строк таблицы 5.1 с автоподтягиванием элементов и марок из таблиц 3.2 и 4.2."""
    def __init__(self, rows, auto_builder_fn, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Редактирование таблицы 5.1 (оценка состояния и износа)")
        self.resize(1120, 620)

        self.auto_builder_fn = auto_builder_fn
        self.rows = [dict(r) for r in rows] if rows else self.auto_builder_fn()
        self.row_widgets = []

        layout = QVBoxLayout(self)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll_widget = QWidget()
        self.form_layout = QVBoxLayout(scroll_widget)
        self.form_layout.setSpacing(6)

        hdr = QHBoxLayout()
        hdr_specs = [
            ("№", 0, 32),
            ("Элемент конструкций", 3, None),
            ("Марка дефектов", 2, None),
            ("Степ. отв.", 1, None),
            ("Кат. (дефекты)", 1, None),
            ("Кат. (расчёты)", 1, None),
            ("Износ физ., %", 1, None),
            ("Износ мор., %", 1, None),
            ("", 0, 28),
        ]
        for title, stretch, fixed_w in hdr_specs:
            lbl = QLabel(title)
            lbl.setStyleSheet("font-weight: bold; color: #333;")
            if fixed_w is not None:
                lbl.setFixedWidth(fixed_w)
            hdr.addWidget(lbl, stretch=stretch)
        self.form_layout.addLayout(hdr)

        self.rows_container = QWidget()
        self.rows_layout = QVBoxLayout(self.rows_container)
        self.rows_layout.setSpacing(5)
        self.form_layout.addWidget(self.rows_container)

        actions = QHBoxLayout()
        add_btn = QPushButton("➕ Добавить строку")
        add_btn.setStyleSheet("font-weight: bold; padding: 6px;")
        add_btn.clicked.connect(self.add_row)
        actions.addWidget(add_btn)

        auto_btn = QPushButton("🔄 Автозаполнить из таблиц 3.2 и 4.2")
        auto_btn.setStyleSheet("padding: 6px; background-color: #27ae60; color: white; font-weight: bold;")
        auto_btn.clicked.connect(self.reload_from_tables)
        actions.addWidget(auto_btn)

        self.form_layout.addLayout(actions)

        scroll.setWidget(scroll_widget)
        layout.addWidget(scroll)

        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)

        self.rebuild_rows()

    def sync_from_widgets(self):
        if not self.row_widgets:
            return
        updated = []
        for idx, rw in enumerate(self.row_widgets, start=1):
            updated.append({
                "num": str(idx),
                "element": rw["element"].text(),
                "marks": rw["marks"].text(),
                "responsibility": rw["responsibility"].text(),
                "cat_defects": rw["cat_defects"].text(),
                "cat_calc": rw["cat_calc"].text(),
                "wear_phys": rw["wear_phys"].text(),
                "wear_moral": rw["wear_moral"].text(),
            })
        self.rows = updated

    def reload_from_tables(self):
        reply = QMessageBox.question(
            self, "Автозаполнение таблицы 5.1",
            "Перезаполнить таблицу 5.1 по данным из таблиц 3.2 и 4.2?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.Yes:
            self.rows = self.auto_builder_fn()
            self.rebuild_rows()

    def rebuild_rows(self):
        while self.rows_layout.count():
            child = self.rows_layout.takeAt(0)
            if child.widget():
                child.widget().deleteLater()
        self.row_widgets.clear()

        for idx, r in enumerate(self.rows, start=1):
            w = QWidget()
            row_l = QHBoxLayout(w)
            row_l.setContentsMargins(0, 0, 0, 0)

            num_lbl = QLabel(str(idx))
            num_lbl.setFixedWidth(32)
            num_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
            num_lbl.setStyleSheet("font-weight: bold; color: #2b5b84;")
            row_l.addWidget(num_lbl, stretch=0)

            el_edit = QLineEdit(r.get("element", ""))
            el_edit.setPlaceholderText("Элемент конструкций")
            row_l.addWidget(el_edit, stretch=3)

            mk_edit = QLineEdit(r.get("marks", ""))
            mk_edit.setPlaceholderText("Напр.: 1-3 или –")
            row_l.addWidget(mk_edit, stretch=2)

            resp_edit = QLineEdit(r.get("responsibility", ""))
            resp_edit.setPlaceholderText("1 или 2")
            resp_edit.setAlignment(Qt.AlignmentFlag.AlignCenter)
            row_l.addWidget(resp_edit, stretch=1)

            cat_d_edit = QLineEdit(r.get("cat_defects", ""))
            cat_d_edit.setPlaceholderText("I, II, III, IV")
            cat_d_edit.setAlignment(Qt.AlignmentFlag.AlignCenter)
            row_l.addWidget(cat_d_edit, stretch=1)

            cat_c_edit = QLineEdit(r.get("cat_calc", "–"))
            cat_c_edit.setPlaceholderText("–")
            cat_c_edit.setAlignment(Qt.AlignmentFlag.AlignCenter)
            row_l.addWidget(cat_c_edit, stretch=1)

            w_phys_edit = QLineEdit(r.get("wear_phys", ""))
            w_phys_edit.setPlaceholderText("15")
            w_phys_edit.setAlignment(Qt.AlignmentFlag.AlignCenter)
            row_l.addWidget(w_phys_edit, stretch=1)

            w_moral_edit = QLineEdit(r.get("wear_moral", "–"))
            w_moral_edit.setPlaceholderText("–")
            w_moral_edit.setAlignment(Qt.AlignmentFlag.AlignCenter)
            row_l.addWidget(w_moral_edit, stretch=1)

            del_btn = QPushButton("✕")
            del_btn.setFixedWidth(28)
            del_btn.setStyleSheet("color: red; font-weight: bold;")
            del_btn.clicked.connect(lambda checked, i=idx - 1: self.delete_row(i))
            row_l.addWidget(del_btn, stretch=0)

            self.rows_layout.addWidget(w)
            self.row_widgets.append({
                "element": el_edit,
                "marks": mk_edit,
                "responsibility": resp_edit,
                "cat_defects": cat_d_edit,
                "cat_calc": cat_c_edit,
                "wear_phys": w_phys_edit,
                "wear_moral": w_moral_edit,
            })

    def add_row(self):
        self.sync_from_widgets()
        self.rows.append({
            "num": str(len(self.rows) + 1),
            "element": "",
            "marks": "–",
            "responsibility": "1",
            "cat_defects": "I",
            "cat_calc": "–",
            "wear_phys": "10",
            "wear_moral": "–",
        })
        self.rebuild_rows()

    def delete_row(self, index):
        self.sync_from_widgets()
        if len(self.rows) <= 1:
            QMessageBox.warning(self, "Предупреждение", "В таблице 5.1 должна остаться хотя бы одна строка.")
            return
        del self.rows[index]
        self.rebuild_rows()

    def get_rows(self):
        self.sync_from_widgets()
        cleaned = []
        for idx, r in enumerate(self.rows, start=1):
            el = r.get("element", "").strip()
            if not el:
                continue
            cleaned.append({
                "num": str(idx),
                "element": el,
                "marks": r.get("marks", "").strip() or "–",
                "responsibility": r.get("responsibility", "").strip() or "1",
                "cat_defects": r.get("cat_defects", "").strip() or "I",
                "cat_calc": r.get("cat_calc", "").strip() or "–",
                "wear_phys": r.get("wear_phys", "").strip() or "10",
                "wear_moral": r.get("wear_moral", "").strip() or "–",
            })
        return cleaned


# ================================================================
#  ДИАЛОГ НАСТРОЙКИ ПУНКТА 6.2 (Формулировки категорий и ТНПА)
# ================================================================
class Section62Dialog(QDialog):
    """Редактор формулировок по категориям технического состояния и обозначения ТНПА для п. 6.2."""
    def __init__(self, norm_doc: str, cat_meta: dict, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Настройка пункта 6.2 (формулировки по категориям и ТНПА)")
        self.resize(920, 680)

        self.norm_doc = norm_doc or "СН 1.04.01-2020"
        defaults = get_default_sec_6_2_meta()
        self.cat_meta = {
            c: {
                "title": (cat_meta.get(c, {}).get("title") or defaults[c]["title"]),
                "summary": (cat_meta.get(c, {}).get("summary") or defaults[c]["summary"]),
            }
            for c in ("I", "II", "III", "IV", "V")
        }
        self.widgets = {}

        layout = QVBoxLayout(self)

        top_form = QFormLayout()
        self.input_norm_doc = QLineEdit(self.norm_doc)
        self.input_norm_doc.setPlaceholderText("Напр.: СН 1.04.01-2020 или ТКП 45-1.04-305-2016")
        top_form.addRow("Обозначение ТНПА в п. 6.2:", self.input_norm_doc)
        layout.addLayout(top_form)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll_widget = QWidget()
        self.cards_layout = QVBoxLayout(scroll_widget)
        self.cards_layout.setSpacing(8)

        for cat in ("I", "II", "III", "IV", "V"):
            frame = QFrame()
            frame.setFrameShape(QFrame.Shape.StyledPanel)
            frame.setStyleSheet("QFrame.catCard { border: 1px solid #bbb; border-radius: 5px; padding: 6px; }")
            frame.setProperty("class", "catCard")
            f_l = QFormLayout(frame)
            f_l.setSpacing(4)

            hdr_lbl = QLabel(f"Категория {cat} ({cat}-категория)")
            hdr_lbl.setStyleSheet("font-weight: bold; color: #2b5b84;")
            f_l.addRow(hdr_lbl)

            title_edit = QLineEdit(self.cat_meta[cat]["title"])
            title_edit.setPlaceholderText("Наименование категории (в кавычках)")
            f_l.addRow("Наименование:", title_edit)

            summary_edit = QTextEdit()
            summary_edit.setMaximumHeight(72)
            summary_edit.setPlainText(self.cat_meta[cat]["summary"])
            f_l.addRow("Формулировка вывода:", summary_edit)

            self.cards_layout.addWidget(frame)
            self.widgets[cat] = {"title": title_edit, "summary": summary_edit}

        reset_btn = QPushButton("Сбросить формулировки к типовым (СН 1.04.01-2020)")
        reset_btn.setStyleSheet("padding: 6px;")
        reset_btn.clicked.connect(self.reset_to_defaults)
        self.cards_layout.addWidget(reset_btn)

        scroll.setWidget(scroll_widget)
        layout.addWidget(scroll)

        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)

    def reset_to_defaults(self):
        reply = QMessageBox.question(
            self, "Сброс формулировок",
            "Вернуть стандартные формулировки категорий по СН 1.04.01-2020?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        if reply == QMessageBox.StandardButton.Yes:
            defaults = get_default_sec_6_2_meta()
            self.input_norm_doc.setText("СН 1.04.01-2020")
            for cat in ("I", "II", "III", "IV", "V"):
                self.widgets[cat]["title"].setText(defaults[cat]["title"])
                self.widgets[cat]["summary"].setPlainText(defaults[cat]["summary"])

    def get_data(self):
        defaults = get_default_sec_6_2_meta()
        norm_doc = self.input_norm_doc.text().strip() or "СН 1.04.01-2020"
        updated_meta = {}
        for cat in ("I", "II", "III", "IV", "V"):
            t_val = self.widgets[cat]["title"].text().strip() or defaults[cat]["title"]
            s_val = self.widgets[cat]["summary"].toPlainText().strip() or defaults[cat]["summary"]
            updated_meta[cat] = {"title": t_val, "summary": s_val}
        return norm_doc, updated_meta


# ================================================================
#  ДИАЛОГ РЕДАКТИРОВАНИЯ ТАБЛИЦЫ 6.1 (Причины дефектов)
# ================================================================
class Section61Dialog(QDialog):
    """Редактор таблицы 6.1 (причины дефектов и привязка номеров МД)."""
    def __init__(self, rows, auto_builder_fn, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Редактирование таблицы 6.1 (причины дефектов)")
        self.resize(940, 580)

        self.auto_builder_fn = auto_builder_fn
        self.rows = [dict(r) for r in rows] if rows else self.auto_builder_fn()
        self.row_widgets = []

        layout = QVBoxLayout(self)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll_widget = QWidget()
        self.form_layout = QVBoxLayout(scroll_widget)
        self.form_layout.setSpacing(6)

        hdr = QHBoxLayout()
        hdr.addWidget(QLabel("Причина появления повреждений"), stretch=4)
        hdr.addWidget(QLabel("Дефект № (МД)"), stretch=1)
        hdr.addWidget(QLabel(""), stretch=0)
        self.form_layout.addLayout(hdr)

        self.rows_container = QWidget()
        self.rows_layout = QVBoxLayout(self.rows_container)
        self.rows_layout.setSpacing(5)
        self.form_layout.addWidget(self.rows_container)

        actions = QHBoxLayout()
        add_btn = QPushButton("➕ Добавить причину")
        add_btn.clicked.connect(self.add_row)
        actions.addWidget(add_btn)

        auto_btn = QPushButton("🔄 Автораспределить по дефектам из 4.2")
        auto_btn.setStyleSheet("background-color: #27ae60; color: white; font-weight: bold; padding: 6px;")
        auto_btn.clicked.connect(self.reload_auto)
        actions.addWidget(auto_btn)
        self.form_layout.addLayout(actions)

        scroll.setWidget(scroll_widget)
        layout.addWidget(scroll)

        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)

        self.rebuild_rows()

    def sync_from_widgets(self):
        if not self.row_widgets:
            return
        self.rows = [
            {
                "reason": r_edit.toPlainText(),
                "defect_marks": m_edit.text(),
            }
            for r_edit, m_edit, _ in self.row_widgets
        ]

    def reload_auto(self):
        self.rows = self.auto_builder_fn()
        self.rebuild_rows()

    def rebuild_rows(self):
        while self.rows_layout.count():
            child = self.rows_layout.takeAt(0)
            if child.widget():
                child.widget().deleteLater()
        self.row_widgets.clear()

        for idx, r in enumerate(self.rows):
            w = QWidget()
            row_l = QHBoxLayout(w)
            row_l.setContentsMargins(0, 0, 0, 0)

            r_edit = QTextEdit()
            r_edit.setMaximumHeight(64)
            r_edit.setPlainText(r.get("reason", ""))
            row_l.addWidget(r_edit, stretch=4)

            m_edit = QLineEdit(r.get("defect_marks", ""))
            m_edit.setPlaceholderText("Напр.: 1, 3, 4")
            m_edit.setAlignment(Qt.AlignmentFlag.AlignCenter)
            row_l.addWidget(m_edit, stretch=1)

            del_btn = QPushButton("✕")
            del_btn.setFixedWidth(28)
            del_btn.setStyleSheet("color: red; font-weight: bold;")
            del_btn.clicked.connect(lambda checked, i=idx: self.delete_row(i))
            row_l.addWidget(del_btn, stretch=0)

            self.rows_layout.addWidget(w)
            self.row_widgets.append((r_edit, m_edit, del_btn))

    def add_row(self):
        self.sync_from_widgets()
        self.rows.append({"reason": "", "defect_marks": ""})
        self.rebuild_rows()

    def delete_row(self, index):
        self.sync_from_widgets()
        if len(self.rows) <= 1:
            return
        del self.rows[index]
        self.rebuild_rows()

    def get_rows(self):
        self.sync_from_widgets()
        return [
            {
                "reason": r["reason"].strip(),
                "defect_marks": r["defect_marks"].strip() or "–",
            }
            for r in self.rows
            if r["reason"].strip()
        ]


# ================================================================
#  ГЛАВНОЕ ОКНО – ГЕНЕРАТОР
# ================================================================
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Генератор технических заключений (БКП)")
        self.resize(900, 1040)

        self.last_generated_vol1 = None
        self.last_generated_vol2 = None
        self.table_rows = []
        self.table_3_3_groups = []
        self.sec_4_1_rows = []
        self.defects_groups = []
        self.table_5_1_rows = []
        self.table_5_1_customized = False
        self.sec_6_2_norm_doc = "СН 1.04.01-2020"
        self.sec_6_2_meta = get_default_sec_6_2_meta()
        self.sec_6_1_rows = []
        self.sec_6_1_customized = False

        self.tabs = QTabWidget()
        self.setCentralWidget(self.tabs)

        self.tab1 = QWidget()
        self.tab2 = QWidget()
        self.tabs.addTab(self.tab1, "Том 1 (Общая часть)")
        self.tabs.addTab(self.tab2, "Том 2 (Технический отчет)")

        self.init_tab1()
        self.init_tab2()
        self.init_table_rows()
        self.init_table_3_3_groups()
        self.init_sec_4_1_rows()
        self.init_defects_rows()
        self.refresh_no_defects_elements()
        self.sync_table_5_1_auto(force=True)
        self.sync_sec_6_1_auto(force=True)

    def init_table_rows(self):
        self.table_rows = [
            {"label": "Конструктивная схема", "description": ""},
            {"label": "Фундаменты", "description": ""},
            {"label": "Стены", "description": ""},
            {"label": "Перегородки", "description": ""},
            {"label": "Перекрытия", "description": ""},
            {"label": "Покрытие", "description": ""},
            {"label": "Кровля", "description": ""},
            {"label": "Лестница", "description": ""},
            {"label": "Полы", "description": ""},
            {"label": "Окна", "description": ""},
            {"label": "Двери, ворота", "description": ""},
        ]
        self.update_table3_status()

    def init_table_3_3_groups(self):
        self.table_3_3_groups = get_default_table_3_3_groups()
        self.update_table33_status()

    def init_sec_4_1_rows(self):
        self.sec_4_1_rows = get_default_sec_4_1_rows()
        self.update_sec41_status()

    def init_defects_rows(self):
        self.defects_groups = get_default_defects_groups()
        self.update_defects_status()

    def update_table3_status(self):
        if not hasattr(self, "lbl_table3_status"):
            return
        total = len(self.table_rows)
        filled = sum(1 for r in self.table_rows if r.get("description", "").strip())
        self.lbl_table3_status.setText(f"Строк в таблице 3.2: {total} (заполнено описаний: {filled})")

    def update_table33_status(self):
        if not hasattr(self, "lbl_table33_status"):
            return
        if not self.check_has_table_3_3.isChecked():
            self.lbl_table33_status.setText("Таблица 3.3 отключена (в шаблон не выводится)")
            return
        g_cnt = len(self.table_3_3_groups)
        r_cnt = sum(len(g.get("rows", [])) for g in self.table_3_3_groups)
        self.lbl_table33_status.setText(f"Групп: {g_cnt}, строк измерений: {r_cnt}")

    def update_sec41_status(self):
        if not hasattr(self, "lbl_sec41_status"):
            return
        if not self.check_has_sec_4_1_table.isChecked():
            self.lbl_sec41_status.setText("Используется стандартный текст из шаблона")
            return
        self.lbl_sec41_status.setText(f"Таблица включена (строк по этажам: {len(self.sec_4_1_rows)})")

    def update_defects_status(self):
        if not hasattr(self, "lbl_defects_status"):
            return
        if not self.check_has_defects_table.isChecked():
            self.lbl_defects_status.setText("Без дефектов (используется текст из шаблона)")
            return
        g_cnt = len(self.defects_groups)
        d_cnt = sum(len(g.get("rows", [])) for g in self.defects_groups)
        self.lbl_defects_status.setText(f"Таблица 4.2 включена (элементов: {g_cnt}, дефектов: {d_cnt})")

    def update_table51_status(self):
        if not hasattr(self, "lbl_table51_status"):
            return
        mode = "отредактирована вручную" if self.table_5_1_customized else "автоподбор из 3.2 и 4.2"
        t61_mode = "ручная" if self.sec_6_1_customized else "авто из 4.2"
        self.lbl_table51_status.setText(
            f"Табл. 5.1: {len(self.table_5_1_rows)} строк ({mode}) | "
            f"Табл. 6.1: {len(self.sec_6_1_rows)} строк ({t61_mode}) | ТНПА п. 6.2: {self.sec_6_2_norm_doc}"
        )

    def on_toggle_table_3_3(self, checked):
        self.btn_edit_table33.setEnabled(checked)
        self.update_table33_status()
        self.refresh_no_defects_elements()

    def on_toggle_sec_4_1_table(self, checked):
        self.btn_edit_sec41.setEnabled(checked)
        self.update_sec41_status()

    def on_toggle_defects_table(self, checked):
        self.btn_edit_defects.setEnabled(checked)
        if hasattr(self, "no_defects_widget"):
            self.no_defects_widget.setEnabled(not checked)
        self.update_defects_status()
        self.sync_table_5_1_auto(force=False)
        self.sync_sec_6_1_auto(force=False)

    def _infer_responsibility(self, element_name: str) -> str:
        low = element_name.lower()
        primary_keywords = (
            "фундамент", "стен", "колонн", "стойк", "столб",
            "балк", "ригел", "ферм", "прогон", "перекрыт",
            "покрыт", "стропил", "лестниц", "балкон"
        )
        return "1" if any(k in low for k in primary_keywords) else "2"

    def build_auto_table_5_1_rows(self):
        """
        Формирует строки таблицы 5.1 автоматически из заполненных строительных конструкций
        таблицы 3.2 и таблицы дефектов 4.2 (без неконструктивных позиций вроде планировки;
        отмостка остаётся).
        """
        empty_markers = {
            "", "-", "—", "–", "нет", "отсутствует",
            "отсутствуют", "не предусмотрены", "не предусмотрено"
        }
        non_structural_labels = {
            "конструктивная схема",
            "прилегающая территория",
            "планировка",
            "вертикальная планировка",
            "благоустройство",
        }

        def normalize_elem_key(name: str) -> str:
            low = name.strip().lower()
            aliases = {
                "фундамент": "фундаменты",
                "стена": "стены",
                "перегородка": "перегородки",
                "перекрытие": "перекрытия",
                "покрытия": "покрытие",
                "кровли": "кровля",
                "лестницы": "лестница",
                "пол": "полы",
                "окно": "окна",
                "дверь": "двери, ворота",
                "двери": "двери, ворота",
                "ворота": "двери, ворота",
                "балкон": "балконы",
                "колонна": "колонны",
                "ригель": "ригели",
                "балка": "балки",
                "ферма": "фермы",
                "отмостки": "отмостка",
            }
            return aliases.get(low, low)

        defects_by_elem = {}
        if self.check_has_defects_table.isChecked():
            mark_counter = 1
            for grp in self.defects_groups:
                el_raw = grp.get("element", "").strip()
                el_key = normalize_elem_key(el_raw)
                for it in grp.get("rows", []):
                    nm = it.get("name", "").strip()
                    dc = it.get("defect_class", "").strip()
                    sp = it.get("spread", "").strip()
                    lc = it.get("location", "").strip()
                    if not nm and not lc and not dc and not sp:
                        continue
                    entry = defects_by_elem.setdefault(el_key, {
                        "display_name": el_raw,
                        "marks": [],
                        "classes": [],
                    })
                    entry["marks"].append(mark_counter)
                    m_cls = re.search(r"[123]", dc)
                    if m_cls:
                        entry["classes"].append(int(m_cls.group(0)))
                    mark_counter += 1

        ordered_elements = []
        seen_keys = set()

        for row in self.table_rows:
            lbl = row.get("label", "").strip()
            desc = row.get("description", "").strip()
            low = lbl.lower()
            norm_key = normalize_elem_key(lbl)
            if not lbl or low in non_structural_labels or norm_key in non_structural_labels:
                continue
            if desc.lower() in empty_markers:
                continue
            if norm_key not in seen_keys:
                ordered_elements.append((norm_key, lbl))
                seen_keys.add(norm_key)

        if self.check_has_defects_table.isChecked():
            for el_key, info in defects_by_elem.items():
                if not el_key or el_key in non_structural_labels or el_key in seen_keys:
                    continue
                ordered_elements.append((el_key, info["display_name"]))
                seen_keys.add(el_key)

        if not ordered_elements:
            defaults = ["Фундаменты", "Стены", "Перекрытия", "Кровля", "Полы", "Окна", "Двери"]
            ordered_elements = [(normalize_elem_key(x), x) for x in defaults]

        result = []
        for idx, (norm_key, el_name) in enumerate(ordered_elements, start=1):
            d_info = defects_by_elem.get(norm_key)

            if d_info and d_info["marks"]:
                marks_str = format_marks_ranges(d_info["marks"])
                classes = d_info["classes"]
                worst_cls = min(classes) if classes else 3
                if worst_cls == 1:
                    cat_def = "IV"
                    wear_p = "55"
                elif worst_cls == 2:
                    cat_def = "II"
                    wear_p = "25"
                else:
                    cat_def = "II"
                    wear_p = "20"
            else:
                marks_str = "–"
                cat_def = "I"
                wear_p = "10"

            result.append({
                "num": str(idx),
                "element": el_name,
                "marks": marks_str,
                "responsibility": self._infer_responsibility(el_name),
                "cat_defects": cat_def,
                "cat_calc": "–",
                "wear_phys": wear_p,
                "wear_moral": "–",
            })

        return result

    def sync_table_5_1_auto(self, force: bool = False):
        """Обновляет таблицу 5.1 автоматически, если пользователь ещё не менял её вручную (или при force=True)."""
        if force or not self.table_5_1_customized:
            self.table_5_1_rows = self.build_auto_table_5_1_rows()
            if force:
                self.table_5_1_customized = False
        self.update_table51_status()

    def build_auto_sec_6_1_rows(self):
        """Автоматически распределяет номера дефектов из таблицы 4.2 по типовым причинам таблицы 6.1."""
        defects = self.prepare_defects_rows()
        if not defects:
            return []

        catalog = get_default_sec_6_1_reasons()
        buckets = {i: [] for i in range(len(catalog))}

        for d in defects:
            mark_num = int(d["mark"])
            corpus = f"{d['element']} {d['name']} {d['location']}".lower()
            matched_any = False
            for idx, item in enumerate(catalog):
                if any(kw in corpus for kw in item["keywords"]):
                    buckets[idx].append(mark_num)
                    matched_any = True
            if not matched_any:
                buckets[len(catalog) - 1].append(mark_num)

        result = []
        for idx, item in enumerate(catalog):
            marks = sorted(set(buckets[idx]))
            if marks:
                result.append({
                    "reason": item["reason"],
                    "defect_marks": ", ".join(str(m) for m in marks),
                })
        return result

    def sync_sec_6_1_auto(self, force: bool = False):
        """Обновляет строки таблицы 6.1 автоматически, если пользователь ещё не правил их вручную."""
        if force or not self.sec_6_1_customized:
            self.sec_6_1_rows = self.build_auto_sec_6_1_rows()
            if force:
                self.sec_6_1_customized = False
        self.update_table51_status()

    def build_sec_6_2_groups(self, t51_rows):
        """
        Группирует строки таблицы 5.1 по категориям технического состояния (I -> V)
        для автоматического формирования пунктов по категориям в разделе 6.2.
        """
        cat_order = ["I", "II", "III", "IV", "V"]
        cat_rank = {c: i for i, c in enumerate(cat_order, start=1)}

        grouped = {c: {"elements": [], "wears": []} for c in cat_order}

        for r in t51_rows:
            el = (r.get("element") or "").strip()
            if not el:
                continue

            c_def = (r.get("cat_defects") or "").strip().upper()
            c_calc = (r.get("cat_calc") or "").strip().upper()

            chosen_cat = c_def if c_def in cat_rank else "II"
            if c_calc in cat_rank and cat_rank[c_calc] > cat_rank.get(chosen_cat, 0):
                chosen_cat = c_calc

            grouped[chosen_cat]["elements"].append(el.lower())

            w_raw = (r.get("wear_phys") or "").strip()
            m_num = re.search(r"\d+(?:[.,]\d+)?", w_raw)
            if m_num:
                val = float(m_num.group(0).replace(",", "."))
                grouped[chosen_cat]["wears"].append(int(val) if val.is_integer() else val)

        result = []
        for cat in cat_order:
            items = grouped[cat]["elements"]
            if not items:
                continue

            unique_elements = list(dict.fromkeys(items))
            wears = grouped[cat]["wears"]
            if wears:
                w_min, w_max = min(wears), max(wears)
                wear_text = f"{w_min}%" if w_min == w_max else f"от {w_min} до {w_max}%"
            else:
                wear_text = "по данным оценки износа"

            result.append({
                "category": cat,
                "title": self.sec_6_2_meta[cat]["title"],
                "elements": ", ".join(unique_elements),
                "wear_text": wear_text,
                "summary_text": self.sec_6_2_meta[cat]["summary"],
            })

        return result

    def detect_bearing_constructions(self):
        """
        Определяет несущие конструкции по заполненным строкам таблицы 3.2,
        полю «Обследуемые конструкции» из ТЗ и таблице 3.3,
        возвращая (all_str, vertical_str, horizontal_str) в родительном падеже мн. ч.
        """
        source_chunks = []

        empty_markers = {
            "", "-", "—", "–", "нет", "отсутствует",
            "отсутствуют", "не предусмотрены", "не предусмотрено"
        }

        for row in self.table_rows:
            lbl = row.get("label", "").strip()
            desc = row.get("description", "").strip()
            if desc.lower() not in empty_markers and lbl:
                source_chunks.append(lbl)

        tz_text = self.input_tz_constructions.toPlainText().strip()
        if tz_text:
            source_chunks.append(tz_text)

        if self.check_has_table_3_3.isChecked():
            for grp in self.table_3_3_groups:
                source_chunks.append(grp.get("group", ""))
                for it in grp.get("rows", []):
                    source_chunks.append(it.get("element", ""))

        corpus = " \n ".join(source_chunks).lower()

        vertical_catalog = [
            ("стен", [r"\bстен[аыуеой]?\b", r"\bстенов"]),
            ("колонн", [r"\bколонн[аыуеой]?\b"]),
            ("стоек", [r"\bстойк[аиуеой]\b", r"\bстоек\b"]),
            ("столбов", [r"\bстолб[аыуеом]?\b", r"\bстолбов\b"]),
        ]

        horizontal_catalog = [
            ("балок", [r"\bбалк[аиуеой]\b", r"\bбалок\b"]),
            ("ригелей", [r"\bригел[ьяюеи]\b", r"\bригелей\b"]),
            ("ферм", [r"\bферм[аыуеой]?\b"]),
            ("прогонов", [r"\bпрогон[аыуеом]?\b", r"\bпрогонов\b"]),
            ("перекрытий", [r"\bперекрыт"]),
            ("покрытия", [r"\bпокрыт"]),
            ("стропильной системы", [r"\bстропил"]),
            ("балконов", [r"\bбалкон"]),
        ]

        found_vert = []
        for gen_name, patterns in vertical_catalog:
            if any(re.search(pat, corpus) for pat in patterns):
                found_vert.append(gen_name)

        found_horiz = []
        for gen_name, patterns in horizontal_catalog:
            if any(re.search(pat, corpus) for pat in patterns):
                found_horiz.append(gen_name)

        if not found_vert:
            found_vert = ["стен"]
        if not found_horiz:
            found_horiz = ["перекрытий", "покрытия"]

        all_items = list(dict.fromkeys(found_vert + found_horiz))
        return (
            ", ".join(all_items),
            ", ".join(found_vert),
            ", ".join(found_horiz),
        )

    def refresh_no_defects_elements(self):
        """Пересчитывает и обновляет поля конструкций для режима «Без дефектов»."""
        if not hasattr(self, "input_nd_all"):
            return
        all_str, vert_str, horiz_str = self.detect_bearing_constructions()
        self.input_nd_all.setText(all_str)
        self.input_nd_vert.setText(vert_str)
        self.input_nd_horiz.setText(horiz_str)

    def init_tab1(self):
        main_layout = QVBoxLayout()

        group_import = QGroupBox("Автоматизация")
        layout_import = QHBoxLayout()
        btn_import = QPushButton(" Загрузить данные из файла Договора (.docx)")
        btn_import.setStyleSheet(
            "font-size: 13px; font-weight: bold; padding: 10px; background-color: #27ae60; color: white;")
        btn_import.clicked.connect(self.load_data_from_contract)
        layout_import.addWidget(btn_import)
        group_import.setLayout(layout_import)

        group_doc = QGroupBox("Параметры договора, даты и исполнители")
        layout_doc = QFormLayout()
        self.input_contract_num = QLineEdit("30/03/26-1Об")
        self.input_contract_date = QLineEdit("«30» марта 2026")
        self.input_director_name = QLineEdit("Иванушкин А.В.")
        self.input_engineer_name = QLineEdit("Белов")
        self.input_doc_date_short = QLineEdit("04.26")
        self.input_inspect_month_year = QLineEdit("марте 2026 года")
        self.input_doc_year = QLineEdit("2026")
        layout_doc.addRow("Номер договора:", self.input_contract_num)
        layout_doc.addRow("Дата договора:", self.input_contract_date)
        layout_doc.addRow("Директор:", self.input_director_name)
        layout_doc.addRow("Разработчик (Инженер):", self.input_engineer_name)
        layout_doc.addRow("Дата документа (ММ.ГГ):", self.input_doc_date_short)
        layout_doc.addRow("Месяц/год обследования:", self.input_inspect_month_year)
        layout_doc.addRow("Год выпуска:", self.input_doc_year)
        group_doc.setLayout(layout_doc)

        group_object = QGroupBox("Заказчик и Объект")
        layout_object = QFormLayout()
        self.input_customer_title = QLineEdit("Гражданка Республики Беларусь Хотеенко Ольга Валерьевна")
        self.input_object_full_name = QLineEdit(
            "Обследование строительных конструкций квартиры в блокированном жилом доме по адресу: Минская обл., Минский р-н, Боровлянский с/с, п. Сонечный, ул. Васильковая, д. 2, кв. 8 с целью паспортизации объекта")
        layout_object.addRow("Заказчик (полностью):", self.input_customer_title)
        layout_object.addRow("Полное наименование объекта:", self.input_object_full_name)
        group_object.setLayout(layout_object)

        layout_btns = QHBoxLayout()
        btn_generate = QPushButton("Сформировать Том 1 (.docx)")
        btn_generate.setStyleSheet(
            "font-size: 13px; font-weight: bold; padding: 12px; background-color: #2b5b84; color: white;")
        btn_generate.clicked.connect(self.generate_vol1)
        self.btn_open_vol1 = QPushButton("Открыть Том 1")
        self.btn_open_vol1.setStyleSheet(
            "font-size: 13px; font-weight: bold; padding: 12px; background-color: #8e44ad; color: white;")
        self.btn_open_vol1.setEnabled(False)
        self.btn_open_vol1.clicked.connect(lambda: self.open_file(self.last_generated_vol1))
        layout_btns.addWidget(btn_generate)
        layout_btns.addWidget(self.btn_open_vol1)

        main_layout.addWidget(group_import)
        main_layout.addWidget(group_doc)
        main_layout.addWidget(group_object)
        main_layout.addLayout(layout_btns)
        main_layout.addStretch()
        self.tab1.setLayout(main_layout)

    def init_tab2(self):
        main_layout = QVBoxLayout()

        group_import_tz = QGroupBox("Автоматизация Тома 2")
        layout_import_tz = QHBoxLayout()
        btn_import_tz = QPushButton(" Загрузить данные из Технического Задания (.docx)")
        btn_import_tz.setStyleSheet(
            "font-size: 13px; font-weight: bold; padding: 10px; background-color: #27ae60; color: white;")
        btn_import_tz.clicked.connect(self.load_data_from_tz)
        layout_import_tz.addWidget(btn_import_tz)
        group_import_tz.setLayout(layout_import_tz)

        group_pass = QGroupBox("Параметры и вводные данные (Том 2)")
        layout_pass = QFormLayout()
        self.input_object_address = QLineEdit(
            "Минская обл., Минский р-н, Боровлянский с/с, п. Сонечный, ул. Васильковая, д. 2, кв. 8")
        self.input_tz_reason = QTextEdit()
        self.input_tz_reason.setMaximumHeight(65)
        self.input_tz_type = QLineEdit("Общее")
        self.input_tz_constructions = QTextEdit()
        self.input_tz_constructions.setMaximumHeight(65)
        self.input_tz_constructions.textChanged.connect(self.refresh_no_defects_elements)
        layout_pass.addRow("Адрес объекта (для раздела 3):", self.input_object_address)
        layout_pass.addRow("Основания для обследования:", self.input_tz_reason)
        layout_pass.addRow("Вид обследования:", self.input_tz_type)
        layout_pass.addRow("Обследуемые конструкции:", self.input_tz_constructions)
        group_pass.setLayout(layout_pass)

        group_table3 = QGroupBox("Редактирование таблицы 3.2 (описания конструкций)")
        layout_table3 = QHBoxLayout()
        btn_edit_table3 = QPushButton("Редактировать описания")
        btn_edit_table3.setStyleSheet("font-size: 12px; padding: 6px;")
        btn_edit_table3.clicked.connect(self.edit_table3_descriptions)
        layout_table3.addWidget(btn_edit_table3)

        self.lbl_table3_status = QLabel("Строк в таблице 3.2: 11 (заполнено описаний: 0)")
        self.lbl_table3_status.setStyleSheet("color: #555; padding-left: 10px;")
        layout_table3.addWidget(self.lbl_table3_status)
        layout_table3.addStretch()
        group_table3.setLayout(layout_table3)

        group_table33 = QGroupBox("Таблица 3.3 (результаты измерений прочности материала)")
        layout_table33_outer = QVBoxLayout()
        self.check_has_table_3_3 = QCheckBox("Есть таблица 3.3 в заключении")
        self.check_has_table_3_3.setChecked(False)
        self.check_has_table_3_3.toggled.connect(self.on_toggle_table_3_3)
        layout_table33_outer.addWidget(self.check_has_table_3_3)

        layout_table33_inner = QHBoxLayout()
        self.btn_edit_table33 = QPushButton("Редактировать таблицу 3.3")
        self.btn_edit_table33.setStyleSheet("font-size: 12px; padding: 6px;")
        self.btn_edit_table33.setEnabled(False)
        self.btn_edit_table33.clicked.connect(self.edit_table33_data)
        layout_table33_inner.addWidget(self.btn_edit_table33)

        self.lbl_table33_status = QLabel("Таблица 3.3 отключена (в шаблон не выводится)")
        self.lbl_table33_status.setStyleSheet("color: #555; padding-left: 10px;")
        layout_table33_inner.addWidget(self.lbl_table33_status)
        layout_table33_inner.addStretch()
        layout_table33_outer.addLayout(layout_table33_inner)
        group_table33.setLayout(layout_table33_outer)

        group_sec41 = QGroupBox("Пункт 4.1 (таблица зафиксированных изменений)")
        layout_sec41_outer = QVBoxLayout()
        self.check_has_sec_4_1_table = QCheckBox("Использовать таблицу изменений в п. 4.1 (вместо текста из шаблона)")
        self.check_has_sec_4_1_table.setChecked(False)
        self.check_has_sec_4_1_table.toggled.connect(self.on_toggle_sec_4_1_table)
        layout_sec41_outer.addWidget(self.check_has_sec_4_1_table)

        layout_sec41_inner = QHBoxLayout()
        self.btn_edit_sec41 = QPushButton("Редактировать п. 4.1")
        self.btn_edit_sec41.setStyleSheet("font-size: 12px; padding: 6px;")
        self.btn_edit_sec41.setEnabled(False)
        self.btn_edit_sec41.clicked.connect(self.edit_sec41_data)
        layout_sec41_inner.addWidget(self.btn_edit_sec41)

        self.lbl_sec41_status = QLabel("Используется стандартный текст из шаблона")
        self.lbl_sec41_status.setStyleSheet("color: #555; padding-left: 10px;")
        layout_sec41_inner.addWidget(self.lbl_sec41_status)
        layout_sec41_inner.addStretch()
        layout_sec41_outer.addLayout(layout_sec41_inner)
        group_sec41.setLayout(layout_sec41_outer)

        group_defects = QGroupBox("Дефекты и таблица 4.2 (ведомость дефектов)")
        layout_defects_outer = QVBoxLayout()
        self.check_has_defects_table = QCheckBox("Есть дефекты (выводить таблицу 4.2)")
        self.check_has_defects_table.setChecked(False)
        self.check_has_defects_table.toggled.connect(self.on_toggle_defects_table)
        layout_defects_outer.addWidget(self.check_has_defects_table)

        layout_defects_inner = QHBoxLayout()
        self.btn_edit_defects = QPushButton("Редактировать таблицу 4.2")
        self.btn_edit_defects.setStyleSheet("font-size: 12px; padding: 6px;")
        self.btn_edit_defects.setEnabled(False)
        self.btn_edit_defects.clicked.connect(self.edit_defects_data)
        layout_defects_inner.addWidget(self.btn_edit_defects)

        self.lbl_defects_status = QLabel("Без дефектов (используется текст из шаблона)")
        self.lbl_defects_status.setStyleSheet("color: #555; padding-left: 10px;")
        layout_defects_inner.addWidget(self.lbl_defects_status)
        layout_defects_inner.addStretch()
        layout_defects_outer.addLayout(layout_defects_inner)

        self.no_defects_widget = QWidget()
        no_def_form = QFormLayout(self.no_defects_widget)
        no_def_form.setContentsMargins(0, 4, 0, 0)
        no_def_form.setSpacing(4)

        self.input_nd_all = QLineEdit()
        self.input_nd_vert = QLineEdit()
        self.input_nd_horiz = QLineEdit()

        btn_refresh_nd = QPushButton("Автозаполнить из конструкций объекта")
        btn_refresh_nd.setStyleSheet("font-size: 11px; padding: 4px 8px;")
        btn_refresh_nd.clicked.connect(self.refresh_no_defects_elements)

        nd_top_row = QHBoxLayout()
        nd_top_row.addWidget(QLabel("Конструкции для текста «Без дефектов» (род. падеж):"))
        nd_top_row.addStretch()
        nd_top_row.addWidget(btn_refresh_nd)
        no_def_form.addRow(nd_top_row)
        no_def_form.addRow("Все надземные несущие:", self.input_nd_all)
        no_def_form.addRow("Вертикальные (наклоны):", self.input_nd_vert)
        no_def_form.addRow("Горизонтальные (прогибы):", self.input_nd_horiz)

        layout_defects_outer.addWidget(self.no_defects_widget)
        group_defects.setLayout(layout_defects_outer)

        group_table51 = QGroupBox("Разделы 5 и 6 (таблица 5.1, п. 6.2 и таблица 6.1)")
        layout_table51_outer = QVBoxLayout()

        layout_table51_btns = QHBoxLayout()
        btn_edit_table51 = QPushButton("Редактировать таблицу 5.1")
        btn_edit_table51.setStyleSheet("font-size: 12px; padding: 6px;")
        btn_edit_table51.clicked.connect(self.edit_table51_data)
        layout_table51_btns.addWidget(btn_edit_table51)

        btn_sync_table51 = QPushButton("Обновить из 3.2 и 4.2")
        btn_sync_table51.setStyleSheet("font-size: 12px; padding: 6px;")
        btn_sync_table51.clicked.connect(self.sync_all_sections_auto)
        layout_table51_btns.addWidget(btn_sync_table51)

        btn_edit_sec62 = QPushButton("Настроить п. 6.2 (формулировки и ТНПА)")
        btn_edit_sec62.setStyleSheet("font-size: 12px; padding: 6px;")
        btn_edit_sec62.clicked.connect(self.edit_sec62_data)
        layout_table51_btns.addWidget(btn_edit_sec62)

        btn_edit_sec61 = QPushButton("Редактировать табл. 6.1 (причины)")
        btn_edit_sec61.setStyleSheet("font-size: 12px; padding: 6px;")
        btn_edit_sec61.clicked.connect(self.edit_sec61_data)
        layout_table51_btns.addWidget(btn_edit_sec61)
        layout_table51_btns.addStretch()

        self.lbl_table51_status = QLabel("Строк в таблице 5.1: 0")
        self.lbl_table51_status.setStyleSheet("color: #555;")

        layout_table51_outer.addLayout(layout_table51_btns)
        layout_table51_outer.addWidget(self.lbl_table51_status)
        group_table51.setLayout(layout_table51_outer)

        layout_btns_vol2 = QHBoxLayout()
        btn_generate_vol2 = QPushButton("Сформировать Том 2 (.docx)")
        btn_generate_vol2.setStyleSheet(
            "font-size: 13px; font-weight: bold; padding: 12px; background-color: #2b5b84; color: white;")
        btn_generate_vol2.clicked.connect(self.generate_vol2)
        self.btn_open_vol2 = QPushButton("Открыть Том 2")
        self.btn_open_vol2.setStyleSheet(
            "font-size: 13px; font-weight: bold; padding: 12px; background-color: #8e44ad; color: white;")
        self.btn_open_vol2.setEnabled(False)
        self.btn_open_vol2.clicked.connect(lambda: self.open_file(self.last_generated_vol2))
        layout_btns_vol2.addWidget(btn_generate_vol2)
        layout_btns_vol2.addWidget(self.btn_open_vol2)

        main_layout.addWidget(group_import_tz)
        main_layout.addWidget(group_pass)
        main_layout.addWidget(group_table3)
        main_layout.addWidget(group_table33)
        main_layout.addWidget(group_sec41)
        main_layout.addWidget(group_defects)
        main_layout.addWidget(group_table51)
        main_layout.addLayout(layout_btns_vol2)
        main_layout.addStretch()
        self.tab2.setLayout(main_layout)

    def sync_all_sections_auto(self):
        self.sync_table_5_1_auto(force=True)
        self.sync_sec_6_1_auto(force=True)

    def edit_table3_descriptions(self):
        dialog = DescriptionsDialog(self.table_rows, self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.table_rows = dialog.get_rows()
            self.update_table3_status()
            self.refresh_no_defects_elements()
            self.sync_table_5_1_auto(force=False)

    def edit_table33_data(self):
        dialog = Table33Dialog(self.table_3_3_groups, self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.table_3_3_groups = dialog.get_groups()
            self.update_table33_status()
            self.refresh_no_defects_elements()

    def edit_sec41_data(self):
        dialog = Section41Dialog(self.sec_4_1_rows, self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.sec_4_1_rows = dialog.get_rows()
            self.update_sec41_status()

    def edit_defects_data(self):
        dialog = DefectsTableDialog(self.defects_groups, self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.defects_groups = dialog.get_groups()
            self.update_defects_status()
            self.sync_table_5_1_auto(force=False)
            self.sync_sec_6_1_auto(force=False)

    def edit_table51_data(self):
        dialog = Table51Dialog(self.table_5_1_rows, self.build_auto_table_5_1_rows, self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.table_5_1_rows = dialog.get_rows()
            self.table_5_1_customized = True
            self.update_table51_status()

    def edit_sec62_data(self):
        dialog = Section62Dialog(self.sec_6_2_norm_doc, self.sec_6_2_meta, self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.sec_6_2_norm_doc, self.sec_6_2_meta = dialog.get_data()
            self.update_table51_status()

    def edit_sec61_data(self):
        dialog = Section61Dialog(self.sec_6_1_rows, self.build_auto_sec_6_1_rows, self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.sec_6_1_rows = dialog.get_rows()
            self.sec_6_1_customized = True
            self.update_table51_status()

    def load_data_from_tz(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self, "Выберите файл Технического Задания", "", "Word Documents (*.docx)"
        )
        if not file_path:
            return
        try:
            doc = Document(file_path)
            for table in doc.tables:
                for row in table.rows:
                    if len(row.cells) >= 2:
                        key_text = row.cells[0].text.strip().lower()
                        val_text = row.cells[1].text.strip()
                        if "основание для выполнения" in key_text:
                            raw_reasons = re.split(r'[\n;]', val_text)
                            reasons = [r.strip().lstrip('-').strip() for r in raw_reasons if r.strip()]
                            if reasons:
                                self.input_tz_reason.setText("\n".join([f"- {r}" for r in reasons]))
                            else:
                                self.input_tz_reason.setText(f"- {val_text}")
                        elif "вид инженерного обследования" in key_text:
                            raw_type = val_text.lower()
                            if "визуальн" in raw_type:
                                self.input_tz_type.setText("визуальное")
                            elif "детальн" in raw_type:
                                self.input_tz_type.setText("детальное")
                            elif "общ" in raw_type:
                                self.input_tz_type.setText("общее")
                            else:
                                self.input_tz_type.setText(val_text)
                        elif "строительные конструкции" in key_text:
                            if ":" in val_text:
                                clean_val = val_text.split(":", 1)[1].strip()
                            else:
                                clean_val = val_text
                            clean_val = re.sub(r'\(.*?\)', '', clean_val)
                            target_items = ["фундаменты", "стены и перегородки", "полы",
                                            "перекрытие", "покрытие", "кровля"]
                            found_items = []
                            clean_lower = clean_val.lower()
                            for item in target_items:
                                if item == "стены и перегородки":
                                    if "стен" in clean_lower or "перегородк" in clean_lower:
                                        found_items.append("стены и перегородки")
                                elif item == "перекрытие":
                                    if "перекрыт" in clean_lower:
                                        found_items.append("перекрытие")
                                elif item == "покрытие":
                                    if "покрыт" in clean_lower:
                                        found_items.append("покрытие")
                                else:
                                    if item[:-1] in clean_lower:
                                        found_items.append(item)
                            if found_items:
                                unique = list(dict.fromkeys(found_items))
                                self.input_tz_constructions.setText("\n".join([f"- {i}" for i in unique]))
                            else:
                                items = [i.strip() for i in clean_val.split(",") if i.strip()]
                                self.input_tz_constructions.setText("\n".join([f"- {i}" for i in items]))
            self.refresh_no_defects_elements()
            QMessageBox.information(self, "Успех", "Данные ТЗ загружены!")
        except Exception as e:
            QMessageBox.critical(self, "Ошибка", str(e))

    def load_data_from_contract(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self, "Выберите файл договора", "", "Word Documents (*.docx)"
        )
        if not file_path:
            return
        try:
            doc = Document(file_path)
            full_text = "\n".join([p.text for p in doc.paragraphs if p.text.strip()])
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        full_text += "\n" + cell.text

            match_num = re.search(r'ДОГОВОР\s+№\s*([0-9А-Яа-яA-Za-z/-]+)', full_text, re.IGNORECASE)
            if match_num:
                self.input_contract_num.setText(match_num.group(1).strip())

            match_date = re.search(r'«(\d{1,2})»\s*([а-яА-Я]+)\s*(\d{4})г?', full_text)
            months_genitive = {
                "января": "01", "февраля": "02", "марта": "03", "апреля": "04",
                "мая": "05", "июня": "06", "июля": "07", "августа": "08",
                "сентября": "09", "октября": "10", "ноября": "11", "декабря": "12"
            }
            months_prepositional = {
                "01": "январе", "02": "феврале", "03": "марте", "04": "апреле",
                "05": "мае", "06": "июне", "07": "июле", "08": "августе",
                "09": "сентябре", "10": "октябре", "11": "ноябре", "12": "декабре"
            }
            if match_date:
                day = match_date.group(1)
                month_name = match_date.group(2).lower()
                year = match_date.group(3)
                self.input_contract_date.setText(f"«{day}» {month_name} {year}")
                month_num = months_genitive.get(month_name, "03")
                self.input_doc_date_short.setText(f"{month_num}.{year[2:]}")
                self.input_doc_year.setText(year)
                month_prep = months_prepositional.get(month_num, "марте")
                self.input_inspect_month_year.setText(f"{month_prep} {year} года")

            customer_found = ""
            org_match = re.search(
                r'((?:УЧРЕЖДЕНИЕ|ГОСУДАРСТВЕННОЕ\s+УЧРЕЖДЕНИЕ|ОТКРЫТОЕ\s+АКЦИОНЕРНОЕ\s+ОБЩЕСТВО|ЗАКРЫТОЕ\s+АКЦИОНЕРНОЕ\s+ОБЩЕСТВО|ОБЩЕСТВО\s+С\s+ОГРАНИЧЕННОЙ\s+ОТВЕТСТВЕННОСТЬЮ|ОАО|ЗАО|ООО|УП|КУП|РУП)\s*«[^»]+»)',
                full_text,
                re.IGNORECASE
            )
            if org_match:
                customer_found = re.sub(r'\s+', ' ', org_match.group(1)).strip()
            else:
                person_match = re.search(
                    r'(Граждан(?:ка|ин)\s+Республики\s+Беларусь\s+[А-ЯЁ][а-яё]+\s+[А-ЯЁ][а-яё]+\s+[А-ЯЁ][а-яё]+)',
                    full_text
                )
                if person_match:
                    customer_found = person_match.group(1).strip()

            if customer_found:
                self.input_customer_title.setText(customer_found)

            match_object = re.search(
                r'(?:по\s+объекту|местонахождение\s+объекта):\s*«([^»]+)»',
                full_text,
                re.IGNORECASE
            )
            if not match_object:
                match_object = re.search(r'адресу:\s*«([^»]+)»', full_text, re.IGNORECASE)

            if match_object:
                full_obj = re.sub(r'\s+', ' ', match_object.group(1)).strip()
                self.input_object_full_name.setText(full_obj)

                addr_match = re.search(
                    r'расположенн[а-яё]+\s+по\s+адресу:\s*(.+?)(?=\s+с\s+целью|$)',
                    full_obj,
                    re.IGNORECASE
                )
                if not addr_match:
                    addr_match = re.search(
                        r'по\s+адресу:\s*(.+?)(?=\s+с\s+целью|$)',
                        full_obj,
                        re.IGNORECASE
                    )
                if addr_match:
                    self.input_object_address.setText(addr_match.group(1).strip())

            QMessageBox.information(self, "Успех", "Данные договора загружены!")
        except Exception as e:
            QMessageBox.critical(self, "Ошибка", str(e))

    def prepare_table_rows(self):
        """Готовит строки таблицы 3.2 для безопасной вставки в Word."""
        prepared = []
        for row in self.table_rows:
            label = row.get("label", "").strip()
            desc = row.get("description", "").strip()
            if not label and not desc:
                continue
            prepared.append({
                "label": label or "Без названия",
                "description": Listing(desc) if desc else "—",
            })
        return prepared

    def prepare_table_3_3_groups(self):
        """Готовит группы и строки элементов для таблицы 3.3."""
        if not self.check_has_table_3_3.isChecked():
            return []
        prepared = []
        for grp in self.table_3_3_groups:
            g_name = grp.get("group", "").strip() or "—"
            g_note = grp.get("note", "").strip()
            rows_out = []
            for it in grp.get("rows", []):
                el = it.get("element", "").strip()
                st = it.get("strength", "").strip()
                gr = it.get("grade", "").strip()
                if not el and not st and not gr:
                    continue
                rows_out.append({
                    "element": el or "—",
                    "strength": st or "—",
                    "grade": gr or "—",
                })
            if not rows_out:
                rows_out.append({"element": "—", "strength": "—", "grade": "—"})
            prepared.append({
                "group": g_name,
                "note": Listing(g_note) if g_note else "",
                "rows": rows_out,
            })
        return prepared

    def prepare_sec_4_1_rows(self):
        """Готовит строки таблицы зафиксированных изменений для пункта 4.1."""
        if not self.check_has_sec_4_1_table.isChecked():
            return []
        prepared = []
        for r in self.sec_4_1_rows:
            fl = r.get("floor", "").strip()
            ch = r.get("changes", "").strip()
            if not fl and not ch:
                continue
            prepared.append({
                "floor": fl or "—",
                "changes": Listing(ch) if ch else "—",
            })
        return prepared

    def prepare_defects_rows(self):
        """Разворачивает группы дефектов в строки таблицы 4.2 с автонумерацией марок 1..N."""
        if not self.check_has_defects_table.isChecked():
            return []
        prepared = []
        mark_counter = 1
        for grp in self.defects_groups:
            el = grp.get("element", "").strip() or "—"
            for it in grp.get("rows", []):
                nm = it.get("name", "").strip()
                dc = it.get("defect_class", "").strip()
                sp = it.get("spread", "").strip()
                lc = it.get("location", "").strip()
                if not nm and not lc and not dc and not sp:
                    continue
                prepared.append({
                    "element": el,
                    "mark": str(mark_counter),
                    "name": Listing(nm) if nm else "—",
                    "defect_class": dc or "—",
                    "spread": sp or "—",
                    "location": Listing(lc) if lc else "—",
                })
                mark_counter += 1
        return prepared

    def prepare_sec_6_1_rows(self):
        """Готовит строки таблицы причин дефектов (табл. 6.1)."""
        if not self.check_has_defects_table.isChecked():
            return []
        src = self.sec_6_1_rows if self.sec_6_1_customized else self.build_auto_sec_6_1_rows()
        prepared = []
        for r in src:
            reason_txt = (r.get("reason") or "").strip()
            marks_txt = (r.get("defect_marks") or "").strip() or "–"
            if reason_txt:
                prepared.append({
                    "reason": Listing(reason_txt),
                    "defect_marks": marks_txt,
                })
        return prepared

    def prepare_table_5_1_rows(self):
        """Готовит строки таблицы 5.1 и вычисляет итоговые показатели для раздела 6."""
        rows_src = self.table_5_1_rows if self.table_5_1_rows else self.build_auto_table_5_1_rows()
        prepared = []
        cat_rank = {"I": 1, "II": 2, "III": 3, "IV": 4, "V": 5}
        rank_to_cat = {1: "I", 2: "II", 3: "III", 4: "IV", 5: "V"}
        max_rank = 1
        wear_values = []

        for idx, r in enumerate(rows_src, start=1):
            el = r.get("element", "").strip()
            if not el:
                continue
            cat_d = r.get("cat_defects", "").strip() or "I"
            cat_c = r.get("cat_calc", "").strip() or "–"
            w_phys = r.get("wear_phys", "").strip() or "10"
            w_moral = r.get("wear_moral", "").strip() or "–"

            for c_token in (cat_d.upper(), cat_c.upper()):
                if c_token in cat_rank and cat_rank[c_token] > max_rank:
                    max_rank = cat_rank[c_token]

            m_num = re.search(r"\d+(?:[.,]\d+)?", w_phys)
            if m_num:
                wear_values.append(float(m_num.group(0).replace(",", ".")))

            prepared.append({
                "num": str(idx),
                "element": el,
                "marks": r.get("marks", "").strip() or "–",
                "responsibility": r.get("responsibility", "").strip() or "1",
                "cat_defects": cat_d,
                "cat_calc": cat_c,
                "wear_phys": w_phys,
                "wear_moral": w_moral,
            })

        overall_cat = rank_to_cat.get(max_rank, "I")
        condition_map = {
            "I": "нормальное I-категория",
            "II": "удовлетворительное II-категория",
            "III": "неудовлетворительное III-категория",
            "IV": "предаварийное IV-категория",
            "V": "аварийное V-категория",
        }
        overall_wear = str(round(sum(wear_values) / len(wear_values))) if wear_values else "15"
        return prepared, overall_cat, condition_map.get(overall_cat, "удовлетворительное II-категория"), overall_wear

    def get_common_context(self):
        all_def, vert_def, horiz_def = self.detect_bearing_constructions()
        nd_all = self.input_nd_all.text().strip() or all_def
        nd_vert = self.input_nd_vert.text().strip() or vert_def
        nd_horiz = self.input_nd_horiz.text().strip() or horiz_def

        t51_rows, overall_cat, overall_cond, overall_wear = self.prepare_table_5_1_rows()

        return {
            "contract_num": self.input_contract_num.text().strip(),
            "contract_date": self.input_contract_date.text().strip(),
            "doc_year": self.input_doc_year.text().strip(),
            "doc_date_short": self.input_doc_date_short.text().strip(),
            "inspect_month_year": self.input_inspect_month_year.text().strip(),
            "director_name": self.input_director_name.text().strip(),
            "engineer_name": self.input_engineer_name.text().strip(),
            "customer_title": self.input_customer_title.text().strip(),
            "object_full_name": self.input_object_full_name.text().strip(),
            "object_address": self.input_object_address.text().strip(),
            "tz_reason": Listing(self.input_tz_reason.toPlainText().strip()),
            "tz_type": self.input_tz_type.text().strip(),
            "tz_constructions": Listing(self.input_tz_constructions.toPlainText().strip()),
            "table_rows": self.prepare_table_rows(),
            "has_table_3_3": self.check_has_table_3_3.isChecked(),
            "table_3_3_groups": self.prepare_table_3_3_groups(),
            "has_sec_4_1_table": self.check_has_sec_4_1_table.isChecked(),
            "sec_4_1_rows": self.prepare_sec_4_1_rows(),
            "has_defects_table": self.check_has_defects_table.isChecked(),
            "defects_rows": self.prepare_defects_rows(),
            "no_defects_all_elements": nd_all,
            "no_defects_vertical_elements": nd_vert,
            "no_defects_horizontal_elements": nd_horiz,
            "table_5_1_rows": t51_rows,
            "overall_category": overall_cat,
            "overall_condition_desc": overall_cond,
            "overall_wear_phys": overall_wear,
            "sec_6_2_norm_doc": self.sec_6_2_norm_doc,
            "sec_6_2_groups": self.build_sec_6_2_groups(t51_rows),
            "sec_6_1_rows": self.prepare_sec_6_1_rows(),
        }

    def renumber_table_3_2(self, docx_path: Path):
        """Проставляет сквозную нумерацию 1..N во всей таблице 3.2 готового документа."""
        doc = Document(docx_path)
        target_table = None

        for table in doc.tables:
            table_text = "\n".join(cell.text for row in table.rows for cell in row.cells)
            if "Прилегающая территория" in table_text and (
                "Наименование" in table_text or "Конструктивная схема" in table_text
            ):
                target_table = table
                break

        if target_table is None:
            return

        header_seen = False
        counter = 1

        for row in target_table.rows:
            cells = row.cells
            if not cells:
                continue

            row_texts = [c.text.strip() for c in cells]

            if not header_seen:
                if "№" in row_texts and "Наименование" in row_texts:
                    header_seen = True
                continue

            if not any(row_texts):
                continue

            name_text = row_texts[1] if len(row_texts) > 1 else ""
            desc_text = row_texts[2] if len(row_texts) > 2 else ""

            if not name_text and not desc_text:
                continue

            first_cell = cells[0]
            if first_cell.paragraphs:
                p = first_cell.paragraphs[0]
                if p.runs:
                    p.runs[0].text = str(counter)
                    for r in p.runs[1:]:
                        r.text = ""
                else:
                    p.text = str(counter)
            else:
                first_cell.text = str(counter)

            counter += 1

        doc.save(docx_path)

    def format_table_3_3(self, docx_path: Path):
        """Объединяет ячейки группы/примечания без дублей, сжимает строки и оформляет класс бетона."""
        if not self.check_has_table_3_3.isChecked():
            return

        doc = Document(docx_path)
        target_table = None

        for table in doc.tables:
            table_text = "\n".join(cell.text for row in table.rows for cell in row.cells)
            if "Прочность, МПа" in table_text and "Класс (марка)" in table_text:
                target_table = table
                break

        if target_table is None:
            return

        header_idx = None
        for idx, row in enumerate(target_table.rows):
            texts = [c.text.strip() for c in row.cells]
            if "Прочность, МПа" in texts and "Класс (марка)" in texts:
                header_idx = idx
                break

        if header_idx is None:
            return

        data_row_indices = []
        for idx in range(header_idx + 1, len(target_table.rows)):
            row = target_table.rows[idx]
            texts = [c.text.strip() for c in row.cells]
            if not any(texts):
                continue
            if len(texts) >= 5:
                data_row_indices.append(idx)

        if not data_row_indices:
            return

        def deduplicate_merged_cell(cell, keep_text: str):
            if not cell.paragraphs:
                cell.text = keep_text
                return
            first_p = cell.paragraphs[0]
            for extra_p in cell.paragraphs[1:]:
                p_element = extra_p._element
                p_element.getparent().remove(p_element)

            if first_p.runs:
                first_p.runs[0].text = keep_text
                for r in first_p.runs[1:]:
                    r.text = ""
            else:
                first_p.text = keep_text

        def merge_col_by_group(col_idx: int):
            run_start = 0
            while run_start < len(data_row_indices):
                start_row_idx = data_row_indices[run_start]
                base_group = target_table.rows[start_row_idx].cells[0].text.strip()
                base_val = target_table.rows[start_row_idx].cells[col_idx].text.strip()
                run_end = run_start

                for k in range(run_start + 1, len(data_row_indices)):
                    cur_row_idx = data_row_indices[k]
                    cur_group = target_table.rows[cur_row_idx].cells[0].text.strip()
                    cur_val = target_table.rows[cur_row_idx].cells[col_idx].text.strip()
                    if cur_group == base_group and cur_val == base_val and base_val != "":
                        run_end = k
                    else:
                        break

                top_cell = target_table.rows[data_row_indices[run_start]].cells[col_idx]
                if run_end > run_start:
                    bottom_cell = target_table.rows[data_row_indices[run_end]].cells[col_idx]
                    top_cell.merge(bottom_cell)

                if base_val:
                    deduplicate_merged_cell(top_cell, base_val)

                run_start = run_end + 1

        merge_col_by_group(0)
        merge_col_by_group(4)

        grade_pattern = re.compile(r'^([СC])\s*(\d+(?:[.,]\d+)?)\s*/\s*(\d+(?:[.,]\d+)?)$', re.IGNORECASE)
        for row_idx in data_row_indices:
            grade_cell = target_table.rows[row_idx].cells[3]
            for p in grade_cell.paragraphs:
                raw_grade = p.text.strip()
                m = grade_pattern.match(raw_grade)
                if not m:
                    continue
                prefix, upper_val, lower_val = m.groups()
                font_name = p.runs[0].font.name if p.runs and p.runs[0].font.name else None
                font_size = p.runs[0].font.size if p.runs and p.runs[0].font.size else None

                for r in p.runs:
                    r.text = ""

                def add_styled_run(txt: str, sup: bool = False, sub: bool = False):
                    run = p.add_run(txt)
                    run.font.superscript = sup
                    run.font.subscript = sub
                    if font_name:
                        run.font.name = font_name
                    if font_size:
                        run.font.size = font_size

                add_styled_run(prefix, sup=False, sub=False)
                add_styled_run(upper_val, sup=True, sub=False)
                add_styled_run("/", sup=False, sub=False)
                add_styled_run(lower_val, sup=False, sub=True)

        for row_idx in data_row_indices:
            row = target_table.rows[row_idx]
            trPr = row._tr.find(qn("w:trPr"))
            if trPr is not None:
                trHeight = trPr.find(qn("w:trHeight"))
                if trHeight is not None:
                    trPr.remove(trHeight)

            for col_idx, cell in enumerate(row.cells):
                if col_idx in (0, 4):
                    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                for p in cell.paragraphs:
                    pf = p.paragraph_format
                    pf.space_before = 0
                    pf.space_after = 0
                    pf.line_spacing = 1.05

        doc.save(docx_path)

    def format_table_4_2(self, docx_path: Path):
        """Объединяет ячейки колонки «Элементы конструкций» в таблице 4.2 без изменения кегля текста."""
        if not self.check_has_defects_table.isChecked():
            return

        doc = Document(docx_path)
        target_table = None

        for table in doc.tables:
            table_text = "\n".join(cell.text for row in table.rows for cell in row.cells)
            if "Марка (МД)" in table_text and "Степень распространения" in table_text:
                target_table = table
                break

        if target_table is None:
            return

        target_table.autofit = False

        data_row_indices = []
        for idx, row in enumerate(target_table.rows):
            texts = [c.text.strip() for c in row.cells]
            if not any(texts) or len(texts) < 6:
                continue
            if any(k in "".join(texts) for k in ("Марка (МД)", "Степень распространения", "Местоположение")):
                continue
            if texts[1].isdigit() or (texts[2] and not texts[1]):
                data_row_indices.append(idx)

        if not data_row_indices:
            return

        def set_vertical_text_btlr(cell):
            tcPr = cell._tc.get_or_add_tcPr()
            textDirection = tcPr.find(qn("w:textDirection"))
            if textDirection is None:
                textDirection = OxmlElement("w:textDirection")
                tcPr.append(textDirection)
            textDirection.set(qn("w:val"), "btLr")

        def set_tight_cell_margins(cell, top_dxa=35, bottom_dxa=35, left_dxa=25, right_dxa=25):
            tcPr = cell._tc.get_or_add_tcPr()
            tcMar = tcPr.find(qn("w:tcMar"))
            if tcMar is None:
                tcMar = OxmlElement("w:tcMar")
                tcPr.append(tcMar)
            for side, val in (("top", top_dxa), ("bottom", bottom_dxa), ("left", left_dxa), ("right", right_dxa)):
                el = tcMar.find(qn(f"w:{side}"))
                if el is None:
                    el = OxmlElement(f"w:{side}")
                    tcMar.append(el)
                el.set(qn("w:w"), str(val))
                el.set(qn("w:type"), "dxa")

        def set_row_min_height_at_least(row, min_cm: float):
            trPr = row._tr.get_or_add_trPr()
            trHeight = trPr.find(qn("w:trHeight"))
            if trHeight is None:
                trHeight = OxmlElement("w:trHeight")
                trPr.append(trHeight)
            trHeight.set(qn("w:val"), str(int(Cm(min_cm).twips)))
            trHeight.set(qn("w:hRule"), "atLeast")

        def deduplicate_cell(cell, keep_text: str):
            if not cell.paragraphs:
                cell.text = keep_text
                return
            first_p = cell.paragraphs[0]
            for extra_p in cell.paragraphs[1:]:
                p_element = extra_p._element
                p_element.getparent().remove(p_element)
            if first_p.runs:
                first_p.runs[0].text = keep_text
                for r in first_p.runs[1:]:
                    r.text = ""
            else:
                first_p.text = keep_text

        for row_idx in data_row_indices:
            row = target_table.rows[row_idx]
            trPr = row._tr.find(qn("w:trPr"))
            if trPr is not None:
                trHeight = trPr.find(qn("w:trHeight"))
                if trHeight is not None:
                    trPr.remove(trHeight)

        run_start = 0
        while run_start < len(data_row_indices):
            base_val = target_table.rows[data_row_indices[run_start]].cells[0].text.strip()
            run_end = run_start

            for k in range(run_start + 1, len(data_row_indices)):
                cur_val = target_table.rows[data_row_indices[k]].cells[0].text.strip()
                if cur_val == base_val and base_val != "":
                    run_end = k
                else:
                    break

            span_count = run_end - run_start + 1
            top_row = target_table.rows[data_row_indices[run_start]]
            top_cell = top_row.cells[0]

            if span_count > 1:
                bottom_cell = target_table.rows[data_row_indices[run_end]].cells[0]
                top_cell.merge(bottom_cell)

            if base_val:
                deduplicate_cell(top_cell, base_val)

            set_vertical_text_btlr(top_cell)
            set_tight_cell_margins(top_cell, top_dxa=35, bottom_dxa=35, left_dxa=25, right_dxa=25)
            top_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            for p in top_cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                pf = p.paragraph_format
                pf.space_before = 0
                pf.space_after = 0
                pf.line_spacing = 1.0

            if span_count == 1 and len(base_val) > 7:
                set_row_min_height_at_least(top_row, 2.3)

            run_start = run_end + 1

        for row_idx in data_row_indices:
            row = target_table.rows[row_idx]
            for col_idx, cell in enumerate(row.cells):
                if col_idx in (0, 1, 3, 4):
                    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                if col_idx in (1, 3, 4):
                    for p in cell.paragraphs:
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for p in cell.paragraphs:
                    pf = p.paragraph_format
                    pf.space_before = 0
                    pf.space_after = 0
                    pf.line_spacing = 1.05

        doc.save(docx_path)

    def format_table_5_1(self, docx_path: Path):
        """Выравнивает ячейки таблицы 5.1 по центру в числовых/категорийных столбцах."""
        doc = Document(docx_path)
        target_table = None

        for table in doc.tables:
            table_text = "\n".join(cell.text for row in table.rows for cell in row.cells)
            if "Марка дефектов" in table_text and "Категория технического состояния" in table_text:
                target_table = table
                break

        if target_table is None:
            return

        for row in target_table.rows:
            texts = [c.text.strip() for c in row.cells]
            if len(texts) < 8 or not texts[0].isdigit():
                continue
            for col_idx, cell in enumerate(row.cells):
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                if col_idx in (0, 2, 3, 4, 5, 6, 7):
                    for p in cell.paragraphs:
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for p in cell.paragraphs:
                    pf = p.paragraph_format
                    pf.space_before = 0
                    pf.space_after = 0
                    pf.line_spacing = 1.05

        doc.save(docx_path)

    def format_section_6_2(self, docx_path: Path):
        """Единообразно выделяет жирным ключевые фрагменты во всех абзацах пункта 6.2."""
        doc = Document(docx_path)

        in_sec_6_2 = False
        target_paragraphs = []

        for p in doc.paragraphs:
            txt = p.text.strip()
            if not txt:
                continue
            if txt.startswith("6.2.") or txt.startswith("6.2 "):
                in_sec_6_2 = True
            elif in_sec_6_2 and (txt.startswith("6.3.") or txt.startswith("6.3 ") or txt.startswith("Таблица 6.1")):
                break

            if in_sec_6_2 and "техническое состояние строительных конструкций" in txt.lower():
                target_paragraphs.append(p)

        if not target_paragraphs:
            return

        norm_escaped = re.escape(self.sec_6_2_norm_doc.strip())

        # Шаблон ищет 4 целевые группы внутри абзаца п. 6.2:
        # 1) конструкции после "строительных конструкций " (в скобках или без)
        # 2) обозначение ТНПА (СН 1.04.01-2020 и т.п.)
        # 3) категорию в кавычках «... I-категория»
        # 4) процент износа после "Физический износ составляет "
        pattern = re.compile(
            rf"(?P<before_el>строительных конструкций\s+\(?)(?P<elements>.+?)(?P<after_el>\)?\s+по результатам)"
            rf"|(?P<norm>{norm_escaped})"
            rf"|(?P<cat>«[^»]+?-категория»)"
            rf"|(?P<before_wear>Физический износ составляет\s+)(?P<wear>[^.]+)(?P<after_wear>\.)",
            re.DOTALL
        )

        for p in target_paragraphs:
            full_text = p.text
            if not full_text:
                continue

            # Сохраняем шрифт и размер из исходного абзаца
            font_name = None
            font_size = None
            for r in p.runs:
                if r.font.name and not font_name:
                    font_name = r.font.name
                if r.font.size and not font_size:
                    font_size = r.font.size
                if font_name and font_size:
                    break

            # Очищаем старые runs
            for r in p.runs:
                r.text = ""

            def append_run(text_part: str, is_bold: bool):
                if not text_part:
                    return
                run = p.add_run(text_part)
                run.bold = is_bold
                if font_name:
                    run.font.name = font_name
                if font_size:
                    run.font.size = font_size

            pos = 0
            for m in pattern.finditer(full_text):
                if m.start() > pos:
                    append_run(full_text[pos:m.start()], False)

                if m.group("elements") is not None:
                    append_run(m.group("before_el"), False)
                    append_run(m.group("elements"), True)
                    append_run(m.group("after_el"), False)
                elif m.group("norm") is not None:
                    append_run(m.group("norm"), True)
                elif m.group("cat") is not None:
                    append_run(m.group("cat"), True)
                elif m.group("wear") is not None:
                    append_run(m.group("before_wear"), False)
                    append_run(m.group("wear"), True)
                    append_run(m.group("after_wear"), False)

                pos = m.end()

            if pos < len(full_text):
                append_run(full_text[pos:], False)

        doc.save(docx_path)

    def generate_vol1(self):
        tpl_path = Path(__file__).parent / "templates" / "tpl_vol1_general.docx"
        if not tpl_path.exists():
            QMessageBox.critical(self, "Ошибка", f"Шаблон {tpl_path.name} не найден!")
            return
        try:
            doc = DocxTemplate(tpl_path)
            doc.render(self.get_common_context())
            raw_num = self.input_contract_num.text().strip().replace('/', '_')
            output_path = Path(__file__).parent / "output" / f"Том_1_{raw_num}.docx"
            output_path.parent.mkdir(exist_ok=True)
            doc.save(output_path)
            self.last_generated_vol1 = output_path
            self.btn_open_vol1.setEnabled(True)
            QMessageBox.information(self, "Готово", f"Том 1 создан:\n{output_path.name}")
        except PermissionError:
            QMessageBox.warning(
                self, "Файл занят",
                "Закройте открытый файл Тома 1 в Word и повторите формирование."
            )
        except Exception as e:
            QMessageBox.critical(self, "Ошибка", str(e))

    def generate_vol2(self):
        tpl_path = Path(__file__).parent / "templates" / "tpl_vol2_report.docx"
        if not tpl_path.exists():
            QMessageBox.critical(self, "Ошибка", f"Шаблон {tpl_path.name} не найден!")
            return
        try:
            doc = DocxTemplate(tpl_path)
            doc.render(self.get_common_context())
            raw_num = self.input_contract_num.text().strip().replace('/', '_')
            output_path = Path(__file__).parent / "output" / f"Том_2_{raw_num}.docx"
            output_path.parent.mkdir(exist_ok=True)
            doc.save(output_path)
            self.renumber_table_3_2(output_path)
            self.format_table_3_3(output_path)
            self.format_table_4_2(output_path)
            self.format_table_5_1(output_path)
            self.last_generated_vol2 = output_path
            self.btn_open_vol2.setEnabled(True)
            QMessageBox.information(self, "Готово", f"Том 2 создан:\n{output_path.name}")
        except PermissionError:
            QMessageBox.warning(
                self, "Файл занят",
                "Закройте открытый файл Тома 2 в Word и повторите формирование."
            )
        except Exception as e:
            import traceback
            traceback.print_exc()
            QMessageBox.critical(self, "Ошибка", str(e))

    def open_file(self, file_path):
        if not file_path or not file_path.exists():
            QMessageBox.warning(self, "Ошибка", "Файл не найден!")
            return
        if sys.platform == 'win32':
            os.startfile(file_path)
        elif sys.platform == 'darwin':
            subprocess.run(['open', str(file_path)])
        else:
            subprocess.run(['xdg-open', str(file_path)])


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())