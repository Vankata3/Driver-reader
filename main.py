import sys
import json
import csv
import os
import hashlib
import datetime
import webbrowser
from collections import Counter
from PyQt6.QtCore import Qt, QThread, pyqtSignal, QSize
from PyQt6.QtGui import QFont
from PyQt6.QtWidgets import (QApplication, QWidget, QVBoxLayout, QHBoxLayout, 
                             QHeaderView, QFileDialog, QFrame, QTableWidgetItem)
from qfluentwidgets import (FluentWindow, SubtitleLabel, TableWidget, 
                            PrimaryPushButton, PushButton, SearchLineEdit, 
                            ComboBox, ProgressBar, InfoBar, InfoBarPosition,
                            FluentIcon as FIF, MessageBox, BodyLabel, ToolButton,
                            isDarkTheme, setTheme, Theme, IndeterminateProgressRing,
                            setFontFamilies, CheckBox)

import data_provider

def normalize_driver_path(path):
    if not path:
        return None
    # Поправка на префикси
    lower_path = path.lower()
    if lower_path.startswith(r"\systemroot"):
        path = os.environ.get("SystemRoot", "C:\\Windows") + path[11:]
    elif lower_path.startswith("\\??\\"):
        path = path[4:]
    elif lower_path.startswith("system32"):
         path = os.path.join(os.environ.get("SystemRoot", "C:\\Windows"), "System32", path[8:])
            
    path = os.path.expandvars(path)
    return path

def get_file_info(path):
    full_path = normalize_driver_path(path)
    if not full_path or not os.path.exists(full_path):
        return None
    
    try:
        stats = os.stat(full_path)
        size_kb = stats.st_size / 1024
        size_str = f"{size_kb:.2f} KB"
        
        created = datetime.datetime.fromtimestamp(stats.st_ctime).strftime('%Y-%m-%d %H:%M')
        modified = datetime.datetime.fromtimestamp(stats.st_mtime).strftime('%Y-%m-%d %H:%M')
        
        # Изчисляване на SHA-256
        sha256 = hashlib.sha256()
        with open(full_path, "rb") as f:
            for byte_block in iter(lambda: f.read(4096), b""):
                sha256.update(byte_block)
        file_hash = sha256.hexdigest()
        
        return {
            "size": size_str,
            "dates": f"Създаден: {created} | Мод.: {modified}",
            "hash": file_hash,
            "full_path": full_path
        }
    except Exception:
        return None

class DriverLoaderThread(QThread):
    drivers_loaded = pyqtSignal(list)

    def run(self):
        import pythoncom
        pythoncom.CoInitialize()
        try:
            # Зареждане на данни във фонов режим
            data = data_provider.get_drivers()
            self.drivers_loaded.emit(data)
        finally:
            pythoncom.CoUninitialize()

class IconTableItem(QTableWidgetItem):
    def __init__(self, text, icon=None):
        super().__init__()
        self.sort_key = text
        if icon:
            self.setIcon(icon)
        self.setText("") # Без видим текст
        self.setToolTip(text)
        self.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
        self.setFlags(Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsEnabled)

    def __lt__(self, other):
        try:
            return self.sort_key < other.sort_key
        except AttributeError:
             return self.sort_key < other.text()

class DriverInterface(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("DriverInterface")
        
        self.all_drivers = []
        self.filtered_drivers = [] # За текущия изглед
        
        self.setup_ui()
        self.setup_connections()
        
        # Настройка на шрифт за избягване на грешки
        base_font = QFont('Segoe UI', 9)
        self.setFont(base_font)
        
    def setup_ui(self):
        # Основен Layout
        self.vBoxLayout = QVBoxLayout(self)
        self.vBoxLayout.setContentsMargins(30, 30, 30, 30)
        self.vBoxLayout.setSpacing(15)

        # Заглавие
        self.headerLayout = QHBoxLayout()
        self.titleLabel = SubtitleLabel("Системни Драйвери", self)
        
        # Инструменти
        self.themeBtn = ToolButton(FIF.BRUSH, self)
        self.themeBtn.setToolTip("Смяна на Тема")
        self.themeBtn.setFont(QFont('Segoe UI', 9))
        self.themeBtn.setIconSize(QSize(18, 18)) # Фиксиран размер за избягване на предупреждения

        self.refreshBtn = PrimaryPushButton(FIF.SYNC, "Обнови", self)
        self.statsBtn = PushButton(FIF.PIE_SINGLE, "Статистика", self)
        self.exportBtn = PushButton(FIF.DOWNLOAD, "Експорт", self)
        
        self.headerLayout.addWidget(self.titleLabel)
        self.headerLayout.addStretch(1)
        self.headerLayout.addWidget(self.themeBtn)
        self.headerLayout.addWidget(self.refreshBtn)
        self.headerLayout.addWidget(self.statsBtn)
        self.headerLayout.addWidget(self.exportBtn)
        
        self.vBoxLayout.addLayout(self.headerLayout)

        # Поле за филтриране
        self.filterLayout = QHBoxLayout()
        
        self.searchEdit = SearchLineEdit(self)
        self.searchEdit.setPlaceholderText("Търсене на драйвери...")
        self.searchEdit.setFixedWidth(300)
        
        self.statusCombo = ComboBox(self)
        self.statusCombo.addItems(["Всички", "Работещ", "Спрял"])
        self.statusCombo.setFixedWidth(150)
        
        self.typeCombo = ComboBox(self)
        self.typeCombo.addItem("Всички Типове") # Ще се попълни по-късно
        self.typeCombo.setFixedWidth(150)
        
        self.selectAllCheckBox = CheckBox("Избери всички", self)
        
        self.filterLayout.addWidget(self.searchEdit)
        self.filterLayout.addWidget(self.statusCombo)
        self.filterLayout.addWidget(self.typeCombo)
        self.filterLayout.addWidget(self.selectAllCheckBox)
        self.filterLayout.addStretch(1)
        
        self.vBoxLayout.addLayout(self.filterLayout)

        # Контейнер за зареждане (Центриран)
        self.loadingWidget = QWidget(self)
        self.loadingLayout = QVBoxLayout(self.loadingWidget)
        self.loadingLayout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        
        self.loadingRing = IndeterminateProgressRing(self.loadingWidget)
        self.loadingRing.setFixedSize(60, 60)
        self.loadingRing.setFont(QFont('Segoe UI', 9)) # Валиден шрифт за ring
        
        self.loadingLabel = BodyLabel("Сканиране на системата... Моля, изчакайте.", self.loadingWidget)
        self.loadingLabel.setAlignment(Qt.AlignmentFlag.AlignCenter)
        
        self.loadingLayout.addWidget(self.loadingRing, 0, Qt.AlignmentFlag.AlignCenter)
        self.loadingLayout.addSpacing(16)
        self.loadingLayout.addWidget(self.loadingLabel, 0, Qt.AlignmentFlag.AlignCenter)
        
        self.loadingWidget.hide()
        self.vBoxLayout.addWidget(self.loadingWidget, 1)

        # Таблица
        self.table = TableWidget(self)
        self.table.setColumnCount(8)
        self.table.setHorizontalHeaderLabels([
            "", "Име", "Показвано Име", "Версия", "Тип", "Статус", "Подписан", "Производител"
        ])
        
        self.table.verticalHeader().hide()
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self.table.setColumnWidth(0, 40)
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Fixed)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Interactive)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.Interactive)
        self.table.horizontalHeader().setSectionResizeMode(7, QHeaderView.ResizeMode.Stretch)
        self.table.setSelectionBehavior(QHeaderView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QHeaderView.SelectionMode.SingleSelection)
        self.table.setAlternatingRowColors(True)
        
        self.vBoxLayout.addWidget(self.table, 1)
        
        # Футър
        self.countLabel = BodyLabel("Готово", self)
        self.vBoxLayout.addWidget(self.countLabel)

    def setup_connections(self):
        self.refreshBtn.clicked.connect(self.load_data)
        self.statsBtn.clicked.connect(self.show_statistics)
        self.exportBtn.clicked.connect(self.export_data)
        self.themeBtn.clicked.connect(self.toggle_theme)
        self.searchEdit.textChanged.connect(self.filter_data)
        self.statusCombo.currentTextChanged.connect(self.filter_data)
        self.typeCombo.currentTextChanged.connect(self.filter_data)
        self.selectAllCheckBox.stateChanged.connect(self.toggle_select_all)
        self.table.itemDoubleClicked.connect(self.show_details)
        self.table.itemChanged.connect(self.on_item_changed)

    def toggle_theme(self):
        # Стабилизиране на шрифта при смяна на тема
        app_font = QFont('Segoe UI', 9)
        QApplication.setFont(app_font)
        
        if isDarkTheme():
            setTheme(Theme.LIGHT)
        else:
            setTheme(Theme.DARK)
        
        # Повторно задаване на шрифт
        self.window().setFont(app_font)

    def toggle_select_all(self, state):
        check_state = Qt.CheckState.Checked if state == 2 else Qt.CheckState.Unchecked
        self.table.blockSignals(True)
        for row in range(self.table.rowCount()):
            item = self.table.item(row, 0)
            if item:
                item.setCheckState(check_state)
        self.table.blockSignals(False)
        self.update_status_labels()

    def on_item_changed(self, item):
        if item.column() == 0:
            self.update_status_labels()

    def update_status_labels(self):
        selected_count = 0
        for row in range(self.table.rowCount()):
            item = self.table.item(row, 0)
            if item and item.checkState() == Qt.CheckState.Checked:
                selected_count += 1
        
        text = f"Показване на {len(self.filtered_drivers)} от {len(self.all_drivers)} драйвера"
        if selected_count > 0:
            text += f" | Избрани: {selected_count}"
        
        self.countLabel.setText(text)

    def load_data(self):
        self.refreshBtn.setEnabled(False)
        self.table.hide() 
        self.loadingWidget.show()
        self.loadingRing.start()
        
        self.countLabel.clear()
        
        # Нишки
        self.loader = DriverLoaderThread()
        self.loader.drivers_loaded.connect(self.on_data_loaded)
        self.loader.start()

    def on_data_loaded(self, drivers):
        self.all_drivers = drivers
        self.loadingRing.stop()
        self.loadingWidget.hide()
        self.table.show()
        
        self.refreshBtn.setEnabled(True)
        
        # Попълване на типове
        current_type = self.typeCombo.currentText()
        types = sorted(list(set(d.get("Type", "Неизвестен") for d in drivers if d.get("Type"))))
        self.typeCombo.clear()
        self.typeCombo.addItem("Всички Типове")
        self.typeCombo.addItems(types)
        self.typeCombo.setCurrentText(current_type if current_type in types else "Всички Типове")
        
        self.filter_data()
        
        InfoBar.success(
            title='Сканирането завърши',
            content=f"Успешно заредени {len(drivers)} драйвера.",
            parent=self,
            position=InfoBarPosition.TOP_RIGHT,
            duration=3000
        )

    def filter_data(self):
        search_text = self.searchEdit.text().lower()
        status_filter = self.statusCombo.currentText()
        type_filter = self.typeCombo.currentText()
        
        self.filtered_drivers = []
        
        for d in self.all_drivers:
            # Филтър по статус
            if status_filter != "Всички":
                if d.get("State") != status_filter:
                    continue
            
            # Филтър по тип
            if type_filter != "Всички Типове":
                if d.get("Type") != type_filter:
                    continue
            
            # Търсене
            content = f"{d.get('Name','')} {d.get('DisplayName','')} {d.get('Manufacturer','')} {d.get('Version','')}".lower()
            if search_text and search_text not in content:
                continue
                
            self.filtered_drivers.append(d)
        
        self.update_table()
        self.update_status_labels()

    def update_table(self):
        self.table.blockSignals(True)
        self.table.setUpdatesEnabled(False)
        self.table.setRowCount(len(self.filtered_drivers))
        self.table.setSortingEnabled(False) # Изключване на сортирането при обновяване
        
        for row, d in enumerate(self.filtered_drivers):
            # Чекбокс
            check_item = QTableWidgetItem()
            check_item.setFlags(Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsEnabled)
            check_item.setCheckState(Qt.CheckState.Unchecked)
            self.table.setItem(row, 0, check_item)
            

            self.table.setItem(row, 1, self.create_table_item(d.get("Name")))

            self.table.setItem(row, 2, self.create_table_item(d.get("DisplayName")))

            self.table.setItem(row, 3, self.create_table_item(d.get("Version")))

            self.table.setItem(row, 4, self.create_table_item(d.get("Type")))

            self.table.setItem(row, 5, self.create_table_item(d.get("State")))
            
            # Подпис (Икона)
            sig = d.get("Signature")
            icon = None
            if sig == "Подписан":
                icon = FIF.ACCEPT.icon() # Тикче
            else:
                icon = FIF.CLOSE.icon() # Кръстче
            
            self.table.setItem(row, 6, IconTableItem(sig, icon))

            self.table.setItem(row, 7, self.create_table_item(d.get("Manufacturer")))
            
        self.table.setSortingEnabled(True)
        self.table.resizeColumnToContents(0)
        self.table.setUpdatesEnabled(True)
        self.table.blockSignals(False)

    def create_table_item(self, text):
        item = QTableWidgetItem(str(text) if text else "")
        item.setFlags(Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsEnabled)
        return item

    def show_details(self, item):
        row = item.row()
        # Вземане на драйвер от филтрирания списък
        # Колона 1 е Име
        name_item = self.table.item(row, 1)
        name = name_item.text()
        
        driver = next((d for d in self.all_drivers if d.get("Name") == name), None)
        if not driver:
            return


        # Детайлна информация за файл
        path = driver.get('Path')
        file_info = get_file_info(path)
        
        file_details = f"Път: {path}\n"
        if file_info:
            file_details += (
                f"  • Размер: {file_info['size']}\n"
                f"  • {file_info['dates']}\n"
                f"  • SHA-256: {file_info['hash'][:16]}... (съвпадение)"
            )
        else:
            file_details += "  (Файлът не е намерен или няма достъп)"

        detail_text = (
            f"Име: {driver.get('Name')}\n"
            f"Показвано Име: {driver.get('DisplayName')}\n"
            f"Версия: {driver.get('Version')}\n"
            f"Тип: {driver.get('Type')}\n"
            f"Статус: {driver.get('State')}\n\n"
            f"{file_details}\n\n"
            f"Подпис: {driver.get('Signature')}\n"
            f"Подписан от: {driver.get('Signer')}\n\n"
            f"Производител: {driver.get('Manufacturer')}"
        )

        w = MessageBox("Детайли за Драйвера", detail_text, self)
        w.yesButton.setText("Затвори")
        w.cancelButton.setText("Търсене Онлайн (Google)")
        w.cancelButton.setIcon(FIF.SEARCH.icon())
        
        def search_online():
             query = f"{driver.get('DisplayName')} {driver.get('Name')} driver windows"
             webbrowser.open(f"https://www.google.com/search?q={query}")
             
        w.cancelButton.clicked.connect(search_online)
        
        w.exec()

    def show_statistics(self):
        if not self.all_drivers:
            return
            
        total = len(self.all_drivers)
        running = sum(1 for d in self.all_drivers if d.get("State") == "Работещ")
        stopped = total - running
        signed = sum(1 for d in self.all_drivers if d.get("Signature") == "Подписан")
        unsigned = total - signed
        
        manufacturers = Counter(d.get("Manufacturer") for d in self.all_drivers if d.get("Manufacturer"))
        top_manufacturers = "\n".join([f"  • {m}: {c}" for m, c in manufacturers.most_common(5)])
        
        stats_text = (
            f"Общ брой драйвери: {total}\n\n"
            f"Статус:\n"
            f"  • Работещи: {running}\n"
            f"  • Спрели: {stopped}\n\n"
            f"Сигурност:\n"
            f"  • Подписани: {signed}\n"
            f"  • Неподписани: {unsigned}\n\n"
            f"Топ Производители:\n{top_manufacturers}"
        )
        
        w = MessageBox("Системна Статистика", stats_text, self)
        w.yesButton.setText("Добре")
        w.cancelButton.hide()
        w.exec()

    def export_data(self):
        # Идентифициране на избрани драйвери
        selected_drivers = []
        for row in range(self.table.rowCount()):
            if self.table.item(row, 0).checkState() == Qt.CheckState.Checked:
                name = self.table.item(row, 1).text()
                driver = next((d for d in self.all_drivers if d.get("Name") == name), None)
                if driver:
                    selected_drivers.append(driver)
        
        # Ако няма избрани, експортирай всички филтрирани
        data_to_export = selected_drivers if selected_drivers else self.filtered_drivers
        
        if not data_to_export:
            InfoBar.warning(
                title='Няма данни',
                content="Няма избрани или филтрирани драйвери за експортиране.",
                parent=self,
                position=InfoBarPosition.TOP_RIGHT
            )
            return

        file_path, _ = QFileDialog.getSaveFileName(
            self, "Експортиране на Данни", "", "JSON Files (*.json);;CSV Files (*.csv);;Text Files (*.txt)"
        )

        if not file_path:
            return
            
        try:
            if file_path.endswith('.json'):
                with open(file_path, 'w', encoding='utf-8') as f:
                    json.dump(data_to_export, f, indent=4)
            elif file_path.endswith('.csv'):
                with open(file_path, 'w', newline='', encoding='utf-8') as f:
                    writer = csv.writer(f)
                    writer.writerow(["Име", "Показвано Име", "Версия", "Тип", "Статус", "Път", "Подписан", "Подписан от", "Производител"])
                    for d in data_to_export:
                        writer.writerow([
                            d.get("Name"), d.get("DisplayName"), d.get("Version"), d.get("Type"), d.get("State"),
                            d.get("Path"), d.get("Signature"), d.get("Signer"), d.get("Manufacturer")
                        ])
            else: # txt
                with open(file_path, 'w', encoding='utf-8') as f:
                    for d in data_to_export:
                        f.write(f"Драйвер: {d.get('DisplayName')} ({d.get('Name')})\n")
                        f.write(f"  Версия: {d.get('Version')}\n")
                        f.write(f"  Статус: {d.get('State')}\n")
                        f.write(f"  Път: {d.get('Path')}\n")
                        f.write(f"  Подписан: {d.get('Signature')} ({d.get('Signer')})\n")
                        f.write("-" * 40 + "\n")
            
            InfoBar.success(
                title='Успешно Експортиране',
                content=f"Запазено в {file_path}",
                parent=self,
                position=InfoBarPosition.TOP_RIGHT
            )
        except Exception as e:
            InfoBar.error(
                title='Грешка при Експортиране',
                content=str(e),
                parent=self,
                position=InfoBarPosition.TOP_RIGHT
            )

class MainWindow(FluentWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Инспектор на Системни Драйвери")
        self.resize(1100, 750)
        
        # Изрично задаване на шрифт
        self.setFont(QFont('Segoe UI', 9))
        
        # Създаване на интерфейс
        self.driverInterface = DriverInterface(self)
        
        # Добавяне на интерфейс
        self.addSubInterface(self.driverInterface, FIF.TILES, "Драйвери")
        
        # Незабавно зареждане на данни
        self.driverInterface.load_data()

if __name__ == '__main__':
    # PassThrough за по-добро скалиране при High DPI
    QApplication.setHighDpiScaleFactorRoundingPolicy(Qt.HighDpiScaleFactorRoundingPolicy.PassThrough)
    
    app = QApplication(sys.argv)
    
    # ВАЖНО: Задаване на глобален шрифт за избягване на предупреждения
    app_font = QFont('Segoe UI', 9)
    app.setFont(app_font)
    
    # Настройка на шрифтове за QFluentWidgets
    setFontFamilies(['Segoe UI', 'Microsoft YaHei', 'PingFang SC'])
    
    w = MainWindow()
    w.show()
    sys.exit(app.exec())
