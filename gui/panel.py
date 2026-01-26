import sys
from datetime import datetime
from pathlib import Path

from PySide6.QtCore import Qt, QObject, Signal, QThread, QDate
from PySide6.QtWidgets import (
    QFileDialog,
    QHBoxLayout,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QStackedWidget,
    QTextEdit,
    QVBoxLayout,
    QWidget,
    QComboBox,
    QCheckBox,
    QDateEdit,
    QFormLayout,
    QGroupBox,
    QDoubleSpinBox,
    QSpinBox,
    QScrollArea,
)

from .base.base import BaseWidget


class MainWindow(BaseWidget):
    def __init__(self):
        super().__init__()

        # Стек для переключения страниц
        self.stacked = QStackedWidget()

        self.macro_page = MacroTab(self)
        self.logs_page = LogTab()

        self.stacked.addWidget(self.macro_page)
        self.stacked.addWidget(self.logs_page)
        
        # Перенаправляем print() в LogTab
        self.original_stdout = sys.stdout
        sys.stdout = self.logs_page

        self.btn_macro = QPushButton("Макрос")
        self.btn_logs = QPushButton("Логи")

        self.btn_macro.clicked.connect(lambda: self.stacked.setCurrentIndex(0))
        self.btn_logs.clicked.connect(lambda: self.stacked.setCurrentIndex(1))

        nav_layout = QHBoxLayout()
        nav_layout.addWidget(self.btn_macro)
        nav_layout.addWidget(self.btn_logs)

        nav_widget = QWidget()
        nav_widget.setLayout(nav_layout)

        main_layout = QVBoxLayout()
        main_layout.addWidget(nav_widget)
        main_layout.addWidget(self.stacked)
        self.setLayout(main_layout)

    def log(self, message: str):
        """Универсальный метод для записи в лог из любого места."""
        self.logs_page.append_log(message)


class MacroTab(QWidget):
    """Вкладка Макрос"""
    
    def __init__(self, parent=None):
        super().__init__(parent)
        self.parent_window = parent
        self.init_ui()
    
    def init_ui(self):
        """Инициализация интерфейса"""
        main_layout = QVBoxLayout()
        
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        
        form_widget = QWidget()
        form_layout = QFormLayout()
        
        # 1. Признак состава уведомления
        self.notification_composition = QComboBox()
        self.notification_composition.addItems([
            "1 - Уведомление № 1",
            "2 - Уведомление № 2",
            "4 - Уведомления № 1 и № 2"
        ])
        form_layout.addRow("Признак состава уведомления:", self.notification_composition)
        
        # 2. Причина предоставления уведомления (код)
        self.notification_reason = QComboBox()
        self.notification_reason.addItems(["02", "03", "04"])
        form_layout.addRow("Причина предоставления уведомления (код):", self.notification_reason)
        
        # 3. On/Off Даты, с которой меняется порядок уплаты налога
        self.date_toggle = QCheckBox()
        form_layout.addRow("On/Off Даты, с которой меняется порядок уплаты налога:", self.date_toggle)
        
        # 4. Дата, с которой меняется порядок уплаты налога
        self.tax_date = QDateEdit()
        self.tax_date.setCalendarPopup(True)
        self.tax_date.setDate(QDate.currentDate())
        self.tax_date.setDisplayFormat("dd.MM.yyyy")
        self.tax_date.setEnabled(False)
        self.date_toggle.toggled.connect(self.tax_date.setEnabled)
        form_layout.addRow("Дата, с которой меняется порядок уплаты налога:", self.tax_date)
        
        # 5. On/Off вывод данных в рамках одного субъекта
        self.subject_output_toggle = QCheckBox()
        form_layout.addRow("On/Off вывод данных в рамках одного субъекта:", self.subject_output_toggle)
        
        # 6. Субъект РФ
        self.subject_rf = QSpinBox()
        self.subject_rf.setMinimum(0)
        self.subject_rf.setMaximum(999999)
        form_layout.addRow("Субъект РФ:", self.subject_rf)
        
        # 7. ОКТМО нового ответственного
        self.oktmo_new = QSpinBox()
        self.oktmo_new.setMinimum(0)
        self.oktmo_new.setMaximum(999999999)
        form_layout.addRow("ОКТМО нового ответственного:", self.oktmo_new)
        
        # 8. КПП старого ответственного
        self.kpp_old = QLineEdit()
        self.kpp_old.setPlaceholderText("000000000")
        self.kpp_old.setMaxLength(9)
        # Добавляем валидатор для ввода только цифр
        from PySide6.QtGui import QRegularExpressionValidator
        from PySide6.QtCore import QRegularExpression
        validator = QRegularExpressionValidator(QRegularExpression("[0-9]*"))
        self.kpp_old.setValidator(validator)
        form_layout.addRow("КПП старого ответственного:", self.kpp_old)
        
        # 9. Авансовые платежи
        payments_group = QGroupBox("Авансовые платежи")
        payments_layout = QFormLayout()
        
        self.advance_first = QDoubleSpinBox()
        self.advance_first.setMinimum(-999999999.99)
        self.advance_first.setMaximum(999999999.99)
        self.advance_first.setDecimals(2)
        payments_layout.addRow("Первый:", self.advance_first)
        
        self.advance_second = QDoubleSpinBox()
        self.advance_second.setMinimum(-999999999.99)
        self.advance_second.setMaximum(999999999.99)
        self.advance_second.setDecimals(2)
        payments_layout.addRow("Второй:", self.advance_second)
        
        self.advance_third = QDoubleSpinBox()
        self.advance_third.setMinimum(-999999999.99)
        self.advance_third.setMaximum(999999999.99)
        self.advance_third.setDecimals(2)
        payments_layout.addRow("Третий:", self.advance_third)
        
        payments_group.setLayout(payments_layout)
        form_layout.addRow(payments_group)
        
        # 10. Папка/Директория для выгрузки xml файлов
        export_folder_layout = QHBoxLayout()
        self.export_folder = QLineEdit()
        self.export_folder.setText(str(Path.cwd()))
        self.export_folder.setReadOnly(True)
        btn_browse_folder = QPushButton("Выбрать папку")
        btn_browse_folder.clicked.connect(self.select_export_folder)
        export_folder_layout.addWidget(self.export_folder)
        export_folder_layout.addWidget(btn_browse_folder)
        form_layout.addRow("Папка/Директория для выгрузки xml файлов:", export_folder_layout)
        
        # 11. База данных ОП
        db_file_layout = QHBoxLayout()
        self.db_file = QLineEdit()
        self.db_file.setReadOnly(True)
        btn_browse_db = QPushButton("Выбрать файл")
        btn_browse_db.clicked.connect(self.select_db_file)
        db_file_layout.addWidget(self.db_file)
        db_file_layout.addWidget(btn_browse_db)
        form_layout.addRow("База данных ОП:", db_file_layout)
        
        # 12. Пароль для защищенного листа с базой
        self.db_password = QLineEdit()
        self.db_password.setEchoMode(QLineEdit.EchoMode.Password)
        self.db_password.setPlaceholderText("7707")
        form_layout.addRow("Пароль для защищенного листа с базой:", self.db_password)
        
        # 13. Файл с данными организации
        org_file_layout = QHBoxLayout()
        self.org_file = QLineEdit()
        try:
            project_root = Path(__file__).parent.parent
            default_org_file = project_root / "config" / "Данные.xlsx"
            if default_org_file.exists():
                self.org_file.setText(str(default_org_file))
        except Exception:
            pass
        self.org_file.setReadOnly(True)
        btn_browse_org = QPushButton("Выбрать файл")
        btn_browse_org.clicked.connect(self.select_org_file)
        org_file_layout.addWidget(self.org_file)
        org_file_layout.addWidget(btn_browse_org)
        form_layout.addRow("Файл с данными организации:", org_file_layout)
        
        # 14. Папка с XML шаблонами
        xml_folder_layout = QHBoxLayout()
        self.xml_folder = QLineEdit()
        try:
            project_root = Path(__file__).parent.parent
            default_xml_folder = project_root / "xml"
            if default_xml_folder.exists():
                self.xml_folder.setText(str(default_xml_folder))
        except Exception:
            pass
        self.xml_folder.setReadOnly(True)
        btn_browse_xml = QPushButton("Выбрать папку")
        btn_browse_xml.clicked.connect(self.select_xml_folder)
        xml_folder_layout.addWidget(self.xml_folder)
        xml_folder_layout.addWidget(btn_browse_xml)
        form_layout.addRow("Папка с XML шаблонами:", xml_folder_layout)
        
        form_widget.setLayout(form_layout)
        scroll.setWidget(form_widget)
        
        # 13. Кнопка "Сформировать xml"
        self.btn_generate_xml = QPushButton("Сформировать xml")
        self.btn_generate_xml.clicked.connect(self.generate_xml)
        
        main_layout.addWidget(scroll)
        main_layout.addWidget(self.btn_generate_xml)
        self.setLayout(main_layout)
    
    def select_export_folder(self):
        """Выбор папки для выгрузки XML файлов"""
        folder = QFileDialog.getExistingDirectory(
            self,
            "Выберите папку для выгрузки XML файлов",
            str(Path.cwd())
        )
        if folder:
            self.export_folder.setText(folder)
    
    def select_db_file(self):
        """Выбор файла базы данных ОП"""
        file, _ = QFileDialog.getOpenFileName(
            self,
            "Выберите файл базы данных ОП",
            "",
            "Excel Files (*.xlsx);;All Files (*)"
        )
        if file:
            self.db_file.setText(file)
    
    def select_org_file(self):
        """Выбор файла с данными организации"""
        try:
            from utils.resource_path import get_project_root
            project_root = get_project_root()
            default_dir = str(project_root / "config")
        except Exception:
            default_dir = ""
        
        file, _ = QFileDialog.getOpenFileName(
            self,
            "Выберите файл с данными организации",
            default_dir,
            "Excel Files (*.xlsx);;All Files (*)"
        )
        if file:
            self.org_file.setText(file)
    
    def select_xml_folder(self):
        """Выбор папки с XML шаблонами"""
        try:
            from utils.resource_path import get_project_root
            project_root = get_project_root()
            default_dir = str(project_root / "xml")
        except Exception:
            default_dir = ""
        
        folder = QFileDialog.getExistingDirectory(
            self,
            "Выберите папку с XML шаблонами",
            default_dir
        )
        if folder:
            self.xml_folder.setText(folder)
    
    def generate_xml(self):
        """Обработчик кнопки 'Сформировать xml'"""
        from pathlib import Path
        
        # Проверка папки для выгрузки - пустая
        if not self.export_folder.text():
            QMessageBox.critical(self, "Ошибка", 
                "Не указана папка для выгрузки отчетов!\n"
                "Укажите папку для выгрузки отчетов и запустите макрос.")
            return
        
        # Проверка папки для выгрузки - не существует
        export_folder_path = Path(self.export_folder.text())
        if not export_folder_path.exists() or not export_folder_path.is_dir():
            QMessageBox.critical(self, "Ошибка", 
                "Указанная папка для выгрузки отчетов не существует!\n"
                "Укажите существующую папку и запустите макрос.")
            return
        
        # Проверка файла базы данных - пустой
        if not self.db_file.text():
            QMessageBox.critical(self, "Ошибка", 
                "Не указан файл с базой данных ОП!\n"
                "Укажите файл с базой данных ОП и запустите макрос.")
            return
        
        # Проверка файла базы данных - не существует
        db_file_path = Path(self.db_file.text())
        if not db_file_path.exists() or not db_file_path.is_file():
            QMessageBox.critical(self, "Ошибка", 
                "Указанный файл с базой данных ОП не существует!\n"
                "Укажите существующий файл и запустите макрос.")
            return
        
        # Проверка пароля для защищенного листа
        db_password = self.db_password.text() or "7707"
        if not db_password:
            QMessageBox.critical(self, "Ошибка", 
                "Не указан пароль для листа с базой данных ОП!\n"
                "Укажите пароль для листа с базой данных ОП и запустите макрос.")
            return
        
        notification_composition_text = self.notification_composition.currentText()
        notification_composition = notification_composition_text.split(" - ")[0]
        notification_reason = self.notification_reason.currentText()
        date_enabled = self.date_toggle.isChecked()
        # Для 202 (Уведомление 2, причина 02) и 403 (Уведомление 4, причина 03) дата нужна всегда,
        # независимо от галочки. Для остальных случаев - только если галочка включена.
        if (notification_composition == "2" and notification_reason == "02") or \
           (notification_composition == "4" and notification_reason == "03"):
            # Для 202 и 403 берем дату всегда, если она указана в поле (даже если галочка выключена)
            tax_date = self.tax_date.date() if self.tax_date.date() else None
        else:
            tax_date = self.tax_date.date() if date_enabled else None
        subject_output = self.subject_output_toggle.isChecked()
        subject_rf = self.subject_rf.value()
        oktmo_new = self.oktmo_new.value()
        kpp_old = self.kpp_old.text().strip()  # Получаем как строку, чтобы сохранить ведущие нули
        advance_first = self.advance_first.value()
        advance_second = self.advance_second.value()
        advance_third = self.advance_third.value()
        export_folder = self.export_folder.text()
        db_file = self.db_file.text()
        
        # Проверка на вид признака и причины 1-04 (недопустимо)
        if notification_composition_text == "1 - Уведомление № 1" and notification_reason == "04":
            QMessageBox.critical(self, "Ошибка", 
                "Указанный вид причины и признака недопустим!\n"
                "Укажите корректный вид признака и причины и запустите макрос.")
            return
        
        # Проверка на вид признака и причины 4-04 (недопустимо)
        if notification_composition_text == "4 - Уведомления № 1 и № 2" and notification_reason == "04":
            QMessageBox.critical(self, "Ошибка", 
                "Указанный вид причины и признака недопустим!\n"
                "Укажите корректный вид признака и причины и запустите макрос.")
            return
        
        # Проверка для случаев, когда НЕ "2 - Уведомление № 2" и НЕ "04"
        is_not_notification2_and_not_04 = (notification_composition_text != "2 - Уведомление № 2" and 
                                          notification_reason != "04")
        
        if is_not_notification2_and_not_04:
            # Проверка 1: флажок выключен, но дата указана
            if not date_enabled and tax_date is not None:
                QMessageBox.critical(self, "Ошибка", 
                    "Для данного вида xml нужно поставить \"флажок\" для даты!\n"
                    "Поставьте \"флажок\" для даты и запустите макрос.")
                return
            
            # Проверка 2: флажок выключен и дата не указана
            if not date_enabled and tax_date is None:
                QMessageBox.critical(self, "Ошибка", 
                    "Для данного вида xml нужно поставить \"флажок\" для даты и\n"
                    "поставить дату изменения порядка уплаты налога.")
                return
            
            # Проверка 3: флажок включен, но дата не указана
            if date_enabled and tax_date is None:
                QMessageBox.critical(self, "Ошибка", 
                    "Для данного вида xml нужно поставить дату изменения порядка уплаты налога.\n"
                    "Поставьте дату и запустите макрос.")
                return
        
        # Проверка для случая "2 - Уведомление № 2" и "04"
        if notification_composition_text == "2 - Уведомление № 2" and notification_reason == "04":
            # Проверка 4: флажок включен, но дата не указана
            if date_enabled and tax_date is None:
                QMessageBox.critical(self, "Ошибка", 
                    "Для данного вида xml нужно поставить дату изменения порядка уплаты налога.\n"
                    "Поставьте дату и запустите макрос.")
                return
        
        if is_not_notification2_and_not_04:
            # Проверка 1: флажок выключен, но субъект указан
            if not subject_output and subject_rf != 0:
                QMessageBox.critical(self, "Ошибка", 
                    "Для данного вида xml нужно поставить \"флажок\" для вывода данных в рамках одного субъекта!\n"
                    "Поставьте \"флажок\" и запустите макрос.")
                return
            
            # Проверка 2: флажок выключен и субъект не указан
            if not subject_output and subject_rf == 0:
                QMessageBox.critical(self, "Ошибка", 
                    "Для данного вида xml нужно поставить \"флажок\" для вывода данных в рамках одного субъекта и\n"
                    "заполнить \"Субъект РФ\".")
                return
            
            # Проверка 3: флажок включен, но субъект не указан
            if subject_output and subject_rf == 0:
                QMessageBox.critical(self, "Ошибка", 
                    "Для данного вида xml нужно заполнить \"Субъект РФ\"!\n"
                    "Заполните \"Субъект РФ\" и запустите макрос.")
                return
        
        # Проверка для случая "2 - Уведомление № 2" с причинами "02" и "03"
        if notification_composition_text == "2 - Уведомление № 2" and notification_reason in ["02", "03"]:
            # Субъект РФ обязателен для Уведомления 2 с причинами 02 и 03
            if subject_rf == 0:
                QMessageBox.critical(self, "Ошибка", 
                    "Для данного вида xml нужно заполнить \"Субъект РФ\"!\n"
                    "Заполните \"Субъект РФ\" и запустите макрос.")
                return
        
        # Проверка для случая "2 - Уведомление № 2" и "04"
        if notification_composition_text == "2 - Уведомление № 2" and notification_reason == "04":
            # Проверка: флажок включен, но субъект не указан
            if subject_output and subject_rf == 0:
                QMessageBox.critical(self, "Ошибка", 
                    "Для данного вида xml нужно заполнить \"Субъект РФ\"!\n"
                    "Заполните \"Субъект РФ\" и запустите макрос.")
                return
        
        subject_rf_str = str(subject_rf)
        if is_not_notification2_and_not_04 and subject_output:
            if len(subject_rf_str) < 1 or len(subject_rf_str) > 2:
                QMessageBox.critical(self, "Ошибка", 
                    "Ошибка в количестве знаков \"Субъект РФ\"!\n"
                    "Заполните двузначный код \"Субъект РФ\" и запустите макрос.")
                return
        
        if notification_composition_text == "2 - Уведомление № 2" and notification_reason == "04" and subject_output:
            if len(subject_rf_str) < 1 or len(subject_rf_str) > 2:
                QMessageBox.critical(self, "Ошибка", 
                    "Ошибка в количестве знаков \"Субъект РФ\"!\n"
                    "Заполните двузначный код \"Субъект РФ\" и запустите макрос.")
                return
        
        is_not_notification2_with_02_03_04 = not (notification_composition_text == "2 - Уведомление № 2" and 
                                                    notification_reason in ["02", "03", "04"])
        
        if is_not_notification2_with_02_03_04:
            oktmo_str = str(oktmo_new)
            
            # Проверка: ОКТМО пустой
            if oktmo_new == 0:
                QMessageBox.critical(self, "Ошибка", 
                    "Ошибка в поле: \"ОКТМО нового ответственного\"!\n"
                    "Поле не может быть пустым.")
                return
            
            # Проверка: ОКТМО больше 8 и меньше 11 знаков
            if len(oktmo_str) > 8 and len(oktmo_str) < 11:
                QMessageBox.critical(self, "Ошибка", 
                    "Ошибка в количестве знаков \"ОКТМО\"!\n"
                    "ОКТМО должен содержать либо 8-мь знаков либо 11-ть.")
                return
            
            # Проверка: ОКТМО меньше 8 или больше 11 знаков
            if len(oktmo_str) < 8 or len(oktmo_str) > 11:
                QMessageBox.critical(self, "Ошибка", 
                    "Ошибка в количестве знаков \"ОКТМО\"!\n"
                    "ОКТМО должен содержать либо 8-мь знаков либо 11-ть.")
                return
        
        if is_not_notification2_with_02_03_04:
            kpp_str = kpp_old  # Уже строка, сохраняем ведущие нули
            
            # Проверка: КПП пустой
            if not kpp_str or kpp_str == "":
                QMessageBox.critical(self, "Ошибка", 
                    "Ошибка в поле: \"КПП старого ответственного\"!\n"
                    "Поле не может быть пустым.")
                return
            
            # Проверка: КПП не равен 9 знакам
            if len(kpp_str) != 9:
                QMessageBox.critical(self, "Ошибка", 
                    "Ошибка в количестве знаков \"КПП\"!\n"
                    "КПП должен содержать 9-ть знаков.")
                return
            
            # Проверка: КПП должен содержать только цифры
            if not kpp_str.isdigit():
                QMessageBox.critical(self, "Ошибка", 
                    "Ошибка в поле: \"КПП старого ответственного\"!\n"
                    "КПП должен содержать только цифры.")
                return
        
        # Проверка: авансовые платежи должны быть целыми числами (без дробной части)
        advance_payments = [advance_first, advance_second, advance_third]
        for idx, payment in enumerate(advance_payments, 1):
            payment_str = str(payment)
            if payment != 0:
                if payment != int(payment):
                    payment_names = ["Первый", "Второй", "Третий"]
                    QMessageBox.critical(self, "Ошибка", 
                        f"Авансовая сумма \"{payment_names[idx-1]}\" не целочисленная!\n"
                        "Укажите сумму платежа целым числом без дробной части.")
                    return
        
        # Проверка файла с данными организации
        if not self.org_file.text():
            QMessageBox.critical(self, "Ошибка", 
                "Не указан файл с данными организации!\n"
                "Укажите файл с данными организации и запустите макрос.")
            return
        
        org_file_path = Path(self.org_file.text())
        if not org_file_path.exists() or not org_file_path.is_file():
            QMessageBox.critical(self, "Ошибка", 
                "Указанный файл с данными организации не существует!\n"
                "Укажите существующий файл и запустите макрос.")
            return
        
        # Читаем данные организации
        try:
            org_info = self.read_org_info(org_file_path)
            if not org_info:
                QMessageBox.critical(self, "Ошибка", 
                    "Не удалось прочитать данные организации из файла!")
                return
        except Exception as e:
            QMessageBox.critical(self, "Ошибка", 
                f"Ошибка при чтении файла с данными организации:\n{str(e)}")
            return
        
        # Проверка папки с XML шаблонами
        if not self.xml_folder.text():
            QMessageBox.critical(self, "Ошибка", 
                "Не указана папка с XML шаблонами!\n"
                "Укажите папку с XML шаблонами и запустите макрос.")
            return
        
        xml_folder_path = Path(self.xml_folder.text())
        if not xml_folder_path.exists() or not xml_folder_path.is_dir():
            QMessageBox.critical(self, "Ошибка", 
                "Указанная папка с XML шаблонами не существует!\n"
                "Укажите существующую папку и запустите макрос.")
            return
        
        # Проверяем наличие необходимых XML файлов
        required_xml_files = [
            "xml_Уведомление-1.xml",
            "xml_Уведомление-2.xml",
            "xml_Уведомление-4.xml"
        ]
        missing_files = []
        for xml_file in required_xml_files:
            if not (xml_folder_path / xml_file).exists():
                missing_files.append(xml_file)
        
        if missing_files:
            QMessageBox.warning(self, "Предупреждение", 
                f"В указанной папке отсутствуют следующие XML шаблоны:\n"
                f"{', '.join(missing_files)}\n\n"
                f"Приложение попытается продолжить работу, но могут возникнуть ошибки.")
        
        data_dict = {
            "notification_composition": notification_composition,
            "notification_composition_text": notification_composition_text,
            "notification_reason": notification_reason,
            "date_enabled": date_enabled,
            "tax_date": tax_date.toString("dd.MM.yyyy") if tax_date else None,
            "subject_output": subject_output,
            "subject_rf": subject_rf,
            "oktmo_new": oktmo_new,
            "kpp_old": kpp_old,
            "advance_first": int(advance_first),
            "advance_second": int(advance_second),
            "advance_third": int(advance_third),
            "export_folder": export_folder,
            "db_file": db_file,
            "db_password": db_password,
            "org_info": org_info,
            "xml_folder": str(xml_folder_path),
        }
        
        if self.parent_window:
            self.parent_window.log("=" * 50)
            self.parent_window.log("Валидация данных пройдена успешно!")
            self.parent_window.log("=" * 50)
            self.parent_window.log(f"Признак состава уведомления: {notification_composition_text}")
            self.parent_window.log(f"Причина предоставления: {notification_reason}")
            self.parent_window.log(f"Дата изменения порядка уплаты: {data_dict['tax_date'] if date_enabled else 'Не указана'}")
            self.parent_window.log(f"Вывод данных в рамках одного субъекта: {subject_output}")
            self.parent_window.log(f"Субъект РФ: {subject_rf}")
            self.parent_window.log(f"ОКТМО нового ответственного: {oktmo_new}")
            self.parent_window.log(f"КПП старого ответственного: {kpp_old}")
            self.parent_window.log(f"Авансовые платежи: {data_dict['advance_first']}, {data_dict['advance_second']}, {data_dict['advance_third']}")
            self.parent_window.log(f"Папка выгрузки: {export_folder}")
            self.parent_window.log(f"База данных: {db_file}")
            self.parent_window.log(f"Файл с данными организации: {org_file_path}")
            self.parent_window.log(f"Папка с XML шаблонами: {xml_folder_path}")
            self.parent_window.log("=" * 50)
            self.parent_window.log("Данные организации:")
            for key, value in org_info.items():
                self.parent_window.log(f"  {key}: {value}")
            self.parent_window.log("=" * 50)
            self.parent_window.log("Словарь данных сформирован:")
            for key, value in data_dict.items():
                self.parent_window.log(f"  {key}: {value}")
        
        if self.parent_window:
            self.parent_window.log("Передача данных в диспетчер...")
        from utils.dispetcher import process_data
        try:
            process_data(data_dict, self.parent_window.log if self.parent_window else print)
            QMessageBox.information(self, "Успех", 
                "XML файл(ы) успешно сгенерирован(ы)!\n"
                "Проверьте папку выгрузки и логи для деталей.")
        except Exception as e:
            QMessageBox.critical(self, "Ошибка", 
                f"Ошибка при генерации XML файла(ов):\n{str(e)}\n\n"
                "Проверьте логи для деталей.")
            if self.parent_window:
                self.parent_window.log(f"ОШИБКА: {e}")
                import traceback
                self.parent_window.log(traceback.format_exc())
    
    def read_org_info(self, file_path: Path) -> dict:
        """
        Читает данные организации из файла Excel.
        
        Читает данные с листа "ОСНОВНОЕ_ИНФО_ОРГАНИЗАЦИИ" согласно макросу:
        - InfoOrg.Cells(2, 1) - ИНН (A2)
        - InfoOrg.Cells(2, 2) - КПП (B2)
        - InfoOrg.Cells(2, 3) - Полное наименование организации (C2)
        - InfoOrg.Cells(2, 4) - Фамилия представителя (D2)
        - InfoOrg.Cells(3, 4) - Имя представителя (D3)
        - InfoOrg.Cells(4, 4) - Отчество представителя (D4)
        - InfoOrg.Cells(2, 5) - Доверенность (E2)
        - InfoOrg.Cells(2, 6) - Телефон (F2)
        
        Args:
            file_path: Путь к файлу Excel
            
        Returns:
            dict: Словарь с данными организации
        """
        import openpyxl
        
        print(f"[read_org_info] Открытие файла: {file_path}")
        
        try:
            wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
            print(f"[read_org_info] Файл открыт. Листы: {wb.sheetnames}")
        except Exception as e:
            print(f"[read_org_info] Ошибка открытия файла: {e}")
            raise
        
        # Ищем лист "ОСНОВНОЕ_ИНФО_ОРГАНИЗАЦИИ"
        sheet_name = None
        for name in wb.sheetnames:
            if "основное_инфо_организации" in name.lower():
                sheet_name = name
                break
        
        if not sheet_name:
            wb.close()
            raise ValueError(f"В файле {file_path.name} нет листа 'ОСНОВНОЕ_ИНФО_ОРГАНИЗАЦИИ'")
        
        print(f"[read_org_info] Найден лист: {sheet_name}")
        ws = wb[sheet_name]
        
        org_info = {}
        
        inn = ws.cell(2, 1).value
        print(f"[read_org_info] ИНН (A2): {inn}")
        org_info["inn"] = str(inn).strip() if inn else ""
        
        kpp = ws.cell(2, 2).value
        print(f"[read_org_info] КПП (B2): {kpp}")
        org_info["kpp"] = str(kpp).strip() if kpp else ""
        
        name_org = ws.cell(2, 3).value
        print(f"[read_org_info] Наименование организации (C2): {name_org}")
        org_info["name_org"] = str(name_org).strip() if name_org else ""
        
        surname = ws.cell(2, 4).value
        print(f"[read_org_info] Фамилия представителя (D2): {surname}")
        org_info["surname"] = str(surname).strip() if surname else ""
        
        first_name = ws.cell(3, 4).value
        print(f"[read_org_info] Имя представителя (D3): {first_name}")
        org_info["first_name"] = str(first_name).strip() if first_name else ""
        
        patronymic = ws.cell(4, 4).value
        print(f"[read_org_info] Отчество представителя (D4): {patronymic}")
        org_info["patronymic"] = str(patronymic).strip() if patronymic else ""
        
        power_of_attorney = ws.cell(2, 5).value
        print(f"[read_org_info] Доверенность (E2): {power_of_attorney}")
        org_info["power_of_attorney"] = str(power_of_attorney).strip() if power_of_attorney else ""
        
        phone = ws.cell(2, 6).value
        print(f"[read_org_info] Телефон (F2): {phone}")
        org_info["phone"] = str(phone).strip() if phone else ""
        
        wb.close()
        
        print(f"[read_org_info] Данные организации успешно прочитаны:")
        for key, value in org_info.items():
            print(f"[read_org_info]   {key}: {value}")
        
        return org_info


class LogTab(QWidget):
    """Вкладка Логи"""

    def __init__(self):
        """Инициализация параметров"""
        super().__init__()
        self.layout = QVBoxLayout()

        self.text_edit = QTextEdit()
        self.text_edit.setReadOnly(True)
        self.text_edit.setFontFamily("Courier New")
        self.text_edit.setStyleSheet("background-color: #111; color: #0F0;")

        self.layout.addWidget(self.text_edit)
        self.setLayout(self.layout)

    def append_log(self, message: str):
        """Добавить запись в лог с временной меткой."""
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        formatted = f"[{timestamp}] {message}"
        self.text_edit.append(formatted)
    
    def write(self, text: str):
        """Метод для совместимости с sys.stdout - перенаправление print()"""
        if text and text.strip():
            text = text.rstrip('\n')
            if text:
                self.text_edit.append(text)
                self.text_edit.verticalScrollBar().setValue(
                    self.text_edit.verticalScrollBar().maximum()
                )
    
    def flush(self):
        """Метод для совместимости с sys.stdout"""
        pass
