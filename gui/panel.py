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
from utils.gen_file import file_generation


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
        # Словарь для хранения данных в памяти
        self.data_dict = {}
        self.init_ui()
    
    def init_ui(self):
        """Инициализация пользовательского интерфейса"""
        layout = QVBoxLayout()
        
        # Создаем форму для полей ввода
        form_layout = QFormLayout()
        
        # 1. Папка для выгрузки файла
        self.output_dir_path = QLineEdit()
        self.output_dir_path.setReadOnly(True)
        self.output_dir_path.setPlaceholderText("Не выбрано")
        btn_output_dir = QPushButton("Выбрать папку")
        btn_output_dir.clicked.connect(self.select_output_directory)
        
        output_dir_layout = QHBoxLayout()
        output_dir_layout.addWidget(self.output_dir_path)
        output_dir_layout.addWidget(btn_output_dir)
        
        form_layout.addRow("Папка для выгрузки файла:", output_dir_layout)
        
        # 2. Выверочный отчет HTML
        self.html_report_path = QLineEdit()
        self.html_report_path.setReadOnly(True)
        self.html_report_path.setPlaceholderText("Не выбрано")
        btn_html_report = QPushButton("Выбрать файл")
        btn_html_report.clicked.connect(self.select_html_report)
        
        html_report_layout = QHBoxLayout()
        html_report_layout.addWidget(self.html_report_path)
        html_report_layout.addWidget(btn_html_report)
        
        form_layout.addRow("Выверочный отчет HTML:", html_report_layout)
        
        # 3. Файл с проверкой
        self.check_file_path = QLineEdit()
        self.check_file_path.setReadOnly(True)
        self.check_file_path.setPlaceholderText("Не выбрано")
        btn_check_file = QPushButton("Выбрать файл")
        btn_check_file.clicked.connect(self.select_check_file)
        
        check_file_layout = QHBoxLayout()
        check_file_layout.addWidget(self.check_file_path)
        check_file_layout.addWidget(btn_check_file)
        
        form_layout.addRow("Файл с проверкой:", check_file_layout)
        
        layout.addLayout(form_layout)
        layout.addStretch()
        
        # Кнопка "Сформировать файл"
        self.btn_generate = QPushButton("Сформировать файл")
        self.btn_generate.clicked.connect(self.generate_file)
        layout.addWidget(self.btn_generate)
        
        self.setLayout(layout)
    
    def log(self, message: str):
        """Вспомогательный метод для логирования"""
        if self.parent_window:
            self.parent_window.log(message)
        else:
            print(message)
    
    def select_output_directory(self):
        """Выбор папки для выгрузки файла"""
        directory = QFileDialog.getExistingDirectory(
            self,
            "Выберите папку для выгрузки файла",
            ""
        )
        if directory:
            self.output_dir_path.setText(directory)
            self.log(f"Выбрана папка для выгрузки: {directory}")
    
    def select_html_report(self):
        """Выбор выверочного отчета HTML"""
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Выберите выверочный отчет HTML",
            "",
            "HTML файлы (*.html)"
        )
        if file_path:
            self.html_report_path.setText(file_path)
            self.log(f"Выбран выверочный отчет HTML: {file_path}")
    
    def select_check_file(self):
        """Выбор файла с проверкой"""
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Выберите файл с проверкой",
            "",
            "Excel файлы (*.xlsx)"
        )
        if file_path:
            self.check_file_path.setText(file_path)
            self.log(f"Выбран файл с проверкой: {file_path}")
    
    def validate_paths(self) -> tuple[bool, str]:
        """
        Проверка доступности всех путей и файлов.
        Возвращает (успех, сообщение об ошибке)
        """
        errors = []
        
        # Проверка папки для выгрузки
        output_dir = self.output_dir_path.text().strip()
        if not output_dir:
            errors.append("Не указана папка для выгрузки файла")
        else:
            output_path = Path(output_dir)
            if not output_path.exists():
                errors.append(f"Папка для выгрузки не существует: {output_dir}")
            elif not output_path.is_dir():
                errors.append(f"Путь не является папкой: {output_dir}")
        
        # Проверка HTML отчета
        html_report = self.html_report_path.text().strip()
        if not html_report:
            errors.append("Не указан выверочный отчет HTML")
        else:
            html_path = Path(html_report)
            if not html_path.exists():
                errors.append(f"Файл выверочного отчета не существует: {html_report}")
            elif not html_path.is_file():
                errors.append(f"Путь не является файлом: {html_report}")
            else:
                # Проверка расширения файла
                suffix = html_path.suffix.lower()
                if suffix not in ['.html', '.htm']:
                    errors.append(f"Выверочный отчет должен быть HTML файлом (.html или .htm), выбран: {suffix}")
        
        # Проверка файла с проверкой
        check_file = self.check_file_path.text().strip()
        if not check_file:
            errors.append("Не указан файл с проверкой")
        else:
            check_path = Path(check_file)
            if not check_path.exists():
                errors.append(f"Файл с проверкой не существует: {check_file}")
            elif not check_path.is_file():
                errors.append(f"Путь не является файлом: {check_file}")
            else:
                # Проверка расширения файла
                if check_path.suffix.lower() != '.xlsx':
                    errors.append(f"Файл с проверкой должен быть Excel файлом (.xlsx), выбран: {check_path.suffix}")
        
        if errors:
            return False, "\n".join(errors)
        return True, ""
    
    def generate_file(self):
        """Сформировать файл: собрать данные, проверить пути, сохранить в памяти"""
        # Проверка доступности путей и заполненности всех полей
        is_valid, error_message = self.validate_paths()
        
        if not is_valid:
            QMessageBox.warning(
                self,
                "Ошибка валидации",
                f"Обнаружены ошибки:\n\n{error_message}"
            )
            self.log(f"Ошибка валидации: {error_message}")
            return
        
        # Формирование словаря с данными
        self.data_dict = {
            "output_directory": self.output_dir_path.text().strip(),
            "html_report": self.html_report_path.text().strip(),
            "check_file": self.check_file_path.text().strip(),
        }
        
        # Преобразование в Path объекты для удобства
        self.data_dict["output_directory_path"] = Path(self.data_dict["output_directory"])
        self.data_dict["html_report_path"] = Path(self.data_dict["html_report"])
        self.data_dict["check_file_path"] = Path(self.data_dict["check_file"])
        
        # Вывод данных через print()
        print("=" * 50)
        print("Данные из GUI:")
        print(f"Папка для выгрузки: {self.data_dict['output_directory']}")
        print(f"Выверочный отчет HTML: {self.data_dict['html_report']}")
        print(f"Файл с проверкой: {self.data_dict['check_file']}")
        print("=" * 50)
        
        # Вызов функции file_generation с данными
        try:
            file_generation(self.data_dict)
            self.log("Функция file_generation успешно выполнена")
        except Exception as e:
            error_msg = f"Ошибка при выполнении file_generation: {str(e)}"
            self.log(error_msg)
            QMessageBox.critical(
                self,
                "Ошибка",
                error_msg
            )
            return
        
        # Логирование успешного формирования
        self.log("=" * 50)
        self.log("Файл успешно сформирован!")
        self.log(f"Папка для выгрузки: {self.data_dict['output_directory']}")
        self.log(f"Выверочный отчет HTML: {self.data_dict['html_report']}")
        self.log(f"Файл с проверкой: {self.data_dict['check_file']}")
        self.log("Данные сохранены в памяти")
        self.log("=" * 50)
        
        QMessageBox.information(
            self,
            "Успех",
            "Файл успешно сформирован!"
        )
    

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
