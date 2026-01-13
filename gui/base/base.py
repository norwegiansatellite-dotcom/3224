from PySide6.QtGui import QFont
from PySide6.QtWidgets import QWidget

from .config import config


class BaseWidget(QWidget):
    """Базовый класс виджета"""

    def __init__(self):
        """Инициализация параметров"""
        super().__init__()

        self.setWindowTitle(config.title)
        self.resize(config.width, config.height)
        self.setStyleSheet(config.get_style("black"))
        self.setFont(QFont(config.font, config.text_size))
