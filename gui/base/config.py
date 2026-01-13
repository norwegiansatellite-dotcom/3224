from typing import Literal


class WidgetConfig:
    """Настройки для виджета"""

    title: str = "RA 3218"
    width: int = 800
    height: int = 300
    font: str = "Arial"
    text_size: int = 10

    THEMES: dict[str, str] = {
        "white": """
            QWidget {
                background-color: #FFFFFF;
                color: #000000;
            }
            QLabel {
                font-size: 16px;
            }
            QPushButton {
                background-color: #222222;
                color: #FFFFFF;
                border: 1px solid #555555;
                padding: 8px 16px;
                border-radius: 4px;
            }
            QPushButton:hover {
                background-color: #333333;
            }
            QPushButton:pressed {
                background-color: #111111;
            }
            QPushButton:disabled {
                color: #666666;
                background-color: #1a1a1a;
                border: 1px solid #444444;
            }
            QCheckBox {
                color: #000000;
            }
            QCheckBox::indicator {
                width: 18px;
                height: 18px;
                border: 2px solid #000000;
                background-color: #FFFFFF;
                border-radius: 3px;
            }
            QCheckBox::indicator:checked {
                background-color: #00AA00;
                border-color: #00AA00;
            }
            QCheckBox::indicator:hover {
                border-color: #00FF00;
            }
        """,
        "black": """
            QWidget {
                background-color: #000000;
                color: #FFFFFF;
                font-family: Arial, sans-serif;
                font-size: 14px;
            }
            QLabel {
                font-size: 16px;
            }
            QPushButton {
                background-color: #222222;
                color: #FFFFFF;
                border: 1px solid #555555;
                padding: 8px 16px;
                border-radius: 4px;
            }
            QPushButton:hover {
                background-color: #333333;
            }
            QPushButton:pressed {
                background-color: #111111;
            }
            QPushButton:disabled {
                color: #666666;
                background-color: #1a1a1a;
                border: 1px solid #444444;
            }
            QCheckBox {
                color: #FFFFFF;
            }
            QCheckBox::indicator {
                width: 18px;
                height: 18px;
                border: 2px solid #FFFFFF;
                background-color: #000000;
                border-radius: 3px;
            }
            QCheckBox::indicator:checked {
                background-color: #00AA00;
                border-color: #00FF00;
            }
            QCheckBox::indicator:hover {
                border-color: #00FF00;
            }
        """
    }

    @classmethod
    def get_style(cls, theme_name: Literal["white", "black"] = "black") -> str:
        """Возвращает QSS-стиль для указанной темы."""
        if theme_name not in cls.THEMES:
            raise ValueError(f"Неизвестная тема: {theme_name}. Доступны: {list(cls.THEMES.keys())}")
        return cls.THEMES[theme_name]


config = WidgetConfig()
