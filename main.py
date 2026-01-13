import sys
from PySide6.QtWidgets import QApplication
from PySide6.QtCore import Qt

from gui.panel import MainWindow

app = QApplication(sys.argv)

window = MainWindow()
window.show()

sys.exit(app.exec())