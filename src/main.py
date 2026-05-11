# 映入 pyside6


from GUI.gui import ModernGUI
from PySide6.QtWidgets import QApplication
from PySide6.QtCore import Qt
from os import sys

def get_path(full_path):
    print("\n" + "="*50, " : " , full_path)
if __name__ == "__main__":
    QApplication.setHighDpiScaleFactorRoundingPolicy(Qt.HighDpiScaleFactorRoundingPolicy.PassThrough)
    app = QApplication(sys.argv)
    window = ModernGUI()
    window.excel_generated_signal.connect(get_path)
    window.show()
    sys.exit(app.exec())