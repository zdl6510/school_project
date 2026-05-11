import sys
import os
import platform
import subprocess

from PySide6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                                QHBoxLayout, QLabel, QLineEdit, QPushButton, 
                                QFileDialog, QGraphicsDropShadowEffect)
from PySide6.QtCore import Qt, QPoint, Signal
from PySide6.QtGui import QColor

# 导入业务逻辑
from template.tmp_excel import template_excel_exec

# 源模板路径
SOURCE_EXCEL = "../副本CL-00001151_铝箱体金相报告模板V1.5(1).xlsx"

class ModernGUI(QMainWindow):
    excel_generated_signal = Signal(str) 

    def __init__(self):
        super().__init__()
        self.init_window()
        self.init_ui()
        self.dragPos = QPoint()

    def init_window(self):
        self.setWindowFlags(Qt.FramelessWindowHint)
        self.setAttribute(Qt.WA_TranslucentBackground)
        self.resize(550, 520)
        self.setWindowTitle("现代 Excel 导出工具")

    def init_ui(self):
        self.main_widget = QWidget(self)
        self.main_widget.setObjectName("MainWidget")
        
        shadow = QGraphicsDropShadowEffect(self)
        shadow.setBlurRadius(20)
        shadow.setXOffset(0)
        shadow.setYOffset(5)
        shadow.setColor(QColor(0, 0, 0, 160))
        self.main_widget.setGraphicsEffect(shadow)

        main_layout = QVBoxLayout(self.main_widget)
        main_layout.setContentsMargins(20, 20, 20, 20)
        main_layout.setSpacing(12)

        title_bar = QHBoxLayout()
        title_label = QLabel(" Excel 数据汇总与提取工具")
        title_label.setStyleSheet("color: #E0E0E0; font-family: 微软雅黑; font-size: 16px; font-weight: bold;")
        close_btn = QPushButton("×")
        close_btn.setObjectName("CloseBtn")
        close_btn.setFixedSize(30, 30)
        close_btn.clicked.connect(self.close)
        title_bar.addWidget(title_label)
        title_bar.addStretch()
        title_bar.addWidget(close_btn)
        main_layout.addLayout(title_bar)

        line = QWidget()
        line.setFixedHeight(1)
        line.setStyleSheet("background-color: #3D3D3D;")
        main_layout.addWidget(line)

        form_layout = QVBoxLayout()
        form_layout.setSpacing(8)

        self.orig_img_input = self.create_folder_row(form_layout, "1. 请选择【原始图片】文件夹:")
        self.mark_img_input = self.create_folder_row(form_layout, "2. 请选择【标记(金相)图片】文件夹:")
        self.folder_input = self.create_folder_row(form_layout, "3. 保存至目标文件夹:")
        
        file_label = QLabel("4. 新生成的文件名称:")
        file_label.setStyleSheet("color: #B0B0B0; font-family: 微软雅黑; margin-top: 5px;")
        self.file_input = QLineEdit()
        self.file_input.setPlaceholderText("例如: 最终测试汇总报告_v1 (不需要输入.xlsx)")
        
        form_layout.addWidget(file_label)
        form_layout.addWidget(self.file_input)
        
        main_layout.addLayout(form_layout)
        main_layout.addStretch()

        bottom_layout = QHBoxLayout()
        bottom_layout.setSpacing(10)
        
        self.run_btn = QPushButton("开始执行搬运并追加数据")
        self.run_btn.setObjectName("RunBtn")
        self.run_btn.setFixedHeight(45)
        self.run_btn.clicked.connect(self.execute_task)
        
        self.open_folder_btn = QPushButton("📁 打开所在文件夹")
        self.open_folder_btn.setObjectName("BrowseBtn") 
        self.open_folder_btn.setFixedHeight(45)
        self.open_folder_btn.setVisible(False) 
        
        bottom_layout.addWidget(self.run_btn, stretch=2)
        bottom_layout.addWidget(self.open_folder_btn, stretch=1)
        main_layout.addLayout(bottom_layout)

        self.setCentralWidget(self.main_widget)
        self.apply_stylesheet()

    def create_folder_row(self, parent_layout, label_text):
        label = QLabel(label_text)
        label.setStyleSheet("color: #B0B0B0; font-family: 微软雅黑; margin-top: 5px;")
        layout = QHBoxLayout()
        line_edit = QLineEdit()
        line_edit.setPlaceholderText("请点击右侧按钮选择路径...")
        line_edit.setReadOnly(True)
        btn = QPushButton("浏览...")
        btn.setObjectName("BrowseBtn")
        btn.clicked.connect(lambda: self.select_folder(line_edit))
        layout.addWidget(line_edit)
        layout.addWidget(btn)
        parent_layout.addWidget(label)
        parent_layout.addLayout(layout)
        return line_edit

    def select_folder(self, line_edit):
        folder_path = QFileDialog.getExistingDirectory(self, "选择目录", os.path.expanduser("~"))
        if folder_path:
            line_edit.setText(folder_path.replace("\\", "/"))

    def execute_task(self):
        orig_img_dir = self.orig_img_input.text().strip()
        mark_img_dir = self.mark_img_input.text().strip()
        out_folder = self.folder_input.text().strip()
        filename = self.file_input.text().strip()

        if not all([orig_img_dir, mark_img_dir, out_folder]):
            self.run_btn.setText("⚠️ 请确保三个文件夹路径都已选择！")
            self.run_btn.setStyleSheet("background-color: #D32F2F; color: white;")
            return

        self.run_btn.setText("⏳ 正在搬运并插入图片(绘制模板中)...")
        self.run_btn.setStyleSheet("background-color: #F57C00; color: white;")
        QApplication.processEvents() 

        try:
            actual_saved_path = template_excel_exec(
                sourece_excel=SOURCE_EXCEL, 
                target_path=out_folder, 
                file_name=filename,
                orig_img_dir=orig_img_dir,
                mark_img_dir=mark_img_dir
            )
            
            self.run_btn.setText("✅ 执行完成！")
            self.run_btn.setStyleSheet("background-color: #388E3C; color: white;")
            
            self.open_folder_btn.setVisible(True)
            
            # 安全挂载信号槽机制 (解决 Warning 报错)
            if hasattr(self, '_current_folder_connection'):
                self.open_folder_btn.clicked.disconnect(self._current_folder_connection)
            
            self._current_folder_connection = self.open_folder_btn.clicked.connect(
                lambda: self.open_file_location(actual_saved_path)
            )

            self.excel_generated_signal.emit(actual_saved_path)

        except Exception as e:
            self.run_btn.setText("❌ 出现错误！")
            self.run_btn.setStyleSheet("background-color: #D32F2F; color: white;")
            print(f"执行失败: {str(e)}")

    def open_file_location(self, filepath):
        if platform.system() == "Windows":
            subprocess.run(['explorer', '/select,', os.path.normpath(filepath)])
        elif platform.system() == "Darwin":
            subprocess.run(['open', '-R', filepath])
        else:
            subprocess.run(['xdg-open', os.path.dirname(filepath)])

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton and event.pos().y() < 50: 
            self.dragPos = event.globalPosition().toPoint()

    def mouseMoveEvent(self, event):
        if self.dragPos and event.buttons() == Qt.LeftButton:
            self.move(self.pos() + event.globalPosition().toPoint() - self.dragPos)
            self.dragPos = event.globalPosition().toPoint()
            event.accept()

    def apply_stylesheet(self):
        qss = """
        #MainWidget { background-color: #2b2b2b; border-radius: 12px; border: 1px solid #404040; }
        QLineEdit { background-color: #1e1e1e; border: 1px solid #4a4a4a; border-radius: 6px; padding: 6px 12px; color: #ffffff; font-family: '微软雅黑'; font-size: 13px; }
        QLineEdit:focus { border: 1px solid #0078D7; }
        #BrowseBtn { background-color: #404040; color: #ffffff; border: none; border-radius: 6px; padding: 6px 15px; font-family: '微软雅黑'; }
        #BrowseBtn:hover { background-color: #505050; }
        #BrowseBtn:pressed { background-color: #303030; }
        #RunBtn { background-color: #0078D7; color: white; font-size: 14px; font-weight: bold; font-family: '微软雅黑'; border-radius: 8px; border: none; }
        #RunBtn:hover { background-color: #0060B0; }
        #RunBtn:pressed { background-color: #004A87; }
        #CloseBtn { background-color: transparent; color: #888888; font-size: 18px; font-weight: bold; border-radius: 15px; }
        #CloseBtn:hover { background-color: #E81123; color: white; }
        """
        self.setStyleSheet(qss)