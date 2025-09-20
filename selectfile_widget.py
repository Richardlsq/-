import sys
import os
from pathlib import Path
from PyQt5.QtWidgets import (
    QApplication,
    QWidget,
    QVBoxLayout,
    QPushButton,
    QLabel,
    QFileDialog,
    QListWidget,
    QListWidgetItem,
    QHBoxLayout,
    QSizePolicy,
)
from PyQt5.QtGui import QIcon
from PyQt5.QtCore import Qt, pyqtSignal
from qfluentwidgets import (
    PrimaryPushButton,
    PrimaryToolButton,
    FluentIcon as FI,
    setCustomStyleSheet,
    ScrollArea,
    ListWidget,
)

DELETE_BUTTON_QSS = """
PushButton {
    /* Tailwind base styles */
    background-color: #3B82F6; /* bg-blue-500 */
    color: #FFFFFF; /* text-white */
    font-size: 14px; /* text-base */
    font-weight: 500; /* font-medium */
    padding: 8px 16px; /* px-4 py-2 */
    border: none;
    border-radius: 4px; /* rounded-md */
}

PushButton:hover {
    /* Tailwind hover styles */
    background-color: #2563EB; /* hover:bg-blue-600 */
}

PushButton:pressed {
    /* Tailwind active styles */
    background-color: #1D4ED8; /* active:bg-blue-700 */
}

PushButton:disabled {
    /* Tailwind disabled styles */
    background-color: #9CA3AF; /* bg-gray-400 */
    color: #D1D5DB; /* text-gray-300 */
}
"""


class SelectFileWidget(QWidget):
    qa_files_selected = pyqtSignal(list)
    files_changed = pyqtSignal(list)

    def __init__(self, allowed_extensions=None, max_files=5, closeable=True):
        super().__init__()

        self.setWindowTitle("选择文件")
        # self.setWindowIcon(QIcon('./assets/icons/logo.png'))
        self.setAcceptDrops(True)  # 允许拖拽文件

        # 初始化允许的文件后缀
        if allowed_extensions is None:
            # 如果未传递，使用默认的文件类型
            self.allowed_extensions = ['.pdf', '.docx', '.md']
        else:
            self.allowed_extensions = allowed_extensions

        # 初始化允许上传的最大文件数
        self.max_files = max_files

        # 设置布局
        layout = QVBoxLayout()

        # 文件显示区域
        self.label = QLabel("拖拽文件到这里或点击选择文件")
        self.label.setAlignment(Qt.AlignCenter)
        self.label.setStyleSheet("border: 2px dashed #aaa; padding: 20px;")
        layout.addWidget(self.label)

        # 文件列表展示区域
        self.file_list_widget = ListWidget()
        self.file_list_widget.setVisible(False)
        self.file_list_widget.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Minimum)
        layout.addWidget(self.file_list_widget)

        # 文件路径
        self.selected_files = []  # 存储已选的文件路径
        self.closeable = closeable

        if self.closeable:
            self.close_button = PrimaryPushButton(
                text="确认", icon=FI.COMPLETED
            )
            self.close_button.clicked.connect(self.on_button_clicked)
            self.close_button.setDisabled(True)
            button_layout = QHBoxLayout()
            button_layout.addStretch()
            button_layout.addWidget(self.close_button)
            button_layout.addStretch()
            layout.addLayout(button_layout)

        # 设置布局
        self.setLayout(layout)
        self.resize(640, 480)

    def dragEnterEvent(self, event):
        """处理拖拽进入事件"""
        if event.mimeData().hasUrls():
            file_paths = [url.toLocalFile() for url in event.mimeData().urls()]
            # 检查新拖拽文件数是否会超过最大文件限制
            if len(self.selected_files) + len(file_paths) <= self.max_files:
                event.acceptProposedAction()
            else:
                self.label.setText(f"最多只能上传 {self.max_files} 个文件")
                event.ignore()
        else:
            event.ignore()

    def dropEvent(self, event):
        """处理文件拖放事件"""
        file_paths = [url.toLocalFile() for url in event.mimeData().urls()]
        if len(self.selected_files) + len(file_paths) <= self.max_files:
            for file_path in file_paths:
                if self.is_valid_file_type(file_path):
                    self.add_file_to_list(file_path)
                    self.label.setText("选择成功")
                else:
                    self.label.setText("不支持的文件类型")
        else:
            print(self.selected_files, file_paths)
            self.label.setText(f"最多只能上传 {self.max_files} 个文件")

    def mousePressEvent(self, event):
        """点击区域时打开文件选择器"""
        if event.button() == Qt.LeftButton:
            self.open_file_dialog()

    def open_file_dialog(self):
        """打开文件选择对话框"""
        file_dialog = QFileDialog(self)
        # 构建过滤器
        extensions_filter = " ".join(
            [f"*{ext.lower()}" for ext in self.allowed_extensions]
        )
        file_dialog.setNameFilter(f"Allowed Files ({extensions_filter})")
        file_dialog.setFileMode(QFileDialog.ExistingFiles)  # 允许多选文件

        # file_dialog.selectNameFilter("All Files (*)")

        if file_dialog.exec():
            selected_files = file_dialog.selectedFiles()

            # 检查新选择文件数是否会超过最大文件限制
            if len(self.selected_files) + len(selected_files) <= self.max_files:
                for file_path in selected_files:
                    if self.is_valid_file_type(file_path):
                        self.add_file_to_list(file_path)
                        self.label.setText("选择成功")
                    else:
                        self.label.setText("不支持的文件类型")
            else:
                self.label.setText(f"最多只能上传 {self.max_files} 个文件")

    def is_valid_file_type(self, file_path):
        """检查文件是否是支持的类型"""
        if self.allowed_extensions == ['.*']:
            return True
        _, ext = os.path.splitext(file_path)
        return ext.lower() in [ext.lower() for ext in self.allowed_extensions]

    def add_file_to_list(self, file_path):
        """将文件添加到文件列表中"""
        if len(self.selected_files) < self.max_files:
            if file_path not in self.selected_files:
                self.selected_files.append(file_path)

                # 创建一个自定义小部件，包含文件名和删除按钮
                file_item_widget = QWidget()
                file_layout = QHBoxLayout()

                file_label = QLabel(os.path.basename(file_path))  # 显示文件名
                delete_button = PrimaryToolButton(FI.DELETE)  # 删除按钮
                setCustomStyleSheet(delete_button, DELETE_BUTTON_QSS, DELETE_BUTTON_QSS)

                file_layout.addWidget(file_label)
                file_layout.addWidget(delete_button)
                file_item_widget.setLayout(file_layout)

                # 添加到 QListWidget
                list_item = QListWidgetItem(self.file_list_widget)
                list_item.setSizeHint(file_item_widget.sizeHint())
                self.file_list_widget.addItem(list_item)
                self.file_list_widget.setItemWidget(list_item, file_item_widget)

                # 绑定删除按钮的事件
                delete_button.clicked.connect(
                    lambda: self.delete_file(file_path, list_item)
                )

                # 动态调整列表的高度
                self.adjust_list_widget_height()

                # 显示文件列表
                self.file_list_widget.setVisible(True)

                self.files_changed.emit(self.selected_files)
        self.close_button.setEnabled(True)

    def delete_file(self, file_path, list_item):
        """从列表中删除文件"""
        if file_path in self.selected_files:
            self.selected_files.remove(file_path)
            self.file_list_widget.takeItem(self.file_list_widget.row(list_item))

            # 动态调整列表的高度
            self.adjust_list_widget_height()

            # 如果没有文件，隐藏文件列表
            if not self.selected_files:
                self.file_list_widget.setVisible(False)
            
            self.files_changed.emit(self.selected_files)
        if len(self.selected_files) == 0:
            self.close_button.setDisabled(True)
            
    def adjust_list_widget_height(self):
        """根据文件数量调整列表高度"""
        num_items = self.file_list_widget.count()
        item_height = self.file_list_widget.sizeHintForRow(0) if num_items > 0 else 0
        spacing = (
            self.file_list_widget.spacing() * (num_items - 1) if num_items > 0 else 0
        )
        total_height = item_height * num_items + spacing

        # 设置高度限制，避免过度扩展
        max_height = 200  # 最大高度
        self.file_list_widget.setMaximumHeight(min(total_height, max_height))

    def on_button_clicked(self):
        if self.selected_files:
            print("确认上传的文件路径：")
            for file_path in self.selected_files:
                print(file_path)
            self.close()  # 关闭窗口
            self.qa_files_selected.emit(self.selected_files)
        else:
            self.label.setText("请先选择一个文件")


if __name__ == "__main__":
    app = QApplication(sys.argv)

    # 允许的文件类型可以在这里传递，最大文件数设为 3
    allowed_extensions = ['.pdf', '.docx', '.txt']
    max_files = 100
    widget = SelectFileWidget(allowed_extensions, max_files)
    widget.resize(400, 300)
    widget.show()

    sys.exit(app.exec())
