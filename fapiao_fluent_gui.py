import sys
import os
import re
import json
import pdfplumber
from openpyxl import Workbook
from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QLabel, 
                            QLineEdit, QPushButton, QVBoxLayout, QHBoxLayout,
                            QFileDialog, QTextEdit, QProgressBar, QMessageBox)
from qfluentwidgets import (NavigationInterface, NavigationItemPosition, MessageBox, FluentWindow,
                            PrimaryPushButton, PushButton, LineEdit, TextEdit, ProgressBar,
                            setTheme, Theme, InfoBar, InfoBarPosition, ScrollArea,
                            ComboBox, CheckBox, FluentIcon as FIF)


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
"""z


class Workbench(ScrollArea):
    def __init__(self, parent=None):
        super().__init__(parent=parent)
        self.parent = parent
        self.setObjectName("Workbench")
        self.init_ui()

    def init_ui(self):
        self.view = QWidget()
        self.setWidget(self.view)
        self.setWidgetResizable(True)
        
        layout = QVBoxLayout(self.view)

        # 输入路径
        self.inputLine = LineEdit()
        inputBtn = PushButton(FIF.FOLDER, "选择发票文件夹")
        inputBtn.clicked.connect(self.parent.select_input)
        layout.addWidget(QLabel("输入文件夹："))
        layout.addWidget(self.inputLine)
        layout.addWidget(inputBtn)

        # 输出路径
        self.outputLine = LineEdit()
        outputBtn = PushButton(FIF.SAVE, "选择保存位置")
        outputBtn.clicked.connect(self.parent.select_output)
        layout.addWidget(QLabel("输出文件："))
        layout.addWidget(self.outputLine)
        layout.addWidget(outputBtn)

        # 进度条
        self.progressBar = ProgressBar()
        self.progressBar.setTextVisible(True)
        layout.addWidget(QLabel("处理进度："))
        layout.addWidget(self.progressBar)

        # 控制按钮
        controlLayout = QHBoxLayout()
        self.startBtn = PrimaryPushButton(FIF.PLAY, "开始处理")
        self.cancelBtn = PushButton(FIF.CANCEL, "取消")
        self.cancelBtn.setEnabled(False)
        controlLayout.addWidget(self.startBtn)
        controlLayout.addWidget(self.cancelBtn)
        layout.addLayout(controlLayout)

        # 日志显示
        self.logArea = TextEdit()
        self.logArea.setReadOnly(True)
        layout.addWidget(QLabel("处理日志："))
        layout.addWidget(self.logArea)

class Worker(QThread):
    progress_updated = pyqtSignal(int, int)
    result_ready = pyqtSignal(str)
    error_occurred = pyqtSignal(str, str)
    finished = pyqtSignal()

    def __init__(self, input_folder, output_file):
        super().__init__()
        self.input_folder = input_folder
        self.output_file = output_file
        self.cancel_flag = False

    def run(self):
        try:
            wb = Workbook()
            ws = wb.active
            headers = ["发票类型", "发票类型描述", "发票号码", "发票金额（不含税）", 
                       "发票金额（含税）", "开票日期", "购买方名称", "销售方名称"]
            ws.append(headers)

            pdf_files = [f for f in os.listdir(self.input_folder) 
                        if f.lower().endswith('.pdf')]
            total = len(pdf_files)
            processed = 0
            errors = []

            for idx, filename in enumerate(pdf_files):
                if self.cancel_flag:
                    break

                try:
                    pdf_path = os.path.join(self.input_folder, filename)
                    data = self.extract_data(pdf_path)
                    ws.append([data[col] for col in headers])
                    self.result_ready.emit(f"成功处理：{filename}")
                    processed += 1
                except Exception as e:
                    errors.append(filename)
                    self.error_occurred.emit(filename, str(e))

                self.progress_updated.emit(idx+1, total)

            wb.save(self.output_file)
            self.result_ready.emit(f"\n处理完成！成功：{processed}, 失败：{len(errors)}")
            if errors:
                self.result_ready.emit("失败文件：" + ", ".join(errors))
        except Exception as e:
            self.error_occurred.emit("全局错误", str(e))
        finally:
            self.finished.emit()

    # def load_pattern(file_path='pattern.json'):
    #     DEFAULT_PATTERN = {
    #         'invoice_code': r'发票号码[:：]\s*(\d+)',
    #         'date': r'开票日期[:：]\s*(\d{4}年\d{2}月\d{2}日|\d{8})',
    #         'buyer_tax_id': r'纳税人识别号[:：]\s*([A-Z0-9]+)',
    #         # 'seller_tax_id': r'销售方信息.*?纳税人识别号[:：]\s*([A-Z0-9]+)',
    #         'amount_excl_tax': r'合\s*计\s*¥([\d.]+)',
    #         'amount_incl_tax': r'（小写）\s*¥([\d.]+)'
    #     }
    #     try:
    #         if not os.path.exists(file_path):
    #             raise FileNotFoundError
            
    #         # 读取并解析JSON文件
    #         with open(file_path, "r", encoding="utf-8") as f:
    #             pattern = json.load(f)
                
    #             # 验证基础结构
    #             if not isinstance(pattern, dict):
    #                 raise ValueError("Invalid JSON structure")
                    
    #             return pattern
                
    #     except (FileNotFoundError, json.JSONDecodeError, ValueError) as e:
    #         print(f"使用默认模式 (原因: {str(e)})")
    #         return DEFAULT_PATTERN

    def extract_data(self, pdf_path):
        DEFAULT_PATTERN = {
            'invoice_code': r'发票号码[:：]\s*(\d+)',
            'date': r'开票日期[:：]\s*(\d{4}年\d{2}月\d{2}日|\d{8})',
            'buyer_tax_id': r'纳税人识别号[:：]\s*([A-Z0-9]+)',
            # 'seller_tax_id': r'销售方信息.*?纳税人识别号[:：]\s*([A-Z0-9]+)',
            'amount_excl_tax': r'合\s*计\s*¥([\d.]+)',
            'amount_incl_tax': r'（小写）\s*¥([\d.]+)',
            'seller_name': r'销\s*名称：\s*([\u4e00-\u9fa5a-zA-Z0-9（）]+)',
            'buyer_name': r'购\s*名称：\s*([\u4e00-\u9fa5a-zA-Z0-9（）]+)'
        }

        if not os.path.exists("pattern.json"):
            # 默认模式
            pattern = DEFAULT_PATTERN
        else:
            # 自定义模式
            with open("pattern.json", "r", encoding="utf-8") as f:
                pattern = json.load(f)

        # pattern = self.load_pattern()
        
        with pdfplumber.open(pdf_path) as pdf:
            text = "\n".join([page.extract_text() for page in pdf.pages])

        raw_date = re.search(pattern['date'], text).group(1)
        date = re.sub(r'\D', '', raw_date)[:8] if raw_date else ''

        data = {
            "发票类型": "100",
            "发票类型描述": "100-电子发票（专用发票）",
            # "发票代码": re.search(pattern['buyer_tax_id'], text, re.DOTALL).group(1),
            # "发票代码": "",
            # "销售方发票代码": re.search(pattern['seller_tax_id'], text, re.DOTALL).group(1),
            "发票号码": re.search(pattern['invoice_code'], text).group(1),
            # "校验码后六位": "",
            "发票金额（不含税）": float(re.search(pattern['amount_excl_tax'], text).group(1)),
            "发票金额（含税）": float(re.search(pattern['amount_incl_tax'], text).group(1)),
            "开票日期": int(date),
            "购买方名称": re.search(pattern['buyer_name'], text).group(1),
            "销售方名称": re.search(pattern['seller_name'], text).group(1)
        }
        return data

    def cancel(self):
        self.cancel_flag = True

class InvoiceProcessor(FluentWindow):
    def __init__(self):
        super().__init__()
        self.init_ui()
        self.worker = None

    def init_ui(self):
        setTheme(Theme.LIGHT)
        self.setWindowTitle("智能发票处理系统")
        self.resize(1000, 700)

        # 创建子界面
        self.workbench = Workbench(self)
        
        # 添加导航项
        self.addSubInterface(self.workbench, FIF.BOOK_SHELF, "工作台", FIF.BOOK_SHELF)
        
        # 连接信号
        self.connect_signals()

    def connect_signals(self):
        # 连接按钮信号
        self.workbench.startBtn.clicked.connect(self.start_processing)
        self.workbench.cancelBtn.clicked.connect(self.cancel_processing)
        
        # 更新路径显示
        self.workbench.inputLine.textChanged.connect(lambda: self.workbench.inputLine.setText(self.input_label.text()))
        self.workbench.outputLine.textChanged.connect(lambda: self.workbench.outputLine.setText(self.output_label.text()))

    def select_input(self):
        path = QFileDialog.getExistingDirectory(self, "选择发票文件夹")
        if path:
            self.input_label.setText(path)
            self.workbench.inputLine.setText(path)

    def select_output(self):
        path, _ = QFileDialog.getSaveFileName(
            self, "保存Excel文件", "", "Excel文件 (*.xlsx)")
        if path:
            self.output_label.setText(path)
            self.workbench.outputLine.setText(path)

    def start_processing(self):
        input_path = self.workbench.inputLine.text()
        output_path = self.workbench.outputLine.text()

        if not os.path.isdir(input_path):
            self.show_message("路径错误", "请选择有效的输入文件夹", FIF.ERROR)
            return
        if not output_path.endswith('.xlsx'):
            self.show_message("文件错误", "输出文件必须是.xlsx格式", FIF.ERROR)
            return

        self.workbench.startBtn.setEnabled(False)
        self.workbench.cancelBtn.setEnabled(True)
        self.workbench.logArea.clear()
        self.workbench.progressBar.setValue(0)

        self.worker = Worker(input_path, output_path)
        self.worker.progress_updated.connect(self.update_progress)
        self.worker.result_ready.connect(self.append_log)
        self.worker.error_occurred.connect(self.show_error)
        self.worker.finished.connect(self.process_finished)
        self.worker.start()

    def cancel_processing(self):
        if self.worker and self.worker.isRunning():
            self.worker.cancel()
            self.append_log("操作已取消")

    def update_progress(self, current, total):
        self.workbench.progressBar.setMaximum(total)
        self.workbench.progressBar.setValue(current)

    def append_log(self, message):
        self.workbench.logArea.append(message)

    def show_error(self, filename, error):
        self.workbench.logArea.append(f"<font color='red'>错误：{filename} - {error}</font>")

    def process_finished(self):
        self.workbench.startBtn.setEnabled(True)
        self.workbench.cancelBtn.setEnabled(False)
        if self.worker:
            self.worker.quit()
            self.worker = None

        self.show_message("处理完成", "发票处理已完成！", FIF.COMPLETED)

    def show_message(self, title, content, icon):
        InfoBar.new(
            icon=icon,
            title=title,
            content=content,
            orient=Qt.Horizontal,
            isClosable=True,
            position=InfoBarPosition.TOP_RIGHT,
            duration=2000,
            parent=self
        )

if __name__ == '__main__':
    app = QApplication(sys.argv)
    window = InvoiceProcessor()
    window.show()
    sys.exit(app.exec_())