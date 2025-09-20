import sys
import os
import re
import json
import pdfplumber
from openpyxl import Workbook
from PySide6.QtWidgets import (QApplication, QMainWindow, QWidget, QLabel,
                              QLineEdit, QPushButton, QVBoxLayout, QHBoxLayout,
                              QFileDialog, QTextEdit, QProgressBar, QMessageBox)
from PySide6.QtCore import Qt, QThread, Signal
from PySide6.QtGui import QDragEnterEvent, QDropEvent
import fitz  # PyMuPDF，用于分割和保存PDF
from collections import defaultdict



# 在原有代码基础上新增SplitWorker类，并修改主逻辑
class SplitWorker(QThread):
    progress_updated = Signal(int, int)
    result_ready = Signal(str)
    error_occurred = Signal(str, str)
    finished = Signal(str)  # 传递拆分后的文件夹路径
    progress_signal = Signal(int)

    def __init__(self, input_folder, output_subdir="_split"):
        super().__init__()
        self.input_folder = input_folder
        self.output_subdir = output_subdir
        self.cancel_flag = False

    def run(self):
        output_dir = os.path.join(self.input_folder, self.output_subdir)
        try:
            os.makedirs(output_dir, exist_ok=True)
            
            # 获取需要处理的PDF文件列表
            pdf_files = [f for f in os.listdir(self.input_folder)
                        if f.lower().endswith('.pdf')]
            total = len(pdf_files)
            
            for idx, filename in enumerate(pdf_files):
                if self.cancel_flag:
                    break
                
                self.result_ready.emit(f"正在拆分文件：{filename}")
                try:
                    self._split_pdf(filename, output_dir)
                    self.progress_updated.emit(idx+1, total)
                except Exception as e:
                    self.error_occurred.emit(filename, str(e))
            
            self.finished.emit(output_dir)
        except Exception as e:
            self.error_occurred.emit("拆分阶段错误", str(e))
            self.finished.emit("")

    def _split_pdf(self, filename, output_dir):
        input_path = os.path.join(self.input_folder, filename)
        
        # 使用pdfplumber解析内容
        with pdfplumber.open(input_path) as pdf:
            invoice_map = defaultdict(list)
            pattern = re.compile(r'发票号码[:：]\s*(\d+)', re.M)
            
            for page_num, page in enumerate(pdf.pages):
                if self.cancel_flag:
                    return
                
                text = page.extract_text() or ""
                if match := pattern.search(text):
                    inv_no = match.group(1)
                    invoice_map[inv_no].append(page_num)
        
        # 使用PyMuPDF进行实际拆分
        doc = fitz.open(input_path)
        for inv_no, pages in invoice_map.items():
            output_path = os.path.join(output_dir, f"{inv_no}.pdf")
            self._save_single_invoice(doc, pages, output_path)
        doc.close()

    def _save_single_invoice(self, doc, pages, output_path):
        new_doc = fitz.open()
        for pg in sorted(pages):
            new_doc.insert_pdf(doc, from_page=pg, to_page=pg)
        new_doc.save(output_path)
        new_doc.close()

    def cancel(self):
        self.cancel_flag = True


class ProcessWorker(QThread):
    progress_updated = Signal(int, int)       # 修改点：pyqtSignal -> Signal
    result_ready = Signal(str)
    error_occurred = Signal(str, str)
    finished = Signal()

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
            # Bug 修复：确保 ws 是一个有效的 Worksheet 对象，避免 'None' 没有 "append" 属性的错误
            if ws:
                ws.append(headers)
            # else:
            #     print("错误：工作表对象为空，无法添加表头。")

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
                        if data:
                            ws.append([data[col] for col in headers])
                        # ws.append([data[col] for col in headers])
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

    def extract_data(self, pdf_path):
        try:
            with pdfplumber.open(pdf_path) as pdf:
                # 具体的数据提取逻辑
                pass
        except Exception as e:
            print(f"Error extracting data from {pdf_path}: {e}")
            return None

        DEFAULT_PATTERN = {
            'invoice_code': r'发票号码[:：]\s*(\d+)',
            'date': r'开票日期[:：]\s*(\d{4}年\s*\d{2}月\s*\d{2}日|\d{8})',
            'buyer_tax_id': r'纳税人识别号[:：]\s*([A-Z0-9]+)',
            'amount_excl_tax': r'合\s*计\s*¥([\d.]+)',
            'amount_incl_tax': r'（小写）\s*¥([\d.]+)',
            'seller_name': r'销[售方\s]*名称[：:]\s*([\u4e00-\u9fa5a-zA-Z0-9（）()\s]+?)(?=\s*买)',
            'buyer_name': r'购[买方\s]*名称[：:]\s*([\u4e00-\u9fa5a-zA-Z0-9（）()\s]+?)(?=\s*销)'
        }

        if not os.path.exists("pattern.json"):
            pattern = DEFAULT_PATTERN
        else:
            with open("pattern.json", "r", encoding="utf-8") as f:
                pattern = json.load(f)
        
        with pdfplumber.open(pdf_path) as pdf:
            text = "\n".join([page.extract_text() for page in pdf.pages])

        match = re.search(pattern['date'], text)
        raw_date = match.group(1) if match else None
        date = re.sub(r'\D', '', raw_date)[:8] if raw_date else ''

        data = {
            "发票类型": "100",
            "发票类型描述": "100-电子发票（专用发票）",
            "发票号码": re.search(pattern['invoice_code'], text).group(1),
            "发票金额（不含税）": float(re.search(pattern['amount_excl_tax'], text).group(1)),
            "发票金额（含税）": float(re.search(pattern['amount_incl_tax'], text).group(1)),
            "开票日期": int(date),
            "购买方名称": re.search(pattern['buyer_name'], text).group(1).replace(" ", ""),
            "销售方名称": re.search(pattern['seller_name'], text).group(1).replace(" ", "")
        }
        return data

    def cancel(self):
        self.cancel_flag = True

# 修改GUI控制逻辑
class InvoiceProcessor(QMainWindow):
    def __init__(self):
        super().__init__()
        self.init_ui()
        self.split_worker = None
        self.process_worker = None

    def init_ui(self):
        self.setWindowTitle("发票处理系统")
        self.setGeometry(300, 300, 800, 600)

        # 主控件
        main_widget = QWidget()
        self.setCentralWidget(main_widget)
        layout = QVBoxLayout()
        layout.setContentsMargins(20, 20, 20, 20)
        layout.setSpacing(15)

        # 输入路径选择
        input_group = QHBoxLayout()
        self.input_label = QLineEdit()
        self.input_label.setPlaceholderText("拖放文件夹或文件到这里...")
        self.input_label.setMinimumHeight(50)
        self.input_label.setStyleSheet("""
            QLineEdit {
                font-size: 14px;
                padding: 6px;
                border: 2px solid #CBD5E0;
                border-radius: 4px;
            }
            QLineEdit:hover { border-color: #93C5FD; }
        """)
        input_btn = QPushButton("选择发票文件夹")
        input_btn.setFixedSize(150, 50)
        input_btn.clicked.connect(self.select_input)
        input_group.addWidget(self.input_label, stretch=4)
        input_group.addWidget(input_btn, stretch=1)
        input_group.setSpacing(10)

        # 拖拽支持
        self.setAcceptDrops(True)
        self.input_label.setAcceptDrops(True)
        self.input_label.dragEnterEvent = self.drag_enter_event
        self.input_label.dropEvent = self.drop_event
        self.input_label.textChanged.connect(self.update_output_path)

        # 输出路径选择
        output_group = QHBoxLayout()
        self.output_label = QLineEdit()
        self.output_label.setMinimumHeight(50)
        self.output_label.setStyleSheet("""
            QLineEdit {
                font-size: 14px;
                padding: 6px;
                border: 2px solid #CBD5E0;
                border-radius: 4px;
            }
        """)
        output_btn = QPushButton("选择保存位置")
        output_btn.setFixedSize(150, 50)
        output_btn.clicked.connect(self.select_output)
        output_group.addWidget(self.output_label, stretch=4)
        output_group.addWidget(output_btn, stretch=1)
        output_group.setSpacing(10)

        # 控制按钮
        control_group = QHBoxLayout()
        self.start_btn = QPushButton("开始处理")
        self.start_btn.clicked.connect(self.start_processing)
        self.cancel_btn = QPushButton("取消")
        self.cancel_btn.clicked.connect(self.cancel_processing)
        exit_btn = QPushButton("退出")
        exit_btn.clicked.connect(self.close)
        self.cancel_btn.setEnabled(False)
        control_group.addWidget(self.start_btn)
        control_group.addWidget(self.cancel_btn)
        control_group.addWidget(exit_btn)

        # 进度条
        self.progress = QProgressBar()
        self.progress.setAlignment(Qt.AlignmentFlag.AlignCenter)  # 修改点：Qt.AlignCenter -> Qt.AlignmentFlag.AlignCenter

        # 日志显示
        self.log = QTextEdit()
        self.log.setReadOnly(True)

        # 布局组装
        layout.addLayout(input_group)
        layout.addLayout(output_group)
        layout.addLayout(control_group)
        layout.addWidget(self.progress)
        layout.addWidget(self.log)
        main_widget.setLayout(layout)

        # 底部信息栏
        footer_layout = QHBoxLayout()
        footer_layout.addStretch()
        
        # 添加GitHub信息按钮
        self.info_btn = QPushButton("ℹ️")
        self.info_btn.setFixedSize(30, 30)
        self.info_btn.setToolTip("查看作者GitHub")
        self.info_btn.setStyleSheet("""
            QPushButton {
                font-size: 16px;
                border: none;
                background: transparent;
            }
            QPushButton:hover {
                color: #4299E1;
            }
        """)
        self.info_btn.clicked.connect(self.show_github_info)
        footer_layout.addWidget(self.info_btn)
        
        layout.addLayout(footer_layout)
        main_widget.setLayout(layout)

    def show_github_info(self):
        msg_box = QMessageBox(self)
        msg_box.setWindowTitle("关于作者")
        msg_box.setTextFormat(Qt.TextFormat.RichText)
        msg_box.setText(
            '<p>欢迎访问我的GitHub主页！</p>'
            '<p>GitHub地址: <a href="https://github.com/Richardlsq">https://github.com/Richardlsq</a></p>'
        )
        msg_box.setStandardButtons(QMessageBox.StandardButton.Ok)
        msg_box.exec()

    def drag_enter_event(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def drop_event(self, event: QDropEvent):
        urls = event.mimeData().urls()
        if urls:
            path = urls[0].toLocalFile()
            if os.path.isfile(path):
                path = os.path.dirname(path)
            self.input_label.setText(path)
            event.acceptProposedAction()

    def update_output_path(self):
        input_path = self.input_label.text()
        if input_path and os.path.isdir(input_path):
            self.output_label.setText(os.path.join(input_path, "发票数据.xlsx"))

    def select_input(self):
        if path := QFileDialog.getExistingDirectory(self, "选择发票文件夹"):
            self.input_label.setText(path)

    def select_output(self):
        default_dir = self.input_label.text() if os.path.isdir(self.input_label.text()) else os.getcwd()
        default_path = os.path.join(default_dir, "发票数据.xlsx")
        if path := QFileDialog.getSaveFileName(
            self, "保存Excel文件", default_path, "Excel文件 (*.xlsx)")[0]:
            self.output_label.setText(path)

    def start_processing(self):
        input_path = self.input_label.text()
        output_path = self.output_label.text()

        if not os.path.isdir(input_path):
            QMessageBox.warning(self, "路径错误", "请选择有效的输入文件夹")
            return
        if not output_path.endswith('.xlsx'):
            QMessageBox.warning(self, "文件错误", "输出文件必须是.xlsx格式")
            return
        
        # 先启动拆分流程
        self.start_btn.setEnabled(False)
        self.cancel_btn.setEnabled(True)
        self.log.clear()
        self.progress.setValue(0)
        
        self.split_worker = SplitWorker(input_path)
        self.split_worker.result_ready.connect(self.log.append)
        self.split_worker.error_occurred.connect(
            lambda f,e: self.log.append(f"<font color='red'>拆分错误：{f} - {e}</font>"))
        self.split_worker.progress_updated.connect(
            lambda c,t: self.progress.setValue(int(c/t*50)))  # 拆分占50%进度
        self.split_worker.finished.connect(self.on_split_finished)
        self.split_worker.start()

    def on_split_finished(self, split_folder):
        if not split_folder:
            self.process_finished()
            self.log.append("\n没有拆分文件，处理结束")
            return
        
        # 拆分完成后启动处理流程
        self.log.append("\n开始处理拆分后的发票...")
        self.process_worker = ProcessWorker(split_folder, self.output_label.text())
        self.process_worker.result_ready.connect(self.log.append)
        self.process_worker.error_occurred.connect(
            lambda f,e: self.log.append(f"<font color='red'>处理错误：{f} - {e}</font>"))
        self.process_worker.progress_updated.connect(
            lambda c,t: self.progress.setValue(50 + int(c/t*50)))  # 处理占50%进度
        self.process_worker.finished.connect(self.process_finished)
        self.process_worker.start()

    def cancel_processing(self):
        if self.split_worker and self.split_worker.isRunning():
            self.split_worker.cancel()
        if self.process_worker and self.process_worker.isRunning():
            self.process_worker.cancel()
        self.log.append("操作已取消")

    def process_finished(self):
        # 清理工作线程
        if self.split_worker:
            self.split_worker.quit()
            self.split_worker.wait()
        if self.process_worker:
            self.process_worker.quit()
            self.process_worker.wait()
            
        self.start_btn.setEnabled(True)
        self.cancel_btn.setEnabled(False)
        self.progress.setValue(100)
        # 添加一个空的字符串作为父窗口的标题参数
        # Bug 修复：将原有的空字符串替换为 QMessageBox.StandardButton.Ok
        # QMessageBox.information(self, "完成", "发票处理已完成！")
    
    def closeEvent(self, event):
        if (self.process_worker and self.process_worker.isRunning()) or (self.split_worker and self.split_worker.isRunning()):
            reply = QMessageBox.question(
                self, '退出确认',
                '处理正在进行中，确定要退出吗？',
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No  # 修改点：QMessageBox.Yes -> QMessageBox.StandardButton.Yes
            )
            if reply == QMessageBox.StandardButton.Yes:
                if self.process_worker is not None:
                    self.process_worker.cancel()
                if self.split_worker is not None:
                    self.split_worker.cancel()

                if self.process_worker is not None:
                    self.process_worker.wait()
                if self.split_worker is not None:
                    self.split_worker.wait()
                event.accept()
            else:
                event.ignore()
        else:
            event.accept()


if __name__ == '__main__':
    app = QApplication(sys.argv)
    window = InvoiceProcessor()
    window.show()
    sys.exit(app.exec())