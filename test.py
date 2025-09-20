class InvoiceProcessor(QMainWindow):
    def __init__(self):
        super().__init__()
        self.init_ui()
        self.worker = None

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

        self.start_btn.setEnabled(False)
        self.cancel_btn.setEnabled(True)
        self.log.clear()
        self.progress.setValue(0)

        self.worker = Worker(input_path, output_path)
        self.worker.progress_updated.connect(self.update_progress)
        self.worker.result_ready.connect(self.log.append)
        self.worker.error_occurred.connect(lambda f, e: self.log.append(f"<font color='red'>错误：{f} - {e}</font>"))
        self.worker.finished.connect(self.process_finished)
        self.worker.start()

    def cancel_processing(self):
        if self.worker and self.worker.isRunning():
            self.worker.cancel()
            self.log.append("操作已取消")

    def update_progress(self, current, total):
        self.progress.setMaximum(total)
        self.progress.setValue(current)

    def process_finished(self):
        self.start_btn.setEnabled(True)
        self.cancel_btn.setEnabled(False)
        if self.worker:
            self.worker.quit()
            self.worker.wait()
            self.worker = None
        QMessageBox.information(self, "完成", "发票处理已完成！")

    def closeEvent(self, event):
        if self.worker and self.worker.isRunning():
            reply = QMessageBox.question(
                self, '退出确认',
                '处理正在进行中，确定要退出吗？',
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No  # 修改点：QMessageBox.Yes -> QMessageBox.StandardButton.Yes
            )
            if reply == QMessageBox.StandardButton.Yes:
                self.worker.cancel()
                self.worker.wait()
                event.accept()
            else:
                event.ignore()
        else:
            event.accept()