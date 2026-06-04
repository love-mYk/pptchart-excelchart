import sys
import os
import threading
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QFileDialog, QTextEdit, QProgressBar,
    QFrame, QSizePolicy
)
from PyQt6.QtCore import Qt, QThread, pyqtSignal, QPropertyAnimation, QEasingCurve, QTimer
from PyQt6.QtGui import QFont, QDragEnterEvent, QDropEvent, QPalette, QColor, QIcon

# Import core logic
from excel import make_ppt_chart_to_excel


class ConvertWorker(QThread):
    log_signal = pyqtSignal(str)
    done_signal = pyqtSignal(bool, str)

    def __init__(self, pptx_path, output_path):
        super().__init__()
        self.pptx_path = pptx_path
        self.output_path = output_path

    def run(self):
        import io
        import contextlib

        class Emitter(io.StringIO):
            def __init__(self, signal):
                super().__init__()
                self.signal = signal
            def write(self, text):
                if text.strip():
                    self.signal.emit(text)

        emitter = Emitter(self.log_signal)
        try:
            with contextlib.redirect_stdout(emitter):
                make_ppt_chart_to_excel(self.pptx_path, self.output_path)
            self.done_signal.emit(True, self.output_path)
        except Exception as e:
            self.done_signal.emit(False, str(e))


class DropZone(QFrame):
    file_dropped = pyqtSignal(str)

    def __init__(self):
        super().__init__()
        self.setAcceptDrops(True)
        self.setMinimumHeight(160)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self._setup_ui()
        self._file_path = None

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.setSpacing(8)

        self.icon_label = QLabel("📊")
        self.icon_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.icon_label.setStyleSheet("font-size: 38px; background: transparent; border: none;")

        self.main_label = QLabel("拖入 PPTX 文件，或点击选择")
        self.main_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.main_label.setStyleSheet("""
            color: #94a3b8;
            font-size: 14px;
            font-weight: 500;
            background: transparent;
            border: none;
        """)

        self.sub_label = QLabel("支持 .pptx 格式")
        self.sub_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.sub_label.setStyleSheet("""
            color: #475569;
            font-size: 11px;
            background: transparent;
            border: none;
        """)

        layout.addWidget(self.icon_label)
        layout.addWidget(self.main_label)
        layout.addWidget(self.sub_label)

        self.setStyleSheet("""
            DropZone {
                border: 2px dashed #334155;
                border-radius: 12px;
                background-color: #0f172a;
            }
            DropZone:hover {
                border-color: #38bdf8;
                background-color: #0c1a2e;
            }
        """)

    def set_file(self, path):
        self._file_path = path
        name = os.path.basename(path)
        self.icon_label.setText("✅")
        self.main_label.setText(name)
        self.main_label.setStyleSheet("""
            color: #38bdf8;
            font-size: 13px;
            font-weight: 600;
            background: transparent;
            border: none;
        """)
        self.sub_label.setText(path)
        self.sub_label.setStyleSheet("""
            color: #64748b;
            font-size: 10px;
            background: transparent;
            border: none;
        """)
        self.setStyleSheet("""
            DropZone {
                border: 2px solid #0ea5e9;
                border-radius: 12px;
                background-color: #071828;
            }
        """)

    def reset(self):
        self._file_path = None
        self.icon_label.setText("📊")
        self.main_label.setText("拖入 PPTX 文件，或点击选择")
        self.main_label.setStyleSheet("""
            color: #94a3b8;
            font-size: 14px;
            font-weight: 500;
            background: transparent;
            border: none;
        """)
        self.sub_label.setText("支持 .pptx 格式")
        self.sub_label.setStyleSheet("""
            color: #475569;
            font-size: 11px;
            background: transparent;
            border: none;
        """)
        self.setStyleSheet("""
            DropZone {
                border: 2px dashed #334155;
                border-radius: 12px;
                background-color: #0f172a;
            }
            DropZone:hover {
                border-color: #38bdf8;
                background-color: #0c1a2e;
            }
        """)

    def mousePressEvent(self, event):
        path, _ = QFileDialog.getOpenFileName(
            self, "选择 PPTX 文件", "", "PowerPoint 文件 (*.pptx)"
        )
        if path:
            self.set_file(path)
            self.file_dropped.emit(path)

    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            urls = event.mimeData().urls()
            if urls and urls[0].toLocalFile().lower().endswith('.pptx'):
                event.acceptProposedAction()
                self.setStyleSheet("""
                    DropZone {
                        border: 2px solid #38bdf8;
                        border-radius: 12px;
                        background-color: #071828;
                    }
                """)

    def dragLeaveEvent(self, event):
        if not self._file_path:
            self.reset()

    def dropEvent(self, event: QDropEvent):
        urls = event.mimeData().urls()
        if urls:
            path = urls[0].toLocalFile()
            if path.lower().endswith('.pptx'):
                self.set_file(path)
                self.file_dropped.emit(path)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.pptx_path = None
        self.worker = None
        self.setWindowTitle("PPT 图表 → Excel 提取工具")
        self.setMinimumSize(620, 580)
        self.resize(660, 620)
        self._setup_ui()
        self._apply_theme()

    def _apply_theme(self):
        self.setStyleSheet("""
            QMainWindow {
                background-color: #080f1a;
            }
            QWidget#central {
                background-color: #080f1a;
            }
        """)

    def _setup_ui(self):
        central = QWidget()
        central.setObjectName("central")
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(28, 24, 28, 24)
        root.setSpacing(16)

        # ── Header ──
        header = QVBoxLayout()
        header.setSpacing(4)
        title = QLabel("PPT → Excel")
        title.setStyleSheet("""
            color: #f1f5f9;
            font-size: 26px;
            font-weight: 700;
            font-family: 'Segoe UI', 'Microsoft YaHei', sans-serif;
            letter-spacing: -0.5px;
        """)
        subtitle = QLabel("从 PowerPoint 中提取图表数据，输出为可编辑的 Excel 文件")
        subtitle.setStyleSheet("""
            color: #64748b;
            font-size: 12px;
            font-family: 'Segoe UI', 'Microsoft YaHei', sans-serif;
        """)
        header.addWidget(title)
        header.addWidget(subtitle)
        root.addLayout(header)

        # ── Divider ──
        divider = QFrame()
        divider.setFrameShape(QFrame.Shape.HLine)
        divider.setStyleSheet("background: #1e293b; border: none; max-height: 1px;")
        root.addWidget(divider)

        # ── Drop Zone ──
        self.drop_zone = DropZone()
        self.drop_zone.file_dropped.connect(self._on_file_selected)
        root.addWidget(self.drop_zone)

        # ── Output path row ──
        out_row = QHBoxLayout()
        out_label = QLabel("输出目录")
        out_label.setStyleSheet("color: #64748b; font-size: 11px; font-family: 'Segoe UI', 'Microsoft YaHei';")
        self.out_path_label = QLabel("与源文件相同目录")
        self.out_path_label.setStyleSheet("color: #475569; font-size: 11px; font-family: 'Segoe UI', 'Microsoft YaHei';")
        self.out_path_label.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        self.change_out_btn = QPushButton("更改")
        self.change_out_btn.setFixedWidth(54)
        self.change_out_btn.setFixedHeight(24)
        self.change_out_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.change_out_btn.setStyleSheet("""
            QPushButton {
                background: #1e293b;
                color: #94a3b8;
                border: 1px solid #334155;
                border-radius: 5px;
                font-size: 11px;
                font-family: 'Segoe UI', 'Microsoft YaHei';
            }
            QPushButton:hover { background: #273548; color: #cbd5e1; }
        """)
        self.change_out_btn.clicked.connect(self._choose_output_dir)
        out_row.addWidget(out_label)
        out_row.addWidget(self.out_path_label)
        out_row.addWidget(self.change_out_btn)
        root.addLayout(out_row)
        self._custom_output_dir = None

        # ── Convert Button ──
        self.convert_btn = QPushButton("开始转换")
        self.convert_btn.setFixedHeight(46)
        self.convert_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.convert_btn.setEnabled(False)
        self.convert_btn.setStyleSheet("""
            QPushButton {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 #0369a1, stop:1 #0284c7);
                color: #f0f9ff;
                border: none;
                border-radius: 10px;
                font-size: 15px;
                font-weight: 600;
                font-family: 'Segoe UI', 'Microsoft YaHei', sans-serif;
                letter-spacing: 0.5px;
            }
            QPushButton:hover {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 #0284c7, stop:1 #0ea5e9);
            }
            QPushButton:disabled {
                background: #1e293b;
                color: #475569;
            }
            QPushButton:pressed {
                background: #075985;
            }
        """)
        self.convert_btn.clicked.connect(self._start_convert)
        root.addWidget(self.convert_btn)

        # ── Progress ──
        self.progress = QProgressBar()
        self.progress.setRange(0, 0)
        self.progress.setFixedHeight(4)
        self.progress.setVisible(False)
        self.progress.setStyleSheet("""
            QProgressBar {
                background: #1e293b;
                border: none;
                border-radius: 2px;
            }
            QProgressBar::chunk {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 #0ea5e9, stop:1 #38bdf8);
                border-radius: 2px;
            }
        """)
        root.addWidget(self.progress)

        # ── Log ──
        log_label = QLabel("转换日志")
        log_label.setStyleSheet("color: #475569; font-size: 11px; font-family: 'Segoe UI', 'Microsoft YaHei';")
        root.addWidget(log_label)

        self.log_box = QTextEdit()
        self.log_box.setReadOnly(True)
        self.log_box.setMinimumHeight(130)
        self.log_box.setStyleSheet("""
            QTextEdit {
                background: #0a1628;
                color: #64748b;
                border: 1px solid #1e293b;
                border-radius: 8px;
                padding: 10px 12px;
                font-family: 'Cascadia Code', 'Consolas', 'Courier New', monospace;
                font-size: 12px;
                line-height: 1.5;
            }
            QScrollBar:vertical {
                background: #0f172a;
                width: 6px;
                border-radius: 3px;
            }
            QScrollBar::handle:vertical {
                background: #334155;
                border-radius: 3px;
            }
        """)
        self.log_box.setPlaceholderText("等待转换...")
        root.addWidget(self.log_box)

        # ── Status bar ──
        self.status_label = QLabel("就绪")
        self.status_label.setStyleSheet("""
            color: #334155;
            font-size: 11px;
            font-family: 'Segoe UI', 'Microsoft YaHei';
        """)
        root.addWidget(self.status_label)

    def _on_file_selected(self, path):
        self.pptx_path = path
        self.convert_btn.setEnabled(True)
        self.status_label.setText(f"已选择：{os.path.basename(path)}")
        self.status_label.setStyleSheet("color: #38bdf8; font-size: 11px; font-family: 'Segoe UI', 'Microsoft YaHei';")

    def _choose_output_dir(self):
        d = QFileDialog.getExistingDirectory(self, "选择输出目录")
        if d:
            self._custom_output_dir = d
            self.out_path_label.setText(d)
            self.out_path_label.setStyleSheet("color: #94a3b8; font-size: 11px; font-family: 'Segoe UI', 'Microsoft YaHei';")

    def _start_convert(self):
        if not self.pptx_path:
            return

        out_dir = self._custom_output_dir or os.path.dirname(self.pptx_path)
        name = os.path.splitext(os.path.basename(self.pptx_path))[0]
        output_path = os.path.join(out_dir, f"{name}_chart_with_data.xlsx")

        self.log_box.clear()
        self.convert_btn.setEnabled(False)
        self.progress.setVisible(True)
        self.status_label.setText("正在转换...")
        self.status_label.setStyleSheet("color: #fbbf24; font-size: 11px; font-family: 'Segoe UI', 'Microsoft YaHei';")

        self.worker = ConvertWorker(self.pptx_path, output_path)
        self.worker.log_signal.connect(self._append_log)
        self.worker.done_signal.connect(self._on_done)
        self.worker.start()

    def _append_log(self, text):
        self.log_box.append(f"<span style='color:#94a3b8'>{text}</span>")

    def _on_done(self, success, info):
        self.progress.setVisible(False)
        self.convert_btn.setEnabled(True)

        if success:
            self.log_box.append(f"<br><span style='color:#34d399;font-weight:600'>✅ 转换完成！</span>")
            self.log_box.append(f"<span style='color:#38bdf8'>📄 {info}</span>")
            self.status_label.setText("✅ 转换成功")
            self.status_label.setStyleSheet("color: #34d399; font-size: 11px; font-family: 'Segoe UI', 'Microsoft YaHei';")
        else:
            self.log_box.append(f"<br><span style='color:#f87171;font-weight:600'>❌ 转换失败</span>")
            self.log_box.append(f"<span style='color:#fca5a5'>{info}</span>")
            self.status_label.setText("❌ 转换失败")
            self.status_label.setStyleSheet("color: #f87171; font-size: 11px; font-family: 'Segoe UI', 'Microsoft YaHei';")


def main():
    app = QApplication(sys.argv)
    app.setStyle("Fusion")

    palette = QPalette()
    palette.setColor(QPalette.ColorRole.Window, QColor("#080f1a"))
    palette.setColor(QPalette.ColorRole.WindowText, QColor("#f1f5f9"))
    palette.setColor(QPalette.ColorRole.Base, QColor("#0f172a"))
    palette.setColor(QPalette.ColorRole.AlternateBase, QColor("#1e293b"))
    palette.setColor(QPalette.ColorRole.Text, QColor("#e2e8f0"))
    palette.setColor(QPalette.ColorRole.Button, QColor("#1e293b"))
    palette.setColor(QPalette.ColorRole.ButtonText, QColor("#e2e8f0"))
    palette.setColor(QPalette.ColorRole.Highlight, QColor("#0ea5e9"))
    palette.setColor(QPalette.ColorRole.HighlightedText, QColor("#ffffff"))
    app.setPalette(palette)

    win = MainWindow()
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
