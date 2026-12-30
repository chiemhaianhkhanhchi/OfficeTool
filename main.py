# -*- coding: utf-8 -*-
"""Office Tool — tiện ích xử lý hàng loạt file Word/Excel (không cần Office).
Chạy offline, pure Python. Giao diện hiện đại, sáng, bo góc.
"""
import os, sys, traceback

from PySide6.QtWidgets import (
    QApplication, QWidget, QHBoxLayout, QVBoxLayout, QListWidget, QListWidgetItem,
    QLabel, QPushButton, QTextEdit, QFileDialog, QLineEdit, QComboBox, QCheckBox,
    QFrame, QDoubleSpinBox, QMessageBox
)
from PySide6.QtCore import Qt, QThread, Signal

from core import docio, formatter, compress, excel_tools, word_tools, find_replace

APP_NAME = "Office Tool — Tiện ích Word/Excel"

# (khóa, nhãn, mô tả, đuôi file nhận vào)
FEATURES = [
    ("tcvn",      "Chuyển mã TCVN3 → Unicode",      "Sửa lỗi font .VnTime/ABC thành Unicode", (".doc", ".docx")),
    ("giaoan",    "Căn chuẩn giáo án Văn",          "Chuyển mã + căn lề, font, khổ A4 đẹp, in gọn", (".doc", ".docx")),
    ("tracnghiem","Căn chuẩn đề trắc nghiệm Văn",   "Căn đều phương án A/B/C/D, dồn in tiết kiệm", (".doc", ".docx")),
    ("shrink",    "Giảm dung lượng Word/Excel",     "Nén ảnh nhúng + nén tối đa", (".docx", ".xlsx")),
    ("rowheight", "Giãn chiều cao dòng Excel",      "Tự giãn, xử lý cả ô gộp", (".xlsx",)),
    ("lock",      "Đặt mật khẩu bảo vệ Sheet",      "Khóa nhiều sheet cùng lúc", (".xlsx",)),
    ("unlock",    "Gỡ mật khẩu bảo vệ Sheet",       "Gỡ khóa bảo vệ nhiều sheet", (".xlsx",)),
    ("numbering", "Word: số tự động → thủ công",    "Chuyển list tự động thành số gõ cứng", (".docx",)),
    ("replace",   "Tìm & thay thế hàng loạt",       "Thay chuỗi trong nhiều file Word/Excel", (".docx", ".xlsx")),
]

STYLE = """
* { font-family: 'Segoe UI', Arial; font-size: 14px; color: #1b2733; }
QWidget#root { background: #F5FBFF; }
QListWidget { background: #ffffff; border: 1px solid #e2eef5; border-radius: 16px; padding: 6px; }
QListWidget::item { padding: 10px 12px; border-radius: 10px; margin: 2px; }
QListWidget::item:selected { background: #E3F7EC; color: #0f7a46; }
QFrame#card { background: #ffffff; border: 1px solid #e2eef5; border-radius: 18px; }
QLabel#title { font-size: 20px; font-weight: 700; color: #0f7a46; }
QLabel#hint { color: #5b6b78; }
QTextEdit { background: #ffffff; border: 1px solid #e2eef5; border-radius: 14px; padding: 8px; }
QLineEdit, QComboBox, QDoubleSpinBox { background: #ffffff; border: 1px solid #cfe3ee;
    border-radius: 10px; padding: 7px 10px; }
QPushButton { background: #22B573; color: #ffffff; border: none; border-radius: 12px;
    padding: 10px 18px; font-weight: 600; }
QPushButton:hover { background: #1FA968; }
QPushButton#ghost { background: #EAF4FA; color: #0f7a46; }
QPushButton#ghost:hover { background: #dbeef7; }
"""


class DropList(QListWidget):
    def __init__(self):
        super().__init__()
        self.setAcceptDrops(True)
        self.setSelectionMode(QListWidget.ExtendedSelection)

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dragMoveEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        for url in e.mimeData().urls():
            p = url.toLocalFile()
            if os.path.isdir(p):
                for root, _d, files in os.walk(p):
                    for f in files:
                        self._add(os.path.join(root, f))
            else:
                self._add(p)

    def _add(self, path):
        if path.lower().endswith((".doc", ".docx", ".xlsx", ".xls")):
            if path not in self.paths():
                QListWidgetItem(path, self)

    def paths(self):
        return [self.item(i).text() for i in range(self.count())]


class Worker(QThread):
    log = Signal(str)
    done = Signal(int, int)

    def __init__(self, key, files, opts):
        super().__init__()
        self.key, self.files, self.opts = key, files, opts

    def out_path(self, src, suffix, ext=None):
        base, e = os.path.splitext(src)
        out_dir = os.path.join(os.path.dirname(src), "KetQua_OfficeTool")
        os.makedirs(out_dir, exist_ok=True)
        name = os.path.basename(base) + suffix + (ext or e)
        return os.path.join(out_dir, name)

    def run(self):
        ok = 0; fail = 0
        for src in self.files:
            try:
                self._process(src)
                ok += 1
                self.log.emit(f"✓ {os.path.basename(src)}")
            except Exception as e:
                fail += 1
                self.log.emit(f"✗ {os.path.basename(src)} — {e}")
                self.log.emit(traceback.format_exc())
        self.done.emit(ok, fail)

    def _process(self, src):
        key = self.key
        low = src.lower()
        if key in ("tcvn", "giaoan", "tracnghiem"):
            # bước 1: đưa về .docx (đã chuyển mã)
            if low.endswith(".doc"):
                tmp = self.out_path(src, "_tmp", ".docx")
                docio.doc_to_docx(src, tmp)
            else:
                tmp = self.out_path(src, "_tmp", ".docx")
                docio.convert_docx_tcvn(src, tmp)
            if key == "tcvn":
                final = self.out_path(src, "_unicode", ".docx")
                os.replace(tmp, final)
            elif key == "giaoan":
                final = self.out_path(src, "_chuan", ".docx")
                formatter.format_giaoan(tmp, final); os.remove(tmp)
            else:
                final = self.out_path(src, "_chuan", ".docx")
                formatter.format_tracnghiem(tmp, final); os.remove(tmp)
        elif key == "shrink":
            old, new = compress.shrink_office(src, self.out_path(src, "_nhe"))
            self.log.emit(f"   {old//1024}KB → {new//1024}KB")
        elif key == "rowheight":
            excel_tools.autofit_rows(src, self.out_path(src, "_giandong"),
                                     factor=self.opts.get("factor", 1.1))
        elif key == "lock":
            excel_tools.protect_sheets(src, self.out_path(src, "_khoa"),
                                       self.opts.get("password", ""))
        elif key == "unlock":
            excel_tools.unprotect_sheets(src, self.out_path(src, "_mokhoa"))
        elif key == "numbering":
            n = word_tools.auto_to_manual_numbering(src, self.out_path(src, "_sothucong"))
            self.log.emit(f"   đổi {n} mục")
        elif key == "replace":
            f = self.opts.get("find", ""); r = self.opts.get("repl", "")
            case = self.opts.get("case", True)
            if low.endswith(".xlsx"):
                n = find_replace.replace_xlsx(src, self.out_path(src, "_thay"), f, r, case)
            else:
                n = find_replace.replace_docx(src, self.out_path(src, "_thay"), f, r, case)
            self.log.emit(f"   thay {n} chỗ")


class Main(QWidget):
    def __init__(self):
        super().__init__()
        self.setObjectName("root")
        self.setWindowTitle(APP_NAME)
        self.resize(980, 640)
        root = QHBoxLayout(self); root.setContentsMargins(16, 16, 16, 16); root.setSpacing(14)

        # cột trái: danh sách tính năng
        left = QVBoxLayout()
        left.addWidget(QLabel("Chức năng", objectName="title"))
        self.menu = QListWidget()
        for key, label, _desc, _ext in FEATURES:
            QListWidgetItem(label, self.menu)
        self.menu.setFixedWidth(260)
        self.menu.currentRowChanged.connect(self.on_feature)
        left.addWidget(self.menu)
        root.addLayout(left)

        # cột phải: card
        card = QFrame(objectName="card")
        cl = QVBoxLayout(card); cl.setContentsMargins(20, 20, 20, 20); cl.setSpacing(10)
        self.h_title = QLabel("", objectName="title")
        self.h_hint = QLabel("", objectName="hint"); self.h_hint.setWordWrap(True)
        cl.addWidget(self.h_title); cl.addWidget(self.h_hint)

        self.files = DropList()
        cl.addWidget(QLabel("Kéo-thả file hoặc cả thư mục vào đây:"))
        cl.addWidget(self.files, 1)

        row = QHBoxLayout()
        b_add = QPushButton("+ Thêm file", objectName="ghost"); b_add.clicked.connect(self.add_files)
        b_clr = QPushButton("Xóa danh sách", objectName="ghost"); b_clr.clicked.connect(self.files.clear)
        row.addWidget(b_add); row.addWidget(b_clr); row.addStretch(1)
        cl.addLayout(row)

        # vùng tùy chọn động
        self.opt_box = QVBoxLayout()
        self.ed_pw = QLineEdit(); self.ed_pw.setPlaceholderText("Mật khẩu bảo vệ sheet")
        self.sp_factor = QDoubleSpinBox(); self.sp_factor.setRange(1.0, 2.0)
        self.sp_factor.setSingleStep(0.05); self.sp_factor.setValue(1.1); self.sp_factor.setPrefix("Hệ số giãn: ")
        self.ed_find = QLineEdit(); self.ed_find.setPlaceholderText("Tìm chuỗi…")
        self.ed_repl = QLineEdit(); self.ed_repl.setPlaceholderText("Thay bằng…")
        self.cb_case = QCheckBox("Phân biệt hoa/thường"); self.cb_case.setChecked(True)
        for w in (self.ed_pw, self.sp_factor, self.ed_find, self.ed_repl, self.cb_case):
            w.hide(); self.opt_box.addWidget(w)
        cl.addLayout(self.opt_box)

        run_row = QHBoxLayout()
        self.btn = QPushButton("▶  Chạy"); self.btn.clicked.connect(self.run)
        run_row.addStretch(1); run_row.addWidget(self.btn)
        cl.addLayout(run_row)

        cl.addWidget(QLabel("Nhật ký:"))
        self.logv = QTextEdit(); self.logv.setReadOnly(True); self.logv.setFixedHeight(140)
        cl.addWidget(self.logv)

        root.addWidget(card, 1)
        self.setStyleSheet(STYLE)
        self.menu.setCurrentRow(0)

    def on_feature(self, i):
        if i < 0:
            return
        key, label, desc, _ext = FEATURES[i]
        self.h_title.setText(label); self.h_hint.setText(desc)
        for w in (self.ed_pw, self.sp_factor, self.ed_find, self.ed_repl, self.cb_case):
            w.hide()
        if key == "lock":
            self.ed_pw.show()
        elif key == "rowheight":
            self.sp_factor.show()
        elif key == "replace":
            self.ed_find.show(); self.ed_repl.show(); self.cb_case.show()

    def add_files(self):
        fs, _ = QFileDialog.getOpenFileNames(self, "Chọn file", "",
            "Word/Excel (*.doc *.docx *.xlsx *.xls)")
        for f in fs:
            self.files._add(f)

    def run(self):
        i = self.menu.currentRow()
        if i < 0:
            return
        key = FEATURES[i][0]
        files = self.files.paths()
        if not files:
            QMessageBox.information(self, APP_NAME, "Hãy thêm file trước."); return
        opts = {"factor": self.sp_factor.value(), "password": self.ed_pw.text(),
                "find": self.ed_find.text(), "repl": self.ed_repl.text(),
                "case": self.cb_case.isChecked()}
        if key == "lock" and not opts["password"]:
            QMessageBox.information(self, APP_NAME, "Nhập mật khẩu trước."); return
        if key == "replace" and not opts["find"]:
            QMessageBox.information(self, APP_NAME, "Nhập chuỗi cần tìm."); return
        self.logv.clear(); self.btn.setEnabled(False)
        self.logv.append("Đang xử lý…")
        self.worker = Worker(key, files, opts)
        self.worker.log.connect(self.logv.append)
        self.worker.done.connect(self.finished)
        self.worker.start()

    def finished(self, ok, fail):
        self.btn.setEnabled(True)
        self.logv.append(f"— Xong: {ok} thành công, {fail} lỗi. "
                         f"Kết quả nằm trong thư mục 'KetQua_OfficeTool' cạnh file gốc.")


def main():
    app = QApplication(sys.argv)
    w = Main(); w.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
