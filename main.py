# -*- coding: utf-8 -*-
"""Office Tool — tiện ích xử lý Word/Excel hàng loạt (giao diện Tkinter, chạy offline).
Giao diện dùng Tkinter có sẵn trong Python -> không phụ thuộc Qt/DLL ngoài.
"""
import os, sys, queue, threading, traceback
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from core import docio, formatter, compress, excel_tools, word_tools, find_replace

APP_NAME = "Office Tool — Tiện ích Word/Excel"
BG = "#F5FBFF"
GREEN = "#1FA968"
CARD = "#FFFFFF"

# (khóa, nhãn, mô tả)
FEATURES = [
    ("tcvn",       "Chuyển mã TCVN3 → Unicode",    "Sửa lỗi font .VnTime/ABC thành Unicode (.doc, .docx)"),
    ("giaoan",     "Căn chuẩn giáo án Văn",         "Chuyển mã + căn lề, font Times New Roman, khổ A4, bỏ dòng trống thừa"),
    ("tracnghiem", "Căn chuẩn đề trắc nghiệm Văn",  "Căn đều phương án A/B/C/D, dồn in tiết kiệm giấy"),
    ("shrink",     "Giảm dung lượng Word/Excel",    "Nén ảnh nhúng + nén tối đa (.docx, .xlsx)"),
    ("rowheight",  "Giãn chiều cao dòng Excel",     "Tự giãn, xử lý được cả ô gộp (.xlsx)"),
    ("lock",       "Đặt mật khẩu bảo vệ Sheet",     "Khóa nhiều sheet cùng lúc (.xlsx)"),
    ("unlock",     "Gỡ mật khẩu bảo vệ Sheet",      "Gỡ khóa bảo vệ nhiều sheet (.xlsx)"),
    ("numbering",  "Word: số tự động → thủ công",   "Chuyển list tự động thành số gõ cứng (.docx)"),
    ("replace",    "Tìm & thay thế hàng loạt",      "Thay chuỗi trong nhiều file Word/Excel"),
]
FILETYPES = [("Word/Excel", "*.doc *.docx *.xlsx *.xls"), ("Tất cả", "*.*")]


class App:
    def __init__(self, root):
        self.root = root
        root.title(APP_NAME)
        root.geometry("920x620")
        root.configure(bg=BG)
        self.q = queue.Queue()
        self.files = []

        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("TFrame", background=BG)
        style.configure("Card.TFrame", background=CARD)
        style.configure("TLabel", background=BG, font=("Segoe UI", 10))
        style.configure("Card.TLabel", background=CARD, font=("Segoe UI", 10))
        style.configure("Title.TLabel", background=BG, foreground=GREEN,
                        font=("Segoe UI", 15, "bold"))
        style.configure("CardTitle.TLabel", background=CARD, foreground=GREEN,
                        font=("Segoe UI", 14, "bold"))
        style.configure("Hint.TLabel", background=CARD, foreground="#5b6b78",
                        font=("Segoe UI", 9))

        outer = ttk.Frame(root, padding=12)
        outer.pack(fill="both", expand=True)

        # ----- cột trái: danh sách chức năng -----
        left = ttk.Frame(outer)
        left.pack(side="left", fill="y", padx=(0, 12))
        ttk.Label(left, text="Chức năng", style="Title.TLabel").pack(anchor="w", pady=(0, 6))
        self.menu = tk.Listbox(left, width=32, height=20, activestyle="none",
                               font=("Segoe UI", 10), bd=0, highlightthickness=1,
                               highlightbackground="#cfe3ee", selectbackground="#E3F7EC",
                               selectforeground=GREEN)
        for _k, label, _d in FEATURES:
            self.menu.insert("end", "  " + label)
        self.menu.pack(fill="y", expand=True)
        self.menu.bind("<<ListboxSelect>>", self.on_select)

        # ----- cột phải: thẻ -----
        card = tk.Frame(outer, bg=CARD, highlightbackground="#e2eef5", highlightthickness=1)
        card.pack(side="left", fill="both", expand=True)
        pad = {"padx": 16}

        self.lbl_title = tk.Label(card, text="", bg=CARD, fg=GREEN, font=("Segoe UI", 14, "bold"))
        self.lbl_title.pack(anchor="w", pady=(14, 0), **pad)
        self.lbl_hint = tk.Label(card, text="", bg=CARD, fg="#5b6b78",
                                 font=("Segoe UI", 9), wraplength=560, justify="left")
        self.lbl_hint.pack(anchor="w", **pad)

        tk.Label(card, text="Danh sách file cần xử lý:", bg=CARD,
                 font=("Segoe UI", 10)).pack(anchor="w", pady=(10, 2), **pad)
        fl_frame = tk.Frame(card, bg=CARD)
        fl_frame.pack(fill="both", expand=True, **pad)
        self.filelist = tk.Listbox(fl_frame, height=8, font=("Segoe UI", 9),
                                   bd=0, highlightthickness=1, highlightbackground="#cfe3ee")
        self.filelist.pack(side="left", fill="both", expand=True)
        sb = ttk.Scrollbar(fl_frame, command=self.filelist.yview)
        sb.pack(side="right", fill="y")
        self.filelist.config(yscrollcommand=sb.set)

        btns = tk.Frame(card, bg=CARD)
        btns.pack(fill="x", pady=6, **pad)
        self._ghost(btns, "+ Thêm file", self.add_files).pack(side="left")
        self._ghost(btns, "+ Thêm thư mục", self.add_folder).pack(side="left", padx=6)
        self._ghost(btns, "Xóa danh sách", self.clear_files).pack(side="left")

        # ----- tùy chọn động -----
        self.opt = tk.Frame(card, bg=CARD)
        self.opt.pack(fill="x", **pad)
        self.var_pw = tk.StringVar()
        self.var_factor = tk.DoubleVar(value=1.1)
        self.var_find = tk.StringVar()
        self.var_repl = tk.StringVar()
        self.var_case = tk.BooleanVar(value=True)

        self.row_pw = self._row(self.opt, "Mật khẩu bảo vệ sheet:", self.var_pw)
        self.row_factor = tk.Frame(self.opt, bg=CARD)
        tk.Label(self.row_factor, text="Hệ số giãn dòng:", bg=CARD,
                 font=("Segoe UI", 10)).pack(side="left")
        tk.Spinbox(self.row_factor, from_=1.0, to=2.0, increment=0.05,
                   textvariable=self.var_factor, width=6).pack(side="left", padx=6)
        self.row_find = self._row(self.opt, "Tìm chuỗi:", self.var_find)
        self.row_repl = self._row(self.opt, "Thay bằng:", self.var_repl)
        self.row_case = tk.Frame(self.opt, bg=CARD)
        tk.Checkbutton(self.row_case, text="Phân biệt hoa/thường", variable=self.var_case,
                       bg=CARD, font=("Segoe UI", 10)).pack(side="left")

        self.btn_run = tk.Button(card, text="▶  Chạy", command=self.run, bg=GREEN, fg="white",
                                 font=("Segoe UI", 11, "bold"), bd=0, padx=20, pady=8,
                                 activebackground="#178a54", activeforeground="white",
                                 cursor="hand2")
        self.btn_run.pack(anchor="e", pady=8, **pad)

        tk.Label(card, text="Nhật ký:", bg=CARD, font=("Segoe UI", 10)).pack(anchor="w", **pad)
        self.log = tk.Text(card, height=8, font=("Consolas", 9), bd=0,
                           highlightthickness=1, highlightbackground="#cfe3ee")
        self.log.pack(fill="both", expand=False, pady=(0, 14), **pad)

        self.menu.selection_set(0)
        self.on_select()

    # helpers ----------------------------------------------------------
    def _ghost(self, parent, text, cmd):
        return tk.Button(parent, text=text, command=cmd, bg="#EAF4FA", fg=GREEN,
                         font=("Segoe UI", 9, "bold"), bd=0, padx=12, pady=5,
                         activebackground="#dbeef7", cursor="hand2")

    def _row(self, parent, label, var):
        f = tk.Frame(parent, bg=CARD)
        tk.Label(f, text=label, bg=CARD, font=("Segoe UI", 10), width=20,
                 anchor="w").pack(side="left")
        tk.Entry(f, textvariable=var, width=40).pack(side="left", fill="x", expand=True)
        return f

    def cur_key(self):
        sel = self.menu.curselection()
        return FEATURES[sel[0]][0] if sel else FEATURES[0][0]

    def on_select(self, *_):
        sel = self.menu.curselection()
        i = sel[0] if sel else 0
        key, label, desc = FEATURES[i]
        self.lbl_title.config(text=label)
        self.lbl_hint.config(text=desc)
        for w in (self.row_pw, self.row_factor, self.row_find, self.row_repl, self.row_case):
            w.pack_forget()
        if key == "lock":
            self.row_pw.pack(anchor="w", pady=3)
        elif key == "rowheight":
            self.row_factor.pack(anchor="w", pady=3)
        elif key == "replace":
            self.row_find.pack(anchor="w", pady=3)
            self.row_repl.pack(anchor="w", pady=3)
            self.row_case.pack(anchor="w", pady=3)

    def add_files(self):
        fs = filedialog.askopenfilenames(title="Chọn file", filetypes=FILETYPES)
        for f in fs:
            self._add(f)

    def add_folder(self):
        d = filedialog.askdirectory(title="Chọn thư mục")
        if d:
            for root, _dd, files in os.walk(d):
                for f in files:
                    self._add(os.path.join(root, f))

    def _add(self, path):
        if path.lower().endswith((".doc", ".docx", ".xlsx", ".xls")) and path not in self.files:
            self.files.append(path)
            self.filelist.insert("end", path)

    def clear_files(self):
        self.files.clear()
        self.filelist.delete(0, "end")

    # xử lý ------------------------------------------------------------
    def out_path(self, src, suffix, ext=None):
        base, e = os.path.splitext(src)
        out_dir = os.path.join(os.path.dirname(src), "KetQua_OfficeTool")
        os.makedirs(out_dir, exist_ok=True)
        return os.path.join(out_dir, os.path.basename(base) + suffix + (ext or e))

    def run(self):
        key = self.cur_key()
        if not self.files:
            messagebox.showinfo(APP_NAME, "Hãy thêm file trước."); return
        if key == "lock" and not self.var_pw.get():
            messagebox.showinfo(APP_NAME, "Nhập mật khẩu trước."); return
        if key == "replace" and not self.var_find.get():
            messagebox.showinfo(APP_NAME, "Nhập chuỗi cần tìm."); return
        self.log.delete("1.0", "end")
        self.btn_run.config(state="disabled")
        self._log("Đang xử lý…")
        opts = {"factor": self.var_factor.get(), "password": self.var_pw.get(),
                "find": self.var_find.get(), "repl": self.var_repl.get(),
                "case": self.var_case.get()}
        threading.Thread(target=self._work, args=(key, list(self.files), opts),
                         daemon=True).start()
        self.root.after(120, self._poll)

    def _log(self, msg):
        self.log.insert("end", msg + "\n")
        self.log.see("end")

    def _poll(self):
        try:
            while True:
                kind, payload = self.q.get_nowait()
                if kind == "log":
                    self._log(payload)
                elif kind == "done":
                    ok, fail = payload
                    self._log(f"— Xong: {ok} thành công, {fail} lỗi. "
                              f"Kết quả trong thư mục 'KetQua_OfficeTool' cạnh file gốc.")
                    self.btn_run.config(state="normal")
                    return
        except queue.Empty:
            pass
        self.root.after(120, self._poll)

    def _work(self, key, files, opts):
        ok = fail = 0
        for src in files:
            try:
                self._process(key, src, opts)
                ok += 1
                self.q.put(("log", "✓ " + os.path.basename(src)))
            except Exception as e:
                fail += 1
                self.q.put(("log", "✗ " + os.path.basename(src) + " — " + str(e)))
        self.q.put(("done", (ok, fail)))

    SUPPORTED = {
        "tcvn": (".doc", ".docx"), "giaoan": (".doc", ".docx"),
        "tracnghiem": (".doc", ".docx"), "shrink": (".docx", ".xlsx"),
        "rowheight": (".xlsx",), "lock": (".xlsx",), "unlock": (".xlsx",),
        "numbering": (".docx",), "replace": (".docx", ".xlsx"),
    }

    def _process(self, key, src, opts):
        low = src.lower()
        ext = os.path.splitext(src)[1].lower()
        allowed = self.SUPPORTED.get(key, ())
        if ext not in allowed:
            if ext in (".xls", ".doc"):
                raise ValueError(
                    f"định dạng cũ {ext} chưa hỗ trợ ở chức năng này "
                    f"(chỉ nhận {', '.join(allowed)}).")
            raise ValueError(f"định dạng {ext} không hỗ trợ (cần {', '.join(allowed)}).")
        if key in ("tcvn", "giaoan", "tracnghiem"):
            tmp = self.out_path(src, "_tmp", ".docx")
            if low.endswith(".doc"):
                docio.doc_to_docx(src, tmp)
            else:
                docio.convert_docx_tcvn(src, tmp)
            if key == "tcvn":
                os.replace(tmp, self.out_path(src, "_unicode", ".docx"))
            elif key == "giaoan":
                formatter.format_giaoan(tmp, self.out_path(src, "_chuan", ".docx")); os.remove(tmp)
            else:
                formatter.format_tracnghiem(tmp, self.out_path(src, "_chuan", ".docx")); os.remove(tmp)
        elif key == "shrink":
            o, n = compress.shrink_office(src, self.out_path(src, "_nhe"))
            self.q.put(("log", f"   {o//1024}KB → {n//1024}KB"))
        elif key == "rowheight":
            excel_tools.autofit_rows(src, self.out_path(src, "_giandong"), opts["factor"])
        elif key == "lock":
            excel_tools.protect_sheets(src, self.out_path(src, "_khoa"), opts["password"])
        elif key == "unlock":
            excel_tools.unprotect_sheets(src, self.out_path(src, "_mokhoa"))
        elif key == "numbering":
            n = word_tools.auto_to_manual_numbering(src, self.out_path(src, "_sothucong"))
            self.q.put(("log", f"   đổi {n} mục"))
        elif key == "replace":
            f, r, c = opts["find"], opts["repl"], opts["case"]
            if low.endswith(".xlsx"):
                n = find_replace.replace_xlsx(src, self.out_path(src, "_thay"), f, r, c)
            else:
                n = find_replace.replace_docx(src, self.out_path(src, "_thay"), f, r, c)
            self.q.put(("log", f"   thay {n} chỗ"))


def main():
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
