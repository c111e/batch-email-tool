import tkinter as tk
from tkinter import ttk, filedialog, scrolledtext, messagebox
import smtplib
from email.mime.text import MIMEText
from email.header import Header
import xlrd
from openpyxl import load_workbook
import time
import random
import threading
import re
import json
import os

CONFIG_FILE = "config.json"


class EmailSendGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("批量邮件工具")
        self.root.geometry("1160x1040")

        self.file_path = tk.StringVar()
        self.sheet_list = []
        self.selected_sheet = tk.StringVar()
        self.col_options = [chr(ord('A') + i) for i in range(26)]

        self.sender_pool = []
        self.sender_frame = None
        self.sender_choose_mode = tk.StringVar(value="round")

        self.mail_title = tk.StringVar(value="价格变动通知")
        self.recv_mode = tk.StringVar(value="excel")
        self.receiver_field = tk.StringVar()
        self.recv_manual = tk.StringVar()

        self.sleep_mode = tk.StringVar(value="random")
        self.fixed_sec = tk.StringVar(value="2")
        self.rand_min = tk.StringVar(value="3")
        self.rand_max = tk.StringVar(value="6")

        self.use_header = tk.BooleanVar(value=True)
        self.field_source = tk.StringVar(value="auto")
        self.empty_fill_text = "--"

        self.start_row_show = tk.StringVar(value="2")
        self.end_row_show = tk.StringVar(value="0")

        # 发送来源：excel表格 / manual手动
        self.source_mode = tk.StringVar(value="excel")
        self.manual_count = tk.StringVar(value="1")

        self.is_running = False
        self.field_rows = []
        self.field_container = None
        self.header_fields = []

        # ===== 发送来源 =====
        frame_source = ttk.LabelFrame(root, text="发送来源")
        frame_source.pack(pady=4, fill="x", padx=10)
        ttk.Radiobutton(frame_source, text="从Excel表格读取", variable=self.source_mode, value="excel").grid(row=0,
                                                                                                              column=0,
                                                                                                              padx=5)
        ttk.Radiobutton(frame_source, text="手动模式（不读表格，按次数发送）", variable=self.source_mode,
                        value="manual").grid(row=0, column=1, padx=5)
        ttk.Label(frame_source, text="发送次数：").grid(row=0, column=2, padx=5)
        ttk.Entry(frame_source, textvariable=self.manual_count, width=8).grid(row=0, column=3, padx=3)

        # ===== 文件选择 =====
        frame_file = ttk.Frame(root)
        frame_file.pack(pady=4, fill="x", padx=10)
        ttk.Label(frame_file, text="Excel文件：").pack(side="left")
        ttk.Entry(frame_file, textvariable=self.file_path, width=65).pack(side="left", padx=5)
        ttk.Button(frame_file, text="选择文件", command=self.select_file).pack(side="left")

        # ===== 工作表 + 表头选项 =====
        frame_sheet = ttk.Frame(root)
        frame_sheet.pack(pady=4, fill="x", padx=10)
        ttk.Label(frame_sheet, text="工作表：").pack(side="left")
        self.sheet_combo = ttk.Combobox(frame_sheet, textvariable=self.selected_sheet, state="readonly", width=22)
        self.sheet_combo.pack(side="left", padx=5)
        self.sheet_combo.bind("<<ComboboxSelected>>", self.on_sheet_change)

        ttk.Checkbutton(frame_sheet, text="首行为表头", variable=self.use_header,
                        command=self.on_sheet_change).pack(side="left", padx=10)
        ttk.Radiobutton(frame_sheet, text="自动读取表头字段", variable=self.field_source, value="auto",
                        command=self.switch_field_mode).pack(side="left", padx=5)
        ttk.Radiobutton(frame_sheet, text="手动自定义字段", variable=self.field_source, value="manual",
                        command=self.switch_field_mode).pack(side="left", padx=5)
        ttk.Button(frame_sheet, text="+新增字段", command=self.add_field_row).pack(side="right", padx=5)

        # ===== 邮件标题 =====
        frame_subject = ttk.Frame(root)
        frame_subject.pack(pady=4, fill="x", padx=10)
        ttk.Label(frame_subject, text="邮件标题：").pack(side="left")
        ttk.Entry(frame_subject, textvariable=self.mail_title, width=50).pack(side="left", padx=5)

        # ===== 字段配置 =====
        frame_field = ttk.LabelFrame(root, text="字段配置")
        frame_field.pack(pady=4, fill="x", padx=10)
        self.field_container = ttk.Frame(frame_field)
        self.field_container.pack(fill="x", padx=5, pady=5)

        # ===== 发送范围 =====
        frame_range = ttk.LabelFrame(root, text="发送范围（Excel模式，行号；结束行填0=到最后一行）")
        frame_range.pack(pady=4, fill="x", padx=10)
        ttk.Label(frame_range, text="起始行：").grid(row=0, column=0, padx=5)
        ttk.Entry(frame_range, textvariable=self.start_row_show, width=10).grid(row=0, column=1, padx=3)
        ttk.Label(frame_range, text="结束行：").grid(row=0, column=2, padx=5)
        ttk.Entry(frame_range, textvariable=self.end_row_show, width=10).grid(row=0, column=3, padx=3)

        # ===== 发件邮箱池 ✅勾选参与发送【改动：新增smtp预设下拉、smtp地址、端口】 =====
        frame_sender_pool = ttk.LabelFrame(root, text="发件邮箱池 ✅勾选参与发送")
        frame_sender_pool.pack(pady=4, fill="x", padx=10)
        mode_wrap = ttk.Frame(frame_sender_pool)
        mode_wrap.pack(fill="x", padx=5, pady=2)
        ttk.Label(mode_wrap, text="选取模式：").pack(side="left")
        ttk.Radiobutton(mode_wrap, text="轮流发送", variable=self.sender_choose_mode, value="round").pack(side="left",
                                                                                                          padx=8)
        ttk.Radiobutton(mode_wrap, text="随机发送", variable=self.sender_choose_mode, value="random").pack(side="left",
                                                                                                          padx=8)
        self.sender_frame = ttk.Frame(frame_sender_pool)
        self.sender_frame.pack(fill="x", padx=5, pady=3)
        ttk.Button(frame_sender_pool, text="➕ 添加发件账号", command=self.add_sender_item).pack(pady=2)

        # ===== 收件人设置 =====
        frame_recv = ttk.LabelFrame(root, text="收件人设置")
        frame_recv.pack(pady=4, fill="x", padx=10)
        ttk.Radiobutton(frame_recv, text="从Excel字段读取（批量）", variable=self.recv_mode, value="excel").grid(row=0,
                                                                                                                column=0,
                                                                                                                padx=5)
        self.receiver_combo = ttk.Combobox(frame_recv, textvariable=self.receiver_field, state="readonly", width=22)
        self.receiver_combo.grid(row=0, column=1, padx=5)
        ttk.Radiobutton(frame_recv, text="手动固定收件邮箱", variable=self.recv_mode, value="manual").grid(row=1,
                                                                                                           column=0,
                                                                                                           padx=5)
        recv_input_wrap = ttk.Frame(frame_recv)
        recv_input_wrap.grid(row=1, column=1, padx=5, sticky="w")
        self.recv_entry = ttk.Entry(recv_input_wrap, textvariable=self.recv_manual, width=40)
        self.recv_entry.pack(side="left")
        # 实时提示标签
        self.email_warn_label = ttk.Label(recv_input_wrap, text="", foreground="#ff4444")
        self.email_warn_label.pack(side="left", padx=5)
        # 输入框绑定实时校验
        self.recv_manual.trace_add("write", self.check_email_input)

        # ===== 发送间隔 =====
        frame_sleep = ttk.LabelFrame(root, text="发送间隔设置")
        frame_sleep.pack(pady=4, fill="x", padx=10)
        ttk.Radiobutton(frame_sleep, text="固定间隔（秒）", variable=self.sleep_mode, value="fixed").grid(row=0,
                                                                                                          column=0,
                                                                                                          padx=5)
        ttk.Entry(frame_sleep, textvariable=self.fixed_sec, width=8).grid(row=0, column=1, padx=2)
        ttk.Radiobutton(frame_sleep, text="随机区间（最小~最大秒）", variable=self.sleep_mode, value="random").grid(
            row=0, column=2, padx=5)
        ttk.Entry(frame_sleep, textvariable=self.rand_min, width=6).grid(row=0, column=3, padx=2)
        ttk.Label(frame_sleep, text="~").grid(row=0, column=4)
        ttk.Entry(frame_sleep, textvariable=self.rand_max, width=6).grid(row=0, column=5, padx=2)

        # ===== 按钮 =====
        frame_btn = ttk.Frame(root)
        frame_btn.pack(pady=4)
        self.btn_preview = ttk.Button(frame_btn, text="预览表格", command=self.preview_data)
        self.btn_preview.grid(row=0, column=0, padx=8)
        self.btn_start = ttk.Button(frame_btn, text="开始批量发送", command=self.start_send_thread)
        self.btn_start.grid(row=0, column=1, padx=8)
        self.btn_stop = ttk.Button(frame_btn, text="停止发送", command=self.stop_send, state="disabled")
        self.btn_stop.grid(row=0, column=2, padx=8)

        # ===== 模板 + 日志 =====
        self.paned = ttk.PanedWindow(root, orient=tk.VERTICAL)
        self.paned.pack(pady=4, fill="both", expand=True, padx=10)
        frame_tmp = ttk.LabelFrame(self.paned, text="邮件HTML模板，占位符 {字段名}；手动模式下未提供的字段自动填 --")
        self.template_text = scrolledtext.ScrolledText(frame_tmp, wrap="word")
        self.template_text.pack(padx=5, pady=3, fill="both", expand=True)
        # =========【修改：默认模板内容】=========
        default_html = """您好！ <br><br> 因<b>涨价原因</b>，【{名称}】价格变更为 <span style="color:red;font-weight:bold">{新价}</span>。 <br><br> 如有疑问，请及时联系！ <br> ———————————— <br> 备注：本次价格调整生效时间以通知为准。"""
        self.template_text.insert("1.0", default_html)
        self.paned.add(frame_tmp, weight=1)
        frame_log = ttk.LabelFrame(self.paned, text="运行日志")
        self.log_text = scrolledtext.ScrolledText(frame_log)
        self.log_text.pack(fill="both", expand=True, padx=5, pady=3)
        self.paned.add(frame_log, weight=1)

        self.switch_field_mode()
        # 加载上次配置
        self.load_config()

    # ========= 新增：邮箱正则校验 =========
    def is_valid_email(self, email_str):
        pattern = r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$'
        return re.fullmatch(pattern, email_str.strip()) is not None

    # ========= 新增：输入框实时校验，旁边标签提示 =========
    def check_email_input(self, *args):
        addr = self.recv_manual.get().strip()
        if not addr:
            self.email_warn_label.config(text="")
            return
        if self.is_valid_email(addr):
            self.email_warn_label.config(text="✅格式正常", foreground="#009933")
        else:
            self.email_warn_label.config(text="⚠️邮箱格式错误", foreground="#ff4444")

    # ========= 配置保存【改动：保存smtp信息】 =========
    def save_config(self):
        sender_data = []
        for vcheck, ve, vn, va, vsmtp_host, vsmtp_port, _ in self.sender_pool:
            sender_data.append({
                "check": vcheck.get(),
                "email": ve.get(),
                "name": vn.get(),
                "auth": va.get(),
                "smtp_host": vsmtp_host.get(),
                "smtp_port": vsmtp_port.get()
            })
        cfg = {
            "source_mode": self.source_mode.get(),
            "manual_count": self.manual_count.get(),
            "file_path": self.file_path.get(),
            "selected_sheet": self.selected_sheet.get(),
            "use_header": self.use_header.get(),
            "field_source": self.field_source.get(),
            "mail_title": self.mail_title.get(),
            "start_row_show": self.start_row_show.get(),
            "end_row_show": self.end_row_show.get(),
            "sender_choose_mode": self.sender_choose_mode.get(),
            "sender_list": sender_data,
            "recv_mode": self.recv_mode.get(),
            "receiver_field": self.receiver_field.get(),
            "recv_manual": self.recv_manual.get(),
            "sleep_mode": self.sleep_mode.get(),
            "fixed_sec": self.fixed_sec.get(),
            "rand_min": self.rand_min.get(),
            "rand_max": self.rand_max.get(),
            "template": self.template_text.get("1.0", tk.END).strip()
        }
        try:
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump(cfg, f, ensure_ascii=False, indent=2)
        except Exception as e:
            self.log(f"⚠️配置保存失败：{e}")

    # ========= 配置读取【改动：读取smtp信息】 =========
    def load_config(self):
        if not os.path.exists(CONFIG_FILE):
            return
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                cfg = json.load(f)
        except:
            return
        # 基础变量
        self.source_mode.set(cfg.get("source_mode", "excel"))
        self.manual_count.set(cfg.get("manual_count", "1"))
        self.file_path.set(cfg.get("file_path", ""))
        self.selected_sheet.set(cfg.get("selected_sheet", ""))
        self.use_header.set(cfg.get("use_header", True))
        self.field_source.set(cfg.get("field_source", "auto"))
        self.mail_title.set(cfg.get("mail_title", "价格变动通知"))
        self.start_row_show.set(cfg.get("start_row_show", "2"))
        self.end_row_show.set(cfg.get("end_row_show", "0"))
        self.sender_choose_mode.set(cfg.get("sender_choose_mode", "round"))
        self.recv_mode.set(cfg.get("recv_mode", "excel"))
        self.receiver_field.set(cfg.get("receiver_field", ""))
        self.recv_manual.set(cfg.get("recv_manual", ""))
        self.sleep_mode.set(cfg.get("sleep_mode", "random"))
        self.fixed_sec.set(cfg.get("fixed_sec", "2"))
        self.rand_min.set(cfg.get("rand_min", "3"))
        self.rand_max.set(cfg.get("rand_max", "6"))
        tmpl = cfg.get("template")
        if tmpl:
            self.template_text.delete("1.0", tk.END)
            self.template_text.insert("1.0", tmpl)
        # 加载发件账号列表
        for s in cfg.get("sender_list", []):
            self.add_sender_item(
                check_default=s.get("check", False),
                default_email=s.get("email", ""),
                default_name=s.get("name", ""),
                default_auth=s.get("auth", ""),
                default_smtp_host=s.get("smtp_host", "smtp.qq.com"),
                default_smtp_port=s.get("smtp_port", "465")
            )

    # 占位符安全替换：找不到字段就填 --
    def safe_format(self, template, data):
        def repl(m):
            key = m.group(1)
            return str(data.get(key, self.empty_fill_text))

        return re.sub(r"\{([^{}]+)\}", repl, template)

    # SMTP预设快捷选择
    def on_smtp_preset(self, preset_str, host_var, port_var):
        preset_map = {
            "QQ邮箱": ("smtp.qq.com", "465"),
            "163邮箱": ("smtp.163.com", "465"),
            "新浪邮箱": ("smtp.sina.com", "465"),
            "企业微信邮箱": ("smtp.exmail.qq.com", "465"),
            "自定义": ("", "")
        }
        if preset_str in preset_map:
            h, p = preset_map[preset_str]
            if h:
                host_var.set(h)
                port_var.set(p)

    def add_sender_item(self, check_default=False, default_email="", default_name="", default_auth="",
                        default_smtp_host="smtp.qq.com", default_smtp_port="465"):
        var_check = tk.BooleanVar(value=check_default)
        var_email = tk.StringVar(value=default_email)
        var_name = tk.StringVar(value=default_name)
        var_auth = tk.StringVar(value=default_auth)
        var_smtp_host = tk.StringVar(value=default_smtp_host)
        var_smtp_port = tk.StringVar(value=default_smtp_port)

        line = ttk.Frame(self.sender_frame)
        line.grid(row=len(self.sender_pool), column=0, sticky="w", pady=2)
        ttk.Checkbutton(line, variable=var_check).grid(row=0, column=0)
        ttk.Label(line, text="邮箱:").grid(row=0, column=1)
        e1 = ttk.Entry(line, textvariable=var_email, width=20)
        e1.grid(row=0, column=2, padx=2)
        ttk.Label(line, text="昵称:").grid(row=0, column=3)
        e2 = ttk.Entry(line, textvariable=var_name, width=10)
        e2.grid(row=0, column=4, padx=2)

        # SMTP预设下拉
        preset_cb = ttk.Combobox(line, values=["QQ邮箱", "163邮箱", "新浪邮箱", "企业微信邮箱", "自定义"],
                                 state="readonly", width=10)
        preset_cb.set("QQ邮箱")
        preset_cb.grid(row=0, column=5, padx=2)
        preset_cb.bind("<<ComboboxSelected>>",
                       lambda evt: self.on_smtp_preset(preset_cb.get(), var_smtp_host, var_smtp_port))

        ttk.Label(line, text="SMTP:").grid(row=0, column=6)
        e_h = ttk.Entry(line, textvariable=var_smtp_host, width=16)
        e_h.grid(row=0, column=7, padx=1)
        ttk.Label(line, text="端口:").grid(row=0, column=8)
        e_p = ttk.Entry(line, textvariable=var_smtp_port, width=6)
        e_p.grid(row=0, column=9, padx=1)

        ttk.Label(line, text="授权码:").grid(row=0, column=10)
        auth_wrap = ttk.Frame(line)
        auth_wrap.grid(row=0, column=11, padx=2)
        e3 = ttk.Entry(auth_wrap, textvariable=var_auth, width=14, show="*")
        e3.pack(side="left")
        eye_btn = ttk.Button(auth_wrap, text="👁", width=2)
        eye_btn.pack(side="left")
        eye_btn.bind("<ButtonPress-1>", lambda e: e3.config(show=""))
        eye_btn.bind("<ButtonRelease-1>", lambda e: e3.config(show="*"))

        def del_this():
            line.destroy()
            self.sender_pool.remove((var_check, var_email, var_name, var_auth, var_smtp_host, var_smtp_port, line))

        ttk.Button(line, text="删除", command=del_this).grid(row=0, column=12, padx=3)
        self.sender_pool.append((var_check, var_email, var_name, var_auth, var_smtp_host, var_smtp_port, line))

    def get_selected_sender_list(self):
        res = []
        for vcheck, ve, vn, va, vh, vp, _ in self.sender_pool:
            if vcheck.get():
                em = ve.get().strip()
                nm = vn.get().strip()
                au = va.get().strip()
                sh = vh.get().strip()
                sp = vp.get().strip()
                if em and au and sh and sp:
                    res.append({"email": em, "name": nm, "auth": au, "smtp_host": sh, "smtp_port": sp})
        return res

    def log(self, msg):
        self.log_text.insert(tk.END, f"{msg}\n")
        self.log_text.see(tk.END)
        self.root.update_idletasks()

    def col2idx(self, col_str):
        if not col_str:
            return -1
        return ord(col_str.upper()) - ord('A')

    def get_template(self):
        return self.template_text.get("1.0", tk.END).strip()

    def refresh_receiver_options(self):
        if self.field_source.get() == "auto":
            self.receiver_combo["values"] = self.header_fields
        else:
            names = [n.get().strip() for (n, c, b) in self.field_rows if n.get().strip()]
            self.receiver_combo["values"] = names

    def switch_field_mode(self):
        for w in self.field_container.winfo_children():
            w.destroy()
        self.field_rows.clear()
        if self.field_source.get() == "auto" and self.header_fields:
            for h_name in self.header_fields:
                name_var = tk.StringVar(value=h_name)
                col_idx = self.header_fields.index(h_name)
                col_var = tk.StringVar(value=chr(ord('A') + col_idx))
                line = ttk.Frame(self.field_container)
                line.grid(row=len(self.field_rows), column=0, sticky="w", pady=2)
                ttk.Label(line, text="字段名：").grid(row=0, column=0)
                ttk.Entry(line, textvariable=name_var, width=14).grid(row=0, column=1, padx=3)
                ttk.Label(line, text="对应列：").grid(row=0, column=2)
                cb = ttk.Combobox(line, textvariable=col_var, state="readonly", width=6)
                cb["values"] = self.col_options
                cb.grid(row=0, column=3, padx=3)
                del_btn = ttk.Button(line, text="删除", command=lambda w=line, nv=name_var, cv=col_var: self.del_field_row(w, nv, cv))
                del_btn.grid(row=0, column=4, padx=3)
                self.field_rows.append((name_var, col_var, del_btn))
        else:
            for _ in range(5):
                self.add_field_row()
        self.refresh_receiver_options()

    def add_field_row(self):
        row = len(self.field_rows)
        name_var = tk.StringVar()
        col_var = tk.StringVar()
        line = ttk.Frame(self.field_container)
        line.grid(row=row, column=0, sticky="w", pady=2)
        ttk.Label(line, text="字段名：").grid(row=0, column=0)
        ttk.Entry(line, textvariable=name_var, width=14).grid(row=0, column=1, padx=3)
        ttk.Label(line, text="对应列：").grid(row=0, column=2)
        cb = ttk.Combobox(line, textvariable=col_var, state="readonly", width=6)
        cb["values"] = self.col_options
        cb.grid(row=0, column=3, padx=3)
        del_btn = ttk.Button(line, text="删除", command=lambda w=line, nv=name_var, cv=col_var: self.del_field_row(w, nv, cv))
        del_btn.grid(row=0, column=4, padx=3)
        self.field_rows.append((name_var, col_var, del_btn))
        name_var.trace_add("write", lambda *args: self.refresh_receiver_options())
        self.refresh_receiver_options()

    def del_field_row(self, widget, name_var, col_var):
        widget.destroy()
        self.field_rows.remove((name_var, col_var, widget))
        self.refresh_receiver_options()

    # ========= 改动：同时支持 xls / xlsx 读取工作表 =========
    def select_file(self):
        path = filedialog.askopenfilename(filetypes=[("Excel 文件", "*.xls;*.xlsx"), ("All", "*.*")])
        if not path:
            return
        self.file_path.set(path)
        ext = os.path.splitext(path)[1].lower()
        self.sheet_list = []
        try:
            if ext == ".xls":
                wb = xlrd.open_workbook(path)
                self.sheet_list = wb.sheet_names()
            elif ext == ".xlsx":
                wb = load_workbook(path, read_only=True)
                self.sheet_list = wb.sheetnames
            else:
                messagebox.showerror("错误", "仅支持 .xls .xlsx")
                return
        except Exception as e:
            messagebox.showerror("读取文件失败", str(e))
            return
        self.sheet_combo["values"] = self.sheet_list
        if self.sheet_list:
            self.selected_sheet.set(self.sheet_list[0])
            self.on_sheet_change()
        self.log(f"✅ 已加载文件：{path}，工作表：{self.sheet_list}")

    # ========= 改动：兼容 xls / xlsx 读取表头 =========
    def on_sheet_change(self, event=None):
        fp = self.file_path.get()
        sheet_name = self.selected_sheet.get()
        if not fp or not sheet_name:
            return
        ext = os.path.splitext(fp)[1].lower()
        self.header_fields = []
        try:
            if ext == ".xls":
                wb = xlrd.open_workbook(fp)
                ws = wb.sheet_by_name(sheet_name)
                max_row = ws.nrows
                if self.use_header.get() and ws.nrows > 0:
                    for ci in range(ws.ncols):
                        h = str(ws.cell_value(0, ci)).strip()
                        if h:
                            self.header_fields.append(h)
                self.log(f"📌【xls】识别表头：{self.header_fields}，总行数：{ws.nrows}")
            elif ext == ".xlsx":
                wb = load_workbook(fp, read_only=True, data_only=True)
                ws = wb[sheet_name]
                rows = list(ws.iter_rows(values_only=True))
                max_row = len(rows)
                if self.use_header.get() and len(rows) > 0:
                    for cell_val in rows[0]:
                        h = str(cell_val).strip() if cell_val is not None else ""
                        if h:
                            self.header_fields.append(h)
                self.log(f"📌【xlsx】识别表头：{self.header_fields}，总行数：{max_row}")
        except Exception as e:
            self.log(f"⚠️读取表格失败：{e}")
            return
        self.refresh_receiver_options()
        self.switch_field_mode()

    # ========= 改动：统一读取单元格，兼容两种格式 =========
    def read_table_obj(self, fp, sheet_name):
        ext = os.path.splitext(fp)[1].lower()
        if ext == ".xls":
            wb = xlrd.open_workbook(fp)
            ws = wb.sheet_by_name(sheet_name)
            return {"type": "xls", "wb": wb, "ws": ws}
        elif ext == ".xlsx":
            wb = load_workbook(fp, read_only=True, data_only=True)
            ws = wb[sheet_name]
            rows = list(ws.iter_rows(values_only=True))
            return {"type": "xlsx", "rows": rows}

    def read_cell_value(self, table_obj, row_idx, col_idx):
        try:
            if table_obj["type"] == "xls":
                ws = table_obj["ws"]
                val = str(ws.cell_value(row_idx, col_idx)).strip()
            else:
                rows = table_obj["rows"]
                val = str(rows[row_idx][col_idx]).strip() if rows[row_idx][col_idx] is not None else ""
            return val if val else self.empty_fill_text
        except IndexError:
            return self.empty_fill_text

    def get_field_mapping(self):
        mapping = {}
        if self.field_source.get() == "auto":
            for idx, fname in enumerate(self.header_fields):
                mapping[fname] = idx
        else:
            for (name_var, col_var, btn) in self.field_rows:
                fname = name_var.get().strip()
                c = col_var.get().strip()
                if fname and c:
                    mapping[fname] = self.col2idx(c)
        return mapping

    def preview_data(self):
        if self.source_mode.get() == "manual":
            messagebox.showinfo("提示", "手动模式无需预览表格，直接填写收件邮箱和次数即可")
            return
        fp = self.file_path.get()
        sheet_name = self.selected_sheet.get()
        if not fp or not sheet_name:
            messagebox.showwarning("提示", "先选择Excel文件")
            return
        field_map = self.get_field_mapping()
        if len(field_map) == 0:
            messagebox.showwarning("提示", "没有可用字段！")
            return
        try:
            show_start = int(self.start_row_show.get())
            show_end = int(self.end_row_show.get())
        except ValueError:
            messagebox.showerror("错误", "起始行、结束行必须是数字！")
            return
        if show_start <= 0:
            messagebox.showerror("错误", "起始行必须 ≥1")
            return
        table_obj = self.read_table_obj(fp, sheet_name)
        if table_obj["type"] == "xls":
            total = table_obj["ws"].nrows
        else:
            total = len(table_obj["rows"])
        self.log(f"\n===== 预览范围：Excel【{show_start}行 ~ {show_end if show_end != 0 else total}行】 =====")
        for show_line in range(show_start, (show_end if show_end != 0 else total) + 1):
            arr_idx = show_line - 1
            if arr_idx >= total:
                break
            row_data = {fname: self.read_cell_value(table_obj, arr_idx, col) for fname, col in field_map.items()}
            self.log(f"【第{show_line}行】 | " + " | ".join(f"{k}:{v}" for k, v in row_data.items()))
            if show_line >= show_start + 4:
                self.log("......（预览只展示前5条）")
                break

    def start_send_thread(self):
        threading.Thread(target=self.start_send, daemon=True).start()

    def stop_send(self):
        self.is_running = False
        self.log("\n🛑 用户点击停止，准备终止发送...")
        self.btn_start.config(state="normal")
        self.btn_stop.config(state="disabled")

    def pick_sender(self, sender_list, round_index):
        if self.sender_choose_mode.get() == "round":
            s = sender_list[round_index % len(sender_list)]
            return s, round_index + 1
        return random.choice(sender_list), round_index

    def start_send(self):
        # 点开始发送时自动保存当前全部设置
        self.save_config()

        mail_subject = self.mail_title.get().strip()
        tmp = self.get_template()
        sender_list = self.get_selected_sender_list()
        if len(sender_list) == 0:
            messagebox.showerror("错误", "请至少勾选一个有效的发件账号（邮箱+授权码+SMTP不能为空）")
            return

        # 间隔解析
        try:
            if self.sleep_mode.get() == "fixed":
                sleep_sec = float(self.fixed_sec.get())
                r_min = r_max = None
            else:
                r_min = float(self.rand_min.get())
                r_max = float(self.rand_max.get())
                if r_min >= r_max:
                    messagebox.showerror("错误", "随机最小值必须小于最大值！")
                    return
                sleep_sec = None
        except ValueError:
            messagebox.showerror("错误", "间隔必须填写数字！")
            return

        round_index = 0
        ok = 0
        fail = 0
        self.is_running = True
        self.btn_start.config(state="disabled")
        self.btn_stop.config(state="normal")

        # ========== 手动模式 ==========
        if self.source_mode.get() == "manual":
            try:
                count = int(self.manual_count.get())
            except ValueError:
                messagebox.showerror("错误", "发送次数必须是数字！")
                return
            if count <= 0:
                messagebox.showerror("错误", "发送次数必须 ≥1")
                return
            to_addr = self.recv_manual.get().strip()
            if not to_addr:
                messagebox.showwarning("提示", "手动模式请填写收件邮箱！")
                return

            self.log(f"\n===== 手动模式开始发送，共 {count} 封，收件：{to_addr} =====")
            # 校验并日志警告，不拦截
            if not self.is_valid_email(to_addr):
                self.log(f"⚠️ 警告：收件地址【{to_addr}】邮箱格式不规范，仍然尝试发送")
            for n in range(1, count + 1):
                if not self.is_running:
                    self.log("🛑 发送已被手动停止！")
                    break
                current_sender, round_index = self.pick_sender(sender_list, round_index)
                try:
                    html = self.safe_format(tmp, {})
                    msg = MIMEText(html, "html", "utf-8")
                    if current_sender['name']:
                        msg["From"] = f"{Header(current_sender['name'], 'utf-8')} <{current_sender['email']}>"
                    else:
                        msg["From"] = current_sender['email']
                    msg["To"] = to_addr
                    msg["Subject"] = Header(mail_subject, "utf-8")
                    # 改动：使用账号独立smtp配置
                    host = current_sender["smtp_host"]
                    port = int(current_sender["smtp_port"])
                    with smtplib.SMTP_SSL(host, port, timeout=10) as smtp:
                        smtp.login(current_sender['email'], current_sender['auth'])
                        smtp.sendmail(current_sender['email'], to_addr, msg.as_string())
                    self.log(f"✅【第{n}/{count}封】【{current_sender['email']}@{host}:{port}】 {to_addr} 发送成功")
                    ok += 1
                    if not self.is_running:
                        break
                    wait = sleep_sec if self.sleep_mode.get() == "fixed" else random.uniform(r_min, r_max)
                    self.log(f"⏱ 等待 {wait:.2f} 秒后发送下一封")
                    time.sleep(wait)
                except Exception as e:
                    self.log(f"❌【第{n}/{count}封】【{current_sender['email']}】 {to_addr} 失败：{str(e)}")
                    fail += 1

        # ========== Excel 表格模式 ==========
        else:
            fp = self.file_path.get()
            sheet_name = self.selected_sheet.get()
            if not all([fp, sheet_name]):
                messagebox.showerror("错误", "文件不能为空！")
                return
            field_map = self.get_field_mapping()
            if len(field_map) == 0:
                messagebox.showwarning("提示", "没有可用字段！")
                return
            try:
                show_start = int(self.start_row_show.get())
                show_end = int(self.end_row_show.get())
            except ValueError:
                messagebox.showerror("错误", "起始行、结束行必须是数字！")
                return
            if show_start <= 0:
                messagebox.showerror("错误", "起始行必须 ≥1")
                return

            mode = self.recv_mode.get()
            fixed_recv = ""
            if mode == "excel":
                receiver_fname = self.receiver_field.get()
                if receiver_fname not in field_map:
                    messagebox.showwarning("提示", "请选择有效的收件邮箱字段！")
                    return
            else:
                fixed_recv = self.recv_manual.get().strip()
                if not fixed_recv:
                    messagebox.showwarning("提示", "请填写手动收件邮箱！")
                    return
                if not self.is_valid_email(fixed_recv):
                    self.log(f"⚠️ 警告：固定收件地址【{fixed_recv}】邮箱格式不规范，仍然尝试发送")

            try:
                table_obj = self.read_table_obj(fp, sheet_name)
                if table_obj["type"] == "xls":
                    total = table_obj["ws"].nrows
                else:
                    total = len(table_obj["rows"])
            except Exception as e:
                messagebox.showerror("读取失败", str(e))
                return

            actual_end = show_end if show_end != 0 else total
            self.log(f"\n===== 表格模式开始发送，范围：【{show_start}行 ~ {actual_end}行】，勾选账号：{len(sender_list)} =====")
            for show_line in range(show_start, actual_end + 1):
                if not self.is_running:
                    self.log("🛑 发送已被手动停止！")
                    break
                arr_idx = show_line - 1
                if arr_idx >= total:
                    self.log(f"⚠️【第{show_line}行】超出总行数，跳过")
                    fail += 1
                    continue
                row_dict = {fname: self.read_cell_value(table_obj, arr_idx, col) for fname, col in field_map.items()}
                to_addr = row_dict.get(self.receiver_field.get(), "") if mode == "excel" else fixed_recv
                if to_addr == self.empty_fill_text:
                    to_addr = ""
                if not to_addr:
                    self.log(f"⚠️【第{show_line}行】无收件邮箱，跳过")
                    fail += 1
                    continue
                if not self.is_valid_email(to_addr):
                    self.log(f"⚠️【第{show_line}行】警告：收件地址【{to_addr}】邮箱格式不规范，仍然尝试发送")

                current_sender, round_index = self.pick_sender(sender_list, round_index)
                try:
                    html = self.safe_format(tmp, row_dict)
                    msg = MIMEText(html, "html", "utf-8")
                    if current_sender['name']:
                        msg["From"] = f"{Header(current_sender['name'], 'utf-8')} <{current_sender['email']}>"
                    else:
                        msg["From"] = current_sender['email']
                    msg["To"] = to_addr
                    msg["Subject"] = Header(mail_subject, "utf-8")
                    host = current_sender["smtp_host"]
                    port = int(current_sender["smtp_port"])
                    with smtplib.SMTP_SSL(host, port, timeout=10) as smtp:
                        smtp.login(current_sender['email'], current_sender['auth'])
                        smtp.sendmail(current_sender['email'], to_addr, msg.as_string())
                    self.log(f"✅【第{show_line}行】【{current_sender['email']}@{host}:{port}】 {to_addr} 发送成功")
                    ok += 1
                    if not self.is_running:
                        break
                    wait = sleep_sec if self.sleep_mode.get() == "fixed" else random.uniform(r_min, r_max)
                    self.log(f"⏱【第{show_line}行】等待 {wait:.2f} 秒")
                    time.sleep(wait)
                except Exception as e:
                    self.log(f"❌【第{show_line}行】【{current_sender['email']}】 {to_addr} 失败：{str(e)}")
                    fail += 1

        self.is_running = False
        self.btn_start.config(state="normal")
        self.btn_stop.config(state="disabled")
        self.log(f"\n===== 发送结束：成功{ok}，失败{fail} =====")
        messagebox.showinfo("完成", f"成功：{ok} 失败：{fail}")


if __name__ == "__main__":
    root = tk.Tk()
    app = EmailSendGUI(root)
    root.mainloop()
