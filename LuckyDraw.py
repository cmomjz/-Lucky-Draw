# -*- coding: utf-8 -*-
"""
2027 TUV NORD 尾牙抽獎程式

依賴：
    pip install openpyxl pillow

執行：
    python TUV_NORD_2027_Lottery.py

封裝 EXE：
    pip install pyinstaller
    pyinstaller --noconfirm --clean --onefile --windowed --name TUV_NORD_2027_Lottery TUV_NORD_2027_Lottery.py
"""

from __future__ import annotations

import json
import random
import tkinter as tk
from dataclasses import dataclass, asdict
from datetime import datetime
from pathlib import Path
from tkinter import colorchooser, filedialog, messagebox, simpledialog, ttk
from typing import Optional

try:
    from openpyxl import Workbook, load_workbook
except ImportError as exc:
    raise SystemExit("缺少 openpyxl，請先執行：pip install openpyxl pillow") from exc

try:
    from PIL import Image, ImageTk
except ImportError as exc:
    raise SystemExit("缺少 Pillow，請先執行：pip install openpyxl pillow") from exc


APP_TITLE = "2027 TUV NORD 尾牙"
BASE_DIR = Path.home() / "TUV_NORD_Lottery_Data"
CONFIG_FILE = BASE_DIR / "lottery_config.json"
STATE_FILE = BASE_DIR / "lottery_state.json"
AUTOSAVE_RESULTS = BASE_DIR / "中獎结果_自動儲存.xlsx"

DEFAULT_PRIZES = [
    {"name": "特等獎", "count": 1},
    {"name": "一等獎", "count": 3},
    {"name": "二等獎", "count": 5},
    {"name": "三等獎", "count": 10},
]

BLUE_DARK = "#F5F0E7"
BLUE_MID = "#0B5796"
BLUE = "#118BD0"
BLUE_LIGHT = "#38BDF2"
CYAN = "#5EDCFF"
WHITE = "#FFFFFF"
INK = "#17324D"
MUTED = "#CCE6F8"
GOLD = "#F5C451"
PANEL = "#0A3B68"
DANGER = "#D9534F"
SUCCESS = "#30C48D"
RED_PANEL = "#A91E2C"
RED_DEEP = "#771521"
RED_BORDER = "#D94A55"


@dataclass
class Person:
    uid: str
    name: str
    department: str = ""
    employee_id: str = ""


@dataclass
class Winner:
    uid: str
    name: str
    department: str
    employee_id: str
    prize: str
    won_at: str



class RoundedButton(tk.Canvas):
    def __init__(self, parent, text, command, bg, fg=WHITE, active_bg=BLUE_LIGHT, width=150, height=44, radius=18, font=("Microsoft YaHei UI", 11, "bold")):
        super().__init__(parent, width=width, height=height, bg=parent.cget("bg"), highlightthickness=0, bd=0, cursor="hand2")
        self._text, self._command, self._bg, self._active = text, command, bg, active_bg
        self._fg, self._font, self._radius = fg, font, radius
        self.bind("<Configure>", lambda e: self._draw(self._bg))
        self.bind("<Enter>", lambda e: self._draw(self._active))
        self.bind("<Leave>", lambda e: self._draw(self._bg))
        self.bind("<Button-1>", lambda e: self._command())
        self._draw(self._bg)

    def _draw(self, color):
        self.delete("all")
        w=max(20,self.winfo_width()); h=max(20,self.winfo_height()); r=min(self._radius,h//2,w//2)
        self.create_arc(1,1,1+2*r,1+2*r,start=90,extent=90,fill=color,outline=color)
        self.create_arc(w-1-2*r,1,w-1,1+2*r,start=0,extent=90,fill=color,outline=color)
        self.create_arc(w-1-2*r,h-1-2*r,w-1,h-1,start=270,extent=90,fill=color,outline=color)
        self.create_arc(1,h-1-2*r,1+2*r,h-1,start=180,extent=90,fill=color,outline=color)
        self.create_rectangle(1+r,1,w-1-r,h-1,fill=color,outline=color)
        self.create_rectangle(1,1+r,w-1,h-1-r,fill=color,outline=color)
        self.create_text(w/2,h/2,text=self._text,fill=self._fg,font=self._font)

    def configure(self, cnf=None, **kwargs):
        if "text" in kwargs: self._text=kwargs.pop("text")
        if "bg" in kwargs: self._bg=kwargs.pop("bg")
        if kwargs: super().configure(cnf or {}, **kwargs)
        self._draw(self._bg)
    config = configure

class LotteryApp:
    def __init__(self, root: tk.Tk) -> None:
        BASE_DIR.mkdir(parents=True, exist_ok=True)
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("1280x760")
        self.root.minsize(1000, 650)
        self.root.configure(bg=BLUE_DARK)

        self.people: list[Person] = []
        self.winners: list[Winner] = []
        self.prizes: list[dict] = [p.copy() for p in DEFAULT_PRIZES]
        self.current_prize_index = 0

        self.is_rolling = False
        self.rolling_job: Optional[str] = None
        self.current_candidate: Optional[Person] = None
        self.background_path = ""
        self.logo_path = ""
        self.logo_original: Optional[Image.Image] = None
        self.logo_photo: Optional[ImageTk.PhotoImage] = None
        self.background_original: Optional[Image.Image] = None
        self.background_photo: Optional[ImageTk.PhotoImage] = None
        self.title_text = APP_TITLE
        self.title_color = INK
        self.title_font_size = 30

        self.title_var = tk.StringVar(value=self.title_text)
        self.name_var = tk.StringVar(value="請先匯入 Excel 名單")
        self.detail_var = tk.StringVar(value="支援姓名、部門、工號")
        self.prize_var = tk.StringVar()
        self.status_var = tk.StringVar(value="尚未匯入名單")
        self.count_var = tk.StringVar(value="總人數 0  ·  已中獎 0  ·  剩餘 0")

        self._configure_styles()
        self._build_ui()
        self._bind_shortcuts()
        self._load_config()
        self._load_state()
        self._refresh_all()

    def _configure_styles(self) -> None:
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure(
            "Blue.TCombobox",
            fieldbackground=PANEL,
            background=BLUE,
            foreground=WHITE,
            arrowcolor=WHITE,
            padding=8,
        )
        style.map(
            "Blue.TCombobox",
            fieldbackground=[("readonly", PANEL)],
            selectbackground=[("readonly", PANEL)],
            selectforeground=[("readonly", WHITE)],
        )
        style.configure(
            "Treeview",
            background=PANEL,
            fieldbackground=PANEL,
            foreground=WHITE,
            rowheight=44,
            borderwidth=0,
            font=("Microsoft YaHei UI", 14, "bold"),
        )
        style.configure(
            "Treeview.Heading",
            background=BLUE_MID,
            foreground=WHITE,
            relief="flat",
            font=("Microsoft YaHei UI", 12, "bold"),
        )
        style.map("Treeview", background=[("selected", BLUE)], foreground=[("selected", WHITE)])

    def _rounded_panel(self, parent: tk.Widget, bg: str = PANEL, radius: int = 20, border: str = "#176FA6", border_width: int = 3):
        outer = tk.Frame(parent, bg=BLUE_DARK)
        canvas = tk.Canvas(outer, bg=BLUE_DARK, highlightthickness=0, bd=0)
        canvas.pack(fill="both", expand=True)
        inner = tk.Frame(canvas, bg=bg)
        window_id = canvas.create_window(12, 12, window=inner, anchor="nw")

        def redraw(event=None):
            w = max(40, canvas.winfo_width())
            h = max(40, canvas.winfo_height())
            r = min(radius, w // 2, h // 2)
            canvas.delete("roundrect")
            canvas.create_arc(2, 2, 2+r*2, 2+r*2, start=90, extent=90, fill=bg, outline=border, width=border_width, tags="roundrect")
            canvas.create_arc(w-2-r*2, 2, w-2, 2+r*2, start=0, extent=90, fill=bg, outline=border, width=border_width, tags="roundrect")
            canvas.create_arc(w-2-r*2, h-2-r*2, w-2, h-2, start=270, extent=90, fill=bg, outline=border, width=border_width, tags="roundrect")
            canvas.create_arc(2, h-2-r*2, 2+r*2, h-2, start=180, extent=90, fill=bg, outline=border, width=border_width, tags="roundrect")
            canvas.create_rectangle(2+r, 2, w-2-r, h-2, fill=bg, outline="", tags="roundrect")
            canvas.create_rectangle(2, 2+r, w-2, h-2-r, fill=bg, outline="", tags="roundrect")
            canvas.create_line(2+r, 2, w-2-r, 2, fill=border, width=border_width, tags="roundrect")
            canvas.create_line(2+r, h-2, w-2-r, h-2, fill=border, width=border_width, tags="roundrect")
            canvas.create_line(2, 2+r, 2, h-2-r, fill=border, width=border_width, tags="roundrect")
            canvas.create_line(w-2, 2+r, w-2, h-2-r, fill=border, width=border_width, tags="roundrect")
            canvas.tag_lower("roundrect")
            canvas.coords(window_id, 14, 14)
            canvas.itemconfigure(window_id, width=max(1,w-28), height=max(1,h-28))
        canvas.bind("<Configure>", redraw)
        return outer, inner

    def _build_ui(self) -> None:
        self.canvas = tk.Canvas(self.root, bg=BLUE_DARK, highlightthickness=0)
        self.canvas.pack(fill="both", expand=True)
        self.canvas.bind("<Configure>", self._on_resize)

        self.content = tk.Frame(self.canvas, bg=BLUE_DARK)
        self.canvas_window = self.canvas.create_window(0, 0, window=self.content, anchor="nw")

        top = tk.Frame(self.content, bg=BLUE_DARK)
        top.pack(fill="x", padx=34, pady=(22, 8))

        self.title_label = tk.Label(
            top,
            textvariable=self.title_var,
            bg=BLUE_DARK,
            fg=INK,
            font=("Microsoft YaHei UI", self.title_font_size, "bold"),
        )
        self.logo_label = tk.Label(
            top, text="點擊上傳\n公司 LOGO", bg=BLUE_DARK, fg=INK,
            font=("Microsoft YaHei UI", 10, "bold"), cursor="hand2",
            width=14, height=3
        )
        self.logo_label.pack(side="left", padx=(0, 18))
        self.logo_label.bind("<Button-1>", lambda _e: self.choose_logo())

        self.title_label.pack(side="left", expand=True)

        self.fullscreen_button = self._button(top, "全螢幕 F11", self.toggle_fullscreen, BLUE_MID, width=11)
        self.fullscreen_button.pack(side="right", padx=(10, 0))

        main = tk.Frame(self.content, bg=BLUE_DARK)
        main.pack(fill="both", expand=True, padx=34, pady=10)
        main.grid_columnconfigure(0, weight=4)
        main.grid_columnconfigure(1, weight=2)
        main.grid_rowconfigure(0, weight=1)

        stage_box, stage = self._rounded_panel(main, RED_PANEL, radius=24, border=RED_BORDER, border_width=4)
        stage_box.grid(row=0, column=0, sticky="nsew", padx=(0, 14))
        stage.grid_rowconfigure(1, weight=1)
        stage.grid_columnconfigure(0, weight=1)

        prize_bar = tk.Frame(stage, bg=RED_DEEP)
        prize_bar.grid(row=0, column=0, sticky="ew")
        tk.Label(
            prize_bar,
            textvariable=self.prize_var,
            bg=RED_DEEP,
            fg="#FFE6A3",
            font=("Microsoft YaHei UI", 20, "bold"),
            pady=13,
        ).pack()

        name_area = tk.Frame(stage, bg=RED_PANEL)
        name_area.grid(row=1, column=0, sticky="nsew", padx=20, pady=15)
        name_area.grid_rowconfigure(0, weight=1)
        name_area.grid_columnconfigure(0, weight=1)

        self.name_label = tk.Label(
            name_area,
            textvariable=self.name_var,
            bg=RED_PANEL,
            fg=WHITE,
            font=("Microsoft YaHei UI", 46, "bold"),
            justify="center",
            wraplength=760,
        )
        self.name_label.grid(row=0, column=0, sticky="nsew")

        self.detail_label = tk.Label(
            name_area,
            textvariable=self.detail_var,
            bg=RED_PANEL,
            fg="#FFE3B5",
            font=("Microsoft YaHei UI", 34, "bold"),
        )
        self.detail_label.grid(row=1, column=0, pady=(0, 10))

        controls = tk.Frame(stage, bg=RED_PANEL)
        controls.grid(row=2, column=0, sticky="ew", padx=18, pady=18)
        controls.grid_columnconfigure(0, weight=1)
        controls.grid_columnconfigure(1, weight=1)

        self.start_button = self._button(
            controls, "開始抽獎", self.toggle_lottery, "#E4A72C", font_size=20, height=2
        )
        self.start_button.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 12))

        self.prize_combo = ttk.Combobox(
            controls,
            state="readonly",
            style="Blue.TCombobox",
            font=("Microsoft YaHei UI", 12, "bold"),
        )
        self.prize_combo.grid(row=1, column=0, sticky="ew", padx=(0, 6))
        self.prize_combo.bind("<<ComboboxSelected>>", self._on_prize_selected)

        self._button(controls, "獎項設定", self.open_prize_settings, GOLD).grid(
            row=1, column=1, sticky="ew", padx=(6, 0)
        )

        side_box, side = self._rounded_panel(main, PANEL, radius=24, border="#1679B5", border_width=3)
        side_box.grid(row=0, column=1, sticky="nsew")
        side.grid_rowconfigure(1, weight=1)
        side.grid_columnconfigure(0, weight=1)

        tk.Label(
            side,
            text="中獎記錄",
            bg=BLUE_MID,
            fg=WHITE,
            font=("Microsoft YaHei UI", 15, "bold"),
            pady=12,
        ).grid(row=0, column=0, sticky="ew")

        columns = ("prize", "name", "department")
        self.tree = ttk.Treeview(side, columns=columns, show="headings")
        self.tree.heading("prize", text="獎項")
        self.tree.heading("name", text="姓名")
        self.tree.heading("department", text="部門")
        self.tree.column("prize", width=90, anchor="center")
        self.tree.column("name", width=120, anchor="center")
        self.tree.column("department", width=120, anchor="center")
        self.tree.grid(row=1, column=0, sticky="nsew", padx=10, pady=10)

        scrollbar = ttk.Scrollbar(side, orient="vertical", command=self.tree.yview)
        scrollbar.grid(row=1, column=1, sticky="ns", pady=10, padx=(0, 8))
        self.tree.configure(yscrollcommand=scrollbar.set)

        tk.Label(
            side,
            textvariable=self.count_var,
            bg=PANEL,
            fg=MUTED,
            font=("Microsoft YaHei UI", 10),
            pady=8,
        ).grid(row=2, column=0, columnspan=2, sticky="ew")

        bottom = tk.Frame(self.content, bg=BLUE_DARK)
        bottom.pack(fill="x", padx=34, pady=(4, 22))

        buttons = [
            ("匯入 Excel 名單", self.import_excel, "#2C7DA0"),
            ("上傳公司 LOGO", self.choose_logo, "#3478A8"),
            ("修改標題", self.change_title, "#7B659B"),
            ("匯出中獎結果", self.export_results, "#39866D"),
            ("復原最後中獎", self.undo_last_winner, "#B57D2C"),
            ("重設全部", self.reset_all, "#A94A52"),
        ]
        for text, command, color in buttons:
            self._button(bottom, text, command, color).pack(side="left", padx=(0, 8))

        tk.Label(
            bottom,
            textvariable=self.status_var,
            bg=BLUE_DARK,
            fg=INK,
            font=("Microsoft YaHei UI", 10),
        ).pack(side="right", padx=8)

    def _button(
        self, parent: tk.Widget, text: str, command, color: str,
        width: int = 0, font_size: int = 10, height: int = 1,
    ):
        pixel_width = 122 if not width else max(92, width * 9)
        pixel_height = 36 if height == 1 else 54
        return RoundedButton(
            parent, text, command, color,
            fg=WHITE if color != GOLD else INK,
            width=pixel_width, height=pixel_height, radius=14,
            font=("Microsoft YaHei UI", font_size, "bold"),
        )

    def _bind_shortcuts(self) -> None:
        self.root.bind("<F11>", lambda _event: self.toggle_fullscreen())
        self.root.bind("<Escape>", lambda _event: self.exit_fullscreen())
        self.root.bind("<space>", lambda _event: self.toggle_lottery())
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    def _on_resize(self, event: tk.Event) -> None:
        self.canvas.itemconfigure(self.canvas_window, width=event.width, height=event.height)
        if self.background_original:
            image = self.background_original.copy()
            image.thumbnail((event.width, event.height), Image.Resampling.LANCZOS)
            canvas_image = Image.new("RGB", (event.width, event.height), (245, 240, 231))
            x = (event.width - image.width) // 2
            y = (event.height - image.height) // 2
            canvas_image.paste(image, (x, y))
            overlay = Image.new("RGBA", canvas_image.size, (245, 240, 231, 35))
            canvas_image = Image.alpha_composite(canvas_image.convert("RGBA"), overlay)
            self.background_photo = ImageTk.PhotoImage(canvas_image)
            self.canvas.delete("background")
            self.canvas.create_image(0, 0, image=self.background_photo, anchor="nw", tags="background")
            self.canvas.tag_lower("background")

    def _refresh_all(self) -> None:
        self._refresh_prizes()
        self._refresh_winner_tree()
        self._refresh_counts()
        self.title_var.set(self.title_text)
        self.title_label.configure(fg=self.title_color, font=("Microsoft YaHei UI", self.title_font_size, "bold"))
        self._refresh_logo()

    def _refresh_prizes(self) -> None:
        values = [self._prize_display(i) for i in range(len(self.prizes))]
        self.prize_combo["values"] = values
        if not values:
            self.prize_var.set("請先設定獎項")
            self.prize_combo.set("")
            return
        self.current_prize_index = min(self.current_prize_index, len(values) - 1)
        self.prize_combo.current(self.current_prize_index)
        self.prize_var.set(values[self.current_prize_index])

    def _prize_display(self, index: int) -> str:
        prize = self.prizes[index]
        won = sum(1 for w in self.winners if w.prize == prize["name"])
        remaining = max(0, int(prize["count"]) - won)
        return f"{prize['name']}  ·  共 {prize['count']} 名  ·  剩餘 {remaining} 名"

    def _refresh_winner_tree(self) -> None:
        for item in self.tree.get_children():
            self.tree.delete(item)
        for winner in reversed(self.winners):
            self.tree.insert("", "end", values=(winner.prize, winner.name, winner.department))

    def _refresh_counts(self) -> None:
        remaining = len(self.available_people())
        self.count_var.set(f"總人數 {len(self.people)}  ·  已中獎 {len(self.winners)}  ·  剩餘 {remaining}")
        if self.people:
            self.status_var.set(f"名單已加载：{len(self.people)} 人")
        else:
            self.status_var.set("尚未匯入名單")

    def _on_prize_selected(self, _event=None) -> None:
        selected = self.prize_combo.current()
        if selected >= 0:
            self.current_prize_index = selected
            self.prize_var.set(self._prize_display(selected))

    def available_people(self) -> list[Person]:
        winner_ids = {winner.uid for winner in self.winners}
        return [person for person in self.people if person.uid not in winner_ids]

    def current_prize(self) -> Optional[dict]:
        if not self.prizes:
            return None
        if self.current_prize_index >= len(self.prizes):
            self.current_prize_index = 0
        return self.prizes[self.current_prize_index]

    def prize_remaining(self, prize_name: str) -> int:
        prize = next((p for p in self.prizes if p["name"] == prize_name), None)
        if not prize:
            return 0
        won = sum(1 for w in self.winners if w.prize == prize_name)
        return max(0, int(prize["count"]) - won)

    def toggle_lottery(self) -> None:
        if self.is_rolling:
            self.stop_lottery()
        else:
            self.start_lottery()

    def start_lottery(self) -> None:
        if not self.people:
            messagebox.showwarning("提示", "請先匯入 Excel 名單。")
            return
        prize = self.current_prize()
        if not prize:
            messagebox.showwarning("提示", "請先設定獎項。")
            return
        if self.prize_remaining(prize["name"]) <= 0:
            messagebox.showinfo("獎項已完成", f"{prize['name']} 的中獎人數已經抽滿。")
            return
        if not self.available_people():
            messagebox.showinfo("抽獎結束", "所有人員都已經中獎，沒有可抽取人員。")
            return

        self.is_rolling = True
        self.start_button.configure(text="停止抽獎", bg="#173B5F")
        self.status_var.set("抽獎進行中，按空白鍵或點擊按鈕停止")
        self._roll_once()

    def _roll_once(self) -> None:
        if not self.is_rolling:
            return
        available = self.available_people()
        if not available:
            self.stop_lottery()
            return
        self.current_candidate = random.SystemRandom().choice(available)
        self.name_var.set(self.current_candidate.name)
        details = [x for x in [self.current_candidate.department, self.current_candidate.employee_id] if x]
        self.detail_var.set("  ·  ".join(details) if details else "幸運抽取中…")
        self.rolling_job = self.root.after(55, self._roll_once)

    def stop_lottery(self) -> None:
        if not self.is_rolling:
            return
        self.is_rolling = False
        if self.rolling_job:
            self.root.after_cancel(self.rolling_job)
            self.rolling_job = None

        available = self.available_people()
        if not available:
            self.start_button.configure(text="開始抽獎", bg="#E4A72C")
            return

        # 停止瞬间重新使用系统安全随机数确定最终中獎者，避免滚动速度影响结果。
        winner_person = random.SystemRandom().choice(available)
        prize = self.current_prize()
        if not prize:
            return

        winner = Winner(
            uid=winner_person.uid,
            name=winner_person.name,
            department=winner_person.department,
            employee_id=winner_person.employee_id,
            prize=prize["name"],
            won_at=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        )
        self.winners.append(winner)
        self.current_candidate = winner_person
        self.name_var.set(winner.name)
        details = [x for x in [winner.department, winner.employee_id] if x]
        self.detail_var.set("  ·  ".join(details) if details else f"恭喜獲得 {winner.prize}")
        self.name_label.configure(fg=GOLD)
        self.root.after(1200, lambda: self.name_label.configure(fg=WHITE))

        self.start_button.configure(text="開始抽獎", bg="#E4A72C")
        self.status_var.set(f"恭喜 {winner.name} 獲得 {winner.prize}")
        self._save_state()
        self._autosave_results()
        self._refresh_all()

    def import_excel(self) -> None:
        if self.is_rolling:
            return
        file_path = filedialog.askopenfilename(
            title="選擇人員名單 Excel",
            filetypes=[("Excel 檔案", "*.xlsx"), ("所有檔案", "*.*")],
        )
        if not file_path:
            return
        try:
            workbook = load_workbook(file_path, read_only=True, data_only=True)
            sheet = workbook.active
            rows = list(sheet.iter_rows(values_only=True))
            workbook.close()
            if not rows:
                raise ValueError("Excel 為空。")

            headers = [str(v).strip() if v is not None else "" for v in rows[0]]
            header_map = {self._normalize_header(h): i for i, h in enumerate(headers)}
            name_col = self._find_column(header_map, ["姓名", "名字", "name", "employee name", "員工姓名"])
            dept_col = self._find_column(header_map, ["部門", "department", "dept", "所屬部門"])
            id_col = self._find_column(header_map, ["工號", "員工編號", "employee id", "employeeid", "id", "staff id"])

            start_index = 1
            if name_col is None:
                # 如果沒有表头，则默认第一列是姓名，从第一行开始讀取。
                name_col = 0
                dept_col = 1 if len(headers) > 1 else None
                id_col = 2 if len(headers) > 2 else None
                start_index = 0

            loaded: list[Person] = []
            used_uids: set[str] = set()
            duplicate_counter: dict[str, int] = {}
            for row_number, row in enumerate(rows[start_index:], start=start_index + 1):
                name = self._cell_text(row, name_col)
                if not name:
                    continue
                dept = self._cell_text(row, dept_col)
                employee_id = self._cell_text(row, id_col)
                base_uid = employee_id or f"{name}|{dept}"
                duplicate_counter[base_uid] = duplicate_counter.get(base_uid, 0) + 1
                uid = base_uid
                if uid in used_uids:
                    uid = f"{base_uid}|row{row_number}|{duplicate_counter[base_uid]}"
                used_uids.add(uid)
                loaded.append(Person(uid=uid, name=name, department=dept, employee_id=employee_id))

            if not loaded:
                raise ValueError("未讀取到有效姓名，請確認姓名位於「姓名/Name」欄，或第一欄。")

            if self.winners:
                replace = messagebox.askyesno(
                    "更換名單",
                    "匯入新名單會清空目前中獎記錄。是否繼續？",
                )
                if not replace:
                    return

            self.people = loaded
            self.winners.clear()
            self.name_var.set("準備開始")
            self.detail_var.set(f"已成功匯入 {len(loaded)} 人")
            self._save_state()
            self._refresh_all()
            messagebox.showinfo("匯入成功", f"已匯入 {len(loaded)} 人。\n已自動排除空白列。")
        except Exception as exc:
            messagebox.showerror("匯入失敗", f"無法讀取該 Excel 檔案：\n{exc}")

    @staticmethod
    def _normalize_header(value: str) -> str:
        return " ".join(value.strip().lower().replace("_", " ").split())

    @staticmethod
    def _find_column(header_map: dict[str, int], aliases: list[str]) -> Optional[int]:
        normalized_aliases = {LotteryApp._normalize_header(x) for x in aliases}
        for header, index in header_map.items():
            if header in normalized_aliases:
                return index
        return None

    @staticmethod
    def _cell_text(row: tuple, index: Optional[int]) -> str:
        if index is None or index >= len(row) or row[index] is None:
            return ""
        value = row[index]
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value).strip()

    def open_prize_settings(self) -> None:
        if self.is_rolling:
            return
        window = tk.Toplevel(self.root)
        window.title("獎項設定")
        window.geometry("520x480")
        window.resizable(False, False)
        window.configure(bg=BLUE_DARK)
        window.transient(self.root)
        window.grab_set()

        tk.Label(
            window,
            text="獎項設定",
            bg=BLUE_DARK,
            fg=WHITE,
            font=("Microsoft YaHei UI", 20, "bold"),
        ).pack(pady=(20, 10))

        listbox = tk.Listbox(
            window,
            bg=PANEL,
            fg=WHITE,
            selectbackground=BLUE,
            selectforeground=WHITE,
            bd=0,
            height=11,
            font=("Microsoft YaHei UI", 12),
        )
        listbox.pack(fill="both", expand=True, padx=24, pady=10)

        def refresh_list() -> None:
            listbox.delete(0, "end")
            for item in self.prizes:
                listbox.insert("end", f"{item['name']}    {item['count']} 名")

        def add_prize() -> None:
            name = simpledialog.askstring("新增獎項", "獎項名稱：", parent=window)
            if not name or not name.strip():
                return
            if any(p["name"] == name.strip() for p in self.prizes):
                messagebox.showwarning("提示", "獎項名稱不能重複。", parent=window)
                return
            count = simpledialog.askinteger("新增獎項", "中獎人數：", parent=window, minvalue=1, maxvalue=9999)
            if count:
                self.prizes.append({"name": name.strip(), "count": count})
                refresh_list()

        def edit_prize() -> None:
            selected = listbox.curselection()
            if not selected:
                return
            index = selected[0]
            old = self.prizes[index]
            name = simpledialog.askstring("修改獎項", "獎項名稱：", initialvalue=old["name"], parent=window)
            if not name or not name.strip():
                return
            if any(i != index and p["name"] == name.strip() for i, p in enumerate(self.prizes)):
                messagebox.showwarning("提示", "獎項名稱不能重複。", parent=window)
                return
            count = simpledialog.askinteger(
                "修改獎項", "中獎人數：", initialvalue=old["count"], parent=window, minvalue=1, maxvalue=9999
            )
            if count:
                old_name = old["name"]
                old["name"] = name.strip()
                old["count"] = count
                for winner in self.winners:
                    if winner.prize == old_name:
                        winner.prize = old["name"]
                refresh_list()

        def delete_prize() -> None:
            selected = listbox.curselection()
            if not selected:
                return
            index = selected[0]
            prize_name = self.prizes[index]["name"]
            if any(w.prize == prize_name for w in self.winners):
                messagebox.showwarning("無法刪除", "該獎項已有中獎記錄，請先重設或復原對應記錄。", parent=window)
                return
            if messagebox.askyesno("確認刪除", f"刪除獎項“{prize_name}”？", parent=window):
                self.prizes.pop(index)
                refresh_list()

        button_frame = tk.Frame(window, bg=BLUE_DARK)
        button_frame.pack(fill="x", padx=24, pady=(4, 20))
        self._button(button_frame, "新增", add_prize, BLUE).pack(side="left", padx=(0, 8))
        self._button(button_frame, "修改", edit_prize, BLUE_MID).pack(side="left", padx=(0, 8))
        self._button(button_frame, "刪除", delete_prize, DANGER).pack(side="left", padx=(0, 8))

        def save_close() -> None:
            if not self.prizes:
                messagebox.showwarning("提示", "請至少保留一個獎項。", parent=window)
                return
            self.current_prize_index = min(self.current_prize_index, len(self.prizes) - 1)
            self._save_config()
            self._save_state()
            self._refresh_all()
            window.destroy()

        self._button(button_frame, "儲存並關閉", save_close, SUCCESS).pack(side="right")
        refresh_list()

    def choose_background(self) -> None:
        path = filedialog.askopenfilename(
            title="選擇背景圖片",
            filetypes=[("圖片檔案", "*.png *.jpg *.jpeg *.webp"), ("所有檔案", "*.*")],
        )
        if not path:
            return
        try:
            self.background_original = Image.open(path).convert("RGB")
            self.background_path = path
            self._save_config()
            self._on_resize(type("Event", (), {"width": self.root.winfo_width(), "height": self.root.winfo_height()})())
        except Exception as exc:
            messagebox.showerror("背景圖錯誤", f"無法開啟該圖片：\n{exc}")

    def choose_logo(self) -> None:
        path = filedialog.askopenfilename(
            title="選擇公司 LOGO",
            filetypes=[("圖片檔案", "*.png *.jpg *.jpeg *.webp"), ("所有檔案", "*.*")],
        )
        if not path:
            return
        try:
            self.logo_original = Image.open(path).convert("RGBA")
            self.logo_path = path
            self._refresh_logo()
            self._save_config()
        except Exception as exc:
            messagebox.showerror("LOGO 錯誤", f"無法開啟該圖片：\n{exc}")

    def _refresh_logo(self) -> None:
        if not hasattr(self, "logo_label"):
            return
        if not self.logo_original:
            self.logo_label.configure(image="", text="點擊上傳\n公司 LOGO", width=14, height=3)
            return
        image = self.logo_original.copy()
        image.thumbnail((180, 66), Image.Resampling.LANCZOS)
        self.logo_photo = ImageTk.PhotoImage(image)
        self.logo_label.configure(image=self.logo_photo, text="", width=180, height=66)

    def change_title(self) -> None:
        window = tk.Toplevel(self.root)
        window.title("修改標題")
        window.geometry("460x330")
        window.resizable(False, False)
        window.configure(bg=BLUE_DARK)
        window.transient(self.root)
        window.grab_set()

        tk.Label(window, text="修改標題", bg=BLUE_DARK, fg=INK,
                 font=("Microsoft YaHei UI", 18, "bold")).pack(pady=(20, 12))

        form = tk.Frame(window, bg=BLUE_DARK)
        form.pack(fill="x", padx=32)
        tk.Label(form, text="標題文字", bg=BLUE_DARK, fg=INK,
                 font=("Microsoft YaHei UI", 11, "bold")).pack(anchor="w")
        title_entry = tk.Entry(form, font=("Microsoft YaHei UI", 13), relief="flat", bd=0)
        title_entry.pack(fill="x", ipady=7, pady=(6, 16))
        title_entry.insert(0, self.title_text)

        size_row = tk.Frame(form, bg=BLUE_DARK)
        size_row.pack(fill="x")
        tk.Label(size_row, text="字體大小", bg=BLUE_DARK, fg=INK,
                 font=("Microsoft YaHei UI", 11, "bold")).pack(side="left")
        size_var = tk.IntVar(value=self.title_font_size)
        size_spin = tk.Spinbox(size_row, from_=18, to=72, textvariable=size_var, width=6,
                               font=("Microsoft YaHei UI", 11), justify="center")
        size_spin.pack(side="right")

        preview = tk.Label(form, text="標題預覽", bg=BLUE_DARK, fg=self.title_color,
                           font=("Microsoft YaHei UI", min(self.title_font_size, 36), "bold"))
        preview.pack(fill="x", pady=(20, 12))

        def update_preview(*_args):
            try:
                val = max(18, min(72, int(size_var.get())))
            except (ValueError, tk.TclError):
                val = 30
            preview.configure(text=title_entry.get() or "標題預覽",
                              font=("Microsoft YaHei UI", min(val, 36), "bold"))

        title_entry.bind("<KeyRelease>", update_preview)
        size_spin.configure(command=update_preview)

        buttons = tk.Frame(window, bg=BLUE_DARK)
        buttons.pack(fill="x", padx=32, pady=(4, 18))

        def choose_color():
            color = colorchooser.askcolor(color=self.title_color, title="選擇標題文字顏色", parent=window)[1]
            if color:
                preview.configure(fg=color)
                preview.selected_color = color

        def save_title():
            text = title_entry.get().strip()
            if not text:
                messagebox.showwarning("提示", "請輸入標題。", parent=window)
                return
            try:
                size = max(18, min(72, int(size_var.get())))
            except (ValueError, tk.TclError):
                messagebox.showwarning("提示", "字體大小請輸入 18 至 72。", parent=window)
                return
            self.title_text = text
            self.title_font_size = size
            self.title_color = getattr(preview, "selected_color", self.title_color)
            self.title_var.set(self.title_text)
            self.title_label.configure(fg=self.title_color, font=("Microsoft YaHei UI", self.title_font_size, "bold"))
            self._save_config()
            window.destroy()

        self._button(buttons, "文字顏色", choose_color, "#7B659B").pack(side="left")
        self._button(buttons, "儲存", save_title, "#39866D").pack(side="right")
        update_preview()

    def export_results(self) -> None:
        if not self.winners:
            messagebox.showinfo("提示", "尚無中獎記錄。")
            return
        default_name = f"2027_TUV_NORD_尾牙_中獎结果_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
        path = filedialog.asksaveasfilename(
            title="匯出中獎結果",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel 檔案", "*.xlsx")],
        )
        if not path:
            return
        try:
            self._write_results_excel(Path(path))
            messagebox.showinfo("匯出成功", f"中獎結果已儲存至：\n{path}")
        except Exception as exc:
            messagebox.showerror("匯出失敗", str(exc))

    def _write_results_excel(self, path: Path) -> None:
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "中獎结果"
        sheet.append(["獎項", "姓名", "部門", "工號", "中獎時間"])
        for winner in self.winners:
            sheet.append([winner.prize, winner.name, winner.department, winner.employee_id, winner.won_at])
        widths = {"A": 16, "B": 20, "C": 24, "D": 18, "E": 22}
        for col, width in widths.items():
            sheet.column_dimensions[col].width = width
        sheet.freeze_panes = "A2"
        workbook.save(path)

    def _autosave_results(self) -> None:
        if not self.winners:
            return
        try:
            self._write_results_excel(AUTOSAVE_RESULTS)
        except Exception:
            pass

    def undo_last_winner(self) -> None:
        if self.is_rolling:
            return
        if not self.winners:
            messagebox.showinfo("提示", "沒有可以復原的中獎記錄。")
            return
        last = self.winners[-1]
        if not messagebox.askyesno("復原中獎", f"確定復原 {last.name} 的 {last.prize} 中獎記錄？"):
            return
        self.winners.pop()
        self.name_var.set("已復原最後一次中獎")
        self.detail_var.set(last.name)
        self._save_state()
        self._autosave_results()
        self._refresh_all()

    def reset_all(self) -> None:
        if self.is_rolling:
            return
        if not messagebox.askyesno(
            "重設全部",
            "這會清空所有中獎記錄，但保留目前人員名單、標題、背景和獎項設定。\n\n確定繼續？",
        ):
            return
        self.winners.clear()
        self.name_var.set("準備開始")
        self.detail_var.set(f"目前名單共 {len(self.people)} 人")
        self._save_state()
        try:
            if AUTOSAVE_RESULTS.exists():
                AUTOSAVE_RESULTS.unlink()
        except OSError:
            pass
        self._refresh_all()

    def toggle_fullscreen(self) -> None:
        current = bool(self.root.attributes("-fullscreen"))
        self.root.attributes("-fullscreen", not current)

    def exit_fullscreen(self) -> None:
        self.root.attributes("-fullscreen", False)

    def _save_config(self) -> None:
        data = {
            "title": self.title_text,
            "title_color": self.title_color,
            "title_font_size": self.title_font_size,
            "background_path": self.background_path,
            "logo_path": self.logo_path,
            "prizes": self.prizes,
        }
        CONFIG_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")

    def _load_config(self) -> None:
        if not CONFIG_FILE.exists():
            self._save_config()
            return
        try:
            data = json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
            self.title_text = str(data.get("title", APP_TITLE))
            self.title_color = str(data.get("title_color", INK))
            self.title_font_size = int(data.get("title_font_size", 30))
            prizes = data.get("prizes")
            if isinstance(prizes, list) and prizes:
                valid = []
                for item in prizes:
                    name = str(item.get("name", "")).strip()
                    count = int(item.get("count", 0))
                    if name and count > 0:
                        valid.append({"name": name, "count": count})
                if valid:
                    self.prizes = valid
            logo_path = str(data.get("logo_path", ""))
            if logo_path and Path(logo_path).exists():
                self.logo_path = logo_path
                self.logo_original = Image.open(logo_path).convert("RGBA")
            path = str(data.get("background_path", ""))
            if path and Path(path).exists():
                self.background_path = path
                self.background_original = Image.open(path).convert("RGB")
        except Exception:
            pass

    def _save_state(self) -> None:
        data = {
            "people": [asdict(person) for person in self.people],
            "winners": [asdict(winner) for winner in self.winners],
            "prizes": self.prizes,
            "current_prize_index": self.current_prize_index,
        }
        STATE_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")

    def _load_state(self) -> None:
        if not STATE_FILE.exists():
            return
        try:
            data = json.loads(STATE_FILE.read_text(encoding="utf-8"))
            self.people = [Person(**item) for item in data.get("people", [])]
            self.winners = [Winner(**item) for item in data.get("winners", [])]
            if isinstance(data.get("prizes"), list) and data["prizes"]:
                self.prizes = data["prizes"]
            self.current_prize_index = int(data.get("current_prize_index", 0))
            if self.winners:
                last = self.winners[-1]
                self.name_var.set(last.name)
                details = [x for x in [last.department, last.employee_id] if x]
                self.detail_var.set("  ·  ".join(details) if details else last.prize)
            elif self.people:
                self.name_var.set("準備開始")
                self.detail_var.set(f"已恢復名單，共 {len(self.people)} 人")
        except Exception:
            self.people = []
            self.winners = []

    def on_close(self) -> None:
        if self.is_rolling:
            self.is_rolling = False
        self._save_config()
        self._save_state()
        self.root.destroy()


def main() -> None:
    root = tk.Tk()
    app = LotteryApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
