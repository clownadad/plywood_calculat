# -*- coding: utf-8 -*-
import json
import math
import os
import re
import sqlite3
import tkinter as tk
from dataclasses import dataclass
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

from matplotlib import patches
from matplotlib import pyplot as plt
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as XLImage
from PIL import Image, ImageTk


DB_PATH = "workshop.db"


@dataclass
class SheetItem:
    id: int
    kind: str
    width_mm: int
    height_mm: int
    thickness_mm: float
    quantity: int
    purchase_date: str
    price_per_m2: float
    created_at: str = ""


@dataclass
class PartItem:
    name: str
    width_mm: int
    height_mm: int


class DB:
    def __init__(self, db_path=DB_PATH):
        self.db_path = db_path
        self.conn = sqlite3.connect(self.db_path)
        self.conn.row_factory = sqlite3.Row
        self._init_db()

    def _init_db(self):
        cur = self.conn.cursor()
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS sheets (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kind TEXT NOT NULL,
                width_mm INTEGER NOT NULL,
                height_mm INTEGER NOT NULL,
                thickness_mm REAL NOT NULL,
                quantity INTEGER NOT NULL,
                purchase_date TEXT,
                price_per_m2 REAL NOT NULL,
                created_at TEXT NOT NULL
            )
            """
        )
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS orders (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                order_name TEXT NOT NULL,
                thickness_mm REAL NOT NULL,
                kerf_mm REAL NOT NULL,
                parts_json TEXT NOT NULL,
                sheets_used INTEGER NOT NULL,
                waste_percent REAL NOT NULL,
                total_cost REAL NOT NULL,
                layout_image_path TEXT,
                created_at TEXT NOT NULL
            )
            """
        )
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS placements (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                order_id INTEGER NOT NULL,
                sheet_index INTEGER NOT NULL,
                sheet_width_mm INTEGER NOT NULL,
                sheet_height_mm INTEGER NOT NULL,
                part_name TEXT NOT NULL,
                x_mm INTEGER NOT NULL,
                y_mm INTEGER NOT NULL,
                width_mm INTEGER NOT NULL,
                height_mm INTEGER NOT NULL,
                FOREIGN KEY(order_id) REFERENCES orders(id)
            )
            """
        )
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS finished_products (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                product_name TEXT NOT NULL,
                quantity INTEGER NOT NULL,
                order_ref TEXT,
                material_cost REAL NOT NULL,
                created_at TEXT NOT NULL
            )
            """
        )
        self.conn.commit()

    def add_sheet(self, kind, width_mm, height_mm, thickness_mm, quantity, purchase_date, price_per_m2):
        self.conn.execute(
            """
            INSERT INTO sheets(kind, width_mm, height_mm, thickness_mm, quantity, purchase_date, price_per_m2, created_at)
            VALUES(?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                kind,
                int(width_mm),
                int(height_mm),
                float(thickness_mm),
                int(quantity),
                purchase_date,
                float(price_per_m2),
                datetime.now().isoformat(timespec="seconds"),
            ),
        )
        self.conn.commit()

    def list_sheets(self):
        rows = self.conn.execute(
            "SELECT * FROM sheets ORDER BY thickness_mm, purchase_date, id"
        ).fetchall()
        return [SheetItem(**dict(r)) for r in rows]

    def list_available_sheets(self, thickness_mm):
        rows = self.conn.execute(
            """
            SELECT * FROM sheets
            WHERE quantity > 0 AND ABS(thickness_mm - ?) < 0.001
            ORDER BY CASE kind WHEN 'scrap' THEN 0 ELSE 1 END, purchase_date, id
            """,
            (float(thickness_mm),),
        ).fetchall()
        return [SheetItem(**dict(r)) for r in rows]

    def decrement_sheet(self, sheet_id):
        self.conn.execute("UPDATE sheets SET quantity = quantity - 1 WHERE id = ? AND quantity > 0", (sheet_id,))
        self.conn.commit()

    def delete_sheets(self, sheet_ids):
        if not sheet_ids:
            return
        marks = ",".join("?" for _ in sheet_ids)
        self.conn.execute(f"DELETE FROM sheets WHERE id IN ({marks})", tuple(sheet_ids))
        self.conn.commit()

    def add_scrap(self, width_mm, height_mm, thickness_mm, price_per_m2):
        if width_mm < 80 or height_mm < 80:
            return
        self.add_sheet(
            kind="scrap",
            width_mm=int(width_mm),
            height_mm=int(height_mm),
            thickness_mm=float(thickness_mm),
            quantity=1,
            purchase_date=datetime.now().date().isoformat(),
            price_per_m2=float(price_per_m2),
        )

    def save_order(self, order_payload, placements):
        cur = self.conn.cursor()
        cur.execute(
            """
            INSERT INTO orders(order_name, thickness_mm, kerf_mm, parts_json, sheets_used, waste_percent, total_cost, layout_image_path, created_at)
            VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                order_payload["order_name"],
                order_payload["thickness_mm"],
                order_payload["kerf_mm"],
                json.dumps(order_payload["parts"], ensure_ascii=False),
                order_payload["sheets_used"],
                order_payload["waste_percent"],
                order_payload["total_cost"],
                order_payload["layout_image_path"],
                datetime.now().isoformat(timespec="seconds"),
            ),
        )
        order_id = cur.lastrowid
        for p in placements:
            cur.execute(
                """
                INSERT INTO placements(order_id, sheet_index, sheet_width_mm, sheet_height_mm, part_name, x_mm, y_mm, width_mm, height_mm)
                VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    order_id,
                    p["sheet_index"],
                    p["sheet_w"],
                    p["sheet_h"],
                    p["name"],
                    p["x"],
                    p["y"],
                    p["w"],
                    p["h"],
                ),
            )
        self.conn.commit()
        return order_id

    def get_orders(self):
        return self.conn.execute("SELECT * FROM orders ORDER BY id DESC").fetchall()

    def get_placements(self, order_id):
        return self.conn.execute(
            "SELECT * FROM placements WHERE order_id = ? ORDER BY sheet_index, id", (order_id,)
        ).fetchall()

    def add_finished_product(self, product_name, quantity, order_ref, material_cost):
        self.conn.execute(
            """
            INSERT INTO finished_products(product_name, quantity, order_ref, material_cost, created_at)
            VALUES(?, ?, ?, ?, ?)
            """,
            (
                product_name,
                int(quantity),
                order_ref,
                float(material_cost),
                datetime.now().isoformat(timespec="seconds"),
            ),
        )
        self.conn.commit()

    def list_finished_products(self):
        return self.conn.execute(
            "SELECT * FROM finished_products ORDER BY id DESC"
        ).fetchall()


class Optimizer:
    @staticmethod
    def parse_parts(raw_text):
        parts = []
        lines = [line.strip() for line in raw_text.splitlines() if line.strip()]
        for line in lines:
            # Поддержка 2 форматов:
            # 1) название,ширина,высота,количество
            # 2) название ширина высота количество
            if "," in line:
                chunks = [x.strip() for x in line.split(",")]
                if len(chunks) != 4:
                    raise ValueError("Формат: название ширина высота количество")
                name, w, h, qty = chunks
            else:
                chunks = [x.strip() for x in re.split(r"\s+", line) if x.strip()]
                if len(chunks) < 4:
                    raise ValueError("Формат: название ширина высота количество")
                name = " ".join(chunks[:-3])
                w, h, qty = chunks[-3:]

            w = int(float(w))
            h = int(float(h))
            qty = int(float(qty))
            if w <= 0 or h <= 0 or qty <= 0:
                raise ValueError("Размеры и количество должны быть > 0")
            for idx in range(qty):
                suffix = f" #{idx + 1}" if qty > 1 else ""
                parts.append(PartItem(f"{name}{suffix}", w, h))
        parts.sort(key=lambda p: max(p.width_mm, p.height_mm), reverse=True)
        return parts

    @staticmethod
    def pack_on_sheet(parts, sheet_w, sheet_h, kerf_mm):
        x = 0
        y = 0
        row_h = 0
        placed = []
        not_placed = []

        for part in parts:
            candidates = [(part.width_mm, part.height_mm), (part.height_mm, part.width_mm)]
            chosen = None
            for w, h in candidates:
                need_w = w + (kerf_mm if x > 0 else 0)
                if x + need_w <= sheet_w and y + h <= sheet_h:
                    chosen = (w, h, need_w)
                    break

            if not chosen:
                x = 0
                y += row_h + kerf_mm
                row_h = 0
                for w, h in candidates:
                    if w <= sheet_w and y + h <= sheet_h:
                        chosen = (w, h, w)
                        break

            if not chosen:
                not_placed.append(part)
                continue

            w, h, need_w = chosen
            px = x + (kerf_mm if x > 0 else 0)
            placed.append({"name": part.name, "x": px, "y": y, "w": w, "h": h})
            x += need_w
            row_h = max(row_h, h)

        return placed, not_placed

    def optimize(self, all_parts, sheets, kerf_mm):
        remaining = list(all_parts)
        all_placements = []
        used_sheets = []

        while remaining:
            chosen_sheet = None
            placed_on_current = []

            for sheet in sheets:
                candidate_placed, candidate_not = self.pack_on_sheet(
                    remaining, sheet.width_mm, sheet.height_mm, kerf_mm
                )
                if not candidate_placed:
                    continue
                if chosen_sheet is None or len(candidate_placed) > len(placed_on_current):
                    chosen_sheet = sheet
                    placed_on_current = candidate_placed
                    remaining_candidate = candidate_not

            if chosen_sheet is None:
                break

            used_sheets.append(chosen_sheet)
            all_placements.append(
                {
                    "sheet": chosen_sheet,
                    "placements": placed_on_current,
                }
            )
            remaining = remaining_candidate

        return all_placements, remaining, used_sheets


class App:
    def __init__(self):
        self.db = DB()
        self.optimizer = Optimizer()
        self.last_result = None
        self.custom_excel_path = ""
        self.custom_image_path = ""
        self.custom_image_paths = []
        self.custom_image_shapes = []
        self.canvas_image_refs = []
        self.pending_scraps = []
        # Сдвиг/поворот картинки на превью (мм и градусы), ключ — индекс детали на листе #1.
        self.part_image_adjustments = {}
        self._selected_part_idx = None
        self._layout_view = None
        self._image_canvas_ids = {}
        self._drag_last = None

        self.root = tk.Tk()
        self.root.title("Учетчик обрезков - ЧПУ мастерская")
        self.root.geometry("1200x760")

        self._build_ui()
        self.refresh_sheets_table()

    def _build_ui(self):
        nb = ttk.Notebook(self.root)
        nb.pack(fill=tk.BOTH, expand=True)

        self.tab_inventory = ttk.Frame(nb)
        self.tab_order = ttk.Frame(nb)
        nb.add(self.tab_inventory, text="Склад материалов")
        nb.add(self.tab_order, text="Заказ и раскрой")

        self._build_inventory_tab()
        self._build_order_tab()

    def _build_inventory_tab(self):
        form = ttk.LabelFrame(self.tab_inventory, text="Добавить лист", padding=10)
        form.pack(fill=tk.X, padx=10, pady=10)

        self.kind_var = tk.StringVar(value="full")
        self.width_var = tk.StringVar(value="1000")
        self.height_var = tk.StringVar(value="800")
        self.thickness_var = tk.StringVar(value="18")
        self.quantity_var = tk.StringVar(value="1")
        self.date_var = tk.StringVar(value=datetime.now().date().isoformat())
        self.price_var = tk.StringVar(value="1200")

        fields = [
            ("Тип", self.kind_var),
            ("Ширина, мм", self.width_var),
            ("Высота, мм", self.height_var),
            ("Толщина, мм", self.thickness_var),
            ("Количество", self.quantity_var),
            ("Дата закупки", self.date_var),
            ("Цена, руб/м2", self.price_var),
        ]

        for i, (label, var) in enumerate(fields):
            ttk.Label(form, text=label).grid(row=0, column=i * 2, sticky="w", padx=4, pady=2)
            if label == "Тип":
                cb = ttk.Combobox(form, textvariable=var, values=["full", "scrap"], width=8, state="readonly")
                cb.grid(row=0, column=i * 2 + 1, padx=4)
            else:
                ttk.Entry(form, textvariable=var, width=10).grid(row=0, column=i * 2 + 1, padx=4)

        ttk.Button(form, text="Добавить", command=self.add_sheet).grid(row=0, column=15, padx=8)
        ttk.Button(form, text="Удалить выбранные", command=self.delete_selected_sheets).grid(
            row=0, column=16, padx=8
        )

        self.sheet_tree = ttk.Treeview(
            self.tab_inventory,
            columns=("id", "kind", "size", "thk", "qty", "date", "price"),
            show="headings",
            selectmode="extended",
            height=20,
        )
        for col, text, w in [
            ("id", "ID", 60),
            ("kind", "Тип", 100),
            ("size", "Размер", 150),
            ("thk", "Толщина", 100),
            ("qty", "Кол-во", 90),
            ("date", "Дата", 120),
            ("price", "Цена руб/м2", 120),
        ]:
            self.sheet_tree.heading(col, text=text)
            self.sheet_tree.column(col, width=w, anchor="center")
        self.sheet_tree.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        product_frame = ttk.LabelFrame(self.tab_inventory, text="Склад готовых изделий", padding=8)
        product_frame.pack(fill=tk.BOTH, expand=False, padx=10, pady=(0, 10))
        self.product_tree = ttk.Treeview(
            product_frame,
            columns=("id", "name", "qty", "order", "cost", "date"),
            show="headings",
            height=8,
        )
        for col, text, w in [
            ("id", "ID", 60),
            ("name", "Изделие", 220),
            ("qty", "Кол-во", 90),
            ("order", "Заказ", 220),
            ("cost", "Мат. себестоимость", 150),
            ("date", "Дата", 160),
        ]:
            self.product_tree.heading(col, text=text)
            self.product_tree.column(col, width=w, anchor="center")
        self.product_tree.pack(fill=tk.BOTH, expand=True)

    def _build_order_tab(self):
        top = ttk.Frame(self.tab_order)
        top.pack(fill=tk.X, padx=10, pady=10)

        self.order_name = tk.StringVar(value=f"Заказ {datetime.now().strftime('%d.%m.%Y %H:%M')}")
        self.order_thk = tk.StringVar(value="18")
        self.order_kerf = tk.StringVar(value="4")
        self.product_qty_var = tk.StringVar(value="1")
        self.only_full_sheets_var = tk.BooleanVar(value=False)

        ttk.Label(top, text="Название заказа").grid(row=0, column=0, sticky="w")
        ttk.Entry(top, textvariable=self.order_name, width=40).grid(row=0, column=1, padx=5)
        ttk.Label(top, text="Толщина, мм").grid(row=0, column=2, sticky="w")
        ttk.Entry(top, textvariable=self.order_thk, width=10).grid(row=0, column=3, padx=5)
        ttk.Label(top, text="Толщина пилы (kerf), мм").grid(row=0, column=4, sticky="w")
        ttk.Entry(top, textvariable=self.order_kerf, width=10).grid(row=0, column=5, padx=5)
        ttk.Button(top, text="Загрузить детали из Excel", command=self.load_parts_from_excel).grid(
            row=0, column=6, padx=8
        )
        ttk.Label(top, text="Кол-во изделий").grid(row=0, column=7, sticky="w")
        ttk.Entry(top, textvariable=self.product_qty_var, width=8).grid(row=0, column=8, padx=5)

        body = ttk.Panedwindow(self.tab_order, orient=tk.HORIZONTAL)
        body.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        left = ttk.Frame(body)
        right = ttk.Frame(body)
        body.add(left, weight=1)
        body.add(right, weight=2)

        ttk.Label(
            left,
            text="Детали (строка: название ширина высота количество)",
        ).pack(anchor="w")
        self.parts_text = tk.Text(left, height=22, width=45)
        self.parts_text.pack(fill=tk.BOTH, expand=True, pady=5)
        self.parts_text.insert(
            "1.0",
            "Полка 300 200 4\nБоковина 500 200 2\nПеремычка 400 100 3",
        )

        btn_frame = ttk.Frame(left)
        btn_frame.pack(fill=tk.X, pady=4)
        ttk.Button(btn_frame, text="Рассчитать раскрой", command=self.run_calculation).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_frame, text="Сохранить заказ + Excel", command=self.save_order_and_export).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_frame, text="Выбрать картинки", command=self.choose_custom_image).pack(
            side=tk.LEFT, padx=2
        )
        ttk.Button(btn_frame, text="Не учитывать картинку", command=self.clear_custom_images).pack(
            side=tk.LEFT, padx=2
        )
        ttk.Button(btn_frame, text="Сохранить на склад изделие", command=self.save_finished_product).pack(
            side=tk.LEFT, padx=2
        )

        image_opt = ttk.Frame(left)
        image_opt.pack(fill=tk.X, pady=4)
        self.img_width_var = tk.StringVar(value="900")
        self.img_height_var = tk.StringVar(value="500")
        self.use_image_shape_size_var = tk.BooleanVar(value=True)
        ttk.Label(image_opt, text="Размер картинки в Excel: ширина(px)").pack(side=tk.LEFT, padx=(0, 4))
        ttk.Entry(image_opt, textvariable=self.img_width_var, width=8).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Label(image_opt, text="высота(px)").pack(side=tk.LEFT, padx=(0, 4))
        ttk.Entry(image_opt, textvariable=self.img_height_var, width=8).pack(side=tk.LEFT)
        ttk.Checkbutton(
            image_opt,
            text="Использовать форму изображения для размеров детали",
            variable=self.use_image_shape_size_var,
        ).pack(side=tk.LEFT, padx=(12, 0))

        self.result_label = ttk.Label(left, text="", foreground="blue", justify=tk.LEFT)
        self.result_label.pack(fill=tk.X, pady=8)

        self.canvas = tk.Canvas(right, bg="white")
        self.canvas.pack(fill=tk.BOTH, expand=True)
        self.canvas_hint = ttk.Label(
            right,
            text=(
                "Превью: клик по детали с картинкой — выделение; перетаскивание — сдвиг изображения; "
                "колёсико мыши — поворот (±5°). Координаты раскроя в Excel не меняются."
            ),
            wraplength=720,
            justify=tk.LEFT,
            foreground="#555",
        )
        self.canvas_hint.pack(fill=tk.X, pady=(0, 4))
        self.canvas.bind("<Enter>", lambda e: self.canvas.focus_set())
        self.canvas.bind("<Button-1>", self._on_canvas_press)
        self.canvas.bind("<B1-Motion>", self._on_canvas_drag)
        self.canvas.bind("<ButtonRelease-1>", self._on_canvas_release)
        self.canvas.bind("<MouseWheel>", self._on_canvas_wheel)
        self.canvas.bind("<Button-4>", self._on_canvas_wheel)
        self.canvas.bind("<Button-5>", self._on_canvas_wheel)

        select_frame = ttk.LabelFrame(
            right, text="Выбор кусков со склада (мультивыбор)", padding=8
        )
        select_frame.pack(fill=tk.X, pady=6)
        self.order_sheet_tree = ttk.Treeview(
            select_frame,
            columns=("id", "kind", "size", "thk", "qty"),
            show="headings",
            selectmode="extended",
            height=7,
        )
        for col, text, w in [
            ("id", "ID", 60),
            ("kind", "Тип", 90),
            ("size", "Размер", 130),
            ("thk", "Толщина", 90),
            ("qty", "Кол-во", 80),
        ]:
            self.order_sheet_tree.heading(col, text=text)
            self.order_sheet_tree.column(col, width=w, anchor="center")
        self.order_sheet_tree.pack(fill=tk.X, expand=True)
        ttk.Button(
            select_frame, text="Обновить список кусков", command=self.refresh_order_sheet_table
        ).pack(anchor="e", pady=(6, 0))
        ttk.Checkbutton(
            select_frame,
            text="Показывать только целые листы",
            variable=self.only_full_sheets_var,
            command=self.refresh_order_sheet_table,
        ).pack(anchor="w", pady=(4, 0))

    def add_sheet(self):
        try:
            self.db.add_sheet(
                kind=self.kind_var.get(),
                width_mm=int(self.width_var.get()),
                height_mm=int(self.height_var.get()),
                thickness_mm=float(self.thickness_var.get()),
                quantity=int(self.quantity_var.get()),
                purchase_date=self.date_var.get(),
                price_per_m2=float(self.price_var.get()),
            )
            self.refresh_sheets_table()
            messagebox.showinfo("Успех", "Лист добавлен в базу")
        except Exception as exc:
            messagebox.showerror("Ошибка", str(exc))

    def delete_selected_sheets(self):
        selected_ids = []
        for iid in self.sheet_tree.selection():
            vals = self.sheet_tree.item(iid, "values")
            if vals:
                selected_ids.append(int(vals[0]))
        if not selected_ids:
            messagebox.showwarning("Внимание", "Выберите строки для удаления")
            return
        if not messagebox.askyesno(
            "Подтверждение",
            f"Удалить выбранные позиции со склада: {len(selected_ids)} шт.?",
        ):
            return
        self.db.delete_sheets(selected_ids)
        self.refresh_sheets_table()

    def refresh_sheets_table(self):
        for iid in self.sheet_tree.get_children():
            self.sheet_tree.delete(iid)
        for s in self.db.list_sheets():
            self.sheet_tree.insert(
                "",
                tk.END,
                values=(
                    s.id,
                    "Обрезок" if s.kind == "scrap" else "Целый лист",
                    f"{s.width_mm}x{s.height_mm}",
                    s.thickness_mm,
                    s.quantity,
                    s.purchase_date,
                    round(s.price_per_m2, 2),
                ),
            )
        self.refresh_order_sheet_table()
        self.refresh_finished_products_table()

    def refresh_finished_products_table(self):
        if not hasattr(self, "product_tree"):
            return
        for iid in self.product_tree.get_children():
            self.product_tree.delete(iid)
        for row in self.db.list_finished_products():
            self.product_tree.insert(
                "",
                tk.END,
                values=(
                    row["id"],
                    row["product_name"],
                    row["quantity"],
                    row["order_ref"],
                    round(row["material_cost"], 2),
                    row["created_at"],
                ),
            )

    def refresh_order_sheet_table(self):
        if not hasattr(self, "order_sheet_tree"):
            return
        for iid in self.order_sheet_tree.get_children():
            self.order_sheet_tree.delete(iid)
        for s in self.db.list_sheets():
            if s.quantity <= 0:
                continue
            if self.only_full_sheets_var.get() and s.kind != "full":
                continue
            self.order_sheet_tree.insert(
                "",
                tk.END,
                values=(
                    s.id,
                    "Обрезок" if s.kind == "scrap" else "Лист",
                    f"{s.width_mm}x{s.height_mm}",
                    s.thickness_mm,
                    s.quantity,
                ),
            )

    def run_calculation(self):
        try:
            order_name = self.order_name.get().strip()
            thickness = float(self.order_thk.get())
            kerf_mm = int(float(self.order_kerf.get()))
            parts = self.optimizer.parse_parts(self.parts_text.get("1.0", tk.END))
            if self.custom_image_paths and self.use_image_shape_size_var.get():
                self.custom_image_shapes = [
                    self._image_non_bg_bbox_size(p) for p in self.custom_image_paths
                ]
                parts = self._apply_image_shape_sizes(parts)

            available = self.db.list_available_sheets(thickness)
            selected_ids = self._get_selected_sheet_ids()
            if selected_ids:
                available = [s for s in available if s.id in selected_ids]
            if not available:
                raise ValueError("Нет доступных листов нужной толщины")

            packed, remaining, used_sheets = self.optimizer.optimize(parts, available, kerf_mm)
            if remaining:
                raise ValueError(
                    f"Не удалось разместить все детали. Осталось: {len(remaining)}"
                )

            total_sheet_area = 0
            used_part_area = 0
            total_cost = 0
            placements_flat = []

            for idx, block in enumerate(packed, start=1):
                sheet = block["sheet"]
                placements = block["placements"]
                sheet_area = sheet.width_mm * sheet.height_mm
                parts_area = sum(p["w"] * p["h"] for p in placements)

                total_sheet_area += sheet_area
                used_part_area += parts_area
                total_cost += (parts_area / 1_000_000) * sheet.price_per_m2

                for p in placements:
                    placements_flat.append(
                        {
                            "sheet_index": idx,
                            "sheet_w": sheet.width_mm,
                            "sheet_h": sheet.height_mm,
                            "name": p["name"],
                            "x": p["x"],
                            "y": p["y"],
                            "w": p["w"],
                            "h": p["h"],
                        }
                    )

            waste_percent = 0 if total_sheet_area == 0 else (1 - used_part_area / total_sheet_area) * 100
            image_path = self._save_layout_image(order_name, placements_flat)
            self.part_image_adjustments.clear()
            self._selected_part_idx = None
            self._draw_layout_on_canvas(placements_flat)

            info = (
                f"Листов нужно: {len(used_sheets)}\n"
                f"Площадь деталей: {used_part_area / 1_000_000:.3f} м2\n"
                f"Отход: {waste_percent:.2f}%\n"
                f"Себестоимость материала: {total_cost:.2f} руб\n"
                f"Фото раскладки: {image_path}"
            )
            self.result_label.config(text=info, foreground="green")

            self.pending_scraps = []
            if waste_percent > 30:
                self.pending_scraps = self._collect_largest_scraps(packed)
                self.result_label.config(
                    text=info + f"\nОстатки к сохранению: {len(self.pending_scraps)} (по кнопке сохранения заказа)",
                    foreground="green",
                )

            self.last_result = {
                "order_name": order_name,
                "thickness_mm": thickness,
                "kerf_mm": kerf_mm,
                "parts": [p.__dict__ for p in parts],
                "sheets_used": len(used_sheets),
                "waste_percent": round(waste_percent, 2),
                "total_cost": round(total_cost, 2),
                "layout_image_path": image_path,
                "placements": placements_flat,
                "used_sheet_ids": [s.id for s in used_sheets],
            }

        except Exception as exc:
            self.result_label.config(text=f"Ошибка: {exc}", foreground="red")

    def _get_selected_sheet_ids(self):
        if not hasattr(self, "order_sheet_tree"):
            return []
        ids = []
        for iid in self.order_sheet_tree.selection():
            vals = self.order_sheet_tree.item(iid, "values")
            if vals:
                ids.append(int(vals[0]))
        return ids

    def load_parts_from_excel(self):
        path = filedialog.askopenfilename(
            title="Выберите Excel с деталями",
            filetypes=[("Excel files", "*.xlsx;*.xlsm;*.xltx;*.xltm"), ("All files", "*.*")],
        )
        if not path:
            return
        try:
            wb = load_workbook(path, data_only=True)
            ws = wb.active
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                raise ValueError("Excel-файл пустой")

            header = [str(x).strip().lower() if x is not None else "" for x in rows[0]]
            data_rows = rows[1:]

            def col_index(names, fallback):
                for name in names:
                    if name in header:
                        return header.index(name)
                return fallback

            idx_name = col_index(["название", "деталь", "name", "part"], 0)
            idx_w = col_index(["ширина", "width", "w"], 1)
            idx_h = col_index(["высота", "height", "h"], 2)
            idx_q = col_index(["количество", "qty", "quantity", "count"], 3)

            lines = []
            for row in data_rows:
                if row is None:
                    continue
                name = str(row[idx_name]).strip() if idx_name < len(row) and row[idx_name] is not None else ""
                w = row[idx_w] if idx_w < len(row) else None
                h = row[idx_h] if idx_h < len(row) else None
                q = row[idx_q] if idx_q < len(row) else None
                if not name or w is None or h is None or q is None:
                    continue
                lines.append(f"{name},{int(w)},{int(h)},{int(q)}")

            if not lines:
                raise ValueError("Не найдено ни одной валидной строки деталей")

            self.parts_text.delete("1.0", tk.END)
            self.parts_text.insert("1.0", "\n".join(lines))
            self.custom_excel_path = path
            messagebox.showinfo("Успех", f"Загружено деталей: {len(lines)}")
        except Exception as exc:
            messagebox.showerror("Ошибка чтения Excel", str(exc))

    def choose_custom_image(self):
        paths = filedialog.askopenfilenames(
            title="Выберите изображения",
            filetypes=[("Images", "*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.webp"), ("All files", "*.*")],
        )
        if not paths:
            return
        self.custom_image_paths = list(paths)
        self.custom_image_path = self.custom_image_paths[0]
        self.custom_image_shapes = []
        for p in self.custom_image_paths:
            self.custom_image_shapes.append(self._image_non_bg_bbox_size(p))
        messagebox.showinfo(
            "Выбрано",
            f"Выбрано картинок: {len(self.custom_image_paths)}\n"
            f"Форма будет учтена для плотной раскладки.",
        )

    def clear_custom_images(self):
        self.custom_image_paths = []
        self.custom_image_shapes = []
        self.custom_image_path = ""
        self.use_image_shape_size_var.set(False)
        self.part_image_adjustments.clear()
        self._selected_part_idx = None
        if self.last_result and self.last_result.get("placements"):
            self._draw_layout_on_canvas(self.last_result["placements"])
        messagebox.showinfo("Готово", "Картинки отключены для раскроя.")

    def save_finished_product(self):
        if not self.last_result:
            messagebox.showwarning("Внимание", "Сначала выполните расчет раскроя")
            return
        try:
            qty = int(float(self.product_qty_var.get()))
            if qty <= 0:
                raise ValueError
        except Exception:
            messagebox.showerror("Ошибка", "Количество изделий должно быть положительным числом")
            return

        name = self.order_name.get().strip() or "Готовое изделие"
        self.db.add_finished_product(
            product_name=name,
            quantity=qty,
            order_ref=self.last_result.get("order_name", ""),
            material_cost=self.last_result.get("total_cost", 0.0),
        )
        self.refresh_finished_products_table()
        messagebox.showinfo("Успех", f"Изделие '{name}' добавлено на склад готовой продукции.")

    def _content_tight_bbox(self, pil_rgba):
        """
        Плотный прямоугольник вокруг «содержимого» картинки.
        Если альфа есть, но лист целиком непрозрачный (белый фон и т.п.),
        alpha.getbbox() даёт весь кадр — тогда берём bbox по тёмным пикселям.
        """
        pil_rgba = pil_rgba.convert("RGBA")
        full_w, full_h = pil_rgba.size
        full_area = max(1, full_w * full_h)

        alpha = pil_rgba.split()[-1]
        bbox_a = alpha.getbbox()

        lum = pil_rgba.convert("L")
        bbox_l = lum.point(lambda px: 255 if px < 245 else 0).getbbox()

        def bbox_area(b):
            if not b:
                return 0
            return (b[2] - b[0]) * (b[3] - b[1])

        # Непрозрачный холст: альфа не отсекает поля — режем по «чернилам».
        if bbox_a and bbox_area(bbox_a) >= 0.95 * full_area:
            return bbox_l
        if bbox_a:
            return bbox_a
        return bbox_l

    def _image_non_bg_bbox_size(self, path):
        try:
            pil = Image.open(path).convert("RGBA")
            full_w, full_h = pil.size
            bbox = self._content_tight_bbox(pil)
            if not bbox:
                return {"ratio_w": 1.0, "ratio_h": 1.0}
            w = max(10, bbox[2] - bbox[0])
            h = max(10, bbox[3] - bbox[1])
            ratio_w = min(1.0, max(0.05, w / max(1, full_w)))
            ratio_h = min(1.0, max(0.05, h / max(1, full_h)))
            return {"ratio_w": ratio_w, "ratio_h": ratio_h}
        except Exception:
            return {"ratio_w": 1.0, "ratio_h": 1.0}

    def _apply_image_shape_sizes(self, parts):
        if not self.custom_image_shapes:
            return parts
        adjusted = []
        for idx, part in enumerate(parts):
            shape = self.custom_image_shapes[idx % len(self.custom_image_shapes)]
            # Размер из ввода пользователя остается базовым.
            # Форма картинки только уменьшает пустые поля по коэффициентам контура.
            rw = float(shape.get("ratio_w", 1.0))
            rh = float(shape.get("ratio_h", 1.0))
            w = max(5, int(round(part.width_mm * rw)))
            h = max(5, int(round(part.height_mm * rh)))
            adjusted.append(PartItem(part.name, w, h))
        return adjusted

    def _collect_largest_scraps(self, packed_blocks):
        scraps = []
        for block in packed_blocks:
            sheet = block["sheet"]
            placements = block["placements"]
            if not placements:
                continue

            max_x2 = max(p["x"] + p["w"] for p in placements)
            max_y2 = max(p["y"] + p["h"] for p in placements)

            right_w = sheet.width_mm - max_x2
            right_h = sheet.height_mm
            bottom_w = max_x2
            bottom_h = sheet.height_mm - max_y2

            candidates = [(right_w, right_h), (bottom_w, bottom_h)]
            candidates = [c for c in candidates if c[0] > 0 and c[1] > 0]
            if not candidates:
                continue

            w, h = max(candidates, key=lambda x: x[0] * x[1])
            if w >= 80 and h >= 80:
                scraps.append(
                    {
                        "w": int(w),
                        "h": int(h),
                        "thickness_mm": sheet.thickness_mm,
                        "price_per_m2": sheet.price_per_m2,
                    }
                )
        return scraps

    def _draw_layout_on_canvas(self, placements):
        self.canvas.delete("all")
        self.canvas_image_refs = []
        self._image_canvas_ids = {}
        if not placements:
            self._layout_view = None
            return

        first_sheet = [p for p in placements if p["sheet_index"] == 1]
        sw = max(p["sheet_w"] for p in first_sheet)
        sh = max(p["sheet_h"] for p in first_sheet)

        c_w = max(self.canvas.winfo_width(), 700)
        c_h = max(self.canvas.winfo_height(), 500)
        scale = min((c_w - 40) / sw, (c_h - 40) / sh)
        ox = 20
        oy = 20

        self._layout_view = {
            "scale": scale,
            "ox": ox,
            "oy": oy,
            "sw": sw,
            "sh": sh,
            "first_sheet": first_sheet,
        }

        # Базовый цвет листа фанеры.
        self.canvas.create_rectangle(
            ox,
            oy,
            ox + sw * scale,
            oy + sh * scale,
            outline="#6b4f2a",
            width=2,
            fill="#e6c79c",
        )

        for idx, p in enumerate(first_sheet):
            x1 = ox + p["x"] * scale
            y1 = oy + p["y"] * scale
            x2 = x1 + p["w"] * scale
            y2 = y1 + p["h"] * scale
            tags_rect = ("part", f"pidx_{idx}")
            self.canvas.create_rectangle(x1, y1, x2, y2, outline="#0b5", fill="", tags=tags_rect)
            adj = self.part_image_adjustments.setdefault(
                idx, {"off_x_mm": 0.0, "off_y_mm": 0.0, "rot": 0.0}
            )
            cx_mm = p["x"] + p["w"] / 2.0 + adj["off_x_mm"]
            cy_mm = p["y"] + p["h"] / 2.0 + adj["off_y_mm"]
            cx_px = ox + cx_mm * scale
            cy_px = oy + cy_mm * scale
            box_w = max(8, int((p["w"] * scale) - 4))
            box_h = max(8, int((p["h"] * scale) - 4))
            image_drawn = False
            if self.custom_image_paths:
                img_path = self.custom_image_paths[idx % len(self.custom_image_paths)]
                tags_img = ("part_img", f"pidx_{idx}")
                iid = self._draw_image_at_cell_center(
                    img_path, cx_px, cy_px, box_w, box_h, adj["rot"], tags=tags_img
                )
                if iid:
                    self._image_canvas_ids[idx] = iid
                    image_drawn = True
            if not image_drawn:
                self.canvas.create_text(
                    (x1 + x2) / 2,
                    (y1 + y2) / 2,
                    text=p["name"],
                    font=("Arial", 8),
                    tags=("part_lbl", f"pidx_{idx}"),
                )

        if self._selected_part_idx is not None:
            si = self._selected_part_idx
            if 0 <= si < len(first_sheet):
                p = first_sheet[si]
                sx1 = ox + p["x"] * scale - 3
                sy1 = oy + p["y"] * scale - 3
                sx2 = ox + (p["x"] + p["w"]) * scale + 3
                sy2 = oy + (p["y"] + p["h"]) * scale + 3
                self.canvas.create_rectangle(
                    sx1, sy1, sx2, sy2, dash=(5, 3), outline="#c90", width=2, tags=("selbox",)
                )

    def _draw_image_at_cell_center(self, image_path, cx_px, cy_px, box_w, box_h, rotation_deg, tags=()):
        try:
            pil = Image.open(image_path)
            if pil.mode not in ("RGBA", "LA"):
                pil = pil.convert("RGBA")
            bbox = self._content_tight_bbox(pil)
            if bbox:
                pil = pil.crop(bbox)
            rot = -float(rotation_deg)
            if abs(rot % 360) > 1e-6:
                resample = getattr(Image, "Resampling", Image).BICUBIC
                pil = pil.rotate(rot, expand=True, resample=resample, fillcolor=(0, 0, 0, 0))
            pil.thumbnail((max(1, box_w), max(1, box_h)))
            tk_img = ImageTk.PhotoImage(pil)
            self.canvas_image_refs.append(tk_img)
            return self.canvas.create_image(cx_px, cy_px, image=tk_img, anchor="center", tags=tags)
        except Exception:
            return None

    def _pick_part_at_canvas(self, x, y):
        if not self._layout_view or not self.custom_image_paths:
            return None
        r = 6
        items = self.canvas.find_overlapping(x - r, y - r, x + r, y + r)
        for item in reversed(items):
            for tag in self.canvas.gettags(item):
                if tag.startswith("pidx_"):
                    idx = int(tag.split("_", 1)[1])
                    if idx in self._image_canvas_ids:
                        return idx
        return None

    def _on_canvas_press(self, event):
        if not self.last_result or not self.last_result.get("placements"):
            return
        chosen = self._pick_part_at_canvas(event.x, event.y)
        prev = self._selected_part_idx
        self._selected_part_idx = chosen
        self._drag_last = (event.x, event.y)
        if prev != chosen:
            self._draw_layout_on_canvas(self.last_result["placements"])

    def _on_canvas_drag(self, event):
        lv = self._layout_view
        if (
            lv is None
            or self._selected_part_idx is None
            or self._drag_last is None
        ):
            return
        idx = self._selected_part_idx
        iid = self._image_canvas_ids.get(idx)
        if not iid:
            return
        dx_px = event.x - self._drag_last[0]
        dy_px = event.y - self._drag_last[1]
        self._drag_last = (event.x, event.y)
        self.canvas.move(iid, dx_px, dy_px)
        adj = self.part_image_adjustments.setdefault(
            idx, {"off_x_mm": 0.0, "off_y_mm": 0.0, "rot": 0.0}
        )
        sc = lv["scale"]
        adj["off_x_mm"] += dx_px / sc
        adj["off_y_mm"] += dy_px / sc

    def _on_canvas_release(self, event):
        self._drag_last = None

    def _on_canvas_wheel(self, event):
        if not self.last_result or not self.last_result.get("placements"):
            return
        if not self.custom_image_paths or self._selected_part_idx is None:
            return
        idx = self._selected_part_idx
        if idx not in self._image_canvas_ids:
            return
        step = 5.0
        if getattr(event, "delta", 0):
            delta = (event.delta / 120.0) * step
        elif event.num == 4:
            delta = step
        elif event.num == 5:
            delta = -step
        else:
            return
        adj = self.part_image_adjustments.setdefault(
            idx, {"off_x_mm": 0.0, "off_y_mm": 0.0, "rot": 0.0}
        )
        adj["rot"] = (adj["rot"] + delta) % 360.0
        self._draw_layout_on_canvas(self.last_result["placements"])

    def _save_layout_image(self, order_name, placements):
        os.makedirs("layouts", exist_ok=True)
        filename = f"layouts/{datetime.now().strftime('%Y%m%d_%H%M%S')}_{order_name[:20].replace(' ', '_')}.png"

        if not placements:
            return ""

        first_sheet = [p for p in placements if p["sheet_index"] == 1]
        sw = max(p["sheet_w"] for p in first_sheet)
        sh = max(p["sheet_h"] for p in first_sheet)

        fig, ax = plt.subplots(figsize=(8, 6))
        ax.set_xlim(0, sw)
        ax.set_ylim(sh, 0)
        ax.set_aspect("equal")
        ax.set_title("Раскладка на листе #1")

        ax.add_patch(patches.Rectangle((0, 0), sw, sh, fill=False, linewidth=2, edgecolor="black"))

        for p in first_sheet:
            rect = patches.Rectangle((p["x"], p["y"]), p["w"], p["h"], edgecolor="#0b5", facecolor="#8fe3bf")
            ax.add_patch(rect)
            ax.text(p["x"] + p["w"] / 2, p["y"] + p["h"] / 2, p["name"], fontsize=8, ha="center", va="center")

        plt.tight_layout()
        plt.savefig(filename, dpi=150)
        plt.close(fig)
        return os.path.abspath(filename)

    def save_order_and_export(self):
        if not self.last_result:
            messagebox.showwarning("Внимание", "Сначала выполните расчет раскроя")
            return

        try:
            order_id = self.db.save_order(self.last_result, self.last_result["placements"])
            for sheet_id in self.last_result["used_sheet_ids"]:
                self.db.decrement_sheet(sheet_id)

            if self.last_result.get("waste_percent", 0) > 30 and self.pending_scraps:
                if messagebox.askyesno(
                    "Сохранить обрезки?",
                    f"Отход {self.last_result['waste_percent']}%. Сохранить {len(self.pending_scraps)} обрезк(а/ов) на склад?",
                ):
                    for s in self.pending_scraps:
                        self.db.add_scrap(
                            s["w"], s["h"], s["thickness_mm"], s["price_per_m2"]
                        )

            self.refresh_sheets_table()

            out_path = filedialog.asksaveasfilename(
                title="Сохранить доску учета",
                defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx")],
                initialfile=f"board_order_{order_id}.xlsx",
            )
            if not out_path:
                return

            self._export_excel_board(order_id, out_path)
            messagebox.showinfo("Готово", f"Заказ сохранен. Excel:\n{out_path}")

        except Exception as exc:
            messagebox.showerror("Ошибка", str(exc))

    def _export_excel_board(self, order_id, out_path):
        order = [o for o in self.db.get_orders() if o["id"] == order_id][0]
        placements = self.db.get_placements(order_id)
        all_sheets = self.db.list_sheets()

        wb = Workbook()
        ws_main = wb.active
        ws_main.title = "Доска_учета"
        ws_main.append(
            [
                "Заказ",
                "Толщина",
                "Kerf",
                "Листов",
                "Отход %",
                "Себестоимость, руб",
                "Фото раскладки",
                "Дата",
            ]
        )
        ws_main.append(
            [
                order["order_name"],
                order["thickness_mm"],
                order["kerf_mm"],
                order["sheets_used"],
                order["waste_percent"],
                order["total_cost"],
                order["layout_image_path"],
                order["created_at"],
            ]
        )

        ws_place = wb.create_sheet("Раскладка")
        ws_place.append(["Лист", "Деталь", "X", "Y", "Ширина", "Высота", "Размер листа"])
        for p in placements:
            ws_place.append(
                [
                    p["sheet_index"],
                    p["part_name"],
                    p["x_mm"],
                    p["y_mm"],
                    p["width_mm"],
                    p["height_mm"],
                    f"{p['sheet_width_mm']}x{p['sheet_height_mm']}",
                ]
            )

        ws_stock = wb.create_sheet("Склад")
        ws_stock.append(["ID", "Тип", "Размер", "Толщина", "Кол-во", "Дата", "Цена руб/м2"])
        for s in all_sheets:
            ws_stock.append(
                [
                    s.id,
                    "Обрезок" if s.kind == "scrap" else "Целый",
                    f"{s.width_mm}x{s.height_mm}",
                    s.thickness_mm,
                    s.quantity,
                    s.purchase_date,
                    s.price_per_m2,
                ]
            )

        ws_orders = wb.create_sheet("История_заказов")
        ws_orders.append(["ID", "Заказ", "Листов", "Отход %", "Себестоимость", "Дата"])
        for row in self.db.get_orders():
            ws_orders.append(
                [
                    row["id"],
                    row["order_name"],
                    row["sheets_used"],
                    row["waste_percent"],
                    row["total_cost"],
                    row["created_at"],
                ]
            )

        self._append_source_excel_sheet(wb)

        image_path = self.custom_image_path or order["layout_image_path"]
        if image_path and os.path.exists(image_path):
            try:
                ws_img = wb.create_sheet("Фото_раскладки")
                ws_img.append(["Изображение"])
                img = XLImage(image_path)
                img.width = int(float(self.img_width_var.get()))
                img.height = int(float(self.img_height_var.get()))
                ws_img.add_image(img, "A2")
            except Exception:
                pass

        wb.save(out_path)

    def _append_source_excel_sheet(self, wb):
        if not self.custom_excel_path or not os.path.exists(self.custom_excel_path):
            return
        try:
            src = load_workbook(self.custom_excel_path, data_only=True)
            ws_src = src.active
            ws_dst = wb.create_sheet("Импорт_Excel")
            for row in ws_src.iter_rows(values_only=True):
                ws_dst.append(list(row))
        except Exception:
            # Не блокируем основной экспорт, если пользовательский файл не читается.
            pass

    def run(self):
        self.root.mainloop()


if __name__ == "__main__":
    App().run()
