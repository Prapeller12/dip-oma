# НАЧАЛО КОДА PYTHON (diploma_generator.py)
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from PIL import Image, ImageDraw, ImageFont, ImageTk
import openpyxl
import os
import json
import sys
from docx import Document
from docx.shared import Pt, RGBColor

class DiplomaGenerator:
    def __init__(self, master):
        """Инициализация главного окна программы"""
        self.master = master
        master.title("Генератор дипломов PRO++ (Исправленная версия)")
        master.geometry("850x550")
        
        self.excel_path = ""
        self.template_path = ""
        self.output_dir = ""
        self.config = {}
        self.template_image = None
        self.original_size = (0, 0)
        self.dpi = 300 # Используется для конвертации мм в пиксели и обратно
        self.current_field = None
        self.drag_data = {"x": 0, "y": 0, "item": None}
        self.text_items = {}
        self.preview_ratio = 1.0
        self.config_reserved_keys = {"__signer__"}
        self.signer_preview_image = None
        self.default_bounds_mm = {
            "ФИО": (120.0, 18.0),
            "Место работы": (120.0, 14.0),
            "Должность": (140.0, 14.0),
            "Награда": (150.0, 16.0),
            "Подпись (блок)": (80.0, 30.0),
        }
        
        self.color_options = {
            "Black": "#000000", "Gray": "#808080",
            "Brown": "#A52A2A", "Blue": "#0000FF"
        }
        self.color_display = {
            "Black": "Черный", "Gray": "Серый",
            "Brown": "Коричневый", "Blue": "Синий"
        }
        
        self.create_widgets()
        self.load_config() # Загружаем конфиг при старте, если он есть

    def get_user_config_path(self, filename="config.json"):
        """Получение пути к файлу конфигурации в папке пользователя."""
        app_name = "DiplomaGeneratorPro"
        if sys.platform == "win32":
            base_path = os.path.join(os.environ.get('APPDATA', os.path.expanduser("~")), app_name)
        elif sys.platform == "darwin": # macOS
             base_path = os.path.join(os.path.expanduser("~/Library/Application Support"), app_name)
        else: # Linux and other UNIX-like
            base_path = os.path.join(os.path.expanduser("~"), ".config", app_name)
        
        if not os.path.exists(base_path):
            try:
                os.makedirs(base_path, exist_ok=True)
            except Exception as e:
                print(f"Не удалось создать директорию для конфига: {e}")
                # Fallback to local directory if user dir creation fails (e.g. permissions)
                return os.path.join(os.path.abspath("."), filename)
        return os.path.join(base_path, filename)

    def create_widgets(self):
        """Создание всех элементов интерфейса"""
        style = ttk.Style()
        style.configure("TButton", padding=6, font=('Arial', 10))
        style.configure("Accent.TButton", background="#4CAF50", foreground="black", font=('Arial', 10, 'bold'))
        style.configure("TFrame", padding=10)
        
        main_frame = ttk.Frame(self.master, padding=20)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        ttk.Button(main_frame, text="1. Выбрать файл Excel с данными", 
                  command=self.select_excel).pack(pady=7, fill=tk.X)
        ttk.Button(main_frame, text="2. Выбрать шаблон (изображение)", 
                  command=self.select_template).pack(pady=7, fill=tk.X)
        ttk.Button(main_frame, text="3. Настроить позиции текста", 
                  command=self.configure_positions).pack(pady=7, fill=tk.X)
        ttk.Button(main_frame, text="4. Выбрать папку для сохранения", 
                  command=self.select_output).pack(pady=7, fill=tk.X)
        
        self.format_var = tk.StringVar(value="image")
        format_frame = ttk.Frame(main_frame)
        format_frame.pack(pady=10, fill=tk.X)
        ttk.Label(format_frame, text="Формат сохранения:").pack(side=tk.LEFT)
        ttk.Radiobutton(format_frame, text="Изображение", variable=self.format_var, value="image").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(format_frame, text="Word", variable=self.format_var, value="word").pack(side=tk.LEFT, padx=5)
        
        ttk.Button(main_frame, text="СГЕНЕРИРОВАТЬ ДИПЛОМЫ", 
                  command=self.generate_diplomas, style="Accent.TButton").pack(pady=20, fill=tk.X)
        
        self.status = ttk.Label(self.master, text="Готов к работе", relief=tk.SUNKEN)
        self.status.pack(fill=tk.X, side=tk.BOTTOM)
    
    def mm_to_pixels(self, mm, dpi_value=None):
        dpi_to_use = dpi_value if dpi_value and dpi_value > 0 else self.dpi
        return int((mm * dpi_to_use) / 25.4)
    
    def pixels_to_mm(self, pixels, dpi_value=None):
        dpi_to_use = dpi_value if dpi_value and dpi_value > 0 else self.dpi
        return (pixels * 25.4) / dpi_to_use

    def get_effective_dpi(self, image_obj=None):
        dpi_x, dpi_y = self.dpi, self.dpi
        if image_obj and isinstance(getattr(image_obj, "info", {}), dict):
            raw_dpi = image_obj.info.get("dpi")
            if isinstance(raw_dpi, tuple) and len(raw_dpi) >= 2:
                try:
                    dpi_x = float(raw_dpi[0]) if raw_dpi[0] else self.dpi
                    dpi_y = float(raw_dpi[1]) if raw_dpi[1] else self.dpi
                except (TypeError, ValueError):
                    dpi_x, dpi_y = self.dpi, self.dpi
        return max(1.0, dpi_x), max(1.0, dpi_y)

    def get_signer_config(self):
        signer_conf = self.config.get("__signer__", {})
        if not isinstance(signer_conf, dict):
            signer_conf = {}
        signer_conf.setdefault("x_rel", 0.72)
        signer_conf.setdefault("y_rel", 0.82)
        signer_conf.setdefault("x_mm", None)
        signer_conf.setdefault("y_mm", None)
        signer_conf.setdefault("name", "")
        signer_conf.setdefault("title", "")
        signer_conf.setdefault("facsimile_path", "")
        signer_conf.setdefault("facsimile_width_mm", 35.0)
        self.config["__signer__"] = signer_conf
        return signer_conf

    def get_config_key_for_field(self, field_name):
        return "__signer__" if field_name == "Подпись (блок)" else field_name
    
    def select_excel(self):
        self.excel_path = filedialog.askopenfilename(
            title="Выберите файл Excel",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        if self.excel_path:
            self.update_status(f"Данные: {os.path.basename(self.excel_path)}")
    
    def select_template(self):
        self.template_path = filedialog.askopenfilename(
            title="Выберите шаблон",
            filetypes=[("Images", "*.jpg *.jpeg *.png"), ("All files", "*.*")]
        )
        if self.template_path:
            try:
                self.template_image = Image.open(self.template_path)
                self.original_size = self.template_image.size
                self.update_status(f"Шаблон: {os.path.basename(self.template_path)} ({self.original_size[0]}x{self.original_size[1]}px)")
                self.load_config() 
            except Exception as e:
                messagebox.showerror("Ошибка", f"Не удалось загрузить изображение:\n{str(e)}")

    def select_facsimile(self):
        facsimile_path = filedialog.askopenfilename(
            title="Выберите изображение факсимиле",
            filetypes=[("Images", "*.png *.jpg *.jpeg"), ("All files", "*.*")]
        )
        if not facsimile_path:
            return
        signer_conf = self.get_signer_config()
        signer_conf["facsimile_path"] = facsimile_path
        self.config["__signer__"] = signer_conf
        if hasattr(self, "signer_info_var"):
            self.signer_info_var.set(f"Факсимиле: {os.path.basename(facsimile_path)}")
        self.draw_all_text()
        self.highlight_active_field_text()

    def update_signer_details(self):
        if not hasattr(self, "signer_name_var") or not hasattr(self, "signer_title_var"):
            return
        signer_conf = self.get_signer_config()
        signer_conf["name"] = self.signer_name_var.get().strip()
        signer_conf["title"] = self.signer_title_var.get().strip()
        self.config["__signer__"] = signer_conf
        if hasattr(self, "canvas"):
            self.draw_all_text()
            self.highlight_active_field_text()

    def sync_signer_controls(self):
        if not hasattr(self, "signer_name_var") or not hasattr(self, "signer_title_var"):
            return
        signer_conf = self.get_signer_config()
        self.signer_name_var.set(signer_conf.get("name", ""))
        self.signer_title_var.set(signer_conf.get("title", ""))
        facsimile_path = signer_conf.get("facsimile_path", "")
        if hasattr(self, "signer_info_var"):
            if facsimile_path:
                self.signer_info_var.set(f"Факсимиле: {os.path.basename(facsimile_path)}")
            else:
                self.signer_info_var.set("Факсимиле: не выбрано")
    
    def configure_positions(self):
        if not self.template_image:
            messagebox.showerror("Ошибка", "Сначала загрузите шаблон!")
            return
            
        config_window = tk.Toplevel(self.master)
        config_window.title("Настройка позиций текста")
        config_window.geometry("1200x800")
        config_window.resizable(True, True)
        
        main_frame = ttk.Frame(config_window)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        left_frame = ttk.Frame(main_frame)
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        right_frame = ttk.Frame(main_frame, width=350) # Задать ширину правой панели
        right_frame.pack(side=tk.RIGHT, fill=tk.Y, padx=(10,0)) # Не расширять по X
        right_frame.pack_propagate(False) # Запретить панели сжиматься/расширяться под контент

        preview_frame = ttk.LabelFrame(left_frame, 
            text="Перетащите текст мышкой. Кликните на существующий текст, чтобы сделать его активным.", 
            padding=10)
        preview_frame.pack(fill=tk.BOTH, expand=True)
        
        self.canvas = tk.Canvas(preview_frame, bg='lightgrey', cursor="cross")
        self.canvas.pack(fill=tk.BOTH, expand=True)
        
        # Обновление размеров канваса для расчета preview_ratio
        config_window.update_idletasks() 
        canvas_width = self.canvas.winfo_width()
        canvas_height = self.canvas.winfo_height()

        if canvas_width <= 1 or canvas_height <= 1: # Если размеры еще не определены
            canvas_width = 800 # Значения по умолчанию
            canvas_height = 600


        self.preview_img = self.template_image.copy()
        img_width, img_height = self.preview_img.size
        
        self.preview_ratio = min(canvas_width / img_width, canvas_height / img_height, 1.0)
        
        preview_display_width = int(img_width * self.preview_ratio)
        preview_display_height = int(img_height * self.preview_ratio)

        self.preview_img_resized = self.preview_img.resize( # Переименовал для ясности
            (preview_display_width, preview_display_height),
            Image.Resampling.LANCZOS
        )
        
        self.tk_preview = ImageTk.PhotoImage(self.preview_img_resized)
        self.canvas.create_image(0, 0, anchor=tk.NW, image=self.tk_preview)
        
        self.canvas.bind("<Button-1>", self.start_drag)
        self.canvas.bind("<B1-Motion>", self.on_drag)
        self.canvas.bind("<ButtonRelease-1>", self.stop_drag)
        
        settings_frame = ttk.LabelFrame(right_frame, text="Параметры текста", padding=15)
        settings_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        ttk.Label(settings_frame, text="Активное поле:").grid(row=0, column=0, sticky=tk.W, pady=5, padx=5)
        self.field_var = tk.StringVar()
        self.field_selector = ttk.Combobox(settings_frame, textvariable=self.field_var, 
                                         values=["ФИО", "Место работы", "Должность", "Награда", "Подпись (блок)"], width=25)
        self.field_selector.grid(row=0, column=1, sticky=tk.EW, pady=5, padx=5)
        if self.field_selector['values']: self.field_selector.current(0)
        self.field_selector.bind("<<ComboboxSelected>>", self.change_active_field_and_update_preview)
        
        coord_frame = ttk.LabelFrame(settings_frame, text="Позиция в миллиметрах")
        coord_frame.grid(row=1, column=0, columnspan=2, sticky=tk.EW, pady=10, padx=5)
        
        ttk.Label(coord_frame, text="X:").grid(row=0, column=0, padx=(5,0), pady=5)
        self.x_mm_var = tk.StringVar()
        self.x_mm_entry = ttk.Entry(coord_frame, textvariable=self.x_mm_var, width=7)
        self.x_mm_entry.grid(row=0, column=1, padx=(0,5), pady=5)
        
        ttk.Label(coord_frame, text="Y:").grid(row=0, column=2, padx=(5,0), pady=5)
        self.y_mm_var = tk.StringVar()
        self.y_mm_entry = ttk.Entry(coord_frame, textvariable=self.y_mm_var, width=7)
        self.y_mm_entry.grid(row=0, column=3, padx=(0,5), pady=5)
        
        ttk.Button(coord_frame, text="Применить", 
                  command=self.apply_mm_position).grid(row=0, column=4, padx=10, pady=5)

        ttk.Label(coord_frame, text="Ширина:").grid(row=1, column=0, padx=(5,0), pady=5)
        self.box_w_mm_var = tk.StringVar()
        ttk.Entry(coord_frame, textvariable=self.box_w_mm_var, width=7).grid(row=1, column=1, padx=(0,5), pady=5)

        ttk.Label(coord_frame, text="Высота:").grid(row=1, column=2, padx=(5,0), pady=5)
        self.box_h_mm_var = tk.StringVar()
        ttk.Entry(coord_frame, textvariable=self.box_h_mm_var, width=7).grid(row=1, column=3, padx=(0,5), pady=5)

        ttk.Button(coord_frame, text="Применить границы",
                  command=self.apply_bounds).grid(row=1, column=4, padx=10, pady=5)
        
        ttk.Label(settings_frame, text="Цвет текста:").grid(row=2, column=0, sticky=tk.W, pady=5, padx=5)
        self.color_var = tk.StringVar(value="Черный")
        color_combobox = ttk.Combobox(settings_frame, textvariable=self.color_var, 
                                     values=list(self.color_display.values()), width=25)
        color_combobox.grid(row=2, column=1, sticky=tk.EW, pady=5, padx=5)
        color_combobox.bind("<<ComboboxSelected>>", self.update_text_properties_preview)
        
        ttk.Label(settings_frame, text="Размер шрифта:").grid(row=3, column=0, sticky=tk.W, pady=5, padx=5)
        self.size_var = tk.IntVar(value=36)
        size_spinbox = ttk.Spinbox(settings_frame, from_=8, to=120, textvariable=self.size_var, width=7, command=self.update_text_properties_preview)
        size_spinbox.grid(row=3, column=1, sticky=tk.W, pady=5, padx=5) # Changed to sticky W
        
        signer_frame = ttk.LabelFrame(settings_frame, text="Подписант", padding=10)
        signer_frame.grid(row=4, column=0, columnspan=2, sticky=tk.EW, pady=10, padx=5)
        ttk.Label(signer_frame, text="Должность:").grid(row=0, column=0, sticky=tk.W, pady=3, padx=(0,5))
        self.signer_title_var = tk.StringVar()
        ttk.Entry(signer_frame, textvariable=self.signer_title_var, width=28).grid(row=0, column=1, sticky=tk.EW, pady=3)

        ttk.Label(signer_frame, text="ФИО:").grid(row=1, column=0, sticky=tk.W, pady=3, padx=(0,5))
        self.signer_name_var = tk.StringVar()
        ttk.Entry(signer_frame, textvariable=self.signer_name_var, width=28).grid(row=1, column=1, sticky=tk.EW, pady=3)

        ttk.Button(signer_frame, text="Загрузить факсимиле", command=self.select_facsimile).grid(
            row=2, column=0, columnspan=2, sticky=tk.EW, pady=(6, 3)
        )
        self.signer_info_var = tk.StringVar(value="Факсимиле: не выбрано")
        ttk.Label(signer_frame, textvariable=self.signer_info_var).grid(row=3, column=0, columnspan=2, sticky=tk.W)
        signer_frame.columnconfigure(1, weight=1)

        self.signer_title_var.trace_add("write", lambda *_: self.update_signer_details())
        self.signer_name_var.trace_add("write", lambda *_: self.update_signer_details())
        
        btn_frame = ttk.Frame(settings_frame)
        btn_frame.grid(row=5, column=0, columnspan=2, pady=15, padx=5)
        
        ttk.Button(btn_frame, text="Сохранить настройки", 
                  command=lambda: self.save_positions(config_window)).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Сбросить все", 
                  command=self.reset_positions).pack(side=tk.LEFT, padx=5)
        
        self.load_config() 
        self.draw_all_text()
        self.sync_signer_controls()
        self.change_active_field_and_update_preview()
    
    def start_drag(self, event):
        self.current_field = self.field_var.get()
        if not self.current_field: return

        # Определяем, кликнули ли на существующий текст
        item_id_under_cursor = None
        # Ищем самый верхний элемент текста под курсором
        overlapping_items = self.canvas.find_overlapping(event.x-1, event.y-1, event.x+1, event.y+1)
        for item_id in reversed(overlapping_items): # Ищем с верхнего слоя
            tags = self.canvas.gettags(item_id)
            if "text_on_canvas" in tags:
                # Найти имя поля по item_id
                for field_name, id_in_dict in self.text_items.items():
                    if id_in_dict == item_id:
                        item_id_under_cursor = item_id
                        if self.field_var.get() != field_name:
                           self.field_var.set(field_name)
                           self.change_active_field_and_update_preview() # Обновит self.current_field
                        break
                if item_id_under_cursor: break
        
        if item_id_under_cursor:
            self.drag_data["item"] = item_id_under_cursor
            self.canvas.itemconfig(item_id_under_cursor, fill=self.get_selected_color_hex()) # Обновить цвет при выделении
        else: # Клик на пустом месте - создаем новый (если поля нет) или перемещаем текущий
            if self.current_field in self.text_items:
                # Если элемент для текущего поля уже есть, его и будем тащить
                self.drag_data["item"] = self.text_items[self.current_field]
                self.canvas.coords(self.drag_data["item"], event.x, event.y) # Переместить к курсору
            else:
                # Создаем новый временный элемент для перетаскивания
                # Его свойства (цвет, размер) возьмем из текущих настроек
                color_hex = self.get_selected_color_hex()
                font_size_points = self.size_var.get()
                preview_font_size = max(1, int(font_size_points * self.preview_ratio))

                self.drag_data["item"] = self.canvas.create_text(
                    event.x, event.y,
                    text=self.current_field, # Название поля
                    fill=color_hex,
                    font=("Arial", preview_font_size),
                    anchor=tk.NW,
                    tags=("text_on_canvas", "dragged_new_item") # Добавляем тег для идентификации
                )
        
        self.drag_data["x"] = event.x
        self.drag_data["y"] = event.y
        if self.drag_data["item"]:
            self.canvas.lift(self.drag_data["item"]) # Поднять элемент наверх

    def on_drag(self, event):
        if not self.drag_data["item"]: return
            
        dx = event.x - self.drag_data["x"]
        dy = event.y - self.drag_data["y"]
        
        self.canvas.move(self.drag_data["item"], dx, dy)
        self.drag_data["x"] = event.x
        self.drag_data["y"] = event.y
        
        self.update_mm_entries_from_drag()
    
    def stop_drag(self, event):
        if not self.drag_data["item"] or not self.current_field:
            item_id = self.drag_data.get("item")
            if item_id and "dragged_new_item" in self.canvas.gettags(item_id):
                 self.canvas.delete(item_id)
            self.drag_data = {"x": 0, "y": 0, "item": None}
            return

        canvas_x, canvas_y = self.canvas.coords(self.drag_data["item"])
        original_x = canvas_x / self.preview_ratio
        original_y = canvas_y / self.preview_ratio
        
        if self.original_size[0] == 0 or self.original_size[1] == 0:
            messagebox.showerror("Ошибка", "Размеры шаблона не определены.")
            self.drag_data = {"x": 0, "y": 0, "item": None} # Сброс
            return

        rel_x = original_x / self.original_size[0]
        rel_y = original_y / self.original_size[1]

        # Убеждаемся, что значения в разумных пределах (например, от -0.5 до 1.5 для гибкости)
        rel_x = max(-0.5, min(1.5, rel_x))
        rel_y = max(-0.5, min(1.5, rel_y))

        config_key = self.get_config_key_for_field(self.current_field)
        current_config = self.config.get(config_key, {})
        dpi_x, dpi_y = self.get_effective_dpi(self.template_image)
        current_config["x_rel"] = rel_x
        current_config["y_rel"] = rel_y
        current_config["x_mm"] = round(self.pixels_to_mm(original_x, dpi_x), 2)
        current_config["y_mm"] = round(self.pixels_to_mm(original_y, dpi_y), 2)
        current_config["size"] = self.size_var.get() # Берем актуальный размер
        current_config["color"] = self.get_selected_color_hex() # И цвет

        self.config[config_key] = current_config
        
        # Если это был новый временный элемент, он будет удален и перерисован draw_all_text
        if "dragged_new_item" in self.canvas.gettags(self.drag_data["item"]):
            self.canvas.delete(self.drag_data["item"]) 

        self.drag_data = {"x": 0, "y": 0, "item": None}
        self.draw_all_text() # Перерисовать все с учетом новых данных
        self.change_active_field_and_update_preview() # Обновить поля мм
        self.highlight_active_field_text()


    def apply_mm_position(self):
        self.current_field = self.field_var.get()
        if not self.current_field or not self.template_image: return
            
        try:
            x_mm_str = self.x_mm_var.get().replace(",", ".")
            y_mm_str = self.y_mm_var.get().replace(",", ".")
            if not x_mm_str or not y_mm_str :
                 messagebox.showerror("Ошибка", "Координаты X и Y не могут быть пустыми.")
                 return

            x_mm = float(x_mm_str)
            y_mm = float(y_mm_str)

            dpi_x, dpi_y = self.get_effective_dpi(self.template_image)
            abs_x_pixels = self.mm_to_pixels(x_mm, dpi_x)
            abs_y_pixels = self.mm_to_pixels(y_mm, dpi_y)

            if self.original_size[0] == 0 or self.original_size[1] == 0:
                messagebox.showerror("Ошибка", "Размеры шаблона не определены.")
                return

            rel_x = abs_x_pixels / self.original_size[0]
            rel_y = abs_y_pixels / self.original_size[1]
            
            config_key = self.get_config_key_for_field(self.current_field)
            current_config = self.config.get(config_key, {})
            current_config["x_rel"] = rel_x
            current_config["y_rel"] = rel_y
            current_config["x_mm"] = round(x_mm, 2)
            current_config["y_mm"] = round(y_mm, 2)
            current_config["size"] = self.size_var.get()
            current_config["color"] = self.get_selected_color_hex()
            self.config[config_key] = current_config

            self.draw_all_text()
            self.highlight_active_field_text()
            
        except ValueError:
            messagebox.showerror("Ошибка", "Введите числовые значения для координат мм.")

    def get_field_default_bounds(self, field_name):
        return self.default_bounds_mm.get(field_name, (120.0, 16.0))

    def apply_bounds(self):
        self.current_field = self.field_var.get()
        if not self.current_field:
            return
        try:
            w_mm = float(self.box_w_mm_var.get().replace(",", "."))
            h_mm = float(self.box_h_mm_var.get().replace(",", "."))
            if w_mm <= 0 or h_mm <= 0:
                raise ValueError
            config_key = self.get_config_key_for_field(self.current_field)
            current_conf = self.config.get(config_key, {})
            current_conf["box_w_mm"] = round(w_mm, 2)
            current_conf["box_h_mm"] = round(h_mm, 2)
            self.config[config_key] = current_conf
            self.draw_all_text()
            self.highlight_active_field_text()
        except ValueError:
            messagebox.showerror("Ошибка", "Ширина и высота границ должны быть положительными числами.")
    
    def update_mm_entries_from_drag(self):
        if not self.drag_data["item"] or not self.current_field: return

        canvas_x, canvas_y = self.canvas.coords(self.drag_data["item"])
        original_x_px = canvas_x / self.preview_ratio
        original_y_px = canvas_y / self.preview_ratio

        dpi_x, dpi_y = self.get_effective_dpi(self.template_image)
        x_mm = round(self.pixels_to_mm(original_x_px, dpi_x), 1)
        y_mm = round(self.pixels_to_mm(original_y_px, dpi_y), 1)
        
        self.x_mm_var.set(str(x_mm))
        self.y_mm_var.set(str(y_mm))

    def get_selected_color_hex(self):
        display_name = self.color_var.get()
        for key, name in self.color_display.items():
            if name == display_name:
                return self.color_options[key]
        return self.color_options.get("Black", "#000000")
    
    def change_active_field_and_update_preview(self, event=None):
        self.current_field = self.field_var.get()
        
        config_key = self.get_config_key_for_field(self.current_field)
        if config_key in self.config:
            conf = self.config[config_key]
            self.size_var.set(conf.get("size", 36))
            
            color_hex = conf.get("color", "#000000")
            found_color_display = self.color_display["Black"] 
            for key, hex_val in self.color_options.items():
                if hex_val.lower() == color_hex.lower():
                    found_color_display = self.color_display[key]
                    break
            self.color_var.set(found_color_display)
            
            if "x_mm" in conf and "y_mm" in conf and conf["x_mm"] is not None and conf["y_mm"] is not None:
                self.x_mm_var.set(str(round(float(conf["x_mm"]), 1)))
                self.y_mm_var.set(str(round(float(conf["y_mm"]), 1)))
            elif "x_rel" in conf and "y_rel" in conf and self.original_size[0] > 0:
                abs_x_pixels = conf["x_rel"] * self.original_size[0]
                abs_y_pixels = conf["y_rel"] * self.original_size[1]
                dpi_x, dpi_y = self.get_effective_dpi(self.template_image)
                self.x_mm_var.set(str(round(self.pixels_to_mm(abs_x_pixels, dpi_x), 1)))
                self.y_mm_var.set(str(round(self.pixels_to_mm(abs_y_pixels, dpi_y), 1)))
            else:
                self.x_mm_var.set("")
                self.y_mm_var.set("")
            default_w, default_h = self.get_field_default_bounds(self.current_field)
            self.box_w_mm_var.set(str(conf.get("box_w_mm", default_w)))
            self.box_h_mm_var.set(str(conf.get("box_h_mm", default_h)))
        else: 
            self.x_mm_var.set("")
            self.y_mm_var.set("")
            self.size_var.set(36) 
            self.color_var.set(self.color_display["Black"])
            default_w, default_h = self.get_field_default_bounds(self.current_field)
            self.box_w_mm_var.set(str(default_w))
            self.box_h_mm_var.set(str(default_h))
        
        self.draw_all_text() # Перерисовать, чтобы обновить выделение/свойства
        self.highlight_active_field_text()
        self.sync_signer_controls()

    def update_text_properties_preview(self, event=None):
        """Обновляет свойства текущего поля в конфиге и перерисовывает его на канвасе."""
        self.current_field = self.field_var.get()
        if not self.current_field: return

        # Получаем или создаем конфигурацию для текущего поля
        config_key = self.get_config_key_for_field(self.current_field)
        current_conf = self.config.get(config_key, {})
        
        # Обновляем цвет и размер из контролов
        current_conf["color"] = self.get_selected_color_hex()
        current_conf["size"] = self.size_var.get()

        # Если для этого поля еще нет координат (например, новое поле),
        # можно задать какие-то начальные относительные координаты или оставить их пустыми.
        # Для примера, если их нет, можно поставить в центр (0.5, 0.5)
        if "x_rel" not in current_conf:
            current_conf["x_rel"] = 0.5 
        if "y_rel" not in current_conf:
            current_conf["y_rel"] = 0.5 
        default_w, default_h = self.get_field_default_bounds(self.current_field)
        current_conf.setdefault("box_w_mm", default_w)
        current_conf.setdefault("box_h_mm", default_h)
            
        self.config[config_key] = current_conf
        
        self.draw_all_text() # Перерисовываем все текстовые элементы
        self.highlight_active_field_text() # Выделяем активный


    def highlight_active_field_text(self):
        """Подсвечивает (например, изменяет цвет рамки или фона) текстовый элемент активного поля на канвасе."""
        for field_name, item_id in self.text_items.items():
            # Сбрасываем специфическое форматирование для всех (если было)
            # Например, если бы мы меняли цвет самого текста для выделения:
            # self.canvas.itemconfig(item_id, fill=self.config[field_name].get("color", "#000000"))
            pass # В текущей реализации просто перерисовываем с нужным цветом из конфига

        if self.current_field and self.current_field in self.text_items:
            item_id = self.text_items[self.current_field]
            # Пример подсветки: можно временно изменить цвет или добавить рамку (сложнее с create_text)
            # Для простоты, можно просто убедиться, что он наверху и его цвет соответствует выбранному
            self.canvas.lift(item_id)
            # self.canvas.itemconfig(item_id, fill="red") # Пример яркой подсветки активного элемента
            # Но лучше, чтобы цвет соответствовал настройкам, а выделение было другим способом,
            # или просто знать, что активное поле - это то, что выбрано в комбобоксе.

    def draw_all_text(self):
        self.canvas.delete("text_on_canvas") 
        self.text_items = {}
        self.signer_preview_image = None
        
        if not self.template_image or self.original_size[0] == 0: return

        for field, conf in self.config.items():
            if field in self.config_reserved_keys:
                continue
            if "x_rel" not in conf or "y_rel" not in conf: continue

            abs_x = conf["x_rel"] * self.original_size[0]
            abs_y = conf["y_rel"] * self.original_size[1]
            
            canvas_x = abs_x * self.preview_ratio
            canvas_y = abs_y * self.preview_ratio
            
            font_size_points = conf.get("size", 36)
            preview_font_size = max(1, int(font_size_points * self.preview_ratio))

            text_color = conf.get("color", "#000000")
           
            self.text_items[field] = self.canvas.create_text(
                canvas_x, canvas_y,
                text=field, 
                fill=text_color,
                font=("Arial", preview_font_size),
                anchor=tk.NW,
                tags="text_on_canvas"
            )
            box_w_mm = conf.get("box_w_mm")
            box_h_mm = conf.get("box_h_mm")
            if box_w_mm and box_h_mm:
                dpi_x, dpi_y = self.get_effective_dpi(self.template_image)
                box_w_px = self.mm_to_pixels(float(box_w_mm), dpi_x) * self.preview_ratio
                box_h_px = self.mm_to_pixels(float(box_h_mm), dpi_y) * self.preview_ratio
                self.canvas.create_rectangle(
                    canvas_x, canvas_y, canvas_x + box_w_px, canvas_y + box_h_px,
                    outline="#1E90FF",
                    dash=(4, 2),
                    tags="text_on_canvas"
                )

        signer_conf = self.get_signer_config()
        if "x_rel" in signer_conf and "y_rel" in signer_conf:
            abs_x = signer_conf["x_rel"] * self.original_size[0]
            abs_y = signer_conf["y_rel"] * self.original_size[1]
            canvas_x = abs_x * self.preview_ratio
            canvas_y = abs_y * self.preview_ratio
            self.text_items["Подпись (блок)"] = self.canvas.create_text(
                canvas_x, canvas_y,
                text="Подпись (блок)",
                fill="#444444",
                font=("Arial", max(8, int(16 * self.preview_ratio))),
                anchor=tk.NW,
                tags="text_on_canvas"
            )
    
    def reset_positions(self):
        if messagebox.askyesno("Сброс настроек", "Вы уверены, что хотите сбросить все позиции текста? Эта операция также удалит сохраненный файл конфигурации."):
            self.config = {}
            self.draw_all_text()
            if hasattr(self, 'field_selector') and self.field_selector.winfo_exists():
                if self.field_selector['values']: self.field_selector.current(0)
            self.change_active_field_and_update_preview() # Обновит контролы
            
            config_path = self.get_user_config_path("config.json")
            if os.path.exists(config_path):
                try:
                    os.remove(config_path)
                    self.update_status("Настройки сброшены и файл конфигурации удален.")
                except Exception as e:
                    self.update_status(f"Не удалось удалить файл конфигурации: {e}")
            else:
                self.update_status("Настройки сброшены (файл конфигурации не найден).")
    
    def load_config(self):
        config_path = self.get_user_config_path("config.json")
        if os.path.exists(config_path):
            try:
                with open(config_path, "r", encoding='utf-8') as f:
                    loaded_config_data = json.load(f)
                
                converted_config = {}
                for field, conf_item in loaded_config_data.items():
                    if field == "__signer__":
                        if isinstance(conf_item, dict):
                            converted_config[field] = conf_item
                        continue
                    if "x_rel" in conf_item and "y_rel" in conf_item: 
                        converted_config[field] = conf_item
                    elif "x" in conf_item and "y" in conf_item: 
                        if self.original_size[0] > 0 and self.original_size[1] > 0:
                            converted_config[field] = {
                                "x_rel": conf_item["x"] / self.original_size[0],
                                "y_rel": conf_item["y"] / self.original_size[1],
                                "size": conf_item.get("size", 36),
                                "color": conf_item.get("color", "#000000")
                            }
                        else:
                            # Сохраняем старый формат, если original_size еще не известен
                            # При выборе шаблона load_config вызовется снова и конвертирует
                            converted_config[field] = conf_item 
                            print(f"Отложенная конвертация для '{field}', шаблон еще не загружен.")

                    elif isinstance(conf_item, list) and len(conf_item) >=2: 
                         if self.original_size[0] > 0 and self.original_size[1] > 0:
                            converted_config[field] = {
                                "x_rel": conf_item[0] / self.original_size[0],
                                "y_rel": conf_item[1] / self.original_size[1],
                                "size": conf_item[2] if len(conf_item) > 2 else 36,
                                "color": conf_item[3] if len(conf_item) > 3 else "#000000"
                            }
                         else:
                            # Аналогично, отложенная конвертация
                            converted_config[field] = conf_item 
                            print(f"Отложенная конвертация (list) для '{field}', шаблон еще не загружен.")
                    else: 
                        print(f"Неизвестный формат конфига для поля '{field}'. Пропущено.")

                    if field in converted_config:
                        item = converted_config[field]
                        if isinstance(item, dict) and ("x_mm" not in item or "y_mm" not in item):
                            if "x_rel" in item and "y_rel" in item and self.original_size[0] > 0 and self.original_size[1] > 0:
                                dpi_x, dpi_y = self.get_effective_dpi(self.template_image)
                                abs_x = item["x_rel"] * self.original_size[0]
                                abs_y = item["y_rel"] * self.original_size[1]
                                item["x_mm"] = round(self.pixels_to_mm(abs_x, dpi_x), 2)
                                item["y_mm"] = round(self.pixels_to_mm(abs_y, dpi_y), 2)
                        if isinstance(item, dict):
                            default_w, default_h = self.get_field_default_bounds(field)
                            item.setdefault("box_w_mm", default_w)
                            item.setdefault("box_h_mm", default_h)
                
                self.config = converted_config
                self.get_signer_config()
                self.update_status("Конфигурация загружена.")
            except json.JSONDecodeError:
                 self.update_status(f"Ошибка декодирования JSON в {config_path}. Файл может быть поврежден.")
                 self.config = {}
            except Exception as e:
                print(f"Ошибка загрузки или конвертации конфига: {str(e)}")
                self.config = {} 
        else:
            self.config = {} 
            self.get_signer_config()
            self.update_status("Файл конфигурации не найден. Используются настройки по умолчанию.")

    def save_positions(self, window_to_close=None):
        config_path = self.get_user_config_path("config.json")
        try:
            with open(config_path, "w", encoding='utf-8') as f:
                json.dump(self.config, f, indent=4, ensure_ascii=False)
            messagebox.showinfo("Сохранено", f"Настройки успешно сохранены в:\n{config_path}")
            if window_to_close and window_to_close.winfo_exists():
                window_to_close.destroy()
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сохранить настройки:\n{str(e)}")
    
    def get_resource_path(self, relative_path):
        try:
            base_path = sys._MEIPASS
        except Exception:
            base_path = os.path.abspath(".")
        return os.path.join(base_path, relative_path)
    
    def select_output(self):
        self.output_dir = filedialog.askdirectory(title="Выберите папку для сохранения")
        if self.output_dir:
            self.update_status(f"Сохранение в: {self.output_dir}")
    
    def generate_diplomas(self):
        if not all([self.excel_path, self.template_path, self.output_dir]):
            messagebox.showerror("Ошибка", "Сначала выполните все шаги настройки!")
            return
        
        self.load_config() # Перезагружаем на случай изменений и для конвертации если шаблон был выбран после старта

        has_positioned_text = any(
            isinstance(v, dict) and "x_rel" in v and key not in self.config_reserved_keys
            for key, v in self.config.items()
        )
        if not self.config or not has_positioned_text:
            messagebox.showerror("Ошибка", "Конфигурация позиций текста не загружена или некорректна. Настройте позиции.")
            return

        try:
            wb = openpyxl.load_workbook(self.excel_path)
            ws = wb.active
            if ws.max_row <= 1:
                messagebox.showerror("Ошибка Excel", "Файл Excel не содержит данных.")
                return
            headers = [str(cell.value).strip() if cell.value is not None else "" for cell in ws[1]]
            
            required_fields_in_excel = ["ФИО", "Место работы", "Должность", "Награда"]
            missing_headers = [field for field in required_fields_in_excel if field not in headers]
            if missing_headers:
                raise ValueError(f"В Excel отсутствуют столбцы: {', '.join(missing_headers)}")
            
            font_path_arial = self.get_resource_path("arial.ttf")
            font_path_arialuni = self.get_resource_path("arialuni.ttf")
            font_path_to_use = None
            if os.path.exists(font_path_arial): font_path_to_use = font_path_arial
            elif os.path.exists(font_path_arialuni): font_path_to_use = font_path_arialuni
            else: print("Шрифты arial.ttf и arialuni.ttf не найдены.")

            success_count = 0
            for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
                try:
                    data = {}
                    has_data_in_row = False
                    for i, cell in enumerate(row):
                        if i < len(headers):
                            header = headers[i]
                            cell_value = str(cell.value).strip() if cell.value is not None else ""
                            data[header] = cell_value
                            if cell_value: has_data_in_row = True
                    
                    if not has_data_in_row: continue

                    if self.format_var.get() == "word":
                        self.generate_word_diploma(data, row_idx)
                    else:
                        self.generate_image_diploma(data, row_idx, font_path_to_use)
                    success_count += 1
                except Exception as e:
                    error_msg = f"Ошибка в строке {row_idx} ({data.get('ФИО', 'Нет ФИО')}): {str(e)}"
                    print(error_msg)
                    if not messagebox.askretrycancel("Ошибка строки", f"{error_msg}\n\nПродолжить?"):
                        messagebox.showinfo("Генерация прервана", f"Успешно создано: {success_count}")
                        return
            
            messagebox.showinfo("Готово!", f"Успешно создано {success_count} документов!\nПапка: {self.output_dir}")
        
        except FileNotFoundError as e:
             messagebox.showerror("Ошибка файла", f"Файл не найден: {e.filename}")
        except ValueError as e:
            messagebox.showerror("Ошибка данных/конфигурации", str(e))
        except Exception as e:
            messagebox.showerror("Критическая ошибка генерации", f"Произошла ошибка:\n{str(e)}")
            import traceback
            traceback.print_exc()

    def fit_text_to_box(self, draw_obj, text, font_path, base_size, max_w_px, max_h_px, min_size=12):
        text = (text or "").strip()
        if not text:
            return text, ImageFont.load_default()

        def build_font(size):
            if font_path and os.path.exists(font_path):
                try:
                    return ImageFont.truetype(font_path, size)
                except Exception:
                    return ImageFont.load_default()
            return ImageFont.load_default()

        size = max(min_size, int(base_size))
        while size >= min_size:
            font = build_font(size)
            bbox = draw_obj.textbbox((0, 0), text, font=font)
            width = bbox[2] - bbox[0]
            height = bbox[3] - bbox[1]
            if width <= max_w_px and height <= max_h_px:
                return text, font
            size -= 1

        font = build_font(min_size)
        trimmed = text
        ellipsis = "..."
        while len(trimmed) > 1:
            candidate = trimmed + ellipsis
            bbox = draw_obj.textbbox((0, 0), candidate, font=font)
            width = bbox[2] - bbox[0]
            height = bbox[3] - bbox[1]
            if width <= max_w_px and height <= max_h_px:
                return candidate, font
            trimmed = trimmed[:-1]
        return ellipsis, font
    
    def generate_image_diploma(self, data, row_idx, font_path):
        if not self.template_path or not os.path.exists(self.template_path):
            print(f"Ошибка для строки {row_idx}: Шаблон не найден {self.template_path}.")
            return
        
        current_template_image = Image.open(self.template_path)
        # Используем self.original_size, который был актуален при расчете x_rel, y_rel
        # Если current_template_image.size отличается, это значит файл шаблона был изменен извне
        # после настройки. Относительные координаты будут применены к self.original_size.
        # Чтобы текст рисовался на актуальном изображении, но с относительными позициями
        # от того изображения, на котором конфигурировалось, нужно:
        # 1. Хранить original_size_at_config_time в config.json
        # 2. При генерации, если current_template_image.size != original_size_at_config_time,
        #    масштабировать координаты или шрифт.
        # Текущая реализация применяет x_rel * self.original_size[0] к изображению,
        # которое открывается из self.template_path. Если self.original_size соответствует
        # этому изображению (что так и есть, т.к. self.original_size обновляется в select_template),
        # то все корректно для текущего шаблона.
        
        # Для большей надежности, можно всегда использовать размеры реально открытого изображения
        # для финального рендеринга, если x_rel, y_rel УЖЕ рассчитаны от него.
        # self.original_size и есть размеры current_template_image (если select_template вызывался)
        
        final_render_width, final_render_height = current_template_image.size
        dpi_x, dpi_y = self.get_effective_dpi(current_template_image)

        draw = ImageDraw.Draw(current_template_image)
        
        for field_name_from_config, conf_data in self.config.items():
            if field_name_from_config in self.config_reserved_keys:
                continue
            text_to_draw = data.get(field_name_from_config, "").strip()

            if text_to_draw and "x_rel" in conf_data and "y_rel" in conf_data:
                try:
                    # Источник истины для печати — мм, при отсутствии fallback на относительные координаты.
                    if conf_data.get("x_mm") is not None and conf_data.get("y_mm") is not None:
                        abs_x = self.mm_to_pixels(float(conf_data["x_mm"]), dpi_x)
                        abs_y = self.mm_to_pixels(float(conf_data["y_mm"]), dpi_y)
                    else:
                        abs_x = conf_data["x_rel"] * final_render_width
                        abs_y = conf_data["y_rel"] * final_render_height
                    font_size_points = conf_data.get("size", 36)
                    box_w_mm = conf_data.get("box_w_mm")
                    box_h_mm = conf_data.get("box_h_mm")
                    max_w_px = self.mm_to_pixels(float(box_w_mm), dpi_x) if box_w_mm else max(1, final_render_width - int(abs_x))
                    max_h_px = self.mm_to_pixels(float(box_h_mm), dpi_y) if box_h_mm else max(1, int(font_size_points * 2))

                    if field_name_from_config == "ФИО":
                        text_to_draw, selected_font = self.fit_text_to_box(
                            draw, text_to_draw, font_path, font_size_points, max_w_px, max_h_px
                        )
                    else:
                        if font_path and os.path.exists(font_path):
                            try:
                                selected_font = ImageFont.truetype(font_path, font_size_points)
                            except Exception:
                                selected_font = ImageFont.load_default()
                        else:
                            selected_font = ImageFont.load_default()
                        bbox = draw.textbbox((0, 0), text_to_draw, font=selected_font)
                        text_w = bbox[2] - bbox[0]
                        text_h = bbox[3] - bbox[1]
                        if text_w > max_w_px:
                            text_to_draw, selected_font = self.fit_text_to_box(
                                draw, text_to_draw, font_path, font_size_points, max_w_px, max_h_px
                            )
                    
                    color_hex = conf_data.get("color", "#000000").lstrip('#')
                    rgb_color = tuple(int(color_hex[i:i+2], 16) for i in (0, 2, 4))

                    bbox = draw.textbbox((0, 0), text_to_draw, font=selected_font)
                    text_w = bbox[2] - bbox[0]
                    text_h = bbox[3] - bbox[1]
                    safe_x = max(0, min(int(abs_x), final_render_width - text_w))
                    safe_y = max(0, min(int(abs_y), final_render_height - text_h))

                    draw.text((safe_x, safe_y), text_to_draw, fill=rgb_color, font=selected_font)
                except Exception as e:
                    print(f"Ошибка добавления текста '{field_name_from_config}' (строка {row_idx}): {str(e)}")

        self.render_signer_block(current_template_image, draw, dpi_x, dpi_y)
        
        fio_for_filename = data.get('ФИО', '').strip()
        filename_base = f"Диплом_{fio_for_filename}" if fio_for_filename else f"Диплом_строка_{row_idx}"
        invalid_chars = r'<>:"/\|?*'
        for char in invalid_chars: filename_base = filename_base.replace(char, '_')
        filename = f"{filename_base}.jpg"
        
        output_path = os.path.join(self.output_dir, filename)
        try:
            current_template_image.save(output_path, quality=95, dpi=(dpi_x, dpi_y))
        except Exception as e:
            print(f"Не удалось сохранить {output_path}: {e}")

    def render_signer_block(self, image_obj, draw_obj, dpi_x, dpi_y):
        signer_conf = self.get_signer_config()
        x_mm = signer_conf.get("x_mm")
        y_mm = signer_conf.get("y_mm")
        if x_mm is not None and y_mm is not None:
            base_x = self.mm_to_pixels(float(x_mm), dpi_x)
            base_y = self.mm_to_pixels(float(y_mm), dpi_y)
        else:
            base_x = int(signer_conf.get("x_rel", 0.72) * image_obj.size[0])
            base_y = int(signer_conf.get("y_rel", 0.82) * image_obj.size[1])

        current_y = int(base_y)
        facsimile_path = signer_conf.get("facsimile_path", "")
        facsimile_width_mm = float(signer_conf.get("facsimile_width_mm", 35.0) or 35.0)

        if facsimile_path and os.path.exists(facsimile_path):
            try:
                sign_img = Image.open(facsimile_path).convert("RGBA")
                target_width_px = max(20, self.mm_to_pixels(facsimile_width_mm, dpi_x))
                aspect = sign_img.height / sign_img.width if sign_img.width else 0.35
                target_height_px = max(10, int(target_width_px * aspect))
                sign_img_resized = sign_img.resize((target_width_px, target_height_px), Image.Resampling.LANCZOS)
                image_obj.paste(sign_img_resized, (int(base_x), int(current_y)), sign_img_resized)
                current_y += target_height_px + 8
            except Exception as e:
                print(f"Ошибка отрисовки факсимиле: {e}")

        signer_title = signer_conf.get("title", "").strip()
        signer_name = signer_conf.get("name", "").strip()
        text_color = (0, 0, 0)
        info_font = ImageFont.load_default()
        if signer_title:
            draw_obj.text((int(base_x), int(current_y)), signer_title, fill=text_color, font=info_font)
            current_y += 22
        if signer_name:
            draw_obj.text((int(base_x), int(current_y)), signer_name, fill=text_color, font=info_font)

    def generate_word_diploma(self, data, row_idx):
        doc = Document()
        try:
            # Размеры изображения в дюймах для добавления в Word
            # self.original_size это пиксели, self.dpi это DPI
            # Если self.original_size актуален для self.template_path
            img_width_pixels = self.original_size[0]
            # img_height_pixels = self.original_size[1]
            
            # Устанавливаем ширину изображения в Word. 
            # Например, можно задать фиксированную ширину или на основе страницы.
            # Для примера, ширина А4 книжная примерно 210мм. (210/25.4)*72 = ~595 pt.
            # Если шаблон альбомный, то ~297мм (841 pt).
            # Здесь важно, как пользователь ожидает видеть шаблон в Word.
            # Проще всего дать изображению его "натуральную" ширину в поинтах.
            picture_width_pt = Pt((img_width_pixels / self.dpi) * 72.0)
            doc.add_picture(self.template_path, width=picture_width_pt)

        except Exception as e:
            print(f"Не удалось добавить изображение в Word (строка {row_idx}): {e}")

        for field_name_from_config, conf_data in self.config.items():
            if field_name_from_config in self.config_reserved_keys:
                continue
            text_to_draw = data.get(field_name_from_config, "").strip()

            if text_to_draw and "x_rel" in conf_data and "y_rel" in conf_data:
                try:
                    paragraph = doc.add_paragraph() # Текст будет ПОСЛЕ картинки
                    run = paragraph.add_run(text_to_draw)
                    
                    font = run.font
                    font.name = 'Arial'
                    font.size = Pt(conf_data.get("size", 36))
                    
                    color_hex = conf_data.get("color", "#000000").lstrip('#')
                    rgb_tuple = tuple(int(color_hex[i:i+2], 16) for i in (0, 2, 4))
                    font.color.rgb = RGBColor(*rgb_tuple)
                    
                    # Предупреждение: left_indent/space_before не для точного наложения.
                    # Используем размеры того изображения, от которого считались x_rel, y_rel (self.original_size)
                    abs_x_px = conf_data["x_rel"] * self.original_size[0]
                    abs_y_px = conf_data["y_rel"] * self.original_size[1]

                    x_points = (abs_x_px / self.dpi) * 72.0
                    y_points = (abs_y_px / self.dpi) * 72.0
                    
                    paragraph_format = paragraph.paragraph_format
                    paragraph_format.left_indent = Pt(x_points)
                    paragraph_format.space_before = Pt(y_points)
                    paragraph_format.space_after = Pt(0)

                except Exception as e:
                    print(f"Ошибка добавления текста Word '{field_name_from_config}' (строка {row_idx}): {str(e)}")

        fio_for_filename = data.get('ФИО', '').strip()
        filename_base = f"Диплом_{fio_for_filename}" if fio_for_filename else f"Диплом_строка_{row_idx}"
        invalid_chars = r'<>:"/\|?*'
        for char in invalid_chars: filename_base = filename_base.replace(char, '_')
        filename = f"{filename_base}.docx"
        
        output_path = os.path.join(self.output_dir, filename)
        try: doc.save(output_path)
        except Exception as e: print(f"Не удалось сохранить Word {output_path}: {e}")
    
    def update_status(self, message):
        self.status.config(text=message)

if __name__ == "__main__":
    root = tk.Tk()
    app = DiplomaGenerator(root)
    root.mainloop()
# КОНЕЦ КОДА PYTHON
