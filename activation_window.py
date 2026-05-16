# -*- coding: utf-8 -*-
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import os
import shutil
from license_manager import LicenseManager


class ActivationWindow:
    def __init__(self, parent, on_success):
        self.parent = parent
        self.on_success = on_success
        self.license_manager = LicenseManager()
        self.window = None

    def open(self):
        self.window = tk.Toplevel(self.parent)
        self.window.title("Активация программы")
        self.window.geometry("600x500")
        self.window.transient(self.parent)
        self.window.grab_set()
        self.window.resizable(False, False)

        # Центрируем окно
        self.window.update_idletasks()
        x = (self.window.winfo_screenwidth() // 2) - (600 // 2)
        y = (self.window.winfo_screenheight() // 2) - (500 // 2)
        self.window.geometry(f'+{x}+{y}')

        # Основной фрейм
        main_frame = ttk.Frame(self.window, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # Заголовок
        title = ttk.Label(main_frame, text="Активация программы",
                          font=('Arial', 18, 'bold'))
        title.pack(pady=10)

        # Инструкция
        info_text = """Для активации программы вам необходимо:
1. Отправить ваш Hardware ID разработчику
2. Получить файл лицензии
3. Загрузить файл лицензии в программу

Программа привязана к конкретному компьютеру и не может 
быть запущена на других устройствах без лицензии."""

        info_label = ttk.Label(main_frame, text=info_text,
                               wraplength=500, justify=tk.LEFT)
        info_label.pack(pady=10)

        # Разделитель
        ttk.Separator(main_frame, orient='horizontal').pack(fill=tk.X, pady=10)

        # Блок с Hardware ID
        hw_frame = ttk.LabelFrame(main_frame, text="Ваш Hardware ID", padding="10")
        hw_frame.pack(fill=tk.X, pady=10)

        hw_id = self.license_manager.get_hardware_id()

        hw_text = tk.Text(hw_frame, height=3, wrap=tk.WORD, font=('Courier', 10))
        hw_text.pack(fill=tk.X, pady=5)
        hw_text.insert('1.0', hw_id)
        hw_text.config(state='disabled')

        # Кнопка копирования
        def copy_hw_id():
            self.window.clipboard_clear()
            self.window.clipboard_append(hw_id)
            messagebox.showinfo("Успех", "Hardware ID скопирован в буфер обмена")

        ttk.Button(hw_frame, text="📋 Скопировать", command=copy_hw_id).pack(pady=5)

        ttk.Label(hw_frame, text="Отправьте этот ID разработчику для получения лицензии",
                  foreground="blue").pack()

        # Разделитель
        ttk.Separator(main_frame, orient='horizontal').pack(fill=tk.X, pady=10)

        # Блок активации
        activate_frame = ttk.LabelFrame(main_frame, text="Активация", padding="10")
        activate_frame.pack(fill=tk.X, pady=10)

        ttk.Label(activate_frame, text="Выберите файл лицензии (*.dat):").pack(anchor=tk.W)

        file_frame = ttk.Frame(activate_frame)
        file_frame.pack(fill=tk.X, pady=5)

        self.license_path = tk.StringVar()
        license_entry = ttk.Entry(file_frame, textvariable=self.license_path, width=50)
        license_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))

        def browse_license():
            filename = filedialog.askopenfilename(
                title="Выберите файл лицензии",
                filetypes=[("License files", "*.dat"), ("All files", "*.*")]
            )
            if filename:
                self.license_path.set(filename)

        ttk.Button(file_frame, text="Обзор...", command=browse_license).pack(side=tk.RIGHT)

        def activate():
            license_file = self.license_path.get().strip()
            if not license_file:
                messagebox.showwarning("Внимание", "Выберите файл лицензии!")
                return

            if not os.path.exists(license_file):
                messagebox.showerror("Ошибка", "Файл лицензии не найден!")
                return

            try:
                # Копируем файл лицензии
                shutil.copy(license_file, "license.dat")

                # Проверяем
                is_valid, message = self.license_manager.validate_license()
                if is_valid:
                    messagebox.showinfo("Успех", "Программа успешно активирована!")
                    self.window.destroy()
                    if self.on_success:
                        self.on_success()
                else:
                    os.remove("license.dat")  # Удаляем нерабочую лицензию
                    messagebox.showerror("Ошибка активации", message)

            except Exception as e:
                messagebox.showerror("Ошибка", f"Не удалось активировать: {str(e)}")

        ttk.Button(activate_frame, text="Активировать",
                   command=activate, style="Accent.TButton").pack(pady=10, fill=tk.X)

        # Кнопка выхода
        ttk.Button(main_frame, text="Выход",
                   command=self.window.destroy).pack(pady=10)

        # Стиль для акцентной кнопки
        style = ttk.Style()
        style.configure("Accent.TButton", foreground="green")