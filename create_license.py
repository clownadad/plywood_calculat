# -*- coding: utf-8 -*-
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import os
from license_manager import LicenseManager


class LicenseCreator:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Генератор лицензий")
        self.root.geometry("700x600")
        self.license_manager = LicenseManager()

        self.setup_ui()

    def setup_ui(self):
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)

        title = ttk.Label(main_frame, text="Генератор лицензий",
                          font=('Arial', 16, 'bold'))
        title.pack(pady=10)

        # Кнопка для получения Hardware ID
        hw_info_frame = ttk.LabelFrame(main_frame, text="Получить Hardware ID", padding="10")
        hw_info_frame.pack(fill=tk.X, pady=10)

        def show_my_hardware_id():
            hw_id = self.license_manager.get_hardware_id()
            # Создаем новое окно с ID
            info_window = tk.Toplevel(self.root)
            info_window.title("Ваш Hardware ID")
            info_window.geometry("650x300")
            info_window.transient(self.root)
            info_window.grab_set()

            # Центрируем окно
            info_window.update_idletasks()
            x = (info_window.winfo_screenwidth() // 2) - (650 // 2)
            y = (info_window.winfo_screenheight() // 2) - (300 // 2)
            info_window.geometry(f'+{x}+{y}')

            ttk.Label(info_window, text="Ваш Hardware ID (скопируйте этот текст):",
                      font=('Arial', 12, 'bold')).pack(pady=10)

            # Текстовое поле с ID (можно выделить и скопировать)
            hw_text = tk.Text(info_window, height=5, wrap=tk.WORD, font=('Courier', 10))
            hw_text.pack(fill=tk.BOTH, expand=True, padx=20, pady=5)
            hw_text.insert('1.0', hw_id)
            hw_text.config(state='normal')
            # Выделяем весь текст
            hw_text.tag_add('sel', '1.0', 'end')

            def copy_id():
                info_window.clipboard_clear()
                info_window.clipboard_append(hw_id)
                messagebox.showinfo("Успех", "Hardware ID скопирован в буфер обмена!")

            button_frame = ttk.Frame(info_window)
            button_frame.pack(pady=10)

            ttk.Button(button_frame, text="📋 Копировать в буфер",
                       command=copy_id).pack(side=tk.LEFT, padx=5)
            ttk.Button(button_frame, text="Закрыть",
                       command=info_window.destroy).pack(side=tk.LEFT, padx=5)

        ttk.Button(hw_info_frame, text="🔑 ПОКАЗАТЬ МОЙ HARDWARE ID",
                   command=show_my_hardware_id, width=40).pack(pady=5)

        # Разделитель
        ttk.Separator(main_frame, orient='horizontal').pack(fill=tk.X, pady=10)

        # Поле для Hardware ID пользователя
        hw_frame = ttk.LabelFrame(main_frame, text="Создать лицензию для пользователя", padding="10")
        hw_frame.pack(fill=tk.X, pady=10)

        ttk.Label(hw_frame, text="Введите Hardware ID пользователя (можно вставить Ctrl+V):").pack(anchor=tk.W)

        # Создаем текстовое поле для ввода ID с поддержкой вставки
        self.hw_id = tk.StringVar()
        hw_entry = ttk.Entry(hw_frame, textvariable=self.hw_id, width=70, font=('Courier', 10))
        hw_entry.pack(fill=tk.X, pady=5)

        # Кнопка вставки из буфера
        def paste_from_clipboard():
            try:
                clipboard_text = self.root.clipboard_get()
                if clipboard_text:
                    self.hw_id.set(clipboard_text)
                    messagebox.showinfo("Успех", "Текст вставлен из буфера обмена!")
            except:
                messagebox.showwarning("Ошибка", "Не удалось получить текст из буфера обмена")

        paste_frame = ttk.Frame(hw_frame)
        paste_frame.pack(fill=tk.X, pady=2)
        ttk.Button(paste_frame, text="📋 Вставить из буфера",
                   command=paste_from_clipboard).pack(side=tk.LEFT, padx=2)
        ttk.Label(paste_frame, text="(или нажмите Ctrl+V в поле ввода)",
                  foreground="gray").pack(side=tk.LEFT, padx=5)

        # Срок действия
        period_frame = ttk.LabelFrame(hw_frame, text="Срок действия", padding="10")
        period_frame.pack(fill=tk.X, pady=10)

        self.period_var = tk.StringVar(value="never")

        ttk.Radiobutton(period_frame, text="Бессрочно",
                        variable=self.period_var, value="never").pack(anchor=tk.W)
        ttk.Radiobutton(period_frame, text="30 дней",
                        variable=self.period_var, value="30").pack(anchor=tk.W)
        ttk.Radiobutton(period_frame, text="90 дней",
                        variable=self.period_var, value="90").pack(anchor=tk.W)
        ttk.Radiobutton(period_frame, text="365 дней",
                        variable=self.period_var, value="365").pack(anchor=tk.W)

        custom_frame = ttk.Frame(period_frame)
        custom_frame.pack(fill=tk.X, pady=5)

        ttk.Radiobutton(custom_frame, text="Свой срок:",
                        variable=self.period_var, value="custom").pack(side=tk.LEFT)

        self.custom_days = tk.StringVar()
        custom_entry = ttk.Entry(custom_frame, textvariable=self.custom_days, width=10)
        custom_entry.pack(side=tk.LEFT, padx=5)
        ttk.Label(custom_frame, text="дней").pack(side=tk.LEFT)

        # Кнопка создания
        ttk.Button(hw_frame, text="✅ СОЗДАТЬ ЛИЦЕНЗИЮ",
                   command=self.create_license, width=30).pack(pady=10)

        # Статус
        self.status = ttk.Label(main_frame, text="", foreground="blue")
        self.status.pack()

        # Информация
        info_frame = ttk.LabelFrame(main_frame, text="Инструкция", padding="10")
        info_frame.pack(fill=tk.X, pady=10)

        info_text = """1. Нажмите "ПОКАЗАТЬ МОЙ HARDWARE ID" чтобы узнать свой ID (на основе серийного номера материнской платы)
        2. В открывшемся окне скопируйте ID (нажмите Ctrl+C или кнопку копирования)
        3. В поле выше вставьте ID (нажмите Ctrl+V или кнопку "Вставить из буфера")
        4. Выберите срок действия лицензии
        5. Нажмите "СОЗДАТЬ ЛИЦЕНЗИЮ"
        6. Файл лицензии будет создан в папке с программой
        7. Переименуйте его в license.dat и поместите в папку с программой

        ВАЖНО: Лицензия привязана к серийному номеру материнской платы!
        При замене материнской платы потребуется новая лицензия."""

        info_label = ttk.Label(info_frame, text=info_text,
                               wraplength=650, justify=tk.LEFT)
        info_label.pack(pady=5)

    def create_license(self):
        hw_id = self.hw_id.get().strip()
        if not hw_id:
            messagebox.showwarning("Внимание", "Введите Hardware ID!")
            return

        # Определяем срок
        period = self.period_var.get()
        if period == "never":
            valid_days = None
        elif period == "custom":
            try:
                valid_days = int(self.custom_days.get())
                if valid_days <= 0:
                    raise ValueError
            except:
                messagebox.showerror("Ошибка", "Введите корректное количество дней!")
                return
        else:
            valid_days = int(period)

        # Создаем лицензию
        try:
            license_data = self.license_manager.create_license(hw_id, valid_days)

            # Сохраняем в файл
            filename = f"license_{hw_id[:8]}.dat"
            self.license_manager.save_license(license_data, filename)

            # Показываем информацию о созданной лицензии
            info_text = f"Лицензия создана!\n\n"
            info_text += f"Файл: {filename}\n"
            info_text += f"Hardware ID: {hw_id[:30]}...\n"
            info_text += f"Создана: {license_data['created']}\n"
            if valid_days:
                info_text += f"Истекает: {license_data['expires']}\n"
            else:
                info_text += f"Срок: Бессрочно\n"
            info_text += f"\nФайл сохранен в: {os.path.abspath(filename)}"
            info_text += f"\n\nВАЖНО: Переименуйте этот файл в 'license.dat' и поместите в папку с программой!"

            messagebox.showinfo("Успех", info_text)
            self.status.config(text=f"✓ Лицензия создана: {filename}")

            # Очищаем поле ввода
            self.hw_id.set("")

        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось создать лицензию: {str(e)}")
            self.status.config(text=f"✗ Ошибка: {str(e)}")

    def run(self):
        self.root.mainloop()


if __name__ == "__main__":
    app = LicenseCreator()
    app.run()