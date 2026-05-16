# -*- coding: utf-8 -*-
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import os
import shutil
from license_manager import LicenseManager


def show_activation():
    """Простое окно активации"""

    # Создаем окно
    window = tk.Tk()
    window.title("Активация программы")
    window.geometry("550x450")
    window.resizable(False, False)

    # Центрируем
    window.update_idletasks()
    x = (window.winfo_screenwidth() // 2) - (550 // 2)
    y = (window.winfo_screenheight() // 2) - (450 // 2)
    window.geometry(f'+{x}+{y}')

    # Основная рамка
    main = ttk.Frame(window, padding="15")
    main.pack(fill=tk.BOTH, expand=True)

    # Заголовок
    ttk.Label(main, text="Активация программы", font=('Arial', 16, 'bold')).pack(pady=10)

    # Получаем Hardware ID
    lm = LicenseManager()
    hw_id = lm.get_hardware_id()

    # Рамка с Hardware ID
    # В блоке с Hardware ID измените текст:
    hw_frame = ttk.LabelFrame(main, text="Ваш Hardware ID (на основе серийного номера материнской платы)", padding="10")
    hw_frame.pack(fill=tk.X, pady=10)

    # Добавьте пояснение
    ttk.Label(hw_frame, text="Этот ID привязан к вашей материнской плате",
              foreground="gray", font=('Arial', 8)).pack(pady=2)

    # Текстовое поле с ID
    hw_text = tk.Text(hw_frame, height=3, font=('Courier', 9), wrap=tk.WORD)
    hw_text.pack(fill=tk.X)
    hw_text.insert('1.0', hw_id)
    hw_text.config(state='disabled')

    # Кнопка копирования
    def copy_id():
        window.clipboard_clear()
        window.clipboard_append(hw_id)
        messagebox.showinfo("Успех", "ID скопирован!")

    ttk.Button(hw_frame, text="📋 Копировать ID", command=copy_id).pack(pady=5)

    # Разделитель
    ttk.Separator(main, orient='horizontal').pack(fill=tk.X, pady=10)

    # Рамка активации
    act_frame = ttk.LabelFrame(main, text="Активация (если у вас есть файл лицензии)", padding="10")
    act_frame.pack(fill=tk.X, pady=10)

    # Поле для файла
    file_frame = ttk.Frame(act_frame)
    file_frame.pack(fill=tk.X, pady=5)

    license_path = tk.StringVar()
    entry = ttk.Entry(file_frame, textvariable=license_path)
    entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))

    def browse():
        f = filedialog.askopenfilename(
            title="Выберите файл лицензии",
            filetypes=[("License files", "*.dat"), ("All files", "*.*")]
        )
        if f:
            license_path.set(f)

    ttk.Button(file_frame, text="Обзор", command=browse).pack(side=tk.RIGHT)

    # Статус
    status_label = ttk.Label(act_frame, text="", foreground="blue")
    status_label.pack(pady=5)

    # Функция активации
    def activate():
        path = license_path.get().strip()
        if not path:
            status_label.config(text="❌ Выберите файл лицензии!", foreground="red")
            return

        if not os.path.exists(path):
            status_label.config(text="❌ Файл не найден!", foreground="red")
            return

        try:
            status_label.config(text="⏳ Проверка лицензии...", foreground="blue")
            window.update()

            # Копируем файл
            shutil.copy(path, "license.dat")

            # Проверяем
            is_valid, msg = lm.validate_license()

            if is_valid:
                status_label.config(text="✅ Активация успешна!", foreground="green")
                messagebox.showinfo("Успех", "Программа активирована!\nОкно закроется.")
                window.destroy()
                return True
            else:
                # Удаляем нерабочий файл
                if os.path.exists("license.dat"):
                    os.remove("license.dat")
                status_label.config(text=f"❌ {msg}", foreground="red")

        except Exception as e:
            status_label.config(text=f"❌ Ошибка: {str(e)}", foreground="red")

    # Кнопка активации
    ttk.Button(act_frame, text="✅ Активировать", command=activate).pack(pady=10)

    # Кнопка выхода
    ttk.Button(main, text="Выход", command=window.destroy).pack(pady=10)

    # Запускаем окно
    window.mainloop()

    # Проверяем, появилась ли лицензия после закрытия окна
    return os.path.exists("license.dat")


if __name__ == "__main__":
    if show_activation():
        print("Активация успешна!")
    else:
        print("Активация не выполнена")