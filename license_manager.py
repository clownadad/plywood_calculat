# -*- coding: utf-8 -*-
import hashlib
import subprocess
import json
import os
import sys
import platform
from datetime import datetime, timedelta


class LicenseManager:
    def __init__(self, license_file="license.dat"):
        self.license_file = license_file
        # ИЗМЕНИТЕ ЭТОТ КЛЮЧ НА СВОЙ!
        self.secret_key = "chips123"

    def get_motherboard_serial(self):
        """Получение серийного номера материнской платы"""
        system = platform.system()
        serial = None

        if system == "Windows":
            try:
                # Способ 1: через wmic (Windows)
                result = subprocess.check_output(
                    "wmic baseboard get serialnumber",
                    shell=True,
                    encoding='cp866',
                    errors='ignore'
                )
                lines = result.strip().split('\n')
                if len(lines) > 1:
                    serial = lines[1].strip()
                    if serial and serial != "To be filled by O.E.M.":
                        return serial
            except:
                pass

            try:
                # Способ 2: через wmic (альтернативный)
                result = subprocess.check_output(
                    "wmic csproduct get uuid",
                    shell=True,
                    encoding='cp866',
                    errors='ignore'
                )
                lines = result.strip().split('\n')
                if len(lines) > 1:
                    uuid = lines[1].strip()
                    if uuid:
                        return uuid
            except:
                pass

            try:
                # Способ 3: через реестр Windows
                import winreg
                key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,
                                     r"HARDWARE\DESCRIPTION\System\BIOS")
                serial = winreg.QueryValueEx(key, "SystemSerialNumber")[0]
                winreg.CloseKey(key)
                if serial and serial != "To be filled by O.E.M.":
                    return serial
            except:
                pass

        elif system == "Linux":
            try:
                with open('/sys/class/dmi/id/board_serial', 'r') as f:
                    serial = f.read().strip()
                    if serial:
                        return serial
            except:
                pass

        elif system == "Darwin":  # macOS
            try:
                result = subprocess.check_output(
                    "ioreg -l | grep IOPlatformSerialNumber",
                    shell=True,
                    encoding='utf-8'
                )
                if 'IOPlatformSerialNumber' in result:
                    serial = result.split('"')[3]
                    return serial
            except:
                pass

        # Если ничего не получили, используем комбинацию
        if not serial:
            # Собираем несколько параметров для уникальности
            try:
                import uuid
                serial = str(uuid.getnode())  # MAC-адрес
            except:
                serial = platform.node()

        return serial

    def get_hardware_id(self):
        """Получение уникального ID на основе серийного номера материнской платы"""
        motherboard_serial = self.get_motherboard_serial()

        # Добавляем дополнительную информацию для уникальности
        components = [
            motherboard_serial,
            platform.node(),  # Имя компьютера
            platform.processor(),  # Процессор
        ]

        # Собираем строку
        hardware_string = '_'.join(components)

        # Создаем хеш
        return hashlib.sha256(hardware_string.encode()).hexdigest()

    def create_license(self, user_hardware_id, valid_days=None):
        """Создание лицензии для пользователя"""
        license_data = {
            "hardware_id": user_hardware_id,
            "created": datetime.now().isoformat(),
            "expires": (datetime.now() + timedelta(days=valid_days)).isoformat() if valid_days else "never"
        }

        # Создаем подпись
        license_string = f"{license_data['hardware_id']}_{license_data['created']}_{license_data['expires']}_{self.secret_key}"
        license_data["signature"] = hashlib.sha256(license_string.encode()).hexdigest()

        return license_data

    def save_license(self, license_data, filename=None):
        """Сохранение лицензии в файл"""
        if filename is None:
            filename = self.license_file

        with open(filename, 'w', encoding='utf-8') as f:
            json.dump(license_data, f, ensure_ascii=False, indent=2)

    def load_license(self, filename=None):
        """Загрузка лицензии из файла"""
        if filename is None:
            filename = self.license_file

        if not os.path.exists(filename):
            return None

        with open(filename, 'r', encoding='utf-8') as f:
            return json.load(f)

    def validate_license(self):
        """Проверка лицензии"""
        if not os.path.exists(self.license_file):
            return False, "Лицензия не найдена. Программа требует активации."

        try:
            license_data = self.load_license()
            if not license_data:
                return False, "Ошибка загрузки лицензии"

            current_hw_id = self.get_hardware_id()

            if license_data["hardware_id"] != current_hw_id:
                return False, "Эта копия программы привязана к другому компьютеру (материнская плата)"

            signature = license_data.pop("signature", None)
            if not signature:
                return False, "Лицензия повреждена (нет подписи)"

            license_string = f"{license_data['hardware_id']}_{license_data['created']}_{license_data['expires']}_{self.secret_key}"
            expected_signature = hashlib.sha256(license_string.encode()).hexdigest()

            if signature != expected_signature:
                return False, "Лицензия повреждена (неверная подпись)"

            if license_data["expires"] != "never":
                expires = datetime.fromisoformat(license_data["expires"])
                if datetime.now() > expires:
                    return False, f"Срок действия лицензии истек {expires.strftime('%d.%m.%Y')}"

            return True, "Лицензия действительна"

        except Exception as e:
            return False, f"Ошибка проверки лицензии: {str(e)}"

    def show_hardware_id(self):
        """Показать Hardware ID (на основе материнской платы)"""
        motherboard_serial = self.get_motherboard_serial()
        hw_id = self.get_hardware_id()

        info = f"""
{'=' * 60}
ИНФОРМАЦИЯ О КОМПЬЮТЕРЕ
{'=' * 60}
Серийный номер материнской платы: {motherboard_serial}
Имя компьютера: {platform.node()}
Процессор: {platform.processor()}

Ваш Hardware ID (для активации):
{'-' * 60}
{hw_id}
{'-' * 60}

Отправьте этот ID разработчику для получения лицензии.
{'=' * 60}
"""
        print(info)
        return hw_id