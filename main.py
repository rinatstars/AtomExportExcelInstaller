import os
import sys
import shutil
import configparser
import tkinter as tk
import json
from tkinter import ttk, messagebox
from pathlib import Path
import time


# -------------------------
# UI установки
# -------------------------

class InstallerUI:

    def __init__(self):

        self.root = tk.Tk()
        self.root.title("Установка Excel-экспорта")
        self.root.geometry("420x150")
        self.root.resizable(False, False)

        # Загрузка иконки
        try:
            self.set_icon()
        except:
            pass

        ttk.Label(
            self.root,
            text="Установка Excel-экспорта для Atom",
            font=("Segoe UI", 11, "bold")
        ).pack(pady=10)

        self.status = ttk.Label(self.root, text="Запуск установки...")
        self.status.pack()

        self.progress = ttk.Progressbar(
            self.root,
            length=350,
            mode="determinate"
        )
        self.progress.pack(pady=10)

        self.root.update()

    def set_icon(self):
        try:
            icon_path = self.resource_path("app.ico")
            self.root.iconbitmap(icon_path)

            img = tk.PhotoImage(file=self.resource_path("app.png"))
            self.root.iconphoto(True, img)

        except Exception:
            pass

    def step(self, text, value):

        self.status.config(text=text)
        self.progress["value"] = value
        self.root.update()
        time.sleep(0.3)

    def resource_path(self, relative_path):
        try:
            base_path = sys._MEIPASS
        except Exception:
            base_path = os.path.abspath(".")
        return os.path.join(base_path, relative_path)


# -------------------------
# Поиск установок Atom
# -------------------------

def find_atom_installations():

    installations = []

    for drive in ["C:", "D:", "E:"]:

        drive_path = Path(drive + "\\")

        if not drive_path.exists():
            continue

        for path in drive_path.glob("Atom*"):

            db_ini = path / "Ini" / "DB.ini"

            if db_ini.exists():
                installations.append(str(path))

    return installations


# -------------------------
# Окно выбора Atom
# -------------------------

def choose_atom_gui(installations):

    selected = {"path": None}

    win = tk.Toplevel()
    win.title("Выбор установки Atom")
    win.geometry("500x260")
    win.resizable(False, False)

    ttk.Label(
        win,
        text="Найдено несколько установок Atom.\nВыберите куда установить экспорт Excel:",
        justify="center"
    ).pack(pady=10)

    listbox = tk.Listbox(win, height=8)

    for item in installations:
        listbox.insert(tk.END, item)

    listbox.pack(fill="both", expand=True, padx=20)

    def confirm():

        selection = listbox.curselection()

        if not selection:
            messagebox.showwarning("Выбор установки", "Выберите папку Atom.")
            return

        selected["path"] = installations[selection[0]]
        win.destroy()

    ttk.Button(win, text="Установить", command=confirm).pack(pady=10)

    win.grab_set()
    win.wait_window()

    return selected["path"]


# -------------------------
# Копирование файлов
# -------------------------

def copy_file(src, dst, overwrite=True):

    os.makedirs(os.path.dirname(dst), exist_ok=True)

    if os.path.exists(dst):

        if overwrite:
            shutil.copy2(src, dst)

    else:
        shutil.copy2(src, dst)


def copy_tree(src, dst):

    if not os.path.exists(src):
        return

    os.makedirs(dst, exist_ok=True)

    for root, dirs, files in os.walk(src):

        rel = os.path.relpath(root, src)
        target_dir = os.path.join(dst, rel)

        os.makedirs(target_dir, exist_ok=True)

        for f in files:

            src_file = os.path.join(root, f)
            dst_file = os.path.join(target_dir, f)

            shutil.copy2(src_file, dst_file)

# -------------------------
# Настройка settings.json
# -------------------------

def configure_settings_json(settings_path, atom_root):

    reports_dir = os.path.join(atom_root, "Reports")

    with open(settings_path, "r", encoding="utf-8") as f:
        data = json.load(f)

    data["xml_folder"] = reports_dir

    with open(settings_path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=4, ensure_ascii=False)

# -------------------------
# Настройка DB.ini
# -------------------------

def configure_db_ini(db_ini, scripts_path):

    config = configparser.ConfigParser()
    config.optionxform = str

    try:
        config.read(db_ini, encoding="utf-8")
        encoding = "utf-8"
    except UnicodeDecodeError:
        config.read(db_ini, encoding="cp1251")
        encoding = "cp1251"

    if "AutoExport" not in config:
        config["AutoExport"] = {}

    reports_dir = os.path.dirname(scripts_path)
    config["AutoExport"]["dir"] = reports_dir + "\\"
    config["AutoExport"]["programPath"] = os.path.join(
        scripts_path, "exportExcel.exe"
    )
    config["AutoExport"]["bXML"] = "1"

    if "dbSettings" not in config:
        config["dbSettings"] = {}

    config["dbSettings"]["autoExport"] = "1"

    with open(db_ini, "w", encoding=encoding) as f:
        config.write(f)

# -------------------------
# Установка
# -------------------------

def install(atom_root, ui):

    installer_dir = os.path.dirname(os.path.abspath(sys.argv[0]))
    payload = os.path.join(installer_dir, "payload")

    scripts_dir = os.path.join(atom_root, "Reports", "scripts")
    os.makedirs(scripts_dir, exist_ok=True)

    ui.step("Копирование основных файлов...", 40)

    copy_file(
        os.path.join(payload, "exportExcel.exe"),
        os.path.join(scripts_dir, "exportExcel.exe")
    )

    copy_file(
        os.path.join(payload, "ExportExcelConfigurator.exe"),
        os.path.join(scripts_dir, "ExportExcelConfigurator.exe")
    )

    ui.step("Проверка настроек...", 60)

    settings_src = os.path.join(payload, "settings.json")
    settings_dst = os.path.join(scripts_dir, "settings.json")

    if not os.path.exists(settings_dst):
        shutil.copy2(settings_src, settings_dst)

    configure_settings_json(settings_dst, atom_root)

    copy_file(
        os.path.join(payload, "version.txt"),
        os.path.join(scripts_dir, "version.txt")
    )

    ui.step("Установка внутренних компонентов...", 75)

    copy_tree(
        os.path.join(payload, "_internal"),
        os.path.join(scripts_dir, "_internal")
    )

    ui.step("Настройка Atom...", 90)

    db_ini = os.path.join(atom_root, "Ini", "DB.ini")
    configure_db_ini(db_ini, scripts_dir)

    ui.step("Завершение установки...", 100)


# -------------------------
# Основная функция
# -------------------------

def main():

    ui = InstallerUI()

    ui.step("Поиск установок Atom...", 10)

    installs = find_atom_installations()

    if not installs:

        messagebox.showerror(
            "Ошибка установки",
            "Не удалось найти установленный Atom.\n\n"
            "Установите Atom перед установкой экспорта."
        )

        ui.root.destroy()
        return

    ui.step("Анализ найденных установок...", 25)

    if len(installs) == 1:

        atom_root = installs[0]

    else:

        atom_root = choose_atom_gui(installs)

        if not atom_root:
            ui.root.destroy()
            return

    try:

        install(atom_root, ui)

    except Exception as e:

        messagebox.showerror(
            "Ошибка установки",
            str(e)
        )

        ui.root.destroy()
        return

    messagebox.showinfo(
        "Установка завершена",
        "Экспорт Excel успешно установлен.\n\n"
        "Перезапустите Atom."
    )

    ui.root.destroy()


# -------------------------

if __name__ == "__main__":
    main()