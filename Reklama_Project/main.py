import tkinter as tk
from tkinter import ttk, messagebox, Toplevel
import pandas as pd
import os
from datetime import datetime


# ==================== КЛАССЫ ДЛЯ РАБОТЫ С ДАННЫМИ ====================

class Database:
    """Класс для работы с Excel-файлом (единая база данных)"""

    def __init__(self, filename="EDO_System.xlsx"):
        self.filename = filename
        self.load_data()

    def load_data(self):
        """Загрузка данных из Excel-файла или создание новых таблиц"""
        if os.path.exists(self.filename):
            # Загружаем существующие данные
            self.buh_data = pd.read_excel(self.filename, sheet_name="Бухгалтерия") if "Бухгалтерия" in pd.ExcelFile(
                self.filename).sheet_names else pd.DataFrame(columns=["ID", "Деталь", "Стоимость"])
            self.hr_data = pd.read_excel(self.filename, sheet_name="Отдел_кадров") if "Отдел_кадров" in pd.ExcelFile(
                self.filename).sheet_names else pd.DataFrame(columns=["ID", "Имя", "Возраст", "Должность"])
            self.it_data = pd.read_excel(self.filename,
                                         sheet_name="IT_подразделение") if "IT_подразделение" in pd.ExcelFile(
                self.filename).sheet_names else pd.DataFrame(columns=["ID", "Дата_тестирования", "Результат"])
        else:
            # Создаем пустые таблицы
            self.buh_data = pd.DataFrame(columns=["ID", "Деталь", "Стоимость"])
            self.hr_data = pd.DataFrame(columns=["ID", "Имя", "Возраст", "Должность"])
            self.it_data = pd.DataFrame(columns=["ID", "Дата_тестирования", "Результат"])

        # Генерация ID для новых записей
        self.next_buh_id = len(self.buh_data) + 1
        self.next_hr_id = len(self.hr_data) + 1
        self.next_it_id = len(self.it_data) + 1

    def save_all(self):
        """Сохранение всех данных в один Excel-файл на разных листах"""
        with pd.ExcelWriter(self.filename, engine="openpyxl") as writer:
            self.buh_data.to_excel(writer, sheet_name="Бухгалтерия", index=False)
            self.hr_data.to_excel(writer, sheet_name="Отдел_кадров", index=False)
            self.it_data.to_excel(writer, sheet_name="IT_подразделение", index=False)

    # ===== Методы для бухгалтерии =====
    def add_buh(self, detail, cost):
        new_row = pd.DataFrame([[self.next_buh_id, detail, cost]], columns=["ID", "Деталь", "Стоимость"])
        self.buh_data = pd.concat([self.buh_data, new_row], ignore_index=True)
        self.next_buh_id += 1
        self.save_all()
        return True

    def update_buh(self, idx, detail, cost):
        self.buh_data.loc[idx, "Деталь"] = detail
        self.buh_data.loc[idx, "Стоимость"] = cost
        self.save_all()

    def delete_buh(self, idx):
        self.buh_data = self.buh_data.drop(idx).reset_index(drop=True)
        self.save_all()

    # ===== Методы для отдела кадров =====
    def add_hr(self, name, age, position):
        new_row = pd.DataFrame([[self.next_hr_id, name, age, position]], columns=["ID", "Имя", "Возраст", "Должность"])
        self.hr_data = pd.concat([self.hr_data, new_row], ignore_index=True)
        self.next_hr_id += 1
        self.save_all()
        return True

    def update_hr(self, idx, name, age, position):
        self.hr_data.loc[idx, "Имя"] = name
        self.hr_data.loc[idx, "Возраст"] = age
        self.hr_data.loc[idx, "Должность"] = position
        self.save_all()

    def delete_hr(self, idx):
        self.hr_data = self.hr_data.drop(idx).reset_index(drop=True)
        self.save_all()

    # ===== Методы для IT подразделения =====
    def add_it(self, date, result):
        new_row = pd.DataFrame([[self.next_it_id, date, result]], columns=["ID", "Дата_тестирования", "Результат"])
        self.it_data = pd.concat([self.it_data, new_row], ignore_index=True)
        self.next_it_id += 1
        self.save_all()
        return True


# ==================== БАЗОВОЕ ОКНО С ЭКСПОРТОМ ====================

class BaseWindow:
    """Базовый класс для окон с кнопкой экспорта в Excel"""

    def __init__(self, parent, db, title, sheet_name):
        self.parent = parent
        self.db = db
        self.sheet_name = sheet_name
        self.window = Toplevel(parent)
        self.window.title(title)
        self.window.geometry("800x500")
        self.window.configure(bg="#ADD8E6")  # Голубой фон
        self.setup_ui()

    def setup_ui(self):
        """Настройка интерфейса (переопределяется в наследниках)"""
        pass

    def export_to_excel(self):
        """Экспорт текущей таблицы в Excel (основной файл уже сохранен)"""
        messagebox.showinfo("Экспорт", f"Данные уже сохранены в файл {self.db.filename}\nЛист: {self.sheet_name}")


# ==================== ОКНО БУХГАЛТЕРИИ ====================

class BuhWindow(BaseWindow):
    def __init__(self, parent, db):
        super().__init__(parent, db, "Бухгалтерия - Электронный документооборот", "Бухгалтерия")

    def setup_ui(self):
        # Таблица
        columns = ("ID", "Деталь", "Стоимость")
        self.tree = ttk.Treeview(self.window, columns=columns, show="headings", height=15)
        for col in columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=150)
        self.tree.pack(pady=10, padx=10, fill=tk.BOTH, expand=True)

        # Привязка двойного клика для редактирования
        self.tree.bind("<Double-1>", self.on_double_click)

        # Кнопки
        btn_frame = tk.Frame(self.window, bg="#ADD8E6")
        btn_frame.pack(pady=10)

        tk.Button(btn_frame, text="➕ Добавить", bg="#FFA500", fg="white", font=("Arial", 10, "bold"),
                  command=self.add_record).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="🗑 Удалить", bg="#FFA500", fg="white", font=("Arial", 10, "bold"),
                  command=self.delete_record).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="📊 Экспорт в Excel", bg="#FFA500", fg="white", font=("Arial", 10, "bold"),
                  command=self.export_to_excel).pack(side=tk.LEFT, padx=5)

        self.refresh_table()

    def refresh_table(self):
        for row in self.tree.get_children():
            self.tree.delete(row)
        for _, row in self.db.buh_data.iterrows():
            self.tree.insert("", tk.END, values=list(row))

    def add_record(self):
        dialog = Toplevel(self.window)
        dialog.title("Добавить запись")
        dialog.geometry("300x200")
        dialog.configure(bg="#ADD8E6")

        tk.Label(dialog, text="Деталь:", bg="#ADD8E6").pack(pady=5)
        detail_entry = tk.Entry(dialog, width=30)
        detail_entry.pack(pady=5)

        tk.Label(dialog, text="Стоимость:", bg="#ADD8E6").pack(pady=5)
        cost_entry = tk.Entry(dialog, width=30)
        cost_entry.pack(pady=5)

        def save():
            detail = detail_entry.get()
            try:
                cost = float(cost_entry.get())
                if detail:
                    self.db.add_buh(detail, cost)
                    self.refresh_table()
                    dialog.destroy()
                    messagebox.showinfo("Успех", "Запись добавлена")
                else:
                    messagebox.showwarning("Ошибка", "Введите деталь")
            except ValueError:
                messagebox.showwarning("Ошибка", "Стоимость должна быть числом")

        tk.Button(dialog, text="Сохранить", bg="#FFA500", fg="white", command=save).pack(pady=10)

    def delete_record(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Ошибка", "Выберите запись для удаления")
            return
        if messagebox.askyesno("Подтверждение", "Удалить выбранную запись?"):
            item = self.tree.item(selected[0])
            idx = self.tree.index(selected[0])
            self.db.delete_buh(idx)
            self.refresh_table()

    def on_double_click(self, event):
        selected = self.tree.selection()
        if not selected:
            return
        item = self.tree.item(selected[0])
        values = item['values']
        idx = self.tree.index(selected[0])

        dialog = Toplevel(self.window)
        dialog.title("Редактировать запись")
        dialog.geometry("300x200")
        dialog.configure(bg="#ADD8E6")

        tk.Label(dialog, text="Деталь:", bg="#ADD8E6").pack(pady=5)
        detail_entry = tk.Entry(dialog, width=30)
        detail_entry.insert(0, values[1])
        detail_entry.pack(pady=5)

        tk.Label(dialog, text="Стоимость:", bg="#ADD8E6").pack(pady=5)
        cost_entry = tk.Entry(dialog, width=30)
        cost_entry.insert(0, values[2])
        cost_entry.pack(pady=5)

        def update():
            try:
                cost = float(cost_entry.get())
                self.db.update_buh(idx, detail_entry.get(), cost)
                self.refresh_table()
                dialog.destroy()
                messagebox.showinfo("Успех", "Запись обновлена")
            except ValueError:
                messagebox.showwarning("Ошибка", "Стоимость должна быть числом")

        tk.Button(dialog, text="Обновить", bg="#FFA500", fg="white", command=update).pack(pady=10)

    def export_to_excel(self):
        messagebox.showinfo("Экспорт", f"Данные бухгалтерии сохранены в файл\n{self.db.filename}\nЛист: Бухгалтерия")


# ==================== ОКНО ОТДЕЛА КАДРОВ ====================

class HRWindow(BaseWindow):
    def __init__(self, parent, db):
        super().__init__(parent, db, "Отдел кадров - Электронный документооборот", "Отдел_кадров")

    def setup_ui(self):
        positions = ["Сварщик", "Токарь", "Инженер", "Электрик", "Механик"]

        columns = ("ID", "Имя", "Возраст", "Должность")
        self.tree = ttk.Treeview(self.window, columns=columns, show="headings", height=15)
        for col in columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=150)
        self.tree.pack(pady=10, padx=10, fill=tk.BOTH, expand=True)

        self.tree.bind("<Double-1>", self.on_double_click)

        btn_frame = tk.Frame(self.window, bg="#ADD8E6")
        btn_frame.pack(pady=10)

        tk.Button(btn_frame, text="➕ Добавить", bg="#FFA500", fg="white", font=("Arial", 10, "bold"),
                  command=self.add_record).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="🗑 Удалить", bg="#FFA500", fg="white", font=("Arial", 10, "bold"),
                  command=self.delete_record).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="📊 Экспорт в Excel", bg="#FFA500", fg="white", font=("Arial", 10, "bold"),
                  command=self.export_to_excel).pack(side=tk.LEFT, padx=5)

        self.refresh_table()

    def refresh_table(self):
        for row in self.tree.get_children():
            self.tree.delete(row)
        for _, row in self.db.hr_data.iterrows():
            self.tree.insert("", tk.END, values=list(row))

    def add_record(self):
        positions = ["Сварщик", "Токарь", "Инженер", "Электрик", "Механик"]

        dialog = Toplevel(self.window)
        dialog.title("Добавить сотрудника")
        dialog.geometry("300x250")
        dialog.configure(bg="#ADD8E6")

        tk.Label(dialog, text="Имя:", bg="#ADD8E6").pack(pady=5)
        name_entry = tk.Entry(dialog, width=30)
        name_entry.pack(pady=5)

        tk.Label(dialog, text="Возраст:", bg="#ADD8E6").pack(pady=5)
        age_entry = tk.Entry(dialog, width=30)
        age_entry.pack(pady=5)

        tk.Label(dialog, text="Должность:", bg="#ADD8E6").pack(pady=5)
        position_combo = ttk.Combobox(dialog, values=positions, width=27)
        position_combo.pack(pady=5)

        def save():
            name = name_entry.get()
            try:
                age = int(age_entry.get())
                position = position_combo.get()
                if name and position:
                    self.db.add_hr(name, age, position)
                    self.refresh_table()
                    dialog.destroy()
                    messagebox.showinfo("Успех", "Сотрудник добавлен")
                else:
                    messagebox.showwarning("Ошибка", "Заполните все поля")
            except ValueError:
                messagebox.showwarning("Ошибка", "Возраст должен быть числом")

        tk.Button(dialog, text="Сохранить", bg="#FFA500", fg="white", command=save).pack(pady=10)

    def delete_record(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Ошибка", "Выберите запись для удаления")
            return
        if messagebox.askyesno("Подтверждение", "Удалить выбранную запись?"):
            idx = self.tree.index(selected[0])
            self.db.delete_hr(idx)
            self.refresh_table()

    def on_double_click(self, event):
        selected = self.tree.selection()
        if not selected:
            return
        item = self.tree.item(selected[0])
        values = item['values']
        idx = self.tree.index(selected[0])
        positions = ["Сварщик", "Токарь", "Инженер", "Электрик", "Механик"]

        dialog = Toplevel(self.window)
        dialog.title("Редактировать сотрудника")
        dialog.geometry("300x250")
        dialog.configure(bg="#ADD8E6")

        tk.Label(dialog, text="Имя:", bg="#ADD8E6").pack(pady=5)
        name_entry = tk.Entry(dialog, width=30)
        name_entry.insert(0, values[1])
        name_entry.pack(pady=5)

        tk.Label(dialog, text="Возраст:", bg="#ADD8E6").pack(pady=5)
        age_entry = tk.Entry(dialog, width=30)
        age_entry.insert(0, values[2])
        age_entry.pack(pady=5)

        tk.Label(dialog, text="Должность:", bg="#ADD8E6").pack(pady=5)
        position_combo = ttk.Combobox(dialog, values=positions, width=27)
        position_combo.set(values[3])
        position_combo.pack(pady=5)

        def update():
            try:
                age = int(age_entry.get())
                self.db.update_hr(idx, name_entry.get(), age, position_combo.get())
                self.refresh_table()
                dialog.destroy()
                messagebox.showinfo("Успех", "Запись обновлена")
            except ValueError:
                messagebox.showwarning("Ошибка", "Возраст должен быть числом")

        tk.Button(dialog, text="Обновить", bg="#FFA500", fg="white", command=update).pack(pady=10)

    def export_to_excel(self):
        messagebox.showinfo("Экспорт", f"Данные отдела кадров сохранены в файл\n{self.db.filename}\nЛист: Отдел_кадров")




class ITWindow(BaseWindow):
    def __init__(self, parent, db):
        super().__init__(parent, db, "IT-подразделение - Электронный документооборот", "IT_подразделение")

    def setup_ui(self):
        columns = ("ID", "Дата_тестирования", "Результат")
        self.tree = ttk.Treeview(self.window, columns=columns, show="headings", height=15)
        for col in columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=200)
        self.tree.pack(pady=10, padx=10, fill=tk.BOTH, expand=True)

        btn_frame = tk.Frame(self.window, bg="#ADD8E6")
        btn_frame.pack(pady=10)

        tk.Button(btn_frame, text="🧪 Тестирование №1", bg="#FFA500", fg="white", font=("Arial", 10, "bold"),
                  command=lambda: self.run_test("Тест №1", "успешно")).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="🧪 Тестирование №2", bg="#FFA500", fg="white", font=("Arial", 10, "bold"),
                  command=lambda: self.run_test("Тест №2", "успешно")).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="📊 Экспорт в Excel", bg="#FFA500", fg="white", font=("Arial", 10, "bold"),
                  command=self.export_to_excel).pack(side=tk.LEFT, padx=5)

        self.refresh_table()

    def refresh_table(self):
        for row in self.tree.get_children():
            self.tree.delete(row)
        for _, row in self.db.it_data.iterrows():
            self.tree.insert("", tk.END, values=list(row))

    def run_test(self, test_name, result):
        # Всплывающее окно
        messagebox.showinfo("Результат тестирования", f"Тестирование выполнено успешно!\n{test_name}: {result}")

        # Добавление записи в таблицу
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.db.add_it(now, f"{test_name} - {result}")
        self.refresh_table()

    def export_to_excel(self):
        messagebox.showinfo("Экспорт",
                            f"Данные IT-подразделения сохранены в файл\n{self.db.filename}\nЛист: IT_подразделение")




class AdminWindow:
    def __init__(self, parent, db):
        self.parent = parent
        self.db = db
        self.current_sheet = "Бухгалтерия"

        self.window = Toplevel(parent)
        self.window.title("Администрация - Электронный документооборот")
        self.window.geometry("900x600")
        self.window.configure(bg="#ADD8E6")
        self.setup_ui()

    def setup_ui(self):
        # Верхняя панель фильтрации
        filter_frame = tk.Frame(self.window, bg="#ADD8E6")
        filter_frame.pack(pady=10)

        tk.Label(filter_frame, text="Выберите отдел:", bg="#ADD8E6", font=("Arial", 10)).pack(side=tk.LEFT, padx=5)

        self.department_var = tk.StringVar(value="Бухгалтерия")
        dept_combo = ttk.Combobox(filter_frame, textvariable=self.department_var,
                                  values=["Бухгалтерия", "Отдел кадров", "IT подразделение"], width=20)
        dept_combo.pack(side=tk.LEFT, padx=5)

        tk.Label(filter_frame, text="Фильтр (поиск):", bg="#ADD8E6", font=("Arial", 10)).pack(side=tk.LEFT, padx=5)
        self.filter_entry = tk.Entry(filter_frame, width=20)
        self.filter_entry.pack(side=tk.LEFT, padx=5)

        tk.Button(filter_frame, text="🔍 Применить фильтр", bg="#FFA500", fg="white", font=("Arial", 9, "bold"),
                  command=self.apply_filter).pack(side=tk.LEFT, padx=5)
        tk.Button(filter_frame, text="🔄 Сбросить", bg="#FFA500", fg="white", font=("Arial", 9, "bold"),
                  command=self.reset_filter).pack(side=tk.LEFT, padx=5)
        tk.Button(filter_frame, text="📊 Экспорт в Excel", bg="#FFA500", fg="white", font=("Arial", 9, "bold"),
                  command=self.export_all).pack(side=tk.LEFT, padx=5)

        # Таблица
        columns = ("ID", "Деталь", "Стоимость")
        self.tree = ttk.Treeview(self.window, columns=columns, show="headings", height=20)
        self.update_tree_columns()
        self.tree.pack(pady=10, padx=10, fill=tk.BOTH, expand=True)

        self.tree.bind("<Double-1>", self.on_double_click)

        # Кнопки управления
        btn_frame = tk.Frame(self.window, bg="#ADD8E6")
        btn_frame.pack(pady=10)

        tk.Button(btn_frame, text="➕ Добавить", bg="#FFA500", fg="white", font=("Arial", 10, "bold"),
                  command=self.add_record).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="✏ Изменить", bg="#FFA500", fg="white", font=("Arial", 10, "bold"),
                  command=self.edit_record).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="🗑 Удалить", bg="#FFA500", fg="white", font=("Arial", 10, "bold"),
                  command=self.delete_record).pack(side=tk.LEFT, padx=5)

        # Привязка смены отдела
        dept_combo.bind("<<ComboboxSelected>>", lambda e: self.load_table())

        self.load_table()

    def update_tree_columns(self):
        """Обновляет колонки таблицы в зависимости от выбранного отдела"""
        for col in self.tree.get_children():
            self.tree.delete(col)

        if self.department_var.get() == "Бухгалтерия":
            columns = ("ID", "Деталь", "Стоимость")
            self.tree["columns"] = columns
            for col in columns:
                self.tree.heading(col, text=col)
                self.tree.column(col, width=200)
        elif self.department_var.get() == "Отдел кадров":
            columns = ("ID", "Имя", "Возраст", "Должность")
            self.tree["columns"] = columns
            for col in columns:
                self.tree.heading(col, text=col)
                self.tree.column(col, width=150)
        else:  # IT подразделение
            columns = ("ID", "Дата_тестирования", "Результат")
            self.tree["columns"] = columns
            for col in columns:
                self.tree.heading(col, text=col)
                self.tree.column(col, width=250)

    def load_table(self):
        """Загружает данные в таблицу в зависимости от выбранного отдела"""
        self.update_tree_columns()

        for row in self.tree.get_children():
            self.tree.delete(row)

        filter_text = self.filter_entry.get().lower()

        if self.department_var.get() == "Бухгалтерия":
            data = self.db.buh_data
            for idx, row in data.iterrows():
                if filter_text and filter_text not in str(row.values).lower():
                    continue
                self.tree.insert("", tk.END, values=list(row), tags=(idx,))
        elif self.department_var.get() == "Отдел кадров":
            data = self.db.hr_data
            for idx, row in data.iterrows():
                if filter_text and filter_text not in str(row.values).lower():
                    continue
                self.tree.insert("", tk.END, values=list(row), tags=(idx,))
        else:  # IT подразделение
            data = self.db.it_data
            for idx, row in data.iterrows():
                if filter_text and filter_text not in str(row.values).lower():
                    continue
                self.tree.insert("", tk.END, values=list(row), tags=(idx,))

    def apply_filter(self):
        self.load_table()

    def reset_filter(self):
        self.filter_entry.delete(0, tk.END)
        self.load_table()

    def get_current_data(self):
        """Возвращает текущие данные и индекс в зависимости от выбранного отдела"""
        if self.department_var.get() == "Бухгалтерия":
            return self.db.buh_data, "buh"
        elif self.department_var.get() == "Отдел кадров":
            return self.db.hr_data, "hr"
        else:
            return self.db.it_data, "it"

    def add_record(self):
        dept = self.department_var.get()
        if dept == "Бухгалтерия":
            self.add_buh_record()
        elif dept == "Отдел кадров":
            self.add_hr_record()
        else:
            messagebox.showinfo("Информация", "В IT разделе добавление записей происходит через тестирование")

    def add_buh_record(self):
        dialog = Toplevel(self.window)
        dialog.title("Добавить запись - Бухгалтерия")
        dialog.geometry("300x200")
        dialog.configure(bg="#ADD8E6")

        tk.Label(dialog, text="Деталь:", bg="#ADD8E6").pack(pady=5)
        detail_entry = tk.Entry(dialog, width=30)
        detail_entry.pack(pady=5)

        tk.Label(dialog, text="Стоимость:", bg="#ADD8E6").pack(pady=5)
        cost_entry = tk.Entry(dialog, width=30)
        cost_entry.pack(pady=5)

        def save():
            try:
                cost = float(cost_entry.get())
                self.db.add_buh(detail_entry.get(), cost)
                self.load_table()
                dialog.destroy()
                messagebox.showinfo("Успех", "Запись добавлена")
            except ValueError:
                messagebox.showwarning("Ошибка", "Стоимость должна быть числом")

        tk.Button(dialog, text="Сохранить", bg="#FFA500", fg="white", command=save).pack(pady=10)

    def add_hr_record(self):
        positions = ["Сварщик", "Токарь", "Инженер", "Электрик", "Механик"]

        dialog = Toplevel(self.window)
        dialog.title("Добавить сотрудника")
        dialog.geometry("300x250")
        dialog.configure(bg="#ADD8E6")

        tk.Label(dialog, text="Имя:", bg="#ADD8E6").pack(pady=5)
        name_entry = tk.Entry(dialog, width=30)
        name_entry.pack(pady=5)

        tk.Label(dialog, text="Возраст:", bg="#ADD8E6").pack(pady=5)
        age_entry = tk.Entry(dialog, width=30)
        age_entry.pack(pady=5)

        tk.Label(dialog, text="Должность:", bg="#ADD8E6").pack(pady=5)
        position_combo = ttk.Combobox(dialog, values=positions, width=27)
        position_combo.pack(pady=5)

        def save():
            try:
                age = int(age_entry.get())
                self.db.add_hr(name_entry.get(), age, position_combo.get())
                self.load_table()
                dialog.destroy()
                messagebox.showinfo("Успех", "Сотрудник добавлен")
            except ValueError:
                messagebox.showwarning("Ошибка", "Возраст должен быть числом")

        tk.Button(dialog, text="Сохранить", bg="#FFA500", fg="white", command=save).pack(pady=10)

    def edit_record(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Ошибка", "Выберите запись для редактирования")
            return

        dept = self.department_var.get()
        item = self.tree.item(selected[0])
        values = item['values']
        idx = int(item['tags'][0])

        if dept == "Бухгалтерия":
            self.edit_buh_record(idx, values)
        elif dept == "Отдел кадров":
            self.edit_hr_record(idx, values)
        else:
            messagebox.showinfo("Информация", "IT записи редактируются только через тестирование")

    def edit_buh_record(self, idx, values):
        dialog = Toplevel(self.window)
        dialog.title("Редактировать запись")
        dialog.geometry("300x200")
        dialog.configure(bg="#ADD8E6")

        tk.Label(dialog, text="Деталь:", bg="#ADD8E6").pack(pady=5)
        detail_entry = tk.Entry(dialog, width=30)
        detail_entry.insert(0, values[1])
        detail_entry.pack(pady=5)

        tk.Label(dialog, text="Стоимость:", bg="#ADD8E6").pack(pady=5)
        cost_entry = tk.Entry(dialog, width=30)
        cost_entry.insert(0, values[2])
        cost_entry.pack(pady=5)

        def update():
            try:
                cost = float(cost_entry.get())
                self.db.update_buh(idx, detail_entry.get(), cost)
                self.load_table()
                dialog.destroy()
                messagebox.showinfo("Успех", "Запись обновлена")
            except ValueError:
                messagebox.showwarning("Ошибка", "Стоимость должна быть числом")

        tk.Button(dialog, text="Обновить", bg="#FFA500", fg="white", command=update).pack(pady=10)

    def edit_hr_record(self, idx, values):
        positions = ["Сварщик", "Токарь", "Инженер", "Электрик", "Механик"]

        dialog = Toplevel(self.window)
        dialog.title("Редактировать сотрудника")
        dialog.geometry("300x250")
        dialog.configure(bg="#ADD8E6")

        tk.Label(dialog, text="Имя:", bg="#ADD8E6").pack(pady=5)
        name_entry = tk.Entry(dialog, width=30)
        name_entry.insert(0, values[1])
        name_entry.pack(pady=5)

        tk.Label(dialog, text="Возраст:", bg="#ADD8E6").pack(pady=5)
        age_entry = tk.Entry(dialog, width=30)
        age_entry.insert(0, values[2])
        age_entry.pack(pady=5)

        tk.Label(dialog, text="Должность:", bg="#ADD8E6").pack(pady=5)
        position_combo = ttk.Combobox(dialog, values=positions, width=27)
        position_combo.set(values[3])
        position_combo.pack(pady=5)

        def update():
            try:
                age = int(age_entry.get())
                self.db.update_hr(idx, name_entry.get(), age, position_combo.get())
                self.load_table()
                dialog.destroy()
                messagebox.showinfo("Успех", "Запись обновлена")
            except ValueError:
                messagebox.showwarning("Ошибка", "Возраст должен быть числом")

        tk.Button(dialog, text="Обновить", bg="#FFA500", fg="white", command=update).pack(pady=10)

    def delete_record(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Ошибка", "Выберите запись для удаления")
            return

        if messagebox.askyesno("Подтверждение", "Удалить выбранную запись?"):
            dept = self.department_var.get()
            item = self.tree.item(selected[0])
            idx = int(item['tags'][0])

            if dept == "Бухгалтерия":
                self.db.delete_buh(idx)
            elif dept == "Отдел кадров":
                self.db.delete_hr(idx)
            else:
                messagebox.showinfo("Информация", "IT записи удаляются автоматически")
                return

            self.load_table()
            messagebox.showinfo("Успех", "Запись удалена")

    def export_all(self):
        self.db.save_all()
        messagebox.showinfo("Экспорт",
                            f"Все данные экспортированы в файл\n{self.db.filename}\nЛисты: Бухгалтерия, Отдел_кадров, IT_подразделение")

    def on_double_click(self, event):
        self.edit_record()




class LoginWindow:
    def __init__(self):
        self.db = Database()
        self.root = tk.Tk()
        self.root.title("Электронный документооборот - АО НЗ 70-летия Победы")
        self.root.geometry("400x350")
        self.root.configure(bg="#ADD8E6")
        self.setup_ui()
        self.root.mainloop()

    def setup_ui(self):
        # Заголовок
        title = tk.Label(self.root, text="АО «НЗ 70-летия Победы»", font=("Arial", 14, "bold"), bg="#ADD8E6", fg="#333")
        title.pack(pady=20)

        subtitle = tk.Label(self.root, text="Система электронного документооборота", font=("Arial", 10), bg="#ADD8E6",
                            fg="#555")
        subtitle.pack(pady=5)

        # Рамка для формы входа
        frame = tk.Frame(self.root, bg="#ADD8E6", bd=2, relief="groove")
        frame.pack(pady=30, padx=50, fill="both", expand=True)

        tk.Label(frame, text="Логин (роль):", bg="#ADD8E6", font=("Arial", 10)).pack(pady=10)

        # Выбор роли из списка
        self.role_var = tk.StringVar(value="Бухгалтерия")
        roles = ["Администрация", "Бухгалтерия", "Отдел кадров", "IT подразделение"]
        role_combo = ttk.Combobox(frame, textvariable=self.role_var, values=roles, width=25)
        role_combo.pack(pady=5)

        tk.Label(frame, text="Пароль:", bg="#ADD8E6", font=("Arial", 10)).pack(pady=10)
        self.password_entry = tk.Entry(frame, show="*", width=25)
        self.password_entry.pack(pady=5)

        tk.Button(frame, text="Войти", bg="#FFA500", fg="white", font=("Arial", 10, "bold"),
                  command=self.login, width=15).pack(pady=20)

        # Информация о паролях
        info_frame = tk.Frame(self.root, bg="#ADD8E6")
        info_frame.pack(pady=10)
        tk.Label(info_frame, text="Пароли по ролям:", bg="#ADD8E6", font=("Arial", 8), fg="#555").pack()
        tk.Label(info_frame, text="Администрация - 1111 | Бухгалтерия - 2222 | Отдел кадров - 3333 | IT - 4444",
                 bg="#ADD8E6", font=("Arial", 8), fg="#555").pack()

    def login(self):
        role = self.role_var.get()
        password = self.password_entry.get()

        passwords = {
            "Администрация": "1111",
            "Бухгалтерия": "2222",
            "Отдел кадров": "3333",
            "IT подразделение": "4444"
        }

        if passwords.get(role) == password:
            self.root.withdraw()  # Скрываем окно авторизации

            if role == "Администрация":
                AdminWindow(self.root, self.db)
            elif role == "Бухгалтерия":
                BuhWindow(self.root, self.db)
            elif role == "Отдел кадров":
                HRWindow(self.root, self.db)
            elif role == "IT подразделение":
                ITWindow(self.root, self.db)

            # При закрытии окна - возвращаемся к авторизации
            self.root.wait_window()
            self.root.deiconify()
            self.password_entry.delete(0, tk.END)
        else:
            messagebox.showerror("Ошибка", "Неверный пароль для выбранной роли!")




if __name__ == "__main__":
    LoginWindow()
