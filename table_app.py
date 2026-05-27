import customtkinter as ctk
from tkinter import messagebox
from docx import Document
import os
from dotenv import load_dotenv

load_dotenv()

class ZamenaApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("")
        self.attributes("-fullscreen", True)
        self.attributes("-topmost", True)

        # Пути к файлам
        self.file1_path = os.getenv("ZAMENA_PATH", "")
        self.file2_path = os.getenv("ZANYATOST_PATH", "")

        self.current_window = None

        # Кнопки
        btn_frame = ctk.CTkFrame(self, fg_color="transparent")
        btn_frame.pack(expand=True)

        self.btn1 = ctk.CTkButton(
            btn_frame,
            text="Просмотр замен",
            command=lambda: self.load_file(self.file1_path),
            width=380,
            height=100,
            font=ctk.CTkFont(size=22, weight="bold"),
            corner_radius=20,
        )
        self.btn1.grid(row=0, column=0, padx=25)

        self.btn2 = ctk.CTkButton(
            btn_frame,
            text="Просмотр занятости аудиторий",
            command=lambda: self.load_file(self.file2_path),
            width=380,
            height=100,
            font=ctk.CTkFont(size=22, weight="bold"),
            corner_radius=20,
        )
        self.btn2.grid(row=0, column=1, padx=25)

        # Статус
        self.status = ctk.CTkLabel(
            self, text="Нажмите для просмотра", font=ctk.CTkFont(size=16)
        )
        self.status.pack(pady=45)


    def load_file(self, file_path):
        if not file_path or not os.path.exists(file_path):
            messagebox.showerror("Ошибка", f"Файл не найден:\n{file_path}")
            return

        try:
            doc = Document(file_path)
            filename = os.path.basename(file_path)

            # Определяем тип файла по первой таблице
            if doc.tables:
                first_table = doc.tables[0]
                # Если в первой строке таблицы есть колонка "Аудитория" – это занятость
                header_cells = [cell.text.strip() for cell in first_table.rows[0].cells]
                if "Аудитория" in header_cells:
                    self.show_schedule_table(doc, filename)
                else:
                    # Извлекаем заголовок для файла замен
                    header_text = ""
                    for para in doc.paragraphs[:6]:
                        if para.text.strip():
                            header_text += para.text.strip() + "\n"
                    self.show_beautiful_table(doc, header_text, filename)
            else:
                messagebox.showerror("Ошибка", "В документе нет таблиц")

        except Exception as e:
            messagebox.showerror("Ошибка", str(e))

    def show_beautiful_table(self, doc, header_text, filename):
        # Закрываем предыдущее окно, если оно открыто
        if self.current_window is not None and self.current_window.winfo_exists():
            self.current_window.destroy()

        win = ctk.CTkToplevel(self)
        win.title("")
        win.attributes("-fullscreen", True)
        win.attributes("-topmost", True)
        win.protocol("WM_DELETE_WINDOW", lambda: self.on_window_close(win))

        win.update()
        win.lift()
        win.focus()
        win.after(100, lambda: win.lift())
        win.after(100, lambda: win.focus())

        self.current_window = win

        # Шапка
        header_frame = ctk.CTkFrame(win, fg_color="#1f538d")
        header_frame.pack(fill="x", pady=12)

        back_btn = ctk.CTkButton(
            header_frame,
            text="← НАЗАД",
            command=lambda: self.on_window_close(win),
            width=120,
            height=35,
            font=ctk.CTkFont(size=12, weight="bold"),
            corner_radius=10,
        )
        back_btn.pack(side="left", padx=10, pady=18)

        header_label = ctk.CTkLabel(
            header_frame,
            text=header_text.strip(),
            font=ctk.CTkFont(size=19, weight="bold"),
            wraplength=1050,
            justify="center",
        )
        header_label.pack(side="left", expand=True, pady=18, padx=10)

        # Таблица
        table_frame = ctk.CTkFrame(win)
        table_frame.pack(fill="both", expand=True, padx=0, pady=10)

        from tkinter import ttk

        columns = (
            "Группа",
            "Урок по расписанию",
            "Преподаватель",
            "№ урока",
            "Заменить уроком",
            "Преподаватель ",
        )

        tv = ttk.Treeview(table_frame, columns=columns, show="headings", height=24)

        style = ttk.Style()
        style.theme_use("clam")
        style.configure(
            "Treeview",
            font=("Arial", 14),
            rowheight=30,
            background="#212121",
            foreground="#ffffff",
            fieldbackground="#212121",
        )
        style.configure(
            "Treeview.Heading",
            font=("Arial", 12, "bold"),
            background="#1f538d",
            foreground="#ffffff",
        )
        style.map("Treeview", background=[("selected", "#1f538d")])

        for col in columns:
            tv.heading(col, text=col)
            tv.column(col, width=185, anchor="center")

        tv.pack(side="left", fill="both", expand=True)

        scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=tv.yview)
        scrollbar.pack(side="right", fill="y")
        tv.configure(yscrollcommand=scrollbar.set)

        # Заполнение данными
        if doc.tables:
            table = doc.tables[0]
            for row in table.rows[1:]:
                values = [cell.text.strip() for cell in row.cells]
                if len(values) >= 6:
                    tv.insert("", "end", values=values[:6])

        bottom_frame = ctk.CTkFrame(win)
        bottom_frame.pack(pady=10, fill="x", padx=0)

        info = ctk.CTkLabel(
            bottom_frame,
            text="Просмотр замен",
            font=ctk.CTkFont(size=13),
            text_color="gray",
        )
        info.pack()

    def show_schedule_table(self, doc, filename):
        """Отображение таблицы занятости аудиторий"""
        if self.current_window is not None and self.current_window.winfo_exists():
            self.current_window.destroy()

        win = ctk.CTkToplevel(self)
        win.title("")
        win.attributes("-fullscreen", True)
        win.attributes("-topmost", True)
        win.protocol("WM_DELETE_WINDOW", lambda: self.on_window_close(win))

        win.update()
        win.lift()
        win.focus()
        win.after(100, lambda: win.lift())
        win.after(100, lambda: win.focus())

        self.current_window = win

        # Заголовок (первые параграфы)
        header_text = ""
        for para in doc.paragraphs[:5]:
            if para.text.strip():
                header_text += para.text.strip() + "\n"
        if not header_text:
            header_text = "Занятость аудиторий"

        # Шапка
        header_frame = ctk.CTkFrame(win, fg_color="#1f538d")
        header_frame.pack(fill="x", pady=12)

        back_btn = ctk.CTkButton(
            header_frame,
            text="← НАЗАД",
            command=lambda: self.on_window_close(win),
            width=120,
            height=35,
            font=ctk.CTkFont(size=12, weight="bold"),
            corner_radius=10,
        )
        back_btn.pack(side="left", padx=10, pady=18)

        header_label = ctk.CTkLabel(
            header_frame,
            text=header_text.strip(),
            font=ctk.CTkFont(size=19, weight="bold"),
            wraplength=1050,
            justify="center",
        )
        header_label.pack(side="left", expand=True, pady=18, padx=10)

        # Таблица
        table_frame = ctk.CTkFrame(win)
        table_frame.pack(fill="both", expand=True, padx=0, pady=10)

        from tkinter import ttk

        columns = ("Аудитория", "1 пара", "2 пара", "3 пара", "4 пара")

        tv = ttk.Treeview(table_frame, columns=columns, show="headings", height=24)

        style = ttk.Style()
        style.theme_use("clam")
        style.configure(
            "Treeview",
            font=("Arial", 13),
            rowheight=30,
            background="#212121",
            foreground="#ffffff",
            fieldbackground="#212121",
        )
        style.configure(
            "Treeview.Heading",
            font=("Arial", 12, "bold"),
            background="#1f538d",
            foreground="#ffffff",
        )
        style.map("Treeview", background=[("selected", "#1f538d")])

        for col in columns:
            tv.heading(col, text=col)
            tv.column(col, width=220, anchor="center")

        tv.pack(side="left", fill="both", expand=True)

        scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=tv.yview)
        scrollbar.pack(side="right", fill="y")
        tv.configure(yscrollcommand=scrollbar.set)

        # Заполнение таблицы занятости
        if doc.tables:
            table = doc.tables[0]
            for row in table.rows[1:]:
                cells = [cell.text.strip() for cell in row.cells]
                # Ожидаем 5 колонок: аудитория + 4 пары
                if len(cells) >= 5:
                    # Заменяем пустые ячейки на "—"
                    values = [
                        cells[0],
                        cells[1] if cells[1] else "—",
                        cells[2] if cells[2] else "—",
                        cells[3] if cells[3] else "—",
                        cells[4] if cells[4] else "—",
                    ]
                    tv.insert("", "end", values=values)

        bottom_frame = ctk.CTkFrame(win)
        bottom_frame.pack(pady=10, fill="x", padx=0)

        info = ctk.CTkLabel(
            bottom_frame,
            text="Занятость аудиторий (пары)",
            font=ctk.CTkFont(size=13),
            text_color="gray",
        )
        info.pack()

    def on_window_close(self, win):
        """Вызывается при закрытии окна"""
        if win == self.current_window:
            self.current_window = None
        win.destroy()


if __name__ == "__main__":
    app = ZamenaApp()
    app.mainloop()
