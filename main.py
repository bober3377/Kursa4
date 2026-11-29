import ctypes
import os
import random
import re
import tempfile
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk
from tkinter.scrolledtext import ScrolledText
from uuid import uuid4

from database import Database
from logic import (
    MAX_UPLOAD_SIZE,
    calculate_grade,
    check_question_answer,
    hash_password,
    shuffle_question,
    validate_practice_file,
    validate_question,
    verify_password,
)
from practice_variants import (
    PRACTICES_WITH_VARIANTS,
    build_practice_csv,
    build_practice_file,
    get_all_variant_summaries,
    get_variant_summary,
)


PALETTE = {
    "bg": "#f1f5f9",
    "card": "#ffffff",
    "border": "#dbe4ef",
    "navy": "#17365d",
    "sidebar": "#0f243a",
    "sidebar_hover": "#1a3858",
    "teal": "#087e8b",
    "teal_hover": "#066873",
    "teal_soft": "#e6f4f5",
    "text": "#1e293b",
    "muted": "#64748b",
    "success": "#15803d",
    "success_bg": "#dcfce7",
    "warning": "#b45309",
    "warning_bg": "#fef3c7",
    "danger": "#b91c1c",
    "danger_bg": "#fee2e2",
    "info": "#1d4ed8",
    "info_bg": "#dbeafe",
    "zebra": "#f8fafc",
}


def enable_dpi_awareness() -> None:
    if os.name != "nt":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass


class TextbookApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Электронный учебник по информационным технологиям")
        self.root.geometry("1240x800")
        self.root.minsize(960, 640)
        self.root.configure(bg=PALETTE["bg"])
        self.db = Database()
        self.student: dict | None = None
        self.lessons: list[dict] = []
        self.lesson_progress: dict[str, dict] = {}
        self.practice_statuses: dict[str, dict] = {}
        self._active_practice_filter = "all"
        self._active_results_filter = "all"

        self._configure_styles()

        try:
            self.db.initialize()
        except Exception as exc:
            messagebox.showerror(
                "Не удалось запустить приложение",
                f"{exc}\n\nПроверьте PostgreSQL и настройки в config.ini. "
                "Инструкция находится в README.md.",
                parent=root,
            )
            root.destroy()
            return

        self.show_login()

    def _configure_styles(self) -> None:
        style = ttk.Style()
        style.theme_use("clam")
        style.configure(".", font=("Segoe UI", 10), background=PALETTE["bg"], foreground=PALETTE["text"])
        style.configure("TFrame", background=PALETTE["bg"])
        style.configure("Card.TFrame", background=PALETTE["card"])
        style.configure("TLabel", background=PALETTE["bg"], foreground=PALETTE["text"])
        style.configure("Card.TLabel", background=PALETTE["card"], foreground=PALETTE["text"])
        style.configure("Muted.TLabel", background=PALETTE["bg"], foreground=PALETTE["muted"], font=("Segoe UI", 9))
        style.configure("CardMuted.TLabel", background=PALETTE["card"], foreground=PALETTE["muted"], font=("Segoe UI", 9))
        style.configure("Title.TLabel", background=PALETTE["card"], foreground=PALETTE["navy"], font=("Segoe UI", 21, "bold"))
        style.configure("Section.TLabel", background=PALETTE["bg"], foreground=PALETTE["navy"], font=("Segoe UI", 16, "bold"))
        style.configure("CardTitle.TLabel", background=PALETTE["card"], foreground=PALETTE["navy"], font=("Segoe UI", 12, "bold"))

        style.configure("Sidebar.TFrame", background=PALETTE["sidebar"])
        style.configure("SidebarBrand.TLabel", background=PALETTE["sidebar"], foreground="#ffffff", font=("Segoe UI", 13, "bold"))
        style.configure("SidebarCaption.TLabel", background=PALETTE["sidebar"], foreground="#8ea4be", font=("Segoe UI", 8, "bold"))
        style.configure("SidebarUser.TLabel", background=PALETTE["sidebar"], foreground="#e2e8f0", font=("Segoe UI", 9))

        style.configure(
            "TButton",
            padding=(12, 8),
            background="#e2eaf4",
            foreground=PALETTE["navy"],
            borderwidth=0,
            font=("Segoe UI", 9, "bold"),
        )
        style.map("TButton", background=[("active", "#cbd9e9")])

        style.configure(
            "Primary.TButton",
            padding=(14, 9),
            background=PALETTE["teal"],
            foreground="#ffffff",
            borderwidth=0,
            font=("Segoe UI", 10, "bold"),
        )
        style.map("Primary.TButton", background=[("active", PALETTE["teal_hover"])])

        style.configure(
            "Danger.TButton",
            padding=(12, 8),
            background="#fee2e2",
            foreground="#991b1b",
            borderwidth=0,
            font=("Segoe UI", 9, "bold"),
        )
        style.map("Danger.TButton", background=[("active", "#fecaca")])

        style.configure(
            "Pill.TButton",
            padding=(12, 6),
            background="#e2e8f0",
            foreground=PALETTE["text"],
            borderwidth=0,
            font=("Segoe UI", 9),
        )
        style.map("Pill.TButton", background=[("active", "#cbd5e1")])
        style.configure(
            "PillActive.TButton",
            padding=(12, 6),
            background=PALETTE["navy"],
            foreground="#ffffff",
            borderwidth=0,
            font=("Segoe UI", 9, "bold"),
        )
        style.map("PillActive.TButton", background=[("active", "#0f243a")])

        style.configure(
            "Nav.TButton",
            padding=(14, 11),
            background=PALETTE["sidebar"],
            foreground="#cbd5e1",
            borderwidth=0,
            anchor="w",
            font=("Segoe UI", 10),
        )
        style.map(
            "Nav.TButton",
            background=[("active", PALETTE["sidebar_hover"])],
            foreground=[("active", "#ffffff")],
        )
        style.configure(
            "NavActive.TButton",
            padding=(14, 11),
            background=PALETTE["teal"],
            foreground="#ffffff",
            borderwidth=0,
            anchor="w",
            font=("Segoe UI", 10, "bold"),
        )
        style.map("NavActive.TButton", background=[("active", PALETTE["teal_hover"])])

        style.configure("TEntry", padding=8, fieldbackground="#ffffff")
        style.configure("TCombobox", padding=6, fieldbackground="#ffffff")
        style.configure("Treeview", rowheight=34, background="#ffffff", fieldbackground="#ffffff", foreground=PALETTE["text"], borderwidth=0)
        style.configure("Treeview.Heading", background="#e7eef6", foreground=PALETTE["navy"], font=("Segoe UI", 9, "bold"), padding=(8, 9))
        style.map("Treeview", background=[("selected", "#d5efed")], foreground=[("selected", "#075b65")])

    def clear(self) -> None:
        for widget in self.root.winfo_children():
            widget.destroy()

    def create_card(
        self,
        parent: tk.Widget,
        padx: int = 20,
        pady: int = 18,
        accent_color: str | None = None,
    ) -> tk.Frame:
        outer = tk.Frame(
            parent,
            bg=PALETTE["card"],
            highlightthickness=1,
            highlightbackground=PALETTE["border"],
            bd=0,
        )
        if accent_color:
            stripe = tk.Frame(outer, bg=accent_color, width=4)
            stripe.pack(side="left", fill="y")
        inner = tk.Frame(outer, bg=PALETTE["card"], padx=padx, pady=pady)
        inner.pack(side="left", fill="both", expand=True)
        outer._inner = inner  # type: ignore[attr-defined]
        return outer

    @staticmethod
    def card_body(card: tk.Frame) -> tk.Frame:
        return getattr(card, "_inner", card)

    @staticmethod
    def make_badge(parent: tk.Widget, text: str, fg: str, bg: str) -> tk.Label:
        return tk.Label(
            parent,
            text=f"  {text}  ",
            fg=fg,
            bg=bg,
            font=("Segoe UI", 8, "bold"),
            pady=3,
        )

    @staticmethod
    def bind_mousewheel(canvas: tk.Canvas) -> None:
        def _on_mousewheel(event) -> None:
            if canvas.winfo_exists():
                canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        def _bind(_event) -> None:
            canvas.bind_all("<MouseWheel>", _on_mousewheel)

        def _unbind(_event) -> None:
            canvas.unbind_all("<MouseWheel>")

        canvas.bind("<Enter>", _bind)
        canvas.bind("<Leave>", _unbind)

    @staticmethod
    def configure_tree_tags(tree: ttk.Treeview) -> None:
        tree.tag_configure("even", background="#ffffff")
        tree.tag_configure("odd", background=PALETTE["zebra"])
        tree.tag_configure("pending", background="#fffbeb", foreground="#92400e")
        tree.tag_configure("grade_5", foreground="#15803d")
        tree.tag_configure("grade_2", foreground="#b91c1c")

    # ------------------------------------------------------------------
    # Авторизация и регистрация
    # ------------------------------------------------------------------

    def show_login(self) -> None:
        self.clear()
        wrapper = tk.Frame(self.root, bg=PALETTE["bg"])
        wrapper.pack(fill="both", expand=True)

        card = tk.Frame(
            wrapper,
            bg=PALETTE["card"],
            highlightthickness=1,
            highlightbackground=PALETTE["border"],
        )
        card.place(relx=0.5, rely=0.5, anchor="center", width=480)

        tk.Frame(card, bg=PALETTE["teal"], height=6).pack(fill="x")
        body = tk.Frame(card, bg=PALETTE["card"], padx=38, pady=32)
        body.pack(fill="both", expand=True)

        self.make_badge(
            body, "ИНФОРМАЦИОННЫЕ ТЕХНОЛОГИИ", PALETTE["teal"], PALETTE["teal_soft"]
        ).pack(anchor="w", pady=(0, 10))

        ttk.Label(body, text="Электронный учебник", style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            body,
            text="Лекции, автоматические тесты и индивидуальные практические задания",
            style="CardMuted.TLabel",
            wraplength=400,
        ).pack(anchor="w", pady=(4, 22))

        error_label = tk.Label(
            body,
            text="",
            bg=PALETTE["card"],
            fg=PALETTE["danger"],
            font=("Segoe UI", 9),
            wraplength=400,
            justify="left",
        )

        ttk.Label(body, text="Логин", style="Card.TLabel", font=("Segoe UI", 9, "bold")).pack(anchor="w")
        username = ttk.Entry(body)
        username.pack(fill="x", pady=(4, 14))

        ttk.Label(body, text="Пароль", style="Card.TLabel", font=("Segoe UI", 9, "bold")).pack(anchor="w")
        password_row = tk.Frame(body, bg=PALETTE["card"])
        password_row.pack(fill="x", pady=(4, 6))
        password = ttk.Entry(password_row, show="•")
        password.pack(side="left", fill="x", expand=True)

        show_var = tk.BooleanVar(value=False)

        def toggle_password() -> None:
            password.configure(show="" if show_var.get() else "•")

        ttk.Checkbutton(
            body,
            text="Показать пароль",
            variable=show_var,
            command=toggle_password,
        ).pack(anchor="w", pady=(2, 10))

        error_label.pack(anchor="w", pady=(0, 8))

        def submit_login(_event=None) -> None:
            self.login(username.get(), password.get(), error_label)

        ttk.Button(
            body, text="Войти в систему", style="Primary.TButton", command=submit_login
        ).pack(fill="x", pady=(6, 8))
        ttk.Button(
            body, text="Регистрация нового студента", command=self.show_registration
        ).pack(fill="x")

        username.bind("<Return>", lambda _e: password.focus_set())
        password.bind("<Return>", submit_login)
        username.focus_set()

    def show_registration(self) -> None:
        self.clear()
        wrapper = tk.Frame(self.root, bg=PALETTE["bg"])
        wrapper.pack(fill="both", expand=True)

        card = tk.Frame(
            wrapper,
            bg=PALETTE["card"],
            highlightthickness=1,
            highlightbackground=PALETTE["border"],
        )
        card.place(relx=0.5, rely=0.5, anchor="center", width=500)

        tk.Frame(card, bg=PALETTE["navy"], height=6).pack(fill="x")
        body = tk.Frame(card, bg=PALETTE["card"], padx=38, pady=28)
        body.pack(fill="both", expand=True)

        ttk.Label(body, text="Регистрация студента", style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            body,
            text="После создания аккаунта откроется личный кабинет с заданиями и тестами.",
            style="CardMuted.TLabel",
            wraplength=420,
        ).pack(anchor="w", pady=(4, 18))

        fields = [
            ("ФИО полностью", "name"),
            ("Учебная группа", "group"),
            ("Логин (без пробелов, от 3 символов)", "username"),
            ("Пароль (не менее 8 символов)", "password"),
        ]
        entries: dict[str, ttk.Entry] = {}
        for label, key in fields:
            ttk.Label(body, text=label, style="Card.TLabel", font=("Segoe UI", 9, "bold")).pack(anchor="w")
            entry = ttk.Entry(body, show="•" if key == "password" else "")
            entry.pack(fill="x", pady=(4, 11))
            entries[key] = entry

        def submit_reg(_event=None) -> None:
            self.register(
                entries["name"].get(),
                entries["group"].get(),
                entries["username"].get(),
                entries["password"].get(),
            )

        ttk.Button(
            body, text="Создать аккаунт", style="Primary.TButton", command=submit_reg
        ).pack(fill="x", pady=(10, 8))
        ttk.Button(body, text="Назад ко входу", command=self.show_login).pack(fill="x")
        entries["password"].bind("<Return>", submit_reg)
        entries["name"].focus_set()

    def register(self, full_name: str, student_group: str, username: str, password: str) -> None:
        full_name, student_group, username = (
            full_name.strip(), student_group.strip(), username.strip()
        )
        if not all((full_name, student_group, username, password)):
            messagebox.showwarning("Проверьте данные", "Заполните все поля.", parent=self.root)
            return
        if len(username) < 3 or any(character.isspace() for character in username):
            messagebox.showwarning(
                "Проверьте данные", "Логин должен быть не короче 3 символов и без пробелов.",
                parent=self.root,
            )
            return
        if len(password) < 8:
            messagebox.showwarning("Проверьте данные", "Пароль должен содержать не менее 8 символов.", parent=self.root)
            return

        try:
            self.student = self.db.register(
                full_name, student_group, username, hash_password(password)
            )
        except Exception as exc:
            if getattr(exc, "sqlstate", None) == "23505":
                messagebox.showerror("Регистрация", "Такой логин уже занят.", parent=self.root)
            else:
                messagebox.showerror("Ошибка регистрации", str(exc), parent=self.root)
            return
        self.show_dashboard()

    def login(self, username: str, password: str, error_label: tk.Label | None = None) -> None:
        cleaned = username.strip()
        if not cleaned or not password:
            msg = "Введите логин и пароль."
            if error_label is not None:
                error_label.configure(text=msg)
            else:
                messagebox.showwarning("Вход", msg, parent=self.root)
            return
        try:
            student = self.db.authenticate(cleaned)
        except Exception as exc:
            messagebox.showerror("Ошибка входа", str(exc), parent=self.root)
            return
        if not student or not verify_password(password, student["password_hash"]):
            msg = "Неверный логин или пароль."
            if error_label is not None:
                error_label.configure(text=msg)
            else:
                messagebox.showerror("Ошибка входа", msg, parent=self.root)
            return
        self.student = student
        if student["role"] == "admin":
            self.show_admin_dashboard()
            return
        self.show_dashboard()

    # ------------------------------------------------------------------
    # Оболочка личного кабинета студента
    # ------------------------------------------------------------------

    def _reload_student_state(self) -> None:
        if self.student is None:
            return
        self.lessons = self.db.get_lessons()
        self.lesson_progress = self.db.get_student_lesson_progress(self.student["id"])
        self.practice_statuses = self.db.get_student_practice_statuses(self.student["id"])

    def show_dashboard(self) -> None:
        if self.student is None:
            self.show_login()
            return
        self.clear()
        try:
            self._reload_student_state()
        except Exception as exc:
            messagebox.showerror("Ошибка загрузки данных", str(exc), parent=self.root)

        shell = tk.Frame(self.root, bg=PALETTE["bg"])
        shell.pack(fill="both", expand=True)

        sidebar = ttk.Frame(shell, style="Sidebar.TFrame", width=250, padding=(16, 22))
        sidebar.pack(side="left", fill="y")
        sidebar.pack_propagate(False)

        ttk.Label(sidebar, text="ЭЛЕКТРОННЫЙ\nУЧЕБНИК", style="SidebarBrand.TLabel").pack(
            anchor="w", padx=10, pady=(0, 4)
        )
        ttk.Label(sidebar, text="Информационные технологии", style="SidebarCaption.TLabel").pack(
            anchor="w", padx=10, pady=(0, 22)
        )

        ttk.Label(sidebar, text="НАВИГАЦИЯ", style="SidebarCaption.TLabel").pack(
            anchor="w", padx=10, pady=(0, 8)
        )

        self.nav_buttons: dict[str, ttk.Button] = {}
        navigation = [
            ("overview", "Главная · Обзор"),
            ("materials", "Учебные материалы"),
            ("test", "Проверка знаний"),
            ("practice", "Практические работы"),
            ("results", "Мои результаты"),
        ]
        for page, label in navigation:
            button = ttk.Button(
                sidebar,
                text=label,
                style="Nav.TButton",
                command=lambda selected=page: self.switch_student_page(selected),
            )
            button.pack(fill="x", pady=3)
            self.nav_buttons[page] = button

        ttk.Frame(sidebar, style="Sidebar.TFrame").pack(fill="both", expand=True)
        ttk.Separator(sidebar).pack(fill="x", padx=6, pady=(12, 12))
        ttk.Label(sidebar, text="СТУДЕНТ", style="SidebarCaption.TLabel").pack(anchor="w", padx=10)
        ttk.Label(
            sidebar,
            text=f"{self.student['full_name']}\nГруппа: {self.student['student_group']}",
            style="SidebarUser.TLabel",
            justify="left",
            wraplength=205,
        ).pack(anchor="w", padx=10, pady=(4, 12))
        ttk.Button(sidebar, text="Выйти из аккаунта", command=self.logout).pack(fill="x", padx=4)

        self.content_area = ttk.Frame(shell, padding=(26, 22))
        self.content_area.pack(side="left", fill="both", expand=True)
        self.switch_student_page("overview")

    def switch_student_page(self, page: str, **kwargs) -> None:
        if not hasattr(self, "content_area"):
            return
        for widget in self.content_area.winfo_children():
            widget.destroy()
        for key, button in self.nav_buttons.items():
            button.configure(style="NavActive.TButton" if key == page else "Nav.TButton")
        builders = {
            "overview": self.build_overview_tab,
            "materials": self.build_lessons_tab,
            "test": self.build_test_tab,
            "practice": self.build_practice_tab,
            "results": self.build_results_tab,
        }
        builders[page](**kwargs)

    # ------------------------------------------------------------------
    # 01. Главная / Обзор студента
    # ------------------------------------------------------------------

    def build_overview_tab(self) -> None:
        try:
            self._reload_student_state()
            results = self.db.get_results(self.student["id"])
            tasks = self.db.get_practice_tasks()
        except Exception as exc:
            messagebox.showerror("Ошибка загрузки обзора", str(exc), parent=self.root)
            return

        hero = self.create_card(self.content_area, padx=24, pady=20, accent_color=PALETTE["teal"])
        hero.pack(fill="x", pady=(0, 18))
        hb = self.card_body(hero)
        ttk.Label(
            hb,
            text=f"Добро пожаловать, {self.student['full_name']}!",
            style="Title.TLabel",
            font=("Segoe UI", 18, "bold"),
        ).pack(anchor="w")
        ttk.Label(
            hb,
            text=f"Группа {self.student['student_group']} · Изучайте теорию, проходите тесты с мгновенной проверкой и выполняйте индивидуальные варианты Word и Excel.",
            style="CardMuted.TLabel",
            wraplength=860,
        ).pack(anchor="w", pady=(6, 0))

        test_results = [r for r in results if r["result_type"] == "Тест"]
        avg_grade = (
            f"{sum(r['grade'] for r in test_results) / len(test_results):.1f}"
            if test_results
            else "—"
        )
        passed_lessons = len(self.lesson_progress)
        total_lessons = len(self.lessons)
        submitted_practices = len(self.practice_statuses)
        graded_practices = sum(1 for s in self.practice_statuses.values() if s["grade"] is not None)

        kpi_row = tk.Frame(self.content_area, bg=PALETTE["bg"])
        kpi_row.pack(fill="x", pady=(0, 18))
        kpis = [
            ("Тесты по темам", f"{passed_lessons} / {total_lessons}", "тем пройдено", PALETTE["navy"]),
            ("Средний балл (тесты)", avg_grade, f"всего попыток: {len(test_results)}", PALETTE["teal"]),
            ("Практические работы", f"{submitted_practices} / {len(tasks)}", "загружено в систему", PALETTE["info"]),
            ("Проверено работ", str(graded_practices), "оценено преподавателем", PALETTE["success"]),
        ]
        for idx, (label, value, caption, color) in enumerate(kpis):
            kpi = self.create_card(kpi_row, padx=18, pady=14, accent_color=color)
            kpi.pack(side="left", fill="both", expand=True, padx=(0 if idx == 0 else 10, 0))
            kb = self.card_body(kpi)
            ttk.Label(kb, text=label, style="CardMuted.TLabel", font=("Segoe UI", 9, "bold")).pack(anchor="w")
            tk.Label(kb, text=value, bg=PALETTE["card"], fg=color, font=("Segoe UI", 22, "bold")).pack(anchor="w", pady=(4, 2))
            ttk.Label(kb, text=caption, style="CardMuted.TLabel").pack(anchor="w")

        actions_row = tk.Frame(self.content_area, bg=PALETTE["bg"])
        actions_row.pack(fill="x", pady=(0, 18))
        quick_items = [
            ("Читать лекции", "Теория и термины по 4 разделам курса", "Открыть материалы", "materials"),
            ("Пройти тестирование", "Автоматическая проверка и разбор ошибок", "К тестам", "test"),
            ("Практические задания", "30 индивидуальных вариантов Word и Excel", "К практикам", "practice"),
        ]
        for idx, (title, desc, btn_text, target) in enumerate(quick_items):
            qcard = self.create_card(actions_row, padx=18, pady=16)
            qcard.pack(side="left", fill="both", expand=True, padx=(0 if idx == 0 else 10, 0))
            qb = self.card_body(qcard)
            ttk.Label(qb, text=title, style="CardTitle.TLabel").pack(anchor="w")
            ttk.Label(qb, text=desc, style="CardMuted.TLabel", wraplength=240).pack(anchor="w", pady=(4, 12))
            ttk.Button(
                qb,
                text=btn_text,
                style="Primary.TButton" if idx == 2 else "TButton",
                command=lambda p=target: self.switch_student_page(p),
            ).pack(anchor="w")

        recent_card = self.create_card(self.content_area, padx=18, pady=16)
        recent_card.pack(fill="both", expand=True)
        rb = self.card_body(recent_card)
        ttk.Label(rb, text="Последние результаты", style="CardTitle.TLabel").pack(anchor="w", pady=(0, 10))
        columns = ("type", "title", "grade", "percentage", "created")
        tree = ttk.Treeview(rb, columns=columns, show="headings", height=6)
        for col, title, width in (
            ("type", "Вид", 110),
            ("title", "Раздел / задание", 380),
            ("grade", "Оценка", 140),
            ("percentage", "Результат", 110),
            ("created", "Дата", 160),
        ):
            tree.heading(col, text=title)
            tree.column(col, width=width, anchor="w")
        self.configure_tree_tags(tree)
        for idx, item in enumerate(results[:8]):
            grade_str = str(item["grade"]) if item["grade"] is not None else "На проверке"
            pct_str = f"{item['percentage']}%" if item["percentage"] is not None else "—"
            created = item["created_at"].astimezone().strftime("%d.%m.%Y %H:%M")
            tag = "even" if idx % 2 == 0 else "odd"
            tree.insert("", "end", values=(item["result_type"], item["title"], grade_str, pct_str, created), tags=(tag,))
        tree.pack(fill="both", expand=True)

    # ------------------------------------------------------------------
    # 02. Учебные материалы
    # ------------------------------------------------------------------

    def build_lessons_tab(self, selected_slug: str | None = None) -> None:
        try:
            self._reload_student_state()
        except Exception as exc:
            messagebox.showerror("Ошибка загрузки материалов", str(exc), parent=self.root)
            return

        ttk.Label(self.content_area, text="Учебные материалы", style="Section.TLabel").pack(anchor="w")
        ttk.Label(
            self.content_area,
            text="Выберите тему слева, изучите конспект и перейдите к проверке знаний.",
            style="Muted.TLabel",
        ).pack(anchor="w", pady=(3, 14))

        workspace = tk.Frame(self.content_area, bg=PALETTE["bg"])
        workspace.pack(fill="both", expand=True)

        catalog = self.create_card(workspace, padx=14, pady=14)
        catalog.pack(side="left", fill="y", padx=(0, 16))
        cb = self.card_body(catalog)

        ttk.Label(cb, text="РАЗДЕЛЫ КУРСА", style="CardMuted.TLabel", font=("Segoe UI", 9, "bold")).pack(anchor="w")
        search_var = tk.StringVar()
        search_entry = ttk.Entry(cb, textvariable=search_var, width=30)
        search_entry.pack(fill="x", pady=(8, 10))

        list_wrap = tk.Frame(cb, bg=PALETTE["card"])
        list_wrap.pack(fill="both", expand=True)
        lesson_scroll = ttk.Scrollbar(list_wrap, orient="vertical")
        lesson_scroll.pack(side="right", fill="y")
        self.lesson_list = tk.Listbox(
            list_wrap,
            width=32,
            height=18,
            exportselection=False,
            activestyle="none",
            relief="flat",
            bd=0,
            bg="#f8fafc",
            fg=PALETTE["text"],
            selectbackground=PALETTE["teal_soft"],
            selectforeground="#075b65",
            highlightthickness=1,
            highlightbackground=PALETTE["border"],
            font=("Segoe UI", 10),
            selectmode="browse",
            yscrollcommand=lesson_scroll.set,
        )
        self.lesson_list.pack(side="left", fill="both", expand=True)
        lesson_scroll.configure(command=self.lesson_list.yview)

        self._filtered_lessons: list[dict] = []

        def populate_lesson_list(_event=None) -> None:
            query = search_var.get().strip().casefold()
            self._filtered_lessons = [
                lesson
                for lesson in self.lessons
                if not query or query in lesson["title"].casefold() or query in lesson["body"].casefold()
            ]
            self.lesson_list.delete(0, "end")
            for idx, lesson in enumerate(self._filtered_lessons, start=1):
                prog = self.lesson_progress.get(lesson["slug"])
                mark = f"  [★ {prog['grade']}]" if prog else ""
                self.lesson_list.insert("end", f" {idx:02d}. {lesson['title']}{mark}")
            if self._filtered_lessons:
                target_idx = 0
                if selected_slug:
                    for i, l in enumerate(self._filtered_lessons):
                        if l["slug"] == selected_slug:
                            target_idx = i
                            break
                self.lesson_list.selection_set(target_idx)
                self.show_lesson()

        search_entry.bind("<KeyRelease>", populate_lesson_list)
        self.lesson_list.bind("<<ListboxSelect>>", self.show_lesson)

        reader = self.create_card(workspace, padx=24, pady=20)
        reader.pack(side="left", fill="both", expand=True)
        rb = self.card_body(reader)

        top_meta = tk.Frame(rb, bg=PALETTE["card"])
        top_meta.pack(fill="x", pady=(0, 6))
        self.make_badge(top_meta, "КОНСПЕКТ ЛЕКЦИИ", PALETTE["teal"], PALETTE["teal_soft"]).pack(side="left")
        self.lesson_status_badge = self.make_badge(top_meta, "Тест ещё не пройден", PALETTE["muted"], "#f1f5f9")
        self.lesson_status_badge.pack(side="right")

        self.lesson_title = ttk.Label(
            rb,
            text="Выберите учебный раздел",
            style="Card.TLabel",
            foreground=PALETTE["navy"],
            font=("Segoe UI", 18, "bold"),
            wraplength=680,
        )
        self.lesson_title.pack(anchor="w", pady=(4, 12))
        ttk.Separator(rb).pack(fill="x", pady=(0, 12))

        text_frame = tk.Frame(rb, bg=PALETTE["card"])
        text_frame.pack(fill="both", expand=True)
        text_scroll = ttk.Scrollbar(text_frame, orient="vertical")
        text_scroll.pack(side="right", fill="y")
        self.lesson_body = tk.Text(
            text_frame,
            wrap="word",
            font=("Segoe UI", 11),
            padx=6,
            pady=4,
            bd=0,
            relief="flat",
            bg=PALETTE["card"],
            fg="#334155",
            selectbackground=PALETTE["teal_soft"],
            highlightthickness=0,
            spacing1=4,
            spacing2=3,
            spacing3=10,
            yscrollcommand=text_scroll.set,
        )
        self.lesson_body.tag_configure("terms", background="#f8fafc", foreground="#1e293b", lmargin1=10, lmargin2=10, rmargin=10, font=("Segoe UI", 10))
        self.lesson_body.tag_configure("terms_label", foreground=PALETTE["navy"], font=("Segoe UI", 10, "bold"))
        self.lesson_body.tag_configure("practice", background=PALETTE["teal_soft"], foreground="#0f4c55", lmargin1=10, lmargin2=10, rmargin=10, font=("Segoe UI", 10))
        self.lesson_body.tag_configure("practice_label", foreground=PALETTE["teal"], font=("Segoe UI", 10, "bold"))

        self.lesson_body.pack(side="left", fill="both", expand=True)
        text_scroll.configure(command=self.lesson_body.yview)
        self.lesson_body.configure(state="disabled")

        footer = tk.Frame(rb, bg=PALETTE["card"])
        footer.pack(fill="x", pady=(14, 0))

        def step_lesson(delta: int) -> None:
            sel = self.lesson_list.curselection()
            if not sel or not self._filtered_lessons:
                return
            nxt = max(0, min(len(self._filtered_lessons) - 1, sel[0] + delta))
            self.lesson_list.selection_clear(0, "end")
            self.lesson_list.selection_set(nxt)
            self.lesson_list.see(nxt)
            self.show_lesson()

        ttk.Button(footer, text="← Предыдущая", command=lambda: step_lesson(-1)).pack(side="left")
        ttk.Button(footer, text="Следующая →", command=lambda: step_lesson(1)).pack(side="left", padx=(8, 0))
        ttk.Button(
            footer,
            text="Пройти тест по этой теме →",
            style="Primary.TButton",
            command=self._go_to_selected_lesson_test,
        ).pack(side="right")

        populate_lesson_list()
        if not self.lessons:
            self.lesson_body.configure(state="normal")
            self.lesson_body.insert("1.0", "Учебные материалы пока не добавлены.")
            self.lesson_body.configure(state="disabled")

    def _go_to_selected_lesson_test(self) -> None:
        sel = self.lesson_list.curselection()
        slug = self._filtered_lessons[sel[0]]["slug"] if sel and self._filtered_lessons else None
        self.switch_student_page("test", selected_slug=slug)

    def show_lesson(self, _event=None) -> None:
        selection = self.lesson_list.curselection()
        if not selection or selection[0] >= len(self._filtered_lessons):
            return
        lesson = self._filtered_lessons[selection[0]]
        self.lesson_title.configure(text=lesson["title"])

        prog = self.lesson_progress.get(lesson["slug"])
        if prog:
            self.lesson_status_badge.configure(
                text=f"  Лучший тест: {prog['percentage']}% (оценка {prog['grade']})  ",
                fg=PALETTE["success"],
                bg=PALETTE["success_bg"],
            )
        else:
            self.lesson_status_badge.configure(
                text="  Тест ещё не пройден  ",
                fg=PALETTE["muted"],
                bg="#f1f5f9",
            )

        self.lesson_body.configure(state="normal")
        self.lesson_body.delete("1.0", "end")
        for paragraph in lesson["body"].split("\n\n"):
            p = paragraph.strip()
            if not p:
                continue
            if p.startswith("Термины:"):
                self.lesson_body.insert("end", "Термины:\n", ("terms", "terms_label"))
                self.lesson_body.insert("end", p.removeprefix("Термины:").strip() + "\n\n", ("terms",))
            elif p.startswith("На практике:"):
                self.lesson_body.insert("end", "На практике:\n", ("practice", "practice_label"))
                self.lesson_body.insert("end", p.removeprefix("На практике:").strip() + "\n\n", ("practice",))
            else:
                self.lesson_body.insert("end", p + "\n\n")
        self.lesson_body.configure(state="disabled")

    # ------------------------------------------------------------------
    # 03. Проверка знаний (Тестирование)
    # ------------------------------------------------------------------

    def build_test_tab(self, selected_slug: str | None = None) -> None:
        if not self.lessons:
            self._reload_student_state()
        ttk.Label(self.content_area, text="Проверка знаний", style="Section.TLabel").pack(anchor="w")
        ttk.Label(
            self.content_area,
            text="Ответьте на все вопросы раздела и получите автоматическую оценку и разбор.",
            style="Muted.TLabel",
        ).pack(anchor="w", pady=(3, 14))

        selector_card = self.create_card(self.content_area, padx=16, pady=12)
        selector_card.pack(fill="x", pady=(0, 14))
        sb = self.card_body(selector_card)

        ttk.Label(sb, text="Раздел курса:", style="Card.TLabel", font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 10))
        self.test_lesson = tk.StringVar()
        self.test_selector = ttk.Combobox(
            sb,
            textvariable=self.test_lesson,
            values=[lesson["title"] for lesson in self.lessons],
            state="readonly",
            width=44,
        )
        self.test_selector.pack(side="left")
        if self.lessons:
            target_idx = 0
            if selected_slug:
                for i, l in enumerate(self.lessons):
                    if l["slug"] == selected_slug:
                        target_idx = i
                        break
            self.test_selector.current(target_idx)
        self.test_selector.bind("<<ComboboxSelected>>", lambda _e: self.load_test())

        ttk.Button(
            sb, text="Перемешать заново", command=self.load_test
        ).pack(side="left", padx=12)

        self.test_progress_label = ttk.Label(sb, text="", style="CardMuted.TLabel", font=("Segoe UI", 9, "bold"))
        self.test_progress_label.pack(side="right")

        self.test_content = tk.Frame(self.content_area, bg=PALETTE["bg"])
        self.test_content.pack(fill="both", expand=True)
        self.question_vars: list[tuple[object, dict, tk.Frame, tk.Label]] = []
        self.load_test()

    def _update_test_progress(self) -> None:
        if not hasattr(self, "test_progress_label") or not self.test_progress_label.winfo_exists():
            return
        total = len(self.question_vars)
        if total == 0:
            self.test_progress_label.configure(text="")
            return
        answered = sum(
            1
            for answer, question, _card, _badge in self.question_vars
            if (
                answer.get() >= 0
                if question["question_type"] == "single"
                else any(v.get() for v in answer)
                if question["question_type"] == "multiple"
                else bool(answer.get().strip())
            )
        )
        self.test_progress_label.configure(text=f"Отвечено: {answered} из {total}")

    def load_test(self) -> None:
        for widget in self.test_content.winfo_children():
            widget.destroy()
        self.question_vars.clear()
        lesson_index = self.test_selector.current()
        if lesson_index < 0:
            ttk.Label(self.test_content, text="Тесты пока не добавлены.").pack(anchor="w")
            self._update_test_progress()
            return
        lesson = self.lessons[lesson_index]
        try:
            questions = self.db.get_questions(lesson["slug"])
        except Exception as exc:
            messagebox.showerror("Ошибка загрузки теста", str(exc), parent=self.root)
            return
        if not questions:
            ttk.Label(
                self.test_content,
                text="Для этого раздела пока нет вопросов.",
                style="Muted.TLabel",
            ).pack(anchor="w", padx=8, pady=12)
            self._update_test_progress()
            return

        random.shuffle(questions)
        questions = [shuffle_question(question) for question in questions]

        canvas = tk.Canvas(
            self.test_content, background=PALETTE["bg"], highlightthickness=0, borderwidth=0
        )
        question_scroll = ttk.Scrollbar(self.test_content, orient="vertical", command=canvas.yview)
        question_list = tk.Frame(canvas, bg=PALETTE["bg"])
        window_id = canvas.create_window((0, 0), window=question_list, anchor="nw")

        question_list.bind("<Configure>", lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(window_id, width=e.width))
        canvas.configure(yscrollcommand=question_scroll.set)
        self.bind_mousewheel(canvas)
        canvas.pack(side="left", fill="both", expand=True)
        question_scroll.pack(side="right", fill="y")

        self.test_result_banner = tk.Frame(question_list, bg=PALETTE["bg"])
        self.test_result_banner.pack(fill="x")

        type_labels = {
            "single": ("Один ответ", PALETTE["info"], PALETTE["info_bg"]),
            "multiple": ("Несколько ответов", PALETTE["teal"], PALETTE["teal_soft"]),
            "text": ("Текстовый ввод", PALETTE["warning"], PALETTE["warning_bg"]),
        }

        for index, question in enumerate(questions, start=1):
            qcard = self.create_card(question_list, padx=20, pady=16)
            qcard.pack(fill="x", anchor="n", pady=(0, 12), padx=(0, 8))
            qb = self.card_body(qcard)

            header_row = tk.Frame(qb, bg=PALETTE["card"])
            header_row.pack(fill="x", pady=(0, 8))
            t_label, t_fg, t_bg = type_labels.get(
                question["question_type"], ("Вопрос", PALETTE["navy"], "#e2e8f0")
            )
            tk.Label(
                header_row,
                text=f"Вопрос {index} из {len(questions)}",
                bg=PALETTE["card"],
                fg=PALETTE["muted"],
                font=("Segoe UI", 9, "bold"),
            ).pack(side="left")
            self.make_badge(header_row, t_label, t_fg, t_bg).pack(side="left", padx=(10, 0))
            feedback_badge = tk.Label(header_row, text="", bg=PALETTE["card"], font=("Segoe UI", 9, "bold"))
            feedback_badge.pack(side="right")

            ttk.Label(
                qb,
                text=question["prompt"],
                style="Card.TLabel",
                font=("Segoe UI", 11, "bold"),
                wraplength=760,
                justify="left",
            ).pack(anchor="w", pady=(0, 10))

            if question["question_type"] == "single":
                answer = tk.IntVar(value=-1)
                for option_index, option in enumerate(question["options"]):
                    rb = ttk.Radiobutton(
                        qb,
                        text=option,
                        variable=answer,
                        value=option_index,
                        command=self._update_test_progress,
                    )
                    rb.pack(anchor="w", pady=3)
            elif question["question_type"] == "multiple":
                answer = [tk.BooleanVar(value=False) for _ in question["options"]]
                for option_index, option in enumerate(question["options"]):
                    cb = ttk.Checkbutton(
                        qb,
                        text=option,
                        variable=answer[option_index],
                        command=self._update_test_progress,
                    )
                    cb.pack(anchor="w", pady=3)
            else:
                answer = ttk.Entry(qb, width=64)
                answer.pack(fill="x", pady=(4, 2))
                answer.bind("<KeyRelease>", lambda _e: self._update_test_progress())

            self.question_vars.append((answer, question, qcard, feedback_badge))

        btn_bar = tk.Frame(question_list, bg=PALETTE["bg"])
        btn_bar.pack(fill="x", pady=(4, 16), padx=(0, 8))
        self.submit_test_btn = ttk.Button(
            btn_bar,
            text="Завершить тест и проверить",
            style="Primary.TButton",
            command=self.submit_test,
        )
        self.submit_test_btn.pack(side="right")
        self._update_test_progress()

    def submit_test(self) -> None:
        if not self.question_vars:
            return
        if any(
            (
                answer.get() < 0
                if question["question_type"] == "single"
                else not any(variable.get() for variable in answer)
                if question["question_type"] == "multiple"
                else not answer.get().strip()
            )
            for answer, question, _card, _badge in self.question_vars
        ):
            messagebox.showwarning("Тест", "Ответьте на все вопросы перед завершением.", parent=self.root)
            return

        correct = 0
        for answer, question, qcard, feedback_badge in self.question_vars:
            given = (
                answer.get()
                if question["question_type"] == "single"
                else {index for index, var in enumerate(answer) if var.get()}
                if question["question_type"] == "multiple"
                else answer.get()
            )
            is_ok = check_question_answer(question, given)
            if is_ok:
                correct += 1
                qcard.configure(highlightbackground=PALETTE["success"], highlightthickness=2)
                feedback_badge.configure(text="✓ Верно", fg=PALETTE["success"], bg=PALETTE["success_bg"])
            else:
                qcard.configure(highlightbackground=PALETTE["danger"], highlightthickness=2)
                feedback_badge.configure(text="✗ Ошибка", fg=PALETTE["danger"], bg=PALETTE["danger_bg"])

        total = len(self.question_vars)
        percentage, grade = calculate_grade(correct, total)
        lesson = self.lessons[self.test_selector.current()]
        try:
            self.db.save_attempt(
                self.student["id"], lesson["slug"], correct, total, percentage, grade
            )
            self._reload_student_state()
        except Exception as exc:
            messagebox.showerror("Не удалось сохранить результат", str(exc), parent=self.root)
            return

        for w in self.test_result_banner.winfo_children():
            w.destroy()
        accent = PALETTE["success"] if grade >= 4 else (PALETTE["warning"] if grade == 3 else PALETTE["danger"])
        summary_card = self.create_card(self.test_result_banner, padx=20, pady=14, accent_color=accent)
        summary_card.pack(fill="x", pady=(0, 12), padx=(0, 8))
        sb = self.card_body(summary_card)
        tk.Label(
            sb,
            text=f"Результат: {correct} из {total} ({percentage}%) · Оценка: {grade}",
            bg=PALETTE["card"],
            fg=accent,
            font=("Segoe UI", 13, "bold"),
        ).pack(side="left")
        ttk.Button(sb, text="Пройти ещё раз", command=self.load_test).pack(side="right")

        messagebox.showinfo(
            "Результат теста",
            f"Правильных ответов: {correct} из {total}\n"
            f"Результат: {percentage}%\nОценка: {grade}",
            parent=self.root,
        )
        self.refresh_results()

    # ------------------------------------------------------------------
    # 04. Практические работы
    # ------------------------------------------------------------------

    def build_practice_tab(self) -> None:
        ttk.Label(self.content_area, text="Практические работы", style="Section.TLabel").pack(anchor="w")
        ttk.Label(
            self.content_area,
            text="Выберите индивидуальный вариант (1–30), скачайте шаблон Word/Excel, выполните задание и загрузите работу на проверку.",
            style="Muted.TLabel",
            wraplength=880,
        ).pack(anchor="w", pady=(3, 12))

        try:
            self._reload_student_state()
            tasks = self.db.get_practice_tasks()
        except Exception as exc:
            messagebox.showerror("Ошибка загрузки заданий", str(exc), parent=self.root)
            return
        if not tasks:
            ttk.Label(self.content_area, text="Практические задания пока не добавлены.").pack(anchor="w")
            return

        filter_bar = tk.Frame(self.content_area, bg=PALETTE["bg"])
        filter_bar.pack(fill="x", pady=(0, 12))
        filter_buttons: dict[str, ttk.Button] = {}

        list_frame = tk.Frame(self.content_area, bg=PALETTE["bg"])
        list_frame.pack(fill="both", expand=True)
        canvas = tk.Canvas(list_frame, background=PALETTE["bg"], highlightthickness=0, borderwidth=0)
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=canvas.yview)
        cards = tk.Frame(canvas, bg=PALETTE["bg"])
        window_id = canvas.create_window((0, 0), window=cards, anchor="nw")
        cards.bind("<Configure>", lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(window_id, width=e.width))
        canvas.configure(yscrollcommand=scrollbar.set)
        self.bind_mousewheel(canvas)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        def render_cards(mode: str) -> None:
            self._active_practice_filter = mode
            for key, btn in filter_buttons.items():
                btn.configure(style="PillActive.TButton" if key == mode else "Pill.TButton")
            for w in cards.winfo_children():
                w.destroy()

            for task in tasks:
                exts = [e.lower() for e in task["extensions"]]
                if mode == "word" and "docx" not in exts:
                    continue
                if mode == "excel" and "xlsx" not in exts:
                    continue

                practice_number = int(task["slug"].removeprefix("practice-"))
                is_word = "docx" in exts
                accent = PALETTE["info"] if is_word else PALETTE["success"]

                card = self.create_card(cards, padx=20, pady=16, accent_color=accent)
                card.pack(fill="x", pady=(0, 12), padx=(0, 8))
                cb = self.card_body(card)

                top_row = tk.Frame(cb, bg=PALETTE["card"])
                top_row.pack(fill="x", pady=(0, 6))
                ttk.Label(top_row, text=task["title"], style="CardTitle.TLabel").pack(side="left")

                sub = self.practice_statuses.get(task["slug"])
                if sub is None:
                    self.make_badge(top_row, "Не отправлено", PALETTE["muted"], "#f1f5f9").pack(side="right")
                elif sub["grade"] is not None:
                    self.make_badge(
                        top_row, f"Оценка: {sub['grade']}", PALETTE["success"], PALETTE["success_bg"]
                    ).pack(side="right")
                else:
                    self.make_badge(
                        top_row, "Ожидает проверки", PALETTE["warning"], PALETTE["warning_bg"]
                    ).pack(side="right")

                self.make_badge(
                    top_row,
                    "WORD .DOCX" if is_word else "EXCEL .XLSX",
                    PALETTE["info"] if is_word else PALETTE["success"],
                    PALETTE["info_bg"] if is_word else PALETTE["success_bg"],
                ).pack(side="right", padx=(0, 8))

                ttk.Label(
                    cb,
                    text=task["instructions"],
                    wraplength=800,
                    justify="left",
                    style="Card.TLabel",
                ).pack(anchor="w", pady=(0, 10))

                actions = tk.Frame(cb, bg=PALETTE["card"])
                actions.pack(fill="x")

                if practice_number in PRACTICES_WITH_VARIANTS:
                    assigned_variant = None
                    try:
                        variant_options = self.db.get_practice_variant_options(
                            self.student["id"], task["slug"]
                        )
                        assigned_variant = variant_options["current"]
                    except Exception as exc:
                        messagebox.showerror("Не удалось загрузить вариант", str(exc), parent=self.root)

                    summary_label = tk.Label(
                        cb,
                        bg="#f8fafc",
                        fg=PALETTE["text"],
                        font=("Segoe UI", 9),
                        anchor="w",
                        justify="left",
                        padx=10,
                        pady=6,
                        wraplength=790,
                    )
                    if assigned_variant is not None:
                        info = get_variant_summary(practice_number, assigned_variant)
                        summary_label.configure(
                            text=f"Назначен вариант №{info['variant']} ({info['domain']}): {info['summary']}"
                        )
                    else:
                        summary_label.configure(
                            text="Вариант не выбран — нажмите «Выбрать вариант» или скачайте файл для автоматического назначения."
                        )
                    summary_label.pack(fill="x", pady=(0, 10), before=actions)

                    variant_button = ttk.Button(
                        actions,
                        text=(
                            f"Вариант №{assigned_variant:02d} · сменить"
                            if assigned_variant is not None
                            else "Выбрать вариант (1–30)"
                        ),
                    )
                    download_button = ttk.Button(
                        actions,
                        text=(
                            f"Скачать вариант №{assigned_variant:02d}"
                            if assigned_variant is not None
                            else "Скачать мой вариант"
                        ),
                        style="Primary.TButton",
                        command=lambda current_task=task, number=practice_number:
                            self.download_assigned_practice(current_task, number),
                    )
                    variant_button.configure(
                        command=lambda current_task=task, number=practice_number,
                        button=variant_button, download=download_button, info_lbl=summary_label:
                            self.choose_practice_variant(
                                current_task, number, button, download, info_lbl
                            )
                    )
                    variant_button.pack(side="left", padx=(0, 8))
                    download_button.pack(side="left", padx=(0, 8))
                else:
                    ttk.Button(
                        actions,
                        text="Скачать шаблон",
                        style="Primary.TButton",
                        command=lambda current_task=task, number=practice_number:
                            self.download_assigned_practice(current_task, number),
                    ).pack(side="left", padx=(0, 8))

                if practice_number == 6:
                    ttk.Button(
                        actions,
                        text="Скачать исходный CSV",
                        command=lambda current_task=task: self.download_practice_csv(current_task),
                    ).pack(side="left", padx=(0, 8))

                extensions = ", ".join(f".{item}" for item in task["extensions"])
                ttk.Button(
                    actions,
                    text=f"Загрузить работу ({extensions})",
                    command=lambda current_task=task, number=practice_number:
                        self.upload_practice(current_task, number),
                ).pack(side="left")

                if sub and sub["file_name"]:
                    ttk.Label(
                        actions,
                        text=f"Файл: {sub['file_name']}",
                        style="CardMuted.TLabel",
                    ).pack(side="right")

        for key, title in (
            ("all", f"Все задания ({len(tasks)})"),
            ("word", "Word (.docx)"),
            ("excel", "Excel (.xlsx)"),
        ):
            btn = ttk.Button(filter_bar, text=title, command=lambda m=key: render_cards(m))
            btn.pack(side="left", padx=(0, 8))
            filter_buttons[key] = btn

        render_cards(self._active_practice_filter)

    def choose_practice_variant(
        self,
        task: dict,
        practice_number: int,
        button: ttk.Button,
        download_button: ttk.Button,
        summary_label: tk.Label | None = None,
    ) -> None:
        try:
            options = self.db.get_practice_variant_options(self.student["id"], task["slug"])
        except Exception as exc:
            messagebox.showerror("Не удалось загрузить варианты", str(exc), parent=self.root)
            return
        available = set(options["available"])
        if not available:
            messagebox.showerror(
                "Нет свободных вариантов",
                "Все 30 вариантов этой практической работы уже заняты.",
                parent=self.root,
            )
            return

        summaries = [
            item for item in get_all_variant_summaries(practice_number) if int(item["variant"]) in available
        ]

        window = tk.Toplevel(self.root)
        window.title(f"Выбор варианта · Практическая работа №{practice_number}")
        window.geometry("860x580")
        window.minsize(720, 480)
        window.configure(bg=PALETTE["bg"])
        window.transient(self.root)
        window.grab_set()

        frame = ttk.Frame(window, padding=20)
        frame.pack(fill="both", expand=True)
        ttk.Label(
            frame,
            text=f"Выберите вариант для практической работы №{practice_number}",
            style="Section.TLabel",
        ).pack(anchor="w")
        ttk.Label(
            frame,
            text="Каждый вариант имеет уникальный проект, заказчика и исходные данные. После смены скачайте шаблон заново.",
            style="Muted.TLabel",
        ).pack(anchor="w", pady=(3, 12))

        search_row = tk.Frame(frame, bg=PALETTE["bg"])
        search_row.pack(fill="x", pady=(0, 10))
        ttk.Label(search_row, text="Поиск по проекту или отрасли:").pack(side="left")
        search_var = tk.StringVar()
        search_entry = ttk.Entry(search_row, textvariable=search_var, width=36)
        search_entry.pack(side="left", padx=(10, 0))

        table_card = self.create_card(frame, padx=10, pady=10)
        table_card.pack(fill="both", expand=True)
        tb = self.card_body(table_card)

        cols = ("variant", "software", "domain", "summary")
        tree = ttk.Treeview(tb, columns=cols, show="headings", selectmode="browse")
        for col, title, width in (
            ("variant", "№", 55),
            ("software", "Продукт", 150),
            ("domain", "Отрасль", 210),
            ("summary", "Содержание варианта", 390),
        ):
            tree.heading(col, text=title)
            tree.column(col, width=width, anchor="w")
        scroll = ttk.Scrollbar(tb, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        self.configure_tree_tags(tree)
        tree.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        preview_card = self.create_card(frame, padx=14, pady=10, accent_color=PALETTE["teal"])
        preview_card.pack(fill="x", pady=(10, 0))
        preview_lbl = ttk.Label(
            self.card_body(preview_card),
            text="Выберите строку из таблицы, чтобы посмотреть подробности.",
            style="Card.TLabel",
            wraplength=780,
        )
        preview_lbl.pack(anchor="w")

        by_iid: dict[str, dict[str, str]] = {}

        def populate(_event=None) -> None:
            q = search_var.get().strip().casefold()
            tree.delete(*tree.get_children())
            by_iid.clear()
            filtered = [
                s
                for s in summaries
                if not q
                or q in s["variant"].casefold()
                or q in s["software"].casefold()
                or q in s["domain"].casefold()
                or q in s["summary"].casefold()
            ]
            for idx, item in enumerate(filtered):
                iid = item["variant"]
                by_iid[iid] = item
                tree.insert(
                    "",
                    "end",
                    iid=iid,
                    values=(item["variant"], item["software"], item["domain"], item["summary"]),
                    tags=("even" if idx % 2 == 0 else "odd",),
                )
            initial_iid = f"{options['current']:02d}" if options["current"] else None
            if initial_iid and initial_iid in by_iid:
                tree.selection_set(initial_iid)
                tree.see(initial_iid)
            elif filtered:
                first = filtered[0]["variant"]
                tree.selection_set(first)
            on_select()

        def on_select(_event=None) -> None:
            sel = tree.selection()
            if not sel or sel[0] not in by_iid:
                return
            item = by_iid[sel[0]]
            preview_lbl.configure(
                text=f"Вариант №{item['variant']} · «{item['software']}» ({item['client']}) — сценарий: {item['workflow']}."
            )

        def save_variant(_event=None) -> None:
            sel = tree.selection()
            if not sel:
                messagebox.showinfo("Выбор варианта", "Выберите вариант в списке.", parent=window)
                return
            chosen = int(sel[0])
            try:
                variant = self.db.set_practice_variant(self.student["id"], task["slug"], chosen)
            except Exception as exc:
                messagebox.showerror("Не удалось изменить вариант", str(exc), parent=window)
                return
            info = get_variant_summary(practice_number, variant)
            button.configure(text=f"Вариант №{variant:02d} · сменить")
            download_button.configure(text=f"Скачать вариант №{variant:02d}")
            if summary_label is not None:
                summary_label.configure(
                    text=f"Назначен вариант №{info['variant']} ({info['domain']}): {info['summary']}"
                )
            window.destroy()
            messagebox.showinfo(
                "Вариант сохранён",
                f"Для практической работы №{practice_number} выбран вариант {variant:02d} («{info['software']}»).",
                parent=self.root,
            )

        tree.bind("<<TreeviewSelect>>", on_select)
        tree.bind("<Double-1>", save_variant)
        search_entry.bind("<KeyRelease>", populate)
        populate()

        actions = tk.Frame(frame, bg=PALETTE["bg"])
        actions.pack(fill="x", pady=(12, 0))
        ttk.Button(actions, text="Отмена", command=window.destroy).pack(side="right")
        ttk.Button(
            actions, text="Сохранить выбранный вариант", style="Primary.TButton", command=save_variant
        ).pack(side="right", padx=(0, 8))

    def download_practice_csv(self, task: dict) -> None:
        try:
            variant = self.db.get_or_assign_practice_variant(self.student["id"], task["slug"])
            content = build_practice_csv(variant)
        except Exception as exc:
            messagebox.showerror("Не удалось подготовить CSV", str(exc), parent=self.root)
            return
        destination = filedialog.asksaveasfilename(
            parent=self.root,
            title=f"Сохранить CSV для варианта {variant:02d}",
            initialfile=f"Практика_6_вариант_{variant:02d}.csv",
            defaultextension=".csv",
            filetypes=[("Файл CSV", "*.csv")],
        )
        if not destination:
            return
        if not self.save_generated_file(destination, content, "CSV", ".csv", [("Файл CSV", "*.csv")]):
            return
        messagebox.showinfo(
            "CSV сохранён",
            "Импортируйте этот файл в Excel для выполнения практической работы №6.",
            parent=self.root,
        )

    def download_assigned_practice(self, task: dict, practice_number: int) -> None:
        try:
            variant = (
                self.db.get_or_assign_practice_variant(self.student["id"], task["slug"])
                if practice_number in PRACTICES_WITH_VARIANTS
                else None
            )
            extension, content = build_practice_file(practice_number, variant)
        except Exception as exc:
            messagebox.showerror("Не удалось подготовить вариант", str(exc), parent=self.root)
            return
        variant_suffix = f"_вариант_{variant:02d}" if variant is not None else ""
        destination = filedialog.asksaveasfilename(
            parent=self.root,
            title=(
                f"Сохранить вариант {variant:02d}"
                if variant is not None
                else "Сохранить шаблон практической работы"
            ),
            initialfile=f"Практика_{practice_number}{variant_suffix}{extension}",
            defaultextension=extension,
            filetypes=[
                ("Документ Word", "*.docx") if extension == ".docx" else ("Книга Excel", "*.xlsx")
            ],
        )
        if not destination:
            return
        filetypes = [("Документ Word", "*.docx") if extension == ".docx" else ("Книга Excel", "*.xlsx")]
        if not self.save_generated_file(destination, content, "файл практической работы", extension, filetypes):
            return
        messagebox.showinfo(
            "Файл сохранён",
            (
                f"Сохранён файл практической работы №{practice_number}, вариант {variant:02d}."
                if variant is not None
                else "Сохранён общий шаблон. Выполняй работу по теме своего ТЗ из практики №1."
            ),
            parent=self.root,
        )
        self.switch_student_page("practice")

    def save_generated_file(
        self,
        destination: str,
        content: bytes,
        file_description: str,
        extension: str,
        filetypes: list[tuple[str, str]],
    ) -> bool:
        destination_path = Path(destination)
        try:
            destination_path.write_bytes(content)
            return True
        except PermissionError:
            retry = messagebox.askyesno(
                "Файл занят или нет доступа",
                f"Не удалось сохранить {file_description}:\n{destination_path}\n\n"
                "Возможно, файл открыт в Word или Excel. Закрой его или выбери "
                "другое место для сохранения копии.",
                parent=self.root,
            )
            if not retry:
                return False
            alternative = filedialog.asksaveasfilename(
                parent=self.root,
                title=f"Сохранить копию: {file_description}",
                initialdir=str(destination_path.parent),
                initialfile=f"{destination_path.stem}_копия{extension}",
                defaultextension=extension,
                filetypes=filetypes,
            )
            if not alternative:
                return False
            try:
                Path(alternative).write_bytes(content)
                return True
            except OSError as retry_error:
                messagebox.showerror("Не удалось сохранить копию", str(retry_error), parent=self.root)
                return False
        except OSError as exc:
            messagebox.showerror(f"Не удалось сохранить {file_description}", str(exc), parent=self.root)
            return False

    def upload_practice(self, task: dict, practice_number: int) -> None:
        extensions = [f".{extension}" for extension in task["extensions"]]
        selected = filedialog.askopenfilename(
            parent=self.root,
            title="Выберите практическую работу",
            filetypes=[("Документы Word и Excel", " ".join(f"*{ext}" for ext in extensions))],
        )
        if not selected:
            return
        try:
            variant = None
            if practice_number in PRACTICES_WITH_VARIANTS:
                variant = self.db.get_or_assign_practice_variant(self.student["id"], task["slug"])
                if not messagebox.askyesno(
                    "Подтвердить вариант",
                    f"Отправить файл как вариант {variant:02d} практической работы №{practice_number}?",
                    parent=self.root,
                ):
                    return
            source = validate_practice_file(selected)
            if source.suffix.lower() not in extensions:
                raise ValueError(f"Для этого задания разрешены: {', '.join(extensions)}.")
            file_data = source.read_bytes()
            if len(file_data) > MAX_UPLOAD_SIZE:
                raise ValueError("Размер файла не должен превышать 20 МБ.")
            self.db.save_submission(self.student["id"], task["slug"], source.name, file_data, variant)
        except Exception as exc:
            messagebox.showerror("Не удалось отправить работу", str(exc), parent=self.root)
            return
        messagebox.showinfo(
            "Работа сохранена",
            "Файл сохранён в общей базе данных. Преподаватель сможет открыть его со своего компьютера.",
            parent=self.root,
        )
        self.switch_student_page("practice")

    # ------------------------------------------------------------------
    # 05. Мои результаты
    # ------------------------------------------------------------------

    def build_results_tab(self) -> None:
        ttk.Label(self.content_area, text="Мои результаты", style="Section.TLabel").pack(anchor="w")
        ttk.Label(
            self.content_area,
            text="Полная история прохождения тестов и проверок практических работ.",
            style="Muted.TLabel",
        ).pack(anchor="w", pady=(3, 12))

        filter_bar = tk.Frame(self.content_area, bg=PALETTE["bg"])
        filter_bar.pack(fill="x", pady=(0, 12))
        self._result_filter_buttons: dict[str, ttk.Button] = {}
        for key, label in (("all", "Все работы"), ("Тест", "Только тесты"), ("Практика", "Только практика")):
            btn = ttk.Button(
                filter_bar,
                text=label,
                command=lambda m=key: self._set_results_filter(m),
            )
            btn.pack(side="left", padx=(0, 8))
            self._result_filter_buttons[key] = btn

        table_card = self.create_card(self.content_area, padx=14, pady=14)
        table_card.pack(fill="both", expand=True)
        tb = self.card_body(table_card)
        columns = ("type", "title", "grade", "percentage", "created")
        self.results_table = ttk.Treeview(tb, columns=columns, show="headings")
        for column, title, width in (
            ("type", "Вид работы", 130),
            ("title", "Раздел / задание", 370),
            ("grade", "Оценка", 140),
            ("percentage", "Результат теста", 150),
            ("created", "Дата", 180),
        ):
            self.results_table.heading(column, text=title)
            self.results_table.column(column, width=width, anchor="w")
        scroll = ttk.Scrollbar(tb, orient="vertical", command=self.results_table.yview)
        self.results_table.configure(yscrollcommand=scroll.set)
        self.configure_tree_tags(self.results_table)
        self.results_table.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        self._set_results_filter(self._active_results_filter)

    def _set_results_filter(self, mode: str) -> None:
        self._active_results_filter = mode
        if hasattr(self, "_result_filter_buttons"):
            for k, btn in self._result_filter_buttons.items():
                btn.configure(style="PillActive.TButton" if k == mode else "Pill.TButton")
        self.refresh_results()

    def refresh_results(self) -> None:
        if (
            not hasattr(self, "results_table")
            or not self.results_table.winfo_exists()
            or self.student is None
        ):
            return
        try:
            results = self.db.get_results(self.student["id"])
        except Exception as exc:
            messagebox.showerror("Не удалось загрузить результаты", str(exc), parent=self.root)
            return
        self.results_table.delete(*self.results_table.get_children())
        filtered = [
            r
            for r in results
            if self._active_results_filter == "all" or r["result_type"] == self._active_results_filter
        ]
        for idx, result in enumerate(filtered):
            grade = result["grade"] if result["grade"] is not None else "Ожидает оценки"
            percentage = f"{result['percentage']}%" if result["percentage"] is not None else "—"
            created = result["created_at"].astimezone().strftime("%d.%m.%Y %H:%M")
            if result["grade"] is None:
                tag = "pending"
            elif result["grade"] == 5:
                tag = "grade_5"
            elif result["grade"] == 2:
                tag = "grade_2"
            else:
                tag = "even" if idx % 2 == 0 else "odd"
            self.results_table.insert(
                "", "end", values=(result["result_type"], result["title"], grade, percentage, created), tags=(tag,)
            )

    # ------------------------------------------------------------------
    # Панель преподавателя (Администратор)
    # ------------------------------------------------------------------

    def show_admin_dashboard(self) -> None:
        if self.student is None:
            self.show_login()
            return
        self.clear()

        shell = tk.Frame(self.root, bg=PALETTE["bg"])
        shell.pack(fill="both", expand=True)

        sidebar = ttk.Frame(shell, style="Sidebar.TFrame", width=250, padding=(16, 22))
        sidebar.pack(side="left", fill="y")
        sidebar.pack_propagate(False)

        ttk.Label(sidebar, text="ПАНЕЛЬ\nПРЕПОДАВАТЕЛЯ", style="SidebarBrand.TLabel").pack(
            anchor="w", padx=10, pady=(0, 4)
        )
        ttk.Label(sidebar, text="Управление учебником", style="SidebarCaption.TLabel").pack(
            anchor="w", padx=10, pady=(0, 22)
        )

        self.admin_nav_buttons: dict[str, ttk.Button] = {}
        admin_nav = [
            ("submissions", "Практические работы"),
            ("tests", "Результаты тестов"),
            ("constructor", "Конструктор тестов"),
            ("lessons_admin", "Учебные материалы"),
        ]
        for page, label in admin_nav:
            btn = ttk.Button(
                sidebar,
                text=label,
                style="Nav.TButton",
                command=lambda p=page: self.switch_admin_page(p),
            )
            btn.pack(fill="x", pady=3)
            self.admin_nav_buttons[page] = btn

        ttk.Frame(sidebar, style="Sidebar.TFrame").pack(fill="both", expand=True)
        ttk.Separator(sidebar).pack(fill="x", padx=6, pady=(12, 12))
        ttk.Label(sidebar, text="АДМИНИСТРАТОР", style="SidebarCaption.TLabel").pack(anchor="w", padx=10)
        ttk.Label(
            sidebar,
            text=f"Логин: {self.student['username']}",
            style="SidebarUser.TLabel",
        ).pack(anchor="w", padx=10, pady=(4, 12))
        ttk.Button(sidebar, text="Выйти из аккаунта", command=self.logout).pack(fill="x", padx=4)

        self.admin_content = ttk.Frame(shell, padding=(26, 22))
        self.admin_content.pack(side="left", fill="both", expand=True)
        self.switch_admin_page("submissions")

    def switch_admin_page(self, page: str) -> None:
        if not hasattr(self, "admin_content"):
            return
        for w in self.admin_content.winfo_children():
            w.destroy()
        for key, btn in self.admin_nav_buttons.items():
            btn.configure(style="NavActive.TButton" if key == page else "Nav.TButton")
        builders = {
            "submissions": self.build_admin_submissions_page,
            "tests": self.build_admin_tests_page,
            "constructor": self.build_test_constructor,
            "lessons_admin": self.build_admin_lessons_page,
        }
        builders[page]()

    def build_admin_submissions_page(self) -> None:
        toolbar = tk.Frame(self.admin_content, bg=PALETTE["bg"])
        toolbar.pack(fill="x", pady=(0, 12))
        ttk.Label(toolbar, text="Практические работы студентов", style="Section.TLabel").pack(side="left")
        ttk.Button(toolbar, text="Обновить список", command=self.refresh_submissions).pack(side="right")

        self.submission_stats_lbl = ttk.Label(self.admin_content, text="", style="Muted.TLabel")
        self.submission_stats_lbl.pack(anchor="w", pady=(0, 10))

        self.submission_status_filter = tk.StringVar(value="Все статусы")
        self.submission_search, self.submission_group, self.submission_group_selector = (
            self.build_admin_student_filters(
                self.admin_content,
                self.refresh_submissions,
                extra_status=self.submission_status_filter,
            )
        )

        card = self.create_card(self.admin_content, padx=12, pady=12)
        card.pack(fill="both", expand=True)
        cb = self.card_body(card)

        columns = ("student", "group", "task", "variant", "file", "grade", "status", "created")
        self.submissions_table = ttk.Treeview(cb, columns=columns, show="headings")
        headings = {
            "student": ("Студент", 180),
            "group": ("Группа", 90),
            "task": ("Задание", 220),
            "variant": ("Вариант", 70),
            "file": ("Файл", 200),
            "grade": ("Оценка", 75),
            "status": ("Статус", 115),
            "created": ("Дата отправки", 135),
        }
        for column, (title, width) in headings.items():
            self.submissions_table.heading(column, text=title)
            self.submissions_table.column(column, width=width, anchor="w")
        scroll = ttk.Scrollbar(cb, orient="vertical", command=self.submissions_table.yview)
        self.submissions_table.configure(yscrollcommand=scroll.set)
        self.configure_tree_tags(self.submissions_table)
        self.submissions_table.bind("<Double-1>", lambda _e: self.open_selected_submission())
        self.submissions_table.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        self.submission_paths: dict[str, dict] = {}

        actions = tk.Frame(self.admin_content, bg=PALETTE["bg"])
        actions.pack(fill="x", pady=(14, 0))
        ttk.Button(actions, text="Открыть работу (двойной клик)", command=self.open_selected_submission).pack(side="left")
        ttk.Button(
            actions,
            text="Выставить оценку",
            style="Primary.TButton",
            command=self.grade_selected_submission,
        ).pack(side="left", padx=(10, 16))
        ttk.Label(actions, text="Быстрая оценка:").pack(side="left", padx=(0, 6))
        for fast_grade in (5, 4, 3, 2):
            ttk.Button(
                actions,
                text=str(fast_grade),
                command=lambda g=fast_grade: self.quick_grade_selected_submission(g),
            ).pack(side="left", padx=3)

        self.refresh_submissions()

    def build_admin_tests_page(self) -> None:
        toolbar = tk.Frame(self.admin_content, bg=PALETTE["bg"])
        toolbar.pack(fill="x", pady=(0, 12))
        ttk.Label(toolbar, text="Результаты тестирования студентов", style="Section.TLabel").pack(side="left")
        ttk.Button(toolbar, text="Обновить список", command=self.refresh_test_results).pack(side="right")

        self.test_stats_lbl = ttk.Label(self.admin_content, text="", style="Muted.TLabel")
        self.test_stats_lbl.pack(anchor="w", pady=(0, 10))

        self.test_search, self.test_group, self.test_group_selector = (
            self.build_admin_student_filters(self.admin_content, self.refresh_test_results)
        )

        card = self.create_card(self.admin_content, padx=12, pady=12)
        card.pack(fill="both", expand=True)
        cb = self.card_body(card)

        test_columns = ("student", "group", "lesson", "correct", "percentage", "grade", "created")
        self.test_results_table = ttk.Treeview(cb, columns=test_columns, show="headings")
        test_headings = {
            "student": ("Студент", 210),
            "group": ("Группа", 100),
            "lesson": ("Раздел", 250),
            "correct": ("Верно", 95),
            "percentage": ("Результат", 105),
            "grade": ("Оценка", 85),
            "created": ("Дата", 155),
        }
        for column, (title, width) in test_headings.items():
            self.test_results_table.heading(column, text=title)
            self.test_results_table.column(column, width=width, anchor="w")
        scroll = ttk.Scrollbar(cb, orient="vertical", command=self.test_results_table.yview)
        self.test_results_table.configure(yscrollcommand=scroll.set)
        self.configure_tree_tags(self.test_results_table)
        self.test_results_table.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        self.refresh_test_results()

    def build_admin_student_filters(
        self,
        parent: tk.Widget,
        refresh_callback,
        extra_status: tk.StringVar | None = None,
    ) -> tuple[tk.StringVar, tk.StringVar, ttk.Combobox]:
        filters = tk.Frame(parent, bg=PALETTE["bg"])
        filters.pack(fill="x", pady=(0, 12))
        ttk.Label(filters, text="Поиск студента:").pack(side="left")
        search = tk.StringVar()
        search_entry = ttk.Entry(filters, textvariable=search, width=28)
        search_entry.pack(side="left", padx=(8, 16))
        ttk.Label(filters, text="Группа:").pack(side="left")
        group = tk.StringVar(value="Все группы")
        selector = ttk.Combobox(
            filters, textvariable=group, values=["Все группы"], state="readonly", width=20
        )
        selector.pack(side="left", padx=(8, 14))
        search_entry.bind("<KeyRelease>", lambda _event: refresh_callback())
        selector.bind("<<ComboboxSelected>>", lambda _event: refresh_callback())

        if extra_status is not None:
            ttk.Label(filters, text="Статус:").pack(side="left")
            status_cb = ttk.Combobox(
                filters,
                textvariable=extra_status,
                values=["Все статусы", "Не оценена", "Оценена"],
                state="readonly",
                width=16,
            )
            status_cb.pack(side="left", padx=(8, 14))
            status_cb.bind("<<ComboboxSelected>>", lambda _event: refresh_callback())

        def reset_filters() -> None:
            search.set("")
            group.set("Все группы")
            if extra_status is not None:
                extra_status.set("Все статусы")
            refresh_callback()

        ttk.Button(filters, text="Сбросить", command=reset_filters).pack(side="left")
        return search, group, selector

    @staticmethod
    def matches_admin_student(student: dict, search_text: str, selected_group: str) -> bool:
        normalized_search = search_text.strip().casefold()
        matches_search = not normalized_search or any(
            normalized_search in str(student.get(field, "")).casefold()
            for field in ("full_name", "username")
        )
        matches_group = selected_group == "Все группы" or student["student_group"] == selected_group
        return matches_search and matches_group

    @staticmethod
    def update_admin_group_options(
        selector: ttk.Combobox, group_variable: tk.StringVar, records: list[dict]
    ) -> None:
        groups = sorted({record["student_group"] for record in records})
        values = ["Все группы", *groups]
        selector.configure(values=values)
        if group_variable.get() not in values:
            group_variable.set("Все группы")

    def refresh_submissions(self) -> None:
        if not hasattr(self, "submissions_table") or not self.submissions_table.winfo_exists():
            return
        try:
            self.all_submissions = self.db.get_practice_submissions()
        except Exception as exc:
            messagebox.showerror("Ошибка загрузки работ", str(exc), parent=self.root)
            return
        self.update_admin_group_options(
            self.submission_group_selector, self.submission_group, self.all_submissions
        )
        pending_count = sum(1 for s in self.all_submissions if s["grade"] is None)
        if hasattr(self, "submission_stats_lbl") and self.submission_stats_lbl.winfo_exists():
            self.submission_stats_lbl.configure(
                text=f"Всего отправок: {len(self.all_submissions)} · Ожидают проверки: {pending_count} · Проверено: {len(self.all_submissions) - pending_count}"
            )

        self.submissions_table.delete(*self.submissions_table.get_children())
        self.submission_paths.clear()
        status_filter = self.submission_status_filter.get() if hasattr(self, "submission_status_filter") else "Все статусы"
        row_idx = 0
        for submission in self.all_submissions:
            if not self.matches_admin_student(
                submission, self.submission_search.get(), self.submission_group.get()
            ):
                continue
            status = "Оценена" if submission["grade"] is not None else "Не оценена"
            if status_filter != "Все статусы" and status != status_filter:
                continue
            item_id = str(submission["id"])
            self.submission_paths[item_id] = submission
            grade = submission["grade"] if submission["grade"] is not None else "—"
            created = submission["created_at"].astimezone().strftime("%d.%m.%Y %H:%M")
            tag = "pending" if submission["grade"] is None else ("even" if row_idx % 2 == 0 else "odd")
            row_idx += 1
            self.submissions_table.insert(
                "",
                "end",
                iid=item_id,
                values=(
                    submission["full_name"],
                    submission["student_group"],
                    submission["task_title"],
                    f"{submission['variant_number']:02d}" if submission["variant_number"] else "—",
                    submission["file_name"] or Path(submission["relative_path"] or "Файл").name,
                    grade,
                    status,
                    created,
                ),
                tags=(tag,),
            )

    def refresh_test_results(self) -> None:
        if not hasattr(self, "test_results_table") or not self.test_results_table.winfo_exists():
            return
        try:
            self.all_test_results = self.db.get_test_results_for_teacher()
        except Exception as exc:
            messagebox.showerror("Ошибка загрузки оценок за тесты", str(exc), parent=self.root)
            return
        self.update_admin_group_options(
            self.test_group_selector, self.test_group, self.all_test_results
        )
        if hasattr(self, "test_stats_lbl") and self.test_stats_lbl.winfo_exists():
            if self.all_test_results:
                avg_pct = round(sum(r["percentage"] for r in self.all_test_results) / len(self.all_test_results))
                avg_g = sum(r["grade"] for r in self.all_test_results) / len(self.all_test_results)
                self.test_stats_lbl.configure(
                    text=f"Всего попыток: {len(self.all_test_results)} · Средний результат: {avg_pct}% · Средний балл: {avg_g:.1f}"
                )
            else:
                self.test_stats_lbl.configure(text="Попыток тестирования пока нет.")

        self.test_results_table.delete(*self.test_results_table.get_children())
        row_idx = 0
        for result in self.all_test_results:
            if not self.matches_admin_student(
                result, self.test_search.get(), self.test_group.get()
            ):
                continue
            created = result["created_at"].astimezone().strftime("%d.%m.%Y %H:%M")
            tag = "grade_5" if result["grade"] == 5 else ("grade_2" if result["grade"] == 2 else ("even" if row_idx % 2 == 0 else "odd"))
            row_idx += 1
            self.test_results_table.insert(
                "",
                "end",
                values=(
                    result["full_name"],
                    result["student_group"],
                    result["lesson_title"],
                    f"{result['correct_count']} из {result['question_count']}",
                    f"{result['percentage']}%",
                    result["grade"],
                    created,
                ),
                tags=(tag,),
            )

    def build_test_constructor(self, page: tk.Widget | None = None) -> None:
        target = page if page is not None else self.admin_content
        toolbar = tk.Frame(target, bg=PALETTE["bg"])
        toolbar.pack(fill="x", pady=(0, 12))
        ttk.Label(toolbar, text="Конструктор тестовых вопросов", style="Section.TLabel").pack(side="left")

        lessons = self.db.get_lessons()
        selector_row = tk.Frame(target, bg=PALETTE["bg"])
        selector_row.pack(fill="x", pady=(0, 12))
        ttk.Label(selector_row, text="Раздел курса:").pack(side="left", padx=(0, 10))
        self.constructor_lesson = tk.StringVar()
        self.constructor_lesson_selector = ttk.Combobox(
            selector_row,
            textvariable=self.constructor_lesson,
            values=[lesson["title"] for lesson in lessons],
            state="readonly",
            width=46,
        )
        self.constructor_lesson_selector.pack(side="left")
        self.constructor_lesson_selector.bind(
            "<<ComboboxSelected>>", lambda _event: self.refresh_question_list()
        )

        table_card = self.create_card(target, padx=12, pady=12)
        table_card.pack(fill="both", expand=True)
        tb = self.card_body(table_card)
        self.question_table = ttk.Treeview(tb, columns=("type", "prompt", "answer"), show="headings")
        for column, title, width in (
            ("type", "Тип", 150),
            ("prompt", "Текст вопроса", 510),
            ("answer", "Правильный ответ", 270),
        ):
            self.question_table.heading(column, text=title)
            self.question_table.column(column, width=width, anchor="w")
        scroll = ttk.Scrollbar(tb, orient="vertical", command=self.question_table.yview)
        self.question_table.configure(yscrollcommand=scroll.set)
        self.configure_tree_tags(self.question_table)
        self.question_table.bind("<Double-1>", lambda _e: self.edit_selected_question())
        self.question_table.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        actions = tk.Frame(target, bg=PALETTE["bg"])
        actions.pack(fill="x", pady=(14, 0))
        ttk.Button(
            actions, text="Добавить вопрос", style="Primary.TButton", command=lambda: self.open_question_editor()
        ).pack(side="left")
        ttk.Button(actions, text="Изменить", command=self.edit_selected_question).pack(side="left", padx=8)
        ttk.Button(actions, text="Удалить", style="Danger.TButton", command=self.delete_selected_question).pack(side="left")
        ttk.Button(actions, text="Обновить", command=self.refresh_question_list).pack(side="right")

        self.question_records: dict[str, dict] = {}
        if lessons:
            self.constructor_lesson_selector.current(0)
            self.refresh_question_list()

    def selected_constructor_lesson(self) -> dict | None:
        index = self.constructor_lesson_selector.current()
        lessons = self.db.get_lessons()
        if index < 0 or index >= len(lessons):
            return None
        return lessons[index]

    def refresh_question_list(self) -> None:
        if not hasattr(self, "question_table") or not self.question_table.winfo_exists():
            return
        lesson = self.selected_constructor_lesson()
        if lesson is None:
            self.question_table.delete(*self.question_table.get_children())
            self.question_records = {}
            return
        try:
            questions = self.db.get_questions_for_teacher(lesson["slug"])
        except Exception as exc:
            messagebox.showerror("Не удалось загрузить вопросы", str(exc), parent=self.root)
            return
        self.question_table.delete(*self.question_table.get_children())
        self.question_records = {}
        type_names = {"single": "Один ответ", "multiple": "Несколько ответов", "text": "Ввод текста"}
        for idx, question in enumerate(questions):
            item_id = str(question["id"])
            self.question_records[item_id] = question
            correct_answers = question.get("correct_answers") or [question["correct_index"]]
            if question["question_type"] == "text":
                answer_text = "; ".join(correct_answers)
            else:
                answer_text = "; ".join(
                    question["options"][index]
                    for index in correct_answers
                    if 0 <= index < len(question["options"])
                )
            self.question_table.insert(
                "",
                "end",
                iid=item_id,
                values=(
                    type_names.get(question["question_type"], question["question_type"]),
                    question["prompt"],
                    answer_text,
                ),
                tags=("even" if idx % 2 == 0 else "odd",),
            )

    def edit_selected_question(self) -> None:
        selection = self.question_table.selection()
        if not selection:
            messagebox.showinfo("Конструктор тестов", "Сначала выберите вопрос.", parent=self.root)
            return
        self.open_question_editor(self.question_records[selection[0]])

    def delete_selected_question(self) -> None:
        selection = self.question_table.selection()
        if not selection:
            messagebox.showinfo("Конструктор тестов", "Сначала выберите вопрос.", parent=self.root)
            return
        question = self.question_records[selection[0]]
        if not messagebox.askyesno(
            "Удалить вопрос", f"Удалить вопрос «{question['prompt']}»?", parent=self.root
        ):
            return
        try:
            self.db.delete_question(question["id"])
        except Exception as exc:
            messagebox.showerror("Не удалось удалить вопрос", str(exc), parent=self.root)
            return
        self.refresh_question_list()

    def open_question_editor(self, question: dict | None = None) -> None:
        lesson = self.selected_constructor_lesson()
        if lesson is None:
            messagebox.showwarning("Конструктор тестов", "Сначала добавьте раздел курса.", parent=self.root)
            return
        window = tk.Toplevel(self.root)
        window.title("Редактировать вопрос" if question else "Новый вопрос")
        window.geometry("720x640")
        window.minsize(620, 520)
        window.transient(self.root)
        window.grab_set()

        frame = ttk.Frame(window, padding=22)
        frame.pack(fill="both", expand=True)
        ttk.Label(
            frame, text="Редактирование вопроса" if question else "Новый вопрос", style="Section.TLabel"
        ).pack(anchor="w", pady=(0, 14))
        ttk.Label(frame, text="Формулировка вопроса").pack(anchor="w")
        prompt = ScrolledText(frame, height=4, wrap="word", font=("Segoe UI", 10))
        prompt.pack(fill="x", pady=(5, 14))
        if question:
            prompt.insert("1.0", question["prompt"])

        ttk.Label(frame, text="Тип вопроса").pack(anchor="w")
        type_names = {
            "Один правильный ответ": "single",
            "Несколько правильных ответов": "multiple",
            "Свободный текстовый ответ": "text",
        }
        name_by_type = {value: key for key, value in type_names.items()}
        selected_type = tk.StringVar(
            value=name_by_type.get(question["question_type"], "Один правильный ответ")
            if question
            else "Один правильный ответ"
        )
        type_selector = ttk.Combobox(
            frame, textvariable=selected_type, values=list(type_names), state="readonly"
        )
        type_selector.pack(fill="x", pady=(5, 12))

        dynamic = ttk.Frame(frame)
        dynamic.pack(fill="both", expand=True)
        dynamic_widgets: dict[str, tk.Widget] = {}

        def render_type(_event=None) -> None:
            for child in dynamic.winfo_children():
                child.destroy()
            dynamic_widgets.clear()
            question_type = type_names[selected_type.get()]
            if question_type in {"single", "multiple"}:
                ttk.Label(
                    dynamic,
                    text="Варианты ответа — по одному на строку. Выдели правильный вариант(ы) в списке.",
                    wraplength=660,
                ).pack(anchor="w", pady=(0, 6))
                ttk.Label(dynamic, text="Варианты ответов").pack(anchor="w")
                options_text = ScrolledText(dynamic, height=7, wrap="word", font=("Segoe UI", 10))
                options_text.pack(fill="x", pady=(4, 8))
                correct_label = (
                    "Выбери ровно один правильный ответ:"
                    if question_type == "single"
                    else "Выбери все правильные ответы:"
                )
                ttk.Label(dynamic, text=correct_label).pack(anchor="w")
                correct_list = tk.Listbox(
                    dynamic,
                    height=6,
                    exportselection=False,
                    selectmode="browse" if question_type == "single" else "extended",
                )
                correct_list.pack(fill="x", pady=(4, 0))

                def refresh_options(_event=None) -> None:
                    old_selection = set(correct_list.curselection())
                    values = [
                        line.strip()
                        for line in options_text.get("1.0", "end").splitlines()
                        if line.strip()
                    ]
                    correct_list.delete(0, "end")
                    for value in values:
                        correct_list.insert("end", value)
                    for index in old_selection:
                        if index < len(values):
                            correct_list.selection_set(index)

                options_text.bind("<KeyRelease>", refresh_options)
                if question and question["question_type"] in {"single", "multiple"}:
                    options_text.insert("1.0", "\n".join(question["options"]))
                    refresh_options()
                    for index in question.get("correct_answers", [question["correct_index"]]):
                        if index < correct_list.size():
                            correct_list.selection_set(index)
                dynamic_widgets.update(options=options_text, correct=correct_list)
            else:
                ttk.Label(
                    dynamic,
                    text="Укажи правильные ответы по одному на строку. Ввод у студента "
                    "не зависит от регистра и пробелов по краям.",
                    wraplength=660,
                ).pack(anchor="w", pady=(0, 6))
                ttk.Label(dynamic, text="Допустимые ответы").pack(anchor="w")
                answers_text = ScrolledText(dynamic, height=9, wrap="word", font=("Segoe UI", 10))
                answers_text.pack(fill="both", expand=True, pady=(4, 0))
                if question and question["question_type"] == "text":
                    answers_text.insert("1.0", "\n".join(question.get("correct_answers", [])))
                dynamic_widgets["answers"] = answers_text

        type_selector.bind("<<ComboboxSelected>>", render_type)
        render_type()

        def save() -> None:
            question_type = type_names[selected_type.get()]
            try:
                if question_type == "text":
                    answer_lines = [
                        value.strip()
                        for value in dynamic_widgets["answers"].get("1.0", "end").splitlines()
                        if value.strip()
                    ]
                    question_data = validate_question(
                        question_type, prompt.get("1.0", "end"), [], answer_lines
                    )
                else:
                    options = dynamic_widgets["options"].get("1.0", "end").splitlines()
                    correct = list(dynamic_widgets["correct"].curselection())
                    question_data = validate_question(
                        question_type, prompt.get("1.0", "end"), options, correct
                    )
                if question:
                    self.db.update_question(question["id"], question_data)
                else:
                    self.db.create_question(lesson["slug"], question_data)
            except Exception as exc:
                messagebox.showerror("Не удалось сохранить вопрос", str(exc), parent=window)
                return
            window.destroy()
            self.refresh_question_list()

        buttons = ttk.Frame(frame)
        buttons.pack(fill="x", pady=(14, 0))
        ttk.Button(buttons, text="Отмена", command=window.destroy).pack(side="right")
        ttk.Button(buttons, text="Сохранить вопрос", style="Primary.TButton", command=save).pack(
            side="right", padx=(0, 8)
        )

    # ------------------------------------------------------------------
    # Управление учебными материалами (Преподаватель)
    # ------------------------------------------------------------------

    def build_admin_lessons_page(self) -> None:
        toolbar = tk.Frame(self.admin_content, bg=PALETTE["bg"])
        toolbar.pack(fill="x", pady=(0, 12))
        ttk.Label(toolbar, text="Управление учебными материалами", style="Section.TLabel").pack(side="left")
        ttk.Button(toolbar, text="Обновить", command=self.refresh_admin_lessons).pack(side="right")

        card = self.create_card(self.admin_content, padx=12, pady=12)
        card.pack(fill="both", expand=True)
        cb = self.card_body(card)

        self.admin_lessons_table = ttk.Treeview(cb, columns=("slug", "title", "size"), show="headings")
        for col, title, width in (
            ("slug", "Код раздела", 180),
            ("title", "Название темы", 460),
            ("size", "Объём текста", 140),
        ):
            self.admin_lessons_table.heading(col, text=title)
            self.admin_lessons_table.column(col, width=width, anchor="w")
        scroll = ttk.Scrollbar(cb, orient="vertical", command=self.admin_lessons_table.yview)
        self.admin_lessons_table.configure(yscrollcommand=scroll.set)
        self.configure_tree_tags(self.admin_lessons_table)
        self.admin_lessons_table.bind("<Double-1>", lambda _e: self._edit_selected_lesson())
        self.admin_lessons_table.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        actions = tk.Frame(self.admin_content, bg=PALETTE["bg"])
        actions.pack(fill="x", pady=(14, 0))
        ttk.Button(
            actions, text="Добавить тему", style="Primary.TButton", command=lambda: self.open_lesson_editor()
        ).pack(side="left")
        ttk.Button(actions, text="Редактировать", command=self._edit_selected_lesson).pack(side="left", padx=8)
        ttk.Button(actions, text="Удалить", style="Danger.TButton", command=self._delete_selected_lesson).pack(side="left")

        self._admin_lesson_records: dict[str, dict] = {}
        self.refresh_admin_lessons()

    def refresh_admin_lessons(self) -> None:
        if not hasattr(self, "admin_lessons_table") or not self.admin_lessons_table.winfo_exists():
            return
        try:
            lessons = self.db.get_lessons()
        except Exception as exc:
            messagebox.showerror("Ошибка загрузки тем", str(exc), parent=self.root)
            return
        self.admin_lessons_table.delete(*self.admin_lessons_table.get_children())
        self._admin_lesson_records.clear()
        for idx, lesson in enumerate(lessons):
            slug = lesson["slug"]
            self._admin_lesson_records[slug] = lesson
            self.admin_lessons_table.insert(
                "",
                "end",
                iid=slug,
                values=(slug, lesson["title"], f"{len(lesson['body'])} симв."),
                tags=("even" if idx % 2 == 0 else "odd",),
            )

    def _edit_selected_lesson(self) -> None:
        sel = self.admin_lessons_table.selection()
        if not sel:
            messagebox.showinfo("Учебные материалы", "Выберите тему в списке.", parent=self.root)
            return
        self.open_lesson_editor(self._admin_lesson_records[sel[0]])

    def _delete_selected_lesson(self) -> None:
        sel = self.admin_lessons_table.selection()
        if not sel:
            messagebox.showinfo("Учебные материалы", "Выберите тему в списке.", parent=self.root)
            return
        lesson = self._admin_lesson_records[sel[0]]
        if not messagebox.askyesno(
            "Удалить раздел",
            f"Удалить раздел «{lesson['title']}» и все его вопросы?",
            parent=self.root,
        ):
            return
        try:
            self.db.delete_lesson(lesson["slug"])
        except Exception as exc:
            messagebox.showerror("Не удалось удалить раздел", str(exc), parent=self.root)
            return
        self.refresh_admin_lessons()

    def open_lesson_editor(self, lesson: dict | None = None) -> None:
        window = tk.Toplevel(self.root)
        window.title("Редактировать тему" if lesson else "Новая тема")
        window.geometry("740x620")
        window.minsize(600, 480)
        window.transient(self.root)
        window.grab_set()

        frame = ttk.Frame(window, padding=22)
        frame.pack(fill="both", expand=True)
        ttk.Label(
            frame, text="Редактирование раздела" if lesson else "Новый учебный раздел", style="Section.TLabel"
        ).pack(anchor="w", pady=(0, 12))

        ttk.Label(frame, text="Название темы").pack(anchor="w")
        title_entry = ttk.Entry(frame)
        title_entry.pack(fill="x", pady=(4, 12))
        if lesson:
            title_entry.insert(0, lesson["title"])

        ttk.Label(frame, text="Код раздела (латиницей, например it-security)").pack(anchor="w")
        slug_entry = ttk.Entry(frame)
        slug_entry.pack(fill="x", pady=(4, 12))
        if lesson:
            slug_entry.insert(0, lesson["slug"])
            slug_entry.configure(state="disabled")

        ttk.Label(frame, text="Текст лекции (абзацы «Термины:» и «На практике:» оформляются автоматически)").pack(anchor="w")
        body_text = ScrolledText(frame, height=16, wrap="word", font=("Segoe UI", 10))
        body_text.pack(fill="both", expand=True, pady=(4, 14))
        if lesson:
            body_text.insert("1.0", lesson["body"])

        def save() -> None:
            title = title_entry.get().strip()
            body = body_text.get("1.0", "end").strip()
            slug = lesson["slug"] if lesson else slug_entry.get().strip().lower()
            if not title or not body or not slug:
                messagebox.showwarning("Проверьте данные", "Заполните название, код и текст темы.", parent=window)
                return
            if not re.fullmatch(r"[a-z0-9][a-z0-9_-]*", slug):
                messagebox.showwarning(
                    "Неверный код",
                    "Код раздела должен содержать только латинские буквы, цифры, «-» или «_».",
                    parent=window,
                )
                return
            try:
                if lesson:
                    self.db.update_lesson(slug, title, body)
                else:
                    self.db.create_lesson(slug, title, body)
            except Exception as exc:
                messagebox.showerror("Не удалось сохранить тему", str(exc), parent=window)
                return
            window.destroy()
            self.refresh_admin_lessons()

        btns = ttk.Frame(frame)
        btns.pack(fill="x")
        ttk.Button(btns, text="Отмена", command=window.destroy).pack(side="right")
        ttk.Button(btns, text="Сохранить раздел", style="Primary.TButton", command=save).pack(
            side="right", padx=(0, 8)
        )

    # ------------------------------------------------------------------
    # Проверка и оценивание работ преподавателем
    # ------------------------------------------------------------------

    def selected_submission(self) -> dict | None:
        selection = self.submissions_table.selection()
        if not selection:
            messagebox.showinfo("Работы студентов", "Сначала выберите работу в списке.", parent=self.root)
            return None
        return self.submission_paths.get(selection[0])

    def open_selected_submission(self) -> None:
        submission = self.selected_submission()
        if submission is None:
            return
        try:
            stored_file = self.db.get_submission_file(submission["id"])
            if stored_file and stored_file["file_data"] is not None:
                file_name = Path(stored_file["file_name"]).name
                suffix = Path(file_name).suffix
                temporary_folder = Path(tempfile.gettempdir()) / "electronic_textbook"
                temporary_folder.mkdir(parents=True, exist_ok=True)
                path = temporary_folder / f"submission_{submission['id']}_{uuid4().hex}{suffix}"
                path.write_bytes(bytes(stored_file["file_data"]))
            else:
                path = self.resolve_submission_path(submission)
            os.startfile(str(path))
        except Exception as exc:
            messagebox.showerror("Не удалось открыть работу", str(exc), parent=self.root)

    def resolve_submission_path(self, submission: dict) -> Path:
        student_id = submission["student_id"]
        student_folder = self.db.work_dir(student_id).resolve()
        stored_path = Path(submission["relative_path"])
        if stored_path.is_absolute():
            candidates = [stored_path]
        else:
            candidates = [self.db.work_root() / stored_path]
            if (
                len(stored_path.parts) >= 3
                and stored_path.parts[0].casefold() == "student_work"
                and stored_path.parts[1] == str(student_id)
            ):
                candidates.append(self.db.work_root().joinpath(*stored_path.parts[1:]))
            candidates.append(Path(__file__).resolve().parent / stored_path)

        for candidate in candidates:
            resolved = candidate.resolve()
            try:
                resolved.relative_to(student_folder)
            except ValueError:
                continue
            if resolved.is_file():
                return resolved
        raise FileNotFoundError(
            "Файл работы не найден в общей папке студента. "
            "Проверьте сетевую папку и доступ к ней."
        )

    def quick_grade_selected_submission(self, grade: int) -> None:
        submission = self.selected_submission()
        if submission is None:
            return
        try:
            self.db.grade_submission(submission["id"], grade)
        except Exception as exc:
            messagebox.showerror("Не удалось сохранить оценку", str(exc), parent=self.root)
            return
        self.refresh_submissions()

    def grade_selected_submission(self) -> None:
        submission = self.selected_submission()
        if submission is None:
            return
        grade = simpledialog.askinteger(
            "Оценка за практику",
            f"Введите оценку для работы студента {submission['full_name']} (от 2 до 5):",
            parent=self.root,
            minvalue=2,
            maxvalue=5,
        )
        if grade is None:
            return
        try:
            self.db.grade_submission(submission["id"], grade)
        except Exception as exc:
            messagebox.showerror("Не удалось сохранить оценку", str(exc), parent=self.root)
            return
        self.refresh_submissions()
        messagebox.showinfo("Оценка сохранена", f"Работе выставлена оценка {grade}.", parent=self.root)

    def logout(self) -> None:
        self.student = None
        self.show_login()


def main() -> None:
    enable_dpi_awareness()
    root = tk.Tk()
    TextbookApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
