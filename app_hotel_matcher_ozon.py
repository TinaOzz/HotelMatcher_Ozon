# -*- coding: utf-8 -*-
"""
Hotel Matcher Ozon GUI Application
Графический интерфейс для автоматизированного сопоставления отелей и апартаментов:
Ostrovok.ru ➔ Ozon Travel (ozon.ru/travel).
"""

import os
import re
import sys
import threading
import queue
import subprocess
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# Добавляем путь текущей директории для надежного импорта
sys.path.insert(0, os.path.abspath(os.path.dirname(__file__)))
from hotel_matcher_ozon import ExcelProcessorOzon
from review_ozon import ReviewServerManager, build_review_from_excel, load_review_data

def bind_hover(btn, normal_bg, hover_bg, normal_fg=None, hover_fg=None):
    def on_enter(e):
        if str(btn['state']) != 'disabled':
            btn.config(bg=hover_bg)
            if hover_fg:
                btn.config(fg=hover_fg)
    def on_leave(e):
        if str(btn['state']) != 'disabled':
            btn.config(bg=normal_bg)
            if normal_fg:
                btn.config(fg=normal_fg)
    btn.bind('<Enter>', on_enter)
    btn.bind('<Leave>', on_leave)


class HotelMatcherOzonGUI(tk.Tk):
    # Фирменная палитра Ozon & Dark Modern Theme
    BG_APP = "#0A0F1D"
    CONTAINER_BG = "#0F172A"
    HEADER_BG = "#131C31"
    CARD_BG = "#131C31"
    CARD_BORDER = "#1E293B"
    PILL_BG = "#1E293B"
    INPUT_BG = "#090E1A"
    CONSOLE_BG = "#060A14"
    CONSOLE_BORDER = "#1E293B"

    # Текстовые цвета
    TEXT_WHITE = "#FFFFFF"
    TEXT_MAIN = "#F1F5F9"
    TEXT_BLUE = "#38BDF8"
    TEXT_OZON_BLUE = "#005BFF"
    TEXT_MUTED = "#64748B"

    # Кнопки
    BTN_PRIMARY_BG = "#005BFF"
    BTN_PRIMARY_HOVER = "#0043CC"
    BTN_STOP_BG = "#3F1D24"
    BTN_STOP_BORDER = "#7F2D3E"
    BTN_STOP_TEXT = "#FCA5A5"
    BTN_STOP_HOVER = "#52232E"
    BTN_SUCCESS_BG = "#064E3B"
    BTN_SUCCESS_BORDER = "#059669"
    BTN_SUCCESS_TEXT = "#6EE7B7"
    BTN_SUCCESS_HOVER = "#047857"
    BTN_BROWSE_BG = "#1E293B"
    BTN_BROWSE_BORDER = "#334155"
    BTN_BROWSE_TEXT = "#38BDF8"
    BTN_BROWSE_HOVER = "#334155"

    def __init__(self):
        super().__init__()
        self.title("Hotel Matcher • Ostrovok ➔ Ozon Travel")
        self.geometry("1120x840")
        self.minsize(980, 720)

        self.configure(bg=self.BG_APP)

        self.input_file = ""
        self.output_file = ""
        self.processor = None
        self.worker_thread = None
        self._is_paused = False
        self._is_closing = False
        self.review_server = ReviewServerManager()

        self.log_queue = queue.Queue()

        self._setup_style()
        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self._check_log_queue()

    def _setup_style(self):
        self.style = ttk.Style(self)
        self.style.theme_use('clam')

        self.style.configure(".", background=self.BG_APP, foreground=self.TEXT_MAIN, font=("Segoe UI", 10))
        self.style.configure("TFrame", background=self.BG_APP)

        self.style.configure(
            "Ozon.Horizontal.TProgressbar",
            troughcolor=self.INPUT_BG,
            background=self.BTN_PRIMARY_BG,
            bordercolor=self.CARD_BORDER,
            lightcolor=self.TEXT_BLUE,
            darkcolor=self.BTN_PRIMARY_BG,
            borderwidth=1
        )

        self.style.configure(
            "Dark.Vertical.TScrollbar",
            troughcolor=self.CONSOLE_BG,
            background=self.PILL_BG,
            bordercolor=self.CONSOLE_BORDER,
            arrowcolor=self.TEXT_BLUE
        )

    def _build_ui(self):
        window_box = tk.Frame(
            self,
            bg=self.CONTAINER_BG,
            bd=0,
            highlightthickness=1,
            highlightbackground=self.CARD_BORDER
        )
        window_box.pack(fill="both", expand=True, padx=14, pady=12)

        # 1. ШАПКА
        header = tk.Frame(
            window_box,
            bg=self.HEADER_BG,
            height=64,
            bd=0,
            highlightthickness=1,
            highlightbackground=self.CARD_BORDER
        )
        header.pack(fill="x", padx=16, pady=(16, 12))
        header.pack_propagate(False)

        header_left = tk.Frame(header, bg=self.HEADER_BG)
        header_left.pack(side="left", fill="y", padx=16)

        icon_badge = tk.Label(
            header_left,
            text="OZON",
            font=("Segoe UI", 11, "bold"),
            bg="#005BFF",
            fg="#FFFFFF",
            padx=8,
            pady=2
        )
        icon_badge.pack(side="left", pady=14)

        title_box = tk.Frame(header_left, bg=self.HEADER_BG)
        title_box.pack(side="left", padx=12, pady=10)

        title_lbl = tk.Label(
            title_box,
            text="Hotel Matcher Ozon Travel",
            font=("Segoe UI", 14, "bold"),
            bg=self.HEADER_BG,
            fg=self.TEXT_WHITE
        )
        title_lbl.pack(anchor="w")

        sub_lbl = tk.Label(
            title_box,
            text="Автоматический поиск и верификация: Ostrovok ➔ Ozon Travel",
            font=("Segoe UI", 9),
            bg=self.HEADER_BG,
            fg=self.TEXT_MUTED
        )
        sub_lbl.pack(anchor="w")

        # Правый бейдж
        header_right = tk.Frame(header, bg=self.HEADER_BG)
        header_right.pack(side="right", fill="y", padx=16)

        status_pill = tk.Label(
            header_right,
            text="v1.0 • Плейрайт + Фото + Адрес + Карта",
            font=("Segoe UI", 9, "bold"),
            bg=self.PILL_BG,
            fg=self.TEXT_BLUE,
            padx=10,
            pady=4,
            bd=0,
            highlightthickness=1,
            highlightbackground=self.CARD_BORDER
        )
        status_pill.pack(side="right", pady=16)

        # 2. ПАМЯТКА ПО СТРОКАМ И ПРАВИЛАМ
        info_banner = tk.Frame(
            window_box,
            bg="#0D1E38",
            bd=0,
            highlightthickness=1,
            highlightbackground="#1E3A8A"
        )
        info_banner.pack(fill="x", padx=16, pady=(0, 12))

        banner_lbl = tk.Label(
            info_banner,
            text="📌 Важно: Все строки таблицы сохраняются строго на своих позициях. Дубликаты помечаются 'Копия' (серый цвет).\n"
                 "Поиск полного совпадения по всем странам (ФОТО, точный адрес/карта, название). При матче заполняются url_ozon, hotel_name, FullAddress.",
            font=("Segoe UI", 9),
            bg="#0D1E38",
            fg="#BAE6FD",
            justify="left",
            padx=12,
            pady=8
        )
        banner_lbl.pack(anchor="w")

        # 3. ВЫБОР ФАЙЛА
        file_card = tk.Frame(
            window_box,
            bg=self.CARD_BG,
            bd=0,
            highlightthickness=1,
            highlightbackground=self.CARD_BORDER
        )
        file_card.pack(fill="x", padx=16, pady=(0, 12))

        file_inner = tk.Frame(file_card, bg=self.CARD_BG)
        file_inner.pack(fill="x", padx=16, pady=12)

        file_label = tk.Label(
            file_inner,
            text="Excel файл для обработки (с колонками 'master_id' и/или 'ссылка на Островок'):",
            font=("Segoe UI", 10, "bold"),
            bg=self.CARD_BG,
            fg=self.TEXT_WHITE
        )
        file_label.pack(anchor="w", pady=(0, 6))

        file_row = tk.Frame(file_inner, bg=self.CARD_BG)
        file_row.pack(fill="x")

        self.file_entry = tk.Entry(
            file_row,
            font=("Segoe UI", 10),
            bg=self.INPUT_BG,
            fg=self.TEXT_MAIN,
            insertbackground=self.TEXT_BLUE,
            bd=0,
            highlightthickness=1,
            highlightbackground=self.CARD_BORDER
        )
        self.file_entry.pack(side="left", fill="x", expand=True, ipady=6, padx=(0, 10))

        browse_btn = tk.Button(
            file_row,
            text="📂 Выбрать файл...",
            font=("Segoe UI", 9, "bold"),
            bg=self.BTN_BROWSE_BG,
            fg=self.BTN_BROWSE_TEXT,
            activebackground=self.BTN_BROWSE_HOVER,
            activeforeground=self.TEXT_WHITE,
            bd=0,
            highlightthickness=1,
            highlightbackground=self.BTN_BROWSE_BORDER,
            padx=14,
            pady=5,
            cursor="hand2",
            command=self._on_browse_file
        )
        browse_btn.pack(side="left")
        bind_hover(browse_btn, self.BTN_BROWSE_BG, self.BTN_BROWSE_HOVER)

        # 4. КАРТОЧКИ СТАТИСТИКИ (KPI)
        stats_frame = tk.Frame(window_box, bg=self.CONTAINER_BG)
        stats_frame.pack(fill="x", padx=16, pady=(0, 12))

        self.kpi_labels = {}
        kpi_configs = [
            ("total", "Всего строк", "0", self.TEXT_WHITE),
            ("processed", "Обработано", "0", self.TEXT_BLUE),
            ("matched", "Найдено (Матч)", "0", "#4ADE80"),
            ("not_found", "Нет на Ozon", "0", "#F87171"),
            ("duplicate", "Копий (Дубликатов)", "0", "#FBBF24")
        ]

        for idx, (key, title, default_val, text_color) in enumerate(kpi_configs):
            card = tk.Frame(
                stats_frame,
                bg=self.CARD_BG,
                bd=0,
                highlightthickness=1,
                highlightbackground=self.CARD_BORDER
            )
            card.pack(side="left", fill="both", expand=True, padx=(0 if idx == 0 else 6, 0))

            lbl_t = tk.Label(
                card,
                text=title,
                font=("Segoe UI", 8, "bold"),
                bg=self.CARD_BG,
                fg=self.TEXT_MUTED
            )
            lbl_t.pack(anchor="w", padx=12, pady=(10, 2))

            lbl_v = tk.Label(
                card,
                text=default_val,
                font=("Segoe UI", 16, "bold"),
                bg=self.CARD_BG,
                fg=text_color
            )
            lbl_v.pack(anchor="w", padx=12, pady=(0, 10))
            self.kpi_labels[key] = lbl_v

        # 5. ПАНЕЛЬ УПРАВЛЕНИЯ И ПРОГРЕСС
        control_card = tk.Frame(
            window_box,
            bg=self.CARD_BG,
            bd=0,
            highlightthickness=1,
            highlightbackground=self.CARD_BORDER
        )
        control_card.pack(fill="x", padx=16, pady=(0, 12))

        control_inner = tk.Frame(control_card, bg=self.CARD_BG)
        control_inner.pack(fill="x", padx=16, pady=12)

        # Кнопки
        btn_row = tk.Frame(control_inner, bg=self.CARD_BG)
        btn_row.pack(fill="x", pady=(0, 10))

        self.btn_start = tk.Button(
            btn_row,
            text="▶  Начать сопоставление",
            font=("Segoe UI", 10, "bold"),
            bg=self.BTN_PRIMARY_BG,
            fg=self.TEXT_WHITE,
            activebackground=self.BTN_PRIMARY_HOVER,
            activeforeground=self.TEXT_WHITE,
            bd=0,
            padx=18,
            pady=7,
            cursor="hand2",
            command=self._on_start_processing
        )
        self.btn_start.pack(side="left", padx=(0, 10))
        bind_hover(self.btn_start, self.BTN_PRIMARY_BG, self.BTN_PRIMARY_HOVER)

        self.btn_stop = tk.Button(
            btn_row,
            text="⏹  Остановить",
            font=("Segoe UI", 10, "bold"),
            bg=self.BTN_STOP_BG,
            fg=self.BTN_STOP_TEXT,
            activebackground=self.BTN_STOP_HOVER,
            activeforeground=self.BTN_STOP_TEXT,
            bd=0,
            highlightthickness=1,
            highlightbackground=self.BTN_STOP_BORDER,
            padx=16,
            pady=7,
            state="disabled",
            cursor="hand2",
            command=self._on_stop_processing
        )
        self.btn_stop.pack(side="left", padx=(0, 10))
        bind_hover(self.btn_stop, self.BTN_STOP_BG, self.BTN_STOP_HOVER)

        self.btn_pause_resume = tk.Button(
            btn_row,
            text="⏸  Пауза",
            font=("Segoe UI", 10, "bold"),
            bg=self.BTN_BROWSE_BG,
            fg="#FBBF24",
            activebackground=self.BTN_BROWSE_HOVER,
            activeforeground=self.TEXT_WHITE,
            bd=0,
            highlightthickness=1,
            highlightbackground=self.BTN_BROWSE_BORDER,
            padx=16,
            pady=7,
            state="disabled",
            cursor="hand2",
            command=self._on_toggle_pause
        )
        self.btn_pause_resume.pack(side="left", padx=(0, 10))
        bind_hover(self.btn_pause_resume, self.BTN_BROWSE_BG, self.BTN_BROWSE_HOVER)

        self.btn_open_result = tk.Button(
            btn_row,
            text="📊  Открыть результат в Excel",
            font=("Segoe UI", 10, "bold"),
            bg=self.BTN_SUCCESS_BG,
            fg=self.BTN_SUCCESS_TEXT,
            activebackground=self.BTN_SUCCESS_HOVER,
            activeforeground=self.TEXT_WHITE,
            bd=0,
            highlightthickness=1,
            highlightbackground=self.BTN_SUCCESS_BORDER,
            padx=16,
            pady=7,
            state="disabled",
            cursor="hand2",
            command=self._on_open_result
        )
        self.btn_open_result.pack(side="left", padx=(0, 10))
        bind_hover(self.btn_open_result, self.BTN_SUCCESS_BG, self.BTN_SUCCESS_HOVER)

        self.btn_open_review = tk.Button(
            btn_row,
            text="🔍  Проверить в Chrome",
            font=("Segoe UI", 10, "bold"),
            bg=self.BTN_BROWSE_BG,
            fg=self.TEXT_BLUE,
            activebackground=self.BTN_BROWSE_HOVER,
            activeforeground=self.TEXT_WHITE,
            bd=0,
            highlightthickness=1,
            highlightbackground=self.BTN_BROWSE_BORDER,
            padx=16,
            pady=7,
            cursor="hand2",
            command=self._on_open_review
        )
        self.btn_open_review.pack(side="left")
        bind_hover(self.btn_open_review, self.BTN_BROWSE_BG, self.BTN_BROWSE_HOVER)

        # Прогрессбар
        prog_header = tk.Frame(control_inner, bg=self.CARD_BG)
        prog_header.pack(fill="x", pady=(4, 4))

        self.status_text_lbl = tk.Label(
            prog_header,
            text="Готов к работе",
            font=("Segoe UI", 9),
            bg=self.CARD_BG,
            fg=self.TEXT_MAIN
        )
        self.status_text_lbl.pack(side="left")

        self.status_percent_lbl = tk.Label(
            prog_header,
            text="0%",
            font=("Segoe UI", 9, "bold"),
            bg=self.CARD_BG,
            fg=self.TEXT_BLUE
        )
        self.status_percent_lbl.pack(side="right")

        self.progress_bar = ttk.Progressbar(
            control_inner,
            style="Ozon.Horizontal.TProgressbar",
            mode="determinate"
        )
        self.progress_bar.pack(fill="x", pady=(0, 4))

        # 6. КОНСОЛЬ ЛОГОВ
        log_card = tk.Frame(
            window_box,
            bg=self.CARD_BG,
            bd=0,
            highlightthickness=1,
            highlightbackground=self.CARD_BORDER
        )
        log_card.pack(fill="both", expand=True, padx=16, pady=(0, 16))

        log_header = tk.Frame(log_card, bg=self.CARD_BG)
        log_header.pack(fill="x", padx=16, pady=(10, 6))

        log_title = tk.Label(
            log_header,
            text="Журнал операций (Live Logs):",
            font=("Segoe UI", 10, "bold"),
            bg=self.CARD_BG,
            fg=self.TEXT_WHITE
        )
        log_title.pack(side="left")

        btn_clear = tk.Button(
            log_header,
            text="Очистить",
            font=("Segoe UI", 8),
            bg=self.CARD_BG,
            fg=self.TEXT_MUTED,
            activebackground=self.CARD_BG,
            activeforeground=self.TEXT_WHITE,
            bd=0,
            cursor="hand2",
            command=self._clear_logs
        )
        btn_clear.pack(side="right")

        console_frame = tk.Frame(
            log_card,
            bg=self.CONSOLE_BG,
            bd=0,
            highlightthickness=1,
            highlightbackground=self.CONSOLE_BORDER
        )
        console_frame.pack(fill="both", expand=True, padx=16, pady=(0, 14))

        scrollbar = ttk.Scrollbar(console_frame, style="Dark.Vertical.TScrollbar")
        scrollbar.pack(side="right", fill="y")

        self.log_text = tk.Text(
            console_frame,
            bg=self.CONSOLE_BG,
            fg="#CBD5E1",
            font=("Consolas", 9),
            bd=0,
            padx=10,
            pady=8,
            wrap="word",
            yscrollcommand=scrollbar.set
        )
        self.log_text.pack(side="left", fill="both", expand=True)
        scrollbar.config(command=self.log_text.yview)

        # Теги подсветки логов
        self.log_text.tag_config("match", foreground="#4ADE80", font=("Consolas", 9, "bold"))
        self.log_text.tag_config("not_found", foreground="#F87171")
        self.log_text.tag_config("duplicate", foreground="#FBBF24")
        self.log_text.tag_config("info", foreground="#38BDF8")
        self.log_text.tag_config("error", foreground="#EF4444", font=("Consolas", 9, "bold"))

    def _on_browse_file(self):
        file_path = filedialog.askopenfilename(
            title="Выберите Excel файл для сверки",
            filetypes=[("Excel Files", "*.xlsx")]
        )
        if file_path:
            self.input_file = file_path
            self.file_entry.delete(0, tk.END)
            self.file_entry.insert(0, file_path)
            self._add_log(f"Выбран файл: {file_path}", "info")

    def _clear_logs(self):
        self.log_text.delete("1.0", tk.END)

    def _add_log(self, msg, tag=None):
        self.log_queue.put((msg, tag))

    def _check_log_queue(self):
        while not self.log_queue.empty():
            msg, tag = self.log_queue.get_nowait()
            if not tag:
                if "✅ МАТЧ" in msg:
                    tag = "match"
                elif "❌ Не найден" in msg:
                    tag = "not_found"
                elif "ДУБЛИКАТ" in msg or "Копия" in msg:
                    tag = "duplicate"
                elif "❌" in msg or "Ошибка" in msg:
                    tag = "error"
                elif "🔎" in msg or "📋" in msg or "📂" in msg or "💾" in msg:
                    tag = "info"

            self.log_text.insert(tk.END, msg + "\n", tag)
            self.log_text.see(tk.END)
        self.after(100, self._check_log_queue)

    def _safe_after(self, fn, *args):
        if self._is_closing:
            return
        try:
            self.after(0, fn, *args)
        except tk.TclError:
            pass

    def _on_start_processing(self):
        path = self.file_entry.get().strip()
        if not path or not os.path.exists(path):
            messagebox.showerror("Ошибка", "Пожалуйста, выберите существующий Excel файл!")
            return

        self.input_file = path
        self._is_paused = False
        self.btn_start.config(state="disabled")
        self.btn_stop.config(state="normal")
        self.btn_pause_resume.config(state="normal", text="⏸  Пауза", fg="#FBBF24")
        self.btn_open_result.config(state="disabled")

        # Сброс счетчиков KPI
        self._cnt_matched = 0
        self._cnt_not_found = 0
        self._cnt_duplicate = 0
        for k in self.kpi_labels:
            self.kpi_labels[k].config(text="0")
        self.progress_bar['value'] = 0
        self.status_percent_lbl.config(text="0%")
        self.status_text_lbl.config(text="Инициализация сопоставления...")

        self.processor = ExcelProcessorOzon(
            log_callback=self._log_from_thread,
            progress_callback=self._progress_from_thread,
            pause_callback=self._pause_from_thread
        )

        self.worker_thread = threading.Thread(target=self._run_worker, daemon=True)
        self.worker_thread.start()

    def _run_worker(self):
        try:
            ok, output_path = self.processor.process_file(self.input_file)
            if ok and output_path:
                self.output_file = output_path
                self._safe_after(self._on_processing_finished, True, output_path)
            else:
                self._safe_after(self._on_processing_finished, False, None)
        except Exception as e:
            self._add_log(f"❌ Критическая ошибка: {e}", "error")
            self._safe_after(self._on_processing_finished, False, None)

    def _on_processing_finished(self, success, output_path):
        self._is_paused = False
        self.btn_start.config(state="normal")
        self.btn_stop.config(state="disabled")
        self.btn_pause_resume.config(state="disabled", text="⏸  Пауза", fg="#FBBF24")

        if success and output_path and os.path.exists(output_path):
            self.btn_open_result.config(state="normal")
            self.status_text_lbl.config(text="Обработка успешно завершена!")
            messagebox.showinfo("Готово", f"Сопоставление успешно завершено!\n\nРезультат сохранен в:\n{output_path}")
        else:
            self.status_text_lbl.config(text="Обработка завершена с ошибками или прервана.")

    def _on_toggle_pause(self):
        if not self.processor:
            return
        if not self._is_paused:
            self._is_paused = True
            self.btn_pause_resume.config(text="▶  Продолжить", fg="#4ADE80")
            self.status_text_lbl.config(text="Пауза...")
            self.processor.pause("Пауза по запросу пользователя")
        else:
            self._is_paused = False
            self.btn_pause_resume.config(text="⏸  Пауза", fg="#FBBF24")
            self.status_text_lbl.config(text="Возобновление работы...")
            self.processor.resume()

    def _pause_from_thread(self, reason):
        self._safe_after(self._on_paused_ui, reason)

    def _on_paused_ui(self, reason):
        self._is_paused = True
        self.btn_pause_resume.config(state="normal", text="▶  Продолжить", fg="#4ADE80")
        self.status_text_lbl.config(text=f"Пауза: {reason[:65]}")
        messagebox.showwarning(
            "Пауза обработки",
            f"{reason}\n\nПромежуточные результаты уже сохранены в Excel.\n"
            "Смените VPN/IP или пройдите проверку в браузере, затем нажмите «▶ Продолжить»."
        )

    def _on_stop_processing(self):
        if self.processor:
            self.processor.cancel()
            self.btn_stop.config(state="disabled")
            self.btn_pause_resume.config(state="disabled")
            self.status_text_lbl.config(text="Остановка по запросу пользователя...")

    def _on_close(self):
        self._is_closing = True
        try:
            self.review_server.stop()
        except Exception:
            pass
        if self.processor:
            self.processor.cancel()
        if self.worker_thread and self.worker_thread.is_alive():
            self.worker_thread.join(timeout=1.5)
        self.destroy()

    def _on_open_review(self):
        target_path = self.output_file if (self.output_file and os.path.exists(self.output_file)) else self.file_entry.get().strip()
        if not target_path or not os.path.exists(target_path):
            messagebox.showwarning("Предупреждение", "Сначала выберите Excel файл (или дождитесь завершения обработки).")
            return
        self.btn_open_review.config(state="disabled", text="⏳  Подготовка...")
        self.status_text_lbl.config(text="Подготовка перепроверки в Chrome...")

        def _worker():
            try:
                data = load_review_data(target_path)
                items = (data or {}).get("items") or []
                if not items:
                    items, _ = build_review_from_excel(target_path, log_callback=self._log_from_thread)
                if not items:
                    self._safe_after(lambda: messagebox.showinfo("Перепроверка", "В файле не найдено строк со статусом «Нет на Ozon» или пустой ссылкой."))
                    return
                url = self.review_server.start_and_open(target_path, items)
                self._log_from_thread(f"🌐 Окно быстрой перепроверки открыто в браузере: {url} (строк: {len(items)})")
            except Exception as e:
                self._log_from_thread(f"❌ Ошибка запуска перепроверки: {e}")
                self._safe_after(lambda err=str(e): messagebox.showerror("Ошибка", f"Не удалось открыть перепроверку:\n{err}"))
            finally:
                self._safe_after(lambda: (
                    self.btn_open_review.config(state="normal", text="🔍  Проверить в Chrome"),
                    self.status_text_lbl.config(text="Готов к работе")
                ))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_open_result(self):
        if self.output_file and os.path.exists(self.output_file):
            try:
                os.startfile(self.output_file)
            except Exception as e:
                messagebox.showerror("Ошибка", f"Не удалось открыть файл: {e}")
        else:
            messagebox.showwarning("Предупреждение", "Файл результата еще не создан.")

    def _increment_kpi_ui(self, key):
        if key == 'matched':
            self._cnt_matched += 1
            self.kpi_labels['matched'].config(text=str(self._cnt_matched))
        elif key == 'not_found':
            self._cnt_not_found += 1
            self.kpi_labels['not_found'].config(text=str(self._cnt_not_found))
        elif key == 'duplicate':
            self._cnt_duplicate += 1
            self.kpi_labels['duplicate'].config(text=str(self._cnt_duplicate))

    def _log_from_thread(self, msg):
        self._add_log(msg)
        if "✅ МАТЧ:" in msg:
            self._safe_after(self._increment_kpi_ui, 'matched')
        elif "❌ Не найден" in msg or "Ошибка загрузки данных Островка" in msg:
            self._safe_after(self._increment_kpi_ui, 'not_found')
        elif "ДУБЛИКАТ (Копия)" in msg:
            self._safe_after(self._increment_kpi_ui, 'duplicate')
        if "ИТОГИ: Всего=" in msg:
            m = re.search(r'Всего=(\d+),\s*Совпадений=(\d+),\s*Нет на Ozon=(\d+),\s*Копий=(\d+)', msg)
            if m:
                tot, matched, not_f, dup = m.groups()
                self._safe_after(self._update_kpi, tot, tot, matched, not_f, dup)

    def _progress_from_thread(self, current, total, status_text):
        self._safe_after(self._update_progress_ui, current, total, status_text)

    def _update_progress_ui(self, current, total, status_text):
        if total > 0:
            pct = int((current / total) * 100)
            self.progress_bar['value'] = pct
            self.status_percent_lbl.config(text=f"{pct}%")
            self.status_text_lbl.config(text=status_text)
            self.kpi_labels['total'].config(text=str(total))
            self.kpi_labels['processed'].config(text=str(current))

    def _update_kpi(self, total, processed, matched, not_found, duplicate):
        self.kpi_labels['total'].config(text=str(total))
        self.kpi_labels['processed'].config(text=str(processed))
        self.kpi_labels['matched'].config(text=str(matched))
        self.kpi_labels['not_found'].config(text=str(not_found))
        self.kpi_labels['duplicate'].config(text=str(duplicate))


def launch_gui():
    app = HotelMatcherOzonGUI()
    app.mainloop()

if __name__ == '__main__':
    launch_gui()
