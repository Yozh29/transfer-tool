#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Программа для переноса заказов в отдельную поставку.
Версия: 6.0 

"""

import tkinter as tk
from tkinter import ttk, messagebox
import pandas as pd
import requests
import json
import os
import sys
from datetime import datetime, timedelta
import threading
import time


# ─────────────────────────────────────────────────────────────
# Конфигурация
# ─────────────────────────────────────────────────────────────
API_BASE = "https://marketplace-api.wildberries.ru"   

API_URLS = {
    "supplies":             f"{API_BASE}/api/v3/supplies",
    "orders":               f"{API_BASE}/api/v3/orders",
    "marketplace_orders":   f"{API_BASE}/api/marketplace/v3/orders",
    "supply_order_ids":     f"{API_BASE}/api/marketplace/v3/supplies/{{}}/order-ids",
    "add_orders_to_supply": f"{API_BASE}/api/marketplace/v3/supplies/{{}}/orders",
}

CONFIG_FILE = "config.json"                 # здесь хранится токен
NOMENCLATURE_FILE = "Номенклатура.xlsx"     # Excel с артикулами

# Защита от 429
REQUEST_DELAY = 0.3
# Максимум заказов в одном PATCH-запросе
MAX_ORDERS_PER_BATCH = 100


class TransferApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Перенос заказов в новую поставку")
        self.root.geometry("900x800")

        # Путь к папке с программой (работает и для .py, и для .exe)
        if getattr(sys, 'frozen', False):
            self.app_path = os.path.dirname(sys.executable)
        else:
            self.app_path = os.path.dirname(os.path.abspath(__file__))

        self.config_file = os.path.join(self.app_path, CONFIG_FILE)

        # Токен НЕ в коде. Загружаем из config.json или пусто.
        self.token = self.load_token()
        self.update_headers()

        self.last_request_time = 0

        self.supplies = []
        self.selected_supply = None
        self.nomenclature = set()
        self.days_filter = 30

        self.create_widgets()
        self.root.after(500, self.initialize_data)

    # ─────────── безопасные запросы ───────────
    def safe_request(self, method, url, **kwargs):
        max_retries = 5
        for attempt in range(max_retries):
            elapsed = time.time() - self.last_request_time
            if elapsed < REQUEST_DELAY:
                time.sleep(REQUEST_DELAY - elapsed)

            try:
                if method == 'get':
                    response = requests.get(
                        url, headers=self.headers,
                        timeout=kwargs.get('timeout', 15),
                        params=kwargs.get('params'))
                elif method == 'post':
                    response = requests.post(
                        url, headers=self.headers,
                        timeout=kwargs.get('timeout', 15),
                        json=kwargs.get('json'))
                elif method == 'patch':
                    response = requests.patch(
                        url, headers=self.headers,
                        timeout=kwargs.get('timeout', 15),
                        json=kwargs.get('json'))
                else:
                    return None

                self.last_request_time = time.time()

                if response.status_code != 429:
                    return response

                wait_time = (attempt + 1) * 2
                self.add_log(f"⚠️ Слишком много запросов (429). Пауза {wait_time} сек...")
                self.root.after(0, lambda w=wait_time: self.update_status(
                    f"Пауза {w} сек (ограничение API)..."))
                time.sleep(wait_time)

            except requests.exceptions.Timeout:
                if attempt < max_retries - 1:
                    self.add_log(f"⚠️ Таймаут. Повтор {attempt + 2}/{max_retries}...")
                    time.sleep(1)
                else:
                    raise
            except Exception as e:
                if attempt < max_retries - 1:
                    self.add_log(f"⚠️ Ошибка: {str(e)[:50]}. Повтор {attempt + 2}/{max_retries}...")
                    time.sleep(1)
                else:
                    raise
        return None

    # ─────────── токен ───────────
    def load_token(self):
        try:
            if os.path.exists(self.config_file):
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    return json.load(f).get("token", "") or ""
        except Exception:
            pass
        return ""

    def save_token(self, token):
        try:
            with open(self.config_file, 'w', encoding='utf-8') as f:
                json.dump(
                    {"token": token,
                     "saved_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")},
                    f, ensure_ascii=False, indent=2)
            return True
        except Exception:
            return False

    def update_headers(self):
        self.headers = {
            "Authorization": f"Bearer {self.token}",
            "Content-Type": "application/json",
            "Accept": "application/json",
        }

    # ─────────── стартовая инициализация ───────────
    def initialize_data(self):
        self.load_nomenclature()
        self.test_api_connection()
        self.load_supplies()

    # ─────────── интерфейс ───────────
    def create_widgets(self):
        # Заголовок
        title_frame = tk.Frame(self.root, bg="#4CAF50", height=50)
        title_frame.pack(fill="x")
        title_frame.pack_propagate(False)
        tk.Label(
            title_frame,
            text="Перенос заказов в новую поставку",
            font=("Arial", 14, "bold"), bg="#4CAF50", fg="white"
        ).pack(expand=True)

        main_container = tk.Frame(self.root)
        main_container.pack(fill="both", expand=True, padx=15, pady=10)

        # ── Настройки API ──
        token_group = tk.LabelFrame(
            main_container, text="Настройки API",
            font=("Arial", 10, "bold"), padx=10, pady=8)
        token_group.pack(fill="x", pady=(0, 10))

        token_frame = tk.Frame(token_group)
        token_frame.pack(fill="x")

        tk.Label(token_frame, text="Токен:", font=("Arial", 9)).pack(side="left", padx=(0, 5))

        self.token_var = tk.StringVar(value=self.token)
        self.token_entry = tk.Entry(
            token_frame, textvariable=self.token_var,
            width=65, font=("Consolas", 8), show="•")
        self.token_entry.pack(side="left", fill="x", expand=True, padx=(0, 5))

        btn_frame = tk.Frame(token_frame)
        btn_frame.pack(side="right")
        tk.Button(btn_frame, text="💾 Сохранить", command=self.save_token_action,
                  bg="#4CAF50", fg="white", font=("Arial", 7), padx=6).pack(side="left", padx=2)
        tk.Button(btn_frame, text="🔄 Сбросить", command=self.reset_token_action,
                  bg="#FF9800", fg="white", font=("Arial", 7), padx=6).pack(side="left", padx=2)
        tk.Button(btn_frame, text="📋 Вставить", command=self.paste_token_action,
                  bg="#2196F3", fg="white", font=("Arial", 7), padx=6).pack(side="left", padx=2)
        tk.Button(btn_frame, text="👁 Показать", command=self.toggle_token_visibility,
                  bg="#607D8B", fg="white", font=("Arial", 7), padx=6).pack(side="left", padx=2)

        self.token_status_label = tk.Label(
            token_group, text="", font=("Arial", 7), fg="gray")
        self.token_status_label.pack(fill="x", pady=(5, 0))
        self.update_token_status()

        # ── Выбор поставки ──
        supply_group = tk.LabelFrame(
            main_container, text="Выбор поставки",
            font=("Arial", 11, "bold"), padx=10, pady=10)
        supply_group.pack(fill="x", pady=(0, 10))

        combo_frame = tk.Frame(supply_group)
        combo_frame.pack(fill="x", pady=(0, 5))
        tk.Label(combo_frame, text="Поставка:", font=("Arial", 10)).pack(
            side="left", padx=(0, 10))
        self.supply_combo = ttk.Combobox(combo_frame, width=60, state="readonly")
        self.supply_combo.pack(side="left", fill="x", expand=True)
        self.supply_combo.bind("<<ComboboxSelected>>", self.on_supply_selected)

        filter_frame = tk.Frame(supply_group)
        filter_frame.pack(fill="x", pady=(10, 0))
        tk.Label(filter_frame, text="Показывать поставки за последние:",
                 font=("Arial", 10)).pack(side="left", padx=(0, 5))
        self.days_var = tk.StringVar(value="30")
        tk.Spinbox(filter_frame, from_=1, to=365, textvariable=self.days_var,
                   width=5, font=("Arial", 10)).pack(side="left", padx=(0, 5))
        tk.Label(filter_frame, text="дней", font=("Arial", 10)).pack(
            side="left", padx=(0, 20))

        tk.Button(
            filter_frame, text="🔄 Обновить список",
            command=lambda: threading.Thread(
                target=self.load_supplies, daemon=True).start(),
            bg="#2196F3", fg="white", font=("Arial", 9), padx=15,
        ).pack(side="left", padx=(0, 10))

        tk.Button(
            filter_frame, text="🔧 Проверить API",
            command=lambda: threading.Thread(
                target=self.test_api_connection, daemon=True).start(),
            bg="#FF9800", fg="white", font=("Arial", 9), padx=15,
        ).pack(side="left")

        self.supply_info_label = tk.Label(
            supply_group, text="", font=("Arial", 9), fg="blue",
            wraplength=800, justify="left")
        self.supply_info_label.pack(fill="x", pady=(10, 0))

        # ── Заказы ──
        orders_group = tk.LabelFrame(
            main_container, text="Заказы в поставке",
            font=("Arial", 11, "bold"), padx=10, pady=10)
        orders_group.pack(fill="both", expand=True, pady=(0, 10))

        text_frame = tk.Frame(orders_group)
        text_frame.pack(fill="both", expand=True)
        self.orders_text = tk.Text(text_frame, height=12, font=("Consolas", 9), wrap="word")
        self.orders_text.pack(side="left", fill="both", expand=True)
        sb = tk.Scrollbar(text_frame, command=self.orders_text.yview)
        sb.pack(side="right", fill="y")
        self.orders_text.config(yscrollcommand=sb.set)

        # ── Кнопка переноса ──
        self.transfer_btn = tk.Button(
            main_container,
            text="📦 ПЕРЕНЕСТИ ЗАКАЗЫ В НОВУЮ ПОСТАВКУ",
            command=self.transfer_orders, state="disabled",
            bg="#4CAF50", fg="white", font=("Arial", 13, "bold"),
            padx=20, pady=12, height=2, cursor="hand2")
        self.transfer_btn.pack(fill="x", pady=(0, 10))

        self.progress = ttk.Progressbar(main_container, mode="indeterminate", length=400)
        self.progress.pack(fill="x", pady=(0, 10))

        self.status_label = tk.Label(main_container, text="Готов к работе",
                                     font=("Arial", 9), fg="gray", wraplength=800)
        self.status_label.pack(fill="x", pady=(0, 5))

        # ── Лог ──
        log_group = tk.LabelFrame(main_container, text="Лог операций",
                                  font=("Arial", 10, "bold"), padx=10, pady=10)
        log_group.pack(fill="both", expand=True)
        log_frame = tk.Frame(log_group)
        log_frame.pack(fill="both", expand=True)
        self.log_text = tk.Text(log_frame, height=5, font=("Consolas", 8), wrap="word")
        self.log_text.pack(side="left", fill="both", expand=True)
        lsb = tk.Scrollbar(log_frame, command=self.log_text.yview)
        lsb.pack(side="right", fill="y")
        self.log_text.config(yscrollcommand=lsb.set, state="disabled")
        self.log_text.tag_config("error", foreground="red")

    # ─────────── токен: действия ───────────
    def update_token_status(self):
        try:
            if os.path.exists(self.config_file):
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    cfg = json.load(f)
                if cfg.get("token"):
                    self.token_status_label.config(
                        text=f"✅ Токен сохранён: {cfg.get('saved_at', '')}")
                    return
            self.token_status_label.config(text="Токен не задан")
        except Exception:
            self.token_status_label.config(text="Токен не задан")

    def save_token_action(self):
        tok = self.token_var.get().strip()
        if not tok:
            messagebox.showerror("Ошибка", "Введите токен!")
            return
        self.token = tok
        self.update_headers()
        if self.save_token(tok):
            self.update_token_status()
            self.add_log("✅ Токен сохранён в config.json")
        else:
            messagebox.showerror("Ошибка", "Не удалось записать config.json")

    def reset_token_action(self):
        if not messagebox.askyesno("Подтверждение", "Удалить сохранённый токен?"):
            return
        self.token = ""
        self.token_var.set("")
        self.update_headers()
        if os.path.exists(self.config_file):
            try:
                os.remove(self.config_file)
            except Exception:
                pass
        self.update_token_status()
        self.add_log("🔄 Токен сброшен")

    def paste_token_action(self):
        try:
            clip = self.root.clipboard_get()
            if clip and len(clip) > 20:
                self.token_var.set(clip.strip())
                self.add_log("📋 Токен вставлен из буфера обмена")
        except Exception:
            messagebox.showerror("Ошибка", "Не удалось прочитать буфер обмена")

    def toggle_token_visibility(self):
        self.token_entry.config(show="" if self.token_entry.cget("show") else "•")

    # ─────────── лог / статус ───────────
    def add_log(self, message, error=False):
        def _add():
            self.log_text.config(state="normal")
            ts = datetime.now().strftime("%H:%M:%S")
            tag = "error" if error else None
            self.log_text.insert("end", f"[{ts}] {message}\n", tag)
            self.log_text.see("end")
            self.log_text.config(state="disabled")
        if threading.current_thread() != threading.main_thread():
            self.root.after(0, _add)
        else:
            _add()

    def update_status(self, message, error=False):
        def _upd():
            self.status_label.config(text=message, fg="red" if error else "blue")
        if threading.current_thread() != threading.main_thread():
            self.root.after(0, _upd)
        else:
            _upd()

    # ─────────── номенклатура ───────────
    def _find_nomenclature(self):
        """
        Ищем файл Номенклатура.xlsx в разумных местах.
        Без привязки к папкам клиента.
        """
        candidates = [
            os.path.join(self.app_path, "data", NOMENCLATURE_FILE),
            os.path.join(self.app_path, NOMENCLATURE_FILE),
            os.path.join(os.getcwd(), "data", NOMENCLATURE_FILE),
            os.path.join(os.getcwd(), NOMENCLATURE_FILE),
            os.path.join(os.path.expanduser("~"), "Desktop", NOMENCLATURE_FILE),
        ]
        for p in candidates:
            if os.path.exists(p):
                return p
        return None

    def load_nomenclature(self):
        try:
            self.add_log("Загрузка номенклатуры...")
            path = self._find_nomenclature()
            if not path:
                self.add_log(
                    f"⚠️ {NOMENCLATURE_FILE} не найден. "
                    f"Положите файл в папку data/ или рядом со скриптом.",
                    error=True)
                return
            df = pd.read_excel(path)
            if df.empty or len(df.columns) == 0:
                self.add_log("⚠️ Файл номенклатуры пустой", error=True)
                return
            first_col = df.columns[0]
            self.nomenclature = set(str(x).strip() for x in df[first_col].dropna())
            self.add_log(f"✅ Загружено {len(self.nomenclature)} артикулов "
                         f"из {os.path.basename(path)}")
        except Exception as e:
            self.add_log(f"❌ Ошибка загрузки номенклатуры: {str(e)}", error=True)

    # ─────────── API: проверка ───────────
    def test_api_connection(self):
        self.update_headers()
        self.add_log("=" * 50)
        self.add_log("ПРОВЕРКА ПОДКЛЮЧЕНИЯ К API")
        try:
            r = self.safe_request("get", API_URLS["supplies"],
                                  params={"limit": 5, "next": 0}, timeout=10)
            if r and r.status_code == 200:
                self.add_log(f"✅ API работает. Поставок в ответе: "
                             f"{len(r.json().get('supplies', []))}")
            elif r and r.status_code == 401:
                self.add_log("❌ Ошибка авторизации! Проверьте токен", error=True)
            else:
                self.add_log(f"❌ Ошибка API: "
                             f"{r.status_code if r else 'нет ответа'}", error=True)
        except Exception as e:
            self.add_log(f"❌ Ошибка подключения: {str(e)}", error=True)
        self.add_log("=" * 50)

    # ─────────── API: поставки ───────────
    def load_supplies(self):
        self.update_headers()
        try:
            self.days_filter = int(self.days_var.get())
        except Exception:
            self.days_filter = 30

        self.update_status("Загрузка поставок...")
        self.add_log(f"Загрузка поставок за {self.days_filter} дней...")

        try:
            all_supplies = []
            next_val = 0
            cutoff = datetime.now() - timedelta(days=self.days_filter)

            while True:
                r = self.safe_request("get", API_URLS["supplies"],
                                      params={"limit": 1000, "next": next_val},
                                      timeout=15)
                if not r or r.status_code != 200:
                    if r and r.status_code == 401:
                        self.add_log("❌ Ошибка авторизации! Обновите токен", error=True)
                    break

                data = r.json()
                batch = data.get("supplies", [])
                for s in batch:
                    ca = s.get("createdAt", "")
                    if ca:
                        try:
                            if datetime.strptime(ca[:19], "%Y-%m-%dT%H:%M:%S") >= cutoff:
                                all_supplies.append(s)
                        except Exception:
                            all_supplies.append(s)
                    else:
                        all_supplies.append(s)

                next_val = data.get("next", 0)
                if next_val == 0 or not batch:
                    break

            self.supplies = sorted(
                all_supplies, key=lambda x: x.get("createdAt", ""), reverse=True)

            if not self.supplies:
                self.add_log(f"⚠️ Поставок за {self.days_filter} дней не найдено")
                self.root.after(0, lambda: self.supply_combo.configure(values=[]))
                return

            names = []
            for s in self.supplies:
                sid = s.get("id")
                name = s.get("name", "Без названия")
                ca = (s.get("createdAt") or "")[:10]
                status = "ЗАКРЫТА" if s.get("closed") else "АКТИВНА"
                names.append(f"[{ca}] {name} ({sid}) [{status}]")

            self.root.after(0, lambda: self.supply_combo.configure(values=names))
            self.root.after(0, lambda: self.supply_combo.current(0))
            self.root.after(0, lambda: self.on_supply_selected(None))
            self.add_log(f"✅ Загружено {len(self.supplies)} поставок")
        except Exception as e:
            self.add_log(f"❌ Ошибка загрузки поставок: {str(e)}", error=True)

    def on_supply_selected(self, _event):
        if self.supply_combo.current() < 0 or not self.supplies:
            return
        self.selected_supply = self.supplies[self.supply_combo.current()]
        sid = self.selected_supply.get("id")
        self.root.after(0, lambda: self.transfer_btn.config(state="normal"))
        self.add_log(f"Выбрана поставка: {self.selected_supply.get('name')}")
        threading.Thread(target=self.load_orders_for_supply, args=(sid,), daemon=True).start()

    # ─────────── API: заказы ───────────
    def get_order_ids_by_supply(self, supply_id):
        self.update_headers()
        try:
            url = API_URLS["supply_order_ids"].format(supply_id)
            r = self.safe_request("get", url, timeout=15)
            if r and r.status_code == 200:
                data = r.json()
                ids = data.get("orderIds") or data.get("orders") or []
                self.add_log(f"ID заказов в поставке: {len(ids)}")
                return ids
            return []
        except Exception as e:
            self.add_log(f"❌ Ошибка получения ID заказов: {str(e)}", error=True)
            return []

    def get_order_details(self, order_ids):
        self.update_headers()
        if not order_ids:
            return []

        ids_set = {str(x) for x in order_ids}
        found = []
        found_ids = set()

        self.add_log(f"Поиск деталей для {len(ids_set)} заказов...")

        # источник 1: /api/v3/orders
        for days in (7, 30, 90):
            if len(found) >= len(ids_set):
                break
            date_from = int((datetime.now() - timedelta(days=days)).timestamp())
            next_val = 0
            while True:
                try:
                    r = self.safe_request(
                        "get", API_URLS["orders"],
                        params={"limit": 1000, "next": next_val, "dateFrom": date_from},
                        timeout=15)
                except Exception:
                    break
                if not r or r.status_code != 200:
                    break
                data = r.json()
                batch = data.get("orders", [])
                for o in batch:
                    oid = str(o.get("id"))
                    if oid in ids_set and oid not in found_ids:
                        found.append(o)
                        found_ids.add(oid)
                next_val = data.get("next", 0)
                if next_val == 0 or not batch:
                    break

        # источник 2: /api/marketplace/v3/orders (для оставшихся)
        missing = ids_set - found_ids
        if missing:
            for days in (7, 30, 60):
                if not missing:
                    break
                date_from = int((datetime.now() - timedelta(days=days)).timestamp())
                next_val = 0
                while missing and next_val is not None:
                    try:
                        r = self.safe_request(
                            "get", API_URLS["marketplace_orders"],
                            params={"limit": 1000, "next": next_val,
                                    "dateFrom": date_from},
                            timeout=15)
                    except Exception:
                        break
                    if not r or r.status_code != 200:
                        break
                    data = r.json()
                    batch = data.get("orders", [])
                    for o in batch:
                        oid = str(o.get("id") or o.get("orderId"))
                        if oid in missing:
                            found.append({
                                "id": o.get("id") or o.get("orderId"),
                                "article": o.get("article") or o.get("nmId"),
                                "nmId": o.get("nmId"),
                                "supplyId": o.get("supplyId"),
                            })
                            found_ids.add(oid)
                            missing.discard(oid)
                    next_val = data.get("next", 0)
                    if next_val == 0:
                        break

        self.add_log(f"✅ Найдено деталей: {len(found)}")
        return found

    def load_orders_for_supply(self, supply_id):
        try:
            self.update_status("Загрузка заказов...")
            self.root.after(0, lambda: self.orders_text.delete(1.0, tk.END))
            self.root.after(0, lambda: self.orders_text.insert(1.0, "⏳ Загрузка заказов..."))

            ids = self.get_order_ids_by_supply(supply_id)
            if not ids:
                self.root.after(0, lambda: self.orders_text.delete(1.0, tk.END))
                self.root.after(0, lambda: self.orders_text.insert(
                    1.0, "❌ В поставке нет заказов"))
                return

            orders = self.get_order_details(ids)
            matching = self._filter_by_nomenclature(orders) if self.nomenclature else []

            info = (f"Поставка: {self.selected_supply.get('name')}\n"
                    f"Всего заказов: {len(orders)}\n"
                    f"Совпадений по номенклатуре: {len(matching)}")

            lines = [f"📋 Заказы в поставке (всего {len(orders)}):", "═" * 60]
            for i, o in enumerate(orders[:50]):
                art = str(o.get("article") or o.get("nmId") or "н/д")
                oid = o.get("id", "н/д")
                mark = " ✓" if art in self.nomenclature else ""
                lines.append(f"{i+1:3d}. {oid} | {art}{mark}")
            if len(orders) > 50:
                lines.append(f"\n... и ещё {len(orders) - 50} заказов")
            body = "\n".join(lines)

            self.root.after(0, lambda: self.supply_info_label.config(text=info))
            self.root.after(0, lambda: self.orders_text.delete(1.0, tk.END))
            self.root.after(0, lambda: self.orders_text.insert(1.0, body))
            self.update_status(f"Заказов: {len(orders)}, совпадений: {len(matching)}")
        except Exception as e:
            self.add_log(f"❌ Ошибка загрузки заказов: {str(e)}", error=True)

    def _filter_by_nomenclature(self, orders):
        result = []
        for o in orders:
            art = str(o.get("article") or o.get("nmId") or "").strip()
            if art in self.nomenclature:
                result.append(o)
        return result

    # ─────────── API: перенос ───────────
    def create_new_supply(self):
        self.update_headers()
        try:
            name = f"Перенос {datetime.now().strftime('%d.%m.%Y %H:%M')}"
            r = self.safe_request("post", API_URLS["supplies"],
                                  json={"name": name}, timeout=15)
            if r and r.status_code in (200, 201):
                sid = r.json().get("id")
                self.add_log(f"✅ Создана поставка: {sid}")
                return sid
            return None
        except Exception as e:
            self.add_log(f"❌ Ошибка создания поставки: {str(e)}", error=True)
            return None

    def add_orders_to_supply(self, supply_id, order_ids):
        self.update_headers()
        total = len(order_ids)
        success = 0
        failed_batches = []
        url = API_URLS["add_orders_to_supply"].format(supply_id)

        self.add_log(f"Добавление {total} заказов в поставку {supply_id} "
                     f"(пакетами по {MAX_ORDERS_PER_BATCH})")

        for i in range(0, total, MAX_ORDERS_PER_BATCH):
            batch = order_ids[i:i + MAX_ORDERS_PER_BATCH]
            bn = i // MAX_ORDERS_PER_BATCH + 1
            tb = (total + MAX_ORDERS_PER_BATCH - 1) // MAX_ORDERS_PER_BATCH
            self.add_log(f"Пакет {bn}/{tb} — {len(batch)} заказов")
            self.update_status(f"Отправка пакета {bn}/{tb} ({len(batch)} заказов)...")

            r = self.safe_request("patch", url, json={"orders": batch}, timeout=30)
            if r and r.status_code in (200, 204):
                success += len(batch)
                self.add_log(f"✅ Пакет {bn}/{tb} добавлен")
            else:
                failed_batches.append(bn)
                self.add_log(
                    f"❌ Пакет {bn}/{tb} не добавлен: "
                    f"{r.status_code if r else 'нет ответа'}", error=True)
                if r and r.status_code == 401:
                    self.add_log("❌ Ошибка авторизации — прерывание", error=True)
                    break

            if i + MAX_ORDERS_PER_BATCH < total:
                time.sleep(0.5)

        if failed_batches:
            self.add_log(f"⚠️ Неудачные пакеты: {failed_batches}", error=True)
            self.add_log(f"Добавлено: {success}/{total}")
        else:
            self.add_log(f"✅ Все {total} заказов добавлены")
        return not failed_batches

    def transfer_orders(self):
        if not self.selected_supply:
            messagebox.showwarning("Предупреждение", "Выберите поставку!")
            return
        if not messagebox.askyesno(
            "Подтверждение",
            f"Перенести заказы из поставки:\n\n"
            f"{self.selected_supply.get('name')}\n\n"
            f"Будет создана новая поставка и туда перенесены "
            f"заказы, совпадающие с номенклатурой.\n\n"
            f"Отправка пакетами по {MAX_ORDERS_PER_BATCH} шт.",
        ):
            return
        threading.Thread(target=self._transfer_worker, daemon=True).start()

    def _transfer_worker(self):
        try:
            self.root.after(0, lambda: self.transfer_btn.config(state="disabled"))
            self.root.after(0, self.progress.start)
            self.add_log("═" * 50)
            self.add_log("🚀 НАЧАЛО ПЕРЕНОСА")

            sid = self.selected_supply.get("id")
            ids = self.get_order_ids_by_supply(sid)
            if not ids:
                self.add_log("❌ В поставке нет заказов!", error=True)
                return

            orders = self.get_order_details(ids)
            matching = self._filter_by_nomenclature(orders) if self.nomenclature else orders
            if not matching:
                self.add_log("❌ Нет заказов, совпадающих с номенклатурой", error=True)
                return

            self.add_log(f"✅ Совпадений: {len(matching)}")

            new_sid = self.create_new_supply()
            if not new_sid:
                self.add_log("❌ Не удалось создать поставку", error=True)
                return

            order_ids = [int(o["id"]) for o in matching if o.get("id")]
            self.update_status(f"Перенос {len(order_ids)} заказов...")
            ok = self.add_orders_to_supply(new_sid, order_ids)

            if ok:
                self.add_log(f"✅ ГОТОВО — {len(order_ids)} заказов → поставка {new_sid}")
                self.root.after(0, lambda: messagebox.showinfo(
                    "Успех",
                    f"Перенесено: {len(order_ids)} заказов\n"
                    f"Новая поставка: {new_sid}"))
                self.root.after(1000, lambda: threading.Thread(
                    target=self.load_supplies, daemon=True).start())
            else:
                self.add_log("❌ Перенос неполный. Проверьте лог.", error=True)
                self.root.after(0, lambda: messagebox.showwarning(
                    "Внимание", "Не все заказы перенесены. Проверьте лог."))
        except Exception as e:
            self.add_log(f"❌ Критическая ошибка: {str(e)}", error=True)
        finally:
            self.root.after(0, self.progress.stop)
            self.root.after(0, lambda: self.transfer_btn.config(state="normal"))


def main():
    root = tk.Tk()
    try:
        if getattr(sys, 'frozen', False):
            icon = os.path.join(sys._MEIPASS, "icon.ico")
        else:
            icon = os.path.join(os.path.dirname(__file__), "icon.ico")
        root.iconbitmap(icon)
    except Exception:
        pass

    TransferApp(root)

    root.update_idletasks()
    w, h = 900, 800
    x = (root.winfo_screenwidth() // 2) - (w // 2)
    y = (root.winfo_screenheight() // 2) - (h // 2)
    root.geometry(f"{w}x{h}+{x}+{y}")

    root.mainloop()


if __name__ == "__main__":
    main()