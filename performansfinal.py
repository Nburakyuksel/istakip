# =========================
# Üretim Takip Programı v1.9 (Stable & Optimized)
# =========================

import customtkinter as ctk
import tkinter.filedialog as filedialog
from customtkinter import CTk, CTkFrame, CTkLabel, CTkEntry, CTkButton, CTkOptionMenu
import openpyxl
import pandas as pd
import os
from datetime import datetime
import shutil
import csv
import warnings
import json
import re
import time
import traceback

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")


class ProductionTrackerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Üretim Takip Programı - v1.9 (Stable)")
        self.root.geometry("1800x900")
        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        # === State ===
        self.column_widths = {}
        self.theme = "dark"
        self.ref_data_cache = {}
        self.user = None
        self.current_tab = "Tüm İş Takibi - İŞ TAKİP"
        self.selected_rows = {}
        self.excel_sheet_names = {}
        self.canvas = {}
        self.inner_frames = {}
        self.v_scrolls = {}
        self.h_scrolls = {}
        self.row_count_labels = {}
        self.status_labels = {}
        self.filters = {}
        self.year_menu = None
        self.current_year = None
        self.current_entry = None

        self.show_login_screen()

    # === Login ===
    def show_login_screen(self):
        self.login_frame = ctk.CTkFrame(self.root, corner_radius=10)
        self.login_frame.pack(pady=100, padx=100, fill="both", expand=True)

        ctk.CTkLabel(self.login_frame, text="Kullanıcı Adı:", font=("Roboto", 16)).pack(pady=10)
        self.user_entry = ctk.CTkEntry(self.login_frame, width=300, font=("Roboto", 14), corner_radius=10)
        self.user_entry.pack(pady=10)
        self.user_entry.bind("<Return>", lambda e: self.login())
        ctk.CTkButton(self.login_frame, text="Giriş", command=self.login,
                    font=("Roboto", 14), corner_radius=10).pack(pady=10)

    def login(self):
        self.user = self.user_entry.get().strip()
        if self.user:
            self.login_frame.destroy()
            self.initialize_app()
        else:
            ctk.CTkLabel(self.login_frame, text="Lütfen bir kullanıcı adı giriniz!",
                        text_color="red", font=("Roboto", 12)).pack()
    # === Init ===
    def initialize_app(self):
        start_time = time.time()
        self.main_file = f"Ai Makro_{self.user}.xlsx"
        self.backup_path = r"C:\Users\3EN SAVUNMA\Desktop\backups"
        os.makedirs(self.backup_path, exist_ok=True)

        # Referans dosyaları
        self.ref_path = r"C:\Users\3EN SAVUNMA\Desktop\referans"
        self.ref_files = {}
        self.ref_data_cache = {}
        try:
            for f in os.listdir(self.ref_path):
                if f.endswith(".xlsx"):
                    match = re.search(r"\b(202[0-5])\b.*İş Takip Listesi Dosyası", f)
                    if match:
                        year = int(match.group(1))
                        self.ref_files[year] = os.path.join(self.ref_path, f)
            print(f"Referans dosyaları bulundu: {self.ref_files}")
        except Exception:
            print(f"Referans dosyaları listelenemedi:\n{traceback.format_exc()}")

        # Çalışma kitabı
        if not os.path.exists(self.main_file):
            self.main_wb = openpyxl.Workbook()
            print(f"Yeni dosya oluşturuldu: {self.main_file}")
        else:
            try:
                self.main_wb = openpyxl.load_workbook(self.main_file)
                print(f"Dosya yüklendi: {self.main_file}")
            except Exception:
                self.main_wb = openpyxl.Workbook()
                print("Dosya yüklenemedi, yeni dosya açıldı.")

        # Zorunlu sayfalar
        required_sheets = ["İŞ TAKİP", "SST", "HBT", "MGEO", "REHİS", "ATÖLYEYE ÇEKİLEN İŞLER"] + \
                        [f"{year} İŞ TAKİBİ" for year in sorted(self.ref_files.keys())]

        for sheet in required_sheets:
            if sheet not in self.main_wb.sheetnames:
                ws = self.main_wb.create_sheet(sheet)
                if sheet == "İŞ TAKİP":
                    ws.append([
                        "FİRMA", "3EN İŞ EMRİ", "MÜŞTERİ İŞ EMRİ", "SİPARİŞ NO", "STOK NUMARASI",
                        "ADET", "SERİ NO", "KALEM NO", "KABLO BAŞ GÜN", "KABLO BAŞ SAAT",
                        "KABLO BİT GÜN", "KABLO BİT SAAT", "BAŞLANGIÇ GÜN", "BAŞLANGIÇ SAAT",
                        "DURUM AÇIKLAMASI", "BİTİŞ GÜN", "BİTİŞ SAAT", "ÜRETEN PERSONEL",
                        "DURUM AÇIKLAMASI"
                    ])
                elif sheet in ["SST", "HBT", "MGEO", "REHİS"]:
                    ws.append([
                        "FİRMA", "3EN İŞ EMRİ", "MÜŞTERİ İŞ EMRİ", "SİPARİŞ NO", "STOK NUMARASI",
                        "ADET", "SERİ NO", "KALEM NO",
                        "1. ÜRETİM BAŞLANGIÇ GÜN", "1. ÜRETİM BAŞLANGIÇ SAAT",
                        "1. ÜRETİM BİTİŞ GÜN", "1. ÜRETİM BİTİŞ SAAT",
                        "2. ÜRETİM BAŞLANGIÇ GÜN", "2. ÜRETİM BAŞLANGIÇ SAAT",
                        "2. ÜRETİM BİTİŞ GÜN", "2. ÜRETİM BİTİŞ SAAT",
                        "3. ÜRETİM BAŞLANGIÇ GÜN", "3. ÜRETİM BAŞLANGIÇ SAAT",
                        "3. ÜRETİM BİTİŞ GÜN", "3. ÜRETİM BİTİŞ SAAT",
                        "ÜRETEN PERSONEL", "DURUM AÇIKLAMASI"
                    ])
                elif sheet == "ATÖLYEYE ÇEKİLEN İŞLER":
                    ws.append([
                        "FİRMA", "3EN İŞ EMRİ", "MÜŞTERİ İŞ EMRİ", "SİPARİŞ NO", "STOK NUMARASI",
                        "ADET", "SERİ NO", "KALEM NO",
                        "ATÖLYEYE ÇEKİLME TARİHİ",
                        "İŞ DURUMU (ÜRETİMDE/BEKLİYOR/DURDURULDU)", "AÇIKLAMA", "SON GÜNCELLEME"
                    ])
                elif "İŞ TAKİBİ" in sheet:
                    ws.append([
                        "FİRMA", "3EN İŞ EMRİ", "MÜŞTERİ İŞ EMRİ", "SİPARİŞ NO", "STOK NUMARASI",
                        "ADET", "SERİ NO", "KALEM NO",
                        "BAŞLANGIÇ GÜN", "BAŞLANGIÇ SAAT", "DURUM AÇIKLAMASI",
                        "BİTİŞ GÜN", "BİTİŞ SAAT", "ÜRETEN PERSONEL", "SON GÜNCELLEME"
                    ])

        if "Sheet" in self.main_wb.sheetnames:
            self.main_wb.remove(self.main_wb["Sheet"])
        self.main_wb.save(self.main_file)

        if os.path.exists(f"{self.user}_column_widths.json"):
            with open(f"{self.user}_column_widths.json", "r") as f:
                self.column_widths = json.load(f)

        self.create_widgets()
        self.load_and_update_data("Tüm İş Takibi - İŞ TAKİP")
        self.schedule_backup()

        print(f"Açılış süresi: {time.time() - start_time:.2f}s")
    # === Backup ===
    def backup_file(self):
        try:
            timestamp = datetime.now().strftime("%d-%m-%Y_%H-%M-%S")
            backup_file = os.path.join(self.backup_path, f"backup_{self.user}_{timestamp}.xlsx")
            backup_wb = openpyxl.Workbook()
            default_sheet = backup_wb.active
            default_sheet.title = "İŞ TAKİP"

            for sheet_name, excel_sheet_name in self.excel_sheet_names.items():
                backup_sheet = backup_wb.create_sheet(excel_sheet_name) if excel_sheet_name != "İŞ TAKİP" else default_sheet
                columns = [w.cget("text") for w in self.header_labels.get(sheet_name, [])]

                for col_idx, col_name in enumerate(columns, start=1):
                    backup_sheet.cell(row=1, column=col_idx, value=col_name)

                for row_idx in sorted(self.entries.get(sheet_name, {}).keys()):
                    for col_idx in self.entries[sheet_name][row_idx]:
                        value = self.entries[sheet_name][row_idx][col_idx].cget("text")
                        if value and value != "":
                            backup_sheet.cell(row=row_idx, column=col_idx + 1, value=value)

            backup_wb.save(backup_file)
            print(f"Yedek alındı: {backup_file}")
        except Exception:
            print(f"Backup error:\n{traceback.format_exc()}")

    # === UI ===
    def create_widgets(self):
        self.tabs = {}
        self.filters = {}
        self.header_labels = {}
        self.entries = {}
        self.selected_rows = {}
        self.excel_sheet_names = {}

        self.main_frame = ctk.CTkFrame(self.root, corner_radius=10)
        self.main_frame.pack(pady=10, padx=10, fill="both", expand=True)

        # === Control Frame ===
        self.control_frame = ctk.CTkFrame(self.main_frame, corner_radius=10)
        self.control_frame.pack(pady=5, fill="x", padx=10)

        left_button_frame = ctk.CTkFrame(self.control_frame, corner_radius=0, fg_color="transparent")
        left_button_frame.pack(side="left")

        ctk.CTkButton(left_button_frame, text="Satır Ekle",
                    command=lambda: self.add_row(self.current_tab),
                    font=("Roboto", 10), corner_radius=10, width=80, fg_color="#00FF00"
                    ).pack(side="left", padx=5)

        ctk.CTkButton(left_button_frame, text="Satır Sil",
                    command=lambda: self.delete_selected_rows(self.current_tab),
                    font=("Roboto", 10), corner_radius=10, width=80, fg_color="#FF0000"
                    ).pack(side="left", padx=5)

        # Search
        search_frame = ctk.CTkFrame(self.control_frame, corner_radius=10)
        search_frame.pack(side="left", padx=5)
        ctk.CTkLabel(search_frame, text="Arama:", font=("Roboto", 12)).pack(side="left", padx=5)
        self.search_entry = ctk.CTkEntry(search_frame, width=150, font=("Roboto", 12), corner_radius=10)
        self.search_entry.pack(side="left", padx=5)
        self.search_entry.bind("<Return>", lambda e: self.global_search(self.current_tab, self.search_entry.get()))

        right_button_frame = ctk.CTkFrame(self.control_frame, corner_radius=0, fg_color="transparent")
        right_button_frame.pack(side="right")

        ctk.CTkButton(right_button_frame, text="Excel'e Yedekle",
                    command=lambda: self.export_to_excel(self.current_tab),
                    font=("Roboto", 12), corner_radius=10, width=120
                    ).pack(side="right", padx=5)

        ctk.CTkButton(right_button_frame, text="CSV'ye Yedekle",
                    command=lambda: self.export_to_csv(self.current_tab),
                    font=("Roboto", 12), corner_radius=10, width=120
                    ).pack(side="right", padx=5)

        ctk.CTkButton(right_button_frame, text="Yedekten Yükle",
                    command=lambda: self.load_from_backup(self.current_tab),
                    font=("Roboto", 12), corner_radius=10, width=120
                    ).pack(side="right", padx=5)

        ctk.CTkButton(right_button_frame, text="Tema Değiştir",
                    command=self.toggle_theme,
                    font=("Roboto", 12), corner_radius=10, width=120
                    ).pack(side="right", padx=5)

        # === Tabs ===
        self.notebook = ctk.CTkTabview(self.main_frame, corner_radius=10, command=self.on_tab_change)
        self.notebook.pack(pady=5, fill="both", expand=True)

        # Columns
        is_takip_columns = [
            "FİRMA", "3EN İŞ EMRİ", "MÜŞTERİ İŞ EMRİ", "SİPARİŞ NO", "STOK NUMARASI",
            "ADET", "SERİ NO", "KALEM NO", "KABLO BAŞ GÜN", "KABLO BAŞ SAAT",
            "KABLO BİT GÜN", "KABLO BİT SAAT", "BAŞLANGIÇ GÜN", "BAŞLANGIÇ SAAT",
            "DURUM AÇIKLAMASI", "BİTİŞ GÜN", "BİTİŞ SAAT", "ÜRETEN PERSONEL", "DURUM AÇIKLAMASI"
        ]

        other_columns = [
            "FİRMA", "3EN İŞ EMRİ", "MÜŞTERİ İŞ EMRİ", "SİPARİŞ NO", "STOK NUMARASI",
            "ADET", "SERİ NO", "KALEM NO",
            "1. ÜRETİM BAŞLANGIÇ GÜN", "1. ÜRETİM BAŞLANGIÇ SAAT",
            "1. ÜRETİM BİTİŞ GÜN", "1. ÜRETİM BİTİŞ SAAT",
            "2. ÜRETİM BAŞLANGIÇ GÜN", "2. ÜRETİM BAŞLANGIÇ SAAT",
            "2. ÜRETİM BİTİŞ GÜN", "2. ÜRETİM BİTİŞ SAAT",
            "3. ÜRETİM BAŞLANGIÇ GÜN", "3. ÜRETİM BAŞLANGIÇ SAAT",
            "3. ÜRETİM BİTİŞ GÜN", "3. ÜRETİM BİTİŞ SAAT",
            "ÜRETEN PERSONEL", "DURUM AÇIKLAMASI"
        ]

        atolye_columns = [
            "FİRMA", "3EN İŞ EMRİ", "MÜŞTERİ İŞ EMRİ", "SİPARİŞ NO", "STOK NUMARASI",
            "ADET", "SERİ NO", "KALEM NO",
            "ATÖLYEYE ÇEKİLME TARİHİ",
            "İŞ DURUMU (ÜRETİMDE/BEKLİYOR/DURDURULDU)", "AÇIKLAMA", "SON GÜNCELLEME"
        ]

        # === Main Tabs ===
        main_tab = self.notebook.add("Tüm İş Takibi")
        self.tabs["Tüm İş Takibi"] = main_tab

        inner_notebook = ctk.CTkTabview(main_tab, corner_radius=10, command=lambda: self.on_sub_tab_change(inner_notebook))
        inner_notebook.pack(fill="both", expand=True, pady=0, padx=0)

        sub_tab_names = ["İŞ TAKİP", "SST", "HBT", "MGEO", "REHİS"]
        for sub_tab_name in sub_tab_names:
            sub_tab = inner_notebook.add(sub_tab_name)
            self.tabs[f"Tüm İş Takibi - {sub_tab_name}"] = sub_tab
            columns = is_takip_columns if sub_tab_name == "İŞ TAKİP" else other_columns
            self.setup_tab(sub_tab, f"Tüm İş Takibi - {sub_tab_name}", columns,
                        sub_tab_name if sub_tab_name != "İŞ TAKİP" else "İŞ TAKİP")

        # Atölye Tab
        atolye_tab = self.notebook.add("ATÖLYEYE ÇEKİLEN İŞLER")
        self.tabs["ATÖLYEYE ÇEKİLEN İŞLER"] = atolye_tab
        self.setup_tab(atolye_tab, "ATÖLYEYE ÇEKİLEN İŞLER", atolye_columns, "ATÖLYEYE ÇEKİLEN İŞLER")

        # Yıllar Tab
        year_tab = self.notebook.add("Yıllar")
        self.tabs["Yıllar"] = year_tab
        self.setup_year_tab(year_tab)

        # Shortcuts
        for sheet_name in self.tabs:
            self.root.bind("<Control-n>", lambda e, s=sheet_name: self.add_row(s))
            self.root.bind("<Control-d>", lambda e, s=sheet_name: self.delete_selected_rows(s))
            self.root.bind("<Control-s>", lambda e, s=sheet_name: self.save_state(s))
            self.root.bind("<F1>", lambda e: self.show_shortcuts())
            self.selected_rows[sheet_name] = set()
    # === Setup Tab ===
    def setup_tab(self, tab, sheet_name, columns, excel_sheet_name):
        try:
            scroll_frame = ctk.CTkFrame(tab, corner_radius=10)
            scroll_frame.pack(pady=5, fill="both", expand=True, padx=10)
            scroll_frame.grid_rowconfigure(0, weight=1)
            scroll_frame.grid_columnconfigure(0, weight=1)

            canvas = ctk.CTkCanvas(scroll_frame, bg="#2b2b2b" if self.theme == "dark" else "#f9f9f9")
            canvas.grid(row=0, column=0, sticky="nsew")

            v_scroll = ctk.CTkScrollbar(scroll_frame, orientation="vertical", command=canvas.yview)
            v_scroll.grid(row=0, column=1, sticky="ns")
            h_scroll = ctk.CTkScrollbar(scroll_frame, orientation="horizontal", command=canvas.xview)
            h_scroll.grid(row=1, column=0, sticky="ew")

            inner_frame = ctk.CTkFrame(canvas)
            canvas.create_window((0, 0), window=inner_frame, anchor="nw")

            self.canvas[sheet_name] = canvas
            self.inner_frames[sheet_name] = inner_frame
            self.v_scrolls[sheet_name] = v_scroll
            self.h_scrolls[sheet_name] = h_scroll

            canvas.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)
            canvas.bind("<MouseWheel>", lambda e: canvas.yview_scroll(int(-1 * (e.delta / 120)), "units"))
            canvas.bind("<Enter>", lambda e: canvas.focus_set())

            info_frame = ctk.CTkFrame(tab)
            info_frame.pack(pady=5, fill="x")

            self.row_count_labels[sheet_name] = ctk.CTkLabel(info_frame, text="Satır Sayısı: 0", font=("Roboto", 12))
            self.row_count_labels[sheet_name].pack(side="left", padx=5)

            self.status_labels[sheet_name] = ctk.CTkLabel(info_frame, text="Hazır | Seçili: 0", font=("Roboto", 12))
            self.status_labels[sheet_name].pack(side="left", padx=5)

            self.header_labels[sheet_name] = []
            self.entries[sheet_name] = {}

            for idx, col in enumerate(columns):
                header = ctk.CTkLabel(
                    inner_frame, text=col, font=("Roboto", 12, "bold"), width=100, anchor="center",
                    text_color="#ffffff" if ctk.get_appearance_mode() == "Dark" else "#000000"
                )
                header.grid(row=0, column=idx, padx=1, pady=5, sticky="nsew")
                self.header_labels[sheet_name].append(header)
                inner_frame.grid_columnconfigure(idx, weight=1, minsize=100)

            self.excel_sheet_names[sheet_name] = excel_sheet_name
            self.selected_rows[sheet_name] = set()

            inner_frame.bind("<Configure>", lambda e: self.update_scrollregion(sheet_name))
        except Exception:
            print(f"Setup tab error for {sheet_name}:\n{traceback.format_exc()}")

    # === Setup Year Tab ===
    def setup_year_tab(self, year_tab):
        try:
            self.year_menu = ctk.CTkOptionMenu(
                year_tab,
                values=["Tüm Yıllar"] + [str(y) for y in sorted(self.ref_files.keys())],
                command=self.on_year_select, width=200, font=("Roboto", 12)
            )
            self.year_menu.pack(pady=5)
            self.year_menu.set("Tüm Yıllar")

            scroll_frame = ctk.CTkFrame(year_tab, corner_radius=10)
            scroll_frame.pack(pady=5, fill="both", expand=True, padx=10)
            scroll_frame.grid_rowconfigure(0, weight=1)
            scroll_frame.grid_columnconfigure(0, weight=1)

            canvas = ctk.CTkCanvas(scroll_frame, bg="#2b2b2b" if self.theme == "dark" else "#f9f9f9")
            canvas.grid(row=0, column=0, sticky="nsew")

            v_scroll = ctk.CTkScrollbar(scroll_frame, orientation="vertical", command=canvas.yview)
            v_scroll.grid(row=0, column=1, sticky="ns")
            h_scroll = ctk.CTkScrollbar(scroll_frame, orientation="horizontal", command=canvas.xview)
            h_scroll.grid(row=1, column=0, sticky="ew")

            inner_frame = ctk.CTkFrame(canvas)
            canvas.create_window((0, 0), window=inner_frame, anchor="nw")

            self.canvas["Yıllar"] = canvas
            self.inner_frames["Yıllar"] = inner_frame
            self.v_scrolls["Yıllar"] = v_scroll
            self.h_scrolls["Yıllar"] = h_scroll

            canvas.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)
            canvas.bind("<MouseWheel>", lambda e: canvas.yview_scroll(int(-1 * (e.delta / 120)), "units"))
            canvas.bind("<Enter>", lambda e: canvas.focus_set())

            info_frame = ctk.CTkFrame(year_tab)
            info_frame.pack(pady=5, fill="x")

            self.row_count_labels["Yıllar"] = ctk.CTkLabel(info_frame, text="Satır Sayısı: 0", font=("Roboto", 12))
            self.row_count_labels["Yıllar"].pack(side="left", padx=5)

            self.status_labels["Yıllar"] = ctk.CTkLabel(info_frame, text="Hazır | Seçili: 0", font=("Roboto", 12))
            self.status_labels["Yıllar"].pack(side="left", padx=5)

            inner_frame.bind("<Configure>", lambda e: self.update_scrollregion("Yıllar"))
        except Exception:
            print(f"Setup year tab error:\n{traceback.format_exc()}")

    # === Tab Change Handlers ===
    def on_tab_change(self):
        current_tab = self.notebook.get()
        if current_tab == "Tüm İş Takibi":
            self.current_tab = "Tüm İş Takibi - İŞ TAKİP"
        elif current_tab == "Yıllar":
            self.current_tab = "Yıllar"
            self.load_year_content()
        else:
            self.current_tab = current_tab
            self.load_and_update_data(self.current_tab)

    def on_sub_tab_change(self, inner_notebook):
        current_sub_tab = inner_notebook.get()
        self.current_tab = f"Tüm İş Takibi - {current_sub_tab}"
        self.load_and_update_data(self.current_tab)

    def on_year_select(self, year):
        self.current_year = year if year != "Tüm Yıllar" else None
        self.current_tab = f"{self.current_year} İŞ TAKİBİ" if self.current_year else "Yıllar"
        self.load_year_content()
    # === Load Year Content ===
    def load_year_content(self):
        try:
            for widget in self.inner_frames["Yıllar"].winfo_children():
                widget.destroy()

            if self.current_year is None:
                ctk.CTkLabel(
                    self.inner_frames["Yıllar"],
                    text="Tüm yıllar verisi burada gösterilebilir",
                    font=("Roboto", 12)
                ).grid(row=0, column=0, pady=10)

                self.update_scrollregion("Yıllar")
                self.status_labels["Yıllar"].configure(text="Hazır | Seçili: 0")
                self.row_count_labels["Yıllar"].configure(text="Satır Sayısı: 0")
                return

            tab_name = f"{self.current_year} İŞ TAKİBİ"
            self.current_tab = tab_name
            columns = [
                "FİRMA", "3EN İŞ EMRİ", "MÜŞTERİ İŞ EMRİ", "SİPARİŞ NO",
                "STOK NUMARASI", "ADET", "SERİ NO", "KALEM NO",
                "BAŞLANGIÇ GÜN", "BAŞLANGIÇ SAAT", "DURUM AÇIKLAMASI",
                "BİTİŞ GÜN", "BİTİŞ SAAT", "ÜRETEN PERSONEL", "SON GÜNCELLEME"
            ]

            self.header_labels[tab_name] = []
            self.entries[tab_name] = {}
            self.excel_sheet_names[tab_name] = tab_name
            self.selected_rows[tab_name] = set()

            for idx, col in enumerate(columns):
                header = ctk.CTkLabel(
                    self.inner_frames["Yıllar"], text=col,
                    font=("Roboto", 12, "bold"), width=100, anchor="center",
                    text_color="#ffffff" if ctk.get_appearance_mode() == "Dark" else "#000000"
                )
                header.grid(row=0, column=idx, padx=1, pady=5, sticky="nsew")
                self.header_labels[tab_name].append(header)
                self.inner_frames["Yıllar"].grid_columnconfigure(idx, weight=1, minsize=100)

            self.load_and_update_data(tab_name)
        except Exception:
            print(f"Load year content error:\n{traceback.format_exc()}")
            self.status_labels["Yıllar"].configure(text="Yıl yükleme hatası!")

    # === Load and Update Data ===
    def load_and_update_data(self, sheet_name=None):
        try:
            if sheet_name is None:
                sheet_name = "Tüm İş Takibi - İŞ TAKİP"

            if "İŞ TAKİBİ" in sheet_name and len(sheet_name.split(" ")) > 1:
                inner_frame = self.inner_frames["Yıllar"]
            else:
                inner_frame = self.inner_frames.get(
                    sheet_name, self.inner_frames["Yıllar"] if sheet_name in self.excel_sheet_names else None
                )

            if inner_frame is None:
                print(f"Inner frame None for {sheet_name}")
                return

            excel_sheet_name = self.excel_sheet_names.get(sheet_name, "İŞ TAKİP")
            sheet = self.main_wb[excel_sheet_name]

            for widget in inner_frame.winfo_children()[len(self.header_labels.get(sheet_name, [])):]:
                widget.destroy()

            columns = [w.cget("text") for w in self.header_labels.get(sheet_name, [])]
            if not columns and sheet_name == "Yıllar":
                self.status_labels["Yıllar"].configure(text="Lütfen bir yıl seçin")
                return

            status_col_idx = columns.index("DURUM AÇIKLAMASI") if "DURUM AÇIKLAMASI" in columns else -1
            if sheet_name == "ATÖLYEYE ÇEKİLEN İŞLER":
                if "İŞ DURUMU (ÜRETİMDE/BEKLİYOR/DURDURULDU)" in columns:
                    status_col_idx = columns.index("İŞ DURUMU (ÜRETİMDE/BEKLİYOR/DURDURULDU)")

            self.entries[sheet_name] = {}
            row_count = 0

            for idx, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
                if row is None or all(cell is None for cell in row):
                    continue

                values = [str(v) if v is not None else "" for v in row[:len(columns)]]

                # İş Emri eşleşme kontrolü
                if sheet_name == "Tüm İş Takibi - İŞ TAKİP" and values[1] and not values[0]:
                    lookup_result = self.vlookup(values[1], sheet_name)
                    if lookup_result:
                        for col_idx, col in enumerate(columns[:8]):
                            if col in lookup_result and col != "SON GÜNCELLEME":
                                sheet.cell(row=idx, column=col_idx + 1, value=lookup_result.get(col, ""))
                        current_time = datetime.now().strftime("%Y-%m-%d %H:%M")
                        sheet.cell(row=idx, column=len(columns), value=current_time)
                        self.main_wb.save(self.main_file)

                        values = [str(sheet.cell(row=idx, column=col_idx + 1).value or "")
                                for col_idx in range(len(columns))]

                        firma = lookup_result.get("FİRMA", "")
                        year = values[1].split("-")[0] if values[1] else None

                        # Yıllar sekmesine yaz
                        if year:
                            for y in sorted(self.ref_files.keys()):
                                if str(y) == year:
                                    year_sheet_name = f"{y} İŞ TAKİBİ"
                                    year_sheet = self.main_wb[year_sheet_name]
                                    year_columns = [
                                        "FİRMA", "3EN İŞ EMRİ", "MÜŞTERİ İŞ EMRİ", "SİPARİŞ NO",
                                        "STOK NUMARASI", "ADET", "SERİ NO", "KALEM NO",
                                        "BAŞLANGIÇ GÜN", "BAŞLANGIÇ SAAT", "DURUM AÇIKLAMASI",
                                        "BİTİŞ GÜN", "BİTİŞ SAAT", "ÜRETEN PERSONEL", "SON GÜNCELLEME"
                                    ]
                                    year_row = [lookup_result.get(col, "") for col in year_columns[:8]] + [""] * 6 + [current_time]

                                    exists = False
                                    for r in range(2, year_sheet.max_row + 1):
                                        if year_sheet.cell(row=r, column=2).value == values[1]:
                                            exists = True
                                            for c_idx, val in enumerate(year_row):
                                                year_sheet.cell(row=r, column=c_idx + 1, value=val or None)
                                            break
                                    if not exists:
                                        year_sheet.append([v or None for v in year_row])
                                    break

                        # Alt sekmelere yaz
                        if firma in ["SST", "HBT", "MGEO", "REHİS"]:
                            sub_tab_excel = self.main_wb[firma]
                            sub_columns = [
                                "FİRMA", "3EN İŞ EMRİ", "MÜŞTERİ İŞ EMRİ", "SİPARİŞ NO", "STOK NUMARASI",
                                "ADET", "SERİ NO", "KALEM NO",
                                "1. ÜRETİM BAŞLANGIÇ GÜN", "1. ÜRETİM BAŞLANGIÇ SAAT",
                                "1. ÜRETİM BİTİŞ GÜN", "1. ÜRETİM BİTİŞ SAAT",
                                "2. ÜRETİM BAŞLANGIÇ GÜN", "2. ÜRETİM BAŞLANGIÇ SAAT",
                                "2. ÜRETİM BİTİŞ GÜN", "2. ÜRETİM BİTİŞ SAAT",
                                "3. ÜRETİM BAŞLANGIÇ GÜN", "3. ÜRETİM BAŞLANGIÇ SAAT",
                                "3. ÜRETİM BİTİŞ GÜN", "3. ÜRETİM BİTİŞ SAAT",
                                "ÜRETEN PERSONEL", "DURUM AÇIKLAMASI"
                            ]
                            sub_row = [lookup_result.get(col, "") for col in sub_columns[:8]] + [""] * (len(sub_columns) - 8)

                            exists = False
                            for r in range(2, sub_tab_excel.max_row + 1):
                                if sub_tab_excel.cell(row=r, column=2).value == values[1]:
                                    exists = True
                                    for c_idx, val in enumerate(sub_row):
                                        sub_tab_excel.cell(row=r, column=c_idx + 1, value=val or None)
                                    break
                            if not exists:
                                sub_tab_excel.append([v or None for v in sub_row])

                            self.main_wb.save(self.main_file)

                # Durum renklendirme
                status = values[status_col_idx] if status_col_idx != -1 and len(values) > status_col_idx else ""
                bg_color = "#3c3f41" if ctk.get_appearance_mode() == "Dark" else "#f9f9f9"
                if status == "Üretimde":
                    bg_color = "#90EE90"
                elif status == "Bekliyor":
                    bg_color = "#FFFF99"
                elif status == "Durduruldu":
                    bg_color = "#FF6347"

                self.entries[sheet_name][idx] = {}
                for col_idx, value in enumerate(values):
                    label = ctk.CTkLabel(
                        inner_frame, text=value, font=("Roboto", 10), width=100, anchor="center",
                        fg_color=bg_color, text_color="#ffffff" if ctk.get_appearance_mode() == "Dark" else "#000000"
                    )
                    label.grid(row=idx - 1, column=col_idx, padx=1, pady=1, sticky="nsew")
                    label.bind("<Double-1>", lambda e, r=idx, c=col_idx: self.start_edit(r, c, sheet_name))
                    label.bind("<Button-1>", lambda e, r=idx: self.select_row(r, sheet_name, (e.state & 0x0004) != 0))
                    label.bind("<MouseWheel>", lambda e: self.canvas.get(sheet_name, self.canvas["Yıllar"]).yview_scroll(
                        int(-1 * (e.delta / 120)), "units"
                    ))

                    self.entries[sheet_name][idx][col_idx] = label

                row_count += 1

            self.update_row_count(sheet_name)
            self.update_scrollregion(sheet_name)

            if sheet_name in self.status_labels:
                self.status_labels[sheet_name].configure(text=f"Hazır | Seçili: {len(self.selected_rows.get(sheet_name, set()))}")
        except Exception:
            print(f"Load data error for {sheet_name}:\n{traceback.format_exc()}")
            if sheet_name in self.status_labels:
                self.status_labels[sheet_name].configure(text="Veri yükleme hatası!")
    # === Global Search ===
    def global_search(self, sheet_name, search_term):
        try:
            if "İŞ TAKİBİ" in sheet_name and len(sheet_name.split(" ")) > 1:
                inner_frame = self.inner_frames["Yıllar"]
            else:
                inner_frame = self.inner_frames.get(
                    sheet_name, self.inner_frames["Yıllar"] if sheet_name in self.excel_sheet_names else None
                )

            excel_sheet_name = self.excel_sheet_names.get(sheet_name, "İŞ TAKİP")
            sheet = self.main_wb[excel_sheet_name]

            for widget in inner_frame.winfo_children()[len(self.header_labels.get(sheet_name, [])):]:
                widget.destroy()

            self.entries[sheet_name] = {}
            columns = [w.cget("text") for w in self.header_labels.get(sheet_name, [])]

            if not columns and sheet_name == "Yıllar":
                self.status_labels["Yıllar"].configure(text="Lütfen bir yıl seçin")
                return

            status_col_idx = columns.index("DURUM AÇIKLAMASI") if "DURUM AÇIKLAMASI" in columns else -1
            if sheet_name == "ATÖLYEYE ÇEKİLEN İŞLER":
                if "İŞ DURUMU (ÜRETİMDE/BEKLİYOR/DURDURULDU)" in columns:
                    status_col_idx = columns.index("İŞ DURUMU (ÜRETİMDE/BEKLİYOR/DURDURULDU)")

            row_count = 0
            for idx, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
                if row is None or all(cell is None for cell in row):
                    continue

                values = [str(v) if v is not None else "" for v in row[:len(columns)]]

                if not search_term or any(search_term.lower() in str(cell).lower() for cell in values):
                    status = values[status_col_idx] if status_col_idx != -1 and len(values) > status_col_idx else ""
                    bg_color = "#3c3f41" if ctk.get_appearance_mode() == "Dark" else "#f9f9f9"
                    if status == "Üretimde":
                        bg_color = "#90EE90"
                    elif status == "Bekliyor":
                        bg_color = "#FFFF99"
                    elif status == "Durduruldu":
                        bg_color = "#FF6347"

                    self.entries[sheet_name][idx] = {}
                    for col_idx, value in enumerate(values):
                        label = ctk.CTkLabel(
                            inner_frame, text=value, font=("Roboto", 10), width=100, anchor="center",
                            fg_color=bg_color, text_color="#ffffff" if ctk.get_appearance_mode() == "Dark" else "#000000"
                        )
                        label.grid(row=idx - 1, column=col_idx, padx=1, pady=1, sticky="nsew")
                        label.bind("<Double-1>", lambda e, r=idx, c=col_idx: self.start_edit(r, c, sheet_name))
                        label.bind("<Button-1>", lambda e, r=idx: self.select_row(r, sheet_name, (e.state & 0x0004) != 0))
                        label.bind("<MouseWheel>", lambda e: self.canvas.get(sheet_name, self.canvas["Yıllar"]).yview_scroll(
                            int(-1 * (e.delta / 120)), "units"
                        ))

                        self.entries[sheet_name][idx][col_idx] = label

                    row_count += 1

            self.update_row_count(sheet_name)
            self.update_scrollregion(sheet_name)
            if sheet_name in self.status_labels:
                self.status_labels[sheet_name].configure(text=f"Arama tamamlandı | Seçili: {len(self.selected_rows.get(sheet_name, set()))}")
        except Exception:
            print(f"Global search error for {sheet_name}:\n{traceback.format_exc()}")
            if sheet_name in self.status_labels:
                self.status_labels[sheet_name].configure(text="Arama hatası!")

    # === Select Row ===
    def select_row(self, row_idx, sheet_name, ctrl_pressed=False):
        try:
            columns = [w.cget("text") for w in self.header_labels.get(sheet_name, [])]
            if not columns and sheet_name == "Yıllar":
                self.status_labels["Yıllar"].configure(text="Lütfen bir yıl seçin")
                return

            status_col_idx = columns.index("DURUM AÇIKLAMASI") if "DURUM AÇIKLAMASI" in columns else -1
            if sheet_name == "ATÖLYEYE ÇEKİLEN İŞLER":
                if "İŞ DURUMU (ÜRETİMDE/BEKLİYOR/DURDURULDU)" in columns:
                    status_col_idx = columns.index("İŞ DURUMU (ÜRETİMDE/BEKLİYOR/DURDURULDU)")

            if not ctrl_pressed:
                for prev_row_idx in list(self.selected_rows.get(sheet_name, set())):
                    if prev_row_idx in self.entries[sheet_name]:
                        for col_idx in range(len(columns)):
                            original_bg = "#3c3f41" if ctk.get_appearance_mode() == "Dark" else "#f9f9f9"
                            if status_col_idx != -1:
                                status = self.entries[sheet_name][prev_row_idx][status_col_idx].cget("text")
                                if status == "Üretimde":
                                    original_bg = "#90EE90"
                                elif status == "Bekliyor":
                                    original_bg = "#FFFF99"
                                elif status == "Durduruldu":
                                    original_bg = "#FF6347"
                            self.entries[sheet_name][prev_row_idx][col_idx].configure(fg_color=original_bg)
                self.selected_rows[sheet_name].clear()

            if row_idx in self.entries[sheet_name]:
                if row_idx in self.selected_rows[sheet_name]:
                    self.selected_rows[sheet_name].remove(row_idx)
                    for col_idx in range(len(columns)):
                        original_bg = "#3c3f41" if ctk.get_appearance_mode() == "Dark" else "#f9f9f9"
                        if status_col_idx != -1:
                            status = self.entries[sheet_name][row_idx][status_col_idx].cget("text")
                            if status == "Üretimde":
                                original_bg = "#90EE90"
                            elif status == "Bekliyor":
                                original_bg = "#FFFF99"
                            elif status == "Durduruldu":
                                original_bg = "#FF6347"
                        self.entries[sheet_name][row_idx][col_idx].configure(fg_color=original_bg)
                else:
                    self.selected_rows[sheet_name].add(row_idx)
                    for col_idx in range(len(columns)):
                        self.entries[sheet_name][row_idx][col_idx].configure(fg_color="#ADD8E6")

            if sheet_name in self.status_labels:
                self.status_labels[sheet_name].configure(
                    text=f"Hazır | Seçili: {len(self.selected_rows.get(sheet_name, set()))}"
                )
        except Exception:
            print(f"Select row error for {sheet_name}, row {row_idx}:\n{traceback.format_exc()}")
            if sheet_name in self.status_labels:
                self.status_labels[sheet_name].configure(text="Seçim hatası!")

    # === Start Edit ===
    def start_edit(self, row_idx, col_idx, sheet_name):
        try:
            if row_idx not in self.entries[sheet_name]:
                if sheet_name in self.status_labels:
                    self.status_labels[sheet_name].configure(text=f"Hata: Satır {row_idx} bulunamadı!")
                return

            inner_frame = self.inner_frames.get(
                sheet_name, self.inner_frames["Yıllar"] if sheet_name in self.excel_sheet_names else None
            )
            columns = [w.cget("text") for w in self.header_labels.get(sheet_name, [])]
            if not columns and sheet_name == "Yıllar":
                self.status_labels["Yıllar"].configure(text="Lütfen bir yıl seçin")
                return

            col_name = columns[col_idx]
            protected_columns = ["FİRMA", "MÜŞTERİ İŞ EMRİ", "SİPARİŞ NO",
                                 "STOK NUMARASI", "ADET", "SERİ NO", "KALEM NO"]

            if col_name in protected_columns and col_idx < 8:
                if sheet_name in self.status_labels:
                    self.status_labels[sheet_name].configure(text=f"{col_name} sütunu düzenlenemez!")
                return

            if self.current_entry:
                self.current_entry.destroy()
                self.current_entry = None

            old_value = self.entries[sheet_name][row_idx][col_idx].cget("text")

            entry = ctk.CTkEntry(inner_frame, width=100, font=("Roboto", 10), corner_radius=10)
            entry.grid(row=row_idx - 1, column=col_idx, padx=1, pady=1, sticky="nsew")
            entry.insert(0, old_value)
            entry.focus()
            self.current_entry = entry

            # === Düzeltilmiş save_edit artık burada içeride ===
            def save_edit(event=None):
                if not self.current_entry:
                    return
                try:
                    new_value = self.current_entry.get().strip()
                    if new_value == old_value:
                        self.current_entry.destroy()
                        self.current_entry = None
                        return

                    self.entries[sheet_name][row_idx][col_idx].configure(text=new_value)
                    excel_sheet_name = self.excel_sheet_names.get(sheet_name, "İŞ TAKİP")
                    sheet = self.main_wb[excel_sheet_name]
                    sheet.cell(row=row_idx, column=col_idx + 1, value=new_value or None)

                    # === Eğer 3EN İŞ EMRİ kolonunda güncelleme varsa ===
                    if col_name == "3EN İŞ EMRİ" and new_value:
                        if not re.match(r"^\d{4}-\d{5}$", new_value):
                            self.status_labels[sheet_name].configure(text="Geçersiz format: YYYY-NNNNN olmalı!")
                            self.current_entry.destroy()
                            self.current_entry = None
                            return

                        old_year = old_value.split("-")[0] if old_value else None
                        old_is_emri = old_value
                        year = new_value.split("-")[0]

                        lookup_result = self.vlookup(new_value, sheet_name)
                        if lookup_result:
                            row_data = [""] * len(columns)
                            row_data[col_idx] = new_value

                            for idx, col in enumerate(columns[:8]):
                                if col in lookup_result and col != "SON GÜNCELLEME":
                                    row_data[idx] = lookup_result.get(col, "")
                                    sheet.cell(row=row_idx, column=idx + 1, value=lookup_result.get(col, ""))
                                    self.entries[sheet_name][row_idx][idx].configure(text=lookup_result.get(col, ""))

                            firma = lookup_result.get("FİRMA", "")
                            current_time = datetime.now().strftime("%Y-%m-%d %H:%M")
                            row_data[-1] = current_time
                            sheet.cell(row=row_idx, column=len(columns), value=current_time)
                            self.entries[sheet_name][row_idx][len(columns) - 1].configure(text=current_time)

                            # === Eski değeri yıl sekmesinden sil ===
                            if old_is_emri and old_year:
                                for y in sorted(self.ref_files.keys()):
                                    if str(y) == old_year:
                                        year_sheet = self.main_wb[f"{y} İŞ TAKİBİ"]
                                        for r in range(2, year_sheet.max_row + 1):
                                            if year_sheet.cell(row=r, column=2).value == old_is_emri:
                                                year_sheet.delete_rows(r)
                                                break
                                        self.load_and_update_data(f"{y} İŞ TAKİBİ")
                                        break

                            # === Eski değeri alt sekmelerden sil ===
                            if firma in ["SST", "HBT", "MGEO", "REHİS"]:
                                sub_tab_excel = self.main_wb[firma]
                                for r in range(2, sub_tab_excel.max_row + 1):
                                    if sub_tab_excel.cell(row=r, column=2).value == old_is_emri:
                                        sub_tab_excel.delete_rows(r)
                                        break
                                self.load_and_update_data(f"Tüm İş Takibi - {firma}")

                            # === Yeni değeri yıl sekmesine ekle ===
                            for y in sorted(self.ref_files.keys()):
                                if str(y) == year:
                                    year_sheet = self.main_wb[f"{y} İŞ TAKİBİ"]
                                    year_columns = self.header_labels.get(f"{y} İŞ TAKİBİ", columns)
                                    year_row = row_data[:len(year_columns)]
                                    year_row[-1] = current_time

                                    exists = False
                                    for r in range(2, year_sheet.max_row + 1):
                                        if year_sheet.cell(row=r, column=2).value == new_value:
                                            exists = True
                                            for c_idx, val in enumerate(year_row):
                                                year_sheet.cell(row=r, column=c_idx + 1, value=val or None)
                                            break
                                    if not exists:
                                        year_sheet.append([v or None for v in year_row])

                                    self.load_and_update_data(f"{y} İŞ TAKİBİ")
                                    break

                            # === Yeni değeri alt sekmelere ekle ===
                            if firma in ["SST", "HBT", "MGEO", "REHİS"]:
                                sub_tab_sheet_name = f"Tüm İş Takibi - {firma}"
                                try:
                                    sub_tab_excel = self.main_wb[firma]
                                    sub_tab_columns = self.header_labels.get(sub_tab_sheet_name, [])
                                    sub_tab_row = row_data[:len(sub_tab_columns)]

                                    exists = False
                                    for r in range(2, sub_tab_excel.max_row + 1):
                                        if sub_tab_excel.cell(row=r, column=2).value == new_value:
                                            exists = True
                                            for c_idx, val in enumerate(sub_tab_row):
                                                sub_tab_excel.cell(row=r, column=c_idx + 1, value=val or None)
                                            break
                                    if not exists:
                                        sub_tab_excel.append([v or None for v in sub_tab_row])

                                    self.load_and_update_data(sub_tab_sheet_name)
                                except Exception:
                                    print(
                                        f"Alt sekme veri ekleme hatası ({sub_tab_sheet_name}):\n{traceback.format_exc()}")
                                    self.status_labels[sheet_name].configure(text="Alt sekme veri ekleme hatası!")

                        self.main_wb.save(self.main_file)

                    # === Eğer ATÖLYEYE ÇEKİLEN İŞLER tabında güncelleme varsa ===
                    elif col_name == "3EN İŞ EMRİ" and sheet_name == "ATÖLYEYE ÇEKİLEN İŞLER":
                        if not re.match(r"^\d{4}-\d{5}$", new_value):
                            self.status_labels[sheet_name].configure(text="Geçersiz format: YYYY-NNNNN olmalı!")
                            self.current_entry.destroy()
                            self.current_entry = None
                            return

                        lookup_result = self.vlookup(new_value, sheet_name)
                        if lookup_result:
                            for idx, col in enumerate(columns[:8]):
                                if col in lookup_result and col != "SON GÜNCELLEME":
                                    sheet.cell(row=row_idx, column=idx + 1, value=lookup_result.get(col, ""))
                                    self.entries[sheet_name][row_idx][idx].configure(text=lookup_result.get(col, ""))

                            current_time = datetime.now().strftime("%Y-%m-%d %H:%M")
                            sheet.cell(row=row_idx, column=len(columns), value=current_time)
                            self.entries[sheet_name][row_idx][len(columns) - 1].configure(text=current_time)

                        self.main_wb.save(self.main_file)

                    if self.current_entry:
                        self.current_entry.destroy()
                        self.current_entry = None

                    self.update_row_count(sheet_name)
                    if sheet_name in self.status_labels:
                        self.status_labels[sheet_name].configure(text=f"{col_name} güncellendi!")
                except Exception:
                    print(f"Save edit error for {sheet_name}, row {row_idx}, col {col_idx}:\n{traceback.format_exc()}")
                    if sheet_name in self.status_labels:
                        self.status_labels[sheet_name].configure(text="Düzenleme hatası!")

            # === Binding işlemleri ===
            entry.bind("<Return>", save_edit)
            entry.bind("<FocusOut>", save_edit)

        except Exception:
            print(f"Start edit error for {sheet_name}, row {row_idx}, col {col_idx}:\n{traceback.format_exc()}")
            if sheet_name in self.status_labels:
                self.status_labels[sheet_name].configure(text="Düzenleme hatası!")

        def move_to_next_cell(event):
            save_edit()
            if col_idx + 1 < len(columns):
                self.start_edit(row_idx, col_idx + 1, sheet_name)
            elif row_idx < max(self.entries[sheet_name].keys()):
                self.start_edit(row_idx + 1, 0, sheet_name)

        entry.bind("<Return>", move_to_next_cell)
        entry.bind("<FocusOut>", save_edit)
    # === Add Row ===
    def add_row(self, sheet_name):
        try:
            if sheet_name == "Yıllar" and not self.current_year:
                self.status_labels["Yıllar"].configure(text="Lütfen bir yıl seçin")
                return
            sheet_name = f"{self.current_year} İŞ TAKİBİ" if sheet_name == "Yıllar" else sheet_name

            inner_frame = self.inner_frames.get(
                sheet_name, self.inner_frames["Yıllar"] if sheet_name in self.excel_sheet_names else None
            )
            excel_sheet_name = self.excel_sheet_names.get(sheet_name, "İŞ TAKİP")
            sheet = self.main_wb[excel_sheet_name]

            columns = [w.cget("text") for w in self.header_labels.get(sheet_name, [])]
            if not columns:
                self.status_labels.get(sheet_name, self.status_labels["Yıllar"]).configure(text="Hata: Sütunlar yüklenemedi")
                return

            values = [""] * len(columns)
            sheet.append([None] * len(columns))
            self.main_wb.save(self.main_file)

            row_idx = sheet.max_row
            bg_color = "#3c3f41" if ctk.get_appearance_mode() == "Dark" else "#f9f9f9"
            self.entries[sheet_name][row_idx] = {}

            for col_idx, value in enumerate(values):
                label = ctk.CTkLabel(
                    inner_frame, text=value, font=("Roboto", 10), width=100, anchor="center",
                    fg_color=bg_color, text_color="#ffffff" if ctk.get_appearance_mode() == "Dark" else "#000000"
                )
                label.grid(row=row_idx - 1, column=col_idx, padx=1, pady=1, sticky="nsew")
                label.bind("<Double-1>", lambda e, r=row_idx, c=col_idx: self.start_edit(r, c, sheet_name))
                label.bind("<Button-1>", lambda e, r=row_idx: self.select_row(r, sheet_name, (e.state & 0x0004) != 0))
                label.bind("<MouseWheel>", lambda e: self.canvas.get(sheet_name, self.canvas["Yıllar"]).yview_scroll(
                    int(-1 * (e.delta / 120)), "units"
                ))
                self.entries[sheet_name][row_idx][col_idx] = label

            self.update_row_count(sheet_name)
            self.update_scrollregion(sheet_name)
            if sheet_name in self.status_labels:
                self.status_labels[sheet_name].configure(text="Yeni satır eklendi!")
        except Exception:
            print(f"Add row error for {sheet_name}:\n{traceback.format_exc()}")
            if sheet_name in self.status_labels:
                self.status_labels[sheet_name].configure(text="Satır ekleme hatası!")

    # === Delete Selected Rows ===
    def delete_selected_rows(self, sheet_name):
        try:
            if sheet_name == "Yıllar" and not self.current_year:
                self.status_labels["Yıllar"].configure(text="Lütfen bir yıl seçin")
                return
            sheet_name = f"{self.current_year} İŞ TAKİBİ" if sheet_name == "Yıllar" else sheet_name

            if not self.selected_rows.get(sheet_name, set()):
                if sheet_name in self.status_labels:
                    self.status_labels[sheet_name].configure(text="Seçili satır yok!")
                return

            excel_sheet_name = self.excel_sheet_names.get(sheet_name, "İŞ TAKİP")
            sheet = self.main_wb[excel_sheet_name]
            columns = [w.cget("text") for w in self.header_labels.get(sheet_name, [])]
            if not columns:
                self.status_labels.get(sheet_name, self.status_labels["Yıllar"]).configure(text="Hata: Sütunlar yüklenemedi")
                return

            for row_idx in sorted(self.selected_rows[sheet_name], reverse=True):
                if row_idx in self.entries[sheet_name]:
                    sheet.delete_rows(row_idx)
                    for col_idx in range(len(columns)):
                        widget = self.entries[sheet_name][row_idx][col_idx]
                        widget.destroy()
                    del self.entries[sheet_name][row_idx]

            self.selected_rows[sheet_name].clear()
            self.main_wb.save(self.main_file)
            self.load_and_update_data(sheet_name)
            self.update_scrollregion(sheet_name)
            if sheet_name in self.status_labels:
                self.status_labels[sheet_name].configure(text="Seçili satırlar silindi!")
        except Exception:
            print(f"Delete rows error for {sheet_name}:\n{traceback.format_exc()}")
            if sheet_name in self.status_labels:
                self.status_labels[sheet_name].configure(text="Satır silme hatası!")

    # === Export to Excel ===
    def export_to_excel(self, sheet_name):
        try:
            if sheet_name == "Yıllar" and not self.current_year:
                self.status_labels["Yıllar"].configure(text="Lütfen bir yıl seçin")
                return
            sheet_name = f"{self.current_year} İŞ TAKİBİ" if sheet_name == "Yıllar" else sheet_name

            backup_wb = openpyxl.Workbook()
            backup_sheet = backup_wb.active
            backup_sheet.title = sheet_name

            columns = [w.cget("text") for w in self.header_labels.get(sheet_name, [])]
            if not columns:
                self.status_labels.get(sheet_name, self.status_labels["Yıllar"]).configure(text="Hata: Sütunlar yüklenemedi")
                return

            for col_idx, col_name in enumerate(columns, start=1):
                backup_sheet.cell(row=1, column=col_idx, value=col_name)

            for row_idx in sorted(self.entries[sheet_name].keys()):
                for col_idx in self.entries[sheet_name][row_idx]:
                    value = self.entries[sheet_name][row_idx][col_idx].cget("text")
                    if value and value != "":
                        backup_sheet.cell(row=row_idx, column=col_idx + 1, value=value)

            timestamp = datetime.now().strftime("%d-%m-%Y_%H-%M")
            backup_file = os.path.join(self.backup_path, f"{self.user}_{sheet_name}_{timestamp}.xlsx")
            backup_wb.save(backup_file)

            if sheet_name in self.status_labels:
                self.status_labels[sheet_name].configure(text=f"Veriler {backup_file} olarak kaydedildi!")
        except Exception:
            print(f"Export to Excel error for {sheet_name}:\n{traceback.format_exc()}")
            if sheet_name in self.status_labels:
                self.status_labels[sheet_name].configure(text="Excel'e kaydetme hatası!")

    # === Export to CSV ===
    def export_to_csv(self, sheet_name):
        try:
            if sheet_name == "Yıllar" and not self.current_year:
                self.status_labels["Yıllar"].configure(text="Lütfen bir yıl seçin")
                return
            sheet_name = f"{self.current_year} İŞ TAKİBİ" if sheet_name == "Yıllar" else sheet_name

            timestamp = datetime.now().strftime("%d-%m-%Y_%H-%M")
            csv_file = os.path.join(self.backup_path, f"{self.user}_{sheet_name}_{timestamp}.csv")

            columns = [w.cget("text") for w in self.header_labels.get(sheet_name, [])]
            if not columns:
                self.status_labels.get(sheet_name, self.status_labels["Yıllar"]).configure(text="Hata: Sütunlar yüklenemedi")
                return

            if os.access(self.backup_path, os.W_OK):
                with open(csv_file, 'w', newline='', encoding='utf-8-sig') as f:
                    writer = csv.writer(f)
                    writer.writerow(columns)
                    for row_idx in sorted(self.entries[sheet_name].keys()):
                        row = [self.entries[sheet_name][row_idx][i].cget("text") for i in range(len(columns))]
                        writer.writerow(row)
                if sheet_name in self.status_labels:
                    self.status_labels[sheet_name].configure(text=f"Veriler {csv_file} olarak CSV formatında kaydedildi!")
            else:
                if sheet_name in self.status_labels:
                    self.status_labels[sheet_name].configure(text=f"Hata: {self.backup_path} dizinine yazma izni yok!")
        except Exception:
            print(f"Export to CSV error for {sheet_name}:\n{traceback.format_exc()}")
            if sheet_name in self.status_labels:
                self.status_labels[sheet_name].configure(text="CSV'ye kaydetme hatası!")
    # === Load From Backup ===
    def load_from_backup(self, sheet_name):
        try:
            if sheet_name == "Yıllar" and not self.current_year:
                self.status_labels["Yıllar"].configure(text="Lütfen bir yıl seçin")
                return

            sheet_name = f"{self.current_year} İŞ TAKİBİ" if sheet_name == "Yıllar" else sheet_name

            file_path = filedialog.askopenfilename(
                initialdir=self.backup_path,
                filetypes=[("Excel files", "*.xlsx"), ("CSV files", "*.csv"), ("All files", "*.*")]
            )
            if not file_path:
                return

            inner_frame = self.inner_frames.get(
                sheet_name,
                self.inner_frames["Yıllar"] if sheet_name in self.excel_sheet_names else None
            )
            excel_sheet_name = self.excel_sheet_names.get(sheet_name, "İŞ TAKİP")
            sheet = self.main_wb[excel_sheet_name]

            columns = [w.cget("text") for w in self.header_labels.get(sheet_name, [])]
            if not columns:
                self.status_labels.get(sheet_name, self.status_labels["Yıllar"]).configure(
                    text="Hata: Sütunlar yüklenemedi")
                return

            for widget in inner_frame.winfo_children()[len(columns):]:
                widget.destroy()
            self.entries[sheet_name] = {}

            sheet.delete_rows(2, sheet.max_row)

            if file_path.endswith('.xlsx'):
                wb = openpyxl.load_workbook(file_path)
                ws = wb[excel_sheet_name] if excel_sheet_name in wb.sheetnames else wb.active
                for idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
                    values = [str(v) if v is not None else "" for v in row[:len(columns)]]
                    sheet.append([None if v == "" else v for v in values])

            elif file_path.endswith('.csv'):
                df = pd.read_csv(file_path, encoding='utf-8-sig')
                if not df.empty:
                    for idx, row in df.iterrows():
                        values = [str(row.get(col, "")) for col in columns]
                        sheet.append([None if v == "" else v for v in values])

            self.main_wb.save(self.main_file)
            self.load_and_update_data(sheet_name)

            # === Yedekten yüklenen verileri alt sekmelere + yıllara yazdır ===
            if sheet_name == "Tüm İş Takibi - İŞ TAKİP":
                for row_idx, row in enumerate(self.main_wb["İŞ TAKİP"].iter_rows(min_row=2, values_only=True), start=2):
                    if row and row[1]:  # 3EN İŞ EMRİ doluysa
                        self.update_related_tabs(row_idx, row)

            if sheet_name in self.status_labels:
                self.status_labels[sheet_name].configure(
                    text=f"{os.path.basename(file_path)} dosyasından veri yüklendi!"
                )

        except Exception:
            print(f"Load from backup error for {sheet_name}:\n{traceback.format_exc()}")
            if sheet_name in self.status_labels:
                self.status_labels[sheet_name].configure(text="Yedek yükleme hatası!")
    def update_related_tabs(self, row_idx, row_values):
        try:
            firma = row_values[0] or ""
            is_emri = row_values[1] or ""

            # === Eğer 3EN İŞ EMRİ boşsa referanstan doldur ===
            if not is_emri and row_values:
                # Burada örnek olarak sipariş no veya stok numarası ile vlookup yapabilirsin
                # Ama genelde PLAN NO = 3EN İŞ EMRİ olduğu için doğrudan referanstan çekiyoruz
                possible_emri = None
                for year, file_path in self.ref_files.items():
                    try:
                        ref_data = self.ref_data_cache.get(year)
                        if ref_data is None:
                            sheet_name_ref = "Sheet1" if year >= 2024 else "Sayfa1"
                            ref_data = pd.read_excel(file_path, sheet_name=sheet_name_ref, header=0, dtype=str)
                            self.ref_data_cache[year] = ref_data

                        # PLAN NO sütunu üzerinden kontrol
                        if "PLAN NO" in ref_data.columns:
                            match = ref_data[ref_data["PLAN NO"].notna()]
                            if not match.empty:
                                possible_emri = match["PLAN NO"].iloc[0]
                                break
                    except Exception:
                        continue
                if possible_emri:
                    is_emri = possible_emri
                    row_values = list(row_values)
                    if len(row_values) > 1:
                        row_values[1] = is_emri  # 3EN İŞ EMRİ güncellendi
                    else:
                        row_values.append(is_emri)

            year = is_emri.split("-")[0] if "-" in is_emri else None
            current_time = datetime.now().strftime("%Y-%m-%d %H:%M")

            # === Firma sekmesine yaz ===
            if firma in ["SST", "HBT", "MGEO", "REHİS"]:
                sub_tab_excel = self.main_wb[firma]
                sub_row = [row_values[i] if i < 8 else "" for i in range(22)]
                exists = False
                for r in range(2, sub_tab_excel.max_row + 1):
                    if sub_tab_excel.cell(row=r, column=2).value == is_emri:
                        exists = True
                        for c_idx, val in enumerate(sub_row):
                            sub_tab_excel.cell(row=r, column=c_idx + 1, value=val or None)
                        break
                if not exists:
                    sub_tab_excel.append([v or None for v in sub_row])

            # === Yıl sekmesine yaz ===
            if year and year.isdigit() and int(year) in self.ref_files:
                year_sheet_name = f"{year} İŞ TAKİBİ"
                year_sheet = self.main_wb[year_sheet_name]
                year_row = [row_values[i] if i < 8 else "" for i in range(15)]
                year_row[-1] = current_time

                exists = False
                for r in range(2, year_sheet.max_row + 1):
                    if year_sheet.cell(row=r, column=2).value == is_emri:
                        exists = True
                        for c_idx, val in enumerate(year_row):
                            year_sheet.cell(row=r, column=c_idx + 1, value=val or None)
                        break
                if not exists:
                    year_sheet.append([v or None for v in year_row])

            self.main_wb.save(self.main_file)

        except Exception:
            print(f"update_related_tabs error:\n{traceback.format_exc()}")

    # === VLOOKUP ===
    def vlookup(self, is_emri, sheet_name):
        try:
            if not is_emri or "-" not in is_emri:
                self.status_labels[sheet_name].configure(text=f"Hata: Geçersiz 3EN İŞ EMRİ formatı: {is_emri}")
                return None

            year = is_emri.split("-")[0]
            if not year.isdigit() or int(year) not in self.ref_files:
                self.status_labels[sheet_name].configure(text=f"Hata: {is_emri} için {year} yılı desteklenmiyor!")
                return None

            # Cache kontrolü
            if int(year) not in self.ref_data_cache:
                file_path = self.ref_files[int(year)]
                sheet_name_ref = {"2025": "Sheet1", "2024": "Sheet1", "2023": "Sayfa1", "2022": "Sayfa1",
                                "2021": "Sayfa1", "2020": "Sayfa1"}[year]
                header_row = 0 if year == "2025" else 2
                try:
                    self.ref_data_cache[int(year)] = pd.read_excel(
                        file_path, sheet_name=sheet_name_ref, header=header_row, dtype=str, nrows=5000
                    )
                except Exception:
                    print(f"Referans verileri yükleme hatası ({year}):\n{traceback.format_exc()}")
                    self.status_labels[sheet_name].configure(text="Referans veri yükleme hatası!")
                    return None

            ref_data = self.ref_data_cache[int(year)]
            if "PLAN NO" not in ref_data.columns:
                self.status_labels[sheet_name].configure(text="Hata: Referans dosyasında 'PLAN NO' sütunu yok!")
                return None

            ref_data["PLAN NO"] = ref_data["PLAN NO"].astype(str).str.strip()
            result = ref_data[ref_data["PLAN NO"] == is_emri]

            if not result.empty:
                mapping = {
                    "FİRMA": "FİRMA",
                    "MÜŞTERİ İŞ EMRİ": "İŞ EMRİ",
                    "SİPARİŞ NO": "SİPARİŞ NO",
                    "STOK NUMARASI": "STOK NO",
                    "KALEM NO": "SAS KLM" if int(year) not in [2020, 2021] else None,
                    "SERİ NO": "SERİ NO",
                    "ADET": "ADET"
                }
                available_data = {}
                for target_col, source_col in mapping.items():
                    if source_col and source_col in result.columns:
                        value = result[source_col].iloc[0]
                        available_data[target_col] = value if pd.notna(value) else ""
                    elif target_col == "KALEM NO" and int(year) in [2020, 2021]:
                        available_data[target_col] = ""
                    else:
                        available_data[target_col] = ""

                return available_data
            else:
                self.status_labels[sheet_name].configure(text=f"Hata: {is_emri} {year} yılında bulunamadı!")
                return None
        except Exception:
            print(f"Vlookup error for {is_emri}:\n{traceback.format_exc()}")
            if sheet_name in self.status_labels:
                self.status_labels[sheet_name].configure(text="Vlookup hatası!")
            return None
    # === Update Row Count ===
    def update_row_count(self, sheet_name):
        try:
            row_count = len(self.entries.get(sheet_name, {}))
            if sheet_name in self.row_count_labels:
                self.row_count_labels[sheet_name].configure(text=f"Satır Sayısı: {row_count}")
        except Exception:
            print(f"Update row count error for {sheet_name}:\n{traceback.format_exc()}")
            if sheet_name in self.status_labels:
                self.status_labels[sheet_name].configure(text="Satır sayısı güncelleme hatası!")

    # === Update Scroll Region ===
    def update_scrollregion(self, sheet_name):
        try:
            canvas = self.canvas.get(sheet_name)
            inner_frame = self.inner_frames.get(sheet_name)
            if canvas and inner_frame:
                inner_frame.update_idletasks()
                canvas.configure(scrollregion=canvas.bbox("all"))
                if sheet_name in self.v_scrolls:
                    canvas.configure(yscrollcommand=self.v_scrolls[sheet_name].set,
                                    xscrollcommand=self.h_scrolls[sheet_name].set)
        except Exception:
            print(f"Update scrollregion error for {sheet_name}:\n{traceback.format_exc()}")
            if sheet_name in self.status_labels:
                self.status_labels[sheet_name].configure(text="Kaydırma hatası!")

    # === Schedule Backup ===
    def schedule_backup(self):
        # İlk yedeklemeyi hemen al, sonra her saat başı
        self.backup_file()
        self.root.after(3600000, self.schedule_backup)

    # === Save State (Column Widths) ===
    def save_state(self, sheet_name):
        try:
            if sheet_name == "Yıllar" and not self.current_year:
                self.status_labels["Yıllar"].configure(text="Lütfen bir yıl seçin")
                return
            sheet_name = f"{self.current_year} İŞ TAKİBİ" if sheet_name == "Yıllar" else sheet_name

            columns = [w.cget("text") for w in self.header_labels.get(sheet_name, [])]
            if not columns:
                self.status_labels.get(sheet_name, self.status_labels["Yıllar"]).configure(text="Hata: Sütunlar yüklenemedi")
                return

            for col in columns:
                self.column_widths[(sheet_name, col)] = 100  # Varsayılan genişlik

            with open(f"{self.user}_column_widths.json", 'w') as f:
                json.dump(self.column_widths, f)

            if sheet_name in self.status_labels:
                self.status_labels[sheet_name].configure(text="Kolon genişlikleri kaydedildi!")
        except Exception:
            print(f"Save state error for {sheet_name}:\n{traceback.format_exc()}")
            if sheet_name in self.status_labels:
                self.status_labels[sheet_name].configure(text="Durum kaydetme hatası!")

    # === Toggle Theme ===
    def toggle_theme(self):
        try:
            self.theme = "light" if self.theme == "dark" else "dark"
            ctk.set_appearance_mode(self.theme)

            for sheet_name in self.inner_frames:
                if sheet_name != "Yıllar" or self.current_year:
                    effective_sheet = f"{self.current_year} İŞ TAKİBİ" if sheet_name == "Yıllar" else sheet_name
                    for header in self.header_labels.get(effective_sheet, []):
                        header.configure(text_color="#ffffff" if self.theme == "dark" else "#000000")
                    self.load_and_update_data(effective_sheet)

                bg = "#2b2b2b" if self.theme == "dark" else "#f9f9f9"
                self.canvas[sheet_name].configure(bg=bg)

            if self.current_tab in self.status_labels:
                self.status_labels[self.current_tab].configure(
                    text=f"Tema: {self.theme.capitalize()} | Seçili: {len(self.selected_rows.get(self.current_tab, set()))}"
                )
        except Exception:
            print(f"Toggle theme error:\n{traceback.format_exc()}")
            if self.current_tab in self.status_labels:
                self.status_labels[self.current_tab].configure(text="Tema değiştirme hatası!")
    # === Show Shortcuts ===
    def show_shortcuts(self):
        try:
            shortcuts = """
            Kısayol Listesi:
            - Ctrl+N: Yeni satır ekle
            - Ctrl+D: Seçili satırları sil
            - Ctrl+S: Kolon genişliklerini kaydet
            - F1: Kısayol listesini göster
            """
            ctk.CTkLabel(self.main_frame, text=shortcuts, font=("Roboto", 12), wraplength=500).pack(pady=10)
        except Exception:
            print(f"Show shortcuts error:\n{traceback.format_exc()}")
            if self.current_tab in self.status_labels:
                self.status_labels[self.current_tab].configure(text="Kısayol gösterme hatası!")

# === Main Entry Point ===
if __name__ == "__main__":
    root = ctk.CTk()
    root.update_idletasks()
    app = ProductionTrackerApp(root)
    root.mainloop()
