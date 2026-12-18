import os
import csv
import subprocess
import sys
from datetime import datetime
from typing import Optional
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

BULAN_ID = [
    "", "Januari", "Februari", "Maret", "April", "Mei", "Juni",
    "Juli", "Agustus", "September", "Oktober", "November", "Desember"
]


def format_rp(nilai: float) -> str:
    try:
        val = int(round(float(nilai)))
    except Exception:
        val = 0
    neg = val < 0
    s = f"{abs(val):,}".replace(",", ".")
    return f"-Rp {s}" if neg else f"Rp {s}"


def nama_bulan_id(dt: datetime) -> str:
    return BULAN_ID[dt.month]


class SmartSavingsVBStyleApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("SmartSavings Pro - Multi Buku Tabungan, Pindah Buku, Filter Alur Kas & Perencanaan")
        self.geometry("1180x695")
        self.minsize(1100, 665)
        # Latar belakang utama persis Form VB2008: Color.FromArgb(240, 244, 248) -> #F0F4F8
        self.configure(bg="#F0F4F8")

        if getattr(sys, "frozen", False):
            app_dir = os.path.dirname(sys.executable)
        else:
            app_dir = os.path.dirname(os.path.abspath(__file__))

        self.base_folder = os.path.join(app_dir, "Data_Tabungan")
        os.makedirs(self.base_folder, exist_ok=True)

        self.file_master_tabungan = os.path.join(self.base_folder, "Daftar_Kategori_Tabungan.csv")
        self.file_master_sumber = os.path.join(self.base_folder, "Daftar_Sumber_Keperluan.csv")
        self.file_perencanaan = os.path.join(self.base_folder, "Daftar_Perencanaan.csv")

        self.daftar_tabungan = []
        self.master_sumber = []
        self.transaksi = []
        self.perencanaan = []

        self.setup_vb_style()
        self.build_vb_layout()

        self.muat_daftar_sumber()
        self.muat_daftar_tabungan()
        self.muat_daftar_perencanaan()
        self.muat_data_bulan_ini()

        self.tampilkan_halaman("dashboard")

    # =========================================================================
    # 1. STYLING KLASIK WINDOWS / VISUAL BASIC 2008 (DataGridView & ComboBox)
    # =========================================================================
    def setup_vb_style(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass

        # Tampilan DataGridView VB2008: Header Navy (#1E3A8A), teks putih tebal, grid halus
        style.configure(
            "VB.Treeview",
            font=("Segoe UI", 9),
            rowheight=27,
            background="#FFFFFF",
            fieldbackground="#FFFFFF",
            foreground="#0F172A",
            borderwidth=1,
            relief="solid"
        )
        style.configure(
            "VB.Treeview.Heading",
            font=("Segoe UI", 9, "bold"),
            background="#1E3A8A",
            foreground="#FFFFFF",
            relief="flat",
            padding=(6, 6)
        )
        style.map("VB.Treeview.Heading", background=[("active", "#1D4ED8")])
        style.map(
            "VB.Treeview",
            background=[("selected", "#DBEAFE")],
            foreground=[("selected", "#0F172A")]
        )

        style.configure("VB.TCombobox", padding=3, font=("Segoe UI", 9))

    # =========================================================================
    # 2. TATA LETAK PERSIS FORM DESIGNER VB2008 (245px Sidebar, 68px Header)
    # =========================================================================
    def build_vb_layout(self):
        # --- SIDEBAR KIRI (Width = 245, BackColor = FromArgb(24, 34, 56) / #182238) ---
        self.pnl_sidebar = tk.Frame(self, bg="#182238", width=245)
        self.pnl_sidebar.pack(side="left", fill="y")
        self.pnl_sidebar.pack_propagate(False)

        # Logo Banner Atas (Height = 68, BackColor = FromArgb(18, 26, 44) / #121A2C)
        lbl_logo = tk.Label(
            self.pnl_sidebar,
            text="💰 SMART TABUNGAN",
            bg="#121A2C",
            fg="#FFFFFF",
            font=("Segoe UI", 12, "bold"),
            height=3
        )
        lbl_logo.pack(fill="x")

        # Kotak Selector Kantong Tabungan Aktif (BackColor = FromArgb(30, 41, 59) / #1E293B)
        pnl_akun = tk.Frame(self.pnl_sidebar, bg="#1E293B", padx=10, pady=8)
        pnl_akun.pack(fill="x", padx=10, pady=(10, 12))

        tk.Label(
            pnl_akun,
            text="KATEGORI TABUNGAN AKTIF:",
            bg="#1E293B",
            fg="#94A3B8",
            font=("Segoe UI", 8, "bold")
        ).pack(anchor="w")

        row_akun = tk.Frame(pnl_akun, bg="#1E293B")
        row_akun.pack(fill="x", pady=(5, 0))

        self.var_tabungan_aktif = tk.StringVar(value="Semua Tabungan")
        self.cmb_tabungan_aktif = ttk.Combobox(
            row_akun, textvariable=self.var_tabungan_aktif,
            state="readonly", style="VB.TCombobox", width=18
        )
        self.cmb_tabungan_aktif.pack(side="left", fill="x", expand=True)
        self.cmb_tabungan_aktif.bind("<<ComboboxSelected>>", self.on_tabungan_aktif_changed)

        btn_plus_tab = tk.Button(
            row_akun, text="+",
            bg="#10B981", fg="#FFFFFF", activebackground="#059669", activeforeground="#FFFFFF",
            font=("Segoe UI", 9, "bold"), relief="flat", bd=0, cursor="hand2", width=3,
            command=lambda: self.tampilkan_halaman("kelola")
        )
        btn_plus_tab.pack(side="left", padx=(5, 0))

        # Tombol Menu Navigasi VB2008 (Height ~ 40px, BackColor = #182238, Active = #2563EB)
        self.menu_buttons = {}
        menus = [
            ("dashboard", "  📊  Dashboard & Grafik"),
            ("transaksi", "  ➕  Input Transaksi"),
            ("pindah", "  🔄  Pindah Buku / Transfer"),
            ("riwayat", "  📋  Riwayat & Filter Alur Kas"),
            ("perencanaan", "  📅  Perencanaan & Anggaran"),
            ("kelola", "  ⚙️  Kelola Tabungan & Kategori"),
        ]
        for key, text_btn in menus:
            btn = tk.Button(
                self.pnl_sidebar,
                text=text_btn,
                anchor="w",
                padx=12,
                bg="#182238",
                fg="#CBD5E1",
                activebackground="#2563EB",
                activeforeground="#FFFFFF",
                font=("Segoe UI", 10),
                relief="flat",
                bd=0,
                cursor="hand2",
                height=2,
                command=lambda k=key: self.tampilkan_halaman(k)
            )
            btn.pack(fill="x", padx=10, pady=2)
            self.menu_buttons[key] = btn

        # Garis Pemisah Sidebar (BorderStyle.FixedSingle, #334155)
        tk.Frame(self.pnl_sidebar, bg="#334155", height=1).pack(fill="x", padx=14, pady=12)

        # Tombol Buka Folder Excel Bulan Ini
        btn_folder = tk.Button(
            self.pnl_sidebar,
            text="  📂  Folder Excel Bulan Ini",
            anchor="w",
            padx=12,
            bg="#182238",
            fg="#CBD5E1",
            activebackground="#334155",
            activeforeground="#FFFFFF",
            font=("Segoe UI", 10),
            relief="flat",
            bd=0,
            cursor="hand2",
            height=2,
            command=self.buka_folder_bulan_ini
        )
        btn_folder.pack(fill="x", padx=10, pady=2)

        # Tombol Extract Excel (BackColor = FromArgb(16, 185, 129) / #10B981)
        btn_excel = tk.Button(
            self.pnl_sidebar,
            text="  📊  Extract ke Excel (.xls)",
            anchor="w",
            padx=12,
            bg="#10B981",
            fg="#FFFFFF",
            activebackground="#059669",
            activeforeground="#FFFFFF",
            font=("Segoe UI", 10, "bold"),
            relief="flat",
            bd=0,
            cursor="hand2",
            height=2,
            command=self.tombol_extract_excel
        )
        btn_excel.pack(fill="x", padx=10, pady=(6, 10))

        # --- AREA KANAN (HEADER + PANEL KONTEN) ---
        right_area = tk.Frame(self, bg="#F0F4F8")
        right_area.pack(side="left", fill="both", expand=True)

        # Header Atas (Height = 68, BackColor = White)
        pnl_header = tk.Frame(right_area, bg="#FFFFFF", height=68, padx=22)
        pnl_header.pack(fill="x")
        pnl_header.pack_propagate(False)

        # Garis batas bawah header tipis seperti panel WinForms
        tk.Frame(right_area, bg="#E2E8F0", height=1).pack(fill="x")

        hdr_left = tk.Frame(pnl_header, bg="#FFFFFF")
        hdr_left.pack(side="left", pady=10)

        self.lbl_title = tk.Label(
            hdr_left,
            text="Dashboard Ringkasan Tabungan",
            bg="#FFFFFF",
            fg="#1E293B",
            font=("Segoe UI", 14, "bold")
        )
        self.lbl_title.pack(anchor="w")

        self.lbl_badge_tabungan = tk.Label(
            hdr_left,
            text="Menampilkan: Semua Tabungan",
            bg="#FFFFFF",
            fg="#2563EB",
            font=("Segoe UI", 9, "bold")
        )
        self.lbl_badge_tabungan.pack(anchor="w")

        now = datetime.now()
        self.lbl_periode = tk.Label(
            pnl_header,
            text=f"Periode: {nama_bulan_id(now)} {now.year}",
            bg="#FFFFFF",
            fg="#10B981",
            font=("Segoe UI", 10, "bold")
        )
        self.lbl_periode.pack(side="right", pady=20)

        # Panel Utama Konten (Padding = 18)
        self.pnl_main = tk.Frame(right_area, bg="#F0F4F8", padx=18, pady=18)
        self.pnl_main.pack(fill="both", expand=True)

        self.pages = {}
        self.build_page_dashboard()
        self.build_page_transaksi()
        self.build_page_pindah_buku()
        self.build_page_riwayat()
        self.build_page_perencanaan()
        self.build_page_kelola()

    def tampilkan_halaman(self, key: str):
        for frame in self.pages.values():
            frame.pack_forget()

        for k, btn in self.menu_buttons.items():
            if k == key:
                btn.configure(bg="#2563EB", fg="#FFFFFF", font=("Segoe UI", 10, "bold"))
            else:
                btn.configure(bg="#182238", fg="#CBD5E1", font=("Segoe UI", 10))

        titles = {
            "dashboard": "Dashboard Ringkasan Tabungan",
            "transaksi": "Input Transaksi Setor / Tarik",
            "pindah": "Pindah Buku / Transfer Antar Tabungan",
            "riwayat": "Riwayat Mutasi & Filter Alur Kas",
            "perencanaan": "Perencanaan Pemasukan & Anggaran Pengeluaran",
            "kelola": "Kelola Kantong Tabungan, Sumber & Keperluan",
        }
        self.lbl_title.configure(text=titles.get(key, "SmartSavings Pro"))
        self.pages[key].pack(fill="both", expand=True)

        if key == "dashboard":
            self.gambar_grafik()
        elif key == "pindah":
            self.perbarui_label_saldo_pindah_buku()
        elif key == "riwayat":
            self.terapkan_filter_alur_kas()

    # =========================================================================
    # 3. HALAMAN DASHBOARD & GRAFIK (PERSIS GDI+ VB2008)
    # =========================================================================
    def build_page_dashboard(self):
        page = tk.Frame(self.pnl_main, bg="#F0F4F8")
        self.pages["dashboard"] = page

        # 3 Kartu Ringkasan Atas (Height = 110, Strip Kiri Warna 6px)
        cards_row = tk.Frame(page, bg="#F0F4F8")
        cards_row.pack(fill="x")

        def make_vb_card(parent, accent_hex, title_text):
            card = tk.Frame(parent, bg="#FFFFFF", height=110, highlightbackground="#E2E8F0", highlightthickness=1)
            card.pack(side="left", fill="x", expand=True, padx=5)
            card.pack_propagate(False)

            strip = tk.Frame(card, bg=accent_hex, width=6)
            strip.pack(side="left", fill="y")

            body = tk.Frame(card, bg="#FFFFFF", padx=16, pady=14)
            body.pack(side="left", fill="both", expand=True)

            tk.Label(
                body, text=title_text,
                bg="#FFFFFF", fg="#64748B", font=("Segoe UI", 9, "bold")
            ).pack(anchor="w")

            lbl_val = tk.Label(
                body, text="Rp 0",
                bg="#FFFFFF", fg="#1E293B", font=("Segoe UI", 15, "bold")
            )
            lbl_val.pack(anchor="w", pady=(10, 0))
            return lbl_val

        self.lbl_card_saldo = make_vb_card(cards_row, "#2563EB", "TOTAL SALDO SAAT INI")
        self.lbl_card_masuk = make_vb_card(cards_row, "#10B981", "PEMASUKAN BULAN INI")
        self.lbl_card_keluar = make_vb_card(cards_row, "#EF4444", "PENGELUARAN BULAN INI")

        # Panel Grafik Bawah (BackColor = White)
        chart_box = tk.Frame(page, bg="#FFFFFF", padx=18, pady=14, highlightbackground="#E2E8F0", highlightthickness=1)
        chart_box.pack(fill="both", expand=True, padx=5, pady=(16, 0))

        tk.Label(
            chart_box,
            text="Grafik Arus Kas & Sebaran Saldo per Kategori Tabungan",
            bg="#FFFFFF",
            fg="#1E293B",
            font=("Segoe UI", 11, "bold")
        ).pack(anchor="w", pady=(0, 8))

        self.canvas_chart = tk.Canvas(chart_box, bg="#FFFFFF", highlightthickness=0)
        self.canvas_chart.pack(fill="both", expand=True)
        self.canvas_chart.bind("<Configure>", lambda e: self.gambar_grafik())

    def gambar_grafik(self):
        if not hasattr(self, "canvas_chart"):
            return
        c = self.canvas_chart
        c.delete("all")
        w = max(c.winfo_width(), 820)
        h = max(c.winfo_height(), 340)

        masuk, keluar, saldo, saldo_per_akun = self.hitung_ringkasan_aktif()
        max_val = max(masuk, keluar, abs(saldo), 100000)

        base_y = h - 42
        chart_h = max(base_y - 45, 130)
        bar_w = 64

        # Sumbu X & Y Grafik Batang (Pens.LightGray)
        c.create_line(45, 25, 45, base_y, fill="#CBD5E1", width=2)
        c.create_line(45, base_y, 395, base_y, fill="#CBD5E1", width=2)

        bars = [
            (85, masuk, "#10B981", "Pemasukan"),
            (190, keluar, "#EF4444", "Pengeluaran"),
            (295, max(0, saldo), "#2563EB", "Saldo Akhir"),
        ]
        for x, val, color, label in bars:
            bh = int((val / max_val) * chart_h)
            if bh < 4 and val > 0:
                bh = 4
            y_top = base_y - bh
            c.create_rectangle(x, y_top, x + bar_w, base_y, fill=color, outline="")
            c.create_text(x + bar_w // 2, base_y + 14, text=label, fill="#475569", font=("Segoe UI", 9, "bold"))
            c.create_text(
                x + bar_w // 2, y_top - 12,
                text=f"Rp {int(val // 1000):,}k".replace(",", "."),
                fill="#0F172A", font=("Segoe UI", 8)
            )

        # Grafik Donat Sebaran Saldo per Tabungan (Persis GDI+ FillPie + Lubang Putih)
        palet = ["#2563EB", "#10B981", "#F59E0B", "#8B5CF6", "#EC4899", "#14B8A6"]
        total_pos = sum(v for v in saldo_per_akun.values() if v > 0)
        cx, cy, r_out, r_in = 540, 145, 92, 46

        if total_pos > 0:
            start_ang = 90.0
            idx_w = 0
            leg_y = 45
            for tab in self.daftar_tabungan:
                nama = tab["Nama_Tabungan"]
                val = saldo_per_akun.get(nama, 0.0)
                if val > 0:
                    extent = -(val / total_pos) * 360.0
                    clr = palet[idx_w % len(palet)]
                    c.create_arc(
                        cx - r_out, cy - r_out, cx + r_out, cy + r_out,
                        start=start_ang, extent=extent, fill=clr, outline="#FFFFFF", width=2
                    )
                    c.create_rectangle(660, leg_y, 672, leg_y + 12, fill=clr, outline="")
                    pct = int(round((val / total_pos) * 100))
                    c.create_text(
                        680, leg_y + 6, anchor="w",
                        text=f"{nama} ({pct}%)", fill="#1E293B", font=("Segoe UI", 9, "bold")
                    )
                    leg_y += 24
                    start_ang += extent
                    idx_w += 1

            c.create_oval(cx - r_in, cy - r_in, cx + r_in, cy + r_in, fill="#FFFFFF", outline="")
            c.create_text(cx, cy, text="Sebaran\nTabungan", fill="#334155", font=("Segoe UI", 9, "bold"), justify="center")
        else:
            c.create_oval(cx - r_out, cy - r_out, cx + r_out, cy + r_out, outline="#CBD5E1", width=2)
            c.create_text(cx, cy, text="Belum ada\nsaldo tabungan", fill="#64748B", font=("Segoe UI", 9), justify="center")

    # =========================================================================
    # 4. HALAMAN INPUT TRANSAKSI (KARTU PUTIH KIRI PERSIS VB2008)
    # =========================================================================
    def build_page_transaksi(self):
        page = tk.Frame(self.pnl_main, bg="#F0F4F8")
        self.pages["transaksi"] = page

        # Kartu 540px di kiri atas persis Panel(Width=520, Height=475) pada VB2008
        card = tk.Frame(page, bg="#FFFFFF", width=540, padx=24, pady=20, highlightbackground="#E2E8F0", highlightthickness=1)
        card.pack(anchor="nw")

        tk.Label(
            card, text="Catat Transaksi Tabungan Baru",
            bg="#FFFFFF", fg="#0F172A", font=("Segoe UI", 13, "bold")
        ).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 12))

        tk.Label(card, text="Pilih Kategori Tabungan", bg="#FFFFFF", fg="#2563EB", font=("Segoe UI", 10, "bold")).grid(row=1, column=0, sticky="w")
        self.var_tabungan_input = tk.StringVar()
        self.cmb_tabungan_input = ttk.Combobox(card, textvariable=self.var_tabungan_input, state="readonly", style="VB.TCombobox", width=52)
        self.cmb_tabungan_input.grid(row=2, column=0, columnspan=3, sticky="we", pady=(3, 10))

        tk.Label(card, text="Tanggal Transaksi (DD/MM/YYYY)", bg="#FFFFFF", fg="#334155", font=("Segoe UI", 10)).grid(row=3, column=0, sticky="w")
        self.var_tgl_trx = tk.StringVar(value=datetime.now().strftime("%d/%m/%Y"))
        tk.Entry(card, textvariable=self.var_tgl_trx, font=("Segoe UI", 10), relief="solid", bd=1).grid(row=4, column=0, columnspan=3, sticky="we", pady=(3, 10), ipady=3)

        tk.Label(card, text="Jenis Transaksi", bg="#FFFFFF", fg="#334155", font=("Segoe UI", 10)).grid(row=5, column=0, sticky="w")
        self.var_jenis_trx = tk.StringVar(value="Setor Tunai (Masuk)")
        self.cmb_jenis_trx = ttk.Combobox(
            card, textvariable=self.var_jenis_trx, state="readonly", style="VB.TCombobox",
            values=["Setor Tunai (Masuk)", "Tarik Tunai (Keluar)"], width=25
        )
        self.cmb_jenis_trx.grid(row=6, column=0, sticky="we", padx=(0, 10), pady=(3, 10))
        self.cmb_jenis_trx.bind("<<ComboboxSelected>>", lambda e: self.perbarui_opsi_sumber_keperluan())

        self.lbl_kat_trx = tk.Label(card, text="Sumber Pemasukan", bg="#FFFFFF", fg="#10B981", font=("Segoe UI", 10, "bold"))
        self.lbl_kat_trx.grid(row=5, column=1, sticky="w")
        self.var_kategori_trx = tk.StringVar()
        self.cmb_kategori_trx = ttk.Combobox(card, textvariable=self.var_kategori_trx, state="readonly", style="VB.TCombobox", width=26)
        self.cmb_kategori_trx.grid(row=6, column=1, sticky="we", pady=(3, 10))

        tk.Button(
            card, text="+", bg="#2563EB", fg="#FFFFFF", font=("Segoe UI", 10, "bold"),
            relief="flat", bd=0, cursor="hand2", width=3,
            command=lambda: self.tampilkan_halaman("kelola")
        ).grid(row=6, column=2, padx=(6, 0), pady=(3, 10))

        tk.Label(card, text="Nominal (Rp)", bg="#FFFFFF", fg="#334155", font=("Segoe UI", 10)).grid(row=7, column=0, sticky="w")
        self.var_nominal_trx = tk.StringVar()
        tk.Entry(card, textvariable=self.var_nominal_trx, font=("Segoe UI", 11, "bold"), relief="solid", bd=1).grid(row=8, column=0, columnspan=3, sticky="we", pady=(3, 10), ipady=3)

        tk.Label(card, text="Keterangan / Catatan", bg="#FFFFFF", fg="#334155", font=("Segoe UI", 10)).grid(row=9, column=0, sticky="w")
        self.txt_ket_trx = tk.Text(card, height=3, font=("Segoe UI", 10), relief="solid", bd=1)
        self.txt_ket_trx.grid(row=10, column=0, columnspan=3, sticky="we", pady=(3, 14))

        tk.Button(
            card, text="💾  SIMPAN & PERBAHARUI EXCEL", bg="#10B981", fg="#FFFFFF",
            activebackground="#059669", activeforeground="#FFFFFF",
            font=("Segoe UI", 10, "bold"), relief="flat", bd=0, cursor="hand2", height=2,
            command=self.proses_simpan_transaksi
        ).grid(row=11, column=0, columnspan=3, sticky="we")

    # =========================================================================
    # 5. HALAMAN PINDAH BUKU / TRANSFER ANTAR TABUNGAN
    # =========================================================================
    def build_page_pindah_buku(self):
        page = tk.Frame(self.pnl_main, bg="#F0F4F8")
        self.pages["pindah"] = page

        card = tk.Frame(page, bg="#FFFFFF", width=560, padx=24, pady=20, highlightbackground="#E2E8F0", highlightthickness=1)
        card.pack(anchor="nw")

        tk.Label(
            card, text="🔄 Pindah Buku / Transfer Antar Tabungan",
            bg="#FFFFFF", fg="#1E293B", font=("Segoe UI", 13, "bold")
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 12))

        tk.Label(card, text="Tanggal Pindah Buku (DD/MM/YYYY)", bg="#FFFFFF", fg="#334155", font=("Segoe UI", 10)).grid(row=1, column=0, sticky="w")
        self.var_tgl_trf = tk.StringVar(value=datetime.now().strftime("%d/%m/%Y"))
        tk.Entry(card, textvariable=self.var_tgl_trf, font=("Segoe UI", 10), relief="solid", bd=1).grid(row=2, column=0, columnspan=2, sticky="we", pady=(3, 10), ipady=3)

        tk.Label(card, text="Dari Tabungan Asal (Keluar)", bg="#FFFFFF", fg="#EF4444", font=("Segoe UI", 10, "bold")).grid(row=3, column=0, sticky="w")
        self.var_tab_asal = tk.StringVar()
        self.cmb_tab_asal = ttk.Combobox(card, textvariable=self.var_tab_asal, state="readonly", style="VB.TCombobox", width=27)
        self.cmb_tab_asal.grid(row=4, column=0, sticky="we", padx=(0, 14), pady=(3, 2))
        self.cmb_tab_asal.bind("<<ComboboxSelected>>", lambda e: self.perbarui_label_saldo_pindah_buku())

        self.lbl_saldo_asal = tk.Label(card, text="Saldo Asal: Rp 0", bg="#FFFFFF", fg="#475569", font=("Segoe UI", 9, "bold"))
        self.lbl_saldo_asal.grid(row=5, column=0, sticky="w", pady=(0, 10))

        tk.Label(card, text="Ke Tabungan Tujuan (Masuk)", bg="#FFFFFF", fg="#10B981", font=("Segoe UI", 10, "bold")).grid(row=3, column=1, sticky="w")
        self.var_tab_tujuan = tk.StringVar()
        self.cmb_tab_tujuan = ttk.Combobox(card, textvariable=self.var_tab_tujuan, state="readonly", style="VB.TCombobox", width=27)
        self.cmb_tab_tujuan.grid(row=4, column=1, sticky="we", pady=(3, 2))
        self.cmb_tab_tujuan.bind("<<ComboboxSelected>>", lambda e: self.perbarui_label_saldo_pindah_buku())

        self.lbl_saldo_tujuan = tk.Label(card, text="Saldo Tujuan: Rp 0", bg="#FFFFFF", fg="#475569", font=("Segoe UI", 9, "bold"))
        self.lbl_saldo_tujuan.grid(row=5, column=1, sticky="w", pady=(0, 10))

        tk.Label(card, text="Nominal Pindah (Rp)", bg="#FFFFFF", fg="#334155", font=("Segoe UI", 10)).grid(row=6, column=0, sticky="w")
        self.var_nom_trf = tk.StringVar()
        tk.Entry(card, textvariable=self.var_nom_trf, font=("Segoe UI", 11, "bold"), relief="solid", bd=1).grid(row=7, column=0, columnspan=2, sticky="we", pady=(3, 10), ipady=3)

        tk.Label(card, text="Catatan Pindah Buku", bg="#FFFFFF", fg="#334155", font=("Segoe UI", 10)).grid(row=8, column=0, sticky="w")
        self.txt_cat_trf = tk.Text(card, height=3, font=("Segoe UI", 10), relief="solid", bd=1)
        self.txt_cat_trf.grid(row=9, column=0, columnspan=2, sticky="we", pady=(3, 14))

        tk.Button(
            card, text="🔄  PROSES PINDAH BUKU SEKARANG", bg="#2563EB", fg="#FFFFFF",
            activebackground="#1D4ED8", activeforeground="#FFFFFF",
            font=("Segoe UI", 10, "bold"), relief="flat", bd=0, cursor="hand2", height=2,
            command=self.proses_pindah_buku
        ).grid(row=10, column=0, columnspan=2, sticky="we")

    # =========================================================================
    # 6. HALAMAN RIWAYAT & FILTER ALUR KAS
    # =========================================================================
    def build_page_riwayat(self):
        page = tk.Frame(self.pnl_main, bg="#F0F4F8")
        self.pages["riwayat"] = page

        top_bar = tk.Frame(page, bg="#FFFFFF", padx=12, pady=10, highlightbackground="#E2E8F0", highlightthickness=1)
        top_bar.pack(fill="x")

        row1 = tk.Frame(top_bar, bg="#FFFFFF")
        row1.pack(fill="x", pady=(0, 7))

        self.var_flt_tabungan = tk.StringVar(value="Semua Tabungan")
        self.cmb_flt_tabungan = ttk.Combobox(row1, textvariable=self.var_flt_tabungan, state="readonly", style="VB.TCombobox", width=19)
        self.cmb_flt_tabungan.pack(side="left", padx=(0, 6))
        self.cmb_flt_tabungan.bind("<<ComboboxSelected>>", lambda e: self.terapkan_filter_alur_kas())

        self.var_flt_arus = tk.StringVar(value="Semua Alur Kas")
        self.cmb_flt_arus = ttk.Combobox(
            row1, textvariable=self.var_flt_arus, state="readonly", style="VB.TCombobox", width=20,
            values=["Semua Alur Kas", "Pemasukan (Setor)", "Pengeluaran (Tarik)", "Pindah Buku (Transfer)"]
        )
        self.cmb_flt_arus.pack(side="left", padx=(0, 6))
        self.cmb_flt_arus.bind("<<ComboboxSelected>>", lambda e: self.terapkan_filter_alur_kas())

        self.var_flt_sumber = tk.StringVar(value="Semua Sumber / Keperluan")
        self.cmb_flt_sumber = ttk.Combobox(row1, textvariable=self.var_flt_sumber, state="readonly", style="VB.TCombobox", width=24)
        self.cmb_flt_sumber.pack(side="left", padx=(0, 6))
        self.cmb_flt_sumber.bind("<<ComboboxSelected>>", lambda e: self.terapkan_filter_alur_kas())

        tk.Label(row1, text="Cari:", bg="#FFFFFF", fg="#475569", font=("Segoe UI", 9)).pack(side="left", padx=(4, 3))
        self.var_flt_cari = tk.StringVar()
        ent_cari = tk.Entry(row1, textvariable=self.var_flt_cari, width=22, relief="solid", bd=1)
        ent_cari.pack(side="left", padx=(0, 6), ipady=2)
        ent_cari.bind("<KeyRelease>", lambda e: self.terapkan_filter_alur_kas())

        tk.Button(
            row1, text="Reset", bg="#64748B", fg="#FFFFFF", font=("Segoe UI", 9, "bold"),
            relief="flat", bd=0, cursor="hand2", padx=12, pady=3, command=self.reset_filter_alur_kas
        ).pack(side="left")

        row2 = tk.Frame(top_bar, bg="#FFFFFF")
        row2.pack(fill="x")

        self.var_chk_tgl = tk.BooleanVar(value=False)
        tk.Checkbutton(
            row2, text="Filter Tanggal Dari:", variable=self.var_chk_tgl,
            bg="#FFFFFF", font=("Segoe UI", 9, "bold"), command=self.terapkan_filter_alur_kas
        ).pack(side="left")

        today_str = datetime.now().strftime("%d/%m/%Y")
        self.var_tgl_dari = tk.StringVar(value=today_str)
        tk.Entry(row2, textvariable=self.var_tgl_dari, width=12, relief="solid", bd=1).pack(side="left", padx=4, ipady=2)

        tk.Label(row2, text="s/d:", bg="#FFFFFF", font=("Segoe UI", 9)).pack(side="left")
        self.var_tgl_sampai = tk.StringVar(value=today_str)
        tk.Entry(row2, textvariable=self.var_tgl_sampai, width=12, relief="solid", bd=1).pack(side="left", padx=4, ipady=2)

        tk.Button(
            row2, text="Terapkan Tanggal", bg="#2563EB", fg="#FFFFFF", font=("Segoe UI", 9),
            relief="flat", bd=0, cursor="hand2", padx=10, pady=3, command=self.terapkan_filter_alur_kas
        ).pack(side="left", padx=(4, 12))

        tk.Button(
            row2, text="🗑️ Hapus Transaksi", bg="#EF4444", fg="#FFFFFF", font=("Segoe UI", 9, "bold"),
            relief="flat", bd=0, cursor="hand2", padx=10, pady=4, command=self.hapus_transaksi_terpilih
        ).pack(side="right", padx=(6, 0))

        tk.Button(
            row2, text="📊 Extract Excel (.xls)", bg="#10B981", fg="#FFFFFF", font=("Segoe UI", 9, "bold"),
            relief="flat", bd=0, cursor="hand2", padx=10, pady=4, command=self.tombol_extract_excel
        ).pack(side="right")

        # Baris Ringkasan Filter (BackColor = FromArgb(241, 245, 249) / #F1F5F9)
        sum_bar = tk.Frame(page, bg="#F1F5F9", pady=8, padx=12, highlightbackground="#E2E8F0", highlightthickness=1)
        sum_bar.pack(fill="x")

        self.lbl_flt_masuk = tk.Label(sum_bar, text="Total Masuk (Filter): Rp 0", bg="#F1F5F9", fg="#10B981", font=("Segoe UI", 9, "bold"))
        self.lbl_flt_masuk.pack(side="left", padx=(0, 35))

        self.lbl_flt_keluar = tk.Label(sum_bar, text="Total Keluar (Filter): Rp 0", bg="#F1F5F9", fg="#EF4444", font=("Segoe UI", 9, "bold"))
        self.lbl_flt_keluar.pack(side="left", padx=(0, 35))

        self.lbl_flt_netto = tk.Label(sum_bar, text="Selisih / Arus Netto: Rp 0", bg="#F1F5F9", fg="#2563EB", font=("Segoe UI", 9, "bold"))
        self.lbl_flt_netto.pack(side="left")

        # DataGridView Riwayat
        cols = ("ID", "Tanggal", "Tabungan", "Jenis", "Sumber_Keperluan", "Masuk", "Keluar", "Saldo_Tabungan", "Keterangan")
        self.tree_riwayat = ttk.Treeview(page, columns=cols, show="headings", style="VB.Treeview")
        headers = {
            "ID": ("ID", 95),
            "Tanggal": ("Tanggal", 85),
            "Tabungan": ("Tabungan", 125),
            "Jenis": ("Jenis", 90),
            "Sumber_Keperluan": ("Sumber / Keperluan", 145),
            "Masuk": ("Masuk (Rp)", 100),
            "Keluar": ("Keluar (Rp)", 100),
            "Saldo_Tabungan": ("Saldo Tabungan", 110),
            "Keterangan": ("Keterangan", 160),
        }
        for col_id, (txt, wid) in headers.items():
            self.tree_riwayat.heading(col_id, text=txt)
            self.tree_riwayat.column(col_id, width=wid, anchor="e" if col_id in ("Masuk", "Keluar", "Saldo_Tabungan") else "w")
        self.tree_riwayat.pack(fill="both", expand=True)

    # =========================================================================
    # 7. HALAMAN PERENCANAAN & ANGGARAN
    # =========================================================================
    def build_page_perencanaan(self):
        page = tk.Frame(self.pnl_main, bg="#F0F4F8")
        self.pages["perencanaan"] = page

        form_box = tk.Frame(page, bg="#FFFFFF", padx=18, pady=14, highlightbackground="#E2E8F0", highlightthickness=1)
        form_box.pack(fill="x", pady=(0, 10))

        tk.Label(
            form_box, text="📅 Buat Rencana Pemasukan, Anggaran Belanja & Target",
            bg="#FFFFFF", fg="#0F172A", font=("Segoe UI", 12, "bold")
        ).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 8))

        tk.Label(form_box, text="Nama Rencana / Tujuan", bg="#FFFFFF", font=("Segoe UI", 9)).grid(row=1, column=0, sticky="w")
        self.var_nama_rencana = tk.StringVar()
        tk.Entry(form_box, textvariable=self.var_nama_rencana, width=32, relief="solid", bd=1).grid(row=2, column=0, sticky="we", padx=(0, 10), pady=(2, 8), ipady=2)

        tk.Label(form_box, text="Target Tanggal (DD/MM/YYYY)", bg="#FFFFFF", font=("Segoe UI", 9)).grid(row=1, column=1, sticky="w")
        self.var_tgl_rencana = tk.StringVar(value=datetime.now().strftime("%d/%m/%Y"))
        tk.Entry(form_box, textvariable=self.var_tgl_rencana, width=22, relief="solid", bd=1).grid(row=2, column=1, sticky="we", padx=(0, 10), pady=(2, 8), ipady=2)

        tk.Label(form_box, text="Kantong Tabungan", bg="#FFFFFF", font=("Segoe UI", 9)).grid(row=1, column=2, sticky="w")
        self.var_tab_rencana = tk.StringVar()
        self.cmb_tab_rencana = ttk.Combobox(form_box, textvariable=self.var_tab_rencana, state="readonly", style="VB.TCombobox", width=28)
        self.cmb_tab_rencana.grid(row=2, column=2, sticky="we", pady=(2, 8))

        tk.Label(form_box, text="Jenis Rencana", bg="#FFFFFF", font=("Segoe UI", 9)).grid(row=3, column=0, sticky="w")
        self.var_jns_rencana = tk.StringVar(value="Rencana Pemasukan / Nabung")
        self.cmb_jns_rencana = ttk.Combobox(
            form_box, textvariable=self.var_jns_rencana, state="readonly", style="VB.TCombobox",
            values=["Rencana Pemasukan / Nabung", "Rencana Pengeluaran / Anggaran"], width=30
        )
        self.cmb_jns_rencana.grid(row=4, column=0, sticky="we", padx=(0, 10), pady=(2, 10))
        self.cmb_jns_rencana.bind("<<ComboboxSelected>>", lambda e: self.perbarui_opsi_kategori_rencana())

        tk.Label(form_box, text="Sumber / Keperluan", bg="#FFFFFF", font=("Segoe UI", 9)).grid(row=3, column=1, sticky="w")
        self.var_kat_rencana = tk.StringVar()
        self.cmb_kat_rencana = ttk.Combobox(form_box, textvariable=self.var_kat_rencana, state="readonly", style="VB.TCombobox", width=26)
        self.cmb_kat_rencana.grid(row=4, column=1, sticky="we", padx=(0, 10), pady=(2, 10))

        tk.Label(form_box, text="Nominal Rencana (Rp)", bg="#FFFFFF", font=("Segoe UI", 9)).grid(row=3, column=2, sticky="w")
        self.var_nom_rencana = tk.StringVar()
        tk.Entry(form_box, textvariable=self.var_nom_rencana, font=("Segoe UI", 10, "bold"), relief="solid", bd=1).grid(row=4, column=2, sticky="we", pady=(2, 10), ipady=2)

        btn_row = tk.Frame(form_box, bg="#FFFFFF")
        btn_row.grid(row=5, column=0, columnspan=3, sticky="we")

        tk.Button(
            btn_row, text="➕ Simpan Perencanaan", bg="#2563EB", fg="#FFFFFF",
            font=("Segoe UI", 9, "bold"), relief="flat", bd=0, cursor="hand2", padx=14, pady=6,
            command=self.simpan_rencana_baru
        ).pack(side="left", padx=(0, 8))

        tk.Button(
            btn_row, text="✅ Realisasikan Rencana Terpilih ke Transaksi", bg="#10B981", fg="#FFFFFF",
            font=("Segoe UI", 9, "bold"), relief="flat", bd=0, cursor="hand2", padx=14, pady=6,
            command=self.eksekusi_rencana_terpilih
        ).pack(side="left", padx=(0, 8))

        tk.Button(
            btn_row, text="🗑️ Hapus Rencana Terpilih", bg="#EF4444", fg="#FFFFFF",
            font=("Segoe UI", 9, "bold"), relief="flat", bd=0, cursor="hand2", padx=14, pady=6,
            command=self.hapus_rencana_terpilih
        ).pack(side="right")

        cols = ("ID_Rencana", "Target_Tanggal", "Nama_Rencana", "Tabungan", "Jenis", "Sumber_Keperluan", "Nominal_Rp", "Status")
        self.tree_rencana = ttk.Treeview(page, columns=cols, show="headings", style="VB.Treeview")
        for c_id in cols:
            self.tree_rencana.heading(c_id, text=c_id.replace("_", " "))
            self.tree_rencana.column(c_id, width=110, anchor="e" if c_id == "Nominal_Rp" else "w")
        self.tree_rencana.pack(fill="both", expand=True)

    # =========================================================================
    # 8. HALAMAN KELOLA KANTONG TABUNGAN & SUMBER / KEPERLUAN (2 GROUPBOX VB2008)
    # =========================================================================
    def build_page_kelola(self):
        page = tk.Frame(self.pnl_main, bg="#F0F4F8")
        self.pages["kelola"] = page

        # GroupBox 1: Kelola Kategori / Kantong Tabungan
        grp1 = tk.LabelFrame(
            page, text=" 1. Kelola Kategori / Kantong Tabungan ",
            bg="#FFFFFF", fg="#0F172A", font=("Segoe UI", 10, "bold"), padx=14, pady=10
        )
        grp1.pack(fill="both", expand=True, pady=(0, 10))

        f1 = tk.Frame(grp1, bg="#FFFFFF")
        f1.pack(fill="x", pady=(0, 8))

        tk.Label(f1, text="Nama Tabungan:", bg="#FFFFFF", font=("Segoe UI", 9)).pack(side="left")
        self.var_nama_tab_baru = tk.StringVar()
        tk.Entry(f1, textvariable=self.var_nama_tab_baru, width=20, relief="solid", bd=1).pack(side="left", padx=(4, 10), ipady=2)

        tk.Label(f1, text="Target (Rp):", bg="#FFFFFF", font=("Segoe UI", 9)).pack(side="left")
        self.var_target_tab_baru = tk.StringVar()
        tk.Entry(f1, textvariable=self.var_target_tab_baru, width=14, relief="solid", bd=1).pack(side="left", padx=(4, 10), ipady=2)

        tk.Label(f1, text="Catatan:", bg="#FFFFFF", font=("Segoe UI", 9)).pack(side="left")
        self.var_catatan_tab_baru = tk.StringVar()
        tk.Entry(f1, textvariable=self.var_catatan_tab_baru, width=22, relief="solid", bd=1).pack(side="left", padx=(4, 10), ipady=2)

        tk.Button(
            f1, text="➕ Tambah Tabungan", bg="#2563EB", fg="#FFFFFF", font=("Segoe UI", 9, "bold"),
            relief="flat", bd=0, cursor="hand2", padx=10, pady=4, command=self.tambah_tabungan_baru
        ).pack(side="left", padx=(0, 6))

        tk.Button(
            f1, text="➖ Hapus Terpilih", bg="#EF4444", fg="#FFFFFF", font=("Segoe UI", 9, "bold"),
            relief="flat", bd=0, cursor="hand2", padx=10, pady=4, command=self.hapus_tabungan_terpilih
        ).pack(side="left")

        cols_tab = ("Nama_Tabungan", "Target_Rp", "Total_Masuk", "Total_Keluar", "Saldo_Tabungan", "Catatan")
        self.tree_tabungan = ttk.Treeview(grp1, columns=cols_tab, show="headings", height=5, style="VB.Treeview")
        for c_id in cols_tab:
            self.tree_tabungan.heading(c_id, text=c_id.replace("_", " "))
            self.tree_tabungan.column(c_id, width=120, anchor="e" if "Rp" in c_id or "Total" in c_id or "Saldo" in c_id else "w")
        self.tree_tabungan.pack(fill="both", expand=True)

        # GroupBox 2: Kelola Sumber Pendapatan & Keperluan Pengeluaran
        grp2 = tk.LabelFrame(
            page, text=" 2. Kelola Daftar Sumber Pendapatan & Keperluan Pengeluaran (Tambah / Kurangi) ",
            bg="#FFFFFF", fg="#0F172A", font=("Segoe UI", 10, "bold"), padx=14, pady=10
        )
        grp2.pack(fill="both", expand=True)

        f2 = tk.Frame(grp2, bg="#FFFFFF")
        f2.pack(fill="x", pady=(0, 8))

        tk.Label(f2, text="Jenis Arus Kas:", bg="#FFFFFF", font=("Segoe UI", 9)).pack(side="left")
        self.var_tipe_sumber_baru = tk.StringVar(value="Pemasukan (Sumber)")
        ttk.Combobox(
            f2, textvariable=self.var_tipe_sumber_baru, state="readonly", style="VB.TCombobox",
            values=["Pemasukan (Sumber)", "Pengeluaran (Keperluan)"], width=24
        ).pack(side="left", padx=(4, 12))

        tk.Label(f2, text="Nama Sumber / Keperluan Baru:", bg="#FFFFFF", font=("Segoe UI", 9)).pack(side="left")
        self.var_nama_sumber_baru = tk.StringVar()
        tk.Entry(f2, textvariable=self.var_nama_sumber_baru, width=30, relief="solid", bd=1).pack(side="left", padx=(4, 12), ipady=2)

        tk.Button(
            f2, text="➕ Tambah Item", bg="#10B981", fg="#FFFFFF", font=("Segoe UI", 9, "bold"),
            relief="flat", bd=0, cursor="hand2", padx=12, pady=4, command=self.tambah_sumber_baru
        ).pack(side="left", padx=(0, 6))

        tk.Button(
            f2, text="➖ Hapus Terpilih", bg="#EF4444", fg="#FFFFFF", font=("Segoe UI", 9, "bold"),
            relief="flat", bd=0, cursor="hand2", padx=12, pady=4, command=self.hapus_sumber_terpilih
        ).pack(side="left")

        cols_smb = ("Jenis_Arus", "Nama_Item")
        self.tree_sumber = ttk.Treeview(grp2, columns=cols_smb, show="headings", height=6, style="VB.Treeview")
        self.tree_sumber.heading("Jenis_Arus", text="Jenis Arus Kas")
        self.tree_sumber.heading("Nama_Item", text="Nama Sumber / Keperluan")
        self.tree_sumber.column("Jenis_Arus", width=180)
        self.tree_sumber.column("Nama_Item", width=420)
        self.tree_sumber.pack(fill="both", expand=True)

    # =========================================================================
    # 9. LOGIKA DATA MASTER, TRANSAKSI, PINDAH BUKU & EKSPOR EXCEL
    # =========================================================================
    def muat_daftar_sumber(self):
        self.master_sumber.clear()
        if os.path.exists(self.file_master_sumber):
            with open(self.file_master_sumber, "r", encoding="utf-8-sig") as f:
                reader = csv.reader(f, delimiter=";")
                next(reader, None)
                for row in reader:
                    if len(row) >= 2 and row[0].strip():
                        self.master_sumber.append({"Jenis_Arus": row[0].strip(), "Nama_Item": row[1].strip()})

        if not self.master_sumber:
            defaults = [
                ("Pemasukan", "Gaji / Upah"),
                ("Pemasukan", "Bonus / THR"),
                ("Pemasukan", "Pendapatan Usaha / Jualan"),
                ("Pemasukan", "Hasil Investasi / Dividen"),
                ("Pemasukan", "Hadiah / Pemberian"),
                ("Pemasukan", "Setoran Tabungan Rutin"),
                ("Pemasukan", "Lainnya (Masuk)"),
                ("Pengeluaran", "Kebutuhan Pokok / Makan"),
                ("Pengeluaran", "Belanja Harian / Bulanan"),
                ("Pengeluaran", "Tagihan Listrik / Air / Internet"),
                ("Pengeluaran", "Transportasi / BBM"),
                ("Pengeluaran", "Pendidikan / Kursus"),
                ("Pengeluaran", "Kesehatan / Darurat"),
                ("Pengeluaran", "Hiburan / Liburan"),
                ("Pengeluaran", "Lainnya (Keluar)"),
            ]
            for jns, item in defaults:
                self.master_sumber.append({"Jenis_Arus": jns, "Nama_Item": item})
            self.simpan_master_sumber()

        self.sinkronkan_combo_sumber()
        self.refresh_tree_sumber()

    def simpan_master_sumber(self):
        with open(self.file_master_sumber, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f, delimiter=";")
            writer.writerow(["Jenis_Arus", "Nama_Item"])
            for r in self.master_sumber:
                writer.writerow([r["Jenis_Arus"].replace(";", ","), r["Nama_Item"].replace(";", ",")])

    def refresh_tree_sumber(self):
        for item in self.tree_sumber.get_children():
            self.tree_sumber.delete(item)
        for idx, r in enumerate(self.master_sumber):
            self.tree_sumber.insert("", "end", iid=str(idx), values=(r["Jenis_Arus"], r["Nama_Item"]))

    def sinkronkan_combo_sumber(self):
        self.perbarui_opsi_sumber_keperluan()
        self.perbarui_opsi_kategori_rencana()

        prev = self.var_flt_sumber.get()
        opsi = ["Semua Sumber / Keperluan", "Pindah Buku (Transfer)"]
        for r in self.master_sumber:
            if r["Nama_Item"] not in opsi:
                opsi.append(r["Nama_Item"])
        self.cmb_flt_sumber["values"] = opsi
        self.var_flt_sumber.set(prev if prev in opsi else "Semua Sumber / Keperluan")

    def perbarui_opsi_sumber_keperluan(self):
        is_masuk = self.var_jenis_trx.get().startswith("Setor")
        target = "Pemasukan" if is_masuk else "Pengeluaran"
        if is_masuk:
            self.lbl_kat_trx.configure(text="Sumber Pemasukan", fg="#10B981")
        else:
            self.lbl_kat_trx.configure(text="Keperluan Pengeluaran", fg="#EF4444")

        items = [r["Nama_Item"] for r in self.master_sumber if r["Jenis_Arus"].lower() == target.lower()]
        self.cmb_kategori_trx["values"] = items
        if items:
            self.var_kategori_trx.set(items[0])

    def tambah_sumber_baru(self):
        nama = self.var_nama_sumber_baru.get().strip()
        if not nama:
            messagebox.showwarning("Peringatan", "Masukkan nama sumber pendapatan atau keperluan pengeluaran!")
            return
        jenis = "Pemasukan" if self.var_tipe_sumber_baru.get().startswith("Pemasukan") else "Pengeluaran"
        for r in self.master_sumber:
            if r["Jenis_Arus"].lower() == jenis.lower() and r["Nama_Item"].lower() == nama.lower():
                messagebox.showwarning("Duplikat", f"Item '{nama}' sudah terdaftar pada kategori {jenis}!")
                return
        self.master_sumber.append({"Jenis_Arus": jenis, "Nama_Item": nama})
        self.simpan_master_sumber()
        self.sinkronkan_combo_sumber()
        self.refresh_tree_sumber()
        self.var_nama_sumber_baru.set("")
        messagebox.showinfo("Berhasil", f"Item '{nama}' berhasil ditambahkan ke {jenis}!")

    def hapus_sumber_terpilih(self):
        sel = self.tree_sumber.selection()
        if not sel:
            messagebox.showinfo("Info", "Pilih baris sumber pendapatan / keperluan pengeluaran yang ingin dihapus.")
            return
        idx = int(sel[0])
        target = self.master_sumber[idx]
        count_type = sum(1 for r in self.master_sumber if r["Jenis_Arus"].lower() == target["Jenis_Arus"].lower())
        if count_type <= 1:
            messagebox.showwarning("Tidak Dapat Menghapus", f"Minimal harus tersisa 1 pilihan untuk kategori {target['Jenis_Arus']}!")
            return
        if messagebox.askyesno("Konfirmasi Hapus", f"Hapus '{target['Nama_Item']}' ({target['Jenis_Arus']}) dari daftar pilihan?"):
            self.master_sumber.pop(idx)
            self.simpan_master_sumber()
            self.sinkronkan_combo_sumber()
            self.refresh_tree_sumber()

    def muat_daftar_tabungan(self):
        self.daftar_tabungan.clear()
        if os.path.exists(self.file_master_tabungan):
            with open(self.file_master_tabungan, "r", encoding="utf-8-sig") as f:
                reader = csv.reader(f, delimiter=";")
                next(reader, None)
                for row in reader:
                    if len(row) >= 3 and row[0].strip():
                        self.daftar_tabungan.append({
                            "Nama_Tabungan": row[0].strip(),
                            "Target_Rp": float(row[1] or 0),
                            "Total_Masuk": 0.0,
                            "Total_Keluar": 0.0,
                            "Saldo_Tabungan": 0.0,
                            "Catatan": row[2].strip(),
                        })

        if not self.daftar_tabungan:
            defaults = [
                ("Tabungan Utama", 10000000.0, "Tabungan harian & operasional"),
                ("Dana Darurat", 15000000.0, "Cadangan kebutuhan mendesak"),
                ("Tabungan Pendidikan", 25000000.0, "Biaya sekolah / kursus"),
                ("Tabungan Liburan / Impian", 5000000.0, "Dana wisata & pembelian barang"),
            ]
            for nama, target, cat in defaults:
                self.daftar_tabungan.append({
                    "Nama_Tabungan": nama, "Target_Rp": target,
                    "Total_Masuk": 0.0, "Total_Keluar": 0.0, "Saldo_Tabungan": 0.0, "Catatan": cat
                })
            self.simpan_master_tabungan()

        self.sinkronkan_combo_tabungan()
        self.refresh_tree_tabungan()

    def simpan_master_tabungan(self):
        with open(self.file_master_tabungan, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f, delimiter=";")
            writer.writerow(["Nama_Tabungan", "Target_Rp", "Catatan"])
            for r in self.daftar_tabungan:
                writer.writerow([r["Nama_Tabungan"].replace(";", ","), int(r["Target_Rp"]), r["Catatan"].replace(";", ",")])

    def refresh_tree_tabungan(self):
        for item in self.tree_tabungan.get_children():
            self.tree_tabungan.delete(item)
        for idx, r in enumerate(self.daftar_tabungan):
            self.tree_tabungan.insert("", "end", iid=str(idx), values=(
                r["Nama_Tabungan"],
                format_rp(r["Target_Rp"]),
                format_rp(r["Total_Masuk"]),
                format_rp(r["Total_Keluar"]),
                format_rp(r["Saldo_Tabungan"]),
                r["Catatan"],
            ))

    def sinkronkan_combo_tabungan(self):
        prev = self.var_tabungan_aktif.get()
        names = [r["Nama_Tabungan"] for r in self.daftar_tabungan]
        all_names = ["Semua Tabungan"] + names

        self.cmb_tabungan_aktif["values"] = all_names
        self.cmb_flt_tabungan["values"] = all_names
        self.cmb_tabungan_input["values"] = names
        self.cmb_tab_asal["values"] = names
        self.cmb_tab_tujuan["values"] = names
        self.cmb_tab_rencana["values"] = names

        self.var_tabungan_aktif.set(prev if prev in all_names else "Semua Tabungan")
        self.var_flt_tabungan.set("Semua Tabungan")
        if names:
            self.var_tabungan_input.set(names[0])
            self.var_tab_asal.set(names[0])
            self.var_tab_tujuan.set(names[1] if len(names) > 1 else names[0])
            self.var_tab_rencana.set(names[0])
        self.perbarui_label_saldo_pindah_buku()

    def tambah_tabungan_baru(self):
        nama = self.var_nama_tab_baru.get().strip()
        if not nama:
            messagebox.showwarning("Peringatan", "Masukkan nama kategori tabungan baru!")
            return
        if nama.lower() == "semua tabungan":
            messagebox.showwarning("Peringatan", "Nama 'Semua Tabungan' dicadangkan oleh sistem.")
            return
        for r in self.daftar_tabungan:
            if r["Nama_Tabungan"].lower() == nama.lower():
                messagebox.showwarning("Duplikat", f"Kategori tabungan '{nama}' sudah ada!")
                return
        try:
            target = float(self.var_target_tab_baru.get().strip() or 0)
        except ValueError:
            target = 0.0
        catatan = self.var_catatan_tab_baru.get().strip() or "-"
        self.daftar_tabungan.append({
            "Nama_Tabungan": nama, "Target_Rp": target,
            "Total_Masuk": 0.0, "Total_Keluar": 0.0, "Saldo_Tabungan": 0.0, "Catatan": catatan
        })
        self.simpan_master_tabungan()
        self.sinkronkan_combo_tabungan()
        self.hitung_ulang_saldo_dan_grafik()
        self.var_nama_tab_baru.set("")
        self.var_target_tab_baru.set("")
        self.var_catatan_tab_baru.set("")
        messagebox.showinfo("Berhasil", f"Kategori tabungan '{nama}' berhasil ditambahkan!")

    def hapus_tabungan_terpilih(self):
        sel = self.tree_tabungan.selection()
        if not sel:
            messagebox.showinfo("Info", "Pilih baris kategori tabungan yang ingin dihapus.")
            return
        if len(self.daftar_tabungan) <= 1:
            messagebox.showwarning("Tidak Dapat Menghapus", "Minimal harus tersisa 1 kategori tabungan aktif!")
            return
        idx = int(sel[0])
        nama = self.daftar_tabungan[idx]["Nama_Tabungan"]
        if messagebox.askyesno("Konfirmasi Hapus", f"Hapus kategori tabungan '{nama}' dari daftar aktif?"):
            self.daftar_tabungan.pop(idx)
            self.simpan_master_tabungan()
            self.sinkronkan_combo_tabungan()
            self.hitung_ulang_saldo_dan_grafik()

    def on_tabungan_aktif_changed(self, event=None):
        self.hitung_ulang_saldo_dan_grafik()
        aktif = self.var_tabungan_aktif.get()
        if aktif != "Semua Tabungan":
            self.var_tabungan_input.set(aktif)
        self.var_flt_tabungan.set(aktif)

    def dapatkan_saldo_tabungan(self, nama_tabungan: str) -> float:
        for r in self.daftar_tabungan:
            if r["Nama_Tabungan"].lower() == nama_tabungan.lower():
                return float(r["Saldo_Tabungan"])
        return 0.0

    def perbarui_label_saldo_pindah_buku(self):
        if hasattr(self, "lbl_saldo_asal"):
            s_asal = self.dapatkan_saldo_tabungan(self.var_tab_asal.get())
            self.lbl_saldo_asal.configure(text=f"Saldo Asal: {format_rp(s_asal)}")
        if hasattr(self, "lbl_saldo_tujuan"):
            s_tuj = self.dapatkan_saldo_tabungan(self.var_tab_tujuan.get())
            self.lbl_saldo_tujuan.configure(text=f"Saldo Tujuan: {format_rp(s_tuj)}")

    def proses_pindah_buku(self):
        asal = self.var_tab_asal.get()
        tujuan = self.var_tab_tujuan.get()
        if not asal or not tujuan:
            messagebox.showwarning("Peringatan", "Pilih tabungan asal dan tabungan tujuan!")
            return
        if asal.lower() == tujuan.lower():
            messagebox.showwarning("Peringatan", "Tabungan asal dan tabungan tujuan tidak boleh sama!")
            return
        try:
            nominal = float(self.var_nom_trf.get().strip())
            if nominal <= 0:
                raise ValueError()
        except ValueError:
            messagebox.showwarning("Peringatan", "Masukkan nominal pindah buku yang valid!")
            return

        saldo_asal = self.dapatkan_saldo_tabungan(asal)
        if nominal > saldo_asal:
            if not messagebox.askyesno(
                "Saldo Tidak Mencukupi",
                f"Saldo '{asal}' ({format_rp(saldo_asal)}) lebih kecil dari nominal transfer.\nTetap lanjutkan pindah buku?"
            ):
                return

        tgl_str = self.var_tgl_trf.get().strip() or datetime.now().strftime("%d/%m/%Y")
        kode = datetime.now().strftime("%d%H%M%S")
        cat = self.txt_cat_trf.get("1.0", "end").strip()
        extra = f" ({cat})" if cat else ""

        self.transaksi.append({
            "ID": f"TRF-OUT-{kode}", "Tanggal": tgl_str, "Tabungan": asal,
            "Jenis": "Pindah Keluar", "Sumber_Keperluan": "Pindah Buku (Transfer)",
            "Masuk": 0.0, "Keluar": nominal, "Saldo_Tabungan": 0.0,
            "Keterangan": f"Transfer ke {tujuan}{extra}"
        })
        self.transaksi.append({
            "ID": f"TRF-IN-{kode}", "Tanggal": tgl_str, "Tabungan": tujuan,
            "Jenis": "Pindah Masuk", "Sumber_Keperluan": "Pindah Buku (Transfer)",
            "Masuk": nominal, "Keluar": 0.0, "Saldo_Tabungan": 0.0,
            "Keterangan": f"Transfer dari {asal}{extra}"
        })

        self.hitung_ulang_saldo_dan_grafik()
        self.perbarui_label_saldo_pindah_buku()
        self.extract_ke_excel(simpan_otomatis_bulanan=True)

        self.var_nom_trf.set("")
        self.txt_cat_trf.delete("1.0", "end")
        messagebox.showinfo("Pindah Buku Berhasil", f"Pindah buku sebesar {format_rp(nominal)} dari '{asal}' ke '{tujuan}' berhasil!")
        self.tampilkan_halaman("dashboard")

    def muat_daftar_perencanaan(self):
        self.perencanaan.clear()
        if os.path.exists(self.file_perencanaan):
            with open(self.file_perencanaan, "r", encoding="utf-8-sig") as f:
                reader = csv.reader(f, delimiter=";")
                next(reader, None)
                for row in reader:
                    if len(row) >= 8:
                        self.perencanaan.append({
                            "ID_Rencana": row[0], "Target_Tanggal": row[1], "Nama_Rencana": row[2],
                            "Tabungan": row[3], "Jenis": row[4], "Sumber_Keperluan": row[5],
                            "Nominal_Rp": float(row[6] or 0), "Status": row[7]
                        })
        self.refresh_tree_rencana()

    def simpan_daftar_perencanaan(self):
        with open(self.file_perencanaan, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f, delimiter=";")
            writer.writerow(["ID_Rencana", "Target_Tanggal", "Nama_Rencana", "Tabungan", "Jenis", "Sumber_Keperluan", "Nominal_Rp", "Status"])
            for r in self.perencanaan:
                writer.writerow([
                    r["ID_Rencana"], r["Target_Tanggal"], r["Nama_Rencana"].replace(";", ","),
                    r["Tabungan"], r["Jenis"], r["Sumber_Keperluan"], int(r["Nominal_Rp"]), r["Status"]
                ])

    def refresh_tree_rencana(self):
        for item in self.tree_rencana.get_children():
            self.tree_rencana.delete(item)
        for idx, r in enumerate(self.perencanaan):
            self.tree_rencana.insert("", "end", iid=str(idx), values=(
                r["ID_Rencana"], r["Target_Tanggal"], r["Nama_Rencana"], r["Tabungan"],
                r["Jenis"], r["Sumber_Keperluan"], format_rp(r["Nominal_Rp"]), r["Status"]
            ))

    def perbarui_opsi_kategori_rencana(self):
        is_masuk = self.var_jns_rencana.get().startswith("Rencana Pemasukan")
        target = "Pemasukan" if is_masuk else "Pengeluaran"
        items = [r["Nama_Item"] for r in self.master_sumber if r["Jenis_Arus"].lower() == target.lower()]
        self.cmb_kat_rencana["values"] = items
        if items:
            self.var_kat_rencana.set(items[0])

    def simpan_rencana_baru(self):
        nama = self.var_nama_rencana.get().strip()
        if not nama:
            messagebox.showwarning("Peringatan", "Masukkan nama rencana atau tujuan anggaran!")
            return
        try:
            nominal = float(self.var_nom_rencana.get().strip())
            if nominal <= 0:
                raise ValueError()
        except ValueError:
            messagebox.showwarning("Peringatan", "Masukkan nominal rencana yang valid!")
            return

        jenis_teks = "Rencana Masuk" if self.var_jns_rencana.get().startswith("Rencana Pemasukan") else "Rencana Keluar"
        self.perencanaan.append({
            "ID_Rencana": f"PLN-{datetime.now().strftime('%d%H%M%S')}",
            "Target_Tanggal": self.var_tgl_rencana.get().strip() or datetime.now().strftime("%d/%m/%Y"),
            "Nama_Rencana": nama,
            "Tabungan": self.var_tab_rencana.get(),
            "Jenis": jenis_teks,
            "Sumber_Keperluan": self.var_kat_rencana.get(),
            "Nominal_Rp": nominal,
            "Status": "Direncanakan",
        })
        self.simpan_daftar_perencanaan()
        self.refresh_tree_rencana()
        self.var_nama_rencana.set("")
        self.var_nom_rencana.set("")
        messagebox.showinfo("Berhasil", f"Perencanaan '{nama}' berhasil disimpan!")

    def eksekusi_rencana_terpilih(self):
        sel = self.tree_rencana.selection()
        if not sel:
            messagebox.showinfo("Info", "Pilih baris rencana yang ingin direalisasikan!")
            return
        idx = int(sel[0])
        plan = self.perencanaan[idx]
        if plan["Status"] == "Terealisasi":
            messagebox.showinfo("Info", "Rencana ini sudah berstatus Terealisasi!")
            return

        if messagebox.askyesno(
            "Konfirmasi Realisasi Rencana",
            f"Realisasikan rencana '{plan['Nama_Rencana']}' sebesar {format_rp(plan['Nominal_Rp'])} ke transaksi nyata hari ini?"
        ):
            is_masuk = plan["Jenis"] == "Rencana Masuk"
            nom = float(plan["Nominal_Rp"])
            self.transaksi.append({
                "ID": f"TRX-{datetime.now().strftime('%d%H%M%S')}",
                "Tanggal": datetime.now().strftime("%d/%m/%Y"),
                "Tabungan": plan["Tabungan"],
                "Jenis": "Setor" if is_masuk else "Tarik",
                "Sumber_Keperluan": plan["Sumber_Keperluan"],
                "Masuk": nom if is_masuk else 0.0,
                "Keluar": 0.0 if is_masuk else nom,
                "Saldo_Tabungan": 0.0,
                "Keterangan": f"Realisasi Rencana: {plan['Nama_Rencana']}",
            })
            plan["Status"] = "Terealisasi"
            self.simpan_daftar_perencanaan()
            self.refresh_tree_rencana()
            self.hitung_ulang_saldo_dan_grafik()
            self.extract_ke_excel(simpan_otomatis_bulanan=True)
            messagebox.showinfo("Berhasil", "Rencana berhasil direalisasikan menjadi transaksi & saldo diperbaharui!")

    def hapus_rencana_terpilih(self):
        sel = self.tree_rencana.selection()
        if not sel:
            messagebox.showinfo("Info", "Pilih baris rencana yang ingin dihapus.")
            return
        if messagebox.askyesno("Konfirmasi", "Hapus item perencanaan yang dipilih?"):
            self.perencanaan.pop(int(sel[0]))
            self.simpan_daftar_perencanaan()
            self.refresh_tree_rencana()

    def proses_simpan_transaksi(self):
        tabungan = self.var_tabungan_input.get()
        if not tabungan:
            messagebox.showwarning("Peringatan", "Pilih kategori tabungan terlebih dahulu!")
            return
        try:
            nominal = float(self.var_nominal_trx.get().strip())
            if nominal <= 0:
                raise ValueError()
        except ValueError:
            messagebox.showwarning("Peringatan", "Masukkan nominal transaksi yang valid!")
            return

        is_masuk = self.var_jenis_trx.get().startswith("Setor")
        ket = self.txt_ket_trx.get("1.0", "end").strip() or "-"
        self.transaksi.append({
            "ID": f"TRX-{datetime.now().strftime('%d%H%M%S')}",
            "Tanggal": self.var_tgl_trx.get().strip() or datetime.now().strftime("%d/%m/%Y"),
            "Tabungan": tabungan,
            "Jenis": "Setor" if is_masuk else "Tarik",
            "Sumber_Keperluan": self.var_kategori_trx.get(),
            "Masuk": nominal if is_masuk else 0.0,
            "Keluar": 0.0 if is_masuk else nominal,
            "Saldo_Tabungan": 0.0,
            "Keterangan": ket,
        })

        self.hitung_ulang_saldo_dan_grafik()
        self.extract_ke_excel(simpan_otomatis_bulanan=True)
        self.var_nominal_trx.set("")
        self.txt_ket_trx.delete("1.0", "end")
        messagebox.showinfo("Berhasil", f"Transaksi berhasil disimpan ke '{tabungan}' dan Excel bulanan diperbaharui!")
        self.tampilkan_halaman("dashboard")

    def dapatkan_path_folder_bulanan(self, dt: datetime) -> str:
        folder = os.path.join(self.base_folder, str(dt.year), nama_bulan_id(dt))
        os.makedirs(folder, exist_ok=True)
        return folder

    def dapatkan_path_database_bulanan(self, dt: datetime) -> str:
        folder = self.dapatkan_path_folder_bulanan(dt)
        return os.path.join(folder, f"Data_Tabungan_{dt.strftime('%Y_%m')}.csv")

    def dapatkan_path_laporan_excel_bulanan(self, dt: datetime) -> str:
        folder = self.dapatkan_path_folder_bulanan(dt)
        return os.path.join(folder, f"Laporan_Buku_Tabungan_{dt.strftime('%Y_%m')}.xls")

    def muat_data_bulan_ini(self):
        self.transaksi.clear()
        fp = self.dapatkan_path_database_bulanan(datetime.now())
        if os.path.exists(fp):
            with open(fp, "r", encoding="utf-8-sig") as f:
                reader = csv.reader(f, delimiter=";")
                next(reader, None)
                for row in reader:
                    if len(row) >= 9:
                        self.transaksi.append({
                            "ID": row[0], "Tanggal": row[1], "Tabungan": row[2],
                            "Jenis": row[3], "Sumber_Keperluan": row[4],
                            "Masuk": float(row[5] or 0), "Keluar": float(row[6] or 0),
                            "Saldo_Tabungan": float(row[7] or 0), "Keterangan": row[8]
                        })
        self.hitung_ulang_saldo_dan_grafik()
        self.perbarui_label_saldo_pindah_buku()
        self.terapkan_filter_alur_kas()

    def simpan_database_bulanan(self):
        fp = self.dapatkan_path_database_bulanan(datetime.now())
        with open(fp, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f, delimiter=";")
            writer.writerow(["ID_Transaksi", "Tanggal", "Kategori_Tabungan", "Jenis_Transaksi", "Sumber_Atau_Keperluan", "Pemasukan_Rp", "Pengeluaran_Rp", "Saldo_Tabungan_Rp", "Keterangan"])
            for r in self.transaksi:
                writer.writerow([
                    r["ID"], r["Tanggal"], r["Tabungan"], r["Jenis"], r["Sumber_Keperluan"],
                    int(r["Masuk"]), int(r["Keluar"]), int(r["Saldo_Tabungan"]),
                    r["Keterangan"].replace(";", ",")
                ])

    def extract_ke_excel(self, simpan_otomatis_bulanan: bool = True, custom_path: Optional[str] = None):
        try:
            self.simpan_database_bulanan()
            target_file = custom_path or self.dapatkan_path_laporan_excel_bulanan(datetime.now())
            now = datetime.now()

            lines = [
                "<html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:x='urn:schemas-microsoft-com:office:excel' xmlns='http://www.w3.org/TR/REC-html40'>",
                "<head><meta http-equiv='Content-Type' content='text/html; charset=utf-8'>",
                "<style>",
                "  body { font-family: Calibri, Arial, sans-serif; }",
                "  .title { font-size: 16pt; font-weight: bold; color: #1E293B; }",
                "  .subtitle { font-size: 11pt; color: #475569; }",
                "  .sec-title { font-size: 12pt; font-weight: bold; color: #1E3A8A; margin-top: 15px; }",
                "  table { border-collapse: collapse; width: 100%; margin-bottom: 18px; }",
                "  th { background-color: #1E3A8A; color: #FFFFFF; font-weight: bold; border: 1px solid #94A3B8; padding: 8px; text-align: center; }",
                "  td { border: 1px solid #CBD5E1; padding: 6px 8px; }",
                "  .num { text-align: right; mso-number-format:'\\#\\,\\#\\#0'; }",
                "  .center { text-align: center; }",
                "  .total-row td { background-color: #EFF6FF; font-weight: bold; border-top: 2px solid #1E3A8A; }",
                "</style></head><body>",
                "<div class='title'>LAPORAN BUKU TABUNGAN MULTI-KATEGORI</div>",
                f"<div class='subtitle'>Periode: {nama_bulan_id(now)} {now.year} | Diekspor pada: {now.strftime('%d/%m/%Y %H:%M')}</div><br/>",
                "<div class='sec-title'>1. RINGKASAN SALDO PER KATEGORI TABUNGAN</div>",
                "<table><tr><th>No</th><th>Kategori Tabungan</th><th>Target Saldo (Rp)</th><th>Total Masuk (Rp)</th><th>Total Keluar (Rp)</th><th>Saldo Saat Ini (Rp)</th><th>Catatan</th></tr>"
            ]

            g_target = g_masuk = g_keluar = g_saldo = 0
            for idx, tab in enumerate(self.daftar_tabungan, 1):
                t_trg = int(tab["Target_Rp"])
                t_msk = int(tab["Total_Masuk"])
                t_klr = int(tab["Total_Keluar"])
                t_sld = int(tab["Saldo_Tabungan"])
                g_target += t_trg; g_masuk += t_msk; g_keluar += t_klr; g_saldo += t_sld
                lines.append(
                    f"<tr><td class='center'>{idx}</td><td><b>{tab['Nama_Tabungan']}</b></td>"
                    f"<td class='num'>{t_trg}</td><td class='num'>{t_msk}</td><td class='num'>{t_klr}</td>"
                    f"<td class='num'><b>{t_sld}</b></td><td>{tab['Catatan']}</td></tr>"
                )

            lines.append(
                f"<tr class='total-row'><td colspan='2' style='text-align:right;'>TOTAL SEMUA TABUNGAN</td>"
                f"<td class='num'>{g_target}</td><td class='num'>{g_masuk}</td><td class='num'>{g_keluar}</td>"
                f"<td class='num'>{g_saldo}</td><td></td></tr></table>"
            )

            lines.append("<div class='sec-title'>2. RINCIAN MUTASI TRANSAKSI & PINDAH BUKU</div>")
            lines.append("<table><tr><th>No</th><th>ID Transaksi</th><th>Tanggal</th><th>Kategori Tabungan</th><th>Jenis</th><th>Sumber / Keperluan</th><th>Pemasukan (Rp)</th><th>Pengeluaran (Rp)</th><th>Saldo Tabungan (Rp)</th><th>Keterangan</th></tr>")

            sum_m = sum_k = 0
            for idx, r in enumerate(self.transaksi, 1):
                mv = int(r["Masuk"]); kv = int(r["Keluar"]); sv = int(r["Saldo_Tabungan"])
                sum_m += mv; sum_k += kv
                bg = "#F8FAFC" if idx % 2 == 0 else "#FFFFFF"
                lines.append(
                    f"<tr style='background-color:{bg};'><td class='center'>{idx}</td><td class='center'>{r['ID']}</td>"
                    f"<td class='center'>{r['Tanggal']}</td><td><b>{r['Tabungan']}</b></td><td class='center'>{r['Jenis']}</td>"
                    f"<td>{r['Sumber_Keperluan']}</td><td class='num'>{mv}</td><td class='num'>{kv}</td>"
                    f"<td class='num'><b>{sv}</b></td><td>{r['Keterangan']}</td></tr>"
                )

            lines.append(
                f"<tr class='total-row'><td colspan='6' style='text-align:right;'>TOTAL MUTASI</td>"
                f"<td class='num'>{sum_m}</td><td class='num'>{sum_k}</td><td class='num'>{sum_m - sum_k}</td><td></td></tr></table></body></html>"
            )

            with open(target_file, "w", encoding="utf-8-sig") as f:
                f.write("\n".join(lines))

            if not simpan_otomatis_bulanan:
                if messagebox.askyesno("Extract Excel Berhasil", f"Data berhasil di-extract ke file Excel!\nLokasi: {target_file}\n\nBuka file Excel sekarang?"):
                    self.buka_file_atau_folder(target_file)
        except Exception as ex:
            messagebox.showerror("Error", f"Gagal melakukan extract ke Excel: {ex}")

    def tombol_extract_excel(self):
        self.extract_ke_excel(simpan_otomatis_bulanan=True)
        init_dir = self.dapatkan_path_folder_bulanan(datetime.now())
        path = filedialog.asksaveasfilename(
            title="Simpan File Extract Excel Buku Tabungan",
            defaultextension=".xls",
            filetypes=[("Microsoft Excel Worksheet (*.xls)", "*.xls")],
            initialdir=init_dir,
            initialfile=f"Laporan_Tabungan_{datetime.now().strftime('%Y_%m')}.xls"
        )
        if path:
            self.extract_ke_excel(simpan_otomatis_bulanan=False, custom_path=path)

    def hitung_ulang_saldo_dan_grafik(self):
        saldo_akun = {}
        masuk_akun = {}
        keluar_akun = {}

        for r in self.transaksi:
            akun = r["Tabungan"]
            m = float(r["Masuk"])
            k = float(r["Keluar"])
            saldo_akun[akun] = saldo_akun.get(akun, 0.0) + (m - k)
            masuk_akun[akun] = masuk_akun.get(akun, 0.0) + m
            keluar_akun[akun] = keluar_akun.get(akun, 0.0) + k
            r["Saldo_Tabungan"] = saldo_akun[akun]

        for tab in self.daftar_tabungan:
            nama = tab["Nama_Tabungan"]
            tab["Total_Masuk"] = masuk_akun.get(nama, 0.0)
            tab["Total_Keluar"] = keluar_akun.get(nama, 0.0)
            tab["Saldo_Tabungan"] = saldo_akun.get(nama, 0.0)

        self.refresh_tree_tabungan()
        total_masuk, total_keluar, saldo_berjalan, _ = self.hitung_ringkasan_aktif()
        self.lbl_badge_tabungan.configure(text=f"Menampilkan: {self.var_tabungan_aktif.get()}")
        self.lbl_card_saldo.configure(text=format_rp(saldo_berjalan))
        self.lbl_card_masuk.configure(text=format_rp(total_masuk))
        self.lbl_card_keluar.configure(text=format_rp(total_keluar))

        self.gambar_grafik()
        self.terapkan_filter_alur_kas()

    def hitung_ringkasan_aktif(self):
        filter_aktif = self.var_tabungan_aktif.get()
        total_masuk = 0.0
        total_keluar = 0.0
        saldo_berjalan = 0.0
        saldo_per_akun = {t["Nama_Tabungan"]: float(t["Saldo_Tabungan"]) for t in self.daftar_tabungan}

        for r in self.transaksi:
            akun = r["Tabungan"]
            jenis = r["Jenis"]
            if filter_aktif == "Semua Tabungan" or akun.lower() == filter_aktif.lower():
                m = float(r["Masuk"])
                k = float(r["Keluar"])
                if filter_aktif == "Semua Tabungan" and jenis in ("Pindah Masuk", "Pindah Keluar"):
                    saldo_berjalan += (m - k)
                else:
                    total_masuk += m
                    total_keluar += k
                    saldo_berjalan += (m - k)

        return total_masuk, total_keluar, saldo_berjalan, saldo_per_akun

    def reset_filter_alur_kas(self):
        self.var_flt_tabungan.set("Semua Tabungan")
        self.var_flt_arus.set("Semua Alur Kas")
        self.var_flt_sumber.set("Semua Sumber / Keperluan")
        self.var_flt_cari.set("")
        self.var_chk_tgl.set(False)
        self.terapkan_filter_alur_kas()

    def terapkan_filter_alur_kas(self):
        if not hasattr(self, "tree_riwayat"):
            return

        flt_tab = self.var_flt_tabungan.get()
        flt_arus = self.var_flt_arus.get()
        flt_sumber = self.var_flt_sumber.get()
        keyword = self.var_flt_cari.get().strip().lower()
        pakai_tgl = self.var_chk_tgl.get()

        tgl_awal = tgl_akhir = None
        if pakai_tgl:
            try:
                tgl_awal = datetime.strptime(self.var_tgl_dari.get().strip(), "%d/%m/%Y").date()
                tgl_akhir = datetime.strptime(self.var_tgl_sampai.get().strip(), "%d/%m/%Y").date()
                if tgl_akhir < tgl_awal:
                    tgl_awal, tgl_akhir = tgl_akhir, tgl_awal
            except ValueError:
                pakai_tgl = False

        for item in self.tree_riwayat.get_children():
            self.tree_riwayat.delete(item)

        sum_masuk = 0.0
        sum_keluar = 0.0

        for idx, r in enumerate(self.transaksi):
            if flt_tab != "Semua Tabungan" and r["Tabungan"].lower() != flt_tab.lower():
                continue
            if flt_arus == "Pemasukan (Setor)" and r["Jenis"] != "Setor":
                continue
            if flt_arus == "Pengeluaran (Tarik)" and r["Jenis"] != "Tarik":
                continue
            if flt_arus == "Pindah Buku (Transfer)" and r["Jenis"] not in ("Pindah Masuk", "Pindah Keluar"):
                continue
            if flt_sumber != "Semua Sumber / Keperluan" and r["Sumber_Keperluan"].lower() != flt_sumber.lower():
                continue
            if keyword:
                gab = f"{r['Keterangan']} {r['Sumber_Keperluan']} {r['ID']}".lower()
                if keyword not in gab:
                    continue
            if pakai_tgl and tgl_awal and tgl_akhir:
                try:
                    dt_row = datetime.strptime(r["Tanggal"], "%d/%m/%Y").date()
                    if not (tgl_awal <= dt_row <= tgl_akhir):
                        continue
                except ValueError:
                    pass

            m = float(r["Masuk"])
            k = float(r["Keluar"])
            sum_masuk += m
            sum_keluar += k

            self.tree_riwayat.insert("", "end", iid=str(idx), values=(
                r["ID"], r["Tanggal"], r["Tabungan"], r["Jenis"], r["Sumber_Keperluan"],
                format_rp(m), format_rp(k), format_rp(r["Saldo_Tabungan"]), r["Keterangan"]
            ))

        netto = sum_masuk - sum_keluar
        self.lbl_flt_masuk.configure(text=f"Total Masuk (Filter): {format_rp(sum_masuk)}")
        self.lbl_flt_keluar.configure(text=f"Total Keluar (Filter): {format_rp(sum_keluar)}")
        self.lbl_flt_netto.configure(text=f"Selisih / Arus Netto: {format_rp(netto)}")

    def hapus_transaksi_terpilih(self):
        sel = self.tree_riwayat.selection()
        if not sel:
            messagebox.showinfo("Info", "Pilih baris transaksi yang ingin dihapus.")
            return
        if messagebox.askyesno("Konfirmasi", "Hapus transaksi yang dipilih?"):
            idx = int(sel[0])
            self.transaksi.pop(idx)
            self.hitung_ulang_saldo_dan_grafik()
            self.extract_ke_excel(simpan_otomatis_bulanan=True)

    def buka_folder_bulan_ini(self):
        folder = self.dapatkan_path_folder_bulanan(datetime.now())
        self.buka_file_atau_folder(folder)

    def buka_file_atau_folder(self, path: str):
        try:
            if sys.platform.startswith("win"):
                os.startfile(path)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", path])
            else:
                subprocess.Popen(["xdg-open", path])
        except Exception as ex:
            messagebox.showerror("Error", f"Tidak dapat membuka lokasi: {ex}")


if __name__ == "__main__":
    app = SmartSavingsVBStyleApp()
    app.mainloop()
