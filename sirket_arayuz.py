"""
BMB3001 Veri Tabanı Yönetim Sistemleri - Şirket Veritabanı Arayüzü
MS Access (.accdb) dosyasına pyodbc üzerinden bağlanarak CRUD ve sorgu işlemleri yapar.
"""
import os
import tkinter as tk
from tkinter import ttk, messagebox
import pyodbc

DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Sirket.accdb")


def get_connection(db_path=DB_PATH):
    conn_str = (
        r"Driver={Microsoft Access Driver (*.mdb, *.accdb)};"
        f"DBQ={db_path};"
    )
    return pyodbc.connect(conn_str, autocommit=True)


class SirketApp(tk.Tk):
    def __init__(self, db_path=DB_PATH):
        super().__init__()
        self.db_path = db_path
        db_name = os.path.basename(db_path)
        self.title(f"Şirket Veritabanı Yönetim Sistemi ({db_name})")
        self.geometry("950x620")
        self.configure(bg="#F4F6F9")

        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"), background="#1F4E79", foreground="white")
        style.configure("Treeview", rowheight=24, font=("Segoe UI", 9))

        header = tk.Label(
            self,
            text=f"ŞİRKET VERİTABANI YÖNETİM PANELİ ({db_name})",
            font=("Segoe UI", 13, "bold"),
            bg="#1F4E79",
            fg="white",
            pady=10,
        )
        header.pack(fill=tk.X)

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        self.existing_tables = self._get_existing_tables()

        self._build_calisan_tab()
        self._build_bolum_tab()
        self._build_proje_tab()
        if "MUSTERI" in self.existing_tables:
            self._build_musteri_tab()
        if "SIPARIS" in self.existing_tables:
            self._build_siparis_tab()
        self._build_sql_tab()

        self.load_calisanlar()
        self.load_bolumler()
        self.load_projeler()
        if "MUSTERI" in self.existing_tables:
            self.load_musteriler()
        if "SIPARIS" in self.existing_tables:
            self.load_siparisler()

    def _conn(self):
        return get_connection(self.db_path)

    def _get_existing_tables(self):
        with self._conn() as conn:
            cur = conn.cursor()
            return {r.table_name.upper() for r in cur.tables(tableType="TABLE")}

    def _build_calisan_tab(self):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="Çalışanlar (CRUD)")

        form = ttk.LabelFrame(tab, text="Çalışan Bilgileri", padding=10)
        form.pack(fill=tk.X, padx=8, pady=6)

        self.c_id = tk.StringVar()
        self.c_ad = tk.StringVar()
        self.c_soyad = tk.StringVar()
        self.c_dt = tk.StringVar(value="1995-01-01")
        self.c_maas = tk.StringVar()
        self.c_bolum = tk.StringVar()

        fields = [
            ("Çalışan ID:", self.c_id, 0, 0),
            ("Ad:", self.c_ad, 0, 2),
            ("Soyad:", self.c_soyad, 0, 4),
            ("Doğum Tarihi (YYYY-AA-GG):", self.c_dt, 1, 0),
            ("Maaş (TL):", self.c_maas, 1, 2),
            ("Bölüm No:", self.c_bolum, 1, 4),
        ]
        for lbl, var, r, c in fields:
            ttk.Label(form, text=lbl).grid(row=r, column=c, sticky="w", padx=4, pady=4)
            ttk.Entry(form, textvariable=var, width=18).grid(row=r, column=c + 1, padx=4, pady=4)

        btn_frame = ttk.Frame(form)
        btn_frame.grid(row=2, column=0, columnspan=6, pady=6)
        ttk.Button(btn_frame, text="Ekle (INSERT)", command=self.add_calisan).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Maaş/Bölüm Güncelle (UPDATE)", command=self.update_calisan).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Seçiliyi Sil (DELETE)", command=self.delete_calisan).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Yenile", command=self.load_calisanlar).pack(side=tk.LEFT, padx=5)

        cols = ("CalisanID", "Ad", "Soyad", "DogumTarihi", "Maas", "BolumAdi")
        self.tree_calisan = ttk.Treeview(tab, columns=cols, show="headings")
        for col in cols:
            self.tree_calisan.heading(col, text=col)
            self.tree_calisan.column(col, width=140, anchor="center")
        self.tree_calisan.pack(fill=tk.BOTH, expand=True, padx=8, pady=6)
        self.tree_calisan.bind("<<TreeviewSelect>>", self.on_select_calisan)

    def _build_bolum_tab(self):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="Bölümler")

        cols = ("BolumNo", "BolumAdi", "YoneticiID")
        self.tree_bolum = ttk.Treeview(tab, columns=cols, show="headings")
        for col in cols:
            self.tree_bolum.heading(col, text=col)
            self.tree_bolum.column(col, width=220, anchor="center")
        self.tree_bolum.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)

    def _build_proje_tab(self):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="Projeler")

        cols = ("ProjeNo", "ProjeAdi", "Butce", "BolumNo")
        self.tree_proje = ttk.Treeview(tab, columns=cols, show="headings")
        for col in cols:
            self.tree_proje.heading(col, text=col)
            self.tree_proje.column(col, width=200, anchor="center")
        self.tree_proje.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)

    def _build_musteri_tab(self):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="Müşteriler (CRUD)")

        form = ttk.LabelFrame(tab, text="Müşteri Bilgileri", padding=10)
        form.pack(fill=tk.X, padx=8, pady=6)

        self.m_id = tk.StringVar()
        self.m_ad = tk.StringVar()

        ttk.Label(form, text="Müşteri ID:").grid(row=0, column=0, sticky="w", padx=4, pady=4)
        ttk.Entry(form, textvariable=self.m_id, width=18).grid(row=0, column=1, padx=4, pady=4)
        ttk.Label(form, text="Müşteri Adı:").grid(row=0, column=2, sticky="w", padx=4, pady=4)
        ttk.Entry(form, textvariable=self.m_ad, width=28).grid(row=0, column=3, padx=4, pady=4)

        btns = ttk.Frame(form)
        btns.grid(row=1, column=0, columnspan=4, pady=6)
        ttk.Button(btns, text="Ekle (INSERT)", command=self.add_musteri).pack(side=tk.LEFT, padx=5)
        ttk.Button(btns, text="Güncelle (UPDATE)", command=self.update_musteri).pack(side=tk.LEFT, padx=5)
        ttk.Button(btns, text="Sil (DELETE)", command=self.delete_musteri).pack(side=tk.LEFT, padx=5)
        ttk.Button(btns, text="Yenile", command=self.load_musteriler).pack(side=tk.LEFT, padx=5)

        cols = ("MusteriID", "MusteriAdi")
        self.tree_musteri = ttk.Treeview(tab, columns=cols, show="headings")
        for col in cols:
            self.tree_musteri.heading(col, text=col)
            self.tree_musteri.column(col, width=260, anchor="center")
        self.tree_musteri.pack(fill=tk.BOTH, expand=True, padx=8, pady=6)
        self.tree_musteri.bind("<<TreeviewSelect>>", self.on_select_musteri)

    def _build_siparis_tab(self):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="Siparişler (CRUD)")

        form = ttk.LabelFrame(tab, text="Sipariş Bilgileri", padding=10)
        form.pack(fill=tk.X, padx=8, pady=6)

        self.s_id = tk.StringVar()
        self.s_tutar = tk.StringVar()
        self.s_mid = tk.StringVar()

        ttk.Label(form, text="Sipariş ID:").grid(row=0, column=0, sticky="w", padx=4, pady=4)
        ttk.Entry(form, textvariable=self.s_id, width=16).grid(row=0, column=1, padx=4, pady=4)
        ttk.Label(form, text="Tutar (TL):").grid(row=0, column=2, sticky="w", padx=4, pady=4)
        ttk.Entry(form, textvariable=self.s_tutar, width=16).grid(row=0, column=3, padx=4, pady=4)
        ttk.Label(form, text="Müşteri ID:").grid(row=0, column=4, sticky="w", padx=4, pady=4)
        ttk.Entry(form, textvariable=self.s_mid, width=16).grid(row=0, column=5, padx=4, pady=4)

        btns = ttk.Frame(form)
        btns.grid(row=1, column=0, columnspan=6, pady=6)
        ttk.Button(btns, text="Ekle (INSERT)", command=self.add_siparis).pack(side=tk.LEFT, padx=5)
        ttk.Button(btns, text="Güncelle (UPDATE)", command=self.update_siparis).pack(side=tk.LEFT, padx=5)
        ttk.Button(btns, text="Sil (DELETE)", command=self.delete_siparis).pack(side=tk.LEFT, padx=5)
        ttk.Button(btns, text="Yenile", command=self.load_siparisler).pack(side=tk.LEFT, padx=5)

        cols = ("SiparisID", "Tutar", "MusteriID", "MusteriAdi")
        self.tree_siparis = ttk.Treeview(tab, columns=cols, show="headings")
        for col in cols:
            self.tree_siparis.heading(col, text=col)
            self.tree_siparis.column(col, width=180, anchor="center")
        self.tree_siparis.pack(fill=tk.BOTH, expand=True, padx=8, pady=6)
        self.tree_siparis.bind("<<TreeviewSelect>>", self.on_select_siparis)

    def _build_sql_tab(self):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="SQL Sorgu Çalıştırıcı")

        top = ttk.Frame(tab, padding=8)
        top.pack(fill=tk.X)

        self.sql_text = tk.Text(top, height=4, font=("Consolas", 10))
        self.sql_text.pack(fill=tk.X, pady=4)
        self.sql_text.insert(
            "1.0",
            "SELECT C.CalisanID, C.Ad, C.Soyad, B.BolumAdi, C.Maas "
            "FROM CALISAN AS C INNER JOIN BOLUM AS B ON C.BolumNo = B.BolumNo "
            "ORDER BY C.Maas DESC",
        )
        ttk.Button(top, text="Sorguyu Çalıştır", command=self.run_custom_sql).pack(anchor="e", pady=4)

        self.tree_sql = ttk.Treeview(tab, show="headings")
        self.tree_sql.pack(fill=tk.BOTH, expand=True, padx=8, pady=6)

    def _reload_tree(self, tree, sql):
        for i in tree.get_children():
            tree.delete(i)
        with self._conn() as conn:
            cur = conn.cursor()
            cur.execute(sql)
            for row in cur.fetchall():
                tree.insert("", tk.END, values=[str(x) for x in row])

    def load_calisanlar(self):
        self._reload_tree(
            self.tree_calisan,
            "SELECT C.CalisanID, C.Ad, C.Soyad, Format(C.DogumTarihi, 'yyyy-mm-dd'), "
            "C.Maas, B.BolumAdi FROM CALISAN AS C "
            "INNER JOIN BOLUM AS B ON C.BolumNo = B.BolumNo ORDER BY C.CalisanID",
        )

    def load_bolumler(self):
        self._reload_tree(self.tree_bolum, "SELECT BolumNo, BolumAdi, YoneticiID FROM BOLUM ORDER BY BolumNo")

    def load_projeler(self):
        self._reload_tree(self.tree_proje, "SELECT ProjeNo, ProjeAdi, Butce, BolumNo FROM PROJE ORDER BY ProjeNo")

    def load_musteriler(self):
        self._reload_tree(self.tree_musteri, "SELECT MusteriID, MusteriAdi FROM MUSTERI ORDER BY MusteriID")

    def load_siparisler(self):
        self._reload_tree(
            self.tree_siparis,
            "SELECT S.SiparisID, S.Tutar, S.MusteriID, M.MusteriAdi "
            "FROM SIPARIS AS S LEFT JOIN MUSTERI AS M ON S.MusteriID = M.MusteriID "
            "ORDER BY S.SiparisID",
        )

    def on_select_calisan(self, _event):
        sel = self.tree_calisan.selection()
        if not sel:
            return
        vals = self.tree_calisan.item(sel[0], "values")
        self.c_id.set(vals[0])
        self.c_ad.set(vals[1])
        self.c_soyad.set(vals[2])
        self.c_dt.set(vals[3])
        self.c_maas.set(vals[4])

    def on_select_musteri(self, _event):
        sel = self.tree_musteri.selection()
        if not sel:
            return
        vals = self.tree_musteri.item(sel[0], "values")
        self.m_id.set(vals[0])
        self.m_ad.set(vals[1])

    def on_select_siparis(self, _event):
        sel = self.tree_siparis.selection()
        if not sel:
            return
        vals = self.tree_siparis.item(sel[0], "values")
        self.s_id.set(vals[0])
        self.s_tutar.set(vals[1])
        self.s_mid.set(vals[2])

    def _exec_write(self, sql, params, reload_fn, success_msg):
        try:
            with self._conn() as conn:
                cur = conn.cursor()
                cur.execute(sql, params)
            reload_fn()
            messagebox.showinfo("Başarılı", success_msg)
        except Exception as exc:
            messagebox.showerror("Hata", str(exc))

    def add_calisan(self):
        self._exec_write(
            "INSERT INTO CALISAN (CalisanID, Ad, Soyad, DogumTarihi, Maas, BolumNo) VALUES (?, ?, ?, ?, ?, ?)",
            (int(self.c_id.get()), self.c_ad.get().strip(), self.c_soyad.get().strip(),
             self.c_dt.get().strip(), float(self.c_maas.get()), int(self.c_bolum.get())),
            self.load_calisanlar,
            "Çalışan eklendi.",
        )

    def update_calisan(self):
        self._exec_write(
            "UPDATE CALISAN SET Maas = ?, BolumNo = ? WHERE CalisanID = ?",
            (float(self.c_maas.get()), int(self.c_bolum.get()), int(self.c_id.get())),
            self.load_calisanlar,
            "Çalışan güncellendi.",
        )

    def delete_calisan(self):
        self._exec_write(
            "DELETE FROM CALISAN WHERE CalisanID = ?",
            (int(self.c_id.get()),),
            self.load_calisanlar,
            "Çalışan silindi.",
        )

    def add_musteri(self):
        self._exec_write(
            "INSERT INTO MUSTERI (MusteriID, MusteriAdi) VALUES (?, ?)",
            (int(self.m_id.get()), self.m_ad.get().strip()),
            self.load_musteriler,
            "Müşteri eklendi.",
        )

    def update_musteri(self):
        self._exec_write(
            "UPDATE MUSTERI SET MusteriAdi = ? WHERE MusteriID = ?",
            (self.m_ad.get().strip(), int(self.m_id.get())),
            self.load_musteriler,
            "Müşteri güncellendi.",
        )

    def delete_musteri(self):
        self._exec_write(
            "DELETE FROM MUSTERI WHERE MusteriID = ?",
            (int(self.m_id.get()),),
            self.load_musteriler,
            "Müşteri silindi.",
        )

    def add_siparis(self):
        self._exec_write(
            "INSERT INTO SIPARIS (SiparisID, Tutar, MusteriID) VALUES (?, ?, ?)",
            (int(self.s_id.get()), float(self.s_tutar.get()), int(self.s_mid.get())),
            self.load_siparisler,
            "Sipariş eklendi.",
        )

    def update_siparis(self):
        self._exec_write(
            "UPDATE SIPARIS SET Tutar = ?, MusteriID = ? WHERE SiparisID = ?",
            (float(self.s_tutar.get()), int(self.s_mid.get()), int(self.s_id.get())),
            self.load_siparisler,
            "Sipariş güncellendi.",
        )

    def delete_siparis(self):
        self._exec_write(
            "DELETE FROM SIPARIS WHERE SiparisID = ?",
            (int(self.s_id.get()),),
            self.load_siparisler,
            "Sipariş silindi.",
        )

    def run_custom_sql(self):
        sql = self.sql_text.get("1.0", tk.END).strip()
        try:
            with self._conn() as conn:
                cur = conn.cursor()
                cur.execute(sql)
                if cur.description:
                    cols = [d[0] for d in cur.description]
                    self.tree_sql["columns"] = cols
                    for c in cols:
                        self.tree_sql.heading(c, text=c)
                        self.tree_sql.column(c, width=130, anchor="center")
                    for i in self.tree_sql.get_children():
                        self.tree_sql.delete(i)
                    for row in cur.fetchall():
                        self.tree_sql.insert("", tk.END, values=[str(x) for x in row])
                else:
                    messagebox.showinfo("Bilgi", f"Sorgu çalıştırıldı. Etkilenen satır: {cur.rowcount}")
        except Exception as exc:
            messagebox.showerror("SQL Hatası", str(exc))


if __name__ == "__main__":
    app = SirketApp()
    app.mainloop()
