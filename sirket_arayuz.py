"""
BMB3001 Veri Tabanı Yönetim Sistemleri - Şirket Veritabanı Arayüzü
MS Access (.accdb) dosyasına pyodbc üzerinden bağlanarak tüm tablolar için CRUD
ve SQL sorgu işlemlerini gerçekleştirir.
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


PRESET_QUERIES = {
    "Maaş >= 40.000 TL": (
        "SELECT CalisanID, Ad, Soyad, Maas "
        "FROM CALISAN WHERE Maas >= 40000 ORDER BY Maas DESC"
    ),
    "Çalışan-Bölüm Listesi (JOIN)": (
        "SELECT C.CalisanID, C.Ad, C.Soyad, B.BolumAdi, C.Maas "
        "FROM CALISAN AS C INNER JOIN BOLUM AS B ON C.BolumNo = B.BolumNo "
        "ORDER BY B.BolumAdi, C.Ad"
    ),
    "Bölüm İstatistikleri (GROUP BY)": (
        "SELECT B.BolumAdi, COUNT(C.CalisanID) AS CalisanSayisi, AVG(C.Maas) AS OrtalamaMaas "
        "FROM BOLUM AS B INNER JOIN CALISAN AS C ON B.BolumNo = C.BolumNo "
        "GROUP BY B.BolumAdi"
    ),
    "Tedarik Özeti (3-lü İlişki)": (
        "SELECT T.TedarikciAdi, B.BolumAdi, P.ProjeAdi, TD.TedarikTutari "
        "FROM ((TEDARIK AS TD "
        "INNER JOIN TEDARIKCI AS T ON TD.TedarikciID = T.TedarikciID) "
        "INNER JOIN BOLUM AS B ON TD.BolumNo = B.BolumNo) "
        "INNER JOIN PROJE AS P ON TD.ProjeNo = P.ProjeNo"
    ),
}


class SirketApp(tk.Tk):
    def __init__(self, db_path=DB_PATH):
        super().__init__()
        self.db_path = db_path
        db_name = os.path.basename(db_path)
        self.title(f"Şirket Veritabanı Yönetim Sistemi ({db_name})")
        self.geometry("1080x680")
        self.configure(bg="#F4F6F9")

        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure(
            "Treeview.Heading",
            font=("Segoe UI", 9, "bold"),
            background="#1F4E79",
            foreground="white",
        )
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

        self.tabs = {}
        self._build_all_tabs()
        self.refresh_all()

    def _conn(self):
        return get_connection(self.db_path)

    def _build_all_tabs(self):
        self._build_calisan_tab()
        self._build_bolum_tab()
        self._build_konum_tab()
        self._build_proje_tab()
        self._build_calisir_proje_tab()
        self._build_aile_tab()
        self._build_tedarikci_tab()
        self._build_tedarik_tab()
        self._build_sql_tab()

    def refresh_all(self):
        for loader in self.tabs.values():
            loader()

    def _create_crud_tab(self, title, form_title, fields, columns, buttons, on_select):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text=title)

        form = ttk.LabelFrame(tab, text=form_title, padding=10)
        form.pack(fill=tk.X, padx=8, pady=6)

        vars_map = {}
        for idx, (key, label, default) in enumerate(fields):
            r, c = divmod(idx, 3)
            var = tk.StringVar(value=default)
            vars_map[key] = var
            ttk.Label(form, text=label).grid(row=r, column=c * 2, sticky="w", padx=4, pady=4)
            ttk.Entry(form, textvariable=var, width=20).grid(row=r, column=c * 2 + 1, padx=4, pady=4)

        btn_row = (len(fields) + 2) // 3
        btn_frame = ttk.Frame(form)
        btn_frame.grid(row=btn_row, column=0, columnspan=6, pady=6)
        for text, cmd in buttons:
            ttk.Button(btn_frame, text=text, command=cmd).pack(side=tk.LEFT, padx=5)

        tree = ttk.Treeview(tab, columns=columns, show="headings")
        for col in columns:
            tree.heading(col, text=col)
            tree.column(col, width=max(120, 900 // len(columns)), anchor="center")
        tree.pack(fill=tk.BOTH, expand=True, padx=8, pady=6)

        if on_select:
            tree.bind("<<TreeviewSelect>>", lambda _e: on_select(tree, vars_map))

        return vars_map, tree

    def _reload_tree(self, tree, sql):
        for i in tree.get_children():
            tree.delete(i)
        with self._conn() as conn:
            cur = conn.cursor()
            cur.execute(sql)
            for row in cur.fetchall():
                tree.insert("", tk.END, values=["" if x is None else str(x) for x in row])

    def _exec_write(self, sql, params, reload_fn, success_msg):
        try:
            with self._conn() as conn:
                cur = conn.cursor()
                cur.execute(sql, params)
            reload_fn()
            messagebox.showinfo("Başarılı", success_msg)
        except Exception as exc:
            messagebox.showerror("Hata", str(exc))

    @staticmethod
    def _fill_vars(tree, vars_map, keys):
        sel = tree.selection()
        if not sel:
            return
        vals = tree.item(sel[0], "values")
        for k, v in zip(keys, vals):
            vars_map[k].set(v)

    # --- 1. CALISAN ---
    def _build_calisan_tab(self):
        fields = [
            ("id", "Çalışan ID:", ""),
            ("ad", "Ad:", ""),
            ("soyad", "Soyad:", ""),
            ("dt", "Doğum Tarihi (YYYY-AA-GG):", "1995-01-01"),
            ("maas", "Maaş (TL):", ""),
            ("bolum", "Bölüm No:", ""),
        ]
        cols = ("CalisanID", "Ad", "Soyad", "DogumTarihi", "Maas", "BolumNo", "BolumAdi")
        buttons = [
            ("Ekle (INSERT)", self._add_calisan),
            ("Güncelle (UPDATE)", self._update_calisan),
            ("Sil (DELETE)", self._delete_calisan),
            ("Yenile", self._load_calisanlar),
        ]
        self.calisan_vars, self.tree_calisan = self._create_crud_tab(
            "Çalışanlar",
            "Çalışan Bilgileri",
            fields,
            cols,
            buttons,
            lambda t, vm: self._fill_vars(t, vm, ["id", "ad", "soyad", "dt", "maas", "bolum"]),
        )
        self.tabs["calisan"] = self._load_calisanlar

    def _load_calisanlar(self):
        self._reload_tree(
            self.tree_calisan,
            "SELECT C.CalisanID, C.Ad, C.Soyad, Format(C.DogumTarihi, 'yyyy-mm-dd'), "
            "C.Maas, C.BolumNo, B.BolumAdi "
            "FROM CALISAN AS C INNER JOIN BOLUM AS B ON C.BolumNo = B.BolumNo "
            "ORDER BY C.CalisanID",
        )

    def _add_calisan(self):
        v = self.calisan_vars
        self._exec_write(
            "INSERT INTO CALISAN (CalisanID, Ad, Soyad, DogumTarihi, Maas, BolumNo) VALUES (?, ?, ?, ?, ?, ?)",
            (int(v["id"].get()), v["ad"].get().strip(), v["soyad"].get().strip(),
             v["dt"].get().strip(), float(v["maas"].get()), int(v["bolum"].get())),
            self._load_calisanlar,
            "Çalışan eklendi.",
        )

    def _update_calisan(self):
        v = self.calisan_vars
        self._exec_write(
            "UPDATE CALISAN SET Ad = ?, Soyad = ?, DogumTarihi = ?, Maas = ?, BolumNo = ? WHERE CalisanID = ?",
            (v["ad"].get().strip(), v["soyad"].get().strip(), v["dt"].get().strip(),
             float(v["maas"].get()), int(v["bolum"].get()), int(v["id"].get())),
            self._load_calisanlar,
            "Çalışan güncellendi.",
        )

    def _delete_calisan(self):
        self._exec_write(
            "DELETE FROM CALISAN WHERE CalisanID = ?",
            (int(self.calisan_vars["id"].get()),),
            self._load_calisanlar,
            "Çalışan silindi.",
        )

    # --- 2. BOLUM ---
    def _build_bolum_tab(self):
        fields = [
            ("no", "Bölüm No:", ""),
            ("ad", "Bölüm Adı:", ""),
            ("yonetici", "Yönetici ID (opsiyonel):", ""),
        ]
        cols = ("BolumNo", "BolumAdi", "YoneticiID")
        buttons = [
            ("Ekle (INSERT)", self._add_bolum),
            ("Güncelle (UPDATE)", self._update_bolum),
            ("Sil (DELETE)", self._delete_bolum),
            ("Yenile", self._load_bolumler),
        ]
        self.bolum_vars, self.tree_bolum = self._create_crud_tab(
            "Bölümler",
            "Bölüm Bilgileri",
            fields,
            cols,
            buttons,
            lambda t, vm: self._fill_vars(t, vm, ["no", "ad", "yonetici"]),
        )
        self.tabs["bolum"] = self._load_bolumler

    def _load_bolumler(self):
        self._reload_tree(self.tree_bolum, "SELECT BolumNo, BolumAdi, YoneticiID FROM BOLUM ORDER BY BolumNo")

    def _add_bolum(self):
        v = self.bolum_vars
        yid = int(v["yonetici"].get()) if v["yonetici"].get().strip() else None
        self._exec_write(
            "INSERT INTO BOLUM (BolumNo, BolumAdi, YoneticiID) VALUES (?, ?, ?)",
            (int(v["no"].get()), v["ad"].get().strip(), yid),
            self._load_bolumler,
            "Bölüm eklendi.",
        )

    def _update_bolum(self):
        v = self.bolum_vars
        yid = int(v["yonetici"].get()) if v["yonetici"].get().strip() else None
        self._exec_write(
            "UPDATE BOLUM SET BolumAdi = ?, YoneticiID = ? WHERE BolumNo = ?",
            (v["ad"].get().strip(), yid, int(v["no"].get())),
            self._load_bolumler,
            "Bölüm güncellendi.",
        )

    def _delete_bolum(self):
        self._exec_write(
            "DELETE FROM BOLUM WHERE BolumNo = ?",
            (int(self.bolum_vars["no"].get()),),
            self._load_bolumler,
            "Bölüm silindi.",
        )

    # --- 3. BOLUM_KONUM ---
    def _build_konum_tab(self):
        fields = [
            ("no", "Bölüm No:", ""),
            ("lokasyon", "Lokasyon:", ""),
        ]
        cols = ("BolumNo", "Lokasyon", "BolumAdi")
        buttons = [
            ("Ekle (INSERT)", self._add_konum),
            ("Sil (DELETE)", self._delete_konum),
            ("Yenile", self._load_konumlar),
        ]
        self.konum_vars, self.tree_konum = self._create_crud_tab(
            "Bölüm Konumları",
            "Çok Değerli Nitelik: BOLUM_KONUM",
            fields,
            cols,
            buttons,
            lambda t, vm: self._fill_vars(t, vm, ["no", "lokasyon"]),
        )
        self.tabs["konum"] = self._load_konumlar

    def _load_konumlar(self):
        self._reload_tree(
            self.tree_konum,
            "SELECT K.BolumNo, K.Lokasyon, B.BolumAdi "
            "FROM BOLUM_KONUM AS K INNER JOIN BOLUM AS B ON K.BolumNo = B.BolumNo "
            "ORDER BY K.BolumNo, K.Lokasyon",
        )

    def _add_konum(self):
        v = self.konum_vars
        self._exec_write(
            "INSERT INTO BOLUM_KONUM (BolumNo, Lokasyon) VALUES (?, ?)",
            (int(v["no"].get()), v["lokasyon"].get().strip()),
            self._load_konumlar,
            "Konum eklendi.",
        )

    def _delete_konum(self):
        v = self.konum_vars
        self._exec_write(
            "DELETE FROM BOLUM_KONUM WHERE BolumNo = ? AND Lokasyon = ?",
            (int(v["no"].get()), v["lokasyon"].get().strip()),
            self._load_konumlar,
            "Konum silindi.",
        )

    # --- 4. PROJE ---
    def _build_proje_tab(self):
        fields = [
            ("no", "Proje No:", ""),
            ("ad", "Proje Adı:", ""),
            ("butce", "Bütçe (TL):", ""),
            ("bolum", "Bölüm No:", ""),
        ]
        cols = ("ProjeNo", "ProjeAdi", "Butce", "BolumNo", "BolumAdi")
        buttons = [
            ("Ekle (INSERT)", self._add_proje),
            ("Güncelle (UPDATE)", self._update_proje),
            ("Sil (DELETE)", self._delete_proje),
            ("Yenile", self._load_projeler),
        ]
        self.proje_vars, self.tree_proje = self._create_crud_tab(
            "Projeler",
            "Proje Bilgileri",
            fields,
            cols,
            buttons,
            lambda t, vm: self._fill_vars(t, vm, ["no", "ad", "butce", "bolum"]),
        )
        self.tabs["proje"] = self._load_projeler

    def _load_projeler(self):
        self._reload_tree(
            self.tree_proje,
            "SELECT P.ProjeNo, P.ProjeAdi, P.Butce, P.BolumNo, B.BolumAdi "
            "FROM PROJE AS P INNER JOIN BOLUM AS B ON P.BolumNo = B.BolumNo "
            "ORDER BY P.ProjeNo",
        )

    def _add_proje(self):
        v = self.proje_vars
        self._exec_write(
            "INSERT INTO PROJE (ProjeNo, ProjeAdi, Butce, BolumNo) VALUES (?, ?, ?, ?)",
            (int(v["no"].get()), v["ad"].get().strip(), float(v["butce"].get()), int(v["bolum"].get())),
            self._load_projeler,
            "Proje eklendi.",
        )

    def _update_proje(self):
        v = self.proje_vars
        self._exec_write(
            "UPDATE PROJE SET ProjeAdi = ?, Butce = ?, BolumNo = ? WHERE ProjeNo = ?",
            (v["ad"].get().strip(), float(v["butce"].get()), int(v["bolum"].get()), int(v["no"].get())),
            self._load_projeler,
            "Proje güncellendi.",
        )

    def _delete_proje(self):
        self._exec_write(
            "DELETE FROM PROJE WHERE ProjeNo = ?",
            (int(self.proje_vars["no"].get()),),
            self._load_projeler,
            "Proje silindi.",
        )

    # --- 5. CALISIR_PROJE ---
    def _build_calisir_proje_tab(self):
        fields = [
            ("cid", "Çalışan ID:", ""),
            ("pno", "Proje No:", ""),
            ("saat", "Haftalık Saat:", ""),
        ]
        cols = ("CalisanID", "ProjeNo", "HaftalikSaat", "Calisan", "ProjeAdi")
        buttons = [
            ("Ekle (INSERT)", self._add_cp),
            ("Saat Güncelle (UPDATE)", self._update_cp),
            ("Sil (DELETE)", self._delete_cp),
            ("Yenile", self._load_cp),
        ]
        self.cp_vars, self.tree_cp = self._create_crud_tab(
            "Proje Görevleri",
            "M:N İlişki Tablosu: CALISIR_PROJE",
            fields,
            cols,
            buttons,
            lambda t, vm: self._fill_vars(t, vm, ["cid", "pno", "saat"]),
        )
        self.tabs["cp"] = self._load_cp

    def _load_cp(self):
        self._reload_tree(
            self.tree_cp,
            "SELECT CP.CalisanID, CP.ProjeNo, CP.HaftalikSaat, "
            "(C.Ad + ' ' + C.Soyad) AS Calisan, P.ProjeAdi "
            "FROM (CALISIR_PROJE AS CP "
            "INNER JOIN CALISAN AS C ON CP.CalisanID = C.CalisanID) "
            "INNER JOIN PROJE AS P ON CP.ProjeNo = P.ProjeNo "
            "ORDER BY CP.CalisanID, CP.ProjeNo",
        )

    def _add_cp(self):
        v = self.cp_vars
        self._exec_write(
            "INSERT INTO CALISIR_PROJE (CalisanID, ProjeNo, HaftalikSaat) VALUES (?, ?, ?)",
            (int(v["cid"].get()), int(v["pno"].get()), int(v["saat"].get())),
            self._load_cp,
            "Proje görevi eklendi.",
        )

    def _update_cp(self):
        v = self.cp_vars
        self._exec_write(
            "UPDATE CALISIR_PROJE SET HaftalikSaat = ? WHERE CalisanID = ? AND ProjeNo = ?",
            (int(v["saat"].get()), int(v["cid"].get()), int(v["pno"].get())),
            self._load_cp,
            "Haftalık saat güncellendi.",
        )

    def _delete_cp(self):
        v = self.cp_vars
        self._exec_write(
            "DELETE FROM CALISIR_PROJE WHERE CalisanID = ? AND ProjeNo = ?",
            (int(v["cid"].get()), int(v["pno"].get())),
            self._load_cp,
            "Proje görevi silindi.",
        )

    # --- 6. AILE_BIREYI ---
    def _build_aile_tab(self):
        fields = [
            ("cid", "Çalışan ID:", ""),
            ("ad", "Birey Adı:", ""),
            ("yakinlik", "Yakınlık:", ""),
            ("dt", "Doğum Tarihi (YYYY-AA-GG):", "2015-01-01"),
        ]
        cols = ("CalisanID", "BireyAdi", "Yakinlik", "DogumTarihi")
        buttons = [
            ("Ekle (INSERT)", self._add_aile),
            ("Güncelle (UPDATE)", self._update_aile),
            ("Sil (DELETE)", self._delete_aile),
            ("Yenile", self._load_aile),
        ]
        self.aile_vars, self.tree_aile = self._create_crud_tab(
            "Aile Bireyleri",
            "Zayıf Varlık: AILE_BIREYI",
            fields,
            cols,
            buttons,
            lambda t, vm: self._fill_vars(t, vm, ["cid", "ad", "yakinlik", "dt"]),
        )
        self.tabs["aile"] = self._load_aile

    def _load_aile(self):
        self._reload_tree(
            self.tree_aile,
            "SELECT CalisanID, BireyAdi, Yakinlik, Format(DogumTarihi, 'yyyy-mm-dd') "
            "FROM AILE_BIREYI ORDER BY CalisanID, BireyAdi",
        )

    def _add_aile(self):
        v = self.aile_vars
        dt = v["dt"].get().strip() or None
        self._exec_write(
            "INSERT INTO AILE_BIREYI (CalisanID, BireyAdi, Yakinlik, DogumTarihi) VALUES (?, ?, ?, ?)",
            (int(v["cid"].get()), v["ad"].get().strip(), v["yakinlik"].get().strip(), dt),
            self._load_aile,
            "Aile bireyi eklendi.",
        )

    def _update_aile(self):
        v = self.aile_vars
        dt = v["dt"].get().strip() or None
        self._exec_write(
            "UPDATE AILE_BIREYI SET Yakinlik = ?, DogumTarihi = ? WHERE CalisanID = ? AND BireyAdi = ?",
            (v["yakinlik"].get().strip(), dt, int(v["cid"].get()), v["ad"].get().strip()),
            self._load_aile,
            "Aile bireyi güncellendi.",
        )

    def _delete_aile(self):
        v = self.aile_vars
        self._exec_write(
            "DELETE FROM AILE_BIREYI WHERE CalisanID = ? AND BireyAdi = ?",
            (int(v["cid"].get()), v["ad"].get().strip()),
            self._load_aile,
            "Aile bireyi silindi.",
        )

    # --- 7. TEDARIKCI ---
    def _build_tedarikci_tab(self):
        fields = [
            ("id", "Tedarikçi ID:", ""),
            ("ad", "Tedarikçi Adı:", ""),
            ("sehir", "Şehir:", ""),
        ]
        cols = ("TedarikciID", "TedarikciAdi", "Sehir")
        buttons = [
            ("Ekle (INSERT)", self._add_tedarikci),
            ("Güncelle (UPDATE)", self._update_tedarikci),
            ("Sil (DELETE)", self._delete_tedarikci),
            ("Yenile", self._load_tedarikciler),
        ]
        self.tedarikci_vars, self.tree_tedarikci = self._create_crud_tab(
            "Tedarikçiler",
            "Tedarikçi Bilgileri (TEDARIKCI)",
            fields,
            cols,
            buttons,
            lambda t, vm: self._fill_vars(t, vm, ["id", "ad", "sehir"]),
        )
        self.tabs["tedarikci"] = self._load_tedarikciler

    def _load_tedarikciler(self):
        self._reload_tree(
            self.tree_tedarikci,
            "SELECT TedarikciID, TedarikciAdi, Sehir FROM TEDARIKCI ORDER BY TedarikciID",
        )

    def _add_tedarikci(self):
        v = self.tedarikci_vars
        self._exec_write(
            "INSERT INTO TEDARIKCI (TedarikciID, TedarikciAdi, Sehir) VALUES (?, ?, ?)",
            (int(v["id"].get()), v["ad"].get().strip(), v["sehir"].get().strip()),
            self._load_tedarikciler,
            "Tedarikçi eklendi.",
        )

    def _update_tedarikci(self):
        v = self.tedarikci_vars
        self._exec_write(
            "UPDATE TEDARIKCI SET TedarikciAdi = ?, Sehir = ? WHERE TedarikciID = ?",
            (v["ad"].get().strip(), v["sehir"].get().strip(), int(v["id"].get())),
            self._load_tedarikciler,
            "Tedarikçi güncellendi.",
        )

    def _delete_tedarikci(self):
        self._exec_write(
            "DELETE FROM TEDARIKCI WHERE TedarikciID = ?",
            (int(self.tedarikci_vars["id"].get()),),
            self._load_tedarikciler,
            "Tedarikçi silindi.",
        )

    # --- 8. TEDARIK (3-lu iliski) ---
    def _build_tedarik_tab(self):
        fields = [
            ("tid", "Tedarikçi ID:", ""),
            ("bno", "Bölüm No:", ""),
            ("pno", "Proje No:", ""),
            ("tutar", "Tedarik Tutarı (TL):", ""),
        ]
        cols = ("TedarikciID", "BolumNo", "ProjeNo", "TedarikTutari", "TedarikciAdi", "ProjeAdi")
        buttons = [
            ("Ekle (INSERT)", self._add_tedarik),
            ("Tutar Güncelle (UPDATE)", self._update_tedarik),
            ("Sil (DELETE)", self._delete_tedarik),
            ("Yenile", self._load_tedarikler),
        ]
        self.tedarik_vars, self.tree_tedarik = self._create_crud_tab(
            "Tedarik İşlemleri",
            "Üçlü (3-lü) İlişki Tablosu: TEDARIK",
            fields,
            cols,
            buttons,
            lambda t, vm: self._fill_vars(t, vm, ["tid", "bno", "pno", "tutar"]),
        )
        self.tabs["tedarik"] = self._load_tedarikler

    def _load_tedarikler(self):
        self._reload_tree(
            self.tree_tedarik,
            "SELECT TD.TedarikciID, TD.BolumNo, TD.ProjeNo, TD.TedarikTutari, "
            "T.TedarikciAdi, P.ProjeAdi "
            "FROM (TEDARIK AS TD "
            "INNER JOIN TEDARIKCI AS T ON TD.TedarikciID = T.TedarikciID) "
            "INNER JOIN PROJE AS P ON TD.ProjeNo = P.ProjeNo "
            "ORDER BY TD.TedarikciID, TD.BolumNo, TD.ProjeNo",
        )

    def _add_tedarik(self):
        v = self.tedarik_vars
        self._exec_write(
            "INSERT INTO TEDARIK (TedarikciID, BolumNo, ProjeNo, TedarikTutari) VALUES (?, ?, ?, ?)",
            (int(v["tid"].get()), int(v["bno"].get()), int(v["pno"].get()), float(v["tutar"].get())),
            self._load_tedarikler,
            "Tedarik kaydı eklendi.",
        )

    def _update_tedarik(self):
        v = self.tedarik_vars
        self._exec_write(
            "UPDATE TEDARIK SET TedarikTutari = ? WHERE TedarikciID = ? AND BolumNo = ? AND ProjeNo = ?",
            (float(v["tutar"].get()), int(v["tid"].get()), int(v["bno"].get()), int(v["pno"].get())),
            self._load_tedarikler,
            "Tedarik tutarı güncellendi.",
        )

    def _delete_tedarik(self):
        v = self.tedarik_vars
        self._exec_write(
            "DELETE FROM TEDARIK WHERE TedarikciID = ? AND BolumNo = ? AND ProjeNo = ?",
            (int(v["tid"].get()), int(v["bno"].get()), int(v["pno"].get())),
            self._load_tedarikler,
            "Tedarik kaydı silindi.",
        )

    # --- 9. SQL SORGU CALISTIRICI ---
    def _build_sql_tab(self):
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text="SQL Sorgu Çalıştırıcı")

        top = ttk.Frame(tab, padding=8)
        top.pack(fill=tk.X)

        preset_bar = ttk.Frame(top)
        preset_bar.pack(fill=tk.X, pady=(0, 6))
        ttk.Label(preset_bar, text="Hazır Sorgular:").pack(side=tk.LEFT, padx=(0, 6))
        for label, sql in PRESET_QUERIES.items():
            ttk.Button(
                preset_bar,
                text=label,
                command=lambda q=sql: self._load_preset_sql(q),
            ).pack(side=tk.LEFT, padx=3)

        self.sql_text = tk.Text(top, height=4, font=("Consolas", 10))
        self.sql_text.pack(fill=tk.X, pady=4)
        self.sql_text.insert("1.0", PRESET_QUERIES["Çalışan-Bölüm Listesi (JOIN)"])
        ttk.Button(top, text="Sorguyu Çalıştır", command=self.run_custom_sql).pack(anchor="e", pady=4)

        self.tree_sql = ttk.Treeview(tab, show="headings")
        self.tree_sql.pack(fill=tk.BOTH, expand=True, padx=8, pady=6)

    def _load_preset_sql(self, sql):
        self.sql_text.delete("1.0", tk.END)
        self.sql_text.insert("1.0", sql)
        self.run_custom_sql()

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
                        self.tree_sql.insert("", tk.END, values=["" if x is None else str(x) for x in row])
                else:
                    self.refresh_all()
                    messagebox.showinfo("Bilgi", f"Sorgu çalıştırıldı. Etkilenen satır: {cur.rowcount}")
        except Exception as exc:
            messagebox.showerror("SQL Hatası", str(exc))


if __name__ == "__main__":
    app = SirketApp()
    app.mainloop()
