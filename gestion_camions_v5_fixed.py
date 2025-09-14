"""
Gestion Camions v5+ (fichier corrigé)
- Corrigé : indentation, fonctions internes, suppression de bloc orphelin.
- Imports corrigés pour toutes les fonctionnalités.
- Gestion d'erreurs améliorée.
"""

# =============== IMPORTS SYSTÈME ===============
import os
import sys
import sqlite3
import hashlib
import shutil
import calendar
import datetime
import csv
import json
import subprocess
import tempfile
import warnings
import locale
import io

# Configuration des warnings
warnings.filterwarnings('ignore')

# Configuration locale
try:
    locale.setlocale(locale.LC_ALL, 'fr_FR.UTF-8')
except Exception:
    try:
        locale.setlocale(locale.LC_ALL, 'French_France.1252')
    except Exception:
        pass

# =============== IMPORTS TKINTER ===============
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog
import tkinter.font as tkFont

# =============== IMPORTS MATPLOTLIB ===============
import matplotlib
matplotlib.use('TkAgg')  # Configuration pour Tkinter
import matplotlib.pyplot as plt
import matplotlib.dates as mdates

# =============== IMPORTS PANDAS ===============
try:
    import pandas as pd
    pd.set_option('display.max_columns', None)
    pd.set_option('display.width', None)
except ImportError:
    print("⚠️  Pandas non installé. Installation en cours...")
    try:
        subprocess.run([sys.executable, "-m", "pip", "install", "pandas", "openpyxl"], check=True)
        import pandas as pd  # type: ignore
        pd.set_option('display.max_columns', None)
        pd.set_option('display.width', None)
    except Exception as e:
        print(f"❌ Erreur installation pandas: {e}")
        sys.exit(1)

# =============== IMPORTS REPORTLAB ===============
try:
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
    from reportlab.lib import colors, units
    from reportlab.lib.pagesizes import A4, landscape, letter
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
except ImportError:
    print("⚠️  ReportLab non installé. Installation en cours...")
    try:
        subprocess.run([sys.executable, "-m", "pip", "install", "reportlab"], check=True)
        from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak  # type: ignore
        from reportlab.lib import colors, units  # type: ignore
        from reportlab.lib.pagesizes import A4, landscape, letter  # type: ignore
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle  # type: ignore
    except Exception as e:
        print(f"❌ Erreur installation reportlab: {e}")
        sys.exit(1)

# =============== FIN DES IMPORTS ===============



# ---------------- CONFIG ----------------
DB_FILE = "camions_v5.db"
JUSTIF_AUTO = "Écart dans la tolérance"
DEFAULT_USERS = [
    ("admin", "admin123", "admin"),
    ("viewer", "viewer123", "user")
]
JUSTIFS = [
    "Transfert", "Circuit fermé", "Banc d'essai", "Test millipore",
    "Écart non justifié", "Erreur BL", "Erreur mesure", "Fuite" , "Écart toléré"
]

# ---------------- DB init & migration ----------------
def sha256(s: str) -> str:
    return hashlib.sha256(s.encode("utf-8")).hexdigest()

def db_connect():
    return sqlite3.connect(DB_FILE)

# ---------------- DB init & migration (clean) ----------------
def init_db():
    conn = db_connect()
    cur = conn.cursor()

    # Camions
    cur.execute(
        """
    CREATE TABLE IF NOT EXISTS camions (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        code TEXT UNIQUE NOT NULL,
        type TEXT,
        compteurs INTEGER DEFAULT 1,
        centre TEXT
    )"""
    )

    # Ventes
    cur.execute(
        """
    CREATE TABLE IF NOT EXISTS ventes (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        date TEXT NOT NULL,
        camion_id INTEGER NOT NULL,
        index1 INTEGER DEFAULT 0,
        index2 INTEGER DEFAULT 0,
        bl INTEGER DEFAULT 0,
        conso INTEGER DEFAULT 0,
        ecart INTEGER DEFAULT 0,
        justification TEXT,
        prev1 INTEGER DEFAULT 0,
        prev2 INTEGER DEFAULT 0,
        FOREIGN KEY(camion_id) REFERENCES camions(id)
    )"""
    )

    # Users
    cur.execute(
        """
    CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT UNIQUE NOT NULL,
        password_hash TEXT NOT NULL,
        role TEXT NOT NULL CHECK(role IN ('admin','user'))
    )"""
    )
    conn.commit()

    # create default users if none
    cur.execute("SELECT COUNT(*) FROM users")
    if cur.fetchone()[0] == 0:
        for u, p, r in DEFAULT_USERS:
            cur.execute(
                "INSERT INTO users(username,password_hash,role) VALUES(?,?,?)",
                (u, sha256(p), r)
            )
        conn.commit()

    conn.close()

    # Migration après init
    migrate_db()


def migrate_db():
    """Ajoute les colonnes manquantes si absentes."""
    conn = db_connect()
    cur = conn.cursor()

    # ventes : prev1/prev2
    cur.execute("PRAGMA table_info(ventes)")
    cols_v = {row[1] for row in cur.fetchall()}
    if "prev1" not in cols_v:
        cur.execute("ALTER TABLE ventes ADD COLUMN prev1 INTEGER DEFAULT 0")
    if "prev2" not in cols_v:
        cur.execute("ALTER TABLE ventes ADD COLUMN prev2 INTEGER DEFAULT 0")

    # users : can_edit_index
    cur.execute("PRAGMA table_info(users)")
    cols_u = {row[1] for row in cur.fetchall()}
    if "can_edit_index" not in cols_u:
        cur.execute("ALTER TABLE users ADD COLUMN can_edit_index INTEGER DEFAULT 0")

    conn.commit()
    conn.close()


# ---------------- DB helpers ----------------
def get_camions():
    conn = db_connect()
    cur = conn.cursor()
    cur.execute("SELECT id, code, type, compteurs, centre FROM camions ORDER BY code")
    rows = cur.fetchall()
    conn.close()
    return rows

def camion_by_code(code):
    conn = db_connect()
    cur = conn.cursor()
    cur.execute("SELECT id, compteurs, type, centre FROM camions WHERE code=?", (code,))
    r = cur.fetchone()
    conn.close()
    return r


def last_index_before(camion_id, d):
    """Retourne (index1, index2, date) du dernier enregistrement strictement avant d (YYYY-MM-DD)."""
    conn = db_connect()
    cur = conn.cursor()
    cur.execute(
        """
        SELECT index1, index2, date
        FROM ventes
        WHERE camion_id=? AND date<?
        ORDER BY date DESC
        LIMIT 1
        """,
        (camion_id, d),
    )
    r = cur.fetchone()
    conn.close()
    return r

def calcul_conso(idx1, idx2, prev1=0, prev2=0, compteurs=1):
    """Robuste: gère première saisie et valeurs négatives."""
    try:
        idx1 = int(idx1 or 0)
        prev1 = int(prev1 or 0)
        idx2 = int(idx2 or 0)
        prev2 = int(prev2 or 0)
    except Exception:
        return 0
    d1 = idx1 - prev1
    if d1 < 0:
        d1 = 0
    if compteurs == 1:
        d2 = 0
    else:
        d2 = idx2 - prev2
        if d2 < 0:
            d2 = 0
    return d1 + d2

def calc_tolerance(bl: int) -> float:
    try:
        bl = float(bl or 0)
    except Exception:
        bl = 0.0
    return 15.0 * (bl / 1000.0)


# ---------------- Helpers Excel ----------------
def nettoyer_donnees_excel(df: 'pd.DataFrame') -> 'pd.DataFrame':
    """Nettoie un DataFrame issu d'un RJVC-BL Excel.

    - Uniformise les noms de colonnes en supprimant espaces/accents usuels
    - Supprime les lignes totalement vides
    - Convertit les colonnes numériques connues en float si présentes
    """
    try:
        # Normaliser les noms de colonnes
        new_cols = []
        for c in df.columns:
            cn = str(c).strip().lower().replace(" ", "_")
            cn = cn.replace("é", "e").replace("è", "e").replace("ê", "e").replace("à", "a")
            new_cols.append(cn)
        df.columns = new_cols

        # Supprimer lignes vides
        df = df.dropna(how='all')

        # Tentative conversion de quelques colonnes usuelles
        for cand in ["quantite", "qte", "blf", "bl", "ecart"]:
            if cand in df.columns:
                df[cand] = pd.to_numeric(df[cand], errors='coerce')

        return df
    except Exception:
        return df


# ---------------- Application ----------------
class App:
    def __init__(self, root):
        self.root = root
        self.root.title("Gestion Camions v5+ (Sécurisé)")
        self.root.geometry("1280x760")

        self.session = {"username": None, "role": "user", "is_admin": False}
        self.current_edit_vid = None  # pour édition éventuelle

        # Configuration des styles
        self.setup_styles()

        self.build_menu()
        self.build_ui()
        # force login modal at start
        self.show_login_modal(block=True)

    def setup_styles(self):
        """Configure les styles et couleurs de l'interface"""
        # Configuration du style ttk
        style = ttk.Style()

        # Thème moderne
        style.theme_use('clam')

        # Couleurs personnalisées
        style.configure('Header.TFrame', background='#2c3e50')
        style.configure('Header.TLabel', background='#2c3e50', foreground='white', font=('Arial', 12, 'bold'))

        # Styles pour les boutons
        style.configure('Accent.TButton', background='#3498db', foreground='white', font=('Arial', 10, 'bold'))
        style.map('Accent.TButton', background=[('active', '#2980b9')])

        # Styles pour les frames
        style.configure('Card.TFrame', background='white', relief='raised', borderwidth=1)
        style.configure('Info.TFrame', background='#ecf0f1', relief='flat')

        # Styles pour les labels
        style.configure('Title.TLabel', font=('Arial', 16, 'bold'), foreground='#2c3e50')
        style.configure('Subtitle.TLabel', font=('Arial', 12, 'bold'), foreground='#34495e')
        style.configure('Info.TLabel', font=('Arial', 10), foreground='#7f8c8d')

        # Styles pour les entrées
        style.configure('Modern.TEntry', fieldbackground='white', borderwidth=2, relief='solid')

        # Configuration de la fenêtre principale
        self.root.configure(bg='#ecf0f1')

    # ------------- Menu -------------
    def build_menu(self):
        menubar = tk.Menu(self.root)

        filem = tk.Menu(menubar, tearoff=0)
        filem.add_command(label="Sauvegarder DB...", command=self.backup_db)
        filem.add_command(label="Restaurer DB...", command=self.restore_db)
        filem.add_separator()
        filem.add_command(label="Quitter", command=self.root.destroy)
        menubar.add_cascade(label="Fichier", menu=filem)

        sess = tk.Menu(menubar, tearoff=0)
        sess.add_command(label="Connexion", command=lambda: self.show_login_modal(block=True))
        sess.add_command(label="Déconnexion", command=self.logout)
        menubar.add_cascade(label="Session", menu=sess)

        # ajout rapide d'accès à l'histogramme dans le menu (optionnel)
        menubar.add_command(label="Histogramme ventes", command=self.show_sales_histogram)

        self.root.config(menu=menubar)

    # ------------- UI Layout -------------
    def build_ui(self):
        self.nb = ttk.Notebook(self.root)
        self.nb.pack(fill="both", expand=True)

        # Saisie & Consultation
        self.tab_saisie = ttk.Frame(self.nb)
        self.nb.add(self.tab_saisie, text="Saisie & Consultation")
        self.build_tab_saisie(self.tab_saisie)

        # Exports
        self.tab_export = ttk.Frame(self.nb)
        self.nb.add(self.tab_export, text="Exports & Rapports")
        self.build_tab_export(self.tab_export)

        # Gestion admin
        self.tab_gestion = ttk.Frame(self.nb)
        self.nb.add(self.tab_gestion, text="Gestion (admin)")
        self.build_tab_gestion(self.tab_gestion)

        # disable admin functions until login
        self.enable_admin(False)

        # Gestion utilisateurs (admin)
        self.tab_users = ttk.Frame(self.nb)
        self.nb.add(self.tab_users, text="Gestion utilisateurs")
        self.build_tab_users(self.tab_users)

        # Tableau de bord
        self.tab_dashboard = ttk.Frame(self.nb)
        self.nb.add(self.tab_dashboard, text="Tableau de bord")
        self.build_tab_dashboard(self.tab_dashboard)

        # Calcul RJVC-BL (Style Excel)
        self.tab_rjvc = ttk.Frame(self.nb)
        self.nb.add(self.tab_rjvc, text="RJVC-BL Excel")
        self.build_tab_rjvc(self.tab_rjvc)

        # Recherche avancée
        self.tab_search = ttk.Frame(self.nb)
        self.nb.add(self.tab_search, text="Recherche avancée")
        self.build_tab_search(self.tab_search)



    # ------------- Tab Saisie & Consultation -------------
    def build_tab_saisie(self, parent):
        # Frame principal avec style moderne
        main_frame = ttk.Frame(parent, style='Info.TFrame')
        main_frame.pack(fill="both", expand=True, padx=10, pady=10)

        # Titre de la section
        title_frame = ttk.Frame(main_frame, style='Card.TFrame')
        title_frame.pack(fill="x", pady=(0, 10))
        ttk.Label(title_frame, text="Saisie & Consultation des Ventes", style='Title.TLabel').pack(pady=15)

        # Frame principal avec deux colonnes
        content_frame = ttk.Frame(main_frame)
        content_frame.pack(fill="both", expand=True)

        # Colonne gauche - Formulaire de saisie
        left = ttk.LabelFrame(content_frame, text="Saisie des Ventes", padding=15, style='Card.TFrame')
        left.pack(side="left", fill="y", padx=(0, 10))

        # Import des BL par journée
        import_frame = ttk.LabelFrame(left, text="Import BL par Journée", padding=10)
        import_frame.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 15))

        ttk.Label(import_frame, text="Date:", style='Subtitle.TLabel').grid(row=0, column=0, sticky="w", padx=(0, 5))
        self.entry_date_import = tk.Entry(import_frame, width=15)
        self.entry_date_import.insert(0, datetime.date.today().strftime("%d/%m/%Y"))
        self.entry_date_import.grid(row=0, column=1, padx=(0, 10))

        ttk.Button(import_frame, text="Importer BL de la journée",
                  command=self.importer_bl_journee, style='Accent.TButton').grid(row=0, column=2, padx=5)

        ttk.Button(import_frame, text="Synchroniser avec RJVC-BL",
                  command=self.sync_bl_vers_rjvc, style='Accent.TButton').grid(row=0, column=3, padx=5)

        # Form
        ttk.Label(left, text="Camion", style='Subtitle.TLabel').grid(row=1, column=0, sticky="w", pady=(10, 5))
        self.combo_camion = ttk.Combobox(left, state="readonly", width=30)
        self.combo_camion.grid(row=1, column=1, pady=(10, 5))

        ttk.Label(left, text="Date (YYYY-MM-DD)", style='Subtitle.TLabel').grid(row=2, column=0, sticky="w", pady=5)
        self.entry_date = tk.Entry(left, width=30)
        self.entry_date.insert(0, datetime.date.today().isoformat())
        self.entry_date.grid(row=2, column=1, pady=5)

        frm_prev = ttk.LabelFrame(left, text="Index J-1 (auto)", padding=10)
        frm_prev.grid(row=3, column=0, columnspan=2, pady=10, sticky="ew")
        ttk.Label(frm_prev, text="Idx1:", style='Subtitle.TLabel').grid(row=0, column=0, padx=(0, 10))
        self.var_prev1 = tk.StringVar(value="0")
        ttk.Label(frm_prev, textvariable=self.var_prev1, style='Info.TLabel').grid(row=0, column=1, padx=(0, 20))
        ttk.Label(frm_prev, text="Idx2:", style='Subtitle.TLabel').grid(row=0, column=2, padx=(0, 10))
        self.var_prev2 = tk.StringVar(value="0")
        ttk.Label(frm_prev, textvariable=self.var_prev2, style='Info.TLabel').grid(row=0, column=3)

        ttk.Label(left, text="Idx1 J", style='Subtitle.TLabel').grid(row=4, column=0, sticky="w", pady=(10, 5))
        self.entry_idx1 = tk.Entry(left, width=30)
        self.entry_idx1.grid(row=4, column=1, pady=(10, 5))

        ttk.Label(left, text="Idx2 J", style='Subtitle.TLabel').grid(row=5, column=0, sticky="w", pady=5)
        self.entry_idx2 = tk.Entry(left, width=30)
        self.entry_idx2.grid(row=5, column=1, pady=5)

        ttk.Label(left, text="BL (L)", style='Subtitle.TLabel').grid(row=6, column=0, sticky="w", pady=5)
        self.entry_bl = tk.Entry(left, width=30)
        self.entry_bl.grid(row=6, column=1, pady=5)

        ttk.Label(left, text="Justification", style='Subtitle.TLabel').grid(row=7, column=0, sticky="w", pady=5)
        self.combo_justif = ttk.Combobox(left, values=JUSTIFS, state="readonly", width=27)
        self.combo_justif.grid(row=7, column=1, pady=5)

        self.btn_add_sale = ttk.Button(left, text="Enregistrer vente (J)", command=self.ajouter_vente, style='Accent.TButton')
        self.btn_add_sale.grid(row=8, column=0, columnspan=2, pady=15)

        # Results
        frm_res = ttk.LabelFrame(left, text="Calcul (auto)", padding=10)
        frm_res.grid(row=9, column=0, columnspan=2, pady=10, sticky="ew")
        self.var_conso = tk.StringVar(value="0")
        self.var_ecart = tk.StringVar(value="0")
        self.var_tol = tk.StringVar(value="±0.0")
        ttk.Label(frm_res, text="Conso:", style='Subtitle.TLabel').grid(row=0, column=0, padx=(0, 10))
        ttk.Label(frm_res, textvariable=self.var_conso, style='Info.TLabel').grid(row=0, column=1, padx=(0, 20))
        ttk.Label(frm_res, text="Écart:", style='Subtitle.TLabel').grid(row=1, column=0, padx=(0, 10))
        ttk.Label(frm_res, textvariable=self.var_ecart, style='Info.TLabel').grid(row=1, column=1, padx=(0, 20))
        ttk.Label(frm_res, text="Tolérance:", style='Subtitle.TLabel').grid(row=2, column=0, padx=(0, 10))
        ttk.Label(frm_res, textvariable=self.var_tol, style='Info.TLabel').grid(row=2, column=1, padx=(0, 20))

        # Bindings for auto-update
        self.combo_camion.bind("<<ComboboxSelected>>", lambda e: self.on_camion_selected())
        self.entry_date.bind("<KeyRelease>", lambda e: self.on_camion_selected())
        for w in (self.entry_idx1, self.entry_idx2, self.entry_bl):
            w.bind("<KeyRelease>", lambda e: self.recalc())

        # Colonne droite - Tableau des ventes
        right = ttk.LabelFrame(content_frame, text="Consultation des Ventes", padding=15, style='Card.TFrame')
        right.pack(side="right", fill="both", expand=True)

        # Table avec scrollbars
        ttk.Label(right, text="Ventes (sélectionner pour modifier/supprimer)", style='Subtitle.TLabel').pack(anchor="w", pady=(0, 10))
        table_frame = ttk.Frame(right)
        table_frame.pack(fill="both", expand=True)
        cols = ("ID","Date","Camion","Centre","J-1 Idx1","J-1 Idx2","Idx1","Idx2","BL","Conso","Ecart","Justif")
        self.tree_ventes = ttk.Treeview(table_frame, columns=cols, show="headings", height=18)
        for c in cols:
            self.tree_ventes.heading(c, text=c)
            self.tree_ventes.column(c, width=100, anchor="center")
        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree_ventes.yview)
        hsb = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree_ventes.xview)
        self.tree_ventes.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree_ventes.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        # tags colors
        self.tree_ventes.tag_configure("ok", background="#d4f7d4")
        self.tree_ventes.tag_configure("justifie", background="#ffe5b4")
        self.tree_ventes.tag_configure("probleme", background="#f7d4d4")

        # actions
        frame_actions = ttk.Frame(right)
        frame_actions.pack(fill="x", pady=6)
        self.btn_mod_sale = ttk.Button(frame_actions, text="Modifier vente", command=self.modifier_vente)
        self.btn_mod_sale.pack(side="left", padx=4)
        self.btn_del_sale = ttk.Button(frame_actions, text="Supprimer vente", command=self.supprimer_vente)
        self.btn_del_sale.pack(side="left", padx=4)

        ttk.Label(frame_actions, text="Filtre centre").pack(side="left", padx=6)
        self.combo_filter_centre = ttk.Combobox(frame_actions, values=["","A22","A23","A24","A25"], width=8)
        self.combo_filter_centre.pack(side="left")
        ttk.Button(frame_actions, text="Appliquer",
                   command=lambda: self.refresh_ventes(self.combo_filter_centre.get() or None)).pack(side="left", padx=4)

        ttk.Label(frame_actions, text="Filtre écart").pack(side="left", padx=6)
        self.combo_filter_ecart = ttk.Combobox(frame_actions, values=["","Tolérance","Justifié","Problème"], width=10)
        self.combo_filter_ecart.pack(side="left")
        ttk.Button(frame_actions, text="Appliquer filtre écart",
                   command=lambda: self.refresh_ventes(self.combo_filter_centre.get() or None,
                                                       self.combo_filter_ecart.get() or None)).pack(side="left", padx=4)

        ttk.Button(frame_actions, text="Réinitialiser",
                   command=lambda: self.refresh_ventes(None)).pack(side="left", padx=4)

        # Fill combobox camions
        self.refresh_camions()
        self.refresh_combo_camion()
        self.refresh_ventes(None)

    # ------------- Tab Exports -------------
    def build_tab_export(self, parent):
        frame_exports = ttk.Frame(parent, padding=8)
        frame_exports.pack(anchor="w", fill="x")

        # Export par date
        ttk.Label(frame_exports, text="Export par date (YYYY-MM-DD)").grid(row=0, column=0)
        self.entry_export_date = tk.Entry(frame_exports)
        self.entry_export_date.grid(row=0, column=1)
        ttk.Button(frame_exports, text="Exporter date (PDF+CSV)",
                   command=self.do_export_date).grid(row=0, column=2, padx=6, pady=6)

        # Export par mois
        ttk.Label(frame_exports, text="Export par mois").grid(row=1, column=0)
        self.spin_month = tk.Spinbox(frame_exports, from_=1, to=12, width=5)
        self.spin_month.grid(row=1, column=1)

        self.spin_year = tk.Spinbox(frame_exports, from_=2020, to=2100, width=7)
        self.spin_year.grid(row=1, column=2)

        ttk.Button(frame_exports, text="Exporter mois (PDF+CSV)",
                   command=self.do_export_month).grid(row=1, column=3, padx=6)
        ttk.Button(
            frame_exports,
            text="Histogramme mois",
            command=lambda: self.show_histogram_period(
                self.rows_for_month(int(self.spin_year.get()), int(self.spin_month.get())),
                f"Conso {self.spin_month.get()}/{self.spin_year.get()}"
            )
        ).grid(row=1, column=4)

        # Export par année
        ttk.Label(frame_exports, text="Export par année").grid(row=2, column=0)
        self.spin_year_only = tk.Spinbox(frame_exports, from_=2020, to=2100, width=7)
        self.spin_year_only.grid(row=2, column=1)

        ttk.Button(
            frame_exports,
            text="Exporter année (PDF+CSV)",
            command=lambda: self.do_export_year(int(self.spin_year_only.get()))
        ).grid(row=2, column=2)

        ttk.Button(
            frame_exports,
            text="Histogramme année",
            command=lambda: self.show_histogram_period(
                self.rows_for_year(int(self.spin_year_only.get())),
                f"Conso Année {self.spin_year_only.get()}"
            )
        ).grid(row=2, column=3)

        # --- Nouveau : Histogramme ventes par centre ---
        ttk.Button(
            frame_exports,
            text="Histogramme ventes par centre",
            command=self.show_sales_histogram
        ).grid(row=3, column=0, pady=10)

    # ------------- Tab Gestion (admin) -------------
    def build_tab_gestion(self, parent):
        ttk.Label(parent, text="Ajouter un camion (admin)").grid(row=0, column=0, columnspan=2, pady=4)
        ttk.Label(parent, text="Code").grid(row=1, column=0)
        self.entry_code = tk.Entry(parent)
        self.entry_code.grid(row=1, column=1)
        ttk.Label(parent, text="Type").grid(row=2, column=0)
        self.combo_type = ttk.Combobox(parent, values=["Avitailleur","Oleo"])
        self.combo_type.grid(row=2, column=1)
        ttk.Label(parent, text="Compteurs").grid(row=3, column=0)
        self.spin_compteurs = tk.Spinbox(parent, from_=1, to=2, width=5)
        self.spin_compteurs.grid(row=3, column=1)
        ttk.Label(parent, text="Centre").grid(row=4, column=0)
        self.combo_centre = ttk.Combobox(parent, values=["A22","A23","A24","A25"])
        self.combo_centre.grid(row=4, column=1)
        self.btn_add_camion = ttk.Button(parent, text="Ajouter camion", command=self.ajouter_camion_admin)
        self.btn_add_camion.grid(row=5, column=0, columnspan=2, pady=6)
        self.btn_del_camion = ttk.Button(parent, text="Supprimer camion sélectionné", command=self.supprimer_camion_admin)
        self.btn_del_camion.grid(row=6, column=0, columnspan=2, pady=6)

        frame_cam = ttk.Frame(parent)
        frame_cam.grid(row=7, column=0, columnspan=2, sticky="nsew", pady=4)
        cols_cam = ("id","code","type","compteurs","centre")
        self.tree_cam = ttk.Treeview(frame_cam, columns=cols_cam, show="headings", height=10)
        for c in cols_cam:
            self.tree_cam.heading(c, text=c)
            self.tree_cam.column(c, width=120, anchor="center")
        vsb = ttk.Scrollbar(frame_cam, orient="vertical", command=self.tree_cam.yview)
        hsb = ttk.Scrollbar(frame_cam, orient="horizontal", command=self.tree_cam.xview)
        self.tree_cam.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree_cam.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        frame_cam.rowconfigure(0, weight=1)
        frame_cam.columnconfigure(0, weight=1)

    
    # ------------- Tab Gestion utilisateurs (admin) -------------
    def build_tab_users(self, parent):
        ttk.Label(parent, text="Ajouter un utilisateur (admin)").grid(row=0, column=0, columnspan=2, pady=4)
        ttk.Label(parent, text="Nom d'utilisateur").grid(row=1, column=0)
        self.entry_user = tk.Entry(parent)
        self.entry_user.grid(row=1, column=1)
        ttk.Label(parent, text="Mot de passe").grid(row=2, column=0)
        self.entry_pass = tk.Entry(parent, show="*")
        self.entry_pass.grid(row=2, column=1)
        ttk.Label(parent, text="Rôle").grid(row=3, column=0)
        self.combo_role = ttk.Combobox(parent, values=["admin","user"])
        self.combo_role.grid(row=3, column=1)
        self.var_edit_index = tk.BooleanVar()
        self.chk_edit_index = ttk.Checkbutton(parent, text="Peut corriger index", variable=self.var_edit_index)
        self.chk_edit_index.grid(row=4, column=0, columnspan=2)
        self.btn_add_user = ttk.Button(parent, text="Ajouter utilisateur", command=self.ajouter_utilisateur)
        self.btn_add_user.grid(row=5, column=0, columnspan=2, pady=6)
        self.btn_del_user = ttk.Button(parent, text="Supprimer utilisateur sélectionné", command=self.supprimer_utilisateur)
        self.btn_del_user.grid(row=6, column=0, columnspan=2, pady=6)

        frame_u = ttk.Frame(parent)
        frame_u.grid(row=7, column=0, columnspan=2, sticky="nsew", pady=4)
        cols_u = ("id","username","role","can_edit_index")
        self.tree_users = ttk.Treeview(frame_u, columns=cols_u, show="headings", height=10)
        for c in cols_u:
            self.tree_users.heading(c, text=c)
            self.tree_users.column(c, width=120, anchor="center")
        vsb = ttk.Scrollbar(frame_u, orient="vertical", command=self.tree_users.yview)
        self.tree_users.configure(yscrollcommand=vsb.set)
        self.tree_users.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        frame_u.rowconfigure(0, weight=1)
        frame_u.columnconfigure(0, weight=1)
        self.refresh_users()

    # ------------- Actions: camions -------------
    def refresh_camions(self):
        if not hasattr(self, "tree_cam"):
            return
        for r in self.tree_cam.get_children():
            self.tree_cam.delete(r)
        for row in get_camions():
            self.tree_cam.insert("", "end", values=row)

    def refresh_combo_camion(self):
        items = [c[1] for c in get_camions()]
        self.combo_camion['values'] = items

    def ajouter_camion_admin(self):
        if not self.session["is_admin"]:
            messagebox.showerror("Accès refusé", "Fonction réservée à l'administrateur.")
            return
        code = self.entry_code.get().strip()
        type_ = self.combo_type.get().strip()
        try:
            compteurs = int(self.spin_compteurs.get())
        except Exception:
            messagebox.showerror("Erreur", "Compteurs invalide")
            return
        centre = self.combo_centre.get().strip()
        if not code or not centre:
            messagebox.showerror("Erreur","Code et centre obligatoires")
            return
        conn = db_connect()
        cur = conn.cursor()
        try:
            cur.execute("INSERT INTO camions (code, type, compteurs, centre) VALUES(?,?,?,?)",
                        (code, type_, compteurs, centre))
            conn.commit()
            messagebox.showinfo("OK", f"Camion {code} ajouté")
            self.refresh_camions()
            self.refresh_combo_camion()
            self.entry_code.delete(0, tk.END)
        except sqlite3.IntegrityError:
            messagebox.showerror("Erreur", "Code camion déjà existant")
        finally:
            conn.close()

    def supprimer_camion_admin(self):
        if not self.session["is_admin"]:
            messagebox.showerror("Accès refusé", "Seul l'administrateur peut supprimer des camions.")
            return
        sel = self.tree_cam.selection()
        if not sel:
            messagebox.showwarning("Info","Sélectionner un camion")
            return
        cid = self.tree_cam.item(sel[0])['values'][0]
        if not messagebox.askyesno("Confirmer", "Supprimer ce camion et toutes ses ventes ?"):
            return
        conn = db_connect()
        cur = conn.cursor()
        cur.execute("DELETE FROM ventes WHERE camion_id=?", (cid,))
        cur.execute("DELETE FROM camions WHERE id=?", (cid,))
        conn.commit()
        conn.close()
        self.refresh_camions()
        self.refresh_combo_camion()
        self.refresh_ventes(None)
        messagebox.showinfo("OK", "Camion supprimé")

    def refresh_users(self):
        if not hasattr(self, "tree_users"):
            return
        for r in self.tree_users.get_children():
            self.tree_users.delete(r)
        conn = db_connect()
        cur = conn.cursor()
        cur.execute("SELECT id, username, role, can_edit_index FROM users ORDER BY username")
        rows = cur.fetchall()
        conn.close()
        for row in rows:
            self.tree_users.insert("", "end", values=row)

    def ajouter_utilisateur(self):
        if not self.session["is_admin"]:
            messagebox.showerror("Accès refusé","Seul l'admin peut ajouter des utilisateurs.")
            return
        u = self.entry_user.get().strip()
        p = self.entry_pass.get()
        r = self.combo_role.get().strip()
        if not u or not p or not r:
            messagebox.showerror("Erreur","Tous les champs sont requis")
            return
        can_edit = 1 if self.var_edit_index.get() else 0
        conn = db_connect()
        cur = conn.cursor()
        try:
            cur.execute("INSERT INTO users(username,password_hash,role,can_edit_index) VALUES(?,?,?,?)",
                        (u, sha256(p), r, can_edit))
            conn.commit()
            messagebox.showinfo("OK", f"Utilisateur {u} ajouté")
            self.refresh_users()
            self.entry_user.delete(0,tk.END)
            self.entry_pass.delete(0,tk.END)
        except sqlite3.IntegrityError:
            messagebox.showerror("Erreur","Nom d'utilisateur déjà existant")
        finally:
            conn.close()

    def supprimer_utilisateur(self):
        if not self.session["is_admin"]:
            messagebox.showerror("Accès refusé","Seul l'admin peut supprimer des utilisateurs.")
            return
        sel = self.tree_users.selection()
        if not sel:
            messagebox.showwarning("Info","Sélectionner un utilisateur")
            return
        uid = self.tree_users.item(sel[0])['values'][0]
        if not messagebox.askyesno("Confirmer","Supprimer cet utilisateur ?"):
            return
        conn = db_connect()
        cur = conn.cursor()
        cur.execute("DELETE FROM users WHERE id=?", (uid,))
        conn.commit()
        conn.close()
        self.refresh_users()
        messagebox.showinfo("OK","Utilisateur supprimé")

    # ------------- Actions: ventes -------------
    def on_camion_selected(self):
        code = self.combo_camion.get().strip()
        if not code:
            return
        info = camion_by_code(code)
        if not info:
            return
        camion_id, compteurs, _, _ = info
        d = self.entry_date.get().strip() or datetime.date.today().isoformat()

        # si une vente existe déjà pour ce camion+date -> charger pour édition
        conn = db_connect()
        cur = conn.cursor()
        cur.execute("SELECT id, index1, index2, bl, prev1, prev2 FROM ventes WHERE camion_id=? AND date=? LIMIT 1", (camion_id, d))
        exist = cur.fetchone()
        conn.close()
        if exist:
            vid, idx1, idx2, bl, p1, p2 = exist
            self.current_edit_vid = vid
            self.var_prev1.set(str(p1))
            self.var_prev2.set(str(p2))
            self.entry_idx1.config(state="normal")
            self.entry_idx2.config(state="normal")
            self.entry_idx1.delete(0, tk.END)
            self.entry_idx1.insert(0, str(idx1 or 0))
            if compteurs == 1:
                self.entry_idx2.delete(0, tk.END)
                self.entry_idx2.insert(0, "0")
                self.entry_idx2.config(state="disabled")
            else:
                self.entry_idx2.delete(0, tk.END)
                self.entry_idx2.insert(0, str(idx2 or 0))
            self.entry_bl.delete(0, tk.END)
            self.entry_bl.insert(0, str(bl or 0))
            self.btn_add_sale.config(text="Mettre à jour vente (J)")
        else:
            self.current_edit_vid = None
            prev = last_index_before(camion_id, d)
            p1 = prev[0] if prev else 0
            p2 = prev[1] if prev else 0
            self.var_prev1.set(str(p1))
            self.var_prev2.set(str(p2))
            self.entry_idx1.config(state="normal")
            self.entry_idx2.config(state="normal")
            self.entry_idx1.delete(0, tk.END)
            self.entry_idx1.insert(0, str(p1 or ""))
            if compteurs == 1:
                self.entry_idx2.delete(0, tk.END)
                self.entry_idx2.insert(0, "0")
                self.entry_idx2.config(state="disabled")
            else:
                self.entry_idx2.delete(0, tk.END)
                self.entry_idx2.insert(0, str(p2 or ""))
            self.entry_bl.delete(0, tk.END)
            self.btn_add_sale.config(text="Enregistrer vente (J)")

        self.recalc()

    def recalc(self, event=None):
        try:
            idx1 = int(self.entry_idx1.get() or 0)
            idx2 = int(self.entry_idx2.get() or 0)
            bl = int(self.entry_bl.get() or 0)
        except Exception:
            return
        # determine compteurs for selected camion
        compteurs = 1
        info = camion_by_code(self.combo_camion.get().strip()) if self.combo_camion.get().strip() else None
        if info:
            compteurs = info[1]
        # previous
        try:
            prev1 = int(self.var_prev1.get() or 0)
            prev2 = int(self.var_prev2.get() or 0)
        except Exception:
            prev1 = 0
            prev2 = 0
        conso = calcul_conso(idx1, idx2, prev1, prev2, compteurs)
        ecart = conso - bl
        tol = calc_tolerance(bl)
        self.var_conso.set(str(conso))
        self.var_ecart.set(str(ecart))
        self.var_tol.set(f"±{tol:.1f}")

    def ajouter_vente(self):
        if not self.session["is_admin"]:
            messagebox.showerror("Accès refusé", "Seul l'administrateur peut enregistrer des ventes.")
            return
        code = self.combo_camion.get().strip()
        if not code:
            messagebox.showerror("Erreur", "Choisir un camion")
            return
        info = camion_by_code(code)
        if not info:
            messagebox.showerror("Erreur", "Camion introuvable")
            return
        camion_id, compteurs, _, _ = info
        d = self.entry_date.get().strip() or datetime.date.today().isoformat()
        try:
            idx1 = int(self.entry_idx1.get() or 0)
            idx2 = int(self.entry_idx2.get() or 0)
            bl = int(self.entry_bl.get() or 0)
        except Exception:
            messagebox.showerror("Erreur", "Index et BL doivent être numériques")
            return
        if compteurs == 1:
            idx2 = 0

        conn = db_connect()
        cur = conn.cursor()

        if self.current_edit_vid:
            # update existing
            cur.execute("SELECT prev1, prev2 FROM ventes WHERE id= ?", (self.current_edit_vid,))
            row = cur.fetchone()
            p1, p2 = (row if row else (0, 0))
            conso = calcul_conso(idx1, idx2, p1, p2, compteurs)
            ecart = conso - bl
            tol = calc_tolerance(bl)
            just = JUSTIF_AUTO if abs(ecart) <= tol else None
            cur.execute(
                """UPDATE ventes
                           SET index1=?, index2=?, bl=?, conso=?, ecart=?, justification=?
                           WHERE id=?""",
                (idx1, idx2, bl, conso, ecart, just, self.current_edit_vid),
            )
            conn.commit()
            conn.close()
            messagebox.showinfo("OK", f"Vente mise à jour (Conso={conso}, Écart={ecart}, Tol ±{tol:.1f})")
        else:
            prev = last_index_before(camion_id, d)
            p1 = prev[0] if prev else 0
            p2 = prev[1] if prev else 0
            conso = calcul_conso(idx1, idx2, p1, p2, compteurs)
            ecart = conso - bl
            tol = calc_tolerance(bl)
            just = JUSTIF_AUTO if abs(ecart) <= tol else None
            cur.execute(
                """
                INSERT INTO ventes(date, camion_id, index1, index2, bl, conso, ecart, justification, prev1, prev2)
                VALUES(?,?,?,?,?,?,?,?,?,?)
            """,
                (d, camion_id, idx1, idx2, bl, conso, ecart, just, p1, p2),
            )
            conn.commit()
            conn.close()
            messagebox.showinfo("OK", f"Vente enregistrée (Conso={conso}, Écart={ecart}, Tol ±{tol:.1f})")

        # if outside tolerance propose adding justification now
        if abs(ecart) > tol and not just:
            if messagebox.askyesno("Justification", "Voulez-vous saisir une justification maintenant ?"):
                # déterminer id si on vient d'insérer
                if not self.current_edit_vid:
                    # récupérer dernière entrée insérée
                    conn = db_connect()
                    cur = conn.cursor()
                    cur.execute("SELECT id FROM ventes WHERE camion_id=? AND date=? ORDER BY id DESC LIMIT 1", (camion_id, d))
                    r = cur.fetchone()
                    conn.close()
                    if r:
                        self.open_justification_editor(r[0])
                else:
                    self.open_justification_editor(self.current_edit_vid)

        self.refresh_ventes(self.combo_filter_centre.get() or None)
        self.on_camion_selected()

    def open_justification_editor(self, vente_id: int):
        if not self.session["is_admin"]:
            messagebox.showerror("Accès refusé", "Seul l'administrateur peut modifier des ventes.")
            return
        conn = db_connect()
        cur = conn.cursor()
        cur.execute("SELECT bl, conso, ecart, justification FROM ventes WHERE id= ?", (vente_id,))
        r = cur.fetchone()
        conn.close()
        if not r:
            messagebox.showerror("Erreur","Vente introuvable")
            return
        bl, conso, ecart, old_j = r
        tol = calc_tolerance(bl)
        win = tk.Toplevel(self.root)
        win.title(f"Justification vente #{vente_id}")
        win.grab_set()

        ttk.Label(win, text=f"BL: {bl} | Conso: {conso} | Écart: {ecart} (Tol ±{tol:.1f})").grid(row=0,column=0,columnspan=2, pady=6)
        ttk.Label(win, text="Justification").grid(row=1,column=0, sticky="e", padx=4, pady=4)
        ej = ttk.Combobox(win, values=JUSTIFS, state="readonly", width=40)
        ej.grid(row=1,column=1, padx=4, pady=4)
        if old_j and old_j != JUSTIF_AUTO:
            ej.set(old_j)

        def save():
            new_just = ej.get().strip() or None
            if abs(ecart) > tol and not new_just:
                messagebox.showerror("Erreur", "Justification requise (hors tolérance).")
                return
            conn = db_connect()
            cur = conn.cursor()
            cur.execute("UPDATE ventes SET justification=? WHERE id=?", (new_just, vente_id))
            conn.commit()
            conn.close()
            win.destroy()
            self.refresh_ventes(self.combo_filter_centre.get() or None)
            messagebox.showinfo("OK", "Justification enregistrée")

        ttk.Button(win, text="Enregistrer", command=save).grid(row=2,column=0,columnspan=2,pady=6)

    def refresh_ventes(self, filter_centre=None, filter_ecart=None):
        for r in self.tree_ventes.get_children():
            self.tree_ventes.delete(r)
        conn = db_connect()
        cur = conn.cursor()
        base_sql = '''
            SELECT v.id, v.date, c.code, c.centre,
                   v.prev1, v.prev2,
                   v.index1, v.index2,
                   v.bl, v.conso, v.ecart, v.justification
            FROM ventes v JOIN camions c ON v.camion_id=c.id
        '''
        if filter_centre:
            sql = base_sql + " WHERE c.centre=? ORDER BY v.date DESC, c.code"
            cur.execute(sql, (filter_centre,))
        else:
            sql = base_sql + " ORDER BY v.date DESC, c.code"
            cur.execute(sql)
        rows = cur.fetchall()
        conn.close()

        for row in rows:
            bl = int(row[8] or 0)
            ec = int(row[10] or 0)
            just = row[11] or ""
            tol = calc_tolerance(bl)
            if abs(ec) <= tol:
                tag = "ok"
            elif just and just != JUSTIF_AUTO:
                tag = "justifie"
            else:
                tag = "probleme"
            # appliquer filtre
            if filter_ecart:
                if filter_ecart == "Tolérance" and tag != "ok":
                    continue
                if filter_ecart == "Justifié" and tag != "justifie":
                    continue
                if filter_ecart == "Problème" and tag != "probleme":
                    continue
            self.tree_ventes.insert("", "end", iid=row[0], values=row, tags=(tag,))

    def supprimer_vente(self):
        if not self.session["is_admin"]:
            messagebox.showerror("Accès refusé", "Seul l'administrateur peut supprimer des ventes.")
            return
        sel = self.tree_ventes.selection()
        if not sel:
            messagebox.showwarning("Info","Sélectionner une vente")
            return
        vid = int(sel[0])
        if not messagebox.askyesno("Confirmer","Supprimer la vente sélectionnée ?"):
            return
        conn = db_connect()
        cur = conn.cursor()
        cur.execute("DELETE FROM ventes WHERE id= ?", (vid,))
        conn.commit()
        conn.close()
        self.refresh_ventes(self.combo_filter_centre.get() or None)

    def modifier_vente(self):
        if not self.session["is_admin"]:
            messagebox.showerror("Accès refusé", "Seul l'administrateur peut modifier des ventes.")
            return
        sel = self.tree_ventes.selection()
        if not sel:
            messagebox.showwarning("Info","Sélectionner une vente")
            return
        vid = int(sel[0])
        conn = db_connect()
        cur = conn.cursor()
        cur.execute(
            """
            SELECT date, camion_id, index1, index2, bl, conso, ecart, justification, prev1, prev2
            FROM ventes WHERE id=?
        """,
            (vid,),
        )
        r = cur.fetchone()
        conn.close()
        if not r:
            messagebox.showerror("Erreur","Vente introuvable")
            return
        date_v, camion_id, index1, index2, bl, conso, ecart, just_old, prev1, prev2 = r
        win = tk.Toplevel(self.root)
        win.title("Modifier vente")
        win.grab_set()

        ttk.Label(win, text=f"J-1 Idx1: {prev1} | J-1 Idx2: {prev2}").grid(row=0,column=0,columnspan=2, pady=6)
        ttk.Label(win, text="BL").grid(row=1,column=0)
        ebl = tk.Entry(win)
        ebl.grid(row=1,column=1)
        ebl.insert(0, str(bl or 0))
        ttk.Label(win, text="Justification").grid(row=2,column=0)
        ej = ttk.Combobox(win, values=JUSTIFS, state="readonly")
        ej.grid(row=2,column=1)
        ej.set(just_old or "")

        def save():
            try:
                new_bl = int(ebl.get() or 0)
            except Exception:
                messagebox.showerror("Erreur","BL doit être numérique")
                return
            new_just = ej.get().strip() or None
            # Recalcule écart sur base conso existante (conso = (idx - prev) déjà enregistrée)
            new_ecart = conso - new_bl
            tol = calc_tolerance(new_bl)
            if abs(new_ecart) <= tol:
                new_just = JUSTIF_AUTO
            elif not new_just:
                messagebox.showerror("Justification requise", f"Écart = {new_ecart} L (Tol ±{tol:.1f}). Saisir une justification.")
                return
            conn = db_connect()
            cur = conn.cursor()
            cur.execute("UPDATE ventes SET bl=?, ecart=?, justification=? WHERE id= ?",
                        (new_bl, new_ecart, new_just, vid))
            conn.commit()
            conn.close()
            win.destroy()
            self.refresh_ventes(self.combo_filter_centre.get() or None)
            messagebox.showinfo("OK","Vente modifiée")

        ttk.Button(win, text="Enregistrer", command=save).grid(row=3,column=0,columnspan=2)

    # ------------- Exports & reports -------------
    def export_csv_rows(self, rows, path):
        with open(path, "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            w.writerow(["Date","Camion","Centre","Idx1","Idx2","BL","Conso","Ecart","Justification"])
            for r in rows:
                w.writerow(r)

    def generate_pdf(self, path, title, headers, rows, totals_by_centre=None, global_totals=None, landscape_mode=False):
        doc = SimpleDocTemplate(path, pagesize=landscape(A4) if landscape_mode else A4)
        styles = getSampleStyleSheet()
        elems = [Paragraph(title, styles["Title"]), Spacer(1,12)]
        data = [headers] + [list(r) for r in rows]
        table = Table(data, repeatRows=1)
        table.setStyle(TableStyle([
            ("BACKGROUND",(0,0),(-1,0),colors.lightgrey),
            ("GRID",(0,0),(-1,-1),0.5,colors.black),
            ("ALIGN",(0,0),(-1,-1),"CENTER")
        ]))
        elems.append(table)
        elems.append(Spacer(1,12))
        if totals_by_centre:
            elems.append(Paragraph("Totaux par centre", styles["Heading3"]))
            elems.append(Spacer(1,6))
            tb = [[k, v["conso"], v["bl"], v["ecart"]] for k,v in totals_by_centre.items()]
            tbl = Table([["Centre","Conso","BL","Ecart"]] + tb)
            tbl.setStyle(TableStyle([("GRID",(0,0),(-1,-1),0.5,colors.black)]))
            elems.append(tbl)
            elems.append(Spacer(1,12))
        if global_totals:
            elems.append(Paragraph(
                f"Total global - Conso: {global_totals['conso']}  BL: {global_totals['bl']}  Ecart: {global_totals['ecart']}",
                styles["Normal"],
            ))

        # Totaux par jour et centre
        if rows:
            totals_by_day = self.compute_totals_by_day(rows)
            elems.append(Paragraph("Totaux par jour et centre", styles["Heading3"]))
            elems.append(Spacer(1,6))
            tb = [[d, c, v["conso"], v["bl"], v["ecart"]] for (d,c),v in totals_by_day.items()]
            tbl = Table([["Jour","Centre","Conso","BL","Ecart"]] + tb)
            tbl.setStyle(TableStyle([("GRID",(0,0),(-1,-1),0.5,colors.black)]))
            elems.append(tbl)
            elems.append(Spacer(1,12))

        # Totaux par mois et centre
        if rows:
            totals_by_month = self.compute_totals_by_month(rows)
            elems.append(Paragraph("Totaux par mois et centre", styles["Heading3"]))
            elems.append(Spacer(1,6))
            tb = [[m, c, v["conso"], v["bl"], v["ecart"]] for (m,c),v in totals_by_month.items()]
            tbl = Table([["Mois","Centre","Conso","BL","Ecart"]] + tb)
            tbl.setStyle(TableStyle([("GRID",(0,0),(-1,-1),0.5,colors.black)]))
            elems.append(tbl)
            elems.append(Spacer(1,12))

        # Totaux par année et centre
        if rows:
            totals_by_year = self.compute_totals_by_year(rows)
            elems.append(Paragraph("Totaux par année et centre", styles["Heading3"]))
            elems.append(Spacer(1,6))
            tb = [[a, c, v["conso"], v["bl"], v["ecart"]] for (a,c),v in totals_by_year.items()]
            tbl = Table([["Année","Centre","Conso","BL","Ecart"]] + tb)
            tbl.setStyle(TableStyle([("GRID",(0,0),(-1,-1),0.5,colors.black)]))
            elems.append(tbl)
            elems.append(Spacer(1,12))

        # build document (toujours)
        doc.build(elems)

    def rows_for_date(self, d):
        conn = db_connect()
        cur = conn.cursor()
        cur.execute('''SELECT v.date, c.code, c.centre, v.index1, v.index2, v.bl, v.conso, v.ecart, v.justification
                       FROM ventes v JOIN camions c ON v.camion_id=c.id
                       WHERE v.date=? ORDER BY c.code''', (d,))
        r = cur.fetchall()
        conn.close()
        return r

    def rows_for_month(self, y,m):
        start = f"{y}-{m:02d}-01"
        last = calendar.monthrange(y, m)[1]
        end = f"{y}-{m:02d}-{last}"
        conn = db_connect()
        cur = conn.cursor()
        cur.execute('''SELECT v.date, c.code, c.centre, v.index1, v.index2, v.bl, v.conso, v.ecart, v.justification
                       FROM ventes v JOIN camions c ON v.camion_id=c.id
                       WHERE v.date BETWEEN ? AND ?
                       ORDER BY v.date, c.code''', (start,end))
        r = cur.fetchall()
        conn.close()
        return r

    def rows_for_year(self, y):
        start = f"{y}-01-01"
        end = f"{y}-12-31"
        conn = db_connect()
        cur = conn.cursor()
        cur.execute('''SELECT v.date, c.code, c.centre, v.index1, v.index2, v.bl, v.conso, v.ecart, v.justification
                       FROM ventes v JOIN camions c ON v.camion_id=c.id
                       WHERE v.date BETWEEN ? AND ?
                       ORDER BY v.date, c.code''', (start,end))
        r = cur.fetchall()
        conn.close()
        return r

    def compute_totals(self, rows):
        totals_by_centre = {}
        global_tot = {"conso":0,"bl":0,"ecart":0}
        for r in rows:
            centre = r[2]
            conso = int(r[6] or 0)
            bl = int(r[5] or 0)
            ec = int(r[7] or 0)
            if centre not in totals_by_centre:
                totals_by_centre[centre] = {"conso":0,"bl":0,"ecart":0}
            totals_by_centre[centre]["conso"] += conso
            totals_by_centre[centre]["bl"] += bl
            totals_by_centre[centre]["ecart"] += ec
            global_tot["conso"] += conso
            global_tot["bl"] += bl
            global_tot["ecart"] += ec
        return totals_by_centre, global_tot

    def compute_totals_by_day(self, rows):
        totals = {}
        for r in rows:
            d = r[0]   # date
            centre = r[2]
            conso = int(r[6] or 0)
            bl = int(r[5] or 0)
            ec = int(r[7] or 0)
            key = (d, centre)
            if key not in totals:
                totals[key] = {"conso":0,"bl":0,"ecart":0}
            totals[key]["conso"] += conso
            totals[key]["bl"] += bl
            totals[key]["ecart"] += ec
        return totals

    def compute_totals_by_month(self, rows):
        totals = {}
        for r in rows:
            mois = r[0][:7]   # YYYY-MM
            centre = r[2]
            conso = int(r[6] or 0)
            bl = int(r[5] or 0)
            ec = int(r[7] or 0)
            key = (mois, centre)
            if key not in totals:
                totals[key] = {"conso":0,"bl":0,"ecart":0}
            totals[key]["conso"] += conso
            totals[key]["bl"] += bl
            totals[key]["ecart"] += ec
        return totals

    def compute_totals_by_year(self, rows):
        totals = {}
        for r in rows:
            annee = r[0][:4]  # YYYY
            centre = r[2]
            conso = int(r[6] or 0)
            bl = int(r[5] or 0)
            ec = int(r[7] or 0)
            key = (annee, centre)
            if key not in totals:
                totals[key] = {"conso":0,"bl":0,"ecart":0}
            totals[key]["conso"] += conso
            totals[key]["bl"] += bl
            totals[key]["ecart"] += ec
        return totals

    def do_export_date(self):
        d = self.entry_export_date.get().strip()
        if not d:
            messagebox.showerror("Erreur","Saisir la date (YYYY-MM-DD)")
            return
        rows = self.rows_for_date(d)
        if not rows:
            messagebox.showinfo("Vide","Aucune donnée pour cette date")
            return
        path = filedialog.asksaveasfilename(defaultextension=".pdf", initialfile=f"report_{d}.pdf")
        if not path:
            return
        totals_by_centre, global_tot = self.compute_totals(rows)
        self.generate_pdf(path, f"Report du {d}",
                          ["Date","Camion","Centre","Idx1","Idx2","BL","Conso","Ecart","Justif"],
                          rows, totals_by_centre, global_tot)
        csv_path = os.path.splitext(path)[0] + ".csv"
        self.export_csv_rows(rows, csv_path)
        messagebox.showinfo("OK", f"Exporté PDF et CSV:\n{path}\n{csv_path}")

    def do_export_month(self):
        try:
            y = int(self.spin_year.get())
            m = int(self.spin_month.get())
        except Exception:
            messagebox.showerror("Erreur","Mois/Année invalides")
            return
        rows = self.rows_for_month(y, m)
        if not rows:
            messagebox.showinfo("Vide","Aucune donnée pour ce mois")
            return
        path = filedialog.asksaveasfilename(defaultextension=".pdf", initialfile=f"report_{y}-{m:02d}.pdf")
        if not path:
            return
        totals_by_centre, global_tot = self.compute_totals(rows)
        self.generate_pdf(
            path,
            f"Report {calendar.month_name[m]} {y}",
            ["Date","Camion","Centre","Idx1","Idx2","BL","Conso","Ecart","Justif"],
            rows,
            totals_by_centre,
            global_tot,
            landscape_mode=True,
        )
        csv_path = os.path.splitext(path)[0] + ".csv"
        self.export_csv_rows(rows, csv_path)
        messagebox.showinfo("OK", f"Exporté PDF et CSV:\n{path}\n{csv_path}")

    def do_export_year(self, y):
        rows = self.rows_for_year(y)
        if not rows:
            messagebox.showinfo("Vide","Aucune donnée pour cette année")
            return
        path = filedialog.asksaveasfilename(defaultextension=".pdf", initialfile=f"report_{y}.pdf")
        if not path:
            return
        totals_by_centre, global_tot = self.compute_totals(rows)
        self.generate_pdf(
            path,
            f"Report Année {y}",
            ["Date","Camion","Centre","Idx1","Idx2","BL","Conso","Ecart","Justif"],
            rows,
            totals_by_centre,
            global_tot,
            landscape_mode=True,
        )
        csv_path = os.path.splitext(path)[0] + ".csv"
        self.export_csv_rows(rows, csv_path)
        messagebox.showinfo("OK", f"Exporté PDF et CSV:\n{path}\n{csv_path}")

    def show_histogram_period(self, rows, title='Histogramme'):
        if not rows:
            messagebox.showinfo("Info","Aucune donnée")
            return
        agg = {}
        for r in rows:
            d = r[0]
            agg[d] = agg.get(d, 0) + int(r[6] or 0)
        x = sorted(agg.keys())
        y = [agg[k] for k in x]
        fig = plt.figure()
        plt.bar(x, y)
        plt.title(title)
        plt.xlabel("Date")
        plt.ylabel("Conso")
        plt.xticks(rotation=45)
        plt.tight_layout()
        self.save_or_show(plt.gcf(), "graphique")

    # ---------------- Ventes par centre & histogramme ----------------
    def ventes_par_centre(self):
        """Retourne une liste de tuples (centre, total_conso)."""
        conn = db_connect()
        cur = conn.cursor()
        cur.execute(
            """
            SELECT c.centre, COALESCE(SUM(v.conso),0) as total_conso
            FROM ventes v
            JOIN camions c ON v.camion_id = c.id
            GROUP BY c.centre
            ORDER BY c.centre
        """
        )
        rows = cur.fetchall()
        conn.close()
        return rows

    def show_sales_histogram(self):
        rows = self.ventes_par_centre()
        if not rows:
            messagebox.showinfo("Info", "Aucune donnée de vente trouvée.")
            return
        centres = [r[0] for r in rows]
        ventes = [r[1] for r in rows]

        fig = plt.figure(figsize=(8,5))
        plt.bar(centres, ventes)
        plt.title("Ventes totales par centre")
        plt.xlabel("Centre")
        plt.ylabel("Litres vendus (conso)")
        plt.tight_layout()
        self.save_or_show(plt.gcf(), "graphique")

    
    # ------------- Tab Tableau de bord -------------
    def build_tab_dashboard(self, parent):
        frame = ttk.Frame(parent, padding=8)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text="Tableau de bord - Ventes et consommation", font=("Arial", 14, "bold")).pack(pady=10)

        ttk.Button(frame, text="Ventes par centre", command=self.show_sales_histogram).pack(pady=5)
        ttk.Button(frame, text="Consommation par jour", command=self.show_daily_sales).pack(pady=5)
        ttk.Button(frame, text="Consommation par mois", command=self.show_monthly_sales).pack(pady=5)
        ttk.Button(frame, text="Consommation par année", command=self.show_yearly_sales).pack(pady=5)

    # ------------- Tab Calcul RJVC-BL (Style Excel) -------------
    def build_tab_rjvc(self, parent):
        # Frame principal avec style Excel
        main_frame = ttk.Frame(parent)
        main_frame.pack(fill="both", expand=True)

        # En-tête style Excel
        header_frame = ttk.Frame(main_frame, style="Header.TFrame")
        header_frame.pack(fill="x", pady=(0, 5))

        # Titre principal
        title_label = ttk.Label(header_frame, text="RECAP RJVC-BL", font=("Arial", 16, "bold"))
        title_label.pack(pady=10)

        # Informations de la journée
        date_frame = ttk.Frame(header_frame)
        date_frame.pack(pady=5)

        ttk.Label(date_frame, text="La Journée", font=("Arial", 12, "bold")).pack(side="left")
        self.entry_journee = tk.Entry(date_frame, width=15, font=("Arial", 12))
        self.entry_journee.pack(side="left", padx=10)
        self.entry_journee.insert(0, datetime.date.today().strftime("%d/%m/%Y"))

        # Centre et aéroport
        centre_frame = ttk.Frame(header_frame)
        centre_frame.pack(pady=5)

        ttk.Label(centre_frame, text="CENTRE AVIATION", font=("Arial", 12, "bold")).pack(side="left")
        self.combo_centre_excel = ttk.Combobox(centre_frame, values=["A22", "A23", "A24", "A25"], 
                                             state="readonly", width=8, font=("Arial", 12))
        self.combo_centre_excel.pack(side="left", padx=10)
        self.combo_centre_excel.set("A23")

        ttk.Label(centre_frame, text="AEROPORT HOUARI BOUMEDIENNE", font=("Arial", 12, "bold")).pack(side="left", padx=20)

        # Frame principal avec deux sections (comme dans Excel)
        content_frame = ttk.Frame(main_frame)
        content_frame.pack(fill="both", expand=True, padx=10, pady=10)

        # Section gauche - Saisie des ventes (style Excel)
        left_frame = ttk.LabelFrame(content_frame, text="Saisie des Ventes", padding=10)
        left_frame.pack(side="left", fill="both", expand=True, padx=(0, 5))

        # En-têtes des colonnes
        headers_frame = ttk.Frame(left_frame)
        headers_frame.pack(fill="x", pady=(0, 5))

        ttk.Label(headers_frame, text="Camion", font=("Arial", 10, "bold"), width=12).grid(row=0, column=0, padx=2, pady=2)
        ttk.Label(headers_frame, text="Quantité", font=("Arial", 10, "bold"), width=12).grid(row=0, column=1, padx=2, pady=2)
        ttk.Label(headers_frame, text="BLF", font=("Arial", 10, "bold"), width=12).grid(row=0, column=2, padx=2, pady=2)
        ttk.Label(headers_frame, text="Écart", font=("Arial", 10, "bold"), width=12).grid(row=0, column=3, padx=2, pady=2)

        # Frame pour la saisie des données (style Excel)
        self.data_frame = ttk.Frame(left_frame)
        self.data_frame.pack(fill="both", expand=True)

        # Créer 15 lignes de saisie (comme dans Excel)
        self.vente_entries = []
        for i in range(15):
            row_entries = []
            for j in range(4):
                if j == 0:  # Colonne Camion
                    entry = ttk.Combobox(self.data_frame, width=12, state="readonly")
                    entry.grid(row=i, column=j, padx=2, pady=1, sticky="ew")
                else:  # Colonnes Quantité, BLF, Écart
                    entry = tk.Entry(self.data_frame, width=12, justify="center")
                    entry.grid(row=i, column=j, padx=2, pady=1, sticky="ew")
                    if j == 3:  # Colonne Écart (lecture seule)
                        entry.config(state="readonly", bg="#f0f0f0")
                row_entries.append(entry)
            self.vente_entries.append(row_entries)

        # Configurer les colonnes pour qu'elles s'étendent
        for i in range(4):
            self.data_frame.columnconfigure(i, weight=1)

        # Lignes de totaux
        totals_frame = ttk.Frame(left_frame)
        totals_frame.pack(fill="x", pady=5)

        ttk.Label(totals_frame, text="TOTAL", font=("Arial", 10, "bold")).grid(row=0, column=0, padx=2, pady=2)
        self.var_total_quantite = tk.StringVar(value="0")
        ttk.Label(totals_frame, textvariable=self.var_total_quantite, font=("Arial", 10, "bold")).grid(row=0, column=1, padx=2, pady=2)
        self.var_total_blf = tk.StringVar(value="0")
        ttk.Label(totals_frame, textvariable=self.var_total_blf, font=("Arial", 10, "bold")).grid(row=0, column=2, padx=2, pady=2)
        self.var_total_ecart = tk.StringVar(value="0")
        ttk.Label(totals_frame, textvariable=self.var_total_ecart, font=("Arial", 10, "bold")).grid(row=0, column=3, padx=2, pady=2)

        # Section droite - Calculs et import
        right_frame = ttk.LabelFrame(content_frame, text="Calculs et Import", padding=10)
        right_frame.pack(side="right", fill="both", expand=True, padx=(5, 0))

        # Import automatique des BL par journée
        import_frame = ttk.LabelFrame(right_frame, text="Import BL Automatique", padding=10)
        import_frame.pack(fill="x", pady=(0, 10))

        ttk.Label(import_frame, text="Fichier BL CSV:").pack(anchor="w")
        file_frame = ttk.Frame(import_frame)
        file_frame.pack(fill="x", pady=5)

        self.entry_import_bl_file = tk.Entry(file_frame, width=40)
        self.entry_import_bl_file.pack(side="left", padx=(0, 5))
        ttk.Button(file_frame, text="Parcourir", command=self.browse_import_bl_file).pack(side="left", padx=2)
        ttk.Button(file_frame, text="Importer BL", command=self.importer_bl_automatique).pack(side="left", padx=2)

        # Bouton d'import automatique par journée
        ttk.Button(import_frame, text="Import Auto par Journée", 
                  command=self.import_auto_journee).pack(pady=5)

        # Calculs en temps réel
        calculs_frame = ttk.LabelFrame(right_frame, text="Calculs RJVC-BL", padding=10)
        calculs_frame.pack(fill="x", pady=(0, 10))

        # Grille de calculs
        calculs_grid = ttk.Frame(calculs_frame)
        calculs_grid.pack(fill="x")

        ttk.Label(calculs_grid, text="RJVC Total:", font=("Arial", 10, "bold")).grid(row=0, column=0, sticky="w", padx=5, pady=2)
        self.var_rjvc_total = tk.StringVar(value="0")
        ttk.Label(calculs_grid, textvariable=self.var_rjvc_total, font=("Arial", 10, "bold"), 
                 foreground="blue").grid(row=0, column=1, sticky="w", padx=5, pady=2)

        ttk.Label(calculs_grid, text="BL Total:", font=("Arial", 10, "bold")).grid(row=1, column=0, sticky="w", padx=5, pady=2)
        self.var_bl_total = tk.StringVar(value="0")
        ttk.Label(calculs_grid, textvariable=self.var_bl_total, font=("Arial", 10, "bold"), 
                 foreground="green").grid(row=1, column=1, sticky="w", padx=5, pady=2)

        ttk.Label(calculs_grid, text="Écart Total:", font=("Arial", 10, "bold")).grid(row=2, column=0, sticky="w", padx=5, pady=2)
        self.var_ecart_total = tk.StringVar(value="0")
        ttk.Label(calculs_grid, textvariable=self.var_ecart_total, font=("Arial", 10, "bold"), 
                 foreground="red").grid(row=2, column=1, sticky="w", padx=5, pady=2)

        ttk.Label(calculs_grid, text="Tolérance:", font=("Arial", 10, "bold")).grid(row=3, column=0, sticky="w", padx=5, pady=2)
        self.var_tolerance_total = tk.StringVar(value="±0.0")
        ttk.Label(calculs_grid, textvariable=self.var_tolerance_total, font=("Arial", 10, "bold")).grid(row=3, column=1, sticky="w", padx=5, pady=2)

        ttk.Label(calculs_grid, text="Statut:", font=("Arial", 10, "bold")).grid(row=4, column=0, sticky="w", padx=5, pady=2)
        self.var_statut_total = tk.StringVar(value="OK")
        ttk.Label(calculs_grid, textvariable=self.var_statut_total, font=("Arial", 10, "bold"), 
                 foreground="green").grid(row=4, column=1, sticky="w", padx=5, pady=2)

        # Boutons d'action
        actions_frame = ttk.Frame(right_frame)
        actions_frame.pack(fill="x", pady=10)

        ttk.Button(actions_frame, text="Calculer", command=self.calculer_excel_style).pack(side="left", padx=2)
        ttk.Button(actions_frame, text="Charger", command=self.charger_ventes_journee).pack(side="left", padx=2)
        ttk.Button(actions_frame, text="Sauvegarder", command=self.sauvegarder_ventes).pack(side="left", padx=2)
        ttk.Button(actions_frame, text="Importer Excel", command=self.importer_excel_rjvc).pack(side="left", padx=2)
        ttk.Button(actions_frame, text="Exporter PDF", command=self.export_rjvc_pdf).pack(side="left", padx=2)
        ttk.Button(actions_frame, text="Exporter Excel", command=self.export_excel).pack(side="left", padx=2)

        # Initialiser les données
        self.refresh_camions_excel()
        self.bind_entries_events()

    # ------------- Tab Recherche avancée -------------
    def build_tab_search(self, parent):
        frame = ttk.Frame(parent, padding=8)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text="Recherche avancée des ventes", font=("Arial", 14, "bold")).pack(pady=10)

        # Frame pour les critères de recherche
        search_frame = ttk.LabelFrame(frame, text="Critères de recherche", padding=10)
        search_frame.pack(fill="x", pady=5)

        # Filtres
        ttk.Label(search_frame, text="Camion:").grid(row=0, column=0, sticky="w", padx=5)
        self.combo_search_camion = ttk.Combobox(search_frame, state="readonly", width=20)
        self.combo_search_camion.grid(row=0, column=1, padx=5)

        ttk.Label(search_frame, text="Centre:").grid(row=0, column=2, sticky="w", padx=5)
        self.combo_search_centre = ttk.Combobox(search_frame, values=["", "A22", "A23", "A24", "A25"], state="readonly", width=10)
        self.combo_search_centre.grid(row=0, column=3, padx=5)

        ttk.Label(search_frame, text="Date début:").grid(row=1, column=0, sticky="w", padx=5)
        self.entry_search_date_debut = tk.Entry(search_frame, width=15)
        self.entry_search_date_debut.grid(row=1, column=1, padx=5)

        ttk.Label(search_frame, text="Date fin:").grid(row=1, column=2, sticky="w", padx=5)
        self.entry_search_date_fin = tk.Entry(search_frame, width=15)
        self.entry_search_date_fin.grid(row=1, column=3, padx=5)

        ttk.Button(search_frame, text="Rechercher", command=self.rechercher_ventes).grid(row=1, column=4, padx=10)
        ttk.Button(search_frame, text="Réinitialiser", command=self.reset_search).grid(row=1, column=5, padx=5)

        # Frame pour les résultats de recherche
        results_search_frame = ttk.LabelFrame(frame, text="Résultats de recherche", padding=10)
        results_search_frame.pack(fill="both", expand=True, pady=5)

        # Tableau des résultats de recherche
        cols_search = ("ID", "Date", "Camion", "Centre", "Idx1", "Idx2", "BL", "Conso", "Écart", "Justification")
        self.tree_search = ttk.Treeview(results_search_frame, columns=cols_search, show="headings", height=15)
        for col in cols_search:
            self.tree_search.heading(col, text=col)
            self.tree_search.column(col, width=100, anchor="center")

        # Scrollbars pour le tableau de recherche
        vsb_search = ttk.Scrollbar(results_search_frame, orient="vertical", command=self.tree_search.yview)
        hsb_search = ttk.Scrollbar(results_search_frame, orient="horizontal", command=self.tree_search.xview)
        self.tree_search.configure(yscrollcommand=vsb_search.set, xscrollcommand=hsb_search.set)

        self.tree_search.grid(row=0, column=0, sticky="nsew")
        vsb_search.grid(row=0, column=1, sticky="ns")
        hsb_search.grid(row=1, column=0, sticky="ew")
        results_search_frame.rowconfigure(0, weight=1)
        results_search_frame.columnconfigure(0, weight=1)

        # Tags de couleur pour les écarts
        self.tree_search.tag_configure("ok", background="#d4f7d4")
        self.tree_search.tag_configure("justifie", background="#ffe5b4")
        self.tree_search.tag_configure("probleme", background="#f7d4d4")

        # Remplir la liste des camions
        self.refresh_search_camions()

    # ------------- Dashboard helpers -------------
    def ventes_par_jour(self):
        conn = db_connect()
        cur = conn.cursor()
        cur.execute("SELECT date, SUM(conso) FROM ventes GROUP BY date ORDER BY date")
        rows = cur.fetchall()
        conn.close()
        return rows

    def ventes_par_mois(self):
        conn = db_connect()
        cur = conn.cursor()
        cur.execute("SELECT substr(date,1,7) as mois, SUM(conso) FROM ventes GROUP BY mois ORDER BY mois")
        rows = cur.fetchall()
        conn.close()
        return rows

    def ventes_par_annee(self):
        conn = db_connect()
        cur = conn.cursor()
        cur.execute("SELECT substr(date,1,4) as annee, SUM(conso) FROM ventes GROUP BY annee ORDER BY annee")
        rows = cur.fetchall()
        conn.close()
        return rows

    def save_or_show(self, fig, default_name):
        choice = messagebox.askyesno(
            "Graphique",
            "Souhaitez-vous enregistrer ce graphique en image (PNG) ?\n\n"
            "Oui = Sauvegarder dans un fichier\n"
            "Non = Afficher uniquement à l'écran"
        )

        if choice:
            path = filedialog.asksaveasfilename(defaultextension=".png", initialfile=default_name + ".png", filetypes=[("PNG Image","*.png")])
            if path:
                fig.savefig(path)
                messagebox.showinfo("OK", f"Graphique sauvegardé : {path}")
        else:
            try:
                fig.show()
            except Exception:
                # fallback si fig.show() non supporté dans certains environnements
                plt.show()

    # ------------- Dashboard charts -------------
    def show_daily_sales(self):
        rows = self.ventes_par_jour()
        if not rows:
            messagebox.showinfo("Info", "Aucune donnée")
            return
        jours = [r[0] for r in rows]
        conso = [r[1] for r in rows]
        fig = plt.figure(figsize=(10,5))
        plt.plot(jours, conso, marker="o")
        plt.title("Consommation par jour")
        plt.xlabel("Jour")
        plt.ylabel("Litres consommés")
        plt.xticks(rotation=45)
        plt.tight_layout()
        self.save_or_show(plt.gcf(), "graphique")

    def show_monthly_sales(self):
        rows = self.ventes_par_mois()
        if not rows:
            messagebox.showinfo("Info", "Aucune donnée")
            return
        mois = [r[0] for r in rows]
        conso = [r[1] for r in rows]
        fig = plt.figure(figsize=(8,5))
        plt.plot(mois, conso, marker="o")
        plt.title("Consommation par mois")
        plt.xlabel("Mois")
        plt.ylabel("Litres consommés")
        plt.xticks(rotation=45)
        plt.tight_layout()
        self.save_or_show(plt.gcf(), "graphique")

    def show_yearly_sales(self):
        rows = self.ventes_par_annee()
        if not rows:
            messagebox.showinfo("Info", "Aucune donnée")
            return
        annee = [r[0] for r in rows]
        conso = [r[1] for r in rows]
        fig = plt.figure(figsize=(6,4))
        plt.bar(annee, conso)
        plt.title("Consommation par année")
        plt.xlabel("Année")
        plt.ylabel("Litres consommés")
        plt.tight_layout()
        self.save_or_show(plt.gcf(), "graphique")

    # ------------- Méthodes pour l'interface Excel RJVC-BL -------------
    def refresh_camions_excel(self):
        """Remplit les listes de camions pour l'interface Excel"""
        items = [c[1] for c in get_camions()]
        for row in self.vente_entries:
            if isinstance(row[0], ttk.Combobox):
                row[0]['values'] = [""] + items

    def bind_entries_events(self):
        """Lie les événements aux champs de saisie pour le calcul automatique"""
        for i, row in enumerate(self.vente_entries):
            for j, entry in enumerate(row):
                if j in [1, 2]:  # Colonnes Quantité et BLF
                    entry.bind('<KeyRelease>', lambda e, row=i: self.calculer_ligne_excel(row))
                    entry.bind('<FocusOut>', lambda e, row=i: self.calculer_ligne_excel(row))

    def calculer_ligne_excel(self, row_index):
        """Calcule l'écart pour une ligne spécifique"""
        try:
            quantite = float(self.vente_entries[row_index][1].get() or 0)
            blf = float(self.vente_entries[row_index][2].get() or 0)
            ecart = quantite - blf

            # Mettre à jour la colonne écart
            self.vente_entries[row_index][3].config(state="normal")
            self.vente_entries[row_index][3].delete(0, tk.END)
            self.vente_entries[row_index][3].insert(0, str(int(ecart)))
            self.vente_entries[row_index][3].config(state="readonly")

            # Recalculer les totaux
            self.calculer_totaux_excel()

        except ValueError:
            pass  # Ignorer les valeurs non numériques

    def calculer_totaux_excel(self):
        """Calcule les totaux pour l'interface Excel"""
        total_quantite = 0
        total_blf = 0
        total_ecart = 0

        for row in self.vente_entries:
            try:
                quantite = float(row[1].get() or 0)
                blf = float(row[2].get() or 0)
                ecart = float(row[3].get() or 0)

                total_quantite += quantite
                total_blf += blf
                total_ecart += ecart
            except ValueError:
                pass

        # Mettre à jour les variables d'affichage
        self.var_total_quantite.set(str(int(total_quantite)))
        self.var_total_blf.set(str(int(total_blf)))
        self.var_total_ecart.set(str(int(total_ecart)))

        # Mettre à jour les calculs RJVC-BL
        self.var_rjvc_total.set(str(int(total_quantite)))
        self.var_bl_total.set(str(int(total_blf)))
        self.var_ecart_total.set(str(int(total_ecart)))

        # Calculer la tolérance et le statut
        tol = calc_tolerance(total_blf)
        self.var_tolerance_total.set(f"±{tol:.1f}")

        if abs(total_ecart) <= tol:
            self.var_statut_total.set("OK")
        else:
            self.var_statut_total.set("PROBLÈME")

    def calculer_excel_style(self):
        """Calcule tous les écarts et totaux"""
        for i in range(len(self.vente_entries)):
            self.calculer_ligne_excel(i)
        messagebox.showinfo("Calcul terminé", "Tous les calculs ont été effectués")

    
    def sauvegarder_ventes(self):
        """Sauvegarde toutes les ventes de la journée dans la base de données avec validation améliorée"""
        try:
            if not self.session["is_admin"]:
                messagebox.showerror("Accès refusé", "Seul l'administrateur peut sauvegarder des ventes.")
                return

            # Récupérer la date de la journée
            date_str = self.entry_journee.get().strip()
            if not date_str:
                messagebox.showerror("Erreur", "Veuillez saisir une date")
                return

            try:
                date_obj = datetime.datetime.strptime(date_str, "%d/%m/%Y").date()
                date_iso = date_obj.isoformat()
            except ValueError:
                messagebox.showerror("Erreur", "Format de date invalide. Utilisez JJ/MM/AAAA")
                return

            centre = self.combo_centre_excel.get()
            if not centre:
                messagebox.showerror("Erreur", "Veuillez sélectionner un centre")
                return

            conn = db_connect()
            cur = conn.cursor()
            saved_count = 0
            errors = []

            try:
                # Supprimer d'abord toutes les ventes existantes pour cette date et ce centre
                cur.execute(
                    """
                    DELETE FROM ventes 
                    WHERE date = ? AND camion_id IN (
                        SELECT id FROM camions WHERE centre = ?
                    )
                """,
                    (date_iso, centre),
                )
                deleted_count = cur.rowcount

                # Insérer toutes les nouvelles ventes
                for row in self.vente_entries:
                    camion_code = row[0].get().strip()
                    if not camion_code:
                        continue

                    try:
                        quantite = float(row[1].get() or 0)
                        blf = float(row[2].get() or 0)
                        ecart = float(row[3].get() or 0)
                    except ValueError:
                        errors.append(f"Valeurs numériques invalides pour {camion_code}")
                        continue

                    # Trouver le camion
                    camion_info = camion_by_code(camion_code)
                    if not camion_info:
                        errors.append(f"Camion non trouvé: {camion_code}")
                        continue

                    camion_id, compteurs, camion_type, camion_centre = camion_info

                    # Vérifier que le camion appartient au centre sélectionné
                    if camion_centre != centre:
                        errors.append(f"Camion {camion_code} n'appartient pas au centre {centre}")
                        continue

                    # Créer nouvelle vente
                    cur.execute(
                        """
                        INSERT INTO ventes(date, camion_id, index1, index2, bl, conso, ecart, justification, prev1, prev2)
                        VALUES(?,?,?,?,?,?,?,?,?,?)
                    """,
                        (date_iso, camion_id, quantite, 0, blf, quantite, ecart, 
                          JUSTIF_AUTO if abs(ecart) <= calc_tolerance(blf) else None, 0, 0),
                    )

                    saved_count += 1

                conn.commit()

                # Message de confirmation détaillé
                message = f"Sauvegarde terminée pour le {date_str} (Centre: {centre})\n"
                message += f"• {deleted_count} anciennes ventes supprimées\n"
                message += f"• {saved_count} nouvelles ventes créées\n"
                message += f"• Total: {saved_count} ventes sauvegardées"

                if errors:
                    message += f"\n\n⚠️  {len(errors)} erreurs rencontrées:"
                    for error in errors[:3]:  # Afficher seulement les 3 premières erreurs
                        message += f"\n• {error}"
                    if len(errors) > 3:
                        message += f"\n• ... et {len(errors) - 3} autres erreurs"

                messagebox.showinfo("Succès", message)

            except Exception as e:
                conn.rollback()
                messagebox.showerror("Erreur", f"Erreur lors de la sauvegarde: {str(e)}")
            finally:
                conn.close()

        except Exception as e:
            messagebox.showerror("Erreur", f"Erreur fatale lors de la sauvegarde: {str(e)}")


    def browse_import_bl_file(self):
        """Ouvre un dialogue pour sélectionner un fichier BL CSV"""
        filename = filedialog.askopenfilename(
            title="Sélectionner un fichier BL CSV",
            filetypes=[("Fichiers CSV", "*.csv"), ("Tous les fichiers", "*.*")]
        )
        if filename:
            self.entry_import_bl_file.delete(0, tk.END)
            self.entry_import_bl_file.insert(0, filename)

    def importer_bl_automatique(self):
        """Importe les BL depuis un fichier CSV"""
        filename = self.entry_import_bl_file.get().strip()
        if not filename:
            messagebox.showerror("Erreur", "Veuillez sélectionner un fichier BL CSV")
            return

        try:
            with open(filename, 'r', encoding='utf-8') as file:
                reader = csv.reader(file)
                headers = next(reader)

                # Vérifier les colonnes
                required_columns = ['date', 'camion', 'bl']
                if not all(col in [h.lower() for h in headers] for col in required_columns):
                    messagebox.showerror("Erreur", f"Le fichier doit contenir les colonnes: {', '.join(required_columns)}")
                    return

                # Vider les champs existants
                for row in self.vente_entries:
                    for entry in row[1:]:
                        entry.delete(0, tk.END)

                # Remplir les champs avec les données du fichier
                row_index = 0
                for row_data in reader:
                    if row_index >= len(self.vente_entries):
                        break

                    try:
                        data = dict(zip([h.lower() for h in headers], row_data))
                        camion_code = data['camion'].strip()
                        bl = float(data['bl'] or 0)

                        # Trouver le camion dans la liste
                        camion_info = camion_by_code(camion_code)
                        if camion_info:
                            # Remplir les champs
                            self.vente_entries[row_index][0].set(camion_code)
                            self.vente_entries[row_index][2].insert(0, str(int(bl)))

                            # Calculer l'écart
                            self.calculer_ligne_excel(row_index)
                            row_index += 1

                    except (ValueError, KeyError):
                        continue

                messagebox.showinfo("Succès", f"Import terminé. {row_index} lignes importées.")

        except Exception as e:
            messagebox.showerror("Erreur", f"Erreur lors de l'import: {str(e)}")

    
    
    def importer_excel_rjvc(self):
        """Importe les ventes de camions de puits depuis un fichier Excel RJVC-BL avec validation améliorée"""
        try:
            filename = filedialog.askopenfilename(
                title="Sélectionner un fichier Excel RJVC-BL",
                filetypes=[
                    ("Fichiers Excel", "*.xlsx *.xls"),
                    ("Tous les fichiers", "*.*")
                ]
            )

            if not filename:
                return

            # Vérifier que pandas est disponible
            try:
                import pandas as pd  # noqa: F401
            except ImportError:
                messagebox.showerror("Erreur", "Pandas n'est pas installé. Installation en cours...")
                try:
                    subprocess.run([sys.executable, "-m", "pip", "install", "pandas", "openpyxl"], check=True)
                    import pandas as pd  # type: ignore  # noqa: F401
                except Exception as e:
                    messagebox.showerror("Erreur", f"Impossible d'installer pandas: {e}")
                    return

            # Lire le fichier Excel avec gestion d'erreurs
            try:
                df = pd.read_excel(filename, sheet_name=0, engine='openpyxl')
            except Exception:
                # Essayer avec un autre moteur si openpyxl échoue
                try:
                    df = pd.read_excel(filename, sheet_name=0, engine='xlrd')
                except Exception as e2:
                    messagebox.showerror("Erreur", f"Impossible de lire le fichier Excel: {e2}")
                    return

            # Nettoyer les données
            df = nettoyer_donnees_excel(df)

            # Vérifier que le fichier n'est pas vide
            if df.empty:
                messagebox.showerror("Erreur", "Le fichier Excel est vide")
                return

            # Vérifier que le fichier contient les colonnes nécessaires
            required_columns = ['camion', 'quantite', 'blf']
            available_columns = [str(col).lower().strip() for col in df.columns]

            # Chercher les colonnes correspondantes (insensible à la casse et aux espaces)
            column_mapping = {}
            missing_columns = []

            for req_col in required_columns:
                found = False
                for avail_col in available_columns:
                    if req_col in avail_col or avail_col in req_col:
                        # Trouver le nom original de la colonne
                        original_col = df.columns[available_columns.index(avail_col)]
                        column_mapping[req_col] = original_col
                        found = True
                        break
                if not found:
                    missing_columns.append(req_col)

            if missing_columns:
                messagebox.showerror("Erreur", f"Colonnes manquantes: {', '.join(missing_columns)}\n"
                                            f"Colonnes disponibles: {', '.join(df.columns.tolist())}")
                return

            # Vider les champs existants
            for row in self.vente_entries:
                for entry in row:
                    entry.delete(0, tk.END)

            # Remplir les champs avec les données du fichier Excel
            imported_rows = 0
            errors = []

            for index, row_data in df.iterrows():
                if imported_rows >= len(self.vente_entries):
                    break

                try:
                    # Récupérer et nettoyer les données
                    camion_code = str(row_data[column_mapping['camion']]).strip()

                    # Vérifier que le code camion n'est pas vide
                    if not camion_code or camion_code.lower() in ['nan', 'none', '']:
                        continue

                    # Conversion sécurisée des valeurs numériques
                    try:
                        quantite = float(row_data[column_mapping['quantite']] or 0)
                        blf = float(row_data[column_mapping['blf']] or 0)
                    except (ValueError, TypeError):
                        errors.append(f"Ligne {index + 2}: Valeurs numériques invalides")
                        continue

                    # Vérifier que le camion existe dans la base de données
                    camion_info = camion_by_code(camion_code)
                    if not camion_info:
                        errors.append(f"Ligne {index + 2}: Camion '{camion_code}' non trouvé")
                        continue

                    # Remplir les champs
                    self.vente_entries[imported_rows][0].set(camion_code)
                    self.vente_entries[imported_rows][1].insert(0, str(int(quantite)))
                    self.vente_entries[imported_rows][2].insert(0, str(int(blf)))

                    # Calculer l'écart
                    self.calculer_ligne_excel(imported_rows)
                    imported_rows += 1

                except Exception as e:
                    errors.append(f"Ligne {index + 2}: {str(e)}")
                    continue

            # Calculer les totaux
            self.calculer_totaux_excel()

            # Message de résultat
            message = f"Import Excel terminé.\n{imported_rows} lignes importées avec succès."
            if errors:
                message += f"\n\n{len(errors)} erreurs rencontrées:"
                for error in errors[:5]:  # Afficher seulement les 5 premières erreurs
                    message += f"\n• {error}"
                if len(errors) > 5:
                    message += f"\n• ... et {len(errors) - 5} autres erreurs"

            messagebox.showinfo("Résultat de l'import", message)

        except Exception as e:
            messagebox.showerror("Erreur", f"Erreur lors de l'import Excel: {str(e)}")



    def charger_ventes_journee(self):
        """Charge les ventes de la journée depuis la base de données avec gestion d'erreurs améliorée"""
        try:
            # Récupérer la date de la journée
            date_str = self.entry_journee.get().strip()
            if not date_str:
                messagebox.showerror("Erreur", "Veuillez saisir une date")
                return

            date_obj = datetime.datetime.strptime(date_str, "%d/%m/%Y").date()
            date_iso = date_obj.isoformat()
        except ValueError:
            messagebox.showerror("Erreur", "Format de date invalide. Utilisez JJ/MM/AAAA")
            return

        centre = self.combo_centre_excel.get()
        if not centre:
            messagebox.showerror("Erreur", "Veuillez sélectionner un centre")
            return

        # Vider les champs existants
        for row in self.vente_entries:
            for entry in row:
                entry.delete(0, tk.END)

        conn = db_connect()
        cur = conn.cursor()
        loaded_count = 0

        try:
            # Récupérer les ventes de la journée pour ce centre
            cur.execute(
                """
                SELECT c.code, v.index1, v.bl, v.ecart
                FROM ventes v 
                JOIN camions c ON v.camion_id = c.id
                WHERE v.date = ? AND c.centre = ?
                ORDER BY c.code
            """,
                (date_iso, centre),
            )

            rows = cur.fetchall()

            if not rows:
                messagebox.showinfo("Info", f"Aucune vente trouvée pour le {date_str} (Centre: {centre})")
                return

            # Charger les données dans l'interface
            for i, (camion_code, quantite, blf, ecart) in enumerate(rows):
                if i >= len(self.vente_entries):
                    break

                try:
                    # Remplir les champs
                    self.vente_entries[i][0].set(camion_code)
                    self.vente_entries[i][1].insert(0, str(int(quantite or 0)))
                    self.vente_entries[i][2].insert(0, str(int(blf or 0)))
                    self.vente_entries[i][3].insert(0, str(int(ecart or 0)))

                    loaded_count += 1
                except (ValueError, TypeError) as e:
                    print(f"⚠️  Erreur ligne {i+1}: {e}")
                    continue

            # Calculer les totaux
            self.calculer_totaux_excel()

            messagebox.showinfo("Succès", f"{loaded_count} ventes chargées pour le {date_str} (Centre: {centre})")

        except Exception as e:
            messagebox.showerror("Erreur", f"Erreur lors du chargement: {str(e)}")
        finally:
            conn.close()

    def import_auto_journee(self):
        """Import automatique des BL pour la journée sélectionnée"""
        try:
            date_str = self.entry_journee.get().strip()
            date_obj = datetime.datetime.strptime(date_str, "%d/%m/%Y").date()
            date_iso = date_obj.isoformat()
        except ValueError:
            messagebox.showerror("Erreur", "Format de date invalide. Utilisez JJ/MM/AAAA")
            return

        # Récupérer les ventes de la journée depuis la base
        conn = db_connect()
        cur = conn.cursor()
        cur.execute(
            """
            SELECT c.code, v.conso, v.bl
            FROM ventes v 
            JOIN camions c ON v.camion_id = c.id
            WHERE v.date = ?
            ORDER BY c.code
        """,
            (date_iso,),
        )

        rows = cur.fetchall()
        conn.close()

        if not rows:
            messagebox.showinfo("Info", f"Aucune donnée trouvée pour le {date_str}")
            return

        # Vider les champs existants
        for row in self.vente_entries:
            for entry in row:
                if isinstance(entry, ttk.Combobox):
                    entry.set("")
                else:
                    entry.delete(0, tk.END)

        # Remplir avec les données de la base
        for i, (camion_code, conso, bl) in enumerate(rows):
            if i >= len(self.vente_entries):
                break

            self.vente_entries[i][0].set(camion_code)
            self.vente_entries[i][1].insert(0, str(int(conso or 0)))  # Quantité = Conso
            self.vente_entries[i][2].insert(0, str(int(bl or 0)))     # BLF = BL
            self.calculer_ligne_excel(i)

        messagebox.showinfo("Succès", f"Données chargées pour le {date_str}")

    def export_excel(self):
        """Exporte les données vers un fichier Excel"""
        filename = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Fichiers Excel", "*.xlsx"), ("Tous les fichiers", "*.*")],
            title="Exporter vers Excel"
        )
        if not filename:
            return

        try:
            # Créer un fichier CSV (plus simple que Excel)
            csv_filename = filename.replace('.xlsx', '.csv')
            with open(csv_filename, 'w', newline='', encoding='utf-8') as file:
                writer = csv.writer(file)

                # En-têtes
                writer.writerow(["RECAP RJVC-BL"])
                writer.writerow([f"La Journée: {self.entry_journee.get()}"])
                writer.writerow([f"CENTRE AVIATION: {self.combo_centre_excel.get()}"])
                writer.writerow([""])
                writer.writerow(["Camion", "Quantité", "BLF", "Écart"])

                # Données
                for row in self.vente_entries:
                    camion = row[0].get()
                    quantite = row[1].get()
                    blf = row[2].get()
                    ecart = row[3].get()

                    if camion or quantite or blf:
                        writer.writerow([camion, quantite, blf, ecart])

                # Totaux
                writer.writerow(["TOTAL", self.var_total_quantite.get(), 
                               self.var_total_blf.get(), self.var_total_ecart.get()])

            messagebox.showinfo("Succès", f"Fichier exporté: {csv_filename}")

        except Exception as e:
            messagebox.showerror("Erreur", f"Erreur lors de l'export: {str(e)}")

    def refresh_search_camions(self):
        """Remplit la liste des camions pour la recherche"""
        items = [c[1] for c in get_camions()]
        self.combo_search_camion['values'] = [""] + items

    def rechercher_ventes(self):
        """Recherche les ventes selon les critères avec validation améliorée"""
        # Vider le tableau
        for item in self.tree_search.get_children():
            self.tree_search.delete(item)

        # Construire la requête
        conditions = []
        params = []

        # Validation et traitement des critères de recherche
        camion = self.combo_search_camion.get().strip()
        if camion:
            conditions.append("c.code = ?")
            params.append(camion)

        centre = self.combo_search_centre.get().strip()
        if centre:
            conditions.append("c.centre = ?")
            params.append(centre)

        # Validation des dates
        date_debut = self.entry_search_date_debut.get().strip()
        if date_debut:
            try:
                # Convertir le format JJ/MM/AAAA en AAAA-MM-JJ
                date_obj = datetime.datetime.strptime(date_debut, "%d/%m/%Y").date()
                date_iso = date_obj.isoformat()
                conditions.append("v.date >= ?")
                params.append(date_iso)
            except ValueError:
                messagebox.showerror("Erreur", "Format de date de début invalide. Utilisez JJ/MM/AAAA")
                return

        date_fin = self.entry_search_date_fin.get().strip()
        if date_fin:
            try:
                # Convertir le format JJ/MM/AAAA en AAAA-MM-JJ
                date_obj = datetime.datetime.strptime(date_fin, "%d/%m/%Y").date()
                date_iso = date_obj.isoformat()
                conditions.append("v.date <= ?")
                params.append(date_iso)
            except ValueError:
                messagebox.showerror("Erreur", "Format de date de fin invalide. Utilisez JJ/MM/AAAA")
                return

        # Construire la requête SQL avec gestion d'erreurs
        sql = """
            SELECT v.id, v.date, c.code, c.centre, v.index1, v.index2, v.bl, v.conso, v.ecart, v.justification
            FROM ventes v 
            JOIN camions c ON v.camion_id = c.id
        """

        if conditions:
            sql += " WHERE " + " AND ".join(conditions)

        sql += " ORDER BY v.date DESC, c.code"

        # Exécuter la requête avec gestion d'erreurs
        try:
            conn = db_connect()
            cur = conn.cursor()
            cur.execute(sql, params)
            rows = cur.fetchall()
            conn.close()

            if not rows:
                messagebox.showinfo("Info", "Aucune vente trouvée avec ces critères")
                return

            # Afficher les résultats avec formatage amélioré
            for row in rows:
                v_id, date, camion, centre, idx1, idx2, bl, conso, ecart, justification = row

                # Conversion sécurisée des valeurs
                try:
                    ecart_val = float(ecart or 0)
                    bl_val = float(bl or 0)
                    idx1_val = float(idx1 or 0)
                    conso_val = float(conso or 0)
                except (ValueError, TypeError):
                    ecart_val = 0
                    bl_val = 0
                    idx1_val = 0
                    conso_val = 0

                tol = calc_tolerance(bl_val)

                # Déterminer le tag de couleur
                if abs(ecart_val) <= tol:
                    tag = "ok"
                elif justification and justification != JUSTIF_AUTO:
                    tag = "justifie"
                else:
                    tag = "probleme"

                # Formater la date pour l'affichage
                try:
                    date_obj = datetime.datetime.strptime(date, "%Y-%m-%d").date()
                    date_display = date_obj.strftime("%d/%m/%Y")
                except Exception:
                    date_display = date

                # Insérer dans le tableau avec valeurs formatées
                self.tree_search.insert("", "end", values=(
                    v_id, date_display, camion, centre, 
                    f"{idx1_val:.0f}", f"{idx2 or 0:.0f}", 
                    f"{bl_val:.0f}", f"{conso_val:.0f}", 
                    f"{ecart_val:.0f}", justification or ""
                ), tags=(tag,))

            messagebox.showinfo("Succès", f"{len(rows)} ventes trouvées")

        except Exception as e:
            messagebox.showerror("Erreur", f"Erreur lors de la recherche: {str(e)}")
            if 'conn' in locals():
                conn.close()

    def reset_search(self):
        """Réinitialise les critères de recherche"""
        self.combo_search_camion.set("")
        self.combo_search_centre.set("")
        self.entry_search_date_debut.delete(0, tk.END)
        self.entry_search_date_fin.delete(0, tk.END)

        # Vider le tableau
        for item in self.tree_search.get_children():
            self.tree_search.delete(item)

    def importer_bl_journee(self):
        """Importe les BL de la journée sélectionnée depuis la base de données"""
        try:
            # Récupérer la date
            date_str = self.entry_date_import.get().strip()
            date_obj = datetime.datetime.strptime(date_str, "%d/%m/%Y").date()
            date_iso = date_obj.isoformat()
        except ValueError:
            messagebox.showerror("Erreur", "Format de date invalide. Utilisez JJ/MM/AAAA")
            return

        # Récupérer les ventes de la journée
        conn = db_connect()
        cur = conn.cursor()
        cur.execute(
            """
            SELECT c.code, v.bl, v.conso, v.ecart
            FROM ventes v 
            JOIN camions c ON v.camion_id = c.id
            WHERE v.date = ?
            ORDER BY c.code
        """,
            (date_iso,),
        )

        rows = cur.fetchall()
        conn.close()

        if not rows:
            messagebox.showinfo("Info", f"Aucune donnée trouvée pour le {date_str}")
            return

        # Afficher les résultats dans une fenêtre de dialogue
        self.show_bl_import_results(rows, date_str)

    def show_bl_import_results(self, rows, date_str):
        """Affiche les résultats de l'import des BL dans une fenêtre"""
        # Créer une nouvelle fenêtre
        import_window = tk.Toplevel(self.root)
        import_window.title(f"BL importés pour le {date_str}")
        import_window.geometry("600x400")
        import_window.configure(bg='#ecf0f1')

        # Titre
        title_frame = ttk.Frame(import_window, style='Card.TFrame')
        title_frame.pack(fill="x", padx=10, pady=10)
        ttk.Label(title_frame, text=f"BL importés pour le {date_str}", style='Title.TLabel').pack(pady=10)

        # Tableau des résultats
        frame_table = ttk.Frame(import_window, style='Card.TFrame')
        frame_table.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        # Colonnes
        cols = ("Camion", "BL (L)", "Conso (L)", "Écart (L)")
        tree = ttk.Treeview(frame_table, columns=cols, show="headings", height=15)

        for col in cols:
            tree.heading(col, text=col)
            tree.column(col, width=120, anchor="center")

        # Scrollbars
        vsb = ttk.Scrollbar(frame_table, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(frame_table, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        frame_table.rowconfigure(0, weight=1)
        frame_table.columnconfigure(0, weight=1)

        # Remplir le tableau
        for row in rows:
            camion, bl, conso, ecart = row
            tree.insert("", "end", values=(camion, int(bl or 0), int(conso or 0), int(ecart or 0)))

        # Boutons
        btn_frame = ttk.Frame(import_window)
        btn_frame.pack(fill="x", padx=10, pady=(0, 10))

        ttk.Button(btn_frame, text="Synchroniser avec RJVC-BL", 
                  command=lambda: self.sync_bl_vers_rjvc_from_results(rows, import_window), 
                  style='Accent.TButton').pack(side="left", padx=5)
        ttk.Button(btn_frame, text="Fermer", 
                  command=import_window.destroy).pack(side="right", padx=5)

    def sync_bl_vers_rjvc_from_results(self, rows, import_window):
        """Synchronise les BL importés vers l'onglet RJVC-BL avec gestion d'erreurs améliorée"""
        try:
            # Fermer la fenêtre d'import
            import_window.destroy()

            # Vider les champs RJVC-BL
            for row in self.vente_entries:
                for entry in row:
                    entry.delete(0, tk.END)

            # Synchroniser les données
            synced_count = 0
            for i, row_data in enumerate(rows):
                if i >= len(self.vente_entries):
                    break

                try:
                    # Données attendues: (code, bl, conso, ecart)
                    camion_code = str(row_data[0]).strip()
                    bl = float(row_data[1] or 0)
                    quantite = float(row_data[2] or 0)

                    # Vérifier que le camion existe
                    camion_info = camion_by_code(camion_code)
                    if camion_info:
                        # Remplir les champs
                        self.vente_entries[i][0].set(camion_code)
                        self.vente_entries[i][1].insert(0, str(int(quantite)))
                        self.vente_entries[i][2].insert(0, str(int(bl)))

                        # Calculer l'écart
                        self.calculer_ligne_excel(i)
                        synced_count += 1
                    else:
                        print(f"⚠️  Camion non trouvé: {camion_code}")

                except (ValueError, IndexError) as e:
                    print(f"⚠️  Erreur ligne {i+1}: {e}")
                    continue

            # Calculer les totaux
            self.calculer_totaux_excel()

            # Basculer vers l'onglet RJVC-BL
            self.nb.select(self.tab_rjvc)

            messagebox.showinfo("Succès", f"Données synchronisées vers l'onglet RJVC-BL\n{synced_count} lignes synchronisées")

        except Exception as e:
            messagebox.showerror("Erreur", f"Erreur lors de la synchronisation: {str(e)}")

    def sync_bl_vers_rjvc(self):
        """Synchronise les BL de la journée vers l'onglet RJVC-BL"""
        try:
            # Récupérer la date
            date_str = self.entry_date_import.get().strip()
            date_obj = datetime.datetime.strptime(date_str, "%d/%m/%Y").date()
            date_iso = date_obj.isoformat()
        except ValueError:
            messagebox.showerror("Erreur", "Format de date invalide. Utilisez JJ/MM/AAAA")
            return

        # Récupérer les ventes de la journée
        conn = db_connect()
        cur = conn.cursor()
        cur.execute(
            """
            SELECT c.code, v.bl, v.conso, v.ecart
            FROM ventes v 
            JOIN camions c ON v.camion_id = c.id
            WHERE v.date = ?
            ORDER BY c.code
        """,
            (date_iso,),
        )

        rows = cur.fetchall()
        conn.close()

        if not rows:
            messagebox.showinfo("Info", f"Aucune donnée trouvée pour le {date_str}")
            return

        # Vider les champs RJVC-BL
        for row in self.vente_entries:
            for entry in row:
                if isinstance(entry, ttk.Combobox):
                    entry.set("")
                else:
                    entry.delete(0, tk.END)

        # Remplir avec les données
        for i, (camion_code, bl, conso, ecart) in enumerate(rows):
            if i >= len(self.vente_entries):
                break

            self.vente_entries[i][0].set(camion_code)
            self.vente_entries[i][1].insert(0, str(int(conso or 0)))  # Quantité = Conso
            self.vente_entries[i][2].insert(0, str(int(bl or 0)))     # BLF = BL
            self.calculer_ligne_excel(i)

        # Basculer vers l'onglet RJVC-BL
        self.nb.select(self.tab_rjvc)

        messagebox.showinfo("Succès", f"Données synchronisées vers l'onglet RJVC-BL pour le {date_str}")

    def export_rjvc_pdf(self):
        """Exporte les données RJVC-BL vers un fichier PDF"""
        filename = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("Fichiers PDF", "*.pdf"), ("Tous les fichiers", "*.*")],
            title="Exporter en PDF"
        )
        if not filename:
            return

        try:
            from reportlab.lib.pagesizes import A4
            from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
            from reportlab.lib.styles import getSampleStyleSheet
            from reportlab.lib import colors

            doc = SimpleDocTemplate(filename, pagesize=A4)
            elements = []
            styles = getSampleStyleSheet()

            # Titre
            title = Paragraph("RECAP RJVC-BL", styles['Title'])
            elements.append(title)
            elements.append(Spacer(1, 12))

            # Informations
            date_str = self.entry_journee.get()
            centre = self.combo_centre_excel.get()
            info_text = f"La Journée: {date_str} | CENTRE AVIATION: {centre}"
            info = Paragraph(info_text, styles['Normal'])
            elements.append(info)
            elements.append(Spacer(1, 20))

            # Tableau des données
            data = [["Camion", "Quantité", "BLF", "Écart"]]

            for row in self.vente_entries:
                camion = row[0].get()
                quantite = row[1].get()
                blf = row[2].get()
                ecart = row[3].get()

                if camion or quantite or blf:
                    data.append([camion, quantite, blf, ecart])

            # Ligne des totaux
            data.append(["TOTAL", self.var_total_quantite.get(), 
                        self.var_total_blf.get(), self.var_total_ecart.get()])

            # Créer le tableau
            table = Table(data)
            table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, 0), 14),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
                ('BACKGROUND', (0, 1), (-1, -2), colors.beige),
                ('GRID', (0, 0), (-1, -1), 1, colors.black),
                ('FONTSIZE', (0, 1), (-1, -1), 10),
            ]))

            elements.append(table)
            elements.append(Spacer(1, 20))

            # Résumé des calculs
            summary_data = [
                ["RJVC Total:", self.var_rjvc_total.get()],
                ["BL Total:", self.var_bl_total.get()],
                ["Écart Total:", self.var_ecart_total.get()],
                ["Tolérance:", self.var_tolerance_total.get()],
                ["Statut:", self.var_statut_total.get()]
            ]

            summary_table = Table(summary_data)
            summary_table.setStyle(TableStyle([
                ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
                ('FONTNAME', (0, 0), (0, -1), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, -1), 12),
                ('GRID', (0, 0), (-1, -1), 1, colors.black),
            ]))

            elements.append(summary_table)

            # Construire le PDF
            doc.build(elements)
            messagebox.showinfo("Succès", f"PDF exporté: {filename}")

        except ImportError:
            messagebox.showerror("Erreur", "Le module reportlab n'est pas installé. Installez-le avec: pip install reportlab")
        except Exception as e:
            messagebox.showerror("Erreur", f"Erreur lors de l'export PDF: {str(e)}")

    def export_rjvc_csv(self):
        """Exporte les données RJVC-BL vers un fichier CSV"""
        filename = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("Fichiers CSV", "*.csv"), ("Tous les fichiers", "*.*")],
            title="Exporter en CSV"
        )
        if not filename:
            return

        try:
            with open(filename, 'w', newline='', encoding='utf-8') as file:
                writer = csv.writer(file)

                # En-têtes
                writer.writerow(["RECAP RJVC-BL"])
                writer.writerow([f"La Journée: {self.entry_journee.get()}"])
                writer.writerow([f"CENTRE AVIATION: {self.combo_centre_excel.get()}"])
                writer.writerow([""])
                writer.writerow(["Camion", "Quantité", "BLF", "Écart"])

                # Données
                for row in self.vente_entries:
                    camion = row[0].get()
                    quantite = row[1].get()
                    blf = row[2].get()
                    ecart = row[3].get()

                    if camion or quantite or blf:
                        writer.writerow([camion, quantite, blf, ecart])

                # Totaux
                writer.writerow(["TOTAL", self.var_total_quantite.get(), 
                               self.var_total_blf.get(), self.var_total_ecart.get()])

                # Résumé
                writer.writerow([""])
                writer.writerow(["RÉSUMÉ"])
                writer.writerow(["RJVC Total:", self.var_rjvc_total.get()])
                writer.writerow(["BL Total:", self.var_bl_total.get()])
                writer.writerow(["Écart Total:", self.var_ecart_total.get()])
                writer.writerow(["Tolérance:", self.var_tolerance_total.get()])
                writer.writerow(["Statut:", self.var_statut_total.get()])

            messagebox.showinfo("Succès", f"CSV exporté: {filename}")

        except Exception as e:
            messagebox.showerror("Erreur", f"Erreur lors de l'export CSV: {str(e)}")

# ------------- Backup / Restore -------------
    def backup_db(self):
        # 2 modes : dump .sql (robuste) ; copie brute .db (rapide)
        choice = messagebox.askyesno("Sauvegarde",
                                     "Oui = Dump SQL (.sql)\nNon = Copie brute du fichier .db")
        if choice:  # dump SQL
            dest = filedialog.asksaveasfilename(defaultextension=".sql",
                                                initialfile="camions_v5_backup.sql",
                                                title="Sauvegarder la base (dump SQL)")
            if not dest:
                return
            try:
                conn = db_connect()
                with open(dest, "w", encoding="utf-8") as f:
                    for line in conn.iterdump():
                        f.write(line + "\n")
                conn.close()
                messagebox.showinfo("OK", f"Sauvegarde exportée (SQL dump):\n{dest}")
            except Exception as e:
                messagebox.showerror("Erreur", f"Échec de la sauvegarde : {e}")
        else:  # copie brute
            dest = filedialog.asksaveasfilename(defaultextension=".db",
                                                initialfile=f"camions_v5_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.db",
                                                title="Sauvegarder la base (copie .db)")
            if not dest:
                return
            try:
                shutil.copyfile(DB_FILE, dest)
                messagebox.showinfo("OK", f"Copie .db enregistrée :\n{dest}")
            except Exception as e:
                messagebox.showerror("Erreur", f"Échec de la copie : {e}")

    def restore_db(self):
        src = filedialog.askopenfilename(title="Restaurer la base",
                                         filetypes=[("DB/SQL", ".db *.sql *.sqlite *.sqlite3"), ("Tous", ".*")])
        if not src:
            return
        if not messagebox.askyesno("Confirmer",
                                   "Restaurer la base depuis ce fichier ? L'opération remplacera les données actuelles."):
            return
        try:
            # détection simple
            with open(src, "rb") as f:
                head = f.read(16)
            is_text = b"CREATE TABLE" in head or not head.startswith(b"SQLite format 3")
            if is_text:
                with open(src, "r", encoding="utf-8", errors="ignore") as fin:
                    sql_dump = fin.read()
                if os.path.exists(DB_FILE):
                    os.remove(DB_FILE)
                conn = db_connect()
                conn.executescript(sql_dump)
                conn.commit()
                conn.close()
            else:
                shutil.copyfile(src, DB_FILE)

            # Assure schéma à jour
            migrate_db()
            messagebox.showinfo("OK", "Base restaurée. Rafraîchissement en cours.")
            self.refresh_camions()
            self.refresh_combo_camion()
            self.refresh_ventes(None)
        except Exception as e:
            messagebox.showerror("Erreur", f"Échec de la restauration : {e}")



    # ------------- Auth -------------
    def logout(self):
        self.session = {"username": None, "role": "user", "is_admin": False, "can_edit_index": False}
        self.enable_admin(False)
        messagebox.showinfo("Déconnecté", "Vous êtes déconnecté.")

    def show_login_modal(self, block=False):
        win = tk.Toplevel(self.root)
        win.title("Connexion")
        win.grab_set()

        ttk.Label(win, text="Nom d'utilisateur :").grid(row=0, column=0, padx=6, pady=4, sticky="e")
        ttk.Label(win, text="Mot de passe :").grid(row=1, column=0, padx=6, pady=4, sticky="e")

        euser = ttk.Entry(win)
        euser.grid(row=0, column=1, padx=6, pady=4)

        epass = ttk.Entry(win, show="*")
        epass.grid(row=1, column=1, padx=6, pady=4)

        def try_login():
            u = euser.get().strip()
            p = epass.get()
            conn = db_connect()
            cur = conn.cursor()
            cur.execute("SELECT role, can_edit_index FROM users WHERE username=? AND password_hash=?", (u, sha256(p)))
            r = cur.fetchone()
            conn.close()
            if not r:
                messagebox.showerror("Erreur", "Identifiants invalides")
                return
            self.session['username'] = u
            self.session['role'] = r[0]
            self.session['can_edit_index'] = bool(r[1])
            self.session['is_admin'] = (r[0] == "admin")
            self.enable_admin(self.session['is_admin'])
            win.destroy()
            messagebox.showinfo("Connecté", f"Connecté en tant que {u} ({self.session['role']})")

        ttk.Button(win, text="Connexion", command=try_login).grid(
            row=2, column=0, columnspan=2, pady=6
        )

        if block:
            self.root.wait_window(win)

    # ------------- Utilitaires UI -------------
    def enable_admin(self, enable: bool):
        # active/désactive onglets et boutons réservés aux admins
        try:
            # onglets: gestion + utilisateurs (indexes connus)
            idx_gestion = self.nb.index(self.tab_gestion)
            idx_users = self.nb.index(self.tab_users)
            if enable:
                self.nb.tab(idx_gestion, state="normal")
                self.nb.tab(idx_users, state="normal")
            else:
                self.nb.tab(idx_gestion, state="disabled")
                self.nb.tab(idx_users, state="disabled")
        except Exception:
            pass


# ----------------- Launch -----------------

if __name__ == "__main__":
    try:
        import traceback

        # Initialiser la base de données avant GUI
        init_db()

        # Lancer l'application Tkinter
        root = tk.Tk()
        app = App(root)
        root.mainloop()

    except Exception as e:
        print(f"❌ Erreur fatale: {e}")
        print("🔍 Détails de l'erreur:")
        import traceback as _traceback
        _traceback.print_exc()

        # Afficher un message d'erreur à l'utilisateur
        try:
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("Erreur Fatale", f"L'application a rencontré une erreur fatale:\n{e}\n\nVeuillez redémarrer l'application.")
            root.destroy()
        except Exception:
            pass

        try:
            input("Appuyez sur Entrée pour fermer...")
        except Exception:
            pass
        sys.exit(1)

