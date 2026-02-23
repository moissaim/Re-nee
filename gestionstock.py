"""
Ce code sert à scanner le code barre, ouvrir le fichier excel lorsqu'un code barre est scanné et une interface, 
sortir les informations correspondante au code barre depuis l'excel et les afficher.
Il faut aussi ajouter une option pour modifier la destination du carton (destination actuelle : "...", nouvelle destination : "..." )
Lorsqu'on ferme l'interface, le fichier excel se met à jour en remplaçant l'ancienne valeur de destination actuele par la nouvelle.
On peut aussi créer un nouveau code barre en remplissant les champs nécessaires (numéro de carton, destination, saison, genre, âge, catégorie, sous-catégorie)
et générer le code barre automatiquement.
"""

import openpyxl
from openpyxl import load_workbook
import pandas as pd
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import atexit
from pathlib import Path
from datetime import datetime
import barcode
from barcode.writer import ImageWriter
import sys

# pip install "python-barcode[images]" Pillow


"""
Algo : on lance le fichier, on scan le code barre, on ouvre le fichier excel et on se met sur la ligne correspondante au code barre,
on lit la ligne et récupère les données, on retranscrit les données sur l'interface, on ajoute la nouvelle destination (si besoin, mettre un option où on change pas)
, on sauvegarde l'excel.

"""

# =========================
# CONFIG – 
# =========================
# Laisser vide pour forcer la sélection manuelle au lancement
EXCEL_PATH = ""  # ex: r"C:\Data\Stockage 2509_202a_CodeBarre.xlsx"
SHEET_NAME = "Génération code Barre"
HEADER_ROW = 1  # ligne d'en-tête (les données commencent à HEADER_ROW+1)

# Colonnes FIXES (1-based)
COL_BARCODE = 1
COL_NUM_CARTON = 2
COL_DEST = 3
COL_SAISON = 4
COL_GENRE = 5
COL_AGE = 6
COL_CATEGORIE = 7
COL_SOUS_CATEGORIE = 8
COL_POIDS = 9 

Lieu = {
    "Stock Place des Arts-Ville": "V",
    "Etiquetage Thonon" : "V",
    "Etiquetage Rmize" : "R",
    "Stock Place des Arts-Rmize" : "R",
}

Saison = {
    "Hiver" : "3",
    "Été" : "1",
    "Demi-saison" : "2",
    "Non Défini" : "5",
}

Genre = {
    "Femme" : "F",
    "Homme" : "H",
    "Enfant" : "E",
    "Non Défini" : "ND",
}

Age = {
    "0-3 ans" : "0/3",
    "4-10 ans" : "4/10",
    "12+ ans" : "12+",
    "Non Défini" : "0",
}

Categorie = {
    "Vetements" : "V",
    "Chaussures" : "C",
    "Sous Vêtements + pyjamas" : "SV",
    "Accessoires" : "A",
    "Divers" : "D",
}

Sous_Categorie = {
    "aucune" : "",
    "Vintage : Frip&Broc" : "VIN",
    "Meilleures Trouvailles" : "MTR",
    "Upcyclés" : "UPC",
    "ceinture + bretelles" : "CBR",
    "couvre chefs" : "CCH",
    "cravates + noeuds pap" : "CRA",
    "Echarpes foulards + gants" : "EFG",
    "Maroquinerie" : "MAR",
    "Décoration" : "DEC",
    "Déguisement Carnaval" : "DCA",
    "Déguisement halloween" : "DHA",
    "linge de maison" : "LMA",
    "Mercerie" : "MER",
    "Peluche" : "PEL",
    "Vrac (tissus, coupons, échantillons tissus, bâches….)" : "VRA",
    "Noël" : "NOE",
    "cérémonies mariage" : "CER",
    "Maillots de bains" : "MBA",
    "Fourrures" : "FOU",
}

# Inutile grâce à datetime
# Mois = {
#     "Janvier" : "01",  
#     "Février" : "02",
#     "Mars" : "03",
#     "Avril" : "04",
#     "Mai" : "05",
#     "Juin" : "06",
#     "Juillet" : "07",
#     "Août" : "08",
#     "Septembre" : "09",
#     "Octobre" : "10",
#     "Novembre" : "11",
#     "Décembre" : "12",
# }

DATA_Lieu = list(Lieu.keys())
DATA_Saison = list(Saison.keys())
DATA_Genre = list(Genre.keys())
DATA_Age = list(Age.keys())
DATA_Categorie = list(Categorie.keys())
DATA_Sous_Categorie = list(Sous_Categorie.keys())
# DATA_Mois = list(Mois.keys())

PLACEHOLDER_stock = "Sélectionner un nouveau lieu de stockage (optionnel)"
PLACEHOLDER_lieu = "Sélectionner un lieu de stockage"
PLACEHOLDER_saison = "Sélectionner une saison"
PLACEHOLDER_genre = "Sélectionner un genre"
PLACEHOLDER_categorie = "Sélectionner une catégorie"
PLACEHOLDER_sous_categorie = "Sélectionner une sous-catégorie"
PLACEHOLDER_age = "Sélectionner un âge"


def get_app_dir() -> Path:
    """Dossier où se trouve le script ou le .exe."""
    if getattr(sys, "frozen", False):  # cas PyInstaller
        return Path(sys.executable).parent
    return Path(__file__).resolve().parent


def save_barcode_image(barcode_text: str) -> Path:
    app_dir = get_app_dir()
    out_dir = app_dir / "barcodes"
    out_dir.mkdir(parents=True, exist_ok=True)

    CODE128 = barcode.get_barcode_class("code128")
    code = CODE128(barcode_text, writer=ImageWriter())

    safe_name = barcode_text.replace("/", "_").replace("\\", "_").replace(":", "_")
    filename = out_dir / safe_name

    image_path = Path(code.save(str(filename), options={
        "write_text": True,
        "font_size": 12,
        "module_height": 20.0,
        "module_width": 0.4,
    }))
    return image_path

def normalize(s: str) -> str:
    return (s or "").strip().lower().replace("\xa0", " ")


def open_book(path: Path):
    try:
        wb = load_workbook(path)
    except Exception as e:
        messagebox.showerror("Excel", f"Impossible d'ouvrir le fichier :\n{e}")
        return None, None
    if SHEET_NAME not in wb.sheetnames:
        messagebox.showerror("Excel", f"La feuille « {SHEET_NAME} » est introuvable.")
        return None, None
    return wb, wb[SHEET_NAME]

def find_row_by_barcode(ws, barcode: str):
    target = normalize(barcode)
    for r in range(HEADER_ROW + 1, ws.max_row + 1):
        val = normalize(ws.cell(row=r, column=COL_BARCODE).value or "")
        if val == target:
            return r
    return None

def read_row(ws, row_idx: int):
    c = lambda col: ws.cell(row=row_idx, column=col).value
    return {
        "numéro_code_barre": c(COL_BARCODE),
        "numéro_carton": str(c(COL_NUM_CARTON) or ""),
        "destination du carton": str(c(COL_DEST) or ""),
        "saison": str(c(COL_SAISON) or ""),
        "genre": str(c(COL_GENRE) or ""),
        "age": str(c(COL_AGE) or ""),
        "catégorie": str(c(COL_CATEGORIE) or ""),
        "sous_catégorie": str(c(COL_SOUS_CATEGORIE) or ""),
        "Poids": str(c(COL_POIDS) or ""),
    }

def write_destination(ws, row_idx: int, new_dest: str):
    ws.cell(row=row_idx, column=COL_DEST).value = new_dest

def get_code(mapping: dict, value: str, field_name: str) -> str:
    """Récupère le code correspondant à value dans mapping, ou lève une erreur lisible."""
    if not value:
        raise ValueError(f"Le champ « {field_name} » est vide.")
    try:
        return mapping[value]
    except KeyError:
        raise ValueError(f"Valeur inconnue pour « {field_name} » : {value!r}")


def generate_barcode(num_carton: str,
                     dest: str,
                     saison: str,
                     genre: str,
                     age: str,
                     categorie: str,
                     sous_categorie: str) -> str:
    """
    Construit le code-barres à partir :
    - des 2 derniers chiffres de l'année
    - du mois (2 chiffres)
    - des codes de catégorie / sous-cat / genre / âge / saison / destination
    - du numéro de carton
    Ex : 2509-V-SV-F2E-VIL-001
    """

    now = datetime.now()
    yy = now.year % 100           # 2025 -> 25
    mm = now.month                # 9 -> 9
    prefix = f"{yy:02d}{mm:02d}"  # "2509"

    cat_code = get_code(Categorie, categorie, "Catégorie")
    sous_code = get_code(Sous_Categorie, sous_categorie, "Sous-catégorie")
    genre_code = get_code(Genre, genre, "Genre")
    age_code = get_code(Age, age, "Âge")
    saison_code = get_code(Saison, saison, "Saison")
    dest_code = get_code(Lieu, dest, "Destination")

    if not num_carton:
        raise ValueError("Le numéro de carton est vide.")
    num_carton_str = str(num_carton).zfill(3)  # 1 -> "001"

    # Modèle de code-barres 
    # YYMM-CAT-SOUS-GENAGE-SAISON-DEST-NNN
    if sous_code == "":
        barcode = f"{prefix}-{dest_code}{saison_code}{genre_code}{age_code}-{cat_code}-{num_carton_str}"
    else:
        barcode = f"{prefix}-{dest_code}{saison_code}{genre_code}{age_code}-{cat_code}-{sous_code}-{num_carton_str}"
    return barcode

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Information Carton")
        self.geometry("700x480")
        self.resizable(False, False)

        self.book_path: Path | None = None
        self.wb = None
        self.ws = None
        self.current_row = None

        self.create_widgets()
        self.bind("<Return>", lambda *_: self.on_search())
        self.protocol("WM_DELETE_WINDOW", self.on_close)

        # --- ouverture automatique du même Excel ---
        self.auto_load_excel()

        # Met le focus dans le champ de code barre dès le lancement
        self.after(200, self.focus_barcode_entry)
    
    def choose_excel_file(self):
        """Ouvre une boîte de dialogue pour sélectionner le fichier Excel."""
        file_path = filedialog.askopenfilename(
            title="Sélectionner le fichier Excel de stock",
            filetypes=[
                ("Fichiers Excel", "*.xlsx *.xlsm *.xltx *.xltm"),
                ("Tous les fichiers", "*.*"),
            ],
        )
        if not file_path:
            return  # l'utilisateur a annulé

        p = Path(file_path)
        wb, ws = open_book(p)
        if not wb:
            return  # open_book a déjà affiché un message d'erreur

        self.book_path, self.wb, self.ws = p, wb, ws
        self.lbl_file.configure(text=f"Fichier: {p.name}")
        self.reset_form()


    def focus_barcode_entry(self):
        """Place le curseur dans le champ de code-barres et sélectionne le texte."""
        self.ent_barcode.focus_set()
        self.ent_barcode.selection_range(0, tk.END)

    def auto_load_excel(self):
            """Charge automatiquement le fichier EXCEL_PATH si défini, sinon laisse vide."""
            if not EXCEL_PATH:
                # Aucun chemin par défaut -> l'utilisateur devra cliquer sur le bouton
                return
            p = Path(EXCEL_PATH)
            if not p.exists():
                messagebox.showerror("Excel", f"Fichier introuvable :\n{p}")
                return
            wb, ws = open_book(p)
            # wb = load_workbook(p)
            # ws = wb[SHEET_NAME]
            if not wb:
                return
            self.book_path, self.wb, self.ws = p, wb, ws
            self.lbl_file.configure(text=f"Fichier: {p.name}")

    def create_widgets(self):
        # --- Bandeau du haut : choix du fichier Excel (commun) ---
        top_file = ttk.Frame(self, padding=10)
        top_file.pack(fill="x")

        self.lbl_file = ttk.Label(top_file, text="Fichier: (non chargé)")
        self.lbl_file.grid(row=0, column=0, columnspan=2, sticky="w")

        self.btn_choose_file = ttk.Button(
            top_file,
            text="Choisir un fichier Excel...",
            command=self.choose_excel_file
        )
        self.btn_choose_file.grid(row=0, column=2, sticky="e")

        # --- Notebook avec 2 onglets ---
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        # Onglet 1 : LECTURE
        self.tab_read = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_read, text="Lecture de codes barres")

        # Onglet 2 : EDITION
        self.tab_edit = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_edit, text="Edition de codes barres")

        # =========================
        # CONTENU ONGLET LECTURE
        # =========================
        frm_top = ttk.Frame(self.tab_read, padding=10)
        frm_top.pack(fill="x")

        ttk.Label(frm_top, text="Code-barres :").grid(row=0, column=0, sticky="w", pady=(0, 0))
        self.ent_barcode = ttk.Entry(frm_top, width=30)
        self.ent_barcode.grid(row=0, column=1, sticky="w", padx=6, pady=(0, 0))
        ttk.Button(frm_top, text="Chercher", command=self.on_search).grid(row=0, column=2, pady=(0, 0))

        ttk.Separator(self.tab_read).pack(fill="x", pady=8)

        frm_info = ttk.Frame(self.tab_read, padding=10)
        frm_info.pack(fill="both", expand=True)

        self.var_infos = {
            k: tk.StringVar()
            for k in [
                "numéro_code_barre",
                "numéro_carton",
                "destination du carton",
                "saison",
                "genre",
                "age",
                "catégorie",
                "sous_catégorie",
                "Poids",
            ]
        }

        labels = [
            ("Code-barres", "numéro_code_barre"),
            ("Numéro carton", "numéro_carton"),
            ("Destination actuelle", "destination du carton"),
            ("Saison", "saison"),
            ("Genre", "genre"),
            ("Âge", "age"),
            ("Catégorie", "catégorie"),
            ("Sous-catégorie", "sous_catégorie"),
            ("Poids", "Poids"),
        ]
        for i, (txt, key) in enumerate(labels):
            ttk.Label(frm_info, text=txt + " :").grid(row=i, column=0, sticky="e", padx=(0, 8), pady=3)
            ttk.Label(frm_info, textvariable=self.var_infos[key], width=60).grid(
                row=i, column=1, sticky="w", pady=3
            )

        ttk.Label(frm_info, text="Nouvelle destination :").grid(
            row=len(labels), column=0, sticky="e", padx=(0, 8), pady=(12, 3)
        )
        self.combo_dest = ttk.Combobox(
            frm_info, values=DATA_Lieu, width=57, state="readonly"
        )
        self.combo_dest.set(PLACEHOLDER_stock)
        self.combo_dest.grid(row=len(labels), column=1, sticky="w", pady=(12, 3))

        frm_btn = ttk.Frame(self.tab_read, padding=10)
        frm_btn.pack(fill="x")
        self.btn_save = ttk.Button(
            frm_btn, text="Mettre à jour l'Excel", command=self.on_save, state="disabled"
        )
        self.btn_save.pack(side="right")
        ttk.Button(
            frm_btn, text="Réinitialiser la recherche", command=self.reset_form
        ).pack(side="right", padx=6)

        # =========================
        # CONTENU ONGLET EDITION
        # =========================
        frm_edit = ttk.Frame(self.tab_edit, padding=10)
        frm_edit.pack(fill="both", expand=True)

        # Variables édition
        self.edit_barcode = tk.StringVar() # génération automatique du numéro de code barre à partir des infos saisies
        self.edit_num_carton = tk.StringVar()
        self.edit_dest = tk.StringVar()
        self.edit_saison = tk.StringVar()
        self.edit_genre = tk.StringVar()
        self.edit_age = tk.StringVar()
        self.edit_categorie = tk.StringVar()
        self.edit_sous_categorie = tk.StringVar()
        self.edit_poids = tk.StringVar()

        # row = 0
        # ttk.Label(frm_edit, text="Code-barres :").grid(row=row, column=0, sticky="e", padx=(0, 8), pady=3)
        # ttk.Entry(frm_edit, textvariable=self.edit_barcode, width=30).grid(row=row, column=1, sticky="w", pady=3)

        row = 0
        ttk.Label(frm_edit, text="Numéro carton :").grid(row=row, column=0, sticky="e", padx=(0, 8), pady=3)
        ttk.Entry(frm_edit, textvariable=self.edit_num_carton, width=30).grid(row=row, column=1, sticky="w", pady=3)

        row += 1
        ttk.Label(frm_edit, text="Destination :").grid(row=row, column=0, sticky="e", padx=(0, 8), pady=3)
        self.edit_dest_combo = ttk.Combobox(
            frm_edit,
            textvariable=self.edit_dest,
            values=DATA_Lieu,
            width=40,
            state="readonly"
        )
        self.edit_dest_combo.grid(row=row, column=1, sticky="w", pady=3)
        self.edit_dest_combo.set(PLACEHOLDER_lieu)

        row += 1
        ttk.Label(frm_edit, text="Saison :").grid(row=row, column=0, sticky="e", padx=(0, 8), pady=3)
        self.edit_saison_combo = ttk.Combobox(
            frm_edit,
            textvariable=self.edit_saison,
            values=DATA_Saison,
            width=40,
            state="readonly"
        )
        self.edit_saison_combo.grid(row=row, column=1, sticky="w", pady=3)
        self.edit_saison_combo.set(PLACEHOLDER_saison)
        # ttk.Entry(frm_edit, textvariable=self.edit_saison, width=30).grid(row=row, column=1, sticky="w", pady=3)

        row += 1
        ttk.Label(frm_edit, text="Genre :").grid(row=row, column=0, sticky="e", padx=(0, 8), pady=3)
        self.edit_genre_combo = ttk.Combobox(
            frm_edit,
            textvariable=self.edit_genre,
            values=DATA_Genre,
            width=40,
            state="readonly"
        )
        self.edit_genre_combo.grid(row=row, column=1, sticky="w", pady=3)
        self.edit_genre_combo.set(PLACEHOLDER_genre)
        # ttk.Entry(frm_edit, textvariable=self.edit_genre, width=30).grid(row=row, column=1, sticky="w", pady=3)

        row += 1
        ttk.Label(frm_edit, text="Âge :").grid(row=row, column=0, sticky="e", padx=(0, 8), pady=3)
        self.edit_age_combo = ttk.Combobox(
            frm_edit,
            textvariable=self.edit_age,
            values=DATA_Age,
            width=40,
            state="readonly"
        )
        self.edit_age_combo.grid(row=row, column=1, sticky="w", pady=3)
        self.edit_age_combo.set(PLACEHOLDER_age)
        # ttk.Entry(frm_edit, textvariable=self.edit_age, width=30).grid(row=row, column=1, sticky="w", pady=3)

        row += 1
        ttk.Label(frm_edit, text="Catégorie :").grid(row=row, column=0, sticky="e", padx=(0, 8), pady=3)
        self.edit_categorie_combo = ttk.Combobox(   
            frm_edit,
            textvariable=self.edit_categorie,
            values=DATA_Categorie,
            width=40,
            state="readonly"
        )
        self.edit_categorie_combo.grid(row=row, column=1, sticky="w", pady=3)
        self.edit_categorie_combo.set(PLACEHOLDER_categorie)
        # ttk.Entry(frm_edit, textvariable=self.edit_categorie, width=30).grid(row=row, column=1, sticky="w", pady=3)

        row += 1
        ttk.Label(frm_edit, text="Sous-catégorie :").grid(row=row, column=0, sticky="e", padx=(0, 8), pady=3)
        self.edit_sous_categorie_combo = ttk.Combobox(
            frm_edit,
            textvariable=self.edit_sous_categorie,
            values=DATA_Sous_Categorie,
            width=40,
            state="readonly"
        )
        self.edit_sous_categorie_combo.grid(row=row, column=1, sticky="w", pady=3)
        self.edit_sous_categorie_combo.set(PLACEHOLDER_sous_categorie)
        # ttk.Entry(frm_edit, textvariable=self.edit_sous_categorie, width=30).grid(row=row, column=1, sticky="w", pady=3)

        row += 1
        ttk.Label(frm_edit, text="Poids :").grid(row=row, column=0, sticky="e", padx=(0, 8), pady=3)
        ttk.Entry(frm_edit, textvariable=self.edit_poids, width=30).grid(row=row, column=1, sticky="w", pady=3)

        row += 1
        ttk.Separator(frm_edit).grid(row=row, column=0, columnspan=2, sticky="ew", pady=(10, 5))

        row += 1
        ttk.Label(frm_edit, text="Code-barres généré :").grid(row=row, column=0, sticky="e", padx=(0, 8), pady=3)
        ttk.Entry(frm_edit, textvariable=self.edit_barcode, width=30).grid(row=row, column=1, sticky="w", pady=3)

        frm_btn_edit = ttk.Frame(self.tab_edit, padding=10)
        frm_btn_edit.pack(fill="x")
        ttk.Button(
            frm_btn_edit,
            text="Réinitialiser la saisie",
            command=self.reset_edit_form
        ).pack(side="right", padx=6)
        self.btn_add = ttk.Button(
            frm_btn_edit,
            text="Créer le code barre",
            command=self.on_add_new
        )
        self.btn_add.pack(side="right")


    def reset_edit_form(self):
        """Réinitialise tous les champs du mode édition."""
        # self.edit_barcode.set("")
        self.edit_num_carton.set("")
        self.edit_dest.set("")
        if hasattr(self, "edit_dest_combo"):
            self.edit_dest_combo.set(PLACEHOLDER_lieu)
        self.edit_saison.set("")
        if hasattr(self, "edit_saison_combo"):
            self.edit_saison_combo.set(PLACEHOLDER_saison)
        self.edit_genre.set("")   
        if hasattr(self, "edit_genre_combo"):
            self.edit_genre_combo.set(PLACEHOLDER_genre)
        self.edit_age.set("")
        self.edit_categorie.set("")    
        if hasattr(self, "edit_categorie_combo"):
            self.edit_categorie_combo.set(PLACEHOLDER_categorie)
        self.edit_sous_categorie.set("")  
        if hasattr(self, "edit_sous_categorie_combo"):
            self.edit_sous_categorie_combo.set(PLACEHOLDER_sous_categorie)
        self.edit_poids.set("")  
        

    def on_add_new(self):
        """Ajoute un nouveau carton dans l'Excel à partir du formulaire d'édition."""
        if not self.ws:
            messagebox.showwarning("Excel", "Le fichier Excel n'est pas chargé.")
            return

        # Récupération des valeurs saisies
        num_carton = self.edit_num_carton.get().strip()
        if not num_carton:
            messagebox.showwarning("Numéro carton vide", "Le champ 'Numéro carton' est obligatoire")
            return
        write_destination = self.edit_dest.get().strip()
        if not write_destination or write_destination == PLACEHOLDER_lieu:
            messagebox.showwarning("Destination vide", "Le champ 'Destination' est obligatoire")
            return  
        saison = self.edit_saison.get().strip()
        if not saison or saison == PLACEHOLDER_saison:
            messagebox.showwarning("Saison vide", "Le champ 'Saison' est obligatoire")
            return
        genre = self.edit_genre.get().strip()
        if not genre or genre == PLACEHOLDER_genre:
            messagebox.showwarning("Genre vide", "Le champ 'Genre' est obligatoire")
            return
        age = self.edit_age.get().strip()
        if not age:
            messagebox.showwarning("Âge vide", "Le champ 'Âge' est obligatoire")
            return
        categorie = self.edit_categorie.get().strip()
        if not categorie or categorie == PLACEHOLDER_categorie:
            messagebox.showwarning("Catégorie vide", "Le champ 'Catégorie' est obligatoire")
            return
        sous_categorie = self.edit_sous_categorie.get().strip()
        
        poids = self.edit_poids.get().strip()
        if not poids:
            messagebox.showwarning("Poids vide", "Le champ 'Poids' est obligatoire")
            return
        
        # Génération du code-barres
        try:
            barcode = generate_barcode(
                num_carton=num_carton,
                dest=write_destination,
                saison=saison,
                genre=genre,
                age=age,
                categorie=categorie,
                sous_categorie=sous_categorie,
            )
        except ValueError as e:
            messagebox.showerror("Génération du code-barres", str(e))
            return
        
        self.edit_barcode.set(barcode)

        # Vérifier si le code-barres existe déjà
        existing_row = find_row_by_barcode(self.ws, barcode)
        if existing_row is not None:
            if not messagebox.askyesno(
                "Code-barres existant",
                f"Le code-barres {barcode} existe déjà (ligne {existing_row}).\n"
                "Veux-tu quand même ajouter une nouvelle ligne ?"
            ):
                return

        # Nouvelle ligne à la fin du tableau
        row_idx = self.ws.max_row + 1

        self.ws.cell(row=row_idx, column=COL_BARCODE).value = barcode
        self.ws.cell(row=row_idx, column=COL_NUM_CARTON).value = num_carton
        self.ws.cell(row=row_idx, column=COL_DEST).value = write_destination
        self.ws.cell(row=row_idx, column=COL_SAISON).value = saison
        self.ws.cell(row=row_idx, column=COL_GENRE).value = genre
        self.ws.cell(row=row_idx, column=COL_AGE).value = age
        self.ws.cell(row=row_idx, column=COL_CATEGORIE).value = categorie
        self.ws.cell(row=row_idx, column=COL_SOUS_CATEGORIE).value = sous_categorie
        self.ws.cell(row=row_idx, column=COL_POIDS).value = poids

        # Sauvegarde du fichier
        try:
            self.wb.save(self.book_path)
            messagebox.showinfo(
                "Création",
                f"Le carton avec le code-barres {barcode} a été ajouté à l'Excel."
            )
            self.reset_edit_form()
        except Exception as e:
            messagebox.showerror(
                "Erreur",
                f"Échec de la sauvegarde, le fichier Excel est probablement ouvert :\n{e}"
            )

        # Génération de l'image de code-barres pour impression
        try:
            img_path = save_barcode_image(barcode)
            # Optionnel : message d’info
            messagebox.showinfo(
                "Code-barres généré",
                f"Image du code-barres créée :\n{img_path}"
            )
        except Exception as e:
            messagebox.showerror(
                "Erreur image code-barres",
                f"Impossible de générer l'image du code-barres :\n{e}"
            )
            # on continue quand même pour l'Excel

    def on_search(self):
            if not self.ws:
                messagebox.showwarning("Excel", "Le fichier Excel n'est pas chargé.")
                return
            barcode = self.ent_barcode.get().strip()
            if not barcode:
                messagebox.showwarning("Saisie", "Entre un code-barres.")
                return
            row = find_row_by_barcode(self.ws, barcode)
            if row is None:
                messagebox.showerror("Recherche", "Code-barres introuvable.")
                return
            self.current_row = row
            data = read_row(self.ws, row)
            for k, v in data.items():
                self.var_infos[k].set("" if v is None else str(v))
            cur_dest = data["destination du carton"] or ""
            self.combo_dest.set(cur_dest if cur_dest in Lieu else PLACEHOLDER_stock)
            self.btn_save.configure(state="normal")

    def on_save(self):
            if self.current_row is None:
                return
            new_dest = self.combo_dest.get().strip()
            if not new_dest or new_dest == PLACEHOLDER_stock:
                if messagebox.askyesno("Sauvegarde", "Aucune nouvelle destination sélectionnée.\nSauvegarder quand même ?"):
                    self.try_save()
                return
            write_destination(self.ws, self.current_row, new_dest)
            self.var_infos["destination du carton"].set(new_dest)
            self.try_save()

    def try_save(self):
            try:
                self.wb.save(self.book_path)
                messagebox.showinfo("Sauvegarde", "Fichier Excel sauvegardé avec succès.")
                # prêt pour le scan suivant
                self.reset_form()
            except Exception as e:
                messagebox.showerror("Erreur", f"Échec de la sauvegarde, le fichier excel est probablement ouvert sur votre ordinateur, veuillez le fermer pour sauvegarder:\n{e}")

    def reset_form(self):
            self.ent_barcode.delete(0, tk.END)
            for v in self.var_infos.values():
                v.set("")
            self.combo_dest.set(PLACEHOLDER_stock)
            self.current_row = None
            self.btn_save.configure(state="disabled")

            # Prêt pour un nouveau scan
            self.focus_barcode_entry()

    def on_close(self):
            if self.wb and self.book_path:
                try:
                    self.wb.save(self.book_path)
                except Exception:
                    pass
            self.destroy()


if __name__ == "__main__":
    App().mainloop()



