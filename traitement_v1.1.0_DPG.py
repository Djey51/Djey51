"""
Nomenclatures SFP - Outil de traitement
=======================================

Deux fonctions :
  1. Conversion : chaque fichier texte de nomenclature (.txt tabulé) devient un classeur Excel.
  2. Globalisation : les classeurs d'un dossier sont regroupés dans un classeur unique,
     avec un onglet par type de nomenclature.

Organisation du fichier :
  - CONFIGURATION       : chemins, constantes, couleurs
  - LOGIQUE MÉTIER      : NomenclatureProcessor (aucune dépendance à l'interface)
  - INTERFACE GRAPHIQUE : polices, thèmes, fenêtre (NomenclatureApp)

Dépendances : pandas, openpyxl, dearpygui (>= 1.9)
"""

from __future__ import annotations

import logging
import math
import os
import re
import sys
import threading
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path

import dearpygui.dearpygui as dpg
import pandas as pd


# ==============================================================================
# CONFIGURATION
# ==============================================================================

APP_NOM = "Nomenclatures SFP"
APP_SOUS_TITRE = "Outil de traitement"
APP_VERSION = "v1.1.0"

DOSSIER_APP = Path(__file__).resolve().parent
DOSSIER_RSC = DOSSIER_APP / "rsc"
CHEMIN_LOGO = DOSSIER_RSC / "pict" / "Full_logo_ArianGroup_alpha_reduit.png"
CHEMIN_ICONE = DOSSIER_RSC / "icon" / "Image_CatiaPID2__.ico"

# Mot-clé présent dans le nom du fichier -> type de nomenclature.
# L'ordre compte : le premier mot-clé trouvé l'emporte.
TYPES_FICHIER = {
    "EQUIPEMENT": "EQUIPEMENTS",
    "LIGNE": "LIGNES_TUYAUTERIE",
    "ACTIF": "ORGANES_ACTIF",
    "PASSIF": "ORGANES_PASSIF",
    "MESURE": "ORGANES_MESURE",
}

# Mot-clé présent dans le nom du fichier -> onglet du classeur global.
ONGLETS_GLOBAUX = {
    "EQUIPEMENT": "EQUIPEMENTS",
    "LIGNE": "LIGNES_TUYAUTERIES",
    "ACTIF": "ORGANES_ACTIFS",
    "MESURE": "ORGANES_MESURES",
    "PASSIF": "ORGANES_PASSIFS",
}

# Types pour lesquels la colonne RNUM est recalculée (sequence number).
TYPES_AVEC_RNUM = {"LIGNES_TUYAUTERIE", "ORGANES_ACTIF", "ORGANES_PASSIF"}

MOTIF_SFP = r"(SFP\d{2})"          # ex : SFP12
LARGEUR_COLONNE_MAX = 60           # largeur max d'une colonne Excel (caractères)

# Journal dans la console ET dans un fichier à côté de l'exécutable : indispensable une fois
# compilé sans console (Nuitka --windows-console-mode=disable), sinon les erreurs sont invisibles.
CHEMIN_JOURNAL = Path(sys.argv[0]).resolve().with_suffix(".log")
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.StreamHandler(), logging.FileHandler(CHEMIN_JOURNAL, encoding="utf-8")],
)
log = logging.getLogger("nomenclatures")


# ==============================================================================
# LOGIQUE MÉTIER
# ==============================================================================

class NomenclatureProcessor:
    """Conversion et globalisation des nomenclatures. Indépendant de l'interface."""

    # ------------------------------------------------------------------ détection

    @staticmethod
    def detecter_type_fichier(nom_fichier: str) -> str | None:
        """Type de nomenclature déduit du nom du fichier (équivalent du Select Case VBA)."""
        nom = nom_fichier.upper()
        return next((type_ for mot, type_ in TYPES_FICHIER.items() if mot in nom), None)

    # ------------------------------------------------------------- règles métier

    @staticmethod
    def extraire_sequence_number(contenu, type_fichier: str):
        """
        Isole le "sequence number" d'un repère (XL_CalculeSequenceNumber / ...BIS).
        Les valeurs non textuelles ou trop courtes sont renvoyées telles quelles.
        """
        if not isinstance(contenu, str) or len(contenu) <= 3:
            return contenu

        if type_fichier == "LIGNES_TUYAUTERIE":
            # Ex : '1/2" RF 1234 ...' ou '50x...ABC123'
            texte = contenu.split("/", 1)[1] if "/" in contenu else contenu  # diamètre en pouces
            texte = texte.lstrip("0123456789x").lstrip()  # diamètre numérique + 'x'
            texte = re.sub(r"^\D+", "", texte)             # préfixe alphabétique
            chiffres = re.match(r"\d+", texte)
            return chiffres.group(0) if chiffres else texte

        # Organes / équipements. Ex : 'RTYP 1234/A' ou 'RF 1234 TP'
        texte = contenu.split("/")[0]       # indice '/A'
        texte = texte.split(" TP")[0]       # indice ' TP' (édition 10)
        return texte.rstrip().split(" ")[-1]  # préfixe alpha (RTYP, RF...) : dernier mot

    @staticmethod
    def extraire_pression_bar(contenu_ligne) -> str | None:
        """Renvoie la pression 'xxbar' placée en fin de libellé de ligne, sinon None."""
        if not isinstance(contenu_ligne, str):
            return None
        texte = contenu_ligne.strip()
        if len(texte) < 4 or not texte.lower().endswith("bar") or " " not in texte:
            return None
        return texte.rsplit(" ", 1)[1]

    @staticmethod
    def extraire_sfp(df: pd.DataFrame) -> str | None:
        """Première référence SFPnn trouvée dans le tableau (TraitementCommun_SFP)."""
        for colonne in df.columns:
            trouves = (df[colonne].dropna().astype(str)
                       .str.extract(MOTIF_SFP, flags=re.IGNORECASE, expand=False)
                       .dropna())
            if not trouves.empty:
                return trouves.iloc[0]
        return None

    # ------------------------------------------------------------------ conversion

    def traiter_fichier_unique(self, chemin_fichier, dossier_sortie) -> Path:
        """Convertit un fichier .txt de nomenclature en classeur .xlsx. Renvoie le chemin créé."""
        chemin_fichier = Path(chemin_fichier)
        type_fichier = self.detecter_type_fichier(chemin_fichier.name)
        if type_fichier is None:
            raise ValueError(f"Type de fichier inconnu : {chemin_fichier.name}")

        df = self._lire_fichier_texte(chemin_fichier)
        df = self._nettoyer(df)
        df = self._ajouter_sfp(df)
        df = self._appliquer_regles_metier(df, type_fichier)

        if "LOC" in df.columns:
            df = df.sort_values("LOC", na_position="last")
        df = df.drop_duplicates().reset_index(drop=True)

        chemin_final = Path(dossier_sortie) / f"{chemin_fichier.stem}.xlsx"
        _ecrire_excel({chemin_fichier.stem: df}, chemin_final)
        log.info("%s -> %s (%d lignes)", chemin_fichier.name, chemin_final.name, len(df))
        return chemin_final

    @staticmethod
    def _lire_fichier_texte(chemin: Path) -> pd.DataFrame:
        """Lecture du .txt tabulé : 1re ligne = titre, 2e ligne = en-têtes."""
        options = dict(sep="\t", dtype=str, engine="python", encoding="cp1252",
                       on_bad_lines="skip", skipinitialspace=True)
        try:
            return pd.read_csv(chemin, header=0, skiprows=1, **options)
        except (pd.errors.ParserError, pd.errors.EmptyDataError, ValueError) as exc:
            log.warning("%s : lecture sans en-tête (%s)", chemin.name, exc)
            return pd.read_csv(chemin, header=None, **options)

    @staticmethod
    def _nettoyer(df: pd.DataFrame) -> pd.DataFrame:
        """Nettoyage commun (TraitementCommun)."""
        df = df.replace(r"[\x00-\x1F]", "", regex=True)            # caractères de contrôle
        if df.shape[1] > 0 and df.iloc[:, -1].isna().all():        # colonne fantôme due à la
            df = df.iloc[:, :-1]                                   # tabulation de fin de ligne
        df = df.replace("<Non valué>", "", regex=True)
        df = df.replace(r"^\s*\*+\s*$", "", regex=True)            # cellules '*****'
        return df

    def _ajouter_sfp(self, df: pd.DataFrame) -> pd.DataFrame:
        """Ajoute la colonne SFP et retire les lignes parasites (sans LOC / LIGNE)."""
        ref_sfp = self.extraire_sfp(df)
        if not ref_sfp:
            return df
        df = df.assign(SFP=ref_sfp)
        for colonne in ("LOC", "LIGNE"):
            if colonne in df.columns:
                df = df[df[colonne] != ""]
        return df.copy()

    def _appliquer_regles_metier(self, df: pd.DataFrame, type_fichier: str) -> pd.DataFrame:
        if type_fichier in TYPES_AVEC_RNUM:
            col_rnum = _trouver_colonne(df, "RNUM")
            if col_rnum:
                df[col_rnum] = df[col_rnum].apply(self.extraire_sequence_number, args=(type_fichier,))

        if type_fichier == "LIGNES_TUYAUTERIE":
            # CLA vide -> pression 'xxbar' lue en fin de libellé de LIGNE
            col_ligne, col_cla = _trouver_colonne(df, "LIGNE"), _trouver_colonne(df, "CLA")
            if col_ligne and col_cla:
                vide = df[col_cla].isna() | (df[col_cla] == "")
                df.loc[vide, col_cla] = df.loc[vide, col_ligne].apply(self.extraire_pression_bar)
        return df

    # --------------------------------------------------------------- globalisation

    def globaliser_dossiers(self, dossier_source, dossier_sortie, nom_global: str) -> Path:
        """Regroupe les .xlsx du dossier dans <nom_global>.xlsx (un onglet par type)."""
        chemin_sortie = (Path(dossier_sortie) / f"{nom_global}.xlsx").resolve()
        fichiers = [
            f for f in sorted(Path(dossier_source).glob("*.xlsx"))
            if not f.name.startswith("~$")          # fichiers verrous d'Excel
            and f.resolve() != chemin_sortie        # ne pas réintégrer le résultat précédent
        ]
        if not fichiers:
            raise FileNotFoundError("Aucun fichier .xlsx trouvé pour la globalisation.")

        par_onglet: dict[str, list[pd.DataFrame]] = {onglet: [] for onglet in ONGLETS_GLOBAUX.values()}
        for fichier in fichiers:
            nom = fichier.name.upper()
            onglet = next((o for mot, o in ONGLETS_GLOBAUX.items() if mot in nom), None)
            if onglet is None:
                continue
            try:
                df = pd.read_excel(fichier, sheet_name=0, dtype=str)
            except Exception as exc:  # fichier ouvert, corrompu...
                log.warning("%s ignoré : %s", fichier.name, exc)
                continue
            if not df.empty:
                par_onglet[onglet].append(df)

        _ecrire_excel(
            {onglet: pd.concat(dfs, ignore_index=True) if dfs else pd.DataFrame()
             for onglet, dfs in par_onglet.items()},
            chemin_sortie,
        )
        return chemin_sortie


def _trouver_colonne(df: pd.DataFrame, mot: str):
    """Première colonne dont le nom contient `mot` (insensible à la casse)."""
    return next((c for c in df.columns if mot in str(c).upper()), None)


def _ecrire_excel(feuilles: dict[str, pd.DataFrame], chemin: Path) -> None:
    """Écrit un classeur (une feuille par entrée) et ajuste la largeur des colonnes."""
    with pd.ExcelWriter(chemin, engine="openpyxl") as writer:
        for nom, df in feuilles.items():
            nom_feuille = re.sub(r"[\[\]:*?/\\]", "_", nom)[:31] or "Feuille1"
            df.to_excel(writer, sheet_name=nom_feuille, index=False)
            for colonne in writer.sheets[nom_feuille].columns:
                longueur = max((len(str(c.value)) for c in colonne if c.value is not None), default=0)
                writer.sheets[nom_feuille].column_dimensions[colonne[0].column_letter].width = \
                    min(longueur + 2, LARGEUR_COLONNE_MAX)


# ==============================================================================
# INTERFACE GRAPHIQUE - STYLE
# ==============================================================================

class Couleurs:
    """Palette claire inspirée des interfaces web modernes."""
    FOND = (241, 243, 247)
    CARTE = (255, 255, 255)
    BORDURE = (225, 229, 236)
    CHAMP = (248, 249, 251)

    EN_TETE = (30, 31, 46)
    EN_TETE_TEXTE = (255, 255, 255)
    EN_TETE_TEXTE_DOUX = (165, 172, 194)

    TEXTE = (31, 41, 55)
    TEXTE_DOUX = (107, 114, 128)

    BLEU = (37, 99, 235)
    BLEU_SURVOL = (29, 78, 216)
    BLEU_ACTIF = (30, 64, 175)
    VERT = (34, 160, 70)
    ORANGE = (230, 135, 20)
    ROUGE = (220, 38, 38)
    DESACTIVE = (200, 205, 214)

    TRANSPARENT = (0, 0, 0, 0)


# État -> (libellé de la pastille, couleur)
STATUTS = {
    "pret": ("Prêt", Couleurs.VERT),
    "en_cours": ("En cours", Couleurs.ORANGE),
    "termine": ("Terminé", Couleurs.VERT),
    "erreur": ("Erreur", Couleurs.ROUGE),
}

# Type de message -> couleur du titre de la fenêtre modale
COULEURS_MESSAGE = {
    "info": Couleurs.BLEU,
    "succes": Couleurs.VERT,
    "attention": Couleurs.ORANGE,
    "erreur": Couleurs.ROUGE,
}


@dataclass
class Polices:
    normale: int | None = None
    petite: int | None = None
    grasse: int | None = None
    titre_carte: int | None = None
    titre: int | None = None


def charger_polices() -> Polices:
    """Segoe UI (Windows) en priorité, sinon Tahoma livrée dans rsc/fonts, sinon police par défaut."""
    dossier_windows = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    candidates = [
        (dossier_windows / "segoeui.ttf", dossier_windows / "segoeuib.ttf"),
        (DOSSIER_RSC / "fonts" / "tahoma.ttf", DOSSIER_RSC / "fonts" / "tahomabd.ttf"),
    ]
    for normale, grasse in candidates:
        if normale.exists() and grasse.exists():
            with dpg.font_registry():
                return Polices(
                    normale=dpg.add_font(str(normale), 16),
                    petite=dpg.add_font(str(normale), 14),
                    grasse=dpg.add_font(str(grasse), 16),
                    titre_carte=dpg.add_font(str(grasse), 19),
                    titre=dpg.add_font(str(grasse), 28),
                )
    log.warning("Aucune police trouvée : police par défaut de DearPyGui utilisée.")
    return Polices()


def rappel(action, *, avec_valeur: bool = False):
    """Adapte une action (souvent une méthode) en callback DearPyGui.

    DearPyGui compte les paramètres du callback pour savoir combien d'arguments lui passer.
    Une fois compilé avec Nuitka, il ne reconnaît plus les méthodes comme telles, se trompe
    dans ce compte, et l'appel échoue en silence : les boutons semblent inactifs.
    On lui donne donc toujours une simple fonction à 3 paramètres (sender, app_data,
    user_data), qui appelle l'action et journalise toute erreur.
    """
    def callback(sender=None, app_data=None, user_data=None):
        try:
            if avec_valeur:
                action(app_data)
            else:
                action()
        except Exception:
            log.exception("Erreur dans le callback %s", getattr(action, "__name__", action))
    return callback


def appliquer_police(item, police) -> None:
    """bind_item_font tolérant l'absence de police."""
    if police is not None:
        dpg.bind_item_font(item, police)


@dataclass
class Themes:
    global_: int
    fenetre: int
    en_tete: int
    corps: int
    carte: int
    pastille: int
    bouton_secondaire: int
    popup: int


def creer_themes() -> Themes:
    C, cat = Couleurs, dpg.mvThemeCat_Core

    def couleur(cible, valeur):
        dpg.add_theme_color(cible, valeur, category=cat)

    def style(cible, x, y=None):
        if y is None:
            dpg.add_theme_style(cible, x, category=cat)
        else:
            dpg.add_theme_style(cible, x, y, category=cat)

    # --- Thème global : fond clair, boutons bleus, coins arrondis
    with dpg.theme() as global_:
        with dpg.theme_component(dpg.mvAll):
            couleur(dpg.mvThemeCol_WindowBg, C.FOND)
            couleur(dpg.mvThemeCol_ChildBg, C.TRANSPARENT)
            couleur(dpg.mvThemeCol_PopupBg, C.CARTE)
            couleur(dpg.mvThemeCol_Border, C.BORDURE)
            couleur(dpg.mvThemeCol_BorderShadow, C.TRANSPARENT)
            couleur(dpg.mvThemeCol_Text, C.TEXTE)
            couleur(dpg.mvThemeCol_TextDisabled, C.TEXTE_DOUX)
            couleur(dpg.mvThemeCol_FrameBg, C.CHAMP)
            couleur(dpg.mvThemeCol_FrameBgHovered, C.CHAMP)
            couleur(dpg.mvThemeCol_FrameBgActive, C.CHAMP)
            couleur(dpg.mvThemeCol_Separator, C.BORDURE)
            couleur(dpg.mvThemeCol_Header, (232, 239, 253))
            couleur(dpg.mvThemeCol_HeaderHovered, (232, 239, 253))
            couleur(dpg.mvThemeCol_HeaderActive, (219, 231, 252))
            couleur(dpg.mvThemeCol_ModalWindowDimBg, (15, 23, 42, 90))
            couleur(dpg.mvThemeCol_ScrollbarBg, C.TRANSPARENT)
            style(dpg.mvStyleVar_WindowPadding, 20, 16)
            style(dpg.mvStyleVar_FrameRounding, 8)
            style(dpg.mvStyleVar_ChildRounding, 12)
            style(dpg.mvStyleVar_PopupRounding, 8)
            style(dpg.mvStyleVar_WindowRounding, 12)
            style(dpg.mvStyleVar_WindowBorderSize, 0)
            style(dpg.mvStyleVar_FrameBorderSize, 0)
            style(dpg.mvStyleVar_ChildBorderSize, 0)
            style(dpg.mvStyleVar_PopupBorderSize, 1)

        with dpg.theme_component(dpg.mvButton):
            couleur(dpg.mvThemeCol_Button, C.BLEU)
            couleur(dpg.mvThemeCol_ButtonHovered, C.BLEU_SURVOL)
            couleur(dpg.mvThemeCol_ButtonActive, C.BLEU_ACTIF)
            couleur(dpg.mvThemeCol_Text, (255, 255, 255))

        with dpg.theme_component(dpg.mvButton, enabled_state=False):
            couleur(dpg.mvThemeCol_Button, C.DESACTIVE)
            couleur(dpg.mvThemeCol_ButtonHovered, C.DESACTIVE)
            couleur(dpg.mvThemeCol_ButtonActive, C.DESACTIVE)
            couleur(dpg.mvThemeCol_Text, (255, 255, 255))

        with dpg.theme_component(dpg.mvInputText):
            style(dpg.mvStyleVar_FramePadding, 12, 8)
            couleur(dpg.mvThemeCol_Border, C.BORDURE)
            style(dpg.mvStyleVar_FrameBorderSize, 1)

    # --- Fenêtre principale : sans marge, l'en-tête touche les bords
    with dpg.theme() as fenetre:
        with dpg.theme_component(dpg.mvAll):
            style(dpg.mvStyleVar_WindowPadding, 0, 0)
            style(dpg.mvStyleVar_ItemSpacing, 0, 0)

    # --- Bandeau sombre du haut
    with dpg.theme() as en_tete:
        with dpg.theme_component(dpg.mvAll):
            couleur(dpg.mvThemeCol_ChildBg, C.EN_TETE)
            couleur(dpg.mvThemeCol_Text, C.EN_TETE_TEXTE)
            style(dpg.mvStyleVar_ChildRounding, 0)
            style(dpg.mvStyleVar_WindowPadding, 24, 13)
            style(dpg.mvStyleVar_ItemSpacing, 6, 0)
            style(dpg.mvStyleVar_CellPadding, 0, 0)
        with dpg.theme_component(dpg.mvButton):  # boutons de menu "texte seul"
            style(dpg.mvStyleVar_FramePadding, 12, 6)
            couleur(dpg.mvThemeCol_Button, C.TRANSPARENT)
            couleur(dpg.mvThemeCol_ButtonHovered, (255, 255, 255, 25))
            couleur(dpg.mvThemeCol_ButtonActive, (255, 255, 255, 45))
            couleur(dpg.mvThemeCol_Text, C.EN_TETE_TEXTE)

    # --- Zone de contenu
    with dpg.theme() as corps:
        with dpg.theme_component(dpg.mvAll):
            style(dpg.mvStyleVar_WindowPadding, 40, 24)
            style(dpg.mvStyleVar_ItemSpacing, 10, 4)

    # --- Carte blanche bordée
    with dpg.theme() as carte:
        with dpg.theme_component(dpg.mvAll):
            couleur(dpg.mvThemeCol_ChildBg, C.CARTE)
            style(dpg.mvStyleVar_ChildBorderSize, 1)
            style(dpg.mvStyleVar_ChildRounding, 14)
            style(dpg.mvStyleVar_WindowPadding, 28, 20)
            style(dpg.mvStyleVar_ItemSpacing, 10, 3)
            style(dpg.mvStyleVar_CellPadding, 0, 7)

    # --- Pastille de statut ("● Prêt")
    with dpg.theme() as pastille:
        with dpg.theme_component(dpg.mvAll):
            couleur(dpg.mvThemeCol_ChildBg, (250, 251, 252))
            style(dpg.mvStyleVar_ChildBorderSize, 1)
            style(dpg.mvStyleVar_ChildRounding, 19)
            style(dpg.mvStyleVar_WindowPadding, 16, 7)
            style(dpg.mvStyleVar_ItemSpacing, 6, 0)

    # --- Bouton secondaire (blanc bordé, type "Cancel")
    with dpg.theme() as bouton_secondaire:
        with dpg.theme_component(dpg.mvButton):
            couleur(dpg.mvThemeCol_Button, C.CARTE)
            couleur(dpg.mvThemeCol_ButtonHovered, (243, 244, 246))
            couleur(dpg.mvThemeCol_ButtonActive, (229, 231, 235))
            couleur(dpg.mvThemeCol_Text, C.TEXTE)
            couleur(dpg.mvThemeCol_Border, C.BORDURE)
            style(dpg.mvStyleVar_FrameBorderSize, 1)

    # --- Fenêtre modale de message
    with dpg.theme() as popup:
        with dpg.theme_component(dpg.mvAll):
            couleur(dpg.mvThemeCol_WindowBg, C.CARTE)
            style(dpg.mvStyleVar_WindowPadding, 26, 22)
            style(dpg.mvStyleVar_WindowBorderSize, 1)

    return Themes(global_, fenetre, en_tete, corps, carte, pastille, bouton_secondaire, popup)


# ==============================================================================
# INTERFACE GRAPHIQUE - DIALOGUES SYSTÈME
# ==============================================================================
# Sous Windows, on appelle directement les boîtes de dialogue de Windows (via ctypes).
# Pourquoi pas tkinter : une fois compilé avec Nuitka, tkinter doit embarquer Tcl/Tk et
# il est appelé depuis le thread des callbacks de DearPyGui, deux sources de pannes.
# Les appels Windows n'ont besoin de rien d'autre que Windows.
# Hors Windows (développement), on se rabat sur tkinter.

TITRE_DIALOGUE_FICHIERS = "Choix des fichiers -txt- de nomenclature"
TITRE_DIALOGUE_DOSSIER = "Choisir le dossier de nomenclatures"


if sys.platform == "win32":
    import ctypes
    from ctypes import wintypes

    class _OPENFILENAMEW(ctypes.Structure):
        _fields_ = [
            ("lStructSize", wintypes.DWORD), ("hwndOwner", wintypes.HWND),
            ("hInstance", wintypes.HINSTANCE), ("lpstrFilter", ctypes.c_wchar_p),
            ("lpstrCustomFilter", ctypes.c_wchar_p), ("nMaxCustFilter", wintypes.DWORD),
            ("nFilterIndex", wintypes.DWORD), ("lpstrFile", ctypes.c_wchar_p),
            ("nMaxFile", wintypes.DWORD), ("lpstrFileTitle", ctypes.c_wchar_p),
            ("nMaxFileTitle", wintypes.DWORD), ("lpstrInitialDir", ctypes.c_wchar_p),
            ("lpstrTitle", ctypes.c_wchar_p), ("Flags", wintypes.DWORD),
            ("nFileOffset", wintypes.WORD), ("nFileExtension", wintypes.WORD),
            ("lpstrDefExt", ctypes.c_wchar_p), ("lCustData", wintypes.LPARAM),
            ("lpfnHook", ctypes.c_void_p), ("lpTemplateName", ctypes.c_wchar_p),
            ("pvReserved", ctypes.c_void_p), ("dwReserved", wintypes.DWORD),
            ("FlagsEx", wintypes.DWORD),
        ]

    class _BROWSEINFOW(ctypes.Structure):
        _fields_ = [
            ("hwndOwner", wintypes.HWND), ("pidlRoot", ctypes.c_void_p),
            ("pszDisplayName", ctypes.c_wchar_p), ("lpszTitle", ctypes.c_wchar_p),
            ("ulFlags", wintypes.UINT), ("lpfn", ctypes.c_void_p),
            ("lParam", wintypes.LPARAM), ("iImage", ctypes.c_int),
        ]

    _comdlg32 = ctypes.WinDLL("comdlg32")
    _shell32 = ctypes.WinDLL("shell32")
    _ole32 = ctypes.WinDLL("ole32")
    _user32 = ctypes.WinDLL("user32")

    _comdlg32.GetOpenFileNameW.argtypes = [ctypes.POINTER(_OPENFILENAMEW)]
    _comdlg32.GetOpenFileNameW.restype = wintypes.BOOL
    _comdlg32.CommDlgExtendedError.restype = wintypes.DWORD
    _shell32.SHBrowseForFolderW.argtypes = [ctypes.POINTER(_BROWSEINFOW)]
    _shell32.SHBrowseForFolderW.restype = ctypes.c_void_p
    _shell32.SHGetPathFromIDListW.argtypes = [ctypes.c_void_p, ctypes.c_wchar_p]
    _shell32.SHGetPathFromIDListW.restype = wintypes.BOOL
    _ole32.CoTaskMemFree.argtypes = [ctypes.c_void_p]
    _user32.GetForegroundWindow.restype = wintypes.HWND

    def demander_fichiers_txt() -> list[str]:
        """Dialogue Windows "Ouvrir" avec sélection multiple."""
        OFN_EXPLORER, OFN_ALLOWMULTISELECT = 0x00080000, 0x00000200
        OFN_FILEMUSTEXIST, OFN_PATHMUSTEXIST, OFN_NOCHANGEDIR = 0x1000, 0x0800, 0x0008

        # Le filtre est une suite de chaînes séparées par \0 et terminée par \0\0.
        filtre = ctypes.create_unicode_buffer(
            "Fichiers texte (*.txt)\0*.txt\0Tous les fichiers (*.*)\0*.*\0\0")
        tampon = ctypes.create_unicode_buffer(65536)  # reçoit les chemins choisis

        ofn = _OPENFILENAMEW()
        ofn.lStructSize = ctypes.sizeof(_OPENFILENAMEW)
        ofn.hwndOwner = _user32.GetForegroundWindow()  # la fenêtre de l'application
        ofn.lpstrFilter = ctypes.cast(filtre, ctypes.c_wchar_p)
        ofn.nFilterIndex = 1
        ofn.lpstrFile = ctypes.cast(tampon, ctypes.c_wchar_p)
        ofn.nMaxFile = len(tampon)
        ofn.lpstrTitle = TITRE_DIALOGUE_FICHIERS
        ofn.Flags = (OFN_EXPLORER | OFN_ALLOWMULTISELECT | OFN_FILEMUSTEXIST
                     | OFN_PATHMUSTEXIST | OFN_NOCHANGEDIR)

        if not _comdlg32.GetOpenFileNameW(ctypes.byref(ofn)):
            code = _comdlg32.CommDlgExtendedError()
            if code:  # 0 = l'utilisateur a annulé
                raise OSError(f"Erreur de la boîte de dialogue Windows (code {code:#x})")
            return []

        # Résultat : "chemin_complet\0\0" pour un seul fichier,
        # ou "dossier\0fichier1\0fichier2\0\0" pour plusieurs.
        morceaux = tampon[:].split("\0\0", 1)[0].split("\0")
        if len(morceaux) == 1:
            return morceaux
        dossier, *noms = morceaux
        return [os.path.join(dossier, nom) for nom in noms]

    # --- Choix de dossier : explorateur Windows moderne (IFileOpenDialog, objet COM) ---
    # Il possède une barre d'adresse où l'on peut coller un chemin.
    # ctypes ne connaît pas COM : on appelle les méthodes par leur numéro dans la
    # "vtable" (table des fonctions de l'objet), dans l'ordre défini par Windows.

    class _GUID(ctypes.Structure):
        _fields_ = [("Data1", wintypes.DWORD), ("Data2", wintypes.WORD),
                    ("Data3", wintypes.WORD), ("Data4", ctypes.c_ubyte * 8)]

    def _guid(texte: str) -> _GUID:
        guid = _GUID()
        _ole32.CLSIDFromString(texte, ctypes.byref(guid))
        return guid

    def _methode_com(objet, index, *argtypes):
        """Méthode n° `index` d'un objet COM, renvoyant un HRESULT (0 = succès)."""
        vtable = ctypes.cast(objet, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p))).contents
        prototype = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p, *argtypes)
        return lambda *args: prototype(vtable[index])(objet, *args)

    _ole32.CLSIDFromString.argtypes = [ctypes.c_wchar_p, ctypes.c_void_p]
    _ole32.CoCreateInstance.argtypes = [ctypes.c_void_p, ctypes.c_void_p, wintypes.DWORD,
                                        ctypes.c_void_p, ctypes.c_void_p]
    _ole32.CoInitializeEx.argtypes = [ctypes.c_void_p, wintypes.DWORD]
    _ole32.CoUninitialize.argtypes = []

    CLSID_FILE_OPEN_DIALOG = "{DC1C5A9C-E88A-4DDE-A5A1-60F82A20AEF7}"
    IID_IFILE_OPEN_DIALOG = "{D57C7288-D4AD-4768-BE02-9D969532D960}"
    # Numéros des méthodes utilisées dans la vtable
    VT_RELEASE, VT_SHOW, VT_SET_OPTIONS, VT_GET_OPTIONS = 2, 3, 9, 10
    VT_SET_TITLE, VT_GET_RESULT = 17, 20
    VT_ITEM_GET_DISPLAY_NAME = 5                     # méthode de l'élément choisi (IShellItem)
    FOS_PICKFOLDERS, FOS_FORCEFILESYSTEM = 0x20, 0x40
    SIGDN_FILESYSPATH = 0x80058000
    HRESULT_ANNULE = ctypes.c_long(0x800704C7).value  # l'utilisateur a cliqué sur Annuler

    def _demander_dossier_moderne() -> str:
        dialogue = ctypes.c_void_p()
        hr = _ole32.CoCreateInstance(ctypes.byref(_guid(CLSID_FILE_OPEN_DIALOG)), None,
                                     1,  # CLSCTX_INPROC_SERVER
                                     ctypes.byref(_guid(IID_IFILE_OPEN_DIALOG)),
                                     ctypes.byref(dialogue))
        if hr != 0:
            raise OSError(f"Création de l'explorateur impossible (HRESULT {hr & 0xFFFFFFFF:#x})")
        try:
            options = wintypes.DWORD()
            _methode_com(dialogue, VT_GET_OPTIONS, ctypes.POINTER(wintypes.DWORD))(ctypes.byref(options))
            _methode_com(dialogue, VT_SET_OPTIONS, wintypes.DWORD)(
                options.value | FOS_PICKFOLDERS | FOS_FORCEFILESYSTEM)
            _methode_com(dialogue, VT_SET_TITLE, ctypes.c_wchar_p)(TITRE_DIALOGUE_DOSSIER)

            hr = _methode_com(dialogue, VT_SHOW, wintypes.HWND)(_user32.GetForegroundWindow())
            if hr == HRESULT_ANNULE:
                return ""
            if hr != 0:
                raise OSError(f"Explorateur en échec (HRESULT {hr & 0xFFFFFFFF:#x})")

            element = ctypes.c_void_p()
            hr = _methode_com(dialogue, VT_GET_RESULT, ctypes.c_void_p)(ctypes.byref(element))
            if hr != 0 or not element.value:
                raise OSError(f"Dossier choisi illisible (HRESULT {hr & 0xFFFFFFFF:#x})")
            try:
                texte = ctypes.c_void_p()
                _methode_com(element, VT_ITEM_GET_DISPLAY_NAME, wintypes.DWORD, ctypes.c_void_p)(
                    SIGDN_FILESYSPATH, ctypes.byref(texte))
                try:
                    return ctypes.wstring_at(texte.value) if texte.value else ""
                finally:
                    _ole32.CoTaskMemFree(texte)
            finally:
                _methode_com(element, VT_RELEASE)()
        finally:
            _methode_com(dialogue, VT_RELEASE)()

    def _demander_dossier_ancien() -> str:
        """Ancienne boîte "arborescence" : secours si l'explorateur moderne échoue."""
        BIF_RETURNONLYFSDIRS, BIF_NEWDIALOGSTYLE, BIF_EDITBOX = 0x0001, 0x0040, 0x0010
        nom_affiche = ctypes.create_unicode_buffer(260)
        infos = _BROWSEINFOW()
        infos.hwndOwner = _user32.GetForegroundWindow()
        infos.pszDisplayName = ctypes.cast(nom_affiche, ctypes.c_wchar_p)
        infos.lpszTitle = TITRE_DIALOGUE_DOSSIER
        infos.ulFlags = BIF_RETURNONLYFSDIRS | BIF_NEWDIALOGSTYLE | BIF_EDITBOX

        pidl = _shell32.SHBrowseForFolderW(ctypes.byref(infos))
        if not pidl:  # annulé
            return ""
        try:
            chemin = ctypes.create_unicode_buffer(32768)
            return chemin.value if _shell32.SHGetPathFromIDListW(pidl, chemin) else ""
        finally:
            _ole32.CoTaskMemFree(pidl)

    def _dans_thread_sta(fonction):
        """Exécute `fonction` dans un thread COM "STA", comme l'exigent les dialogues
        de l'explorateur (le thread des callbacks DearPyGui ne l'est pas forcément)."""
        resultat, erreur = [None], [None]

        def executer():
            _ole32.CoInitializeEx(None, 0x2)  # COINIT_APARTMENTTHREADED
            try:
                resultat[0] = fonction()
            except Exception as exc:
                erreur[0] = exc
            finally:
                _ole32.CoUninitialize()

        thread = threading.Thread(target=executer, daemon=True)
        thread.start()
        thread.join()
        if erreur[0] is not None:
            raise erreur[0]
        return resultat[0]

    def demander_dossier() -> str:
        """Choix de dossier : explorateur moderne, ou ancienne boîte en secours."""
        try:
            return _dans_thread_sta(_demander_dossier_moderne)
        except Exception:
            log.exception("Explorateur moderne indisponible, ancienne boîte utilisée")
            return _dans_thread_sta(_demander_dossier_ancien)

else:
    def _dialogue_tk(fonction, **options):
        """Dialogue tkinter au premier plan, sans fenêtre tkinter visible."""
        import tkinter as tk  # importé seulement hors Windows
        racine = tk.Tk()
        racine.withdraw()
        racine.attributes("-topmost", True)
        try:
            return fonction(parent=racine, **options)
        finally:
            racine.destroy()

    def demander_fichiers_txt() -> list[str]:
        from tkinter import filedialog
        fichiers = _dialogue_tk(filedialog.askopenfilenames, title=TITRE_DIALOGUE_FICHIERS,
                                filetypes=[("Fichiers texte", "*.txt"), ("Tous les fichiers", "*.*")])
        return list(fichiers or [])

    def demander_dossier() -> str:
        from tkinter import filedialog
        return _dialogue_tk(filedialog.askdirectory, title=TITRE_DIALOGUE_DOSSIER) or ""


# ==============================================================================
# INTERFACE GRAPHIQUE - APPLICATION
# ==============================================================================

class NomenclatureApp:
    LARGEUR, HAUTEUR = 860, 800
    LARGEUR_POPUP = 440
    BOUTONS_ACTION = ("btn_fichiers", "btn_traiter", "btn_dossier", "btn_globaliser")

    def __init__(self):
        self.processor = NomenclatureProcessor()
        self.fichiers: list[str] = []
        self.dossier_source = ""
        self.occupe = False
        self.polices = Polices()
        self.themes: Themes | None = None

    # ------------------------------------------------------------------ démarrage

    def lancer(self) -> None:
        dpg.create_context()
        self.polices = charger_polices()
        self.themes = creer_themes()
        dpg.bind_theme(self.themes.global_)
        if self.polices.normale is not None:
            dpg.bind_font(self.polices.normale)

        icone = str(CHEMIN_ICONE) if CHEMIN_ICONE.exists() else ""
        dpg.create_viewport(title=f"{APP_NOM} - {APP_SOUS_TITRE}",
                            width=self.LARGEUR, height=self.HAUTEUR, resizable=False,
                            small_icon=icone, large_icon=icone,
                            clear_color=Couleurs.FOND)

        self._charger_logo()
        self._construire_fenetre_principale()
        self._construire_popup()

        dpg.setup_dearpygui()
        dpg.show_viewport()
        dpg.set_primary_window("fenetre_principale", True)
        dpg.start_dearpygui()
        dpg.destroy_context()

    def _charger_logo(self) -> None:
        image = dpg.load_image(str(CHEMIN_LOGO)) if CHEMIN_LOGO.exists() else None
        if image is None:
            log.warning("Logo introuvable : %s", CHEMIN_LOGO)
            return
        largeur, hauteur, _, donnees = image
        with dpg.texture_registry():
            dpg.add_static_texture(width=largeur, height=hauteur, default_value=donnees, tag="texture_logo")

    # ---------------------------------------------------------- briques de mise en page

    def _texte(self, texte, police=None, couleur=None, **options):
        if couleur is not None:
            options["color"] = couleur
        item = dpg.add_text(texte, **options)
        appliquer_police(item, police)
        return item

    def _bouton(self, libelle, callback, tag, secondaire=False, largeur=-1):
        item = dpg.add_button(label=libelle, callback=rappel(callback), tag=tag, width=largeur, height=38)
        appliquer_police(item, self.polices.grasse)
        if secondaire:
            dpg.bind_item_theme(item, self.themes.bouton_secondaire)
        return item

    @contextmanager
    def _deux_colonnes(self, largeur_droite: int):
        """Ligne à deux cellules : gauche extensible, droite de largeur fixe.
        Le bloc `with` doit créer exactement deux éléments (un par cellule)."""
        with dpg.table(header_row=False):
            dpg.add_table_column(width_stretch=True)
            dpg.add_table_column(width_fixed=True, init_width_or_weight=largeur_droite)
            with dpg.table_row():
                yield

    @contextmanager
    def _carte(self, titre: str, description: str):
        with dpg.child_window(border=True, auto_resize_y=True, no_scrollbar=True,
                              always_use_window_padding=True) as carte:
            dpg.bind_item_theme(carte, self.themes.carte)
            self._texte(titre, police=self.polices.titre_carte)
            self._texte(description, couleur=Couleurs.TEXTE_DOUX)
            dpg.add_spacer(height=6)
            dpg.add_separator()
            dpg.add_spacer(height=2)
            yield carte

    def _option(self, libelle: str, legende: str, tag_legende=None):
        """Cellule gauche d'une ligne d'option : libellé + légende grise."""
        with dpg.group():
            self._texte(libelle)
            options = {"tag": tag_legende} if tag_legende else {}
            self._texte(legende, police=self.polices.petite, couleur=Couleurs.TEXTE_DOUX, **options)

    # ------------------------------------------------------------- fenêtre principale

    def _construire_fenetre_principale(self) -> None:
        with dpg.window(tag="fenetre_principale"):
            dpg.bind_item_theme("fenetre_principale", self.themes.fenetre)
            self._construire_en_tete()
            with dpg.child_window(border=True, always_use_window_padding=True) as corps:
                dpg.bind_item_theme(corps, self.themes.corps)
                self._construire_titre()
                dpg.add_spacer(height=10)
                self._construire_carte_traitement()
                dpg.add_spacer(height=10)
                self._construire_carte_globalisation()
                dpg.add_spacer(height=6)
                self._construire_pied()

    def _construire_en_tete(self) -> None:
        with dpg.child_window(height=78, border=True, no_scrollbar=True,
                              always_use_window_padding=True) as en_tete:
            dpg.bind_item_theme(en_tete, self.themes.en_tete)
            with dpg.table(header_row=False):
                dpg.add_table_column(width_fixed=True, init_width_or_weight=60)
                dpg.add_table_column(width_stretch=True)
                dpg.add_table_column(width_fixed=True, init_width_or_weight=170)
                with dpg.table_row():
                    self._dessiner_icone_engrenage(taille=46)
                    with dpg.group():
                        dpg.add_spacer(height=3)
                        self._texte(APP_NOM, police=self.polices.titre_carte)
                        self._texte(APP_SOUS_TITRE, police=self.polices.petite,
                                    couleur=Couleurs.EN_TETE_TEXTE_DOUX)
                    with dpg.group():
                        dpg.add_spacer(height=5)
                        with dpg.group(horizontal=True):
                            self._menu("Fichier", [
                                ("Sélectionner des fichiers .txt...", self._choisir_fichiers),
                                ("Choisir le dossier source...", self._choisir_dossier),
                                None,
                                ("Quitter", dpg.stop_dearpygui),
                            ])
                            self._menu("Aide", [("À propos", self._afficher_a_propos)])

    def _menu(self, libelle, entrees) -> None:
        """Bouton du bandeau ouvrant une liste déroulante. `None` = séparateur."""
        bouton = dpg.add_button(label=libelle, height=34)
        appliquer_police(bouton, self.polices.normale)
        with dpg.popup(bouton, mousebutton=dpg.mvMouseButton_Left):
            for entree in entrees:
                if entree is None:
                    dpg.add_separator()
                else:
                    dpg.add_menu_item(label=entree[0], callback=rappel(entree[1]))

    def _dessiner_icone_engrenage(self, taille: int) -> None:
        """Carré bleu arrondi contenant un engrenage stylisé."""
        blanc, centre = (255, 255, 255), taille / 2
        with dpg.drawlist(width=taille, height=taille):
            dpg.draw_rectangle((0, 0), (taille, taille), color=Couleurs.BLEU,
                               fill=Couleurs.BLEU, rounding=10)
            for i in range(8):  # dents
                angle = i * math.pi / 4
                interieur = (centre + 8 * math.cos(angle), centre + 8 * math.sin(angle))
                exterieur = (centre + 13 * math.cos(angle), centre + 13 * math.sin(angle))
                dpg.draw_line(interieur, exterieur, color=blanc, thickness=4)
            dpg.draw_circle((centre, centre), 8, color=blanc, thickness=3)

    def _construire_titre(self) -> None:
        with self._deux_colonnes(largeur_droite=140):
            with dpg.group():
                self._texte(APP_NOM, police=self.polices.titre)
                self._texte("Conversion des nomenclatures texte en Excel, puis regroupement.",
                            couleur=Couleurs.TEXTE_DOUX)
            with dpg.group():
                dpg.add_spacer(height=6)
                with dpg.child_window(width=130, height=36, border=True, no_scrollbar=True,
                                      always_use_window_padding=True) as pastille:
                    dpg.bind_item_theme(pastille, self.themes.pastille)
                    with dpg.group(horizontal=True):
                        with dpg.drawlist(width=10, height=20):
                            dpg.draw_circle((5, 12), 5, color=Couleurs.VERT, fill=Couleurs.VERT,
                                            tag="statut_point")
                        self._texte("Prêt", tag="statut_libelle")

    def _construire_carte_traitement(self) -> None:
        with self._carte("Traitement des fichiers texte",
                         "Étapes 1 et 2 : conversion des nomenclatures .txt en classeurs .xlsx."):
            with self._deux_colonnes(largeur_droite=200):
                self._option("Fichiers de nomenclature", "Aucun fichier sélectionné",
                             tag_legende="legende_fichiers")
                self._bouton("Parcourir...", self._choisir_fichiers, "btn_fichiers", secondaire=True)
            with dpg.tooltip("legende_fichiers"):
                dpg.add_text("Aucun fichier sélectionné", tag="liste_fichiers")

            with self._deux_colonnes(largeur_droite=200):
                self._option("Conversion .txt -> .xlsx",
                             "Un classeur est créé à côté de chaque fichier texte.")
                self._bouton("Lancer le traitement", self._lancer_traitement, "btn_traiter")

    def _construire_carte_globalisation(self) -> None:
        with self._carte("Globalisation",
                         "Étape 3 : regroupement des .xlsx d'un dossier, un onglet par type."):
            with self._deux_colonnes(largeur_droite=200):
                with dpg.group():
                    self._texte("Dossier source")
                    dpg.add_input_text(tag="champ_dossier", width=-20,
                                       hint="Collez un chemin ou cliquez sur Parcourir...",
                                       callback=rappel(self._dossier_saisi, avec_valeur=True))
                with dpg.group():
                    dpg.add_spacer(height=20)
                    self._bouton("Parcourir...", self._choisir_dossier, "btn_dossier", secondaire=True)

            with self._deux_colonnes(largeur_droite=200):
                self._option("Classeur global",
                             "Créé dans le dossier source, sous le nom du dossier.")
                self._bouton("Lancer la globalisation", self._lancer_globalisation, "btn_globaliser")

    def _construire_pied(self) -> None:
        with self._deux_colonnes(largeur_droite=190):
            with dpg.group():
                dpg.add_spacer(height=4)
                self._texte("Sélectionnez des fichiers pour commencer.", police=self.polices.petite,
                            couleur=Couleurs.TEXTE_DOUX, tag="message_pied", wrap=560)
            with dpg.group(horizontal=True):
                self._texte(APP_VERSION, police=self.polices.grasse, couleur=Couleurs.BLEU)
                if dpg.does_item_exist("texture_logo"):
                    dpg.add_image("texture_logo", width=114, height=20)

    def _construire_popup(self) -> None:
        with dpg.window(tag="popup", modal=True, show=False, no_title_bar=True, no_resize=True,
                        no_move=True, autosize=True, width=self.LARGEUR_POPUP):
            self._texte("", police=self.polices.titre_carte, tag="popup_titre")
            dpg.add_spacer(height=2)
            dpg.add_text("", tag="popup_message", wrap=self.LARGEUR_POPUP - 60)
            dpg.add_spacer(height=12)
            self._bouton("OK", lambda: dpg.configure_item("popup", show=False), "popup_ok", largeur=110)
        dpg.bind_item_theme("popup", self.themes.popup)

    # ------------------------------------------------------------------ affichage d'état

    def _statut(self, etat: str, message: str) -> None:
        """Met à jour la pastille (haut à droite) et le message de bas de page."""
        libelle, couleur = STATUTS[etat]
        dpg.set_value("statut_libelle", libelle)
        dpg.configure_item("statut_point", color=couleur, fill=couleur)
        dpg.set_value("message_pied", message)

    def _message(self, type_: str, titre: str, texte: str) -> None:
        """Affiche la fenêtre modale centrée."""
        dpg.configure_item("popup_titre", default_value=titre, color=COULEURS_MESSAGE[type_])
        dpg.set_value("popup_message", texte)
        x = (dpg.get_viewport_client_width() - self.LARGEUR_POPUP) // 2
        y = dpg.get_viewport_client_height() // 3
        dpg.configure_item("popup", show=True, pos=(max(x, 0), y))

    def _verrouiller(self, occupe: bool) -> None:
        """Désactive les boutons pendant un traitement pour éviter les doubles clics."""
        self.occupe = occupe
        for tag in self.BOUTONS_ACTION:
            dpg.configure_item(tag, enabled=not occupe)

    # ------------------------------------------------------------------ callbacks

    def _choisir_fichiers(self) -> None:
        if self.occupe:
            return
        fichiers = self._ouvrir_dialogue(demander_fichiers_txt)
        if not fichiers:
            return
        self.fichiers = fichiers
        noms = [Path(f).name for f in fichiers]
        dpg.set_value("legende_fichiers", f"{len(noms)} fichier(s) sélectionné(s) - survolez pour la liste")
        dpg.set_value("liste_fichiers", "\n".join(noms))
        self._statut("pret", f"Dossier de sortie : {Path(fichiers[0]).parent}")

    def _choisir_dossier(self) -> None:
        if self.occupe:
            return
        dossier = self._ouvrir_dialogue(demander_dossier)
        if dossier:
            self.dossier_source = dossier
            dpg.set_value("champ_dossier", dossier)
            self._statut("pret", "Dossier source sélectionné.")

    def _dossier_saisi(self, valeur) -> None:
        """Chemin tapé ou collé dans le champ (les guillemets d'un "Copier en tant que chemin" sont retirés)."""
        self.dossier_source = valeur.strip().strip('"')

    def _ouvrir_dialogue(self, dialogue):
        """Ouvre une boîte de dialogue système ; en cas d'échec, l'erreur est affichée et journalisée."""
        try:
            return dialogue()
        except Exception as exc:
            log.exception("Échec de la boîte de dialogue")
            self._message("erreur", "Boîte de dialogue indisponible",
                          f"{exc}\n\nDétails dans le journal :\n{CHEMIN_JOURNAL}")
            return None

    def _lancer_traitement(self) -> None:
        if not self.fichiers:
            self._message("attention", "Aucun fichier", "Veuillez d'abord sélectionner des fichiers .txt.")
            return
        self._en_arriere_plan(self._tache_traitement, "Traitement en cours...")

    def _lancer_globalisation(self) -> None:
        if not self.dossier_source or not os.path.isdir(self.dossier_source):
            self._message("attention", "Dossier invalide",
                          "Veuillez sélectionner un dossier source contenant les .xlsx.")
            return
        self._en_arriere_plan(self._tache_globalisation, "Globalisation en cours...")

    def _afficher_a_propos(self) -> None:
        self._message("info", f"{APP_NOM} {APP_VERSION}",
                      "Conversion des nomenclatures texte (.txt) en classeurs Excel "
                      "et globalisation par type : équipements, lignes de tuyauterie, "
                      "organes actifs, passifs et de mesure.")

    # ------------------------------------------------------------ traitements longs

    def _en_arriere_plan(self, tache, message: str) -> None:
        """Exécute `tache` dans un thread : l'interface reste réactive pendant le calcul."""
        if self.occupe:
            return
        self._verrouiller(True)
        self._statut("en_cours", message)

        def executer():
            try:
                tache()
            except Exception as exc:
                log.exception("Erreur inattendue")
                self._statut("erreur", str(exc))
                self._message("erreur", "Erreur", str(exc))
            finally:
                self._verrouiller(False)

        threading.Thread(target=executer, daemon=True).start()

    def _tache_traitement(self) -> None:
        dossier_sortie = Path(self.fichiers[0]).parent
        total, erreurs = len(self.fichiers), []

        for numero, fichier in enumerate(self.fichiers, start=1):
            nom = Path(fichier).name
            dpg.set_value("message_pied", f"Traitement {numero}/{total} : {nom}")
            try:
                self.processor.traiter_fichier_unique(fichier, dossier_sortie)
            except Exception as exc:
                log.exception("Erreur sur %s", nom)
                erreurs.append(f"- {nom} : {exc}")

        reussis = total - len(erreurs)
        bilan = f"{reussis}/{total} fichier(s) converti(s) dans {dossier_sortie}"
        if erreurs:
            self._statut("erreur", bilan)
            self._message("attention", "Traitement terminé avec des erreurs",
                          bilan + "\n\n" + "\n".join(erreurs))
        else:
            self._statut("termine", bilan)
            self._message("succes", "Traitement terminé", bilan)

    def _tache_globalisation(self) -> None:
        dossier = Path(self.dossier_source)
        sortie = self.processor.globaliser_dossiers(dossier, dossier, dossier.name)
        self._statut("termine", f"Classeur global créé : {sortie}")
        self._message("succes", "Globalisation terminée", f"Fichier créé :\n{sortie.name}")


# ==============================================================================
# POINT D'ENTRÉE
# ==============================================================================

if __name__ == "__main__":
    NomenclatureApp().lancer()
