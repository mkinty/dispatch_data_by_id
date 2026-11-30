"""Chargement / sauvegarde de config_dispatcher.json (à la racine du projet)."""
import json
import os

RACINE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CONFIG_FILE = os.path.join(RACINE, "config_dispatcher.json")
ATTENTE_FILE = os.path.join(RACINE, "ids_en_attente.json")   # ID non appliqués, à rejouer
RAPPORTS_DIR = os.path.join(RACINE, "rapports")              # détail CSV des échecs de chaque lot

DEFAULT_CFG = {
    "root_sp":  r"C:\Users\u269775\Altice Campus SFR\Swap Adresse - Etude Cible\audit_SNA",
    "prod_ia":  r"C:\Users\u269775\Altice Campus SFR\Swap Adresse - Etude Cible\audit_SNA\Prod IA\À déposer",
    # Chaque source : « local » (dossier parcouru, OneDrive) ou « sharepoint » (lien + connexion)
    "root_mode": "local",
    "root_lien": "",        # lien SharePoint de la racine (mode « sharepoint »)
    "prod_mode": "local",
    "prod_lien": "",        # lien SharePoint du dossier « À déposer » (mode « sharepoint »)
    "supprimer": True,   # supprimer le dossier commune de Prod IA après rangement
    "supp_adeposer": True,  # supprimer le dossier "À déposer" entier à la fin
    "mode": "commune",      # "commune" (tout ranger) ou "ids" (lignes des ID erreur)
    "ppt_remplacer": False, # mode ids : remplacer les PPT par ceux de Prod IA
    "ppt_modifier": True,   # mode ids : modifier Analyse + Lien Street View
    "colonnes_maj": None,   # mode ids : colonnes Excel à mettre à jour (None = toutes)
    "excel_com": True,      # mode ids : écrire via Excel (co-édition SharePoint) plutôt que réécrire le fichier
    "excel_visible": False, # mode ids : afficher Excel pendant l'écriture (diagnostic)
    "excel_delai_occupe_s": 120,  # mode ids : attente max quand Excel répond « occupé » (par appel)
    "excel_delai_blocage_s": 120, # mode ids : sans signe de vie d'Excel pendant ce délai, il est tué et relancé
    "proxy": "",            # proxy de l'entreprise pour l'API SharePoint (ex. http://proxy:8080) ; vide = celui du poste
    "reprises_verrou": 1,   # mode ids : nouveaux essais des ID refusés car leur fichier est ouvert par quelqu'un
    "delai_reprise_s": 60,  # mode ids : attente avant chaque nouvel essai
}


def _migrer(d):
    """Ancienne version : un lien collé directement dans le champ du dossier → mode « sharepoint »."""
    for cle, mode, lien in (("root_sp", "root_mode", "root_lien"), ("prod_ia", "prod_mode", "prod_lien")):
        v = str(d.get(cle) or "").strip()
        if v.lower().startswith(("https://", "http://")):
            d[lien], d[mode], d[cle] = v, "sharepoint", DEFAULT_CFG[cle]
    return d


def load_config():
    if os.path.isfile(CONFIG_FILE):
        try:
            d = json.load(open(CONFIG_FILE, encoding="utf-8"))
            for k, v in DEFAULT_CFG.items(): d.setdefault(k, v)
            return _migrer(d)
        except: pass
    return dict(DEFAULT_CFG)

def save_config(d):
    try: json.dump(d, open(CONFIG_FILE, "w", encoding="utf-8"), indent=2, ensure_ascii=False)
    except: pass
