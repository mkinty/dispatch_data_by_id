"""Fenêtre principale du Dispatcher SNA (Tkinter).

Le travail est fait par dispatch_sna.services dans un thread ; la fenêtre ne
lit que la file de logs et l'état partagé (self._logq / self._state) via _poll.
"""
import os
import threading
import time as _time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from contextlib import nullcontext

from ..config import load_config, save_config, ATTENTE_FILE, RAPPORTS_DIR
from ..services import attente
from ..services.chemins import calculer_apercu, get_dep, rattacher_ids
from ..services.constantes import COL_ID_ERR, COL_ID_IMM
from ..services.dispatcher import ranger_commune, ranger_ids
from ..services.ecriture import SessionEcriture
from ..services.error_ids import est_id_imm, extraire_ids, extraire_ids_imm
from ..services.excel_rows import lire_entetes
from ..services.excel_com import SessionExcelSurveillee, ExcelIndisponible, excel_disponible
from ..services.ppt_com import PowerPointALaDemande
from ..services.sharepoint import connexion as sp_cx, rest as sp_rest
from ..services.sharepoint.navigateur import NavigateurFerme, NavigateurIndisponible
from ..services.sharepoint.sources import (Sources, detecter_colonnes as detecter_colonnes_sources,
                                           ranger_commune_serveur)
from .theme import (C_ACCENT, C_AMBER, C_BG, C_BORDER, C_BORDER2, C_CARD, C_CYAN, C_GREEN, C_MUTED,
                    C_PANEL, C_PANEL2, C_PURPLE, C_RED, C_TEXT, C_TEXT2, F_BODY, F_MONO, F_TITLE)

def _ouvert_ailleurs(raison: str) -> bool:
    """ID refusé parce que son fichier est ouvert par quelqu'un (à retenter), pas extrait ni en erreur."""
    r = (raison or "").lower()
    return ("verrouillé" in r or "ouvert par" in r) and "extrait" not in r and "interrompu" not in r


def sp_cx_message_session(e):
    return (f"session SharePoint expirée ou refusée ({e}) — cliquez sur « 🔗 Se connecter à SharePoint » "
            "puis « Charger les ID en attente »")


class _EtatPartage(dict):
    """État partagé fil de travail → interface. Les mises à jour de lignes du tableau
    (row_insert / row_update) sont mises en FILE au lieu d'écraser la précédente : sinon,
    quand plusieurs communes passent entre deux rafraîchissements (250 ms), leurs lignes
    disparaissaient du tableau."""

    def __setitem__(self, cle, valeur):
        if cle in ("row_insert", "row_update"):
            self.setdefault("_lignes", []).append((cle, valeur))
        else:
            super().__setitem__(cle, valeur)


def _apercu(elements, n=8):
    elements = list(elements)
    return ", ".join(elements[:n]) + (f" … (+{len(elements) - n})" if len(elements) > n else "")


def _statut_bloquant(raison):
    """Libellé court du tableau pour une commune qui n'a pas pu être traitée."""
    for motif, libelle in (("dans Prod IA", "❌ Absent de Prod IA"), ("dossier SharePoint", "❌ Dest. absente"),
                           ("Excel SharePoint", "❌ Excel SP absent"), ("aucun Excel", "❌ Excel Prod IA absent"),
                           ("session SharePoint", "🔑 Session expirée"), ("téléchargement interdit", "⛔ Accès refusé"),
                           ("SharePoint :", "❌ SharePoint")):
        if motif in raison:
            return libelle
    return "❌ Non traité"


LIGNES_PAR_TOUR = 300        # lignes de journal affichées par rafraîchissement (250 ms)
LIGNES_TABLEAU_PAR_TOUR = 120  # lignes du tableau insérées / mises à jour par rafraîchissement
LIGNES_MAX_JOURNAL = 6000    # lignes gardées dans la zone de journal (le fichier garde tout)

SEUIL_COMMUNES_ONEDRIVE_KO = 3   # communes consécutives refusées par OneDrive avant pause, puis arrêt du lot
PAUSE_ONEDRIVE_S = 60

PHASES = [("verif","Vérif dest."),("analyse","Analyse"),("excel","Excel"),
          ("ppt","PPT"),("nettoyage","Nettoyage")]


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Dispatcher SNA — Organisation")
        self.geometry("1120x820")
        self.minsize(960, 640)
        self.configure(bg=C_BG)
        self.cfg = load_config()
        sp_rest.configurer_proxy(self.cfg.get("proxy"))
        self._excel_ok = excel_disponible()
        self._ppt_ok = None                  # PowerPoint présent ? vérifié en tâche de fond (import pywin32 lent)
        def verifier_ppt():
            from ..services.ppt_com import powerpoint_disponible
            self._ppt_ok = powerpoint_disponible()
        threading.Thread(target=verifier_ppt, daemon=True).start()
        self._debug_visible = False
        self._t_start = None
        self._logq = []
        self._journal, self._journal_chemin = None, None
        self._journal_verrou = threading.Lock()
        self._tags_log = set()
        self._state = _EtatPartage()
        self._running = False
        self._build_styles()
        self._build_ui()

    def _build_styles(self):
        s = ttk.Style(); s.theme_use("clam")
        s.configure("Treeview", background=C_CARD, foreground=C_TEXT2, fieldbackground=C_CARD,
                    rowheight=30, font=(F_BODY,10), borderwidth=0)
        s.configure("Treeview.Heading", background=C_PANEL2, foreground=C_ACCENT,
                    font=(F_BODY,9,"bold"), relief="flat", padding=6)
        s.map("Treeview", background=[("selected","#243150")], foreground=[("selected","white")])
        for n,col in [("blue",C_ACCENT),("green",C_GREEN),("cyan",C_CYAN)]:
            s.configure(f"{n}.Horizontal.TProgressbar", troughcolor=C_PANEL2, background=col,
                        darkcolor=col, lightcolor=col, bordercolor=C_PANEL2, thickness=10)

    def _build_ui(self):
        # HEADER
        hdr = tk.Frame(self, bg=C_PANEL, height=66); hdr.pack(fill="x"); hdr.pack_propagate(False)
        logo = tk.Frame(hdr, bg=C_PANEL); logo.pack(side="left", padx=20)
        tk.Label(logo, text="📦", font=(F_BODY,24), bg=C_PANEL, fg=C_ACCENT).pack(side="left", pady=12)
        tb = tk.Frame(logo, bg=C_PANEL); tb.pack(side="left", padx=10)
        tk.Label(tb, text="Dispatcher SNA", font=(F_TITLE,16,"bold"), bg=C_PANEL, fg=C_TEXT).pack(anchor="w", pady=(11,0))
        tk.Label(tb, text="PC SFR · Prod IA → Dep/commune", font=(F_BODY,8,"bold"), bg=C_PANEL, fg=C_MUTED).pack(anchor="w")
        self.hdr_state = tk.Label(hdr, text="●  Prêt", font=(F_BODY,10,"bold"), bg=C_PANEL, fg=C_GREEN)
        self.hdr_state.pack(side="right", padx=(0,18))
        self.btn_debug = tk.Button(hdr, text="🐛 Debug", command=self._toggle_debug, bg="#2c1424",
                    fg="#ff9ecb", font=(F_BODY,10,"bold"), relief="flat", cursor="hand2", padx=16)
        self.btn_debug.pack(side="right", padx=10, pady=17)

        # PAGE DEBUG
        self.page_debug = tk.Frame(self, bg="#04060a")
        dh = tk.Frame(self.page_debug, bg="#16040e", height=46); dh.pack(fill="x"); dh.pack_propagate(False)
        tk.Label(dh, text="   🐛 Journal", font=(F_TITLE,13,"bold"), bg="#16040e", fg="#ff6b9d").pack(side="left")
        tk.Button(dh, text="🗑 Effacer", font=(F_BODY,9), bg="#3a1020", fg="#ff9ecb", relief="flat",
                  cursor="hand2", command=self._clear_log).pack(side="right", padx=(0,10), pady=9)
        tk.Button(dh, text="◀ Retour", font=(F_BODY,9,"bold"), bg=C_ACCENT, fg="white", relief="flat",
                  cursor="hand2", command=self._toggle_debug, padx=14).pack(side="right", padx=6, pady=9)
        lw = tk.Frame(self.page_debug, bg="#04060a"); lw.pack(fill="both", expand=True, padx=12, pady=12)
        self.txt_log = tk.Text(lw, bg="#02040a", fg=C_GREEN, font=(F_MONO,10), relief="flat",
                               state="disabled", wrap="word", padx=10, pady=8)
        sbl = ttk.Scrollbar(lw, orient="vertical", command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=sbl.set)
        self.txt_log.pack(side="left", fill="both", expand=True); sbl.pack(side="left", fill="y")

        # PAGE PRINCIPALE (scroll)
        self.page_main = tk.Frame(self, bg=C_BG); self.page_main.pack(fill="both", expand=True)
        self.canvas = tk.Canvas(self.page_main, bg=C_BG, highlightthickness=0)
        vsb = ttk.Scrollbar(self.page_main, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y"); self.canvas.pack(side="left", fill="both", expand=True)
        self.sf = tk.Frame(self.canvas, bg=C_BG)
        self._win = self.canvas.create_window((0,0), window=self.sf, anchor="nw")
        self.sf.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfig(self._win, width=e.width))
        self.canvas.bind_all("<MouseWheel>", lambda e: self.canvas.yview_scroll(int(-1*(e.delta/120)),"units"))
        self.canvas.bind_all("<Button-4>", lambda e: self.canvas.yview_scroll(-1,"units"))
        self.canvas.bind_all("<Button-5>", lambda e: self.canvas.yview_scroll(1,"units"))
        self._build_content(self.sf)

    def _card(self, parent, title, icon, accent, sub=""):
        wrap = tk.Frame(parent, bg=C_BORDER); wrap.pack(fill="x", padx=20, pady=(0,14))
        inner = tk.Frame(wrap, bg=C_CARD); inner.pack(fill="both", expand=True, padx=1, pady=1)
        head = tk.Frame(inner, bg=C_CARD); head.pack(fill="x", padx=18, pady=(14,4))
        tk.Frame(head, bg=accent, width=4, height=20).pack(side="left", padx=(0,10))
        tt = tk.Frame(head, bg=C_CARD); tt.pack(side="left")
        tk.Label(tt, text=f"{icon}  {title}", font=(F_TITLE,12,"bold"), bg=C_CARD, fg=C_TEXT).pack(anchor="w")
        if sub: tk.Label(tt, text=sub, font=(F_BODY,8), bg=C_CARD, fg=C_MUTED).pack(anchor="w")
        body = tk.Frame(inner, bg=C_CARD); body.pack(fill="both", expand=True, padx=18, pady=(6,16))
        return body

    def _build_content(self, root):
        tk.Frame(root, bg=C_BG, height=14).pack(fill="x")

        # CONFIG
        cfg = self._card(root, "Configuration", "⚙️", C_ACCENT,
                         "Pour chaque source : dossier local (parcourir) OU lien SharePoint (se connecter) — "
                         "sauvegardé automatiquement")
        self._src = {}
        self._source_row(cfg, "root", "Racine SharePoint", "Dossier audit_SNA (contient DepXX)")
        self._source_row(cfg, "prod", "Dossier À déposer", "Prod IA/À déposer — dossiers commune de Babayaga")
        tk.Label(cfg, text="Journal de connexion", bg=C_CARD, fg=C_MUTED, font=(F_BODY,8,"bold")).pack(anchor="w")
        self.txt_connexion = tk.Text(cfg, height=6, bg="#0a0d14", fg=C_GREEN, font=(F_MONO,9), relief="flat",
                                     state="disabled", wrap="word", padx=8, pady=4)
        self.txt_connexion.pack(fill="x", pady=(2,6))
        self._chemins_vus = self._chemins() + (self._mode("prod"), self._mode("root"))
        opt = tk.Frame(cfg, bg=C_CARD); opt.pack(fill="x", pady=(8,0))
        self.var_supp = tk.BooleanVar(value=bool(self.cfg.get("supprimer", True)))
        self._check(opt, "🗑️ Supprimer le dossier de Prod IA après rangement", self.var_supp, self._save_cfg)

        # STATUT
        st_wrap = tk.Frame(root, bg=C_BORDER); st_wrap.pack(fill="x", padx=20, pady=(0,14))
        self.frm_status = tk.Frame(st_wrap, bg="#0a0f1a"); self.frm_status.pack(fill="both", padx=1, pady=1)
        top = tk.Frame(self.frm_status, bg="#0a0f1a"); top.pack(fill="x", padx=18, pady=(14,4))
        self.lbl_status = tk.Label(top, text="⏸  Prêt — cliquez sur Ranger",
                    bg="#0a0f1a", fg=C_MUTED, font=(F_TITLE,13,"bold")); self.lbl_status.pack(side="left")
        self.lbl_timer = tk.Label(top, text="", bg="#0a0f1a", fg=C_CYAN, font=(F_MONO,11,"bold")); self.lbl_timer.pack(side="right")
        self.frm_timeline = tk.Frame(self.frm_status, bg="#0a0f1a"); self.frm_timeline.pack(fill="x", padx=18, pady=(2,4))
        self.progress = ttk.Progressbar(self.frm_status, style="blue.Horizontal.TProgressbar", mode="determinate")
        self.progress.pack(fill="x", padx=18, pady=(4,2))
        self.lbl_prog = tk.Label(self.frm_status, text="", bg="#0a0f1a", fg=C_MUTED, font=(F_BODY,9))
        self.lbl_prog.pack(pady=(0,12))

        # ACTION
        act = self._card(root, "Rangement", "📦", C_GREEN,
                         "Commune complète : Prod IA → Dep/commune · ID imm : seules les lignes / PPT des ID collés")
        mrow = tk.Frame(act, bg=C_CARD); mrow.pack(fill="x", pady=(0,4))
        tk.Label(mrow, text="Ranger par :", bg=C_CARD, fg=C_MUTED, font=(F_BODY,9,"bold")).pack(side="left", padx=(0,8))
        self.var_mode = tk.StringVar(value=self.cfg.get("mode", "commune"))
        for txt,val in [("Commune complète (tout Prod IA)","commune"),("ID imm (lignes ciblées)","ids")]:
            tk.Radiobutton(mrow, text=txt, value=val, variable=self.var_mode, command=self._on_mode,
                           bg=C_CARD, fg=C_TEXT2, selectcolor=C_PANEL2, activebackground=C_CARD,
                           activeforeground=C_TEXT, font=(F_BODY,10), relief="flat",
                           cursor="hand2").pack(side="left", padx=(0,16))

        # Saisie des ID imm (mode ids uniquement)
        self.frm_ids = tk.Frame(act, bg=C_CARD)
        tk.Label(self.frm_ids, text="Collez vos ID imm, un par ligne (ex : ID-3806800000IW, IMB/01283/X/03NQ, IMB-05023-AAACW) — chacun désigne une ligne du fichier audit :",
                 bg=C_CARD, fg=C_TEXT2, font=(F_BODY,9)).pack(anchor="w")
        ids_box = tk.Frame(self.frm_ids, bg="#060a12", highlightthickness=1,
                           highlightbackground=C_BORDER2, highlightcolor=C_ACCENT)
        ids_box.pack(fill="x", pady=(4,2))
        self.txt_ids = tk.Text(ids_box, height=6, bg="#060a12", fg=C_TEXT, insertbackground="white",
                               font=(F_MONO,10), relief="flat", bd=0, padx=8, pady=6, wrap="none", undo=True)
        self.txt_ids.pack(fill="both", expand=True)
        self.txt_ids.bind("<<Modified>>", self._on_ids_modified)
        self.txt_ids.bind("<FocusIn>", lambda e: ids_box.config(highlightbackground=C_ACCENT))
        self.txt_ids.bind("<FocusOut>", lambda e: ids_box.config(highlightbackground=C_BORDER2))
        # Tk n'a pas de placeholder natif : label superposé, masqué dès que du texte est saisi
        self.lbl_ids_ph = tk.Label(ids_box, text="ID-3806800000IW\nIMB/01283/X/03NQ\nIMB-05023-AAACW", bg="#060a12", fg=C_MUTED,
                                   font=(F_MONO,10), justify="left", cursor="xterm")
        self.lbl_ids_ph.bind("<Button-1>", lambda e: self.txt_ids.focus_set())
        self.lbl_ids_ph.place(x=9, y=7)
        self.lbl_ids = tk.Label(self.frm_ids, text="", bg=C_CARD, fg=C_MUTED, font=(F_BODY,8))
        self.lbl_ids.pack(anchor="w")

        # ID non appliqués lors d'un précédent dispatch (fichier verrouillé, etc.)
        att = tk.Frame(self.frm_ids, bg=C_CARD); att.pack(fill="x", pady=(4,0))
        self.lbl_attente = tk.Label(att, text="", bg=C_CARD, fg=C_MUTED, font=(F_BODY,9,"bold"))
        self.lbl_attente.pack(side="left")
        self.btn_att_vider = tk.Button(att, text="🗑 Vider la liste", command=self._vider_attente, bg=C_PANEL2,
                                       fg=C_TEXT2, font=(F_BODY,8), relief="flat", cursor="hand2", padx=10, pady=2)
        self.btn_att_vider.pack(side="right", padx=(6,0))
        self.btn_att_charger = tk.Button(att, text="📋 Charger les ID en attente", command=self._charger_attente,
                                         bg=C_PANEL2, fg=C_TEXT2, font=(F_BODY,8), relief="flat", cursor="hand2",
                                         padx=10, pady=2)
        self.btn_att_charger.pack(side="right", padx=(6,0))
        self._maj_attente_ui()

        # Colonnes Excel à mettre à jour
        colh = tk.Frame(self.frm_ids, bg=C_CARD); colh.pack(fill="x", pady=(10,0))
        tk.Label(colh, text="Colonnes Excel à mettre à jour :", bg=C_CARD, fg=C_MUTED,
                 font=(F_BODY,9,"bold")).pack(side="left")
        for txt, cmd in [("📂 Choisir un fichier…", self._choisir_fichier_cols), ("🔍 Détecter", self._detect_cols),
                         ("☑ Toutes", lambda: self._cocher_cols(True)), ("☐ Aucune", lambda: self._cocher_cols(False))]:
            tk.Button(colh, text=txt, command=cmd, bg=C_PANEL2, fg=C_TEXT2, font=(F_BODY,8), relief="flat",
                      cursor="hand2", padx=10, pady=2).pack(side="right", padx=(6,0))
        self.frm_cols = tk.Frame(self.frm_ids, bg=C_CARD); self.frm_cols.pack(fill="x", pady=(4,0))
        self.lbl_cols = tk.Label(self.frm_ids, text="", bg=C_CARD, fg=C_MUTED, font=(F_BODY,8), justify="left",
                                 wraplength=900)
        self.lbl_cols.pack(anchor="w")
        self._col_vars = {}

        # Mode d'écriture Excel
        erow = tk.Frame(self.frm_ids, bg=C_CARD); erow.pack(fill="x", pady=(8,0))
        self.var_excel_com = tk.BooleanVar(value=bool(self.cfg.get("excel_com", True)) and self._excel_ok)
        cb = self._check(erow, "🔐 Écrire via Excel (co-édition SharePoint)", self.var_excel_com, self._save_cfg)
        aide = ("coché : Excel pour chaque fichier, en co-édition, valeurs vérifiées après enregistrement · "
                "décoché : Excel quand même pour un fichier synchronisé SharePoint ou ouvert (jamais écrasé), "
                "réécriture directe d'un fichier local libre")
        if not self._excel_ok:
            cb.config(state="disabled")
            aide = "indisponible : Excel ou pywin32 absent → réécriture du fichier"
        tk.Label(self.frm_ids, text=f"  {aide}", bg=C_CARD, fg=C_MUTED if self._excel_ok else C_AMBER,
                 font=(F_BODY,8), justify="left", wraplength=900).pack(anchor="w")

        prow = tk.Frame(self.frm_ids, bg=C_CARD); prow.pack(fill="x", pady=(10,0))
        tk.Label(prow, text="PPT :", bg=C_CARD, fg=C_MUTED, font=(F_BODY,9,"bold")).pack(side="left", padx=(0,4))
        self.var_ppt_rempl = tk.BooleanVar(value=bool(self.cfg.get("ppt_remplacer", False)))
        self.var_ppt_modif = tk.BooleanVar(value=bool(self.cfg.get("ppt_modifier", True))
                                           and not self.var_ppt_rempl.get())
        self._check(prow, "🔁 Remplacer les PPT", self.var_ppt_rempl, lambda: self._on_ppt("rempl"))
        self._check(prow, "✏️ Modifier les PPT (Analyse et Lien Street View)", self.var_ppt_modif,
                    lambda: self._on_ppt("modif"))
        tk.Label(self.frm_ids, text="  Remplacer : le PPT SharePoint est écrasé par celui de Prod IA · "
                 "Modifier : Analyse ← colonne « Remarque », Lien Street View ← colonne « Lien Street View » "
                 "· Aucune case : Excel seul",
                 bg=C_CARD, fg=C_MUTED, font=(F_BODY,8), justify="left", wraplength=900).pack(anchor="w", pady=(2,0))

        self.btn_run = tk.Button(act, text="📦  Ranger tout Prod IA", command=self._run,
                    bg=C_GREEN, fg="#062017", font=(F_TITLE,12,"bold"), relief="flat", cursor="hand2", pady=11)
        self.btn_run.pack(fill="x", pady=(10,0))
        self._on_mode(preview=False)

        # STATS
        stt = self._card(root, "Statistiques", "📊", C_AMBER)
        sg = tk.Frame(stt, bg=C_CARD); sg.pack(fill="x")
        self._stat_vars = {}
        defs = [("communes","Communes",C_ACCENT),("lignes","Lignes",C_CYAN),("excel","Excel",C_GREEN),
                ("ppt","PPT",C_PURPLE),("err","Erreurs",C_RED)]
        for i,(k,lbl,col) in enumerate(defs):
            sg.columnconfigure(i, weight=1)
            c = tk.Frame(sg, bg=C_PANEL2); c.grid(row=0,column=i,sticky="nsew",padx=4,pady=2)
            tk.Label(c, text=lbl.upper(), bg=C_PANEL2, fg=C_MUTED, font=(F_BODY,8,"bold")).pack(pady=(10,0))
            v = tk.StringVar(value="—"); self._stat_vars[k]=v
            tk.Label(c, textvariable=v, bg=C_PANEL2, fg=col, font=(F_TITLE,22,"bold")).pack(pady=(0,10))

        # TABLEAU
        tb = self._card(root, "Détail par commune", "📋", C_ACCENT)
        tf = tk.Frame(tb, bg=C_CARD); tf.pack(fill="both", expand=True)
        cols = ("Commune","Dep","IDs","Excel","Lignes","PPT","Erreurs","Statut")
        self.tree = ttk.Treeview(tf, columns=cols, show="headings", height=9)
        for c,w in zip(cols,[100,60,50,60,60,60,60,200]):
            self.tree.heading(c, text=c); self.tree.column(c, width=w, anchor="center")
        sbt = ttk.Scrollbar(tf, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sbt.set)
        self.tree.pack(side="left", fill="both", expand=True); sbt.pack(side="left", fill="y")
        actb = tk.Frame(tb, bg=C_CARD); actb.pack(fill="x", pady=(10,0))
        tk.Button(actb, text="🔄 Rafraîchir aperçu", command=self._preview, bg=C_PANEL2, fg=C_TEXT2,
                  font=(F_BODY,9), relief="flat", cursor="hand2", padx=14, pady=5).pack(side="left")
        tk.Button(actb, text="📂 Ouvrir Prod IA", command=self._open_prod, bg=C_PANEL2, fg=C_TEXT2,
                  font=(F_BODY,9), relief="flat", cursor="hand2", padx=14, pady=5).pack(side="left", padx=8)

        tk.Frame(root, bg=C_BG, height=16).pack(fill="x")
        self.after(300, self._preview)
        self.after(400, self._detect_cols)
        self.after(500, self._reconnexion_demarrage)

    # ── Sources : dossier local (Parcourir) OU lien SharePoint (Se connecter), comme audit_validation_finale ──
    _SOURCES = {"root": ("root_sp", "root_mode", "root_lien"), "prod": ("prod_ia", "prod_mode", "prod_lien")}

    def _source_row(self, parent, k, titre, aide):
        cle_local, cle_mode, cle_lien = self._SOURCES[k]
        bloc = tk.Frame(parent, bg=C_CARD); bloc.pack(fill="x", pady=(4,8))
        tete = tk.Frame(bloc, bg=C_CARD); tete.pack(fill="x")
        tk.Label(tete, text=titre, bg=C_CARD, fg=C_TEXT2, font=(F_BODY,9,"bold"), width=20,
                 anchor="w").pack(side="left")
        var_mode = tk.StringVar(value=self.cfg.get(cle_mode, "local"))
        for valeur, texte in (("local", "📁 Dossier local (parcourir)"),
                              ("sharepoint", "🌐 Lien SharePoint (version serveur)")):
            tk.Radiobutton(tete, text=texte, value=valeur, variable=var_mode,
                           command=lambda k=k: self._changer_source(k), bg=C_CARD, fg=C_TEXT2,
                           selectcolor=C_PANEL2, activebackground=C_CARD, activeforeground=C_TEXT,
                           font=(F_BODY,9), relief="flat", cursor="hand2").pack(side="left", padx=(0,18))
        tk.Label(bloc, text=f"  {aide}", bg=C_CARD, fg=C_MUTED, font=(F_BODY,8)).pack(anchor="w")

        def entree(ligne, valeur):
            e = tk.Entry(ligne, font=(F_BODY,9), bg="#060a12", fg=C_TEXT, insertbackground="white",
                         relief="flat", bd=6)
            e.pack(side="left", fill="x", expand=True, padx=(0,5))
            if valeur: e.insert(0, valeur)
            return e

        def bouton(ligne, texte, commande, fond=C_PANEL2, fg=C_TEXT2, gras=False):
            b = tk.Button(ligne, text=texte, command=commande, bg=fond, fg=fg, relief="flat", cursor="hand2",
                          font=(F_BODY,9,"bold" if gras else "normal"), padx=10, pady=2)
            b.pack(side="left", padx=(0,5))
            return b

        ligne_local = tk.Frame(bloc, bg=C_CARD)
        ent_local = entree(ligne_local, self.cfg.get(cle_local, ""))
        bouton(ligne_local, "📁 Parcourir", lambda k=k: self._parcourir(k))
        bouton(ligne_local, "Enregistrer", lambda k=k: self._enregistrer(k), C_GREEN, "#062017", True)
        ent_local.bind("<Return>", lambda e, k=k: self._enregistrer(k))
        ent_local.bind("<FocusOut>", lambda e: self._on_chemins())

        ligne_sp = tk.Frame(bloc, bg=C_CARD)
        ent_lien = entree(ligne_sp, self.cfg.get(cle_lien, ""))
        ent_lien.config(highlightthickness=2, highlightbackground=C_BORDER2, highlightcolor=C_ACCENT)
        btn_connecter = bouton(ligne_sp, "🔗 Se connecter", lambda k=k: self._connecter(k), C_GREEN, "#062017", True)
        btn_oublier = bouton(ligne_sp, "🚪 Oublier", lambda k=k: self._oublier(k))
        ent_lien.bind("<Return>", lambda e, k=k: self._connecter(k))
        ent_lien.bind("<FocusOut>", lambda e, k=k: self._maj_source(k))

        lbl = tk.Label(bloc, text="", bg=C_CARD, fg=C_MUTED, font=(F_BODY,8), justify="left", anchor="w",
                       wraplength=900)
        lbl.pack(fill="x", side="bottom")
        self._src[k] = {"titre": titre, "mode": var_mode, "ligne_local": ligne_local, "ligne_sp": ligne_sp,
                        "local": ent_local, "lien": ent_lien, "btn_connecter": btn_connecter,
                        "btn_oublier": btn_oublier, "lbl": lbl, "en_cours": False, "erreur": "",
                        "etape": "", "relancer": False}
        self._changer_source(k, initial=True)

    def _mode(self, k):
        return self._src[k]["mode"].get()

    def _valeur(self, k):
        """Ce que la source désigne : le lien SharePoint (mode « sharepoint ») ou le dossier local."""
        s = self._src[k]
        return (s["lien"] if self._mode(k) == "sharepoint" else s["local"]).get().strip().strip('"')

    def _chemins(self):
        return self._valeur("prod"), self._valeur("root")

    def _liens(self):
        return [self._valeur(k) for k in ("prod", "root") if self._mode(k) == "sharepoint" and self._valeur(k)]

    def _changer_source(self, k, initial=False):
        s = self._src[k]
        sp = self._mode(k) == "sharepoint"
        (s["ligne_local"] if sp else s["ligne_sp"]).pack_forget()
        (s["ligne_sp"] if sp else s["ligne_local"]).pack(fill="x", pady=(2,0), before=s["lbl"])
        self._maj_source(k)
        if not initial:
            self._save_cfg(); self._on_chemins()
            if sp and self._valeur(k) and not sp_cx.est_connecte(self._valeur(k)):
                self._connecter(k, silencieux=True)

    def _parcourir(self, k):
        depart = self._src[k]["local"].get().strip()
        p = filedialog.askdirectory(title=self._src[k]["titre"], initialdir=depart if os.path.isdir(depart) else None)
        if p:
            e = self._src[k]["local"]; e.delete(0, tk.END); e.insert(0, os.path.normpath(p))
            self._enregistrer(k)

    def _enregistrer(self, k):
        self._save_cfg(); self._maj_source(k); self._on_chemins()

    def _on_chemins(self):
        vus = self._chemins() + (self._mode("prod"), self._mode("root"))
        if vus == getattr(self, "_chemins_vus", None): return
        self._chemins_vus = vus
        self._save_cfg()
        for k in self._src: self._maj_source(k)
        self._preview(); self._detect_cols()

    def _maj_source(self, k):
        """Ligne d'état de la source : dossier trouvé / connecté / à connecter / erreur."""
        s = self._src[k]
        lien = s["lien"].get().strip()
        connecte = bool(lien) and sp_cx.est_connecte(lien)
        s["btn_connecter"].config(state="disabled" if s["en_cours"] else "normal",
                                  text="🔄 Reconnecter" if connecte else "🔗 Se connecter")
        s["btn_oublier"].config(state="disabled" if s["en_cours"] or not lien else "normal")
        if self._mode(k) == "local":
            d = s["local"].get().strip()
            if not d:
                texte, couleur = "Indiquez le dossier (📁 Parcourir), puis « Enregistrer ».", C_AMBER
            elif os.path.isdir(d):
                texte, couleur = "Les fichiers sont lus dans ce dossier (copie OneDrive locale le cas échéant).", C_MUTED
            else:
                texte, couleur = f"⚠️ Dossier introuvable : {d}", C_AMBER
        elif s["en_cours"]:
            texte, couleur = f"⏳ {s['etape'] or 'connexion au dossier SharePoint…'}", C_ACCENT
        elif connecte:
            texte = f"✅ Connecté — SharePoint — connexion par le navigateur\n   {sp_cx.analyser_lien(lien).url}"
            if sp_cx.par_le_navigateur(lien):
                texte += ("\n   Accès par le navigateur (le réseau du poste ne laisse pas l'outil joindre SharePoint "
                          "directement) : laissez sa fenêtre ouverte, elle est réduite")
            couleur = C_GREEN
        elif s["erreur"]:
            texte, couleur = f"❌ Non connecté — {s['erreur']}", C_RED
        else:
            texte, couleur = ("Collez le lien SharePoint du dossier (barre d'adresse du navigateur), puis "
                              "« 🔗 Se connecter ». Les fichiers seront lus et écrits sur le serveur.", C_MUTED)
        s["lbl"].config(text=texte, fg=couleur)
        # Champ du lien : encadré vert une fois connecté, rouge en cas d'échec
        s["lien"].config(highlightbackground=C_GREEN if connecte and self._mode(k) == "sharepoint"
                         else C_RED if s["erreur"] and not s["en_cours"] else C_BORDER2)

    def _journal_connexion(self, message, couleur=C_GREEN):
        """Journal de connexion visible dans la carte Configuration (et copié dans le journal Debug)."""
        if getattr(self, "_derniere_connexion", None) == message:
            return                                   # pas de répétition de la même ligne
        self._derniere_connexion = message
        t = self.txt_connexion
        tag = f"c{couleur.replace('#', '')}"
        t.config(state="normal")
        t.tag_config(tag, foreground=couleur)
        t.insert(tk.END, message + "\n", tag)
        lignes = int(t.index("end-1c").split(".")[0])
        if lignes > 300:
            t.delete("1.0", f"{lignes - 300}.0")
        t.see(tk.END)
        t.config(state="disabled")
        self._log(message, couleur)

    def _reconnexion_demarrage(self):
        """Au lancement : reconnexion silencieuse (sans fenêtre) de chaque lien SharePoint."""
        for k in self._src:
            if self._mode(k) == "sharepoint" and self._valeur(k):
                self._connecter(k, silencieux=True)

    def _connecter(self, k, silencieux=False):
        """Connexion de CE lien (fil de fond). Les deux liens ont chacun leur bouton et leur état ;
        le second réutilise la session du premier s'ils sont sur le même site."""
        s = self._src[k]
        lien = s["lien"].get().strip()
        try:
            sp_cx.analyser_lien(lien)
        except sp_cx.LienInvalide as e:
            s["erreur"] = f"lien inutilisable : {e}"
            self._maj_source(k)
            if not silencieux:
                messagebox.showwarning("Lien SharePoint", f"{s['titre']} : lien inutilisable ({e}).")
            return
        if s["en_cours"]:
            if not silencieux:           # vérification silencieuse en cours : la fenêtre suivra
                s["relancer"] = True
                s["etape"] = "vérification d'une session existante… la fenêtre de connexion s'ouvrira ensuite si besoin"
                self._maj_source(k)
            return
        if not silencieux and not sp_cx.navigateur_disponible():
            return messagebox.showwarning("SharePoint", "Microsoft Edge ou Google Chrome est nécessaire pour "
                                          "se connecter à SharePoint, et n'a pas été trouvé sur ce poste.")
        self._save_cfg()
        s.update(en_cours=True, erreur="", etape="connexion au dossier SharePoint…", relancer=False)
        self._maj_source(k)
        self._journal_connexion(f"🌐 {s['titre']} — connexion à SharePoint : {lien}", C_ACCENT)
        boite, etapes = {}, []

        def etape(m):                       # appelé depuis le fil de connexion : file, jamais Tkinter
            s.update(etape=m); etapes.append(m)

        def connecter():
            try:
                sp_cx.connecter_navigateur(lien, on_etape=etape, interactif=not silencieux)
                boite["ok"] = True
            except Exception as e:
                boite["e"] = e
        threading.Thread(target=connecter, daemon=True).start()

        def attendre():
            while etapes:
                self._journal_connexion(f"   · {etapes.pop(0)}", C_MUTED)
            if not boite:
                self._maj_source(k)
                self.after(250, attendre); return
            s["en_cours"] = False
            e = boite.get("e")
            if e is None:
                self._journal_connexion(f"✅ SharePoint connecté — SharePoint — connexion par le navigateur : {sp_cx.analyser_lien(lien).url}",
                                        C_GREEN)
                self._maj_source(k)
                autre = "prod" if k == "root" else "root"   # même site : connecté dans la foulée, sans fenêtre
                if (self._mode(autre) == "sharepoint" and self._valeur(autre)
                        and not sp_cx.est_connecte(self._valeur(autre)) and not self._src[autre]["en_cours"]):
                    self._connecter(autre, silencieux=True)
                self._chemins_vus = None; self._on_chemins()
                return
            if isinstance(e, NavigateurFerme):
                msg = "fenêtre fermée avant la fin de l'identification — recliquez sur « 🔗 Se connecter »"
            elif isinstance(e, NavigateurIndisponible):
                msg = f"navigateur indisponible : {e}"
            elif silencieux and isinstance(e, sp_rest.AuthentificationRequise):
                msg = ""                  # pas de session gardée : l'utilisateur cliquera
            else:
                msg = str(e).splitlines()[0] if str(e) else type(e).__name__
            s["erreur"] = msg
            self._maj_source(k)
            if msg:
                self._journal_connexion(f"❌ {s['titre']} — SharePoint : {msg}", C_RED)
            elif silencieux:
                self._journal_connexion(f"   · {s['titre']} : pas de session gardée — cliquez sur « 🔗 Se connecter »",
                                        C_MUTED)
            if s["relancer"]:             # clic pendant la vérification silencieuse : on ouvre la fenêtre
                s["relancer"] = False
                return self._connecter(k)
            if not silencieux:
                if isinstance(e, sp_rest.TelechargementInterdit):
                    messagebox.showwarning("SharePoint", sp_rest.TelechargementInterdit.EXPLICATION)
                else:
                    messagebox.showerror("Connexion SharePoint", f"{s['titre']} :\n\n{e}")
        self.after(250, attendre)

    def _oublier(self, k):
        s = self._src[k]
        lien = s["lien"].get().strip()
        rep = messagebox.askyesnocancel(
            "Oublier la connexion",
            f"Oublier la connexion SharePoint de « {s['titre']} » ?\n\n"
            "• Oui : oublier aussi la session du navigateur de l'outil (pour changer de compte) — il "
            "faudra vous identifier de nouveau, pour les deux liens.\n"
            "• Non : oublier seulement ce lien (la session reste : « Se connecter » sera immédiat).\n"
            "Votre navigateur habituel n'est pas concerné.")
        if rep is None: return
        if rep:
            sp_cx.oublier_connexion()
            for x in self._src.values(): x["erreur"] = ""
        else:
            sp_cx.oublier_lien(lien); s["erreur"] = ""
        self._journal_connexion(f"🚪 Connexion SharePoint oubliée — {s['titre'] if not rep else 'tous les liens'}",
                                C_MUTED)
        for x in self._src: self._maj_source(x)
        self._preview(); self._detect_cols()

    def _check(self, parent, text, var, command):
        cb = tk.Checkbutton(parent, text=f"  {text}", variable=var, bg=C_CARD, fg=C_TEXT2, selectcolor=C_PANEL2,
                            activebackground=C_CARD, activeforeground=C_TEXT, font=(F_BODY,10),
                            relief="flat", cursor="hand2", command=command)
        cb.pack(side="left", padx=(0,12))
        return cb

    # ── Mode ID imm ──
    def _by_ids(self):
        return self.var_mode.get() == "ids"
    def _ids(self):
        return extraire_ids_imm(self.txt_ids.get("1.0", "end"))
    def _ppt_mode(self):
        if self.var_ppt_rempl.get(): return "remplacer"
        if self.var_ppt_modif.get(): return "modifier"
        return None
    def _on_mode(self, preview=True):
        if self._by_ids():
            self.frm_ids.pack(fill="x", pady=(4,0), before=self.btn_run)
            self.btn_run.config(text="🎯  Mettre à jour les ID imm")
        else:
            self.frm_ids.pack_forget()
            self.btn_run.config(text="📦  Ranger tout Prod IA")
        if preview: self._preview()
    def _on_ppt(self, which):
        # Les deux options sont exclusives (aucune cochée = Excel seul)
        if which == "rempl" and self.var_ppt_rempl.get(): self.var_ppt_modif.set(False)
        if which == "modif" and self.var_ppt_modif.get(): self.var_ppt_rempl.set(False)
        self._save_cfg()
    # ── ID en attente ──
    def _maj_attente_ui(self):
        n = len(attente.charger(ATTENTE_FILE))
        if n:
            self.lbl_attente.config(text=f"⏳ {n} ID en attente (non appliqués lors d'un précédent dispatch)", fg=C_AMBER)
        else:
            self.lbl_attente.config(text="✓ Aucun ID en attente", fg=C_MUTED)
        for b in (self.btn_att_charger, self.btn_att_vider):
            b.config(state="normal" if n else "disabled")
    def _charger_attente(self):
        d = attente.charger(ATTENTE_FILE)
        if not d: return self._maj_attente_ui()
        # Entrées de l'ancienne version (ID erreur) : non rejouables, la mise à jour se fait par ID imm
        imm = {i: v for i, v in d.items() if est_id_imm(i)}
        anciens = len(d) - len(imm)
        self.txt_ids.delete("1.0", "end"); self.txt_ids.insert("1.0", "\n".join(imm))
        detail = "\n".join(f"• {i} : {v.get('raison','')} ({v.get('date','')})" for i, v in list(imm.items())[:15])
        plus = f"\n… et {len(imm)-15} autre(s)" if len(imm) > 15 else ""
        ancien_txt = (f"\n\n⚠️ {anciens} entrée(s) de l'ancienne version, au format ID erreur, n'ont pas été "
                      "chargées : la mise à jour se fait désormais par ID imm. Rechargez leurs ID imm, ou "
                      "videz la liste." if anciens else "")
        messagebox.showinfo("ID en attente", f"{len(imm)} ID imm chargé(s) dans la zone de saisie.\n\n"
                            f"{detail}{plus}{ancien_txt}\n\n"
                            "Cliquez sur « Mettre à jour les ID imm » pour les rejouer : ceux qui réussissent "
                            "sont retirés de la liste.")
    def _vider_attente(self):
        if messagebox.askyesno("ID en attente", "Vider la liste des ID en attente ?\n"
                               "(les fichiers ne sont pas modifiés, seule la liste est effacée)"):
            attente.vider(ATTENTE_FILE); self._maj_attente_ui()

    # ── Colonnes Excel ──
    def _detect_cols(self):
        """Lit les en-têtes en tâche de fond (OneDrive peut devoir télécharger le fichier)."""
        self._save_cfg()
        prod, root = self._chemins()
        self.lbl_cols.config(text="  🔍 Détection des colonnes…", fg=C_AMBER)
        res = {}
        threading.Thread(target=lambda: res.update(r=detecter_colonnes_sources(prod, root)), daemon=True).start()
        def attendre():
            if "r" not in res: self.after(200, attendre); return
            self._afficher_cols(*res["r"])
        self.after(200, attendre)
    def _choisir_fichier_cols(self):
        """Repli manuel : lire les colonnes d'un Excel audit choisi par l'utilisateur."""
        f = filedialog.askopenfilename(title="Excel audit dont lire les colonnes",
                                       initialdir=(None if self._mode("prod") == "sharepoint"
                                                   else self._valeur("prod") or None),
                                       filetypes=[("Excel", "*.xlsx")])
        if not f: return
        try:
            cols = lire_entetes(f)
        except Exception as e:
            return self._afficher_cols([], None, [f"✗ {os.path.basename(f)} : {e}"])
        if COL_ID_IMM not in cols and COL_ID_ERR not in cols:
            return self._afficher_cols([], None, [f"✗ {os.path.basename(f)} : pas de colonne « {COL_ID_IMM} » "
                                                  "en ligne 1 de l'onglet Audit"])
        self._afficher_cols(cols, f, [])
    def _afficher_cols(self, cols, fichier, rapport=()):
        for w in self.frm_cols.winfo_children(): w.destroy()
        self._col_vars = {}
        cols = [c for c in cols if c not in (COL_ID_IMM, COL_ID_ERR)]   # identifiants, jamais modifiés
        if not cols:
            self.lbl_cols.config(fg=C_AMBER, text="  ⚠️ Colonnes non détectées :\n    "
                                 + "\n    ".join(rapport or ["aucun fichier lisible"])
                                 + "\n  → vérifiez les chemins puis 🔍 Détecter, ou 📂 Choisir un fichier…"
                                   " (mise à jour Excel impossible tant que les colonnes ne sont pas connues)")
            return
        self._cols_src = fichier
        saved = self.cfg.get("colonnes_maj")
        n = 4
        for c in range(n): self.frm_cols.columnconfigure(c, weight=1, uniform="cols")
        for i, col in enumerate(cols):
            v = tk.BooleanVar(value=(saved is None or col in saved)); self._col_vars[col] = v
            tk.Checkbutton(self.frm_cols, text=col, variable=v, command=self._on_col, anchor="w",
                           bg=C_CARD, fg=C_TEXT2, selectcolor=C_PANEL2, activebackground=C_CARD,
                           activeforeground=C_TEXT, font=(F_BODY,9), relief="flat",
                           cursor="hand2").grid(row=i//n, column=i%n, sticky="w", padx=(0,8))
        self._on_col()
    def _cocher_cols(self, etat):
        for v in self._col_vars.values(): v.set(etat)
        self._on_col()
    def _on_col(self):
        if not self._col_vars: return
        k = sum(v.get() for v in self._col_vars.values())
        self.lbl_cols.config(fg=C_ACCENT if k else C_AMBER,
            text=f"  {k}/{len(self._col_vars)} colonne(s) cochée(s) · détectées depuis "
                 f"{os.path.basename(self._cols_src.split('?')[0]).replace('%20', ' ')}"
                 + ("" if k else " — l'Excel ne sera pas modifié")
                 + " · (« ID imm » sert à retrouver les lignes, « ID erreur » à nommer les PPT. Les PPT lisent toujours "
                   "« Remarque » et « Lien Street View » de Prod IA)")
        self._save_cfg()
    def _colonnes_maj(self):
        """Colonnes cochées, ou None si les colonnes ne sont pas connues (le lancement est alors refusé)."""
        if not self._col_vars: return None
        return [c for c, v in self._col_vars.items() if v.get()]

    def _on_ids_modified(self, _e=None):
        if not self.txt_ids.edit_modified(): return
        self.txt_ids.edit_modified(False)
        if self.txt_ids.get("1.0", "end-1c"): self.lbl_ids_ph.place_forget()
        else: self.lbl_ids_ph.place(x=9, y=7)
        self._schedule_preview()
    def _schedule_preview(self):
        if getattr(self, "_prev_job", None): self.after_cancel(self._prev_job)
        self._prev_job = self.after(400, self._preview)

    # ── Helpers ──
    def _clear_log(self):
        self.txt_log.config(state="normal"); self.txt_log.delete("1.0","end"); self.txt_log.config(state="disabled")
    def _toggle_debug(self):
        if self._debug_visible:
            self.page_debug.pack_forget(); self.page_main.pack(fill="both", expand=True)
            self.btn_debug.config(text="🐛 Debug"); self._debug_visible=False
        else:
            self.page_main.pack_forget(); self.page_debug.pack(fill="both", expand=True)
            self.btn_debug.config(text="◀ Retour"); self._debug_visible=True
    def _show_debug(self):
        if not self._debug_visible: self._toggle_debug()
    def _log(self, msg, color=C_GREEN):
        """Appelable depuis n'importe quel fil : file d'attente + fichier journal, jamais Tkinter."""
        try: self._logq.append((msg, color))
        except: pass
        f = getattr(self, "_journal", None)
        if f is not None:
            try:
                with self._journal_verrou:
                    heure = _time.strftime("%H:%M:%S")
                    f.write("".join(f"{heure}  {l}\n" for l in msg.split("\n")))
            except Exception:
                pass
    def _log_lot(self, lot):
        """Insère un lot de lignes en une fois et garde au plus LIGNES_MAX_JOURNAL lignes affichées."""
        self.txt_log.config(state="normal")
        for msg, color in lot:
            tag = f"c{color.replace('#','')}"
            if tag not in self._tags_log:
                self.txt_log.tag_config(tag, foreground=color); self._tags_log.add(tag)
            self.txt_log.insert(tk.END, msg + "\n", tag)
        lignes = int(self.txt_log.index("end-1c").split(".")[0])
        if lignes > LIGNES_MAX_JOURNAL:
            self.txt_log.delete("1.0", f"{lignes - LIGNES_MAX_JOURNAL + 1}.0")
            self.txt_log.insert("1.0", "… début du journal retiré de l'affichage (complet dans le fichier "
                                       "journal, chemin en fin de traitement)\n", "c" + C_MUTED.replace("#", ""))
        self.txt_log.see(tk.END)
        self.txt_log.config(state="disabled")
    def _log_ui(self, msg, color=C_GREEN):
        self.txt_log.config(state="normal")
        tag=f"c{color.replace('#','')}"; self.txt_log.tag_config(tag, foreground=color)
        self.txt_log.insert(tk.END, msg+"\n", tag); self.txt_log.see(tk.END)
        self.txt_log.config(state="disabled")
    def _set_status(self, txt, color=C_MUTED, bg="#0a0f1a"):
        self.lbl_status.config(text=txt, fg=color, bg=bg); self.frm_status.config(bg=bg)
        self.lbl_prog.config(bg=bg); self.lbl_timer.config(bg=bg); self.frm_timeline.config(bg=bg)
        for w in self.frm_timeline.winfo_children():
            try: w.config(bg=bg)
            except: pass
        self.update_idletasks()
    def _set_hdr(self, txt, col):
        self.hdr_state.config(text=f"●  {txt}", fg=col); self.update_idletasks()
    def _save_cfg(self):
        for k, (cle_local, cle_mode, cle_lien) in self._SOURCES.items():
            src = getattr(self, "_src", {}).get(k)
            if src:
                self.cfg[cle_mode] = src["mode"].get()
                if src["local"].get().strip(): self.cfg[cle_local] = src["local"].get().strip()
                self.cfg[cle_lien] = src["lien"].get().strip()
        self.cfg["supprimer"]=bool(self.var_supp.get())
        if hasattr(self, "var_mode"):
            self.cfg["mode"]=self.var_mode.get()
            self.cfg["ppt_remplacer"]=bool(self.var_ppt_rempl.get())
            self.cfg["ppt_modifier"]=bool(self.var_ppt_modif.get())
        if hasattr(self, "var_excel_com") and self._excel_ok:
            self.cfg["excel_com"]=bool(self.var_excel_com.get())
        if getattr(self, "_col_vars", None):
            # garde aussi les choix des colonnes absentes du fichier détecté
            anciens = self.cfg.get("colonnes_maj") or []
            self.cfg["colonnes_maj"] = ([c for c, v in self._col_vars.items() if v.get()]
                                        + [c for c in anciens if c not in self._col_vars])
        save_config(self.cfg)
    def _open_prod(self):
        d=self._valeur("prod")
        if sp_cx.est_lien(d):
            import webbrowser
            try: return webbrowser.open(sp_cx.analyser_lien(d).url)
            except sp_cx.LienInvalide as e: return messagebox.showinfo("Dossier", f"Lien invalide : {e}")
        if d and os.path.isdir(d):
            try: os.startfile(d)
            except: messagebox.showinfo("Dossier", d)
        else: messagebox.showinfo("Dossier","Dossier Prod IA introuvable.")
    def _fmt(self, s):
        s=int(s); return f"{s}s" if s<60 else f"{s//60}m{s%60:02d}s"
    def _tick(self):
        if self._t_start is None: return
        self.lbl_timer.config(text=f"⏱ {self._fmt(_time.time()-self._t_start)}")
        self.after(500, self._tick)

    # ── Callbacks worker → state ──
    def _cb_phase(self, key, etat):
        self._state["phase"] = (key, etat)

    # ── Timeline ──
    def _build_timeline(self, phases):
        for w in self.frm_timeline.winfo_children(): w.destroy()
        self._phase_w = {}
        for i,(key,lbl) in enumerate(phases):
            chip = tk.Frame(self.frm_timeline, bg="#0a0f1a"); chip.pack(side="left", padx=(0,3))
            dot = tk.Label(chip, text="○", bg="#0a0f1a", fg=C_MUTED, font=(F_BODY,11)); dot.pack(side="left")
            txt = tk.Label(chip, text=lbl, bg="#0a0f1a", fg=C_MUTED, font=(F_BODY,8)); txt.pack(side="left", padx=(2,0))
            self._phase_w[key]=(dot,txt)
            if i < len(phases)-1:
                tk.Label(self.frm_timeline, text="→", bg="#0a0f1a", fg=C_BORDER2, font=(F_BODY,8)).pack(side="left", padx=2)
    def _reset_timeline_ui(self):
        if not hasattr(self, "_phase_w"): return
        for dot,txt in self._phase_w.values():
            dot.config(text="○", fg=C_MUTED); txt.config(fg=C_MUTED, font=(F_BODY,8))
    def _set_phase_ui(self, key, etat):
        w = getattr(self, "_phase_w", {}).get(key)
        if not w: return
        dot,txt = w
        if etat=="run":  dot.config(text="◉", fg=C_AMBER); txt.config(fg=C_AMBER, font=(F_BODY,8,"bold"))
        elif etat=="ok": dot.config(text="●", fg=C_GREEN); txt.config(fg=C_GREEN, font=(F_BODY,8))
        elif etat=="err":dot.config(text="✕", fg=C_RED);   txt.config(fg=C_RED, font=(F_BODY,8,"bold"))

    # ── Poller (main thread) ──
    def _poll(self):
        # Au plus LIGNES_PAR_TOUR lignes par rafraîchissement : vider des milliers de lignes d'un
        # coup figeait l'interface. Le reste passe aux tours suivants (tout est dans le fichier).
        try:
            lot = self._logq[:LIGNES_PAR_TOUR]
            del self._logq[:len(lot)]
            if lot:
                self._log_lot(lot)
        except: pass
        st = self._state
        if "prog" in st: self.lbl_prog.config(text=st["prog"])
        if "phase" in st:
            key, etat = st["phase"]; self._set_phase_ui(key, etat); st.pop("phase", None)
        if "gpos" in st and "gmax" in st:
            self.progress.config(maximum=st["gmax"], value=st["gpos"])
        lignes = st.get("_lignes") or []
        n_lignes = 0
        while lignes and n_lignes < LIGNES_TABLEAU_PAR_TOUR:   # dans l'ordre, sans en perdre, par paquets
            n_lignes += 1
            cle, valeur = lignes.pop(0)
            if cle == "row_insert":
                commune = valeur
                self._reset_timeline_ui()
                iid = f"row_{commune}"
                if not self.tree.exists(iid):
                    self.tree.insert("","end", iid=iid, values=(commune,"","","","","","","🔄 En cours"), tags=("run",))
                    self.tree.tag_configure("run", foreground=C_AMBER)
            else:
                vals, ok = valeur
                iid = f"row_{vals[0]}"
                if self.tree.exists(iid):
                    tag = "ok" if ok else "err"
                    self.tree.item(iid, values=vals, tags=(tag,))
                    self.tree.tag_configure("ok", foreground=C_GREEN)
                    self.tree.tag_configure("err", foreground=C_RED)
        if "stats" in st:
            for k,v in st["stats"].items():
                if k in self._stat_vars: self._stat_vars[k].set(str(v))
        if st.get("done") and not self._logq and not st.get("_lignes"):   # bilan une fois journal ET tableau à jour
            self._finish(st.pop("done")); self._running=False; return
        if self._running:
            self.after(250, self._poll)

    # ── Aperçu ──
    def _preview(self):
        """Aperçu calculé EN ARRIÈRE-PLAN : lister Prod IA et vérifier le dossier SharePoint de
        centaines de communes interroge OneDrive ; fait dans le fil de l'interface, cela la figeait
        (« Ne répond pas ») à chaque collage. Comme dans audit_validation_finale."""
        if self._running: return
        self._save_cfg()
        demande = dict(par_ids=self._by_ids(), texte=self.txt_ids.get("1.0", "end") if self._by_ids() else "",
                       prod=self._valeur("prod"), root=self._valeur("root"))
        self._apercu_gen = gen = getattr(self, "_apercu_gen", 0) + 1
        boite = {}

        def calcul():
            try:
                if sp_cx.est_lien(demande["prod"]) or sp_cx.est_lien(demande["root"]):
                    with Sources(demande["prod"], demande["root"]) as src:      # inventaire par l'API
                        dispo = src.communes_prod()
                        voulues = (list(extraire_ids_imm(demande["texte"])) if demande["par_ids"] else list(dispo))
                        src.verifier_destinations(voulues)
                        boite["r"] = calculer_apercu(**demande, dispo=dispo, existe=src.dest_existe)
                else:
                    boite["r"] = calculer_apercu(**demande)
            except Exception as e: boite["r"] = {"erreur": str(e)}
        threading.Thread(target=calcul, daemon=True).start()

        def attendre():
            if gen != getattr(self, "_apercu_gen", 0) or self._running:
                return                          # périmé : une saisie plus récente a relancé l'aperçu
            if "r" not in boite:
                self.after(100, attendre); return
            self._afficher_apercu(boite["r"])
        self.after(50, attendre)

    def _afficher_apercu(self, a):
        for r in self.tree.get_children(): self.tree.delete(r)
        self.tree.tag_configure("todo", foreground=C_AMBER)
        self.tree.tag_configure("no", foreground=C_RED)
        if a.get("erreur"):
            return self._set_status(f"⚠️ Aperçu impossible : {a['erreur']}", C_AMBER)
        for com, dep, n, statut, ok in a["lignes"]:
            self.tree.insert("","end", values=(com,dep,n,"","—" if n == "—" else "","","",statut),
                             tags=("todo" if ok else "no",))
        self._stat_vars["communes"].set(str(len(a["lignes"])))
        if not a["par_ids"]:
            if not a["lignes"]:
                return self._set_status("📭 Prod IA est vide — rien à ranger", C_MUTED)
            return self._set_status(f"📁 {a['n_ok']} commune(s) à ranger"
                                    + (f" · {a['n_no']} sans destination" if a["n_no"] else ""),
                                    C_ACCENT if a["n_ok"] else C_AMBER)
        if a["nb"]:
            self.lbl_ids.config(text=f"  {a['nb']} ID imm détecté(s) sur {len(a['lignes'])} commune(s)", fg=C_ACCENT)
        elif a["anciens"]:
            self.lbl_ids.config(fg=C_AMBER, text=f"  ⚠️ {a['anciens']} ID erreur reconnu(s), mais la mise à jour se "
                                "fait désormais par ID imm (ex : ID-3806800000IW, IMB/01283/X/03NQ) : collez la colonne « ID imm »")
        else:
            self.lbl_ids.config(text="  Aucun ID imm détecté (formats : ID-3806800000IW, IMB/01283/X/03NQ, IMB-05023-AAACW)", fg=C_MUTED)
        if not a["lignes"]:
            return self._set_status("✍️ Collez des ID imm pour préparer la mise à jour", C_MUTED)
        self._set_status(f"🎯 {a['nb']} ID imm sur {a['n_ok']} commune(s) prête(s)"
                         + (f" · {a['n_no']} non traitable(s)" if a["n_no"] else ""),
                         C_ACCENT if a["n_ok"] else C_AMBER)

    # ── Lancer le rangement ──
    def _run(self):
        self._save_cfg()
        root_sp, prod_ia = self._valeur("root"), self._valeur("prod")
        supprimer = bool(self.var_supp.get())
        for k in ("root", "prod"):
            nom, texte = self._src[k]["titre"], self._valeur(k)
            if self._mode(k) == "sharepoint":
                if not texte:
                    messagebox.showwarning("Lien SharePoint", f"« {nom} » : collez le lien SharePoint du dossier, "
                                           "puis « 🔗 Se connecter » sur cette ligne."); return
                if not sp_cx.est_connecte(texte):
                    etat = self._src[k]
                    raison = ("connexion en cours, patientez" if etat["en_cours"]
                              else f"dernière tentative : {etat['erreur']}" if etat["erreur"] else "non connecté")
                    messagebox.showwarning("Connexion SharePoint requise",
                        f"« {nom} » n'est pas connecté ({raison}).\n\nCliquez sur « 🔗 Se connecter » sur la "
                        f"ligne « {nom} » et identifiez-vous dans la fenêtre du navigateur."); return
            elif not os.path.isdir(texte):
                messagebox.showwarning("Erreur", f"« {nom} » : dossier introuvable.\n{texte or '(vide)'}"); return
        if self._by_ids():
            return self._run_ids(root_sp, prod_ia, supprimer)

        def inventaire():
            src = Sources(prod_ia, root_sp)
            return src, src.communes_prod()
        self._en_fond("🔄 Inventaire du dossier À déposer…", inventaire,
                      lambda r: self._run_commune_confirmer(root_sp, prod_ia, supprimer, *r))

    def _en_fond(self, statut, travail, suite):
        """Exécute `travail` dans un fil (OneDrive / API SharePoint), puis `suite(résultat)` dans l'interface."""
        self.btn_run.config(state="disabled")
        self._set_status(statut, C_ACCENT)
        boite = {}

        def fil():
            try: boite["r"] = travail()
            except Exception as e: boite["e"] = e
        threading.Thread(target=fil, daemon=True).start()

        def attendre():
            if not boite:
                self.after(100, attendre); return
            self.btn_run.config(state="normal")
            if "e" in boite:
                self._set_status(f"⚠️ {boite['e']}", C_AMBER)
                return messagebox.showwarning("Erreur", f"Vérification des dossiers impossible : {boite['e']}")
            suite(boite["r"])
        self.after(100, attendre)

    def _run_commune_confirmer(self, root_sp, prod_ia, supprimer, src, dispo):
        if not dispo:
            src.__exit__(None, None, None)
            messagebox.showinfo("Rien à faire","Prod IA est vide — aucun dossier commune à ranger."); return

        codes = sorted(dispo.keys())
        supp_txt = ("mis à la corbeille SharePoint" if src.prod_lien else "supprimés de Prod IA") if supprimer \
            else "conservés dans Prod IA"
        if not messagebox.askyesno("Rangement",
                f"Ranger {len(codes)} commune(s) : {_apercu(codes, 30)} ?\n\n"
                "• Excel → Dep/commune/ (remplace le vierge)\n"
                "• PPT → Dep/commune/analyse/\n"
                f"• Dossiers {supp_txt} après rangement\n\n"
                "⚠️ Cette action écrase les fichiers SharePoint."):
            src.__exit__(None, None, None); return

        self._start_ui(len(codes), "Rangement", "📦 RANGEMENT EN COURS")

        def do():
            tot={"mode":"commune","communes":0,"lignes":"—","excel":0,"ppt":0,"err":0}
            self._log(f"\n📦 RANGEMENT de {len(codes)} commune(s)", C_ACCENT)
            self._log(f"📂 Source : {src.libelle('prod')}", C_MUTED)
            self._log(f"📂 Cible  : {src.libelle('root')} → DepXX/commune", C_MUTED)
            self._log("─"*50, C_MUTED)
            interrompu = ""
            try:
                with src, PowerPointALaDemande() as pp:
                    for i,commune in enumerate(codes,1):
                        self._state["gpos"]=i-1
                        self._state["prog"]=f"Commune {i}/{len(codes)} — {commune}"
                        self._state["row_insert"]=commune
                        if interrompu:
                            tot["err"]+=1
                            self._state["row_update"] = ((commune,get_dep(commune),"—","","—","","","⏸️ Reporté"), False)
                            self._state["gpos"]=i; self._state["stats"]=dict(tot)
                            continue
                        self._log(f"\n📍 Commune {commune}  ({i}/{len(codes)})", C_AMBER)
                        libelle = "❌ Dest. absente"
                        try:
                            if src.prod_lien and src.root_lien:
                                # Deux liens SharePoint : copie sur le serveur, rien ne transite par le poste
                                stats = ranger_commune_serveur(src, commune, supprimer, self._log,
                                                               phase_fn=self._cb_phase, ppt=pp)
                            else:
                                ch = src.preparer(commune, ppt=pp)
                                stats = ranger_commune(ch.prod_ia, ch.root_sp, commune, ch.dossier_src, supprimer,
                                                       self._log, phase_fn=self._cb_phase, publier=ch.publier,
                                                       ppt_coedition=pp)
                                ch.finaliser(self._log)
                        except Exception as e:
                            stats, libelle = None, "❌ SharePoint" if src.distant else "❌ Erreur"
                            raison = self._raison_sharepoint(e)
                            self._log(f"  ❌ {raison}", C_RED)
                            if isinstance(e, (sp_rest.AuthentificationRequise, sp_rest.TelechargementInterdit)):
                                interrompu = raison
                        if src.session_expiree and not interrompu:
                            interrompu = sp_cx_message_session(src.session_expiree)
                        if interrompu:
                            self._log(f"\n⛔ Lot interrompu : {interrompu}", C_RED)
                        self._state["gpos"]=i
                        if stats is not None:
                            tot["communes"]+=1; tot["excel"]+=stats["excel"]
                            tot["ppt"]+=stats["ppt"]; tot["err"]+=stats["err"]
                            ok = stats["err"]==0
                            statut = "✅ Rangé" if ok else f"⚠️ {stats['err']} erreur(s)"
                            self._state["row_update"] = ((commune,get_dep(commune),"—",stats["excel"],"—",
                                                          stats["ppt"],stats["err"],statut), ok)
                        else:
                            tot["err"]+=1
                            self._state["row_update"] = ((commune,get_dep(commune),"—","","—","","",libelle), False)
                        self._state["stats"]=dict(tot)
                    if not interrompu:
                        self._supprimer_adeposer(src, supprimer)
            except Exception as e:
                tot["err"]+=1
                self._log(f"\n❌ Traitement interrompu : {e}", C_RED)
            el=_time.time()-self._t_start
            self._log(f"\n🎉 TERMINÉ — {tot['communes']} commune(s) en {self._fmt(el)}", C_GREEN)
            self._log(f"  Excel:{tot['excel']} · PPT:{tot['ppt']} · Erreurs:{tot['err']}", C_MUTED)
            tot["_el"]=el; self._state["done"]=tot

        threading.Thread(target=do, daemon=True).start()

    def _run_ids(self, root_sp, prod_ia, supprimer):
        groupes = self._ids()
        if not groupes:
            anciens = sum(len(v) for v in extraire_ids(self.txt_ids.get("1.0", "end")).values())
            messagebox.showinfo("Rien à faire", "Aucun ID imm valide détecté (formats : ID-3806800000IW, IMB/01283/X/03NQ, IMB-05023-AAACW)."
                                + (f"\n\n{anciens} ID erreur reconnu(s) : la mise à jour se fait désormais par "
                                   "ID imm, qui désigne une ligne précise. Collez la colonne « ID imm »." if anciens else ""))
            return
        ppt_mode = self._ppt_mode()
        codes = list(groupes)
        nb = sum(len(v) for v in groupes.values())
        ppt_txt = {"remplacer": "PPT → remplacés par ceux de Prod IA",
                   "modifier":  "PPT → Analyse et Lien Street View modifiés (colonnes Remarque / Lien Street View)",
                   None:        "PPT → non traités"}[ppt_mode]
        if ppt_mode:
            ppt_txt += (" ; PPT ouvert par quelqu'un → co-édition PowerPoint (zones seules, ou diapositives)"
                        if self._ppt_ok is not False else " ; PPT ouvert par quelqu'un → en attente (PowerPoint absent)")
        colonnes = self._colonnes_maj()
        if colonnes is None and ppt_mode is not None:
            # Les PPT n'ont pas besoin des colonnes : on peut les traiter sans toucher à l'Excel
            if not messagebox.askyesno("Colonnes non détectées",
                    "Les colonnes Excel n'ont pas pu être détectées.\n\n"
                    "Traiter uniquement les PPT (aucun Excel ne sera modifié) ?\n\n"
                    "Pour mettre aussi l'Excel à jour, répondez Non puis cliquez sur 🔍 Détecter "
                    "ou 📂 Choisir un fichier…"):
                return
            colonnes = []
        if colonnes is None:
            # Jamais « toutes les colonnes » à l'aveugle : une valeur vide efface l'ancienne
            messagebox.showwarning("Colonnes non détectées",
                "Les colonnes Excel n'ont pas pu être détectées : rien n'est lancé, pour ne pas "
                "écraser des colonnes que vous n'auriez pas choisies.\n\n"
                "Dans « Colonnes Excel à mettre à jour », cliquez sur 🔍 Détecter (la raison s'affiche "
                "sous les boutons) ou sur 📂 Choisir un fichier… pour indiquer un Excel audit.")
            return
        if not colonnes:
            excel_txt = "Excel → non modifié (aucune colonne cochée)"
        else:
            apercu = ", ".join(colonnes[:6]) + (f" … (+{len(colonnes)-6})" if len(colonnes) > 6 else "")
            excel_txt = (f"Excel → lignes de ces ID, {len(colonnes)} colonne(s) : {apercu} "
                         "(une valeur vide dans Prod IA efface l'ancienne)")
        if colonnes == [] and ppt_mode is None:
            messagebox.showinfo("Rien à faire", "Aucune colonne Excel cochée et aucune option PPT : rien à mettre à jour."); return
        supp_txt = ("supprimés de Prod IA (s'ils ne contiennent pas d'autres ID)" if supprimer
                    else "conservés dans Prod IA")
        excel_com = bool(self.var_excel_com.get()) and self._excel_ok
        if sp_cx.est_lien(root_sp):
            ecriture_txt = ("Écriture → API SharePoint avec votre session : remplacement seulement si le fichier "
                            "n'a pas changé depuis sa lecture (sinon relu et refait) ; fichier ouvert par "
                            "quelqu'un → co-édition Excel" + (" (Excel pour chaque fichier : case cochée)" if excel_com
                                                               else "" if self._excel_ok else " indisponible : ID en attente"))
        elif excel_com:
            ecriture_txt = "Écriture → via Excel, en co-édition SharePoint (valeurs vérifiées)"
        elif self._excel_ok:
            ecriture_txt = ("Écriture → via Excel (co-édition) pour les fichiers synchronisés SharePoint ou "
                            "ouverts ; réécriture directe des autres")
        else:
            ecriture_txt = ("Écriture → réécriture du fichier ; un fichier ouvert n'est PAS modifié "
                            "(Excel indisponible pour la co-édition)")
        if supprimer and sp_cx.est_lien(prod_ia):
            supp_txt = "mis à la corbeille SharePoint (s'ils ne contiennent pas d'autres ID)"
        # Bilan préalable EN ARRIÈRE-PLAN (OneDrive ou API SharePoint pour chaque commune), puis confirmation
        def verifier():
            src = Sources(prod_ia, root_sp)
            dispo = src.communes_prod()
            # ID imm dont la commune lue dans l'ID (ID-04152…, IMB/04152/…) n'a pas de dossier : cherchés
            # dans les Excel des communes présentes (ligne rattachée à une commune voisine).
            g2, deplaces = rattacher_ids(groupes, dispo, src.excel_prod)
            c2 = list(g2)
            src.verifier_destinations([c for c in c2 if c in dispo])
            return (src, dispo, [c for c in c2 if c not in dispo],
                    [c for c in c2 if c in dispo and not src.dest_existe(c)], g2, c2, deplaces)
        self._en_fond(f"🔄 Vérification des dossiers de {len(codes)} commune(s)…", verifier,
                      lambda r: self._run_ids_confirmer(root_sp, prod_ia, supprimer, r[4], r[5], nb, ppt_mode,
                                                        ppt_txt, colonnes, excel_txt, supp_txt, excel_com,
                                                        ecriture_txt, *r[:4], deplaces=r[6]))

    def _run_ids_confirmer(self, root_sp, prod_ia, supprimer, groupes, codes, nb, ppt_mode, ppt_txt,
                           colonnes, excel_txt, supp_txt, excel_com, ecriture_txt, src, dispo, sans_prod, sans_sp,
                           deplaces=None):
        prealable = ""
        if deplaces:
            exemples = ", ".join(f"{i} → {n}" for i, (_a, n) in list(deplaces.items())[:4])
            prealable += (f"ℹ️ {len(deplaces)} ID imm portent le code d'une autre commune, mais leur ligne est dans "
                          f"l'Excel d'une commune de Prod IA : traités avec celle-ci ({exemples}"
                          + (" …" if len(deplaces) > 4 else "") + ").\n")
        if sans_prod:
            prealable += (f"⚠️ {len(sans_prod)} commune(s) sur {len(codes)} n'ont PAS de dossier dans Prod IA "
                          f"({_apercu(sans_prod)}) : déjà rangées lors d'un précédent dispatch (dossier supprimé "
                          "après succès) ou pas encore déposées. Elles seront signalées sans être traitées.\n")
        if sans_sp:
            prealable += f"⚠️ {len(sans_sp)} commune(s) sans dossier SharePoint ({_apercu(sans_sp)}).\n"
        if not messagebox.askyesno("Mise à jour par ID imm",
                f"Mettre à jour {nb} ID imm sur {len(codes)} commune(s) : {_apercu(codes, 12)} ?\n\n"
                + (prealable + "\n" if prealable else "") +
                f"• {excel_txt}\n"
                f"• {ecriture_txt}\n"
                f"• {ppt_txt}\n"
                "• Onglet Audit → filtres retirés, lignes et colonnes masquées réaffichées\n"
                f"• Dossiers {supp_txt}\n\n"
                "Les ID non appliqués seront ajoutés à la liste « ID en attente »."):
            src.__exit__(None, None, None); return

        self._start_ui(len(codes), "Mise à jour ID", "🎯 MISE À JOUR PAR ID EN COURS")

        def do():
            tot={"mode":"ids","communes":0,"lignes":0,"excel":0,"ppt":0,"err":0}
            echecs, reussis = {}, []
            self._log(f"\n🎯 MISE À JOUR de {nb} ID imm sur {len(codes)} commune(s)", C_ACCENT)
            self._log(f"📂 Source : {src.libelle('prod')}", C_MUTED)
            self._log(f"📂 Cible  : {src.libelle('root')} → DepXX/commune", C_MUTED)
            self._log(f"📊 {excel_txt}", C_MUTED)
            self._log(f"🔐 {ecriture_txt}", C_MUTED)
            self._log(f"🖼️  {ppt_txt}", C_MUTED)
            if prealable:
                self._log("\n" + prealable.rstrip(), C_AMBER)
            self._log("─"*50, C_MUTED)
            # Session surveillée : fil COM dédié + relance d'Excel s'il ne répond plus.
            # PPT seuls (aucune colonne cochée) : Excel n'est pas lancé du tout.
            # Voie d'écriture choisie fichier par fichier (services/ecriture.py) : co-édition Excel
            # si la case est cochée, si le fichier est synchronisé avec SharePoint ou s'il est
            # ouvert ; réécriture directe seulement d'un fichier local libre.
            fabrique = ((lambda: SessionExcelSurveillee(visible=self.cfg.get("excel_visible", False),
                                                        delai_occupe_s=self.cfg.get("excel_delai_occupe_s", 120),
                                                        delai_blocage_s=self.cfg.get("excel_delai_blocage_s", 120)))
                        if self._excel_ok else None)
            session = SessionEcriture(fabrique, toujours_excel=excel_com) if colonnes else nullcontext()
            # PPT ouvert par quelqu'un (verrou local ~$ ou SharePoint) : PowerPoint, démarré à la
            # demande, l'écrit en co-édition au lieu de le laisser de côté.
            pp = PowerPointALaDemande() if ppt_mode else nullcontext()
            reprises = int(self.cfg.get("reprises_verrou", 1)); delai_reprise = float(self.cfg.get("delai_reprise_s", 60))
            try:
                # Disjoncteur du lot : si OneDrive bloque plusieurs communes d'affilée, une pause,
                # puis arrêt du lot (les communes restantes passent en attente) plutôt que
                # d'enchaîner des centaines d'échecs.
                ko_suite, pause_faite, interrompu = 0, False, ""
                err_commune = {}            # erreurs du 1er passage, remplacées par celles d'un nouvel essai
                ppt_commune = {}            # PPT déjà comptés (un nouvel essai les refait : pas de double compte)
                with src, session as xl, pp as ppt:
                    for i,commune in enumerate(codes,1):
                        ids = groupes[commune]; dep = get_dep(commune)
                        self._state["gpos"]=i-1
                        self._state["prog"]=f"Commune {i}/{len(codes)} — {commune} ({len(ids)} ID)"
                        self._state["row_insert"]=commune
                        if interrompu:
                            echecs.update({x: f"lot interrompu : {interrompu}" for x in ids})
                            self._state["row_update"] = ((commune,dep,len(ids),"","","","","⏸️ Reporté"), False)
                            self._state["gpos"]=i; self._state["stats"]=dict(tot)
                            continue
                        self._log(f"\n📍 Commune {commune}  ({i}/{len(codes)}) — {', '.join(ids)}", C_AMBER)
                        try:
                            if commune in dispo:
                                ch = src.preparer(commune, ids, ppt_mode, excel=bool(colonnes), ppt=ppt)
                                stats = ranger_ids(ch.root_sp, commune, ch.dossier_src, ids, ppt_mode,
                                                   supprimer, self._log, phase_fn=self._cb_phase, colonnes=colonnes,
                                                   maj_excel=ch.maj_excel(xl), publier=ch.publier,
                                                   ppt_coedition=ppt)
                                ch.finaliser(self._log)
                            else:       # signalée sans rien télécharger
                                stats = ranger_ids(src.root_local, commune, None, ids, ppt_mode, supprimer,
                                                   self._log, phase_fn=self._cb_phase, colonnes=colonnes)
                        except Exception as e:
                            raison = self._raison_sharepoint(e)
                            self._log(f"  ❌ {raison}", C_RED)
                            stats = {"bloquant": raison, "echecs": {x: raison for x in ids}}
                            if isinstance(e, (sp_rest.AuthentificationRequise, sp_rest.TelechargementInterdit)):
                                interrompu = raison
                        if src.session_expiree and not interrompu:
                            interrompu = sp_cx_message_session(src.session_expiree)
                        if interrompu:
                            self._log(f"\n⛔ Lot interrompu : {interrompu}. Les {len(codes) - i} commune(s) "
                                      "restantes passent en attente.", C_RED)
                        self._state["gpos"]=i
                        if stats is not None and stats.get("bloquant"):
                            tot["err"]+=1
                            echecs.update(stats["echecs"])
                            self._state["row_update"] = ((commune,dep,len(ids),"","","","",
                                                          _statut_bloquant(stats["bloquant"])), False)
                        elif stats is not None:
                            tot["communes"]+=1
                            for k in ("lignes","excel","ppt","err"): tot[k]+=stats[k]
                            err_commune[commune] = stats["err"]; ppt_commune[commune] = stats["ppt"]
                            echecs.update(stats["echecs"])
                            reussis += [x for x in ids if x not in stats["echecs"]]
                            ok = stats["err"]==0
                            if any("verrouillé par" in r for r in stats["echecs"].values()):
                                statut = "🔒 Verrouillé"
                            elif stats.get("onedrive_ko"):
                                statut = "☁️ Refus OneDrive"
                            else:
                                statut = "✅ Mis à jour" if ok else f"⚠️ {stats['err']} erreur(s)"
                            self._state["row_update"] = ((commune,dep,len(ids),stats["excel"],stats["lignes"],
                                                          stats["ppt"],stats["err"],statut), ok)
                        else:
                            tot["err"]+=1
                            echecs.update({x: "commune non traitée (voir journal)" for x in ids})
                            self._state["row_update"] = ((commune,dep,len(ids),"","","","","❌ Non traité"), False)
                        self._state["stats"]=dict(tot)
                        if stats is not None and stats.get("onedrive_ko"):
                            ko_suite += 1
                        elif stats is not None:
                            ko_suite = 0
                        if ko_suite >= SEUIL_COMMUNES_ONEDRIVE_KO:
                            ko_suite = 0
                            if not pause_faite:
                                pause_faite = True
                                self._log(f"\n⏸️ OneDrive a refusé les PPT de {SEUIL_COMMUNES_ONEDRIVE_KO} communes "
                                          f"de suite : pause de {PAUSE_ONEDRIVE_S} s pour le laisser se rétablir…", C_AMBER)
                                _time.sleep(PAUSE_ONEDRIVE_S)
                            else:
                                interrompu = "OneDrive refusait les opérations, rejouez plus tard"
                                self._log(f"\n⛔ OneDrive refuse toujours les opérations : lot interrompu. Les "
                                          f"{len(codes) - i} commune(s) restantes passent en attente. Vérifiez OneDrive "
                                          "(lancé, connecté, non suspendu, espace disque) puis « Charger les ID en "
                                          "attente ».", C_RED)
                    # Fichiers ouverts par quelqu'un (hors extraits) : nouveaux essais après un délai,
                    # le temps qu'il soit fermé ou passe en co-édition — comme audit_validation_finale.
                    for tour in range(1, reprises + 1):
                        if interrompu:
                            break
                        a_rejouer = {c: [x for x in groupes[c] if x in echecs and _ouvert_ailleurs(echecs[x])]
                                     for c in codes}
                        a_rejouer = {c: v for c, v in a_rejouer.items() if v}
                        if not a_rejouer:
                            break
                        self._log(f"\n⏳ {sum(map(len, a_rejouer.values()))} ID refusé(s) car leur fichier est ouvert "
                                  f"({_apercu(a_rejouer, 6)}) : nouvel essai {tour}/{reprises} dans "
                                  f"{delai_reprise:.0f} s", C_AMBER)
                        self._state["prog"] = f"⏳ Fichiers ouverts : nouvel essai dans {delai_reprise:.0f} s"
                        _time.sleep(delai_reprise)
                        for commune, ids in a_rejouer.items():
                            dep = get_dep(commune)
                            self._log(f"\n🔁 Commune {commune} — nouvel essai : {', '.join(ids)}", C_AMBER)
                            self._state["prog"] = f"Nouvel essai {tour}/{reprises} — {commune}"
                            try:
                                ch = src.preparer(commune, ids, ppt_mode, excel=bool(colonnes), ppt=ppt)
                                st = ranger_ids(ch.root_sp, commune, ch.dossier_src, ids, ppt_mode, supprimer,
                                                self._log, phase_fn=self._cb_phase, colonnes=colonnes,
                                                maj_excel=ch.maj_excel(xl), publier=ch.publier, ppt_coedition=ppt)
                                ch.finaliser(self._log)
                            except Exception as e:
                                self._log(f"  ❌ {self._raison_sharepoint(e)}", C_RED)
                                continue
                            if st.get("bloquant"):
                                continue
                            tot["lignes"] += st["lignes"]; tot["ppt"] += max(0, st["ppt"] - ppt_commune.get(commune, 0))
                            tot["err"] += st["err"] - err_commune.get(commune, 0); err_commune[commune] = st["err"]
                            for x in ids:
                                if x in st["echecs"]:
                                    echecs[x] = st["echecs"][x]
                                else:
                                    echecs.pop(x, None); reussis.append(x)
                            restant = [x for x in groupes[commune] if x in echecs]
                            statut = "✅ Mis à jour (nouvel essai)" if not restant else f"⚠️ {len(restant)} ID en attente"
                            self._state["row_update"] = ((commune,dep,len(groupes[commune]),st["excel"],st["lignes"],
                                                          st["ppt"],len(restant),statut), not restant)
                            self._state["stats"]=dict(tot)
            except ExcelIndisponible as e:
                tot["err"]+=1
                echecs.update({x: f"Excel indisponible : {e}" for c in codes for x in groupes[c] if x not in reussis})
                self._log(f"\n❌ {e} — aucune écriture Excel faite. Décochez « Écrire via Excel » pour "
                          "utiliser la réécriture du fichier.", C_RED)
            except Exception as e:
                tot["err"]+=1
                echecs.update({x: f"interrompu : {e}" for c in codes for x in groupes[c]
                               if x not in reussis and x not in echecs})
                self._log(f"\n❌ Traitement interrompu : {e}", C_RED)
            el=_time.time()-self._t_start
            liste = attente.mettre_a_jour(ATTENTE_FILE, echecs, reussis)
            entete = "🎉 TERMINÉ" if not echecs else "⚠️ TERMINÉ AVEC DES ÉCHECS"
            self._log(f"\n{entete} — {tot['communes']} commune(s) traitée(s) sur {len(codes)} en {self._fmt(el)}",
                      C_GREEN if not echecs else C_AMBER)
            self._log(f"  Lignes:{tot['lignes']} · PPT:{tot['ppt']} · Erreurs:{tot['err']}", C_MUTED)
            if echecs:
                self._journal_echecs(echecs, len(liste))
            else:
                self._log(f"\n✅ Tous les ID ont été appliqués" +
                          (f" · {len(liste)} ID restent en attente d'un précédent dispatch" if liste else ""), C_GREEN)
            if not interrompu:
                self._supprimer_adeposer(src, supprimer)
            tot["echecs"]=len(echecs); tot["attente"]=len(liste)
            tot["_el"]=el; self._state["done"]=tot

        threading.Thread(target=do, daemon=True).start()

    def _journal_echecs(self, echecs, total_attente):
        """Bilan des échecs regroupés par cause (au lieu de N lignes « ID : raison »),
        plus un rapport CSV complet."""
        groupes = attente.regrouper(echecs)
        self._log(f"\n⏳ {len(echecs)} ID non appliqué(s), {len(groupes)} cause(s) → liste « ID en attente » "
                  f"({total_attente} au total) :", C_AMBER)
        for g in groupes[:15]:
            self._log(f"   • {len(g['ids'])} ID · {len(g['communes'])} commune(s) : {g['cause']}", C_AMBER)
            self._log(f"       ex. : {_apercu(g['ids'], 6)}", C_MUTED)
        if len(groupes) > 15:
            self._log(f"   • … {len(groupes) - 15} autre(s) cause(s) : voir le rapport", C_AMBER)
        try:
            chemin = attente.ecrire_rapport(RAPPORTS_DIR, echecs)
            self._log(f"📄 Détail de chaque ID (à ouvrir dans Excel) : {chemin}", C_ACCENT)
        except OSError as e:
            self._log(f"⚠️ Rapport CSV non écrit : {e}", C_AMBER)

    def _start_ui(self, n, hdr, status):
        for r in self.tree.get_children(): self.tree.delete(r)
        for k in self._stat_vars: self._stat_vars[k].set("...")
        self.btn_run.config(state="disabled")
        self._show_debug(); self._set_hdr(hdr, C_GREEN)
        self._build_timeline(PHASES)
        self._set_status(status, C_GREEN, "#0a2018")
        self.progress.config(style="green.Horizontal.TProgressbar")
        self.progress["value"]=0; self.progress["maximum"]=n
        self._t_start=_time.time(); self._tick()
        self._logq=[]; self._state=_EtatPartage(gmax=n, gpos=0); self._running=True
        self._ouvrir_journal(hdr)
        self.after(250, self._poll)

    def _supprimer_adeposer(self, src, supprimer):
        """Supprime le dossier "À déposer" entier s'il est vide (tout rangé) — jamais sur SharePoint.
        Appelé depuis le fil de traitement : `supprimer` est lu AVANT le lancement. Lire une case
        Tkinter (var_supp.get()) depuis un autre fil que celui de l'interface peut planter l'outil."""
        if not (supprimer and self.cfg.get("supp_adeposer", True)): return
        src.supprimer_si_vide(self._log)
        if getattr(src, "prod_supprime", False):
            self._state["prod_supprime"] = True       # affiché par _finish, dans le fil de l'interface

    @staticmethod
    def _raison_sharepoint(e):
        """Explication d'un échec de préparation d'une commune (API SharePoint, disque…)."""
        if isinstance(e, sp_rest.TelechargementInterdit):
            return "SharePoint : téléchargement interdit depuis cet appareil (accès conditionnel de l'organisation)"
        if isinstance(e, sp_rest.AuthentificationRequise):
            return sp_cx_message_session(e)
        return f"SharePoint : {e}" if isinstance(e, (OSError, RuntimeError)) else f"erreur : {e}"

    def _ouvrir_journal(self, titre):
        """Journal complet du lot dans un fichier : l'affichage, lui, est limité."""
        try:
            os.makedirs(RAPPORTS_DIR, exist_ok=True)
            self._journal_chemin = os.path.join(RAPPORTS_DIR, f"journal_{_time.strftime('%Y-%m-%d_%H%M%S')}.txt")
            self._journal = open(self._journal_chemin, "w", encoding="utf-8")
            self._journal.write(f"{titre} — {_time.strftime('%d/%m/%Y %H:%M:%S')}\n")
        except OSError:
            self._journal = self._journal_chemin = None

    def _fermer_journal(self):
        with self._journal_verrou:
            f, self._journal = self._journal, None
        if f is not None:
            try: f.close()
            except OSError: pass

    def _finish(self, tot):
        el=tot.get("_el",0); self._t_start=None
        if self._state.get("prod_supprime") and self._mode("prod") == "sharepoint":
            sp_cx.oublier_lien(self._valeur("prod"))
            self._src["prod"]["erreur"] = ("dossier du lot mis à la corbeille du site (vide) — collez le lien du "
                                           "prochain lot, puis « 🔗 Se connecter »")
            self._maj_source("prod")
        self._fermer_journal()
        if self._journal_chemin:
            self._log_lot([(f"📄 Journal complet : {self._journal_chemin}", C_ACCENT)])
        self.btn_run.config(state="normal"); self._set_hdr("Prêt", C_GREEN)
        par_ids = tot.get("mode") == "ids"
        detail = f"{tot['lignes']} ligne(s)" if par_ids else f"{tot['ppt']} PPT"
        if tot.get("echecs"):
            self._set_status(f"⚠️ TERMINÉ — {detail} · {tot['echecs']} ID non appliqué(s) → voir « ID en attente »",
                             C_AMBER, "#1f1608")
        else:
            self._set_status(f"🎉 TERMINÉ — {tot['communes']} commune(s) · {detail} en {self._fmt(el)}", C_GREEN, "#0a2018")
        try: self.bell()
        except: pass
        if par_ids:
            self._maj_attente_ui()
            icone = "⚠️" if tot.get("echecs") else "✅"
            corps = (f"{icone} {tot['communes']} commune(s) traitée(s) en {self._fmt(el)}\n\n"
                     f"Lignes Excel mises à jour : {tot['lignes']}\nPPT traités : {tot['ppt']}\n"
                     f"ID non appliqués : {tot.get('echecs', 0)}"
                     + (" → liste « ID en attente » (détail dans le journal)\n" if tot.get("echecs") else "\n"))
        else:
            corps = (f"✅ {tot['communes']} commune(s) rangée(s) en {self._fmt(el)}\n\n"
                     f"Excel remplacés : {tot['excel']}\nPPT déposés : {tot['ppt']}\n")
        messagebox.showinfo("Terminé", corps + f"Erreurs : {tot['err']}\n\n"
                            + ("Fichiers écrits directement sur SharePoint." if self._mode("root") == "sharepoint"
                               else "OneDrive synchronise vers SharePoint."))
