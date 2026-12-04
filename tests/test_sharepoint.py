"""Sources SharePoint par lien (connexion navigateur + API), contre un faux SharePoint local.

Le faux serveur expose, sur une arborescence de test, les appels de SharePoint Online utilisés
par l'outil (lecture, ETag, If-Match, dépôt, création de dossier, corbeille, verrou) et refuse
toute requête sans le cookie de session ``FedAuth`` (comme dans audit_validation_finale).
"""
import http.server
import json
import os
import re
import shutil
import threading
from datetime import datetime, timezone
from urllib.parse import unquote, urlsplit

import pytest
from openpyxl import Workbook, load_workbook

from dispatch_sna.services import chemins
from dispatch_sna.services.dispatcher import ranger_commune, ranger_ids
from dispatch_sna.services.sharepoint import connexion as cx
from dispatch_sna.services.sharepoint import rest
from dispatch_sna.services.sharepoint.sources import Sources, detecter_colonnes

from .fichiers import ppt_babayaga, ppt_bp, textes

HOTE = "contoso.sharepoint.com"
AUDIT = "/sites/SNA/Shared Documents/Audit"
DEPOT = "/sites/SNA/Shared Documents/Prod IA/A deposer"
LIEN_AUDIT = "https://contoso.sharepoint.com/sites/SNA/Shared%20Documents/Audit"
LIEN_DEPOT = "https://contoso.sharepoint.com/sites/SNA/Shared%20Documents/Prod%20IA/A%20deposer"
BIBLIO = "/sites/SNA/Shared Documents"
_APPEL = re.compile(r"^/sites/SNA/_api/web/(?P<res>GetFolderByServerRelativePath|GetFileByServerRelativePath)"
                    r"\(decodedurl='(?P<chemin>.*?)'\)(?P<suite>/[^?]*)?(?:\?(?P<q>.*))?$")
IMM, IMM2 = "ID-3806800000IW", "ID-3806800000AB"


class _FauxSharePoint(http.server.BaseHTTPRequestHandler):
    racine = ""
    versions: dict = {}
    verrouilles: set = set()
    extraits: dict = {}
    avant_ecriture = None
    ignorer_ecritures = False      # simule un serveur qui « perd » l'écriture (relecture)
    appels: list = []
    seuil = None                   # « seuil d'affichage de liste » (5 000 sur le vrai SharePoint)
    page = 3                       # éléments par page de RenderListDataAsStream

    def _trop_gros(self, local):
        return type(self).seuil is not None and os.path.isdir(local) and len(os.listdir(local)) > type(self).seuil

    def _refus_seuil(self):
        return self._envoyer(500, {"odata.error": {"code": "-2147024860, Microsoft.SharePoint.SPQueryThrottledException",
                                                   "message": {"value": "L’opération tentée est interdite, car elle "
                                                               "dépasse le seuil d’affichage de liste."}}})

    def log_message(self, *a):
        pass

    def _etag(self, local):
        return f'"{{AAAA}},{type(self).versions.get(local, 1)}"'

    def _local(self, chemin):
        if not chemin.startswith(BIBLIO):
            return None
        return os.path.join(self.racine, *[p for p in chemin[len(BIBLIO):].split("/") if p])

    def _envoyer(self, code, corps, type_="application/json", entetes=None):
        donnees = corps if isinstance(corps, bytes) else json.dumps(corps).encode()
        self.send_response(code)
        for k, v in (entetes or {}).items():
            self.send_header(k, v)
        self.send_header("Content-Type", type_)
        self.send_header("Content-Length", str(len(donnees)))
        self.end_headers()
        self.wfile.write(donnees)

    def _autorise(self):
        return "FedAuth=valide" in (self.headers.get("Cookie") or "")

    def _analyser(self):
        brut = urlsplit(self.path)
        m = _APPEL.match(unquote(brut.path) + ("?" + unquote(brut.query) if brut.query else ""))
        if not m:
            return None
        return m, self._local(m.group("chemin").replace("''", "'")), m.group("suite") or "", m.group("q") or ""

    def do_GET(self):
        type(self).appels.append("GET " + unquote(self.path))
        if not self._autorise():
            return self._envoyer(403, {"odata.error": {"message": {"value": "Accès refusé"}}})
        a = self._analyser()
        if not a:
            return self._envoyer(400, {})
        m, local, suite, q = a
        if m.group("res") == "GetFileByServerRelativePath":
            if not (local and os.path.isfile(local)):
                return self._envoyer(404, {"odata.error": {"message": {"value": "fichier introuvable"}}})
            if suite == "/$value":
                return self._envoyer(200, open(local, "rb").read(), "application/octet-stream",
                                     {"ETag": self._etag(local)})
            if suite == "/LockedByUser":
                return self._envoyer(200, {"Title": "Collègue Martin"} if local in type(self).verrouilles
                                     else {"odata.null": True})
            qui = type(self).extraits.get(local)
            return self._envoyer(200, {"ETag": self._etag(local), "CheckOutType": 0 if qui else 2,
                                       "CheckedOutByUser": {"Title": qui} if qui else None})
        if not local or not os.path.isdir(local):
            return self._envoyer(404, {"odata.error": {"message": {"value": "introuvable"}}})
        if suite == "":
            return self._envoyer(200, {"Exists": True})
        if suite in ("/Files", "/Folders") and self._trop_gros(local):
            return self._refus_seuil()
        if suite == "/Files":
            return self._envoyer(200, {"value": _fichiers(local)})
        if suite == "/Folders":
            dossiers = [n for n in sorted(os.listdir(local)) if os.path.isdir(os.path.join(local, n))]
            if "$expand=Files" in q:
                return self._envoyer(200, {"value": [{"Name": n, "Files": _fichiers(os.path.join(local, n))}
                                                     for n in dossiers]})
            return self._envoyer(200, {"value": [{"Name": n} for n in dossiers]})
        return self._envoyer(400, {})

    def do_POST(self):
        cls = type(self)
        cls.appels.append("POST " + unquote(self.path))
        corps = self.rfile.read(int(self.headers.get("Content-Length") or 0))
        if not self._autorise():
            return self._envoyer(403, {"odata.error": {"message": {"value": "Accès refusé"}}})
        if self.path == "/sites/SNA/_api/contextinfo":
            return self._envoyer(200, {"FormDigestValue": "jeton-valide"})
        if self.headers.get("X-RequestDigest") != "jeton-valide":
            return self._envoyer(403, {"odata.error": {"message": {"value": "jeton invalide"}}})
        dossier = re.match(r"^/sites/SNA/_api/web/Folders/AddUsingPath\(decodedurl='(.*)'\)$", unquote(self.path))
        if dossier:
            os.makedirs(self._local(dossier.group(1)), exist_ok=True)
            return self._envoyer(200, {})
        flux = re.match(r"^/sites/SNA/_api/web/GetList\(@l\)/RenderListDataAsStream\?@l='(.*?)'(?:&(.*))?$",
                        unquote(self.path))
        if flux:                                    # lecture PAR PAGES (contourne le seuil)
            assert "RowLimit Paged='TRUE'" in json.loads(corps)["parameters"]["ViewXml"]
            local = self._local(json.loads(corps)["parameters"]["FolderServerRelativeUrl"])
            noms = sorted(os.listdir(local))
            debut = int(dict(x.split("=") for x in (flux.group(2) or "").split("&") if x).get("PageFirstRow", 1)) - 1
            tranche = noms[debut:debut + cls.page]
            rep = {"Row": [{"FileLeafRef": n, "FSObjType": "1" if os.path.isdir(os.path.join(local, n)) else "0",
                            "Modified": "04/12/2026 15:03"} for n in tranche]}
            if debut + cls.page < len(noms):
                rep["NextHref"] = f"?Paged=TRUE&p_ID={debut + cls.page}&PageFirstRow={debut + cls.page + 1}"
            return self._envoyer(200, rep)
        a = self._analyser()
        if not a:
            return self._envoyer(400, {})
        m, local, suite, _q = a
        if suite == "/recycle()" and self._trop_gros(local):
            return self._refus_seuil()
        if suite == "/recycle()":
            corbeille = os.path.join(self.racine, "_corbeille")
            os.makedirs(corbeille, exist_ok=True)
            shutil.move(local, os.path.join(corbeille, os.path.basename(local)))
            return self._envoyer(200, {})
        copie = re.match(r"^/copyTo\(strnewurl='(.*)',boverwrite=true\)$", suite)
        if copie:                                   # copie SUR le serveur (même site)
            cible = self._local(copie.group(1).replace("''", "'"))
            if cible in cls.verrouilles:
                return self._envoyer(423, {"odata.error": {"message": {"value": "The file is locked"}}})
            if not os.path.isdir(os.path.dirname(cible)):
                return self._envoyer(404, {"odata.error": {"message": {"value": "dossier cible introuvable"}}})
            shutil.copyfile(local, cible)
            cls.versions[cible] = cls.versions.get(cible, 1) + 1
            return self._envoyer(200, {})
        ajout = re.match(r"^/Files/AddUsingPath\(decodedurl='(.*)',overwrite=true\)$", suite)
        if ajout:
            cible = os.path.join(local, ajout.group(1).replace("''", "'"))
            if cible in cls.verrouilles:
                return self._envoyer(423, {"odata.error": {"message": {"value": "The file is locked"}}})
            with open(cible, "wb") as f:
                f.write(corps)
            cls.versions[cible] = cls.versions.get(cible, 1) + 1
            return self._envoyer(200, {})
        if suite != "/$value" or self.headers.get("X-HTTP-Method") != "PUT":
            return self._envoyer(400, {})
        if cls.avant_ecriture:
            cls.avant_ecriture(local)
        if local in cls.verrouilles:
            return self._envoyer(423, {"odata.error": {"message": {"value": "The file is locked for shared use"}}})
        if self.headers.get("If-Match") not in ("*", self._etag(local)):
            return self._envoyer(412, {"odata.error": {"message": {"value": "version modifiée"}}})
        if cls.ignorer_ecritures:
            return self._envoyer(204, b"")
        with open(local, "wb") as f:
            f.write(corps)
        cls.versions[local] = cls.versions.get(local, 1) + 1
        return self._envoyer(204, b"")


def _fichiers(dossier):
    return [{"Name": n, "TimeLastModified": datetime.fromtimestamp(os.path.getmtime(os.path.join(dossier, n)),
                                                                  timezone.utc).isoformat().replace("+00:00", "Z")}
            for n in sorted(os.listdir(dossier)) if os.path.isfile(os.path.join(dossier, n))]


def _excel(chemin, lignes):
    wb = Workbook(); ws = wb.active; ws.title = "Audit"
    ws.append(["ID imm", "ID erreur", "Remarque", "Lien Street View", "Autre"])
    for l in lignes:
        ws.append(l)
    wb.save(chemin)


@pytest.fixture(autouse=True)
def _journal_de_connexion_isole(monkeypatch, tmp_path):
    """Le journal de connexion des tests ne doit pas écraser celui du poste."""
    monkeypatch.setattr(cx, "fichier_trace", lambda: str(tmp_path / "connexion_sharepoint.log"))


@pytest.fixture
def racine(tmp_path):
    """Bibliothèque « Shared Documents » : Audit/Dep38/38068 et Prod IA/A deposer/38068."""
    bib = tmp_path / "bib"
    sp = bib / "Audit" / "Dep38" / "38068"; (sp / "analyse").mkdir(parents=True)
    (bib / "Audit" / "Dep38" / "38070").mkdir(parents=True)         # commune sans Excel
    _excel(sp / "audit_38068.xlsx", [[IMM, "38068_1", "ancienne", None, "garde"],
                                    [IMM2, "38068_2", "autre", None, "garde"]])
    ppt_bp(sp / "analyse" / "cas_analyse_38068_1.pptx")
    pr = bib / "Prod IA" / "A deposer" / "38068"; pr.mkdir(parents=True)
    _excel(pr / "audit_38068.xlsx", [[IMM, "38068_1", "NOUVELLE", "https://sv/1", "x"]])
    ppt_babayaga(pr / "cas_analyse_38068_1.pptx")
    return str(bib)


@pytest.fixture
def serveur(racine):
    g = type("Faux", (_FauxSharePoint,), {"racine": racine, "versions": {}, "verrouilles": set(),
                                          "extraits": {}, "avant_ecriture": None, "appels": [],
                                          "ignorer_ecritures": False, "seuil": None})
    srv = http.server.ThreadingHTTPServer(("127.0.0.1", 0), g)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    yield srv, g
    srv.shutdown()


@pytest.fixture
def connecte(serveur):
    srv, g = serveur
    cx.enregistrer_client(rest.ClientSharePoint(HOTE, {"FedAuth": "valide"},
                                                base=f"http://127.0.0.1:{srv.server_port}"))
    yield g
    cx._CLIENTS.clear()


def _journal():
    lignes = []
    return lignes, (lambda m, c=None: lignes.append(m))


def _sp(racine, *p):
    return os.path.join(racine, "Audit", "Dep38", "38068", *p)


# ── Liens ─────────────────────────────────────────────────────────
@pytest.mark.parametrize("texte, chemin", [
    (LIEN_AUDIT, AUDIT),
    (LIEN_AUDIT + "/", AUDIT),
    ("https://contoso.sharepoint.com/sites/SNA/Shared%20Documents/Forms/AllItems.aspx?id=%2Fsites%2FSNA%2FShared"
     "%20Documents%2FAudit&viewid=1", AUDIT),
    ("https://contoso.sharepoint.com/:f:/r/sites/SNA/Shared%20Documents/Audit?csf=1&web=1", AUDIT),
    (r"\\contoso.sharepoint.com@SSL\DavWWWRoot\sites\SNA\Shared Documents\Audit", AUDIT),
])
def test_analyser_lien(texte, chemin):
    lien = cx.analyser_lien(texte)
    assert (lien.hote, lien.chemin) == (HOTE, chemin)
    assert cx.est_lien(texte)


def test_lien_refuse_et_dossier_local():
    with pytest.raises(cx.LienInvalide):
        cx.analyser_lien("https://contoso.sharepoint.com/:f:/s/SNA/EaBcDeF")     # partage opaque
    assert not cx.est_lien(r"C:\Users\x\OneDrive\Audit")


def test_lien_sans_connexion_demande_de_se_connecter():
    cx._CLIENTS.clear()
    with pytest.raises(rest.AuthentificationRequise):
        Sources(LIEN_DEPOT, LIEN_AUDIT)
    assert not cx.est_connecte(LIEN_AUDIT)


# ── Connexion par le navigateur ───────────────────────────────────
class _FauxNavigateur:
    lances = []

    def __init__(self, url, visible=True, session_apres=None):
        self.url, self.visible, self.session_apres, self.releves = url, visible, session_apres, 0
        type(self).lances.append(self)

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        return False

    def ouvert(self):
        return True

    def cookies(self):
        self.releves += 1
        ok = self.session_apres is not None and self.releves >= self.session_apres
        return [{"name": "FedAuth", "value": "valide" if ok else "anonyme", "domain": HOTE, "expires": -1}]


def _connecter(serveur, silencieux, visible, **k):
    srv, _ = serveur
    _FauxNavigateur.lances = []
    fab = lambda url, visible=True: _FauxNavigateur(url, visible, silencieux if not visible else visible_apres)
    visible_apres = visible
    return cx.connecter_navigateur(LIEN_AUDIT, fabrique=fab, delai_silencieux_s=1, delai_s=5,
                                   client_factory=lambda h, c: rest.ClientSharePoint(
                                       h, c, base=f"http://127.0.0.1:{srv.server_port}"), **k)


def test_connexion_silencieuse_puis_fenetre(serveur):
    cx._CLIENTS.clear()
    try:
        client = _connecter(serveur, silencieux=1, visible=None)
        assert [n.visible for n in _FauxNavigateur.lances] == [False]         # session du profil : sans fenêtre
        assert cx.client_pour(LIEN_DEPOT) is client                          # même hôte : même session
        cx._CLIENTS.clear()
        _connecter(serveur, silencieux=None, visible=2)
        assert [n.visible for n in _FauxNavigateur.lances] == [False, True]  # fenêtre pour s'identifier
        cx._CLIENTS.clear()
        with pytest.raises(rest.AuthentificationRequise):                    # au démarrage : jamais de fenêtre
            _connecter(serveur, silencieux=None, visible=1, interactif=False)
        assert [n.visible for n in _FauxNavigateur.lances] == [False]
    finally:
        cx._CLIENTS.clear()


# ── Aperçu, inventaire, colonnes ──────────────────────────────────
def test_apercu_et_colonnes_par_lien(connecte):
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        a = chemins.calculer_apercu(True, f"{IMM}\nID-3807000000ZZ\nID-3899900000QQ", None, None,
                                    dispo=s.communes_prod(), existe=s.dest_existe)
    statuts = {l[0]: l[3] for l in a["lignes"]}
    assert statuts["38068"] == "⏳ À mettre à jour"
    assert statuts["38070"].startswith("❌ Absent de Prod IA") and statuts["38999"].startswith("❌ Absent de Prod IA")
    cols, fichier, _rapport = detecter_colonnes(LIEN_DEPOT, LIEN_AUDIT)
    assert cols[:3] == ["ID imm", "ID erreur", "Remarque"]
    assert fichier.startswith("https://contoso.sharepoint.com/sites/SNA/Shared%20Documents/Prod%20IA/")


# ── Mise à jour par ID imm ────────────────────────────────────────
def _ranger(s, ids, ppt_mode, colonnes, session=None, supprimer=True):
    lignes, log = _journal()
    ch = s.preparer("38068", ids, ppt_mode, excel=bool(colonnes))
    stats = ranger_ids(ch.root_sp, "38068", ch.dossier_src, ids, ppt_mode, supprimer, log, colonnes=colonnes,
                       maj_excel=ch.maj_excel(session), publier=ch.publier)
    ch.finaliser(log)
    return stats, lignes


def test_maj_par_id_deux_sources_par_lien(connecte, racine):
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        stats, lignes = _ranger(s, [IMM], "modifier", ["Remarque", "Lien Street View"])
    assert stats["err"] == 0 and stats["lignes"] == 1 and stats["ppt"] == 1, lignes
    ws = load_workbook(_sp(racine, "audit_38068.xlsx")).active
    assert [c.value for c in ws[2]] == [IMM, "38068_1", "NOUVELLE", "https://sv/1", "garde"]
    assert ws["C3"].value == "autre"                                           # autre ID : intact
    assert any("NOUVELLE" in t for t in textes(_sp(racine, "analyse", "cas_analyse_38068_1.pptx")))
    # Tout a réussi : le dossier Prod IA SharePoint est à la corbeille (pas supprimé définitivement)
    assert not os.path.exists(os.path.join(racine, "Prod IA", "A deposer", "38068"))
    assert os.path.isdir(os.path.join(racine, "_corbeille", "38068"))
    assert any("écrit par l'API SharePoint" in l for l in lignes)
    # Remplacement conditionnel : toujours avec l'ETag de la version lue, jamais « * »
    assert any(a.startswith("POST") and "audit_38068.xlsx" in a for a in connecte.appels)


def test_racine_par_lien_prod_ia_local(connecte, racine, tmp_path):
    local = tmp_path / "depot"
    shutil.copytree(os.path.join(racine, "Prod IA", "A deposer"), local)
    with Sources(str(local), LIEN_AUDIT) as s:
        stats, _ = _ranger(s, [IMM], "remplacer", ["Remarque"])
    assert stats["err"] == 0 and stats["ppt"] == 1
    assert load_workbook(_sp(racine, "audit_38068.xlsx")).active["C2"].value == "NOUVELLE"
    assert not (local / "38068").exists()                     # dossier local supprimé comme avant


def test_version_modifiee_entre_temps_on_repart_de_la_nouvelle(connecte, racine):
    fait = []

    def collegue(local):                                      # enregistre juste avant notre 1re écriture
        if local.endswith("audit_38068.xlsx") and not fait:
            fait.append(1)
            wb = load_workbook(local); wb.active["C3"] = "par Martin"; wb.save(local)
            connecte.versions[local] = connecte.versions.get(local, 1) + 1
    connecte.avant_ecriture = staticmethod(collegue)
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        stats, lignes = _ranger(s, [IMM], None, ["Remarque"])
    ws = load_workbook(_sp(racine, "audit_38068.xlsx")).active
    assert stats["err"] == 0
    assert (ws["C2"].value, ws["C3"].value) == ("NOUVELLE", "par Martin")   # rien de perdu
    assert any("2e essai" in l for l in lignes)


def test_excel_ouvert_sans_excel_rien_ecrit_et_en_attente(connecte, racine):
    connecte.verrouilles.add(_sp(racine, "audit_38068.xlsx"))
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        stats, lignes = _ranger(s, [IMM], None, ["Remarque"])
    assert "Collègue Martin" in stats["echecs"][IMM]
    assert load_workbook(_sp(racine, "audit_38068.xlsx")).active["C2"].value == "ancienne"
    assert os.path.isdir(os.path.join(racine, "Prod IA", "A deposer", "38068"))    # conservé


def test_fichier_extrait_bloque(connecte, racine):
    connecte.extraits[_sp(racine, "audit_38068.xlsx")] = "Julie"
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        stats, _ = _ranger(s, [IMM], None, ["Remarque"])
    assert "Julie" in stats["echecs"][IMM] and "extrait" in stats["echecs"][IMM]


def test_ppt_ouvert_sur_sharepoint(connecte, racine):
    connecte.verrouilles.add(_sp(racine, "analyse", "cas_analyse_38068_1.pptx"))
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        stats, _ = _ranger(s, [IMM], "remplacer", [])
    assert "Collègue Martin" in stats["echecs"][IMM]
    assert os.path.isdir(os.path.join(racine, "Prod IA", "A deposer", "38068"))


def test_session_expiree_signalee(connecte, racine):
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        s.client_root.cookies = {"FedAuth": "expiree"}
        with pytest.raises(rest.AuthentificationRequise):
            s.preparer("38068", [IMM], None, excel=True)


# ── Commune complète ──────────────────────────────────────────────
def test_commune_complete_par_lien(connecte, racine):
    shutil.rmtree(_sp(racine, "analyse"))                     # dossier analyse créé au besoin
    lignes, log = _journal()
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        ch = s.preparer("38068")
        stats = ranger_commune(ch.prod_ia, ch.root_sp, "38068", ch.dossier_src, True, log, publier=ch.publier)
        ch.finaliser(log)
    assert stats == {"excel": 1, "ppt": 1, "err": 0}, lignes
    assert load_workbook(_sp(racine, "audit_38068.xlsx")).active["C2"].value == "NOUVELLE"
    assert os.path.isfile(_sp(racine, "analyse", "cas_analyse_38068_1.pptx"))
    assert os.path.isdir(os.path.join(racine, "_corbeille", "38068"))


# ── Fichier ouvert sur SharePoint : co-édition (comme audit_validation_finale) ──
class _FauxExcel:
    """Session Excel simulée : la co-édition écrit cellule par cellule DANS le fichier du serveur."""

    def __init__(self, racine, echoue=None):
        self.racine, self.echoue, self.adresses = racine, echoue, []

    def maj_lignes(self, src, adresse, ids, colonnes=None):
        from dispatch_sna.services.excel_rows import maj_lignes_excel
        self.adresses.append(adresse)
        if self.echoue:
            raise RuntimeError(self.echoue)
        chemin = unquote(urlsplit(adresse).path)[len(BIBLIO):]
        r = maj_lignes_excel(src, os.path.join(self.racine, *chemin.strip("/").split("/")), ids, colonnes)
        r["ouverture"] = "co-édition SharePoint"
        return r


class _FausseEcriture:
    """Même interface que ecriture.SessionEcriture pour Chantier.maj_excel."""

    def __init__(self, excel, toujours=False):
        self.excel, self.toujours_excel, self.raison_sans_excel = excel, toujours, ""

    def _excel_pret(self):
        return self.excel is not None


def test_excel_ouvert_sur_sharepoint_ecrit_en_co_edition(connecte, racine):
    connecte.verrouilles.add(_sp(racine, "audit_38068.xlsx"))           # ouvert par Collègue Martin
    xl = _FauxExcel(racine)
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        stats, lignes = _ranger(s, [IMM], None, ["Remarque"], session=_FausseEcriture(xl))
    assert stats["err"] == 0 and stats["lignes"] == 1, lignes
    assert xl.adresses == [LIEN_AUDIT + "/Dep38/38068/audit_38068.xlsx"]   # ouvert par son adresse
    assert load_workbook(_sp(racine, "audit_38068.xlsx")).active["C2"].value == "NOUVELLE"
    assert any("Collègue Martin" in l and "co-édition" in l for l in lignes)


def test_excel_coche_mais_echec_de_co_edition_repli_api(connecte, racine):
    xl = _FauxExcel(racine, echoue="adresse refusée par Office")
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        stats, lignes = _ranger(s, [IMM], None, ["Remarque"], session=_FausseEcriture(xl, toujours=True))
    assert stats["err"] == 0 and stats["lignes"] == 1
    assert load_workbook(_sp(racine, "audit_38068.xlsx")).active["C2"].value == "NOUVELLE"
    assert any("co-édition Excel impossible (adresse refusée par Office)" in l for l in lignes)


def test_envoi_api_relu_sur_le_serveur(connecte, racine):
    connecte.ignorer_ecritures = True                       # le serveur « perd » l'écriture
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        stats, _ = _ranger(s, [IMM], None, ["Remarque"])
    assert stats["lignes"] == 0 and "non confirmées" in stats["echecs"][IMM]


class _FauxPowerPoint:
    def __init__(self):
        self.appels = []

    def remplacer(self, adresse, src):
        self.appels.append(("remplacer", adresse, os.path.basename(src)))
        return {"ouverture": "co-édition SharePoint", "non_verifie": []}

    def modifier(self, adresse, modele, analyse, lien):
        self.appels.append(("modifier", adresse, textes(modele), analyse, lien))
        return {"analyse": True, "lien": True, "ouverture": "co-édition SharePoint", "non_verifie": []}


@pytest.mark.parametrize("mode", ["remplacer", "modifier"])
def test_ppt_ouvert_sur_sharepoint_ecrit_en_co_edition_powerpoint(connecte, racine, mode):
    connecte.verrouilles.add(_sp(racine, "analyse", "cas_analyse_38068_1.pptx"))
    pp = _FauxPowerPoint()
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        lignes, log = _journal()
        ch = s.preparer("38068", [IMM], mode, excel=False, ppt=pp)
        stats = ranger_ids(ch.root_sp, "38068", ch.dossier_src, [IMM], mode, True, log, colonnes=["Remarque"]
                           if mode == "modifier" else [], publier=ch.publier)
    assert stats["err"] == 0 and stats["ppt"] == 1, lignes
    adresse = LIEN_AUDIT + "/Dep38/38068/analyse/cas_analyse_38068_1.pptx"
    assert pp.appels[0][:2] == (mode, adresse)
    if mode == "modifier":           # zones repérées sur la version d'ORIGINE du serveur
        assert "Ancienne analyse" in pp.appels[0][2] and pp.appels[0][3] == "NOUVELLE"
    assert any("co-édition PowerPoint" in l and "Collègue Martin" in l for l in lignes)


def test_ppt_ouvert_sans_powerpoint_reste_en_attente(connecte, racine):
    connecte.verrouilles.add(_sp(racine, "analyse", "cas_analyse_38068_1.pptx"))
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        stats, _ = _ranger(s, [IMM], "remplacer", [])
    assert "Collègue Martin" in stats["echecs"][IMM]


def test_ppt_local_ouvert_ecrit_en_co_edition_powerpoint(tmp_path):
    """Dossier local (OneDrive) : PPT ouvert (verrou ~$) → PowerPoint, plus « non modifié »."""
    from tests.fichiers import arbo
    root, src, dst = arbo(tmp_path)
    analyse = dst / "analyse"
    (analyse / "~$cas_analyse_74143_1.pptx").write_bytes(b"\x05Julie" + b"\x00" * 50)
    pp = _FauxPowerPoint()
    lignes, log = _journal()
    st = ranger_ids(str(root), "74143", str(src), ["74143_1"], "modifier", False, log,
                    colonnes=[], ppt_coedition=pp)
    assert st["err"] == 0 and st["ppt"] == 1, lignes
    assert pp.appels and pp.appels[0][0] == "modifier"
    assert any("ouvert par Julie" in l and "co-édition PowerPoint" in l for l in lignes)


# ── Une connexion PAR LIEN (une ligne et ses boutons par source) ──
def test_connexion_par_lien_et_oubli_d_un_seul_lien(serveur):
    srv, _ = serveur
    cx._CLIENTS.clear(); cx._VERIFIES.clear()
    try:
        _connecter(serveur, silencieux=None, visible=1)                 # Racine (LIEN_AUDIT)
        assert cx.est_connecte(LIEN_AUDIT)
        assert not cx.est_connecte(LIEN_DEPOT)          # même site, mais CE lien n'est pas encore vérifié
        _FauxNavigateur.lances = []
        cx.connecter_navigateur(LIEN_DEPOT, fabrique=lambda *a, **k: pytest.fail("pas de navigateur attendu"))
        assert cx.est_connecte(LIEN_DEPOT)              # session du site réutilisée, sans fenêtre
        cx.oublier_lien(LIEN_DEPOT)
        assert not cx.est_connecte(LIEN_DEPOT) and cx.est_connecte(LIEN_AUDIT)
        cx.oublier_lien(LIEN_AUDIT)
        assert not cx._CLIENTS                          # plus aucun lien : session du site oubliée
    finally:
        cx._CLIENTS.clear(); cx._VERIFIES.clear()


def test_dossier_introuvable_garde_la_session_pour_l_autre_lien(serveur):
    cx._CLIENTS.clear(); cx._VERIFIES.clear()
    try:
        srv, _ = serveur
        fab = lambda url, visible=True: _FauxNavigateur(url, visible, 1)
        usine = lambda h, c: rest.ClientSharePoint(h, c, base=f"http://127.0.0.1:{srv.server_port}")
        with pytest.raises(cx.AccesImpossible):
            cx.connecter_navigateur(LIEN_DEPOT + "/MAUVAIS", fabrique=fab, client_factory=usine, delai_silencieux_s=1)
        cx.connecter_navigateur(LIEN_AUDIT, fabrique=lambda *a, **k: pytest.fail("pas de navigateur attendu"))
        assert cx.est_connecte(LIEN_AUDIT)
    finally:
        cx._CLIENTS.clear(); cx._VERIFIES.clear()


def test_connexions_simultanees_un_seul_navigateur_a_la_fois(serveur):
    """Les deux lignes connectées en même temps : le profil du navigateur n'est jamais ouvert deux fois."""
    srv, _ = serveur
    cx._CLIENTS.clear(); cx._VERIFIES.clear()
    ouverts, max_ouverts, verrou = [0], [0], threading.Lock()

    class Nav(_FauxNavigateur):
        def __enter__(self):
            with verrou:
                ouverts[0] += 1; max_ouverts[0] = max(max_ouverts[0], ouverts[0])
            return self

        def __exit__(self, *e):
            with verrou:
                ouverts[0] -= 1
            return False
    usine = lambda h, c: rest.ClientSharePoint(h, c, base=f"http://127.0.0.1:{srv.server_port}")
    try:
        fils = [threading.Thread(target=cx.connecter_navigateur, args=(l,),
                                 kwargs={"fabrique": lambda url, visible=True: Nav(url, visible, 2),
                                         "client_factory": usine, "delai_silencieux_s": 3})
                for l in (LIEN_AUDIT, LIEN_DEPOT)]
        for f in fils: f.start()
        for f in fils: f.join(20)
        assert max_ouverts[0] == 1 and cx.est_connecte(LIEN_AUDIT) and cx.est_connecte(LIEN_DEPOT)
    finally:
        cx._CLIENTS.clear(); cx._VERIFIES.clear()


def test_ancienne_configuration_migree_en_mode_lien():
    from dispatch_sna.config import DEFAULT_CFG, _migrer
    d = _migrer({"root_sp": LIEN_AUDIT, "prod_ia": r"C:\local\A deposer"})
    assert (d["root_mode"], d["root_lien"], d["root_sp"]) == ("sharepoint", LIEN_AUDIT, DEFAULT_CFG["root_sp"])
    assert "prod_mode" not in d and d["prod_ia"] == r"C:\local\A deposer"


# ── Navigateur connecté, mais l'API injoignable pour l'outil (poste d'entreprise) ──
class _NavConnecte(_FauxNavigateur):
    """Navigateur où la session SharePoint est ouverte d'emblée (authentification automatique)."""

    def __init__(self, url, visible=True, valeur="valide"):
        super().__init__(url, visible, 1)
        self.valeur = valeur

    def cookies(self):
        return [{"name": "FedAuth", "value": self.valeur, "domain": HOTE, "expires": -1},
                {"name": "rtFa", "value": "secret-rtfa", "domain": ".sharepoint.com", "expires": -1}]

    def url_courante(self):
        return LIEN_AUDIT


def _port_ferme():
    import socket
    s = socket.socket(); s.bind(("127.0.0.1", 0)); port = s.getsockname()[1]; s.close()
    return port


def test_session_presente_mais_api_injoignable_diagnostic_rapide(monkeypatch, tmp_path):
    """Avant : bloqué jusqu'à 5 min sur « identifiez-vous », sans explication. Maintenant : arrêt
    en quelques secondes, avec la cause, sans même ouvrir de fenêtre, et un journal de connexion."""
    import time as _t
    cx._CLIENTS.clear(); cx._VERIFIES.clear()
    monkeypatch.setattr(cx, "PATIENCE_S", 1)
    monkeypatch.setattr(cx, "fichier_trace", lambda: str(tmp_path / "connexion.log"))
    port = _port_ferme()
    _FauxNavigateur.lances = []
    debut = _t.monotonic()
    with pytest.raises(cx.AccesImpossible) as e:
        cx.connecter_navigateur(LIEN_AUDIT, fabrique=lambda url, visible=True: _NavConnecte(url, visible),
                                client_factory=lambda h, c: rest.ClientSharePoint(h, c, base=f"http://127.0.0.1:{port}"),
                                delai_silencieux_s=10)
    assert _t.monotonic() - debut < 15
    assert [n.visible for n in _FauxNavigateur.lances] == [False]          # aucune fenêtre inutile
    message = str(e.value)
    assert "n'arrive pas à utiliser cette session" in message and "Proxy utilisé par l'outil" in message
    assert cx.fichier_trace() in message
    journal = open(cx.fichier_trace(), encoding="utf-8").read()
    assert "FedAuth" in journal and "valide" not in journal and "secret-rtfa" not in journal   # noms seulement


def test_session_presente_mais_refusee_par_l_api_explique(serveur, monkeypatch, tmp_path):
    srv, _ = serveur
    cx._CLIENTS.clear(); cx._VERIFIES.clear()
    monkeypatch.setattr(cx, "PATIENCE_S", 1)
    monkeypatch.setattr(cx, "fichier_trace", lambda: str(tmp_path / "connexion.log"))
    etapes = []
    with pytest.raises(cx.AccesImpossible) as e:
        cx.connecter_navigateur(LIEN_AUDIT, on_etape=etapes.append,
                                fabrique=lambda url, visible=True: _NavConnecte(url, visible, "refusee"),
                                client_factory=lambda h, c: rest.ClientSharePoint(
                                    h, c, base=f"http://127.0.0.1:{srv.server_port}"),
                                delai_silencieux_s=2, delai_s=20)
    assert "SharePoint refuse la session du navigateur" in str(e.value)
    assert any("le navigateur est connecté, mais l'outil n'accède pas encore à SharePoint" in m for m in etapes)


def test_proxy_configure():
    try:
        rest.configurer_proxy("http://proxy.entreprise:8080")
        assert rest.proxy_utilise().startswith("http://proxy.entreprise:8080")
    finally:
        rest.configurer_proxy(None)
    assert "config_dispatcher" not in rest.proxy_utilise()


# ── Accès PAR LE NAVIGATEUR (poste SFR : proxy PAC / inspection SSL) ──
class _NavRelais(_NavConnecte):
    """Navigateur connecté dont la page SharePoint peut appeler l'API (son réseau à lui fonctionne),
    alors que l'outil, lui, ne joint pas SharePoint directement."""

    def __init__(self, url, visible, base):
        super().__init__(url, visible)
        self.base, self.ferme, self.requetes = base, False, 0

    def page_sur(self, hote):
        return {"url": LIEN_AUDIT, "webSocketDebuggerUrl": "ws://page"}

    def requete(self, hote, methode, url, entetes=None, donnees=None, delai_s=60):
        import urllib.error
        import urllib.request
        self.requetes += 1
        morceaux = urlsplit(url)                         # la page joint SharePoint par SON réseau
        vraie = self.base + morceaux.path + (f"?{morceaux.query}" if morceaux.query else "")
        r = urllib.request.Request(vraie, data=donnees, method=methode,
                                   headers={**(entetes or {}), "Cookie": "FedAuth=valide"})
        try:
            with urllib.request.urlopen(r, timeout=delai_s) as rep:
                return rep.status, rep.read(), dict(rep.headers.items())
        except urllib.error.HTTPError as exc:
            return exc.code, exc.read(), dict(exc.headers.items())

    def __exit__(self, *exc):
        self.ferme = True
        return False


def test_api_injoignable_directement_connexion_par_le_navigateur(serveur, racine, monkeypatch):
    srv, _ = serveur
    cx._CLIENTS.clear(); cx._VERIFIES.clear(); cx._NAVIGATEURS.clear()
    monkeypatch.setattr(cx, "PATIENCE_S", 30)
    port = _port_ferme()                                  # l'accès direct de l'outil échoue
    navs, etapes = [], []

    def fabrique(url, visible=True):
        navs.append(_NavRelais(url, visible, f"http://127.0.0.1:{srv.server_port}"))
        return navs[-1]
    try:
        client = cx.connecter_navigateur(
            LIEN_AUDIT, on_etape=etapes.append, fabrique=fabrique, delai_silencieux_s=10,
            client_factory=lambda h, c: rest.ClientSharePoint(h, c, base=f"http://127.0.0.1:{port}"))
        assert client.transport is not None and cx.par_le_navigateur(LIEN_AUDIT)
        assert len(navs) == 1 and not navs[0].ferme               # navigateur gardé ouvert (relais)
        assert any("en passant par le navigateur" in m for m in etapes)
        assert any("accès par le navigateur" in m for m in etapes)
        # Les opérations suivantes passent elles aussi par le navigateur
        cx.enregistrer_client(client, cx.analyser_lien(LIEN_DEPOT).chemin)
        avant = navs[0].requetes
        with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
            stats, _ = _ranger(s, [IMM], None, ["Remarque"])
        assert stats["err"] == 0 and stats["lignes"] == 1 and navs[0].requetes > avant
        assert load_workbook(_sp(racine, "audit_38068.xlsx")).active["C2"].value == "NOUVELLE"
        cx.oublier_lien(LIEN_AUDIT); cx.oublier_lien(LIEN_DEPOT)
        assert navs[0].ferme                                      # « Oublier » ferme le navigateur relais
    finally:
        cx.fermer_navigateurs(); cx._CLIENTS.clear(); cx._VERIFIES.clear()


# ── Grosses communes (LOT LA POSTE : 2 700 PPT, 5,4 Go) ───────────
def _telechargements(g, morceau):
    return [a for a in g.appels if a.startswith("GET") and a.split("?")[0].endswith("/$value") and morceau in a]


def _grosse_commune(racine, n=60):
    pr = os.path.join(racine, "Prod IA", "A deposer", "38068")
    for k in range(2, n + 1):
        ppt_babayaga(os.path.join(pr, f"cas_analyse_38068_{k}.pptx"))
    return pr


def test_commune_complete_deux_liens_copie_sur_le_serveur_sans_telechargement(connecte, racine):
    from dispatch_sna.services.sharepoint.sources import ranger_commune_serveur
    _grosse_commune(racine, 60)
    shutil.rmtree(_sp(racine, "analyse"))
    lignes, log = _journal()
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        stats = ranger_commune_serveur(s, "38068", True, log)
    assert stats == {"excel": 1, "ppt": 60, "err": 0}, lignes
    assert _telechargements(connecte, "") == []                  # aucun octet par le poste
    assert len(os.listdir(_sp(racine, "analyse"))) == 60
    assert load_workbook(_sp(racine, "audit_38068.xlsx")).active["C2"].value == "NOUVELLE"
    assert os.path.isdir(os.path.join(racine, "_corbeille", "38068"))
    assert sum("contextinfo" in a for a in connecte.appels) == 1   # jeton de formulaire gardé


def test_commune_complete_un_ppt_ouvert_seul_ce_ppt_echoue(connecte, racine):
    from dispatch_sna.services.sharepoint.sources import ranger_commune_serveur
    _grosse_commune(racine, 10)
    ppt_bp(_sp(racine, "analyse", "cas_analyse_38068_5.pptx"))        # le PPT ouvert existe sur SharePoint
    connecte.verrouilles.add(_sp(racine, "analyse", "cas_analyse_38068_5.pptx"))
    lignes, log = _journal()
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        stats = ranger_commune_serveur(s, "38068", True, log)
    assert stats["ppt"] == 9 and stats["err"] == 1
    assert any("cas_analyse_38068_5.pptx ouvert par Collègue Martin" in l for l in lignes)
    assert os.path.isdir(os.path.join(racine, "Prod IA", "A deposer", "38068"))   # conservé


def test_commune_complete_ppt_ouvert_remplace_en_co_edition(connecte, racine):
    from dispatch_sna.services.sharepoint.sources import ranger_commune_serveur
    connecte.verrouilles.add(_sp(racine, "analyse", "cas_analyse_38068_1.pptx"))
    pp = _FauxPowerPoint()
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        stats = ranger_commune_serveur(s, "38068", True, _journal()[1], ppt=pp)
    assert stats["err"] == 0 and pp.appels[0][0] == "remplacer"


def test_racine_sans_dossiers_dep_communes_directement_dessous(connecte, racine):
    """Racine = audit_SNA/DepLAPOSTE contenant directement 01283/… (pas de Dep01)."""
    from dispatch_sna.services.sharepoint.sources import ranger_commune_serveur
    with Sources(LIEN_DEPOT, LIEN_AUDIT + "/Dep38") as s:
        assert s.dest_existe("38068")
        stats = ranger_commune_serveur(s, "38068", False, _journal()[1])
    assert stats["err"] == 0 and stats["ppt"] == 1


def test_par_id_seuls_l_excel_et_les_ppt_concernes_sont_telecharges(connecte, racine):
    _grosse_commune(racine, 40)
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        stats, lignes = _ranger(s, [IMM], "remplacer", ["Remarque"])
    assert stats["err"] == 0 and stats["ppt"] == 1, lignes
    venus = [a.split("decodedurl='")[1].split("'")[0].rsplit("/", 1)[-1]
             for a in _telechargements(connecte, "Prod IA")]
    assert sorted(venus) == ["audit_38068.xlsx", "cas_analyse_38068_1.pptx"]     # pas les 39 autres PPT
    # Les autres PPT restent dans Prod IA : le dossier n'est PAS mis à la corbeille
    assert os.path.isdir(os.path.join(racine, "Prod IA", "A deposer", "38068"))
    assert any("autre(s) ID" in l or "conservé" in l for l in lignes)


def test_erreur_passagere_du_navigateur_reessayee(monkeypatch):
    """« Failed to fetch » (navigateur relais), 429 : réessayés au lieu de faire échouer la commune."""
    monkeypatch.setattr(rest, "_dormir", lambda s: None)
    reponses = [OSError("le navigateur n'a pas pu joindre SharePoint : TypeError: Failed to fetch"),
                (429, b"{}", {"Retry-After": "2"}), (200, b'{"Exists": true}', {})]

    def transport(*a):
        r = reponses.pop(0)
        if isinstance(r, Exception):
            raise r
        return r
    c = rest.ClientSharePoint(HOTE, {}, transport=transport)
    assert c.dossier_existe(AUDIT) and reponses == []
    c2 = rest.ClientSharePoint(HOTE, {}, transport=lambda *a: (404, b"{}", {}))
    assert not c2.dossier_existe(AUDIT)                         # réponse définitive : pas de réessai


def test_erreur_passagere_qui_persiste_finit_par_remonter(monkeypatch):
    monkeypatch.setattr(rest, "_dormir", lambda s: None)
    appels = []

    def transport(*a):
        appels.append(1)
        raise OSError("TypeError: Failed to fetch")
    with pytest.raises(OSError, match="Failed to fetch"):
        rest.ClientSharePoint(HOTE, {}, transport=transport).dossier_existe(AUDIT)
    assert len(appels) == len(rest.PAUSES_REESSAI) + 1


def test_formats_id_imm_la_poste():
    from dispatch_sna.services.error_ids import est_id_imm, extraire_ids_imm
    t = "ID imm\nIMB/01283/X/03NQ\nID-0128300001PH\nIMB-05023-AAACW\n01283_12\nIMB/2A004/X/0199"
    assert extraire_ids_imm(t) == {"01283": ["IMB/01283/X/03NQ", "ID-0128300001PH"], "05023": ["IMB-05023-AAACW"],
                                   "2A004": ["IMB/2A004/X/0199"]}
    assert est_id_imm("IMB/01283/X/03NQ") and not est_id_imm("01283_12") and not est_id_imm("IMB/01283")


def test_rattachement_par_lien_seul_l_excel_est_telecharge(connecte, racine):
    from dispatch_sna.services.chemins import rattacher_ids
    _grosse_commune(racine, 20)
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        g, d = rattacher_ids({"38099": [IMM]}, s.communes_prod(), s.excel_prod)
    assert g == {"38068": [IMM]} and d == {IMM: ("38099", "38068")}
    assert [a.split("decodedurl='")[1].split("'")[0].rsplit("/", 1)[-1]
            for a in _telechargements(connecte, "Prod IA")] == ["audit_38068.xlsx"]


# ── Dossier « À déposer » (le lot) supprimé une fois vide ─────────
def test_lot_vide_mis_a_la_corbeille_apres_rangement(connecte, racine):
    from dispatch_sna.services.sharepoint.sources import ranger_commune_serveur
    lignes, log = _journal()
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        assert ranger_commune_serveur(s, "38068", True, log)["err"] == 0
        s.supprimer_si_vide(log)
        assert s.prod_supprime
    assert not os.path.exists(os.path.join(racine, "Prod IA", "A deposer"))
    assert os.path.isdir(os.path.join(racine, "_corbeille", "A deposer"))            # restaurable
    assert any("« A deposer » mis à la corbeille du site (vide" in l for l in lignes)


def test_lot_non_vide_conserve(connecte, racine):
    os.makedirs(os.path.join(racine, "Prod IA", "A deposer", "38070"))
    lignes, log = _journal()
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        s.supprimer_si_vide(log)
        assert not s.prod_supprime
    assert os.path.isdir(os.path.join(racine, "Prod IA", "A deposer"))
    assert any("conservé (2 dossier(s) non rangé(s) : 38068, 38070)" in l for l in lignes)


def test_dossier_prod_ia_lui_meme_jamais_supprime(connecte, racine):
    shutil.rmtree(os.path.join(racine, "Prod IA", "A deposer"))
    lignes, log = _journal()
    lien = "https://contoso.sharepoint.com/sites/SNA/Shared%20Documents/Prod%20IA"
    with Sources(lien, LIEN_AUDIT) as s:
        s.supprimer_si_vide(log)
    assert os.path.isdir(os.path.join(racine, "Prod IA"))
    assert any("« Prod IA » lui-même" in l for l in lignes)


# ── Lenteur : destination trouvée directement, nouveaux essais visibles ──
def test_destination_trouvee_sans_parcourir_toute_la_racine(connecte, racine):
    from dispatch_sna.services.sharepoint.sources import ranger_commune_serveur
    for dep in range(1, 40):                                     # grosse racine
        os.makedirs(os.path.join(racine, "Audit", f"Dep{dep:02d}", f"{dep:02d}001"), exist_ok=True)
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        assert ranger_commune_serveur(s, "38068", False, _journal()[1])["err"] == 0
    assert not [a for a in connecte.appels if "$expand=Files" in a]        # aucun parcours complet


def test_nouveaux_essais_affiches_dans_le_journal(serveur, racine, monkeypatch):
    from dispatch_sna.services.sharepoint.sources import ranger_commune_serveur
    srv, _ = serveur
    monkeypatch.setattr(rest, "_dormir", lambda s: None)
    occupe = {"n": 0}
    import urllib.request, urllib.error

    def transport(methode, url, entetes, donnees, delai):
        if "copyTo" in url and occupe["n"] < 3:
            occupe["n"] += 1
            return 429, b"{}", {"Retry-After": "1"}
        r = urllib.request.Request(url, data=donnees, method=methode, headers={**entetes, "Cookie": "FedAuth=valide"})
        try:
            with urllib.request.urlopen(r, timeout=delai) as rep:
                return rep.status, rep.read(), dict(rep.headers.items())
        except urllib.error.HTTPError as e:
            return e.code, e.read(), dict(e.headers.items())
    cx.enregistrer_client(rest.ClientSharePoint(HOTE, {}, base=f"http://127.0.0.1:{srv.server_port}", transport=transport))
    try:
        lignes, log = _journal()
        with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
            stats = ranger_commune_serveur(s, "38068", False, log)
        assert stats["err"] == 0
        assert any("3 nouvel(s) essai(s) automatique(s)" in l for l in lignes)
        assert any("PPT →" in l and " s par PPT" in l for l in lignes)              # durée affichée
    finally:
        cx._CLIENTS.clear()


# ── Seuil d'affichage de liste (dossiers de plus de 5 000 éléments) ──
def test_gros_dossier_liste_par_pages(connecte, racine):
    """SharePoint refuse de lister d'un bloc un dossier au-delà du seuil (500 « seuil d'affichage
    de liste ») : l'outil relit le dossier par pages, sans rien perdre."""
    pr = os.path.join(racine, "Prod IA", "A deposer", "38068")
    for k in range(2, 9):
        shutil.copyfile(os.path.join(pr, "cas_analyse_38068_1.pptx"), os.path.join(pr, f"cas_analyse_38068_{k}.pptx"))
    os.makedirs(os.path.join(pr, "sous"))
    connecte.seuil = 5
    client = cx.client_pour(LIEN_DEPOT)
    noms = [f["Name"] for f in client.fichiers(DEPOT + "/38068")]
    assert noms == sorted(n for n in os.listdir(pr) if os.path.isfile(os.path.join(pr, n)))
    assert len(noms) == 9 and client.dossiers(DEPOT + "/38068") == ["sous"]
    assert any("RenderListDataAsStream" in a for a in connecte.appels)
    with pytest.raises(rest.SeuilListe):
        rest.ClientSharePoint._erreur(500, json.dumps({"odata.error": {"code": "-2147024860, Microsoft.SharePoint."
                                       "SPQueryThrottledException", "message": {"value": "x"}}}), "", "/x")


def test_rangement_serveur_gros_dossier(connecte, racine):
    """Commune de plus de 5 000 PPT (ici, seuil réduit à 5) : listée par pages, tout est copié,
    puis le dossier est vidé fichier par fichier et mis à la corbeille."""
    from dispatch_sna.services.sharepoint.sources import ranger_commune_serveur
    pr = os.path.join(racine, "Prod IA", "A deposer", "38068")
    for k in range(2, 13):
        shutil.copyfile(os.path.join(pr, "cas_analyse_38068_1.pptx"), os.path.join(pr, f"cas_analyse_38068_{k}.pptx"))
    connecte.seuil = 5
    lignes, log = _journal()
    with Sources(LIEN_DEPOT, LIEN_AUDIT) as s:
        stats = ranger_commune_serveur(s, "38068", True, log)
    assert stats == {"excel": 1, "ppt": 12, "err": 0}, lignes
    assert len(os.listdir(_sp(racine, "analyse"))) == 12
    assert not os.path.exists(pr), lignes
