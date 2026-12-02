"""Orchestration du rangement : commune complète, ou mise à jour ciblée par ID erreur.
Aucune dépendance à l'interface : la progression passe par log_fn / phase_fn."""
import os
import re
import shutil

from .constantes import (AUDIT_PREFIX, PPT_FOLDER, PPT_PREFIX, COL_ID_IMM, COL_REMARQUE, COL_LIEN_SV,
                         LOG_OK, LOG_INFO, LOG_WARN, LOG_ERR)
from .chemins import dossier_commune, get_dep, onedrive_pin, copier_remplacer
from .error_ids import nom_ppt
from .ecriture import proprietaire_verrou
from .excel_rows import (cle_de, est_onglet_audit, lire_ids_erreur_detail, lire_lignes, maj_lignes_excel,
                         retirer_filtres_fichier)
from .fichiers_cloud import ErreurOneDrive
from .onedrive import url_sharepoint
from .ppt_editor import modifier_ppt, copier_ppt

SEUIL_REFUS_ONEDRIVE = 3     # refus OneDrive consécutifs avant de reporter le reste de la commune


# ── Traitement d'une commune ──────────────────────────────────────
def ranger_commune(prod_ia, root_sp, commune, dossier_src, supprimer, log_fn, phase_fn=None, publier=None,
                   ppt_coedition=None):
    """Range les fichiers d'une commune depuis Prod IA vers Dep/commune.
    publier : appelé avec chaque fichier écrit (source SharePoint par lien : envoi par l'API).
    ppt_coedition : PowerPoint (ppt_com.PowerPointALaDemande) pour un PPT ouvert par quelqu'un.
    Retourne un dict stats ou None si erreur bloquante."""
    def phase(n, e="run"):
        if phase_fn: phase_fn(n, e)

    dep = get_dep(commune)
    dossier_dst = dossier_commune(root_sp, commune)
    ppt_dst = os.path.join(dossier_dst, PPT_FOLDER)

    phase("verif", "run")
    # 1. Vérifier que la destination existe
    if not os.path.isdir(dossier_dst):
        log_fn(f"  ❌ Destination introuvable : {dep}/{commune}", LOG_ERR)
        log_fn(f"     → dossier laissé dans Prod IA (non supprimé)", LOG_WARN)
        phase("verif", "err")
        return None
    phase("verif", "ok")

    # 2. Lister les fichiers source
    phase("analyse", "run")
    fichiers = os.listdir(dossier_src)
    excels = [f for f in fichiers if f.lower().endswith(".xlsx") and not f.startswith("~")]
    ppts   = [f for f in fichiers if f.lower().endswith(".pptx")]
    log_fn(f"  📁 {len(excels)} Excel · {len(ppts)} PPT à ranger", LOG_INFO)
    phase("analyse", "ok")

    stats = {"excel": 0, "ppt": 0, "err": 0}

    # 3. Ranger l'Excel (remplace le vierge du client)
    phase("excel", "run")
    for f in excels:
        src = os.path.join(dossier_src, f)
        dst = os.path.join(dossier_dst, f"{AUDIT_PREFIX}{commune}.xlsx")
        qui = proprietaire_verrou(dst, ouvrir=False)
        if qui:
            stats["err"] += 1
            log_fn(f"  🔒 {os.path.basename(dst)} ouvert par {qui} : non remplacé (le remplacer ferait "
                   "perdre son travail) — rejouez quand il sera fermé", LOG_WARN)
            continue
        if copier_remplacer(src, dst, log_fn) and _publier(publier, dst, log_fn, {"mode": "remplacer", "src": src}):
            stats["excel"] += 1
            log_fn(f"  📊 Excel → {dep}/{commune}/ (remplacé)", LOG_OK)
        else:
            stats["err"] += 1
    phase("excel", "ok" if stats["err"] == 0 else "err")

    # 4. Ranger les PPT dans analyse/
    phase("ppt", "run")
    os.makedirs(ppt_dst, exist_ok=True)
    for f in ppts:
        src = os.path.join(dossier_src, f)
        dst = os.path.join(ppt_dst, f)
        qui = proprietaire_verrou(dst, ouvrir=False)
        if qui:
            if ppt_coedition is not None and _ppt_coedition(ppt_coedition, "remplacer", dst, qui, log_fn, src=src):
                stats["ppt"] += 1
            else:
                stats["err"] += 1
            continue
        if copier_remplacer(src, dst, log_fn) and _publier(publier, dst, log_fn, {"mode": "remplacer", "src": src}):
            stats["ppt"] += 1
        else:
            stats["err"] += 1
    log_fn(f"  🖼️  {stats['ppt']} PPT → {dep}/{commune}/{PPT_FOLDER}/", LOG_OK)
    phase("ppt", "ok" if stats["err"] == 0 else "err")

    # 5. Supprimer le dossier commune de Prod IA (si tout a réussi)
    phase("nettoyage", "run")
    if stats["err"] == 0:
        if supprimer:
            try:
                shutil.rmtree(dossier_src)
                log_fn(f"  🗑️  Dossier Prod IA/{commune} supprimé", LOG_WARN)
            except Exception as e:
                log_fn(f"  ⚠️ Impossible de supprimer Prod IA/{commune} : {e}", LOG_WARN)
        else:
            log_fn(f"  ⏭️ Suppression désactivée (dossier gardé)", LOG_INFO)
        phase("nettoyage", "ok")
    else:
        log_fn(f"  ⚠️ {stats['err']} erreur(s) → dossier Prod IA/{commune} conservé", LOG_WARN)
        phase("nettoyage", "err")

    return stats


def _publier(publier, chemin, log_fn, op=None) -> bool:
    """Envoie un fichier écrit vers SharePoint (source par lien) ; False + journal si refusé."""
    if publier is None:
        return True
    try:
        message = publier(chemin, op)
        if message:
            log_fn(f"    ✍️ {os.path.basename(chemin)} : {message}", LOG_INFO)
        return True
    except Exception as e:
        log_fn(f"    ❌ {os.path.basename(chemin)} non envoyé sur SharePoint : {e}", LOG_ERR)
        return False


def _ppt_coedition(ppt, mode, dst, qui, log_fn, src=None, analyse=None, lien=None):
    """PPT local ouvert (fichier verrou ~$) : écriture par PowerPoint, en co-édition.
    Retourne le résultat (dict) ou None si impossible (raison journalisée)."""
    nom = os.path.basename(dst)
    cible = url_sharepoint(dst) or dst
    try:
        r = ppt.remplacer(cible, src) if mode == "remplacer" else ppt.modifier(cible, dst, analyse, lien)
    except Exception as e:
        log_fn(f"    🔒 {nom} ouvert par {qui} : non modifié — {e}", LOG_WARN)
        return None
    if r.get("non_verifie"):
        log_fn(f"    ⚠️ {nom} : écrit en co-édition PowerPoint, mais non confirmé à la relecture "
               f"({', '.join(r['non_verifie'])})", LOG_WARN)
        return None
    log_fn(f"    ✍️ {nom} ouvert par {qui} : écrit en co-édition PowerPoint ({r.get('ouverture')})", LOG_INFO)
    return r


def _envoyer(publier, dst, op, nom, log_fn):
    """Source par lien : envoi du PPT écrit (les erreurs remontent à l'appelant)."""
    if publier:
        message = publier(dst, op)
        if message:
            log_fn(f"    ✍️ {nom} : {message}", LOG_INFO)


# ── Traitement ciblé par ID erreur ────────────────────────────────
def _journal_affichage(a, fichier, log_fn):
    """Trace ce que retirer_filtres a changé dans l'onglet Audit d'un fichier."""
    if not a:
        return
    faits = (["filtre retiré"] if a["filtres"] else []) + (["lignes réaffichées"] if a["lignes"] else [])
    if a["colonnes"]:
        faits.append(f"colonnes réaffichées : {', '.join(a['colonnes'])}")
    if faits:
        log_fn(f"  🧹 {fichier} : {' · '.join(faits)}", LOG_INFO)
    if a.get("protege"):
        log_fn(f"    🔒 {fichier} : onglet protégé, laissé masqué : {', '.join(a['protege'])} "
               "(sans effet sur la mise à jour ; ôtez la protection pour les réafficher)", LOG_INFO)
    for e in a.get("erreurs", []):
        log_fn(f"    ⚠️ {fichier} : affichage non rétabli ({e}) — sans effet sur la recherche des ID", LOG_WARN)


def _groupes_ppt(ids, excel_src, excel_dst, commune, dep, nom_dst, stats, echec, log_fn):
    """{ID erreur → [ID saisis]} : le PPT à traiter et les ID imm qu'il concerne.

    L'ID erreur de chaque ID imm est lu dans la colonne « ID erreur » de SA ligne, dans l'Excel
    Prod IA et dans l'Excel SharePoint. Le PPT n'est traité que si cet ID erreur est certain :
    - ID imm absent des deux Excel, ou cellule « ID erreur » vide        → non traité, expliqué ;
    - ID imm sur plusieurs lignes portant des ID erreur différents       → non traité (ambigu) ;
    - Prod IA et SharePoint en désaccord sur l'ID erreur de cet ID imm   → non traité (ambigu) ;
    - ID erreur d'une autre commune que celle de l'ID imm                → non traité.
    Un ID erreur saisi directement (ancien mode) est son propre identifiant."""
    imm = [i for i in ids if cle_de(i) == COL_ID_IMM]
    lus = {"prod": {}, "sp": {}}
    for cote, chemin, ou in (("prod", excel_src, f"Prod IA/{commune}"), ("sp", excel_dst, f"{dep}/{commune}/{nom_dst}")):
        if not imm or not chemin or not os.path.isfile(chemin):
            continue
        try:
            lus[cote] = lire_ids_erreur_detail(chemin, imm)
        except Exception as e:
            log_fn(f"    ⚠️ ID erreur des ID imm non lus dans {ou} : {e}", LOG_WARN)
    groupes, refus = {}, {}
    for i in ids:
        if cle_de(i) != COL_ID_IMM:
            groupes.setdefault(i.upper(), []).append(i)
            continue
        p, s = lus["prod"].get(i.upper()), lus["sp"].get(i.upper())
        valeurs = p or s or []          # Prod IA d'abord ; SharePoint si la cellule Prod IA est vide
        if p is None and s is None:
            raison = "ID imm absent de l'Excel (Prod IA et SharePoint) : ID erreur inconnu"
        elif not valeurs:
            raison = "cellule « ID erreur » vide sur la ligne de cet ID imm (Prod IA et SharePoint)"
        elif len(valeurs) > 1:
            raison = f"ID imm présent sur plusieurs lignes aux ID erreur différents ({', '.join(valeurs)})"
        elif p and s and set(p) != set(s):
            raison = f"ID erreur différent entre Prod IA ({', '.join(p)}) et SharePoint ({', '.join(s)})"
        elif _ID_ERREUR.fullmatch(valeurs[0]) and valeurs[0].split("_")[0] != commune.upper():
            raison = f"ID erreur {valeurs[0]} d'une autre commune que {commune}"
        else:
            groupes.setdefault(valeurs[0], []).append(i)
            continue
        refus.setdefault(raison, []).append(i)
    for raison, liste in refus.items():
        stats["err"] += len(liste)
        echec(liste, f"{raison} — PPT non identifié, non traité")
        log_fn(f"    ⚠️ {raison} → PPT non traité : {', '.join(liste[:6])}{' …' if len(liste) > 6 else ''}", LOG_WARN)
    partages = {e: g for e, g in groupes.items() if len(g) > 1}
    if partages:
        log_fn(f"    ℹ️ {sum(len(g) for g in partages.values())} ID imm partagent {len(partages)} PPT "
               f"(même ID erreur) : chaque PPT est traité une fois", LOG_INFO)
    return groupes


# ── Identification d'un PPT : l'ID erreur EXACT à la fin de son nom ─────
# Un PPT est « celui de l'ID erreur 73150_88 » si et seulement si son nom se termine par
# « _73150_88.pptx » (ou s'appelle « 73150_88.pptx ») — casse ignorée. Aucune approximation :
# cas_analyse_73150_088.pptx ou cas_analyse_73150_88 (1).pptx NE sont PAS l'ID erreur 73150_88.
_ID_ERREUR = re.compile(r"(?:2[AB]|\d{2})\d{3}_\d+", re.I)


def porte_id_erreur(nom: str, id_err: str) -> bool:
    n, e = os.path.basename(nom).upper(), str(id_err).strip().upper()
    if not e or n.startswith("~$") or not n.endswith(".PPTX"):
        return False
    return n == f"{e}.PPTX" or n.endswith(f"_{e}.PPTX")


def ppt_de_id(dossier, id_err) -> list[str]:
    """Noms des PPT d'un dossier (sans ses sous-dossiers) qui portent cet ID erreur."""
    if not dossier or not os.path.isdir(dossier):
        return []
    return sorted(f for f in os.listdir(dossier) if porte_id_erreur(f, id_err))


def trouver_ppt(dossier_src, id_err, dst=None):
    """Le PPT de l'ID erreur `id_err` dans le dossier commune de Prod IA (sous-dossiers compris).

    Retourne (chemin, info) : chemin = l'UNIQUE PPT dont le nom se termine par « _<ID erreur>.pptx »,
    ou None (aucun, ou plusieurs : ambigu, aucun n'est utilisé) ; info = explication pour le journal."""
    trouves, ppts, autres = [], [], 0
    for racine, _dossiers, fichiers in os.walk(dossier_src):
        for f in fichiers:
            if porte_id_erreur(f, id_err):
                trouves.append(os.path.relpath(os.path.join(racine, f), dossier_src))
            elif f.lower().endswith(".pptx") and not f.startswith("~$"):
                ppts.append(f)
            else:
                autres += 1
    if len(trouves) == 1:
        rel = trouves[0]
        info = "" if rel.upper() == nom_ppt(id_err).upper() else f"trouvé sous le nom « {rel} »"
        return os.path.join(dossier_src, rel), info
    if trouves:
        return None, (f"plusieurs PPT portent l'ID erreur {id_err} ({', '.join(sorted(trouves)[:4])}) : aucun "
                      "n'est utilisé — gardez-en un seul")
    if not ppts:
        info = f"aucun PPT dont le nom se termine par « _{id_err}.pptx » ; le dossier ne contient aucun PPT ({autres} autre(s) fichier(s))"
    else:
        apercu = ", ".join(sorted(ppts)[:3]) + (" …" if len(ppts) > 3 else "")
        info = (f"aucun PPT dont le nom se termine par « _{id_err}.pptx » ; le dossier contient "
                f"{len(ppts)} autre(s) PPT ({apercu})")
    if dst and os.path.isfile(dst):
        info += " ; un PPT existe déjà dans SharePoint pour cet ID (peut-être déjà livré)"
    return None, info


def _autres_ppt(dossier, saisis) -> list[str]:
    """PPT du dossier (sous-dossiers compris) qui ne portent AUCUN des ID erreur traités : ceux
    d'autres ID, ou dont le nom ne permet pas de dire à quel ID ils appartiennent. Le dossier est
    alors conservé, pour ne jamais supprimer un PPT non livré."""
    res = []
    for racine, _dossiers, fichiers in os.walk(dossier):
        for f in sorted(fichiers):
            if f.lower().endswith(".pptx") and not f.startswith("~$") \
                    and not any(porte_id_erreur(f, e) for e in saisis):
                res.append(f[:-len(".pptx")])
    return res


def _etape_excel(maj_excel, excel_src, excel_dst, ids, colonnes, commune, dep, nom_src, nom_dst,
                 stats, echec, log_fn):
    """Étape 3 de ranger_ids (au moins une colonne cochée) : écrit les lignes des ID.
    Retourne (donnees, ids_src, id_erreur) ; erreurs et échecs par ID vont dans stats / echec."""
    donnees, ids_src, id_erreur = None, [], {}
    # Source : la lecture ne dépend pas des filtres, ce retrait n'est donc jamais bloquant
    try:
        _journal_affichage(retirer_filtres_fichier(excel_src), f"Prod IA/{commune}/{nom_src}", log_fn)
    except PermissionError:
        log_fn(f"    ℹ️ {nom_src} (Prod IA) ouvert ailleurs : filtres non retirés, lecture faite quand même", LOG_INFO)
    except Exception as e:
        log_fn(f"    ⚠️ Filtres de {nom_src} (Prod IA) non retirés : {e}", LOG_WARN)
    try:
        r = maj_excel(excel_src, excel_dst, ids, colonnes)
        for cote, fichier in (("src", f"Prod IA/{commune}/{nom_src}"), ("dst", f"{dep}/{commune}/{nom_dst}")):
            onglet = (r.get("onglets") or {}).get(cote)
            if onglet and not est_onglet_audit(onglet):
                log_fn(f"  📄 {fichier} : pas d'onglet Audit → 1re feuille « {onglet} » utilisée "
                       f"(elle contient la colonne « ID erreur »)", LOG_INFO)
        _journal_affichage(r.get("affichage"), f"{dep}/{commune}/{nom_dst}", log_fn)
        donnees, ids_src, id_erreur = r["donnees"], r["ids_src"], r.get("id_erreur") or {}
        stats["lignes"] = len(r["maj"]); stats["excel"] = 1 if r["maj"] else 0
        if r.get("ouverture"):
            if r["ouverture"].startswith("écrit"):      # source SharePoint par lien, sans Excel
                log_fn(f"  🔗 {nom_dst} {r['ouverture']}", LOG_INFO)
            else:
                log_fn(f"  🔗 {nom_dst} ouvert dans Excel ({r['ouverture']})", LOG_INFO)
        if r.get("tentatives", 1) > 1:
            log_fn(f"    ℹ️ Excel était occupé : réussi au {r['tentatives']}e essai", LOG_INFO)
        if r.get("relance_excel"):
            log_fn(f"    🔄 Excel ne répondait plus (fenêtre bloquante invisible ?) : instance tuée et "
                   f"relancée, réussi ensuite", LOG_WARN)
        if r.get("bloque"):
            restants = [i for i in ids if i not in r["absents_src"]]
            stats["err"] += 1
            echec(restants, f"{nom_dst} verrouillé par {r['bloque']}")
            log_fn(f"    🔒 {nom_dst} verrouillé par {r['bloque']} → rien n'a été écrit, "
                   f"{len(restants)} ID mis en attente (rejouez une fois le fichier libéré)", LOG_WARN)
        if r["maj"]:
            quoi = "toutes colonnes" if colonnes is None else f"{len(colonnes)} colonne(s)"
            verif = ", valeurs vérifiées" if "non_verifies" in r else ""
            log_fn(f"  📊 {len(r['maj'])} ligne(s) mise(s) à jour ({quoi}{verif}) dans {dep}/{commune}/{nom_dst}", LOG_OK)
        for i, cols in r.get("liens_refuses", {}).items():
            log_fn(f"    🔗 {i} : onglet protégé, lien cliquable non créé (adresse écrite en texte) : {', '.join(cols)}",
                   LOG_INFO)
        for i, cols in r.get("videes", {}).items():
            log_fn(f"    🧽 {i} : ancienne valeur effacée, vide dans Prod IA : {', '.join(cols)}", LOG_INFO)
        if r.get("non_verifies"):
            stats["err"] += len(r["non_verifies"])
            echec(r["non_verifies"], "valeurs non confirmées après enregistrement")
            log_fn(f"    ⚠️ Valeurs non confirmées après enregistrement : {', '.join(r['non_verifies'])}", LOG_WARN)
        if r["col_absentes"]:
            log_fn(f"    ⚠️ Colonne(s) cochée(s) absente(s) d'un des deux Excel, ignorée(s) : {', '.join(r['col_absentes'])}", LOG_WARN)
        if r["absents_src"]:
            stats["err"] += len(r["absents_src"])
            echec(r["absents_src"], "absent de l'Excel Prod IA")
            log_fn(f"    ⚠️ Absent(s) de l'Excel Prod IA : {', '.join(r['absents_src'])}", LOG_WARN)
        if r["absents_dst"]:
            stats["err"] += len(r["absents_dst"])
            echec(r["absents_dst"], "absent de l'Excel SharePoint")
            log_fn(f"    ⚠️ Absent(s) de l'Excel SharePoint (non ajoutés) : {', '.join(r['absents_dst'])}", LOG_WARN)
    except PermissionError:
        stats["err"] += 1
        echec(ids, f"{nom_dst} verrouillé")
        log_fn(f"    ⚠️ {nom_dst} verrouillé (ouvert dans Excel ?)", LOG_WARN)
    except Exception as e:
        stats["err"] += 1
        echec(ids, f"erreur Excel : {e}")
        log_fn(f"    ❌ Erreur Excel : {e}", LOG_ERR)
    return donnees, ids_src, id_erreur


def ranger_ids(root_sp, commune, dossier_src, ids, ppt_mode, supprimer, log_fn, phase_fn=None,
               colonnes=None, maj_excel=None, publier=None, ppt_coedition=None):
    """Met à jour Dep/commune uniquement pour les ID donnés : des ID imm (ID-…), qui désignent
    chacun UNE ligne (ou un ID erreur, ancien mode). Les PPT étant nommés par ID erreur
    (cas_analyse_<ID erreur>.pptx), l'ID erreur de chaque ID imm est lu dans l'Excel ; plusieurs
    ID imm d'un même ID erreur partagent son PPT, traité une seule fois.
    ppt_mode : "remplacer", "modifier" ou None (Excel seul).
    colonnes : colonnes Excel à mettre à jour (None = toutes, [] = aucune).
    maj_excel : fonction (src, dst, ids, colonnes) → résultat ; par défaut réécriture du
                fichier (maj_lignes_excel), ou SessionExcel.maj_lignes pour la co-édition.
    publier : appelé avec chaque PPT écrit (source SharePoint par lien : envoi par l'API) ;
              ses erreurs comptent comme celles de l'écriture.
    ppt_coedition : PowerPoint (ppt_com.PowerPointALaDemande) : un PPT ouvert par quelqu'un est
              écrit en co-édition au lieu d'être laissé de côté.
    Retourne un dict stats (dont "echecs" : {ID → raison}). Si la commune ne peut pas être
    traitée du tout, stats["bloquant"] donne la raison, reprise pour chacun de ses ID."""
    def phase(n, e="run"):
        if phase_fn: phase_fn(n, e)

    def echec(liste, raison):
        for i in liste:
            stats["echecs"][i] = f"{stats['echecs'][i]} ; {raison}" if i in stats["echecs"] else raison

    def bloquant(etape, raison, conseil=""):
        log_fn(f"  ❌ {raison[0].upper()}{raison[1:]}" + (f"\n     → {conseil}" if conseil else ""), LOG_ERR)
        stats["bloquant"] = raison; stats["err"] += 1
        echec(ids, raison + (f" — {conseil}" if conseil else ""))
        phase(etape, "err")
        return stats

    maj_excel = maj_excel or maj_lignes_excel
    dep = get_dep(commune)
    dossier_dst = dossier_commune(root_sp, commune)
    ppt_dst = os.path.join(dossier_dst, PPT_FOLDER)
    excel_dst = os.path.join(dossier_dst, f"{AUDIT_PREFIX}{commune}.xlsx")
    nom_dst = os.path.basename(excel_dst)
    stats = {"lignes": 0, "excel": 0, "ppt": 0, "err": 0, "echecs": {}}
    # Aucune colonne cochée = PPT seuls : aucun des deux Excel n'est alors utilisé pour écrire.
    # L'Excel Prod IA ne sert qu'en mode « modifier » (valeurs Remarque / Lien Street View).
    excel_voulu = colonnes is None or bool(colonnes)
    besoin_src = excel_voulu or ppt_mode == "modifier"
    par_imm = any(cle_de(i) == COL_ID_IMM for i in ids)

    # 1. Vérifications
    phase("verif", "run")
    if not dossier_src or not os.path.isdir(dossier_src):
        return bloquant("verif", f"aucun dossier {commune} dans Prod IA",
                        "commune déjà rangée lors d'un précédent dispatch (son dossier est supprimé "
                        "après un rangement réussi), ou dossier pas encore déposé")
    if not os.path.isdir(dossier_dst):
        return bloquant("verif", f"dossier SharePoint {dep}/{commune} introuvable",
                        "vérifiez la racine SharePoint et la synchronisation OneDrive de ce département")
    if excel_voulu and not os.path.isfile(excel_dst):
        return bloquant("verif", f"Excel SharePoint {dep}/{commune}/{nom_dst} introuvable",
                        "pour ne traiter que les PPT, décochez toutes les colonnes Excel")
    phase("verif", "ok")

    # 2. Excel source
    phase("analyse", "run")
    excels = [f for f in os.listdir(dossier_src) if f.lower().endswith(".xlsx") and not f.startswith("~")]
    nom_src = f"{AUDIT_PREFIX}{commune}.xlsx"
    nom_src = nom_src if nom_src in excels else (excels[0] if excels else None)
    excel_src = os.path.join(dossier_src, nom_src) if nom_src else None
    if besoin_src and not nom_src:
        return bloquant("analyse", f"aucun Excel dans Prod IA/{commune}",
                        "nécessaire pour lire Remarque / Lien Street View en mode « Modifier les PPT »"
                        if not excel_voulu else "il contient les valeurs à reporter dans SharePoint")
    if ppt_mode and par_imm and not nom_src and not os.path.isfile(excel_dst):
        return bloquant("analyse", f"aucun Excel dans Prod IA/{commune} ni dans SharePoint",
                        "il faut un Excel pour retrouver l'ID erreur de chaque ID imm (nom du PPT)")
    genre = "ID imm" if par_imm else "ID erreur"
    log_fn(f"  🔎 {len(ids)} {genre}" + (f" · source {nom_src}" if besoin_src else " · PPT seuls"), LOG_INFO)
    phase("analyse", "ok")

    # 3. Excel : remplacement des seules lignes des ID
    phase("excel", "run")
    donnees, ids_src, id_erreur = None, [], {}
    if not excel_voulu:
        log_fn("  ⏭️ Excel non modifié (aucune colonne cochée) : seuls les PPT sont traités", LOG_INFO)
        phase("excel", "ok")
    else:
        donnees, ids_src, id_erreur = _etape_excel(maj_excel, excel_src, excel_dst, ids, colonnes, commune,
                                                   dep, nom_src, nom_dst, stats, echec, log_fn)
        phase("excel", "ok" if stats["err"] == 0 else "err")

    # 4. PPT
    phase("ppt", "run")
    err_avant = stats["err"]
    groupes = {}                    # {ID erreur → ID saisis} : PPT à traiter
    if ppt_mode is None:
        log_fn("  ⏭️ PPT non traités (aucune option PPT cochée)", LOG_INFO)
    else:
        os.makedirs(ppt_dst, exist_ok=True)
        if ppt_mode == "modifier" and donnees is None:
            try: donnees = lire_lignes(excel_src, ids)
            except Exception as e:
                donnees = {}; log_fn(f"    ❌ Lecture Excel Prod IA impossible : {e}", LOG_ERR)
        groupes = _groupes_ppt(ids, excel_src, excel_dst, commune, dep, nom_dst, stats, echec, log_fn)
        refus_onedrive = 0          # refus OneDrive consécutifs (malgré les réessais) : disjoncteur
        a_liberer = []              # fichiers à libérer de l'espace local APRÈS la boucle
        liste_groupes = list(groupes.items())
        for n, (id_err, ids_ppt) in enumerate(liste_groupes):
            if refus_onedrive >= SEUIL_REFUS_ONEDRIVE:
                reste = [i for _e, g in liste_groupes[n:] for i in g]
                stats["err"] += len(reste); stats["onedrive_ko"] = True
                echec(reste, "reporté : OneDrive refuse les opérations sur ce dossier (voir journal)")
                log_fn(f"    ⏸️ OneDrive a refusé {refus_onedrive} PPT de suite : les {len(reste)} suivants "
                       "sont mis en attente sans être tentés (vérifiez que OneDrive est lancé, connecté, "
                       "non suspendu, avec de l'espace disque)", LOG_WARN)
                break
            # PPT SharePoint de cet ID erreur : celui dont le nom se termine par « _<ID erreur>.pptx »
            cibles = ppt_de_id(ppt_dst, id_err)
            if len(cibles) > 1:
                stats["err"] += 1
                echec(ids_ppt, f"plusieurs PPT SharePoint portent l'ID erreur {id_err} ({', '.join(cibles[:4])}) : "
                               "aucun n'est modifié — gardez-en un seul")
                log_fn(f"    ⚠️ ID erreur {id_err} : plusieurs PPT dans SharePoint ({', '.join(cibles[:4])}) "
                       "→ aucun n'est touché, pour ne pas modifier le mauvais", LOG_WARN)
                continue
            dst = os.path.join(ppt_dst, cibles[0]) if cibles else None
            nom = cibles[0] if cibles else nom_ppt(id_err)
            qui = proprietaire_verrou(dst, ouvrir=False) if dst else None
            if qui and ppt_coedition is None:
                stats["err"] += 1; echec(ids_ppt, f"PPT {nom} ouvert par {qui} : non modifié, rejouez quand il sera fermé")
                log_fn(f"    🔒 {nom} ouvert par {qui} : non modifié (l'écraser ferait perdre son travail)", LOG_WARN)
                continue
            try:
                if ppt_mode == "remplacer" or dst is None:
                    src, info = trouver_ppt(dossier_src, id_err, dst)
                    if src is None:
                        stats["err"] += 1; echec(ids_ppt, f"PPT de l'ID erreur {id_err} non trouvé dans Prod IA — {info}")
                        log_fn(f"    ⚠️ ID erreur {id_err} : PPT non trouvé dans Prod IA/{commune} — {info}", LOG_WARN)
                        continue
                    if info:
                        log_fn(f"    ℹ️ ID erreur {id_err} : {info}", LOG_INFO)
                    if dst is None:                 # pas encore dans SharePoint : déposé sous son nom
                        dst = os.path.join(ppt_dst, os.path.basename(src)); nom = os.path.basename(src)
                        if ppt_mode == "modifier":
                            log_fn(f"    ℹ️ {nom} : aucun PPT de l'ID erreur {id_err} dans SharePoint → copie du nouveau PPT", LOG_INFO)
                    elif os.path.basename(src).upper() != nom.upper():
                        log_fn(f"    ℹ️ ID erreur {id_err} : {nom} (SharePoint) remplacé par le contenu de "
                               f"{os.path.basename(src)} (Prod IA) — nom SharePoint conservé", LOG_INFO)
                    if qui:                 # ouvert : remplacement des diapositives en co-édition
                        if not _ppt_coedition(ppt_coedition, "remplacer", dst, qui, log_fn, src=src):
                            stats["err"] += 1; echec(ids_ppt, f"PPT {nom} ouvert par {qui} : non remplacé")
                            continue
                        stats["ppt"] += 1; refus_onedrive = 0
                        continue
                    copier_ppt(src, dst)
                    _envoyer(publier, dst, {"mode": "remplacer", "src": src}, nom, log_fn)
                    a_liberer.append(dst); stats["ppt"] += 1
                    refus_onedrive = 0
                    continue
                d = next((donnees[i] for i in ids_ppt if i in donnees), None)
                # Un PPT ne porte qu'une analyse : si les ID imm qui le partagent ont des valeurs
                # différentes, on ne choisit pas à leur place.
                distinctes = {(donnees[i].get(COL_REMARQUE), donnees[i].get(COL_LIEN_SV)) for i in ids_ppt if i in donnees}
                if len(distinctes) > 1:
                    stats["err"] += 1
                    echec(ids_ppt, f"{len(ids_ppt)} ID imm partagent le PPT {nom} (ID erreur {id_err}) avec des "
                                   f"« {COL_REMARQUE} » / « {COL_LIEN_SV} » différents : PPT non modifié")
                    log_fn(f"    ⚠️ {nom} : les ID imm {', '.join(ids_ppt)} (même ID erreur {id_err}) ont des valeurs "
                           f"différentes → PPT non modifié (un PPT ne porte qu'une analyse)", LOG_WARN)
                    continue
                if d is None:
                    stats["err"] += 1; echec(ids_ppt, "PPT non modifié (ID absent de l'Excel Prod IA)")
                    log_fn(f"    ⚠️ {', '.join(ids_ppt)} absent(s) de l'Excel Prod IA → {nom} non modifié", LOG_WARN); continue
                # Vide + colonne cochée : la zone est vidée, comme dans l'Excel. Vide + non cochée : on n'y touche pas.
                analyse, lien = (d[col] or ("" if colonnes is None or col in colonnes else None)
                                 for col in (COL_REMARQUE, COL_LIEN_SV))
                if analyse is None and lien is None:
                    log_fn(f"    ⚠️ {id_err} : « {COL_REMARQUE} » et « {COL_LIEN_SV} » vides et non cochées → {nom} non modifié", LOG_WARN)
                    continue
                if qui:                     # ouvert : seules les zones, en co-édition PowerPoint
                    res = _ppt_coedition(ppt_coedition, "modifier", dst, qui, log_fn, analyse=analyse, lien=lien)
                    if res is None:
                        stats["err"] += 1; echec(ids_ppt, f"PPT {nom} ouvert par {qui} : non modifié")
                        continue
                else:
                    res = modifier_ppt(dst, analyse, lien)
                manque = [z for z, v, ok in (("Analyse", analyse, res["analyse"]),
                                             ("Lien Street View", lien, res["lien"])) if v is not None and not ok]
                vides = [c for c, v in ((COL_REMARQUE, analyse), (COL_LIEN_SV, lien)) if v is None]
                videes = [c for c, v in ((COL_REMARQUE, analyse), (COL_LIEN_SV, lien)) if v == ""]
                if manque:
                    stats["err"] += 1; echec(ids_ppt, f"PPT : zone(s) introuvable(s) {', '.join(manque)}")
                    log_fn(f"    ⚠️ {nom} : zone(s) introuvable(s) : {', '.join(manque)}", LOG_WARN)
                if vides:
                    log_fn(f"    ℹ️ {id_err} : « {', '.join(vides)} » vide et non cochée → zone du PPT laissée telle quelle", LOG_INFO)
                if videes:
                    log_fn(f"    🧽 {nom} : zone vidée, « {', '.join(videes)} » vide dans Prod IA", LOG_INFO)
                refus_onedrive = 0
                if res["analyse"] or res["lien"]:
                    if not qui:
                        _envoyer(publier, dst, {"mode": "modifier", "analyse": analyse, "lien": lien}, nom, log_fn)
                        a_liberer.append(dst)
                    stats["ppt"] += 1
            except PermissionError as e:
                detail = str(e) if publier and str(e) else "ouvert dans PowerPoint ?"
                stats["err"] += 1; echec(ids_ppt, f"PPT verrouillé ({detail})")
                log_fn(f"    ⚠️ {nom} verrouillé ({detail})", LOG_WARN)
            except ErreurOneDrive as e:
                refus_onedrive += 1
                stats["err"] += 1; echec(ids_ppt, f"PPT : {e}")
                log_fn(f"    ❌ {nom} : {e}", LOG_ERR)
            except Exception as e:
                stats["err"] += 1; echec(ids_ppt, f"PPT : {e}")
                log_fn(f"    ❌ {nom} : {e}", LOG_ERR)
        # Libération de l'espace local seulement une fois tous les PPT écrits : désépingler un
        # fichier encore en cours d'envoi le rend « en ligne uniquement » au pire moment.
        for f in a_liberer:
            onedrive_pin(f)
        verbe = "remplacé(s)" if ppt_mode == "remplacer" else "modifié(s)"
        log_fn(f"  🖼️  {stats['ppt']} PPT {verbe} → {dep}/{commune}/{PPT_FOLDER}/", LOG_OK)
    phase("ppt", "ok" if stats["err"] == err_avant else "err")

    # 5. Nettoyage : seulement si tout a réussi ET que le dossier ne contient pas de travail
    #    d'autres ID que ceux saisis (sinon on le perdrait).
    #    - Excel mis à jour : les autres ID sont ceux des lignes de l'Excel Prod IA.
    #    - PPT seuls : l'Excel n'a servi à rien (ou seulement de lecture) et n'est pas un livrable
    #      en attente ; seuls comptent les PPT d'autres ID présents dans le dossier.
    phase("nettoyage", "run")
    saisis = {i.upper() for i in ids}
    # Dans tous les cas, un PPT qui ne porte aucun des ID erreur traités (autre ID, ou PPT non livré
    # car aucune option PPT n'est cochée) garde le dossier : le supprimer le perdrait.
    ppt_autres = _autres_ppt(dossier_src, {e.upper() for e in groupes})
    if excel_voulu:
        lignes_autres = [i for i in ids_src if i not in saisis]
        autres = lignes_autres + ppt_autres
        quoi = ("ligne(s) Excel d'autres ID" if not ppt_autres else
                "PPT non traité(s)" if not lignes_autres else "ligne(s) Excel / PPT d'autres ID")
    else:   # PPT seuls : les PPT sont nommés par ID erreur — ceux des ID saisis (groupes)
        autres, quoi = ppt_autres, "PPT d'autres ID"
    if stats["err"]:
        log_fn(f"  ⚠️ {stats['err']} erreur(s) → dossier Prod IA/{commune} conservé", LOG_WARN)
        phase("nettoyage", "err")
    elif not supprimer:
        log_fn(f"  ⏭️ Suppression désactivée (dossier gardé)", LOG_INFO); phase("nettoyage", "ok")
    elif autres:
        apercu = ", ".join(autres[:5]) + (" …" if len(autres) > 5 else "")
        log_fn(f"  ⏭️ Prod IA/{commune} conservé : {len(autres)} {quoi} non traité(s) ({apercu})", LOG_INFO)
        phase("nettoyage", "ok")
    else:
        try:
            shutil.rmtree(dossier_src)
            log_fn(f"  🗑️  Dossier Prod IA/{commune} supprimé", LOG_WARN)
        except Exception as e:
            log_fn(f"  ⚠️ Impossible de supprimer Prod IA/{commune} : {e}", LOG_WARN)
        phase("nettoyage", "ok")
    return stats
