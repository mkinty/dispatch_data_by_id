"""Identification des PPT par l'ID erreur EXACT à la fin du nom (« *_<ID erreur>.pptx »).

Pour chaque ID imm, l'ID erreur est lu sur SA ligne (Excel Prod IA et SharePoint) ; le PPT traité
est celui dont le nom se termine par « _<ID erreur>.pptx », sans aucune approximation. Tout cas
ambigu est refusé (ID en attente, expliqué) plutôt que de risquer de toucher le mauvais PPT.
"""
import os

from openpyxl import Workbook

from dispatch_sna.services.dispatcher import porte_id_erreur, ranger_ids
from tests.fichiers import ppt_babayaga, ppt_bp, textes


def _arbo(tmp_path, lignes_prod, lignes_sp, ppts_sp=(), ppts_prod=()):
    sp = tmp_path / "sp" / "Dep73" / "73150"; (sp / "analyse").mkdir(parents=True)
    pr = tmp_path / "prod" / "73150"; pr.mkdir(parents=True)
    for chemin, lignes in ((sp / "audit_73150.xlsx", lignes_sp), (pr / "audit_73150.xlsx", lignes_prod)):
        wb = Workbook(); ws = wb.active; ws.title = "Audit"
        ws.append(["ID imm", "ID erreur", "Remarque", "Lien Street View"])
        for l in lignes:
            ws.append(l)
        wb.save(chemin)
    for n in ppts_sp:
        ppt_bp(sp / "analyse" / n)
    for n in ppts_prod:
        ppt_babayaga(pr / n)
    return sp, pr


def _lancer(tmp_path, pr, ids, mode, colonnes=()):
    journal = []
    st = ranger_ids(str(tmp_path / "sp"), "73150", str(pr), ids, mode, False,
                    lambda m, c=None: journal.append(m), colonnes=list(colonnes))
    return st, journal


A, B1, B2 = "ID-7315000000AA", "ID-7315000000B1", "ID-7315000000B2"


def test_regle_de_nom():
    assert porte_id_erreur("cas_analyse_73150_88.pptx", "73150_88")
    assert porte_id_erreur("Analyse V2_73150_88.PPTX", "73150_88")          # autre préfixe, casse
    assert porte_id_erreur("73150_88.pptx", "73150_88")
    for autre in ("cas_analyse_73150_088.pptx", "cas_analyse_73150_88 (1).pptx", "cas_analyse_173150_88.pptx",
                  "cas_analyse_73150_881.pptx", "~$cas_analyse_73150_88.pptx", "cas_analyse_73150_88.ppt"):
        assert not porte_id_erreur(autre, "73150_88"), autre


def test_zeros_en_tete_plus_de_doublon_silencieux(tmp_path):
    """Cas A : SharePoint a _088, l'Excel dit 88 → ce n'est PAS le même PPT ; le PPT 73150_88 est
    déposé (nouvel ID erreur), le _088 n'est jamais modifié par erreur."""
    sp, pr = _arbo(tmp_path, [[A, "73150_88", "NOUV", None]], [[A, "73150_88", "", None]],
                   ["cas_analyse_73150_088.pptx"], ["cas_analyse_73150_88.pptx"])
    st, journal = _lancer(tmp_path, pr, [A], "modifier")
    assert st["ppt"] == 1
    assert "Ancienne analyse" in textes(sp / "analyse" / "cas_analyse_73150_088.pptx")   # jamais touché
    assert any("aucun PPT de l'ID erreur 73150_88 dans SharePoint" in l for l in journal)


def test_ppt_sharepoint_d_un_autre_prefixe_est_bien_celui_de_l_id(tmp_path):
    """Remplacer : le PPT SharePoint qui porte l'ID erreur est écrasé, son nom est conservé
    (pas de second fichier à côté)."""
    sp, pr = _arbo(tmp_path, [[A, "73150_88", "x", None]], [[A, "73150_88", "", None]],
                   ["ancien_nom_73150_88.pptx"], ["cas_analyse_73150_88.pptx"])
    st, journal = _lancer(tmp_path, pr, [A], "remplacer")
    assert st["err"] == 0 and sorted(os.listdir(sp / "analyse")) == ["ancien_nom_73150_88.pptx"]
    assert "Justification IA" in textes(sp / "analyse" / "ancien_nom_73150_88.pptx")     # contenu Prod IA
    assert any("nom SharePoint conservé" in l for l in journal)


def test_plusieurs_ppt_sharepoint_pour_un_id_aucun_n_est_touche(tmp_path):
    sp, pr = _arbo(tmp_path, [[A, "73150_88", "NOUV", None]], [[A, "73150_88", "", None]],
                   ["cas_analyse_73150_88.pptx", "copie_73150_88.pptx"], ["cas_analyse_73150_88.pptx"])
    st, _ = _lancer(tmp_path, pr, [A], "remplacer")
    assert "plusieurs PPT SharePoint portent l'ID erreur 73150_88" in st["echecs"][A]
    for n in ("cas_analyse_73150_88.pptx", "copie_73150_88.pptx"):
        assert "Ancienne analyse" in textes(sp / "analyse" / n)


def test_meme_ppt_valeurs_differentes_non_modifie(tmp_path):
    """Cas B : deux ID imm, même ID erreur, Remarques différentes → on ne choisit pas."""
    sp, pr = _arbo(tmp_path, [[B1, "73150_5", "Logement 1", None], [B2, "73150_5", "Logement 2", None]],
                   [[B1, "73150_5", "", None], [B2, "73150_5", "", None]], ["cas_analyse_73150_5.pptx"])
    st, _ = _lancer(tmp_path, pr, [B1, B2], "modifier", ["Remarque"])
    assert st["ppt"] == 0 and "différents" in st["echecs"][B1] and "différents" in st["echecs"][B2]
    assert "Ancienne analyse" in textes(sp / "analyse" / "cas_analyse_73150_5.pptx")


def test_meme_ppt_memes_valeurs_traite_une_fois(tmp_path):
    sp, pr = _arbo(tmp_path, [[B1, "73150_5", "Commune", None], [B2, "73150_5", "Commune", None]],
                   [[B1, "73150_5", "", None], [B2, "73150_5", "", None]], ["cas_analyse_73150_5.pptx"])
    st, _ = _lancer(tmp_path, pr, [B1, B2], "modifier", ["Remarque"])
    assert st["err"] == 0 and st["ppt"] == 1 and "Commune" in textes(sp / "analyse" / "cas_analyse_73150_5.pptx")


def test_id_erreur_vide_message_exact(tmp_path):
    """Cas C : l'ID imm est bien là, c'est sa cellule ID erreur qui est vide."""
    _sp, pr = _arbo(tmp_path, [[A, None, "x", None]], [[A, None, "", None]])
    st, _ = _lancer(tmp_path, pr, [A], "remplacer")
    assert "cellule « ID erreur » vide" in st["echecs"][A] and "absent" not in st["echecs"][A]


def test_id_erreur_vide_dans_prod_ia_repris_de_sharepoint(tmp_path):
    sp, pr = _arbo(tmp_path, [[A, None, "x", None]], [[A, "73150_88", "", None]],
                   ["cas_analyse_73150_88.pptx"], ["cas_analyse_73150_88.pptx"])
    st, _ = _lancer(tmp_path, pr, [A], "remplacer")
    assert st["err"] == 0 and st["ppt"] == 1


def test_desaccord_prod_ia_sharepoint_rien_n_est_touche(tmp_path):
    """Cas D : même ID imm, ID erreur 73150_7 dans Prod IA et 73150_9 dans SharePoint."""
    sp, pr = _arbo(tmp_path, [[A, "73150_7", "x", None]], [[A, "73150_9", "", None]],
                   ["cas_analyse_73150_9.pptx"], ["cas_analyse_73150_7.pptx"])
    st, _ = _lancer(tmp_path, pr, [A], "remplacer")
    assert "ID erreur différent entre Prod IA (73150_7) et SharePoint (73150_9)" in st["echecs"][A]
    assert os.listdir(sp / "analyse") == ["cas_analyse_73150_9.pptx"]


def test_id_imm_sur_deux_lignes_aux_id_erreur_differents(tmp_path):
    _sp, pr = _arbo(tmp_path, [[A, "73150_1", "x", None], [A, "73150_2", "y", None]], [])
    st, _ = _lancer(tmp_path, pr, [A], "remplacer")
    assert "plusieurs lignes aux ID erreur différents (73150_1, 73150_2)" in st["echecs"][A]


def test_id_erreur_d_une_autre_commune(tmp_path):
    _sp, pr = _arbo(tmp_path, [[A, "74143_1", "x", None]], [], ppts_prod=["cas_analyse_74143_1.pptx"])
    st, _ = _lancer(tmp_path, pr, [A], "remplacer")
    assert "ID erreur 74143_1 d'une autre commune que 73150" in st["echecs"][A]


def test_ppt_non_identifiable_conserve_le_dossier_prod_ia(tmp_path):
    """Nettoyage (PPT seuls) : un PPT dont le nom ne porte aucun des ID traités n'est jamais supprimé."""
    sp, pr = _arbo(tmp_path, [[A, "73150_88", "x", None]], [[A, "73150_88", "", None]],
                   [], ["cas_analyse_73150_88.pptx", "Présentation sans ID.pptx"])
    journal = []
    st = ranger_ids(str(tmp_path / "sp"), "73150", str(pr), [A], "remplacer", True,
                    lambda m, c=None: journal.append(m), colonnes=[])
    assert st["err"] == 0 and pr.exists()
    assert any("Présentation sans ID" in l for l in journal)


# ── Les règles communes, vérifiées dans LES DEUX modes ────────────
import pytest


@pytest.mark.parametrize("mode", ["remplacer", "modifier"])
@pytest.mark.parametrize("cas, prod, sp_lignes, ppts_sp, ppts_prod, attendu", [
    ("plusieurs PPT SharePoint", [[A, "73150_88", "NOUV", None]], [[A, "73150_88", "", None]],
     ["cas_analyse_73150_88.pptx", "copie_73150_88.pptx"], ["cas_analyse_73150_88.pptx"],
     "plusieurs PPT SharePoint portent l'ID erreur 73150_88"),
    ("ID erreur vide", [[A, None, "NOUV", None]], [[A, None, "", None]],
     ["cas_analyse_73150_88.pptx"], ["cas_analyse_73150_88.pptx"], "cellule « ID erreur » vide"),
    ("désaccord Prod IA / SharePoint", [[A, "73150_7", "NOUV", None]], [[A, "73150_9", "", None]],
     ["cas_analyse_73150_9.pptx"], ["cas_analyse_73150_7.pptx"],
     "ID erreur différent entre Prod IA (73150_7) et SharePoint (73150_9)"),
    ("lignes aux ID erreur différents", [[A, "73150_1", "NOUV", None], [A, "73150_2", "NOUV", None]], [],
     ["cas_analyse_73150_1.pptx"], ["cas_analyse_73150_1.pptx"], "plusieurs lignes aux ID erreur différents"),
    ("autre commune", [[A, "74143_1", "NOUV", None]], [], ["cas_analyse_74143_1.pptx"],
     ["cas_analyse_74143_1.pptx"], "d'une autre commune"),
])
def test_cas_refuses_dans_les_deux_modes(tmp_path, mode, cas, prod, sp_lignes, ppts_sp, ppts_prod, attendu):
    sp, pr = _arbo(tmp_path, prod, sp_lignes, ppts_sp, ppts_prod)
    st, _ = _lancer(tmp_path, pr, [A], mode, ["Remarque"])
    assert attendu in st["echecs"][A] and st["ppt"] == 0
    for n in ppts_sp:                                            # aucun PPT SharePoint touché
        assert "Ancienne analyse" in textes(sp / "analyse" / n)
    assert sorted(os.listdir(sp / "analyse")) == sorted(ppts_sp)   # et aucun créé


@pytest.mark.parametrize("mode", ["remplacer", "modifier"])
def test_prefixe_different_le_ppt_sharepoint_de_l_id_est_traite_dans_les_deux_modes(tmp_path, mode):
    sp, pr = _arbo(tmp_path, [[A, "73150_88", "NOUVELLE ANALYSE", None]], [[A, "73150_88", "", None]],
                   ["ancien_nom_73150_88.pptx", "cas_analyse_73150_088.pptx"], ["cas_analyse_73150_88.pptx"])
    st, _ = _lancer(tmp_path, pr, [A], mode, ["Remarque"])
    assert st["err"] == 0 and st["ppt"] == 1
    assert sorted(os.listdir(sp / "analyse")) == ["ancien_nom_73150_88.pptx", "cas_analyse_73150_088.pptx"]
    texte = textes(sp / "analyse" / "ancien_nom_73150_88.pptx")
    assert ("Justification IA" in texte) if mode == "remplacer" else ("NOUVELLE ANALYSE" in texte)
    assert "Ancienne analyse" in textes(sp / "analyse" / "cas_analyse_73150_088.pptx")   # _088 : jamais touché


@pytest.mark.parametrize("mode", ["remplacer", "modifier"])
def test_zeros_en_tete_dans_les_deux_modes(tmp_path, mode):
    sp, pr = _arbo(tmp_path, [[A, "73150_88", "NOUV", None]], [[A, "73150_88", "", None]],
                   ["cas_analyse_73150_088.pptx"], ["cas_analyse_73150_88.pptx"])
    st, _ = _lancer(tmp_path, pr, [A], mode, ["Remarque"])
    assert st["err"] == 0
    assert "Ancienne analyse" in textes(sp / "analyse" / "cas_analyse_73150_088.pptx")
