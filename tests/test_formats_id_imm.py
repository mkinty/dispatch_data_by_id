"""ID imm au format LA POSTE : IMB/04112/X/04L6 (code INSEE entre le 1er et le 2e « / »), IMB-05023-AAACW,
à côté de ID-0411200001PH — vérifiés à CHAQUE endroit où intervient un ID imm."""
import os

import pytest
from openpyxl import Workbook, load_workbook

from dispatch_sna.services import attente
from dispatch_sna.services.chemins import calculer_apercu, rattacher_ids
from dispatch_sna.services.dispatcher import ranger_ids
from dispatch_sna.services.error_ids import est_id_imm, extraire_ids_imm, insee_de_id_imm
from dispatch_sna.services.excel_rows import cle_de, lire_cellules, lire_ids_erreur_detail, maj_lignes_excel
from dispatch_sna.services.excel_com import excel_disponible
from tests.fichiers import ppt_babayaga, ppt_bp, textes

IMB, IMB2, IDM = "IMB/04112/X/04L6", "IMB-04112-AAACW", "ID-0411200001PH"


def _excel(chemin, lignes):
    wb = Workbook(); ws = wb.active; ws.title = "Audit"
    ws.append(["ID imm", "INSEE", "ID erreur", "Remarque", "Lien Street View"])
    for l in lignes:
        ws.append(l)
    wb.save(chemin)
    return str(chemin)


# ── Saisie et code commune ────────────────────────────────────────
def test_code_insee_entre_le_premier_et_le_deuxieme_slash():
    assert insee_de_id_imm(IMB) == "04112" and insee_de_id_imm("IMB/2A004/X/0199") == "2A004"
    assert insee_de_id_imm(IMB2) == "04112" and insee_de_id_imm(IDM) == "04112"
    assert est_id_imm(IMB) and est_id_imm("imb/04112/x/04l6") and not est_id_imm("04112_5")
    assert not est_id_imm("IMB/04112") and not est_id_imm("IMB//X/04L6")


def test_collage_depuis_excel():
    texte = f"ID imm\n{IMB}\n{IDM}\t04112_5\n imb/04112/x/04l7 \n{IMB2}\nIMB/2A004/X/0199"
    assert extraire_ids_imm(texte) == {"04112": [IMB, IDM, "IMB/04112/X/04L7", IMB2], "2A004": ["IMB/2A004/X/0199"]}


def test_colonne_utilisee_pour_retrouver_la_ligne():
    assert cle_de(IMB) == cle_de(IMB2) == cle_de(IDM) == "ID imm" and cle_de("04112_5") == "ID erreur"


# ── Excel : la ligne de l'ID imm, même écrit avec des espaces / en minuscules ──
def test_ligne_retrouvee_dans_l_excel_espaces_et_casse(tmp_path):
    src = _excel(tmp_path / "src.xlsx", [[IMB, "04112", "04112_5", "NOUVELLE", None],
                                         [IDM, "04112", "04112_6", "AUTRE", None]])
    dst = _excel(tmp_path / "dst.xlsx", [["imb / 04112 / x / 04l6", "04112", "04112_5", "ancienne", None],
                                         [f" {IDM} ", "04112", "04112_6", "ancienne", None]])
    assert lire_ids_erreur_detail(dst, [IMB, IDM]) == {IMB: ["04112_5"], IDM: ["04112_6"]}
    assert lire_cellules(src, [IMB], ["Remarque"])["donnees"][IMB]["Remarque"] == "NOUVELLE"
    r = maj_lignes_excel(src, dst, [IMB, IDM], ["Remarque"])
    assert sorted(r["maj"]) == sorted([IMB, IDM]) and r["absents_dst"] == []
    assert [c.value for c in load_workbook(dst).active["D"]][1:] == ["NOUVELLE", "AUTRE"]


@pytest.mark.skipif(not excel_disponible(), reason="Excel absent")
def test_ligne_retrouvee_par_excel_co_edition(tmp_path):
    from dispatch_sna.services.excel_com import SessionExcel
    src = _excel(tmp_path / "src.xlsx", [[IMB, "04112", "04112_5", "NOUVELLE", None]])
    dst = _excel(tmp_path / "dst.xlsx", [["imb / 04112 / x / 04l6", "04112", "04112_5", "ancienne", None]])
    with SessionExcel() as xl:
        r = xl.maj_lignes(src, dst, [IMB], ["Remarque"])
    assert r["maj"] == [IMB] and load_workbook(dst).active["D2"].value == "NOUVELLE"


# ── Rangement complet d'une commune par ID imm IMB ────────────────
def test_ranger_ids_avec_id_imm_imb(tmp_path):
    sp = tmp_path / "sp" / "Dep04" / "04112"; (sp / "analyse").mkdir(parents=True)
    pr = tmp_path / "prod" / "04112"; pr.mkdir(parents=True)
    _excel(sp / "audit_04112.xlsx", [[IMB, "04112", "04112_5", "", None], [IDM, "04112", "04112_6", "", None]])
    _excel(pr / "audit_04112.xlsx", [[IMB, "04112", "04112_5", "NOUVELLE", "https://sv/5"]])
    ppt_bp(sp / "analyse" / "cas_analyse_04112_5.pptx"); ppt_bp(sp / "analyse" / "cas_analyse_04112_6.pptx")
    st = ranger_ids(str(tmp_path / "sp"), "04112", str(pr), [IMB], "modifier", True, lambda *a: None,
                    colonnes=["Remarque", "Lien Street View"])
    assert st["err"] == 0 and st["lignes"] == 1 and st["ppt"] == 1
    assert "NOUVELLE" in textes(sp / "analyse" / "cas_analyse_04112_5.pptx")
    assert "Ancienne analyse" in textes(sp / "analyse" / "cas_analyse_04112_6.pptx")      # autre ID : intact


def test_apercu_groupe_les_id_imb_par_commune(tmp_path):
    (tmp_path / "prod" / "04112").mkdir(parents=True); (tmp_path / "sp" / "Dep04" / "04112").mkdir(parents=True)
    a = calculer_apercu(True, f"{IMB}\n{IMB2}\n{IDM}", str(tmp_path / "prod"), str(tmp_path / "sp"))
    assert a["nb"] == 3 and [l[:3] for l in a["lignes"]] == [("04112", "Dep04", 3)]


# ── ID imm au code d'une commune voisine (cas réel : ID-0415200001UR dans l'Excel de 04112) ──
def test_id_imm_d_une_commune_voisine_rattache_a_la_commune_de_son_excel(tmp_path):
    voisin, imb_voisin = "ID-0415200001UR", "IMB/04152/X/0001"
    excel = _excel(tmp_path / "audit_04112.xlsx", [[voisin, "04112", "04112_9", "x", None],
                                                   [imb_voisin, "04112", "04112_10", "y", None]])
    groupes = {"04152": [voisin, imb_voisin, "ID-0415200009ZZ"], "04112": [IMB]}
    g, deplaces = rattacher_ids(groupes, {"04112": "d"}, lambda c: excel if c == "04112" else None)
    assert g == {"04112": [voisin, imb_voisin, IMB], "04152": ["ID-0415200009ZZ"]}     # introuvable : reste
    assert deplaces == {voisin: ("04152", "04112"), imb_voisin: ("04152", "04112")}


def test_rattachement_inutile_aucune_lecture(tmp_path):
    lus = []
    g, d = rattacher_ids({"04112": [IMB]}, {"04112": "x"}, lambda c: lus.append(c))
    assert g == {"04112": [IMB]} and d == {} and lus == []


# ── Bilan des échecs et rapport CSV ───────────────────────────────
def test_bilan_et_rapport_commune_d_un_id_imb(tmp_path):
    echecs = {IMB: f"ID imm {IMB} absent de l'Excel SharePoint", "IMB/04112/X/04L7": "ID imm IMB/04112/X/04L7 absent de l'Excel SharePoint",
              "IMB/38068/X/0001": "ID imm IMB/38068/X/0001 absent de l'Excel SharePoint"}
    groupes = attente.regrouper(echecs)
    assert len(groupes) == 1 and groupes[0]["communes"] == ["04112", "38068"]       # même cause, 2 communes
    chemin = attente.ecrire_rapport(str(tmp_path), echecs)
    lignes = open(chemin, encoding="utf-8-sig").read().splitlines()
    assert lignes[0].startswith("ID;Commune") and f"{IMB};04112;" in "\n".join(lignes)
