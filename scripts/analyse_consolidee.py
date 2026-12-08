"""
analyse_consolidee.py — Assemble parser_bo_offrem.py + bdpm.py pour produire
un classeur Excel consolidé : CA par génériqueur, par nature (répertoire /
hybride / remboursement), croisé avec le laboratoire et le mois, et analyse
de la "fuite" vers d'autres génériqueurs pour les molécules disponibles chez
Biogaran.

Usage :
    python3 analyse_consolidee.py fichier1.pdf [fichier2.pdf ...] --data data/ --out rapport.xlsx

Peut aussi être importé et utilisé programmatiquement (voir build_report()).
"""
import argparse
import re
import os
import sys
from pathlib import Path
from collections import defaultdict

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import DataBarRule, ColorScaleRule, FormulaRule

from parser_bo_offrem import parse_bo_offrem
from bdpm import BDPM

# ---------------------------------------------------------------------------
# Classification des offres BO-OFFREM -> génériqueur / catégorie
# ---------------------------------------------------------------------------
# Construit à partir de la table "Total Remise en % par fournisseur et par
# offre" du BO-OFFREM (pages de récapitulatif en fin de document), qui donne
# le nom de laboratoire officiel pour chaque libellé d'offre.
# ⚠️ Si de nouvelles offres apparaissent dans de futurs BO-OFFREM et ne sont
# pas dans cette table, elles ressortiront comme "À CLASSIFIER" dans le
# rapport — il suffit alors d'ajouter une ligne ci-dessous.
OFFRE_TO_GENERIQUEUR = {
    # Canal Biogaran Direct (factures unitaires CSP/Movianto) : le parser
    # met toujours offre="BIOGARAN" (pas d'ambiguïté possible sur ce canal),
    # entrée explicite pour ne pas dépendre du filtre heuristique ci-dessous.
    "BIOGARAN": ("BIOGARAN", True),
    # Clé virtuelle, jamais produite par un parser : sert uniquement à faire
    # apparaître "Générique (labo non identifié)" (filet de sécurité BDPM du
    # canal Alliance, cf. _resoudre_marque_alliance) dans les onglots de
    # synthèse (CA par génériqueur, CA type x laboratoire), qui énumèrent
    # les marques à partir de ce dictionnaire.
    "__ALLIANCE_GENERIQUE_NON_IDENTIFIE__": ("Générique (labo non identifié)", True),
    "BIOGARAN Génériques RSF": ("BIOGARAN", True),
    "OFFRE TRINARA RSF": ("EXELTIS", True),
    "EG LABO Génériques RSF": ("EG LABO", True),
    "EG LABO non remise": ("EG LABO", True),
    "SANDOZ Génériques RSF": ("SANDOZ", True),
    "SAWIS Génériques RSF": ("SAWIS", True),
    "MEDAC Génériques RSF": ("MEDAC", True),
    "ARROW Génériques RSF": ("ARROW", True),
    "ARROW non remise": ("ARROW", True),
    "ARROW NR RSF": ("ARROW", True),
    "SUBSTIPHARM non remise": ("SUBSTIPHARM", True),
    "SUN PHARMA Génériques RSF": ("SUN PHARMA", True),
    "SUN PHARMA non remise": ("SUN PHARMA", True),
    "TEVA Génériques RSF": ("TEVA", True),
    "TEVA non remise": ("TEVA", True),
    "VIATRIS Génériques RSF": ("VIATRIS", True),
    "ZENTIVA Génériques RSF": ("ZENTIVA", True),
    "ZENTIVA non remise": ("ZENTIVA", True),
    "SA NR ZENTIVA SORBITOL RSF": ("ZENTIVA", True),
    "OASE NR ACCORD HEALTHCARE RSF": ("ACCORD HEALTHCARE", True),
    "ACCORD HEALTHCARE Génériques RSF": ("ACCORD HEALTHCARE", True),
    "OASE ZYDUS RSF": ("ZYDUS", True),
    "ZYDUS Génériques RSF": ("ZYDUS", True),
    "VENIPHARM Génériques RSF": ("VENIPHARM", True),
    "OASE NR VIATRIS RSF": ("VIATRIS", True),
    "SA NR ZENTIVA RSF": ("ZENTIVA", True),
    "CRISTERS Génériques RSF": ("CRISTERS", True),
    "KRKA Génériques RSF": ("KRKA", True),
    # Offres biosimilaires : gardées comme génériqueur (True) pour ne pas
    # perdre le CA dans le rapport, mais avec une marque distincte pour ne
    # pas les confondre avec les génériques classiques dans les filtres.
    "ACCORD BIOSIMILAIRE RSF": ("ACCORD HEALTHCARE (biosimilaire)", True),
    "FRESENIUS BIOSIMILAIRE RSF": ("FRESENIUS (biosimilaire)", True),
    # Offres non-génériqueurs (dispositifs, nutrition, parapharmacie...) :
    # exclues de l'analyse génériqueur/fuite mais gardées dans le détail.
    "MARQUE CONSEIL PREMIUM RSF": ("DEPOTRADE (dispositifs)", False),
    "NUTRISENS OFFRE_1 GRP RSF": ("NUTRISENS (nutrition)", False),
    "old_NUTRISENS GRP OFFRE 2 RSF": ("NUTRISENS (nutrition)", False),
    "OASE CONVATEC RSF": ("CONVATEC (dispositifs)", False),
    "OASE MOVICOL OTC RSF": ("NORGINE (OTC)", False),
    "DEAL EMBECTA OF3_27,35% RSF": ("EMBECTA (dispositifs)", False),
    "PROMO DAYANG RSF": ("DAYANG (parapharmacie)", False),
    # ISN = Ineldea Santé Naturelle (vu sur INELDEA ENDOMELIA, recap juin 2026)
    "PROMO ISN RSF": ("INELDEA (parapharmacie)", False),
    "NESTLE PRIVILEGE AMBASS 2026 OFC RSF": ("NESTLE (nutrition)", False),
    "SIGVARIS CIBLEE 38% RSF": ("SIGVARIS (dispositifs)", False),
    "SIGVARIS DYNAVEN CIBLEE 56% RSF": ("SIGVARIS (dispositifs)", False),
    "COLOPLAST Offre Ciblée 30-15% RSF": ("COLOPLAST (dispositifs)", False),
    "COLOPLAST Offre Ciblée 30% RSF": ("COLOPLAST (dispositifs)", False),
    "COLOPLAST Offre Ciblée 23-10% RSF": ("COLOPLAST (dispositifs)", False),
    # Offres "OASE" non génériqueurs (observées sur les BO-OFFREM 2026).
    # Avant le 21/11/2026, elles étaient rattachées à tort à ACCORD HEALTHCARE
    # (cf. classify_offre).
    "OASE DAYANG RSF": ("DAYANG (parapharmacie)", False),
    "OASE ESSITY TENA RSF": ("ESSITY (dispositifs)", False),
    "OASE EVABIOTE RSF": ("EVABIOTE (parapharmacie)", False),
    "OASE LNS DELICAL 2026 RSF": ("DELICAL (nutrition)", False),
    "OASE THUASNE RSF": ("THUASNE (dispositifs)", False),
    "OFFRE DROVELIS RSF": ("DROVELIS (princeps)", False),
}

# ---------------------------------------------------------------------------
# Exclusions de l'assiette de remontée de remise (RDP) Biogaran
# ---------------------------------------------------------------------------
# Molécules Biogaran entrées au répertoire des génériques EN COURS D'ANNÉE.
# La BDPM étant toujours à jour, ces références ressortent "Générique
# (répertoire)" sur l'ensemble de l'année, y compris sur les mois où elles
# n'étaient pas encore au répertoire. Elles sont donc exclues de l'assiette
# servant au calcul de la remontée de remise (plafond cumulé 40 %,
# art. L138-9 CSS), sur toute l'année — décision pharmacien.
#
# Les lignes restent présentes dans le rapport et dans le CA total : seule
# l'assiette remise les déduit. Le marquage est tracé ligne à ligne dans
# l'onglet "Détail lignes" (colonnes "Exclu base remise" / "Motif exclusion").
#
# Clé = CIP13 (13 chiffres). Pour ajouter une référence : une ligne ici suffit,
# tous les onglets et formules suivent automatiquement.
EXCLUSIONS_BASE_REMISE = {
    "3400930302750": "OXAZEPAM BIOGARAN 10 mg cp (groupe 1913 — Seresta 10)",
    "3400930302774": "OXAZEPAM BIOGARAN 50 mg cp séc. (groupe 1914 — Seresta 50)",
    "3400930265109": "AMITRIPTYLINE BIOGARAN 40 mg/mL sol. buv. (groupe 1866 — Laroxyl)",
    "3400930336922": "NEFOPAM BIOGARAN 30 mg cp pell. (groupe 1829 — Acupan cp)",
    "3400930039540": "NEFOPAM BIOGARAN 20 mg/2 mL inj. (groupe 908 — Acupan inj.)",
}

# Motif commun affiché dans le rapport pour toutes les références ci-dessus.
MOTIF_EXCLUSION_REMISE = "Entrée au répertoire en cours d'année"

# Libellés utilisés dans la colonne "Exclu base remise" de l'onglet Détail
# lignes. Ce sont aussi les critères des SUMIFS des onglets de synthèse :
# ne pas les modifier sans mettre à jour les formules.
EXCL_OUI, EXCL_NON = "Oui", "Non"

# ---------------------------------------------------------------------------
# Assiette de remise EG LABO (décision pharmacien du 23/11/2026)
# ---------------------------------------------------------------------------
# Assiette = produits EG REMBOURSABLES (génériques du répertoire, hybrides,
# hors répertoire remboursés), tous canaux, MOINS les catégories ci-dessous
# lorsqu'elles sont remboursables. Règle par mots-clés sur le libellé facture
# et la dénomination BDPM (accents retirés, majuscules) : une nouvelle
# présentation est donc couverte sans mise à jour de liste.
GENERIQUEUR_EG = "EG LABO"
EXCLUSIONS_ASSIETTE_EG = [
    # (motif affiché, motifs qui doivent TOUS être présents)
    ("Calcium vitamine D3 remboursable", (r"CALCIUM", r"D3|COLECALCIF|CHOLECALCIF")),
    ("Nicotine remboursable", (r"NICOTIN",)),
]


# ---------------------------------------------------------------------------
# Rattrapage de remise TEVA (décision pharmacien du 23/11/2026)
# ---------------------------------------------------------------------------
# Génériques TEVA du répertoire, remboursables, tous canaux (Teva Direct et
# grossistes : OCP, Alliance). Selon le taux de remise facturé, Teva verse une
# compensation pour atteindre le taux cible (suivi mensuel dans le rapport) :
#   remise facturée 10 / 20 / 30 % -> cible 39 %
#   remise facturée 2,5 %          -> cible 12,5 %
# Compensation attendue = CA brut x taux cible - remise facturée.
GENERIQUEUR_TEVA = "TEVA"
TEVA_TAUX_CIBLE = {2.5: 0.125, 10.0: 0.39, 20.0: 0.39, 30.0: 0.39}


def palier_teva(r):
    """Palier de remise facturée (« 2,5 % », « 10 % »...) d'une ligne TEVA
    éligible au rattrapage, « autre taux » si hors grille, "" si non éligible."""
    if (r.get("genericqueur") != GENERIQUEUR_TEVA or r.get("type_medicament") != "Générique (répertoire)"
            or r.get("remboursement") == "Non remboursé (ou non renseigné)"):
        return ""
    taux = r.get("taux_remise")
    if taux is None:
        return "autre taux"
    taux = float(taux) * (100 if float(taux) <= 1 else 1)   # 0,025 ou 2,5 selon le parser
    for palier in TEVA_TAUX_CIBLE:
        if abs(taux - palier) < 0.05:
            return f"{palier:g} %".replace(".", ",")
    return "autre taux"


def trimestre_de(periode):
    if "/" not in (periode or ""):
        return ""
    mm, aaaa = periode.split("/")
    return f"{aaaa} T{(int(mm) - 1) // 3 + 1}"


def _sans_accents_maj(t):
    import unicodedata
    return "".join(c for c in unicodedata.normalize("NFKD", t or "")
                   if not unicodedata.combining(c)).upper()


def exclusion_assiette_eg(libelle, denomination, remboursement):
    """Motif d'exclusion de l'assiette EG, ou "" (produit conservé)."""
    if remboursement == "Non remboursé (ou non renseigné)":
        return ""
    texte = _sans_accents_maj(f"{libelle} {denomination}")
    for motif, regles in EXCLUSIONS_ASSIETTE_EG:
        if all(re.search(r, texte) for r in regles):
            return motif
    return ""


def cle_cip13(cip13):
    """Normalise un CIP13 en clé de comparaison : chiffres uniquement.

    Les trois parsers ne produisent pas tous le CIP sous la même forme
    (espaces, séparateurs selon le gabarit de facture), donc on compare sur
    les chiffres seuls pour éviter une exclusion silencieusement inopérante.
    """
    return re.sub(r"\D", "", str(cip13 or ""))


def exclusion_base_remise(cip13):
    """Renvoie (exclu: bool, detail: str) pour un CIP13 donné."""
    detail = EXCLUSIONS_BASE_REMISE.get(cle_cip13(cip13))
    return (detail is not None), (detail or "")


MOIS_FR = {
    "JANVIER": 1, "FEVRIER": 2, "FÉVRIER": 2, "MARS": 3, "AVRIL": 4, "MAI": 5,
    "JUIN": 6, "JUILLET": 7, "AOUT": 8, "AOÛT": 8, "SEPTEMBRE": 9,
    "OCTOBRE": 10, "NOVEMBRE": 11, "DECEMBRE": 12, "DÉCEMBRE": 12,
}


def classify_offre(offre_name):
    """Offre BO-OFFREM -> (marque, est_génériqueur).

    1. Correspondance exacte dans OFFRE_TO_GENERIQUEUR.
    2. Sinon, recherche du NOM DE LABORATOIRE en mot entier dans le libellé
       de l'offre (ex. une future "TEVA Génériques 2027 RSF" -> TEVA). Le plus
       long nom trouvé l'emporte.
    3. Sinon "À CLASSIFIER" (signalé dans le journal du rapport).

    L'ancienne règle comparait le DÉBUT du libellé au début d'une offre
    connue : "OASE NR ACCORD HEALTHCARE RSF" donnait le préfixe "OASE", si
    bien que toutes les offres "OASE ..." (Thuasne, Dayang, Delical...)
    partaient chez ACCORD HEALTHCARE, et "ACCORD HEALTHCARE Génériques RSF"
    restait non classée. Corrigé le 21/11/2026."""
    if offre_name in OFFRE_TO_GENERIQUEUR:
        return OFFRE_TO_GENERIQUEUR[offre_name]
    upper = (offre_name or "").upper()
    candidats = {}
    for brand, is_gen in OFFRE_TO_GENERIQUEUR.values():
        if brand.startswith("__") or "(" in brand and is_gen:
            continue  # clés virtuelles, biosimilaires : correspondance exacte seulement
        nom = brand.split(" (")[0].upper()
        if re.search(r"(?<![A-Z0-9])" + re.escape(nom) + r"(?![A-Z0-9])", upper):
            candidats.setdefault(nom, (brand, is_gen))
    if candidats:
        return candidats[max(candidats, key=len)]
    return ("À CLASSIFIER", None)


def detect_periode(pdf_path):
    """Extrait le mois/année depuis le nom de fichier ou le contenu du PDF."""
    name = Path(pdf_path).stem.upper()
    for mois_nom, mois_num in MOIS_FR.items():
        m = re.search(rf"{mois_nom}\D*(\d{{4}})", name)
        if m:
            return f"{mois_num:02d}/{m.group(1)}"
    import pdfplumber
    with pdfplumber.open(pdf_path) as pdf:
        text = pdf.pages[0].extract_text() or ""
    for mois_nom, mois_num in MOIS_FR.items():
        m = re.search(rf"{mois_nom}\s+(\d{{4}})", text.upper())
        if m:
            return f"{mois_num:02d}/{m.group(1)}"
    return "Inconnu"


def periode_depuis_date_facture(date_facture):
    """Convertit une date 'JJ/MM/AAAA' (ex: facture Biogaran Direct/Alliance)
    en période 'MM/AAAA', cohérente avec detect_periode() (canal OCP)."""
    if not date_facture or "/" not in date_facture:
        return "Inconnu"
    parts = date_facture.split("/")
    if len(parts) != 3:
        return "Inconnu"
    _, mm, aaaa = parts
    return f"{int(mm):02d}/{aaaa}"


def periode_sort_key(periode):
    """Clé de tri chronologique pour une période 'MM/AAAA' (les périodes
    'Inconnu' sont reléguées à la fin)."""
    if periode == "Inconnu" or "/" not in periode:
        return (9999, 99)
    mm, aaaa = periode.split("/")
    return (int(aaaa), int(mm))


def type_medicament(repertoire):
    """
    Normalise le champ `repertoire` retourné par BDPM.nature() en un type de
    médicament pour la vue croisée type x laboratoire :
      - "Générique (répertoire)" -> inchangé
      - "Princeps" -> inchangé
      - "Hors répertoire (Hybride)" -> "Hybride"
      - "Hors répertoire" -> inchangé
    NB : les biosimilaires ne sont pas distingués (cf. Méthodologie) et
    tombent dans "Hors répertoire" comme le reste des produits hors
    répertoire non hybrides.
    """
    if repertoire == "Hors répertoire (Hybride)":
        return "Hybride"
    return repertoire or "Hors répertoire"


def _enrichir_ligne(r, periode, canal, bdpm, brand, is_gen):
    """Enrichissement commun à tous les canaux : BDPM (répertoire, hybride,
    remboursement, fabricant titulaire). La résolution marque/génériqueur
    (brand, is_gen) est calculée en amont, différemment selon le canal :
    - OCP : classify_offre(offre) — traduit un nom d'offre commerciale
    - Biogaran Direct : toujours ("BIOGARAN", True), sans ambiguïté
    - Alliance : _resoudre_marque_alliance() — mot-clé désignation déjà
      résolu par le parser, filet de sécurité BDPM en second recours
    """
    nat = bdpm.nature(r["cip13"])
    groupe_id, groupe_libelle = bdpm.groupe_generique(r["cip13"])
    molecule = molecule_depuis_groupe(groupe_libelle)
    groupe_code = int(groupe_id) if groupe_id and str(groupe_id).isdigit() else None
    dosage = dosage_depuis_groupe(groupe_libelle)
    hyb = nat.get("hybride") or {}
    exclu, detail_exclu = exclusion_base_remise(r["cip13"])
    repertoire = nat["repertoire"]
    repertoire_force = False
    if exclu and repertoire == "Hors répertoire":
        # Une référence de EXCLUSIONS_BASE_REMISE est, par définition, entrée
        # au répertoire en 2026. Si la BDPM ne l'a pas encore enregistrée
        # (cas NEFOPAM BIOGARAN 30 mg, CIS 62781958 absent de CIS_GENER au
        # 19/11/2026), on la classe quand même Générique (répertoire) pour
        # qu'elle apparaisse au bon endroit — la règle reste de la garder
        # dans le CA répertoire et de ne la retirer que de l'assiette.
        repertoire = "Générique (répertoire)"
        repertoire_force = True
        if not groupe_libelle:
            m_grp = re.search(r"\(([^)]*)\)\s*$", detail_exclu)
            groupe_libelle = (m_grp.group(1) if m_grp else "") + \
                " [classement forcé : BDPM pas encore à jour]"
    remboursement = nat["remboursement"]
    if (remboursement == "Non remboursé (ou non renseigné)"
            and repertoire == "Générique (répertoire)" and r.get("tva") == 2.1):
        # Taux absent de la BDPM pour cette présentation : on reprend celui du
        # groupe générique s'il est unique, mais seulement si la ligne est
        # facturée à 2,1 % (TVA des médicaments remboursables). Les deux
        # conditions ensemble évitent de déclarer remboursé un produit vendu
        # sans ordonnance (ex. IBUPROFENE ARROW 200 mg, TVA 10 %, dont le
        # groupe compte des présentations remboursées).
        taux_grp = bdpm.taux_groupe_generique(r["cip13"])
        if taux_grp:
            remboursement = f"{taux_grp} (déduit du groupe générique)"
    return {
        **r,
        "periode": periode,
        "canal": canal,
        "genericqueur": brand,
        "est_genericqueur": is_gen,
        "repertoire": repertoire,
        "type_medicament": type_medicament(repertoire),
        "repertoire_force": repertoire_force,
        "remboursement": remboursement,
        "hybride_role": hyb.get("role") or "",
        "groupe_hybride": hyb.get("groupe_hybride") or "",
        "groupe_id": groupe_id,
        "groupe_libelle": groupe_libelle,
        "molecule": molecule,
        "dosage": dosage,
        "groupe_code": groupe_code,
        "fabricant_titulaire": bdpm.fabricant(r["cip13"]),
        # Exclusion de l'assiette de remontée de remise (cf.
        # EXCLUSIONS_BASE_REMISE). N'affecte ni le CA, ni l'analyse de
        # fuite ; le type n'est corrigé que si la BDPM est en retard.
        "exclu_base_remise": exclu,
        "motif_exclusion_remise": MOTIF_EXCLUSION_REMISE if exclu else "",
        "detail_exclusion_remise": detail_exclu,
        "motif_exclusion_eg": (exclusion_assiette_eg(r.get("libelle"), bdpm.denomination(r["cip13"]),
                                                     remboursement)
                               if brand == GENERIQUEUR_EG else ""),
    }


# Offres OCP inconnues : rattachement automatique d'après les produits
# commandés (demande pharmacien du 08/12/2026 : ne plus compléter
# OFFRE_TO_GENERIQUEUR à la main). Pour chaque produit de l'offre, le
# génériqueur est cherché dans la dénomination BDPM (« AMLODIPINE ZENTIVA »),
# sinon dans le titulaire de l'AMM (« ZENTIVA FRANCE », « EXELTIS SANTE »).
#   - un génériqueur sur au moins la moitié des produits -> offre de ce
#     génériqueur (« (biosimilaire) » si ce sont des biosimilaires) ;
#   - sinon, au moins la moitié de génériques ou d'hybrides -> « Générique
#     (labo non identifié) » ;
#   - sinon hors génériqueur (dispositifs, parapharmacie, princeps...).
# Validé le 08/12/2026 sur les 46 offres OCP de janvier à juin 2026 déjà
# classées à la main. Chaque rattachement est signalé dans le journal de
# l'analyse ; OFFRE_TO_GENERIQUEUR reste prioritaire.
SEUIL_OFFRE = 0.5
ALIAS_GENERIQUEURS = {     # mots de la dénomination ou du titulaire -> génériqueur
    "BGR": "BIOGARAN", "EG": "EG LABO", "EUROGENERICS": "EG LABO", "MYLAN": "VIATRIS", "UPJOHN": "VIATRIS",
    "SUN": "SUN PHARMA", "ACCORD": "ACCORD HEALTHCARE", "FRESENIUS": "FRESENIUS", "ACTAVIS": "TEVA",
    "RATIOPHARM": "TEVA",
}
_MARQUES_BIOSIM_CACHE = {}


def _generiqueur_dans(texte, mots):
    t = _sans_accents_maj(texte or "")
    trouve = {mots[m] for m in mots if re.search(r"(?<![A-Z0-9])" + re.escape(m) + r"(?![A-Z0-9])", t)}
    return trouve.pop() if len(trouve) == 1 else None


def classer_offre_inconnue(offre, lignes, bdpm):
    """(marque, est_génériqueur, explication) d'une offre absente de
    OFFRE_TO_GENERIQUEUR, d'après les CIP13 commandés sous cette offre."""
    noms = {b.split(" (")[0] for b, g in OFFRE_TO_GENERIQUEUR.values()
            if g is True and not b.startswith(("__", "Générique"))}
    mots = {n: n for n in noms} | ALIAS_GENERIQUEURS
    if bdpm.data_dir not in _MARQUES_BIOSIM_CACHE:
        _MARQUES_BIOSIM_CACHE[bdpm.data_dir] = marques_biosim(bdpm.data_dir, bdpm)
    biosim = _MARQUES_BIOSIM_CACHE[bdpm.data_dir]
    n = len(lignes)
    n_gen = n_bio = 0
    votes = defaultdict(int)
    for l in lignes:
        cis = bdpm.cip13_to_cis.get(l["cip13"])
        if bdpm.cis_to_type_generique.get(cis) in ("1", "2", "4") or bdpm.hybride(l["cip13"])["role"] == "H":
            n_gen += 1
        denomination = bdpm.denomination(l["cip13"]) or l.get("libelle") or ""
        if biosim.get(_marque(_sans_accents_maj(denomination)), ("", ""))[1] == "Biosimilaire":
            n_bio += 1
        g = _generiqueur_dans(denomination, mots) or _generiqueur_dans(bdpm.fabricant(l["cip13"]), mots)
        if g:
            votes[g] += 1
    if votes and max(votes.values()) >= n * SEUIL_OFFRE:
        marque = max(votes, key=votes.get)
        if n_bio >= n * SEUIL_OFFRE:
            return f"{marque} (biosimilaire)", True, f"biosimilaires {marque} sur {votes[marque]}/{n} produits"
        return marque, True, f"marque ou titulaire {marque} sur {votes[marque]}/{n} produits"
    part = n_gen / n if n else 0
    if part >= SEUIL_OFFRE:
        return ("Générique (labo non identifié)", True,
                f"génériques à {part:.0%}, aucun génériqueur majoritaire")
    return f"{offre} (classée automatiquement)", False, f"génériques à {part:.0%}, aucun génériqueur : hors génériqueur"


def enrich_rows_ocp(pdf_paths, bdpm):
    """Canal OCP : un PDF = un récap mensuel BO-OFFREM (multi-offres)."""
    lus = []
    for pdf_path in pdf_paths:
        periode = detect_periode(pdf_path)
        rows, anomalies, _ = parse_bo_offrem(pdf_path)
        if anomalies:
            print(f"⚠️  {len(anomalies)} anomalie(s) sur {pdf_path} :", file=sys.stderr)
            for a in anomalies[:10]:
                print("   ", a, file=sys.stderr)
        lus.extend((r, periode) for r in rows)
    classement = {}
    inconnues = defaultdict(list)
    for r, _ in lus:
        if r["offre"] not in classement:
            classement[r["offre"]] = classify_offre(r["offre"])
        if classement[r["offre"]][0] == "À CLASSIFIER":
            inconnues[r["offre"]].append(r)
    for offre, lignes in sorted(inconnues.items()):
        marque, is_gen, pourquoi = classer_offre_inconnue(offre, lignes, bdpm)
        classement[offre] = (marque, is_gen)
        print(f"  ℹ️  Offre OCP inconnue « {offre} » rattachée automatiquement à {marque} "
              f"({len(lignes)} ligne(s) ; {pourquoi}). Pour la fixer, l'ajouter à OFFRE_TO_GENERIQUEUR.",
              file=sys.stderr)
    return [_enrichir_ligne(r, periode, "OCP", bdpm, *classement[r["offre"]]) for r, periode in lus]


def _controler_total(facture, pdf_path):
    """Contrôle au centime : somme des montants nets des lignes extraites vs
    "Montant Total net HT" imprimé sur la facture (quand le parser le fournit).
    Un écart signale des lignes non reconnues (changement de mise en page)."""
    total = facture.get("total_net_ht")
    if total is None or not facture["lignes"]:
        return
    somme = round(sum(l["ca_pght"] for l in facture["lignes"]), 2)
    if abs(somme - total) > 0.005:
        print(f"⚠️  Écart de total sur {os.path.basename(pdf_path)} : lignes "
              f"{somme:.2f} € vs facture {total:.2f} € net HT "
              f"(écart {total - somme:.2f} €)", file=sys.stderr)


def enrich_rows_biogaran_direct(pdf_paths, bdpm):
    """Canal Biogaran Direct : un PDF = une facture de livraison unitaire.
    Génériqueur toujours BIOGARAN (pas d'ambiguïté sur ce canal)."""
    from parser_biogaran_direct import extraire_facture_biogaran_direct
    all_rows = []
    for pdf_path in pdf_paths:
        facture = extraire_facture_biogaran_direct(pdf_path)
        if facture.get("type_document") in ("avoir_rdp", "avoir"):
            # Récapitulatif des remises Biogaran (avoir RDP) ou avoir au format
            # facture électronique : pas une facture d'achat — ignoré.
            print(f"ℹ️  Avoir Biogaran ignoré : {os.path.basename(pdf_path)}", file=sys.stderr)
            continue
        if not facture["lignes"]:
            print(f"⚠️  Aucune ligne produit trouvée dans {pdf_path}", file=sys.stderr)
        for c in facture.get("controles", []):
            print(f"⚠️  {os.path.basename(pdf_path)} : {c}", file=sys.stderr)
        _controler_total(facture, pdf_path)
        periode = periode_depuis_date_facture(facture["date_facture"])
        for r in facture["lignes"]:
            all_rows.append(_enrichir_ligne(r, periode, "Biogaran Direct", bdpm, "BIOGARAN", True))
    return all_rows


def lire_factures_direct_labo(pdf_paths, bdpm):
    """Canaux « <labo> Direct » (EG LABO, SANDOZ, TEVA — cf. parser_direct_labo.py).
    Renvoie (lignes enrichies, avoirs). Les avoirs sont ignorés pour l'instant
    (liste toujours vide). Le génériqueur est le laboratoire émetteur ; type de
    médicament et remboursement viennent de la BDPM comme pour les autres canaux."""
    from parser_direct_labo import extraire_facture_direct_labo
    rows, avoirs, vues = [], [], {}
    for pdf_path in pdf_paths or []:
        nom = os.path.basename(pdf_path)
        f = extraire_facture_direct_labo(pdf_path)
        for c in f["controles"]:
            print(f"⚠️  {nom} : {c}", file=sys.stderr)
        if f["type_document"] == "inconnu":
            continue
        if f["type_document"] == "facture_sans_produit":
            print(f"  Facture {f['laboratoire']} {f['num_facture']} ({nom}) sans produit facturé "
                  "(documentation gratuite...) — ignorée")
            continue
        if f["type_document"] == "avoir_ignore":
            print(f"  Avoir {f['laboratoire']} {f['num_facture']} ({nom}) ignoré")
            continue
        if f.get("pfht_non_communique"):
            print(f"  ℹ️  {nom} : PFHT non communiqué par {f['laboratoire']} — CA = montant net facturé")
        if f["num_facture"] and f["num_facture"] in vues:
            print(f"⚠️  Facture {f['num_facture']} ({nom}) déjà comptée via {vues[f['num_facture']]} "
                  "— doublon ignoré", file=sys.stderr)
            continue
        if f["num_facture"]:
            vues[f["num_facture"]] = nom
        if f["type_document"] == "avoir_remise":
            # Avoirs de remise additionnelle : ignorés pour l'instant (décision
            # pharmacien du 22/11/2026), comme les avoirs Sandoz.
            print(f"  Avoir {f['laboratoire']} {f['num_facture']} ({nom}) ignoré")
            continue
        periode = periode_depuis_date_facture(f["date_facture"])
        for r in f["lignes"]:
            rows.append(_enrichir_ligne(r, periode, f["canal"], bdpm, f["laboratoire"], True))
    return rows, avoirs


# Certaines lignes Alliance n'ont aucun mot-clé de marque dans leur
# désignation (ex. "BISOPROLOL REF CPR 1,25MG 30" pour un Biogaran vendu sans
# suffixe de marque sur cette référence) : parser_alliance.py ne peut alors
# rien détecter dans le texte. Le titulaire officiel BDPM (bdpm.fabricant())
# permet de trancher ces cas avec certitude quand il correspond à un
# génériqueur déjà suivi ailleurs dans le pipeline (OCP, Biogaran Direct) —
# construit à partir des titulaires réels observés sur les lignes "Générique
# (labo non identifié)" du rapport du 09/07/2026 (102 lignes, remontées par
# le pharmacien qui a identifié plusieurs cas Biogaran mal classés qui
# gonflaient à tort l'onglet "Fuite Biogaran"). ⚠️ Le titulaire de l'AMM
# n'est pas toujours strictement le fournisseur commercial (cf. bdpm.py) —
# ne mapper que les libellés confirmés sur des cas réels, pas de règle
# générique automatique (risque de mal classer un cas de co-exploitation).
TITULAIRE_BDPM_TO_GENERIQUEUR = {
    "BIOGARAN": "BIOGARAN",
    "CRISTERS": "CRISTERS",
    "EG LABO - LABORATOIRES EUROGENERICS": "EG LABO",
    "SUN PHARMA FRANCE": "SUN PHARMA",
    "SUN PHARMACEUTICAL INDUSTRIES EUROPE (PAYS BAS)": "SUN PHARMA",
    "VIATRIS": "VIATRIS",
    "EXELTIS SANTE": "EXELTIS",
    "TEVA": "TEVA",
    "TEVA (PAYS-BAS)": "TEVA",
    "ARROW GENERIQUES": "ARROW",
    "SUBSTIPHARM": "SUBSTIPHARM",
}


def _resoudre_marque_alliance(r, bdpm):
    """Résout la marque génériqueur d'une ligne Alliance, par ordre de priorité :
    1. Mot-clé de désignation déjà détecté par parser_alliance.py (reflète la
       marque réellement imprimée sur le produit — la source la plus fiable).
    2. Titulaire officiel BDPM (bdpm.fabricant()), s'il correspond à un
       génériqueur connu (TITULAIRE_BDPM_TO_GENERIQUEUR ci-dessus).
    3. Filet de sécurité final : si le CIP13 est officiellement au répertoire
       générique (source ANSM, indépendante de la marque) sans titulaire
       reconnu, on le signale comme "Générique (labo non identifié)" plutôt
       que de le perdre silencieusement parmi les princeps/dispositifs."""
    if r["offre"]:
        return r["offre"], True
    marque_bdpm = TITULAIRE_BDPM_TO_GENERIQUEUR.get(bdpm.fabricant(r["cip13"]))
    if marque_bdpm:
        return marque_bdpm, True
    nat = bdpm.nature(r["cip13"])
    if nat["repertoire"] == "Générique (répertoire)":
        return "Générique (labo non identifié)", True
    return None, False


def _est_releve_alliance(pdf_path):
    """Relevé mensuel des factures Alliance (« Relevé Factures période du ... ») :
    liste des factures du mois, sans ligne produit. Ajouté à la main dans le
    canal Alliance, il est écarté ici sans alerte."""
    import unicodedata
    import pdfplumber
    try:
        with pdfplumber.open(pdf_path) as pdf:
            t = (pdf.pages[0].extract_text() or "") if pdf.pages else ""
    except Exception:
        return False
    t = "".join(c for c in unicodedata.normalize("NFKD", t) if not unicodedata.combining(c)).upper()
    return "RELEVE FACTURES PERIODE DU" in t


def enrich_rows_alliance(pdf_paths, bdpm):
    """Canal Alliance : un PDF = une facture grossiste multi-génériqueurs."""
    from parser_alliance import extraire_facture_alliance
    all_rows = []
    for pdf_path in pdf_paths:
        if _est_releve_alliance(pdf_path):
            print(f"  Relevé de factures Alliance ignoré (liste des factures, sans détail produit) : "
                  f"{os.path.basename(pdf_path)}")
            continue
        facture = extraire_facture_alliance(pdf_path)
        if not facture["lignes"] and facture.get("total_net_ht") == 0:
            # Facture à 0 € (ex. produit gratuit seul) : rien à intégrer.
            continue
        if not facture["lignes"]:
            print(f"⚠️  Aucune ligne produit trouvée dans {pdf_path}", file=sys.stderr)
        _controler_total(facture, pdf_path)
        periode = periode_depuis_date_facture(facture["date_facture"])
        for r in facture["lignes"]:
            brand, is_gen = _resoudre_marque_alliance(r, bdpm)
            all_rows.append(_enrichir_ligne(r, periode, "Alliance", bdpm, brand, is_gen))
    return all_rows


def enrich_rows(ocp_pdfs, bdpm, biogaran_direct_pdfs=None, alliance_pdfs=None):
    """Point d'entrée multi-canal : agrège les lignes enrichies de chaque
    canal fourni. `ocp_pdfs` reste le paramètre historique (positionnel,
    compatible avec les appels existants) ; les autres canaux sont optionnels."""
    all_rows = enrich_rows_ocp(ocp_pdfs, bdpm)
    if biogaran_direct_pdfs:
        all_rows.extend(enrich_rows_biogaran_direct(biogaran_direct_pdfs, bdpm))
    if alliance_pdfs:
        all_rows.extend(enrich_rows_alliance(alliance_pdfs, bdpm))
    return all_rows


def compute_biogaran_catalog(all_rows):
    catalog = set()
    for r in all_rows:
        if r["genericqueur"] == "BIOGARAN" and r["groupe_id"]:
            catalog.add(r["groupe_id"])
    return catalog


def compute_fuite(all_rows, catalog_biogaran):
    fuite = []
    for r in all_rows:
        if (
            r["est_genericqueur"] is True
            and r["genericqueur"] != "BIOGARAN"
            and r["groupe_id"]
            and r["groupe_id"] in catalog_biogaran
        ):
            fuite.append(r)
    return fuite


# ---------------------------------------------------------------------------
# Construction du classeur Excel
# ---------------------------------------------------------------------------
FONT_NAME = "Arial"
NAVY = "1F3864"
RED_LIGHT = "FCE4E4"
GREY_LIGHT = "F2F2F2"
HEADER_FONT = Font(name=FONT_NAME, bold=True, color="FFFFFF", size=11)
HEADER_FILL = PatternFill("solid", start_color=NAVY, end_color=NAVY)
SUBHEADER_FONT = Font(name=FONT_NAME, bold=True, color="FFFFFF", size=9)
SUBHEADER_FILL = PatternFill("solid", start_color="2E5395", end_color="2E5395")
TOTAL_FILL = PatternFill("solid", start_color=GREY_LIGHT, end_color=GREY_LIGHT)
SUBTOTAL_FILL = PatternFill("solid", start_color="EEF2F8", end_color="EEF2F8")
TITLE_FONT = Font(name=FONT_NAME, bold=True, size=16, color=NAVY)
SUBTITLE_FONT = Font(name=FONT_NAME, italic=True, size=10, color="666666")
NORMAL_FONT = Font(name=FONT_NAME, size=10)
BOLD_FONT = Font(name=FONT_NAME, bold=True, size=10)
THIN_BORDER = Border(*(Side(style="thin", color="CCCCCC"),) * 4)
EUR_FMT = '#,##0.00 €;(#,##0.00 €);"-"'
PCT_FMT = '0.0%'

# Palette de couleurs claires, une par génériqueur, réutilisée de façon cohérente
# sur les onglets "CA par génériqueur" et "CA type x laboratoire" (le même
# génériqueur a toujours la même couleur d'un onglet à l'autre).
LABO_PALETTE = [
    "FDEBD3",  # orange clair
    "D6EAF8",  # bleu clair
    "D5F5E3",  # vert clair
    "FCF3CF",  # jaune clair
    "F5EEF8",  # violet clair
    "FADBD8",  # rose clair
    "D1F2EB",  # turquoise clair
    "EBDEF0",  # mauve clair
    "E8F8F5",  # cyan clair
    "FEF9E7",  # crème
    "D4E6F1",  # bleu ciel
    "E9F7EF",  # menthe
    "FDF2E9",  # pêche
    "F4ECF7",  # lavande
]


def build_labo_fill_map(genericqueurs):
    """Associe une PatternFill claire à chaque génériqueur, de façon stable
    (même génériqueur -> même couleur, quel que soit l'onglet)."""
    fills = {}
    for i, gq in enumerate(genericqueurs):
        color = LABO_PALETTE[i % len(LABO_PALETTE)]
        fills[gq] = PatternFill("solid", start_color=color, end_color=color)
    return fills


def style_header_row(ws, row, ncols, col_start=1):
    for c in range(col_start, col_start + ncols):
        cell = ws.cell(row=row, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER


def autosize(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def build_sheet_detail(wb, all_rows):
    ws = wb.create_sheet("Détail lignes")
    headers = [
        "Période", "CIP13", "Libellé produit", "Laboratoire (génériqueur)",
        "Offre (libellé complet)", "Type de médicament", "Statut répertoire (détail)",
        "Remboursement", "Qté Cdée", "Qté fact", "PPHT Unit (€)", "CA PPHT (€)",
        "Taux Remise", "Remise HT (€)", "Groupe générique (libellé BDPM)",
        "Fabricant (titulaire AMM)", "Rôle hybride (R/H)", "Canal",
        # Colonnes S et T : ajoutées EN FIN de tableau à dessein, pour ne pas
        # décaler les colonnes A/D/F/H/J/L/N/R référencées par les formules
        # des onglets de synthèse.
        "Exclu base remise", "Motif exclusion base remise",
        # Colonnes U / V : exclusion de l'assiette de remise EG LABO.
        "Exclu assiette EG", "Motif exclusion EG",
        # Colonnes W / X : rattrapage de remise TEVA.
        "Palier rattrapage Teva", "Trimestre",
        # Colonnes Y / Z : onglet Simulation remise (exclusion d'une molécule
        # tous dosages confondus, filtre par année).
        "Molécule (DCI)", "Année",
        # Colonne AA : dosage (exclusion d'un seul dosage d'une molécule).
        "Dosage",
        # Colonne AB : groupe hybride ANSM (onglet Hybrides).
        "Groupe hybride (libellé ANSM)",
        # Colonne AC : ligne couverte par la liste d'exclusion de l'onglet
        # Simulation remise (formule écrite par build_sheet_simulation_remise).
        "Liste d'exclusion (Simulation remise)",
    ]
    ws.append(headers)
    style_header_row(ws, 1, len(headers))

    for r in all_rows:
        laboratoire = r["genericqueur"] if r["est_genericqueur"] else ""
        ws.append([
            r["periode"], r["cip13"], r["libelle"], laboratoire,
            r["offre"], r["type_medicament"], r["repertoire"], r["remboursement"],
            r["qte_cdee"], r["qte_fact"], r["ppht_unit"], r["ca_ppht"],
            r["taux_remise"] / 100, r["remise_ht"], r["groupe_libelle"] or "",
            r["fabricant_titulaire"] or "", r["hybride_role"], r["canal"],
            EXCL_OUI if r.get("exclu_base_remise") else EXCL_NON,
            r.get("motif_exclusion_remise", ""),
            EXCL_OUI if r.get("motif_exclusion_eg") else EXCL_NON,
            r.get("motif_exclusion_eg", ""),
            palier_teva(r),
            trimestre_de(r.get("periode")),
            r.get("molecule", ""),
            annee_de(r.get("periode")),
            r.get("dosage", ""),
            r.get("groupe_hybride", ""),
            None,
        ])

    n = len(all_rows) + 1
    for row in range(2, n + 1):
        ws.cell(row=row, column=11).number_format = EUR_FMT
        ws.cell(row=row, column=12).number_format = EUR_FMT
        ws.cell(row=row, column=13).number_format = PCT_FMT
        ws.cell(row=row, column=14).number_format = EUR_FMT
        for c in range(1, len(headers) + 1):
            ws.cell(row=row, column=c).font = NORMAL_FONT

    tab = Table(displayName="DetailLignes", ref=f"A1:{get_column_letter(len(headers))}{n}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(tab)

    widths = {"A": 10, "B": 15, "C": 32, "D": 20, "E": 30, "F": 22, "G": 24,
              "H": 16, "I": 9, "J": 9, "K": 12, "L": 12, "M": 10, "N": 12,
              "O": 35, "P": 26, "Q": 12, "R": 16, "S": 17, "T": 34, "U": 16, "V": 32, "W": 16, "X": 11, "Y": 26, "Z": 8, "AA": 14, "AB": 40, "AC": 16}
    autosize(ws, widths)
    ws.freeze_panes = "A2"
    return ws, n


def build_sheet_genericqueur(wb, n_detail, labo_fills, genericqueurs):
    ws = wb.create_sheet("CA par génériqueur")
    ws["A1"] = "CA par génériqueur — vue consolidée (toutes périodes confondues)"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "Calculé par formules SUMIF/COUNTIF depuis l'onglet 'Détail lignes'"
    ws["A2"].font = SUBTITLE_FONT

    headers = ["Génériqueur", "Nb lignes", "Qté fact totale", "CA PPHT (€)",
               "Remise HT (€)", "% du CA génériqueurs", "CA Répertoire (€)",
               "CA Hybride (€)", "CA Hors répertoire (€)", "CA Non remboursé (€)",
               "dont exclu base remise (€)", "Assiette répertoire remisable (€)"]
    start_row = 4
    for i, h in enumerate(headers, start=1):
        ws.cell(row=start_row, column=i, value=h)
    style_header_row(ws, start_row, len(headers))

    detail_sheet = "'Détail lignes'"
    # Colonnes de l'onglet Détail lignes (cf. build_sheet_detail) :
    # D=Laboratoire, F=Type de médicament, H=Remboursement, J=Qté fact,
    # L=CA PPHT, N=Remise HT, S=Exclu base remise
    col_labo, col_type, col_remb = "D", "F", "H"
    col_qte, col_ca, col_remise = "J", "L", "N"
    col_exclu = "S"

    first_data_row = start_row + 1
    for i, gq in enumerate(genericqueurs):
        row = first_data_row + i
        rng_labo = f"{detail_sheet}!${col_labo}$2:${col_labo}${n_detail}"
        rng_type = f"{detail_sheet}!${col_type}$2:${col_type}${n_detail}"
        rng_qte = f"{detail_sheet}!${col_qte}$2:${col_qte}${n_detail}"
        rng_ca = f"{detail_sheet}!${col_ca}$2:${col_ca}${n_detail}"
        rng_remise = f"{detail_sheet}!${col_remise}$2:${col_remise}${n_detail}"
        rng_remb = f"{detail_sheet}!${col_remb}$2:${col_remb}${n_detail}"
        rng_exclu = f"{detail_sheet}!${col_exclu}$2:${col_exclu}${n_detail}"

        ws.cell(row=row, column=1, value=gq)
        ws.cell(row=row, column=2, value=f"=COUNTIF({rng_labo},A{row})")
        ws.cell(row=row, column=3, value=f"=SUMIF({rng_labo},A{row},{rng_qte})")
        ws.cell(row=row, column=4, value=f"=SUMIF({rng_labo},A{row},{rng_ca})")
        ws.cell(row=row, column=5, value=f"=SUMIF({rng_labo},A{row},{rng_remise})")
        ws.cell(row=row, column=7, value=f'=SUMIFS({rng_ca},{rng_labo},A{row},{rng_type},"Générique (répertoire)")')
        ws.cell(row=row, column=8, value=f'=SUMIFS({rng_ca},{rng_labo},A{row},{rng_type},"Hybride")')
        ws.cell(row=row, column=9, value=f'=SUMIFS({rng_ca},{rng_labo},A{row},{rng_type},"Hors répertoire")')
        ws.cell(row=row, column=10, value=f'=SUMIFS({rng_ca},{rng_labo},A{row},{rng_remb},"Non remboursé (ou non renseigné)")')
        # K : part du CA répertoire portée par des références exclues de
        # l'assiette de remontée de remise (entrées au répertoire en cours
        # d'année) — cf. EXCLUSIONS_BASE_REMISE.
        ws.cell(row=row, column=11,
                value=f'=SUMIFS({rng_ca},{rng_labo},A{row},{rng_type},"Générique (répertoire)",{rng_exclu},"{EXCL_OUI}")')
        # L : assiette réellement retenue pour le calcul de la remontée.
        ws.cell(row=row, column=12, value=f"=G{row}-K{row}")

    last_row = first_data_row + len(genericqueurs) - 1
    total_row = last_row + 1
    ws.cell(row=total_row, column=1, value="TOTAL").font = BOLD_FONT
    for col in (2, 3, 4, 5, 7, 8, 9, 10, 11, 12):
        letter = get_column_letter(col)
        c = ws.cell(row=total_row, column=col, value=f"=SUM({letter}{first_data_row}:{letter}{last_row})")
        c.font = BOLD_FONT

    for row in range(first_data_row, total_row + 1):
        for col in (4, 5, 7, 8, 9, 10, 11, 12):
            ws.cell(row=row, column=col).number_format = EUR_FMT
        ws.cell(row=row, column=6, value=f"=D{row}/D${total_row}")
        ws.cell(row=row, column=6).number_format = PCT_FMT
        gq_ligne = ws.cell(row=row, column=1).value
        fill = labo_fills.get(gq_ligne)
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=row, column=c)
            if cell.font != BOLD_FONT:
                cell.font = NORMAL_FONT
            if fill is not None:
                cell.fill = fill

    widths = {"A": 20, "B": 11, "C": 15, "D": 14, "E": 14, "F": 12, "G": 16,
              "H": 14, "I": 18, "J": 16, "K": 18, "L": 20}
    autosize(ws, widths)
    return ws


# Canaux détaillés pour le laboratoire Biogaran uniquement (cf. demande
# pharmacien) dans l'onglet "CA type x laboratoire" : une ligne par canal en
# plus de la ligne agrégée "Total", pour voir comment chaque catégorie de
# médicament Biogaran (générique répertoire, hors répertoire, hybride...)
# se répartit entre les 3 flux d'approvisionnement.
CANAUX_BIOGARAN_DETAIL = ["OCP", "Alliance", "Biogaran Direct"]

# Ligne affichée sous "BIOGARAN / Générique (répertoire) / Total" : part de ce
# CA portant sur les références de EXCLUSIONS_BASE_REMISE. Ligne "dont" :
# elle n'est PAS ajoutée au TOTAL GÉNÉRAL (déjà incluse dans la ligne Total).
LIGNE_EXCLUSIONS_REPERTOIRE = "dont exclusions répertoire"
EXCL_FONT_COLOR = "9C5700"
# Ligne suivante : assiette de remise = Total − non remboursés − exclusions (même calcul que
# la colonne « Assiette retenue » de l'onglet Assiette remise Biogaran).
# Ligne de lecture, elle non plus n'entre pas dans le TOTAL GÉNÉRAL.
LIGNE_ASSIETTE_REMISE = "Assiette remise (Total − non remb. − exclusions)"
ASSIETTE_FONT_COLOR = "1F6F43"
# Même présentation pour EG LABO (décisions pharmacien du 23/11/2026) : sous
# « EG LABO / Générique (répertoire) / Total », les génériques non remboursés
# (hors assiette), les exclusions (calcium D3 et nicotine remboursables, cf.
# EXCLUSIONS_ASSIETTE_EG), puis l'assiette de remise EG = génériques du
# répertoire remboursables moins les exclusions (hybrides et autres produits
# hors répertoire, dont biosimilaires, n'en font pas partie). Détail des
# références exclues sous le tableau.
LIGNE_NR_EG = "dont non remboursés (hors assiette)"
LIGNE_EXCLUSIONS_EG = "dont exclusions (calcium D3 / nicotine remb.)"
LIGNE_REPERTOIRE_MOINS_EXCL_EG = "Assiette remise EG (Total − non remb. − exclusions)"
LIGNES_EXCLUSIONS = (LIGNE_EXCLUSIONS_REPERTOIRE, LIGNE_EXCLUSIONS_EG, LIGNE_NR_EG)
LIGNES_ASSIETTE = (LIGNE_ASSIETTE_REMISE, LIGNE_REPERTOIRE_MOINS_EXCL_EG)
NON_REMBOURSE = "Non remboursé (ou non renseigné)"


def build_sheet_type_labo(wb, all_rows, n_detail, periodes, labo_fills):
    """
    Nouvelle vue demandée : CA par type de médicament x par laboratoire,
    avec détail mensuel (une colonne de 4 sous-mesures par période) et un
    bloc "Total annuel" à droite.
    Sous-mesures par période : CA brut (= CA PPHT), Remise HT, CA remisé
    (= CA PPHT − Remise HT, hypothèse à confirmer — voir onglet Méthodologie),
    Taux de remise pondéré (= Remise HT / CA PPHT).

    Pour BIOGARAN uniquement, chaque type de médicament est en plus détaillé
    par canal (OCP / Alliance / Biogaran Direct + une ligne Total) — voir
    CANAUX_BIOGARAN_DETAIL. Les autres laboratoires gardent une seule ligne
    agrégée, comme avant.
    """
    ws = wb.create_sheet("CA type x laboratoire")
    ws["A1"] = "CA par type de médicament et par laboratoire — détail mensuel"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = ("CA remisé = CA PPHT − Remise HT (hypothèse de calcul à confirmer, "
                "voir onglet Méthodologie). Ne couvre que les lignes génériqueur "
                "(hors dispositifs/nutrition/parapharmacie). Pour Biogaran, détail "
                "par canal (OCP / Alliance / Biogaran Direct) sous chaque type de "
                "médicament ; la ligne « Total » reprend l'agrégat des 3 canaux. "
                "Cet onglet présente le CA intégral : les références exclues de "
                "l'assiette de remontée de remise y sont incluses, isolées sur la "
                "ligne « dont exclusions répertoire » et détaillées sous le tableau ; "
                "la ligne « Assiette remise » en dessous = Total − non remboursés − exclusions "
                "— voir l'onglet « Assiette remise Biogaran » pour l'assiette corrigée. "
                "Même présentation pour EG LABO : lignes « dont non remboursés », « dont exclusions » "
                "(calcium D3 et nicotine remboursables) et « Assiette remise EG » = génériques du "
                "répertoire remboursables moins les exclusions, références exclues détaillées sous "
                "le tableau — même montant que l'onglet « Assiette remise EG ».")
    ws["A2"].font = SUBTITLE_FONT

    detail_sheet = "'Détail lignes'"
    col_labo, col_type, col_canal = "D", "F", "R"
    col_periode, col_ca, col_remise = "A", "L", "N"
    rng_labo = f"{detail_sheet}!${col_labo}$2:${col_labo}${n_detail}"
    rng_type = f"{detail_sheet}!${col_type}$2:${col_type}${n_detail}"
    rng_canal = f"{detail_sheet}!${col_canal}$2:${col_canal}${n_detail}"
    rng_periode = f"{detail_sheet}!${col_periode}$2:${col_periode}${n_detail}"
    rng_ca = f"{detail_sheet}!${col_ca}$2:${col_ca}${n_detail}"
    rng_remise = f"{detail_sheet}!${col_remise}$2:${col_remise}${n_detail}"
    rng_cip = f"{detail_sheet}!$B$2:$B${n_detail}"
    rng_exclu = f"{detail_sheet}!$S$2:$S${n_detail}"
    rng_exclu_eg = f"{detail_sheet}!$U$2:$U${n_detail}"
    rng_remb = f"{detail_sheet}!$H$2:$H${n_detail}"

    header_row1, header_row2 = 4, 5
    ws.cell(row=header_row1, column=1, value="Laboratoire")
    ws.cell(row=header_row1, column=2, value="Type de médicament")
    ws.cell(row=header_row1, column=3, value="Canal / détail")
    ws.merge_cells(start_row=header_row1, start_column=1, end_row=header_row2, end_column=1)
    ws.merge_cells(start_row=header_row1, start_column=2, end_row=header_row2, end_column=2)
    ws.merge_cells(start_row=header_row1, start_column=3, end_row=header_row2, end_column=3)

    sub_labels = ["CA brut (€)", "Remise (€)", "CA remisé (€)", "Taux remise pondéré"]
    col = 4
    period_col_start = {}
    for periode in periodes:
        period_col_start[periode] = col
        ws.merge_cells(start_row=header_row1, start_column=col, end_row=header_row1, end_column=col + 3)
        ws.cell(row=header_row1, column=col, value=periode)
        for j, lbl in enumerate(sub_labels):
            ws.cell(row=header_row2, column=col + j, value=lbl)
        col += 4
    total_col_start = col
    ws.merge_cells(start_row=header_row1, start_column=col, end_row=header_row1, end_column=col + 3)
    ws.cell(row=header_row1, column=col, value="TOTAL ANNUEL")
    for j, lbl in enumerate(sub_labels):
        ws.cell(row=header_row2, column=col + j, value=lbl)
    n_cols_total = col + 3

    for r in range(header_row1, header_row2 + 1):
        for c in range(1, n_cols_total + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = SUBHEADER_FONT if r == header_row2 else HEADER_FONT
            cell.fill = SUBHEADER_FILL if r == header_row2 else HEADER_FILL
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = THIN_BORDER

    # Combinaisons (laboratoire, type) réellement présentes dans les données,
    # restreintes aux lignes génériqueur (cohérent avec l'onglet CA par génériqueur).
    combos = sorted({
        (r["genericqueur"], r["type_medicament"])
        for r in all_rows if r["est_genericqueur"] is True
    })

    # Construit la liste finale des lignes à afficher : (labo, type_med, canal).
    # canal = None -> ligne agrégée classique (tous laboratoires hors Biogaran).
    # Pour Biogaran : une ligne par canal de CANAUX_BIOGARAN_DETAIL, puis une
    # ligne canal="Total" qui reprend l'agrégat (identique à l'ancien comportement).
    lignes_a_afficher = []
    for labo, type_med in combos:
        if labo == "BIOGARAN":
            for canal in CANAUX_BIOGARAN_DETAIL:
                lignes_a_afficher.append((labo, type_med, canal))
            lignes_a_afficher.append((labo, type_med, "Total"))
            if type_med == "Générique (répertoire)":
                # Assiette RDP = répertoire − non remboursés − exclusions
                # (non remboursés hors assiette : décision pharmacien du 23/11/2026)
                lignes_a_afficher.append((labo, type_med, LIGNE_NR_EG))
                lignes_a_afficher.append((labo, type_med, LIGNE_EXCLUSIONS_REPERTOIRE))
                lignes_a_afficher.append((labo, type_med, LIGNE_ASSIETTE_REMISE))
        elif labo == GENERIQUEUR_EG and type_med == "Générique (répertoire)":
            lignes_a_afficher.append((labo, type_med, "Total"))
            lignes_a_afficher.append((labo, type_med, LIGNE_NR_EG))
            lignes_a_afficher.append((labo, type_med, LIGNE_EXCLUSIONS_EG))
            lignes_a_afficher.append((labo, type_med, LIGNE_REPERTOIRE_MOINS_EXCL_EG))
        else:
            lignes_a_afficher.append((labo, type_med, None))

    first_data_row = header_row2 + 1
    for i, (labo, type_med, canal) in enumerate(lignes_a_afficher):
        row = first_data_row + i
        ws.cell(row=row, column=1, value=labo)
        ws.cell(row=row, column=2, value=type_med)
        ws.cell(row=row, column=3, value=canal if canal else "")

        # Critère canal additionnel uniquement sur les lignes de détail par
        # canal (OCP/Alliance/Biogaran Direct) ; les lignes "Total" et les
        # lignes des autres laboratoires restent agrégées tous canaux, comme
        # avant.
        canal_crit = f',{rng_canal},"{canal}"' if canal in CANAUX_BIOGARAN_DETAIL else ""
        if canal == LIGNE_EXCLUSIONS_REPERTOIRE:
            canal_crit = f',{rng_exclu},"{EXCL_OUI}"'
        elif canal == LIGNE_EXCLUSIONS_EG:
            canal_crit = f',{rng_exclu_eg},"{EXCL_OUI}"'
        elif canal == LIGNE_NR_EG:
            # Non remboursés hors références déjà exclues (pas de double déduction)
            canal_crit = f',{rng_remb},"{NON_REMBOURSE}",{rng_exclu},"{EXCL_NON}"'

        if canal in LIGNES_ASSIETTE:
            # Total − lignes « dont » situées entre la ligne Total et celle-ci.
            n_dont = 3   # Total, puis « dont non remboursés » et « dont exclusions »
            for periode in list(periodes) + ["__TOTAL__"]:
                c0 = period_col_start[periode] if periode != "__TOTAL__" else total_col_start
                for off in (0, 1):
                    L = get_column_letter(c0 + off)
                    moins = "".join(f"-{L}{row - k}" for k in range(1, n_dont))
                    ws.cell(row=row, column=c0 + off, value=f"={L}{row - n_dont}{moins}")
                ca_cell = f"{get_column_letter(c0)}{row}"
                remise_cell = f"{get_column_letter(c0 + 1)}{row}"
                ws.cell(row=row, column=c0 + 2, value=f"={ca_cell}-{remise_cell}")
                ws.cell(row=row, column=c0 + 3, value=f"=IFERROR({remise_cell}/{ca_cell},0)")
            continue

        for periode in periodes:
            c0 = period_col_start[periode]
            ca_cell = f"{get_column_letter(c0)}{row}"
            remise_cell = f"{get_column_letter(c0 + 1)}{row}"
            ws.cell(row=row, column=c0,
                    value=f'=SUMIFS({rng_ca},{rng_labo},$A{row},{rng_type},$B{row},{rng_periode},"{periode}"{canal_crit})')
            ws.cell(row=row, column=c0 + 1,
                    value=f'=SUMIFS({rng_remise},{rng_labo},$A{row},{rng_type},$B{row},{rng_periode},"{periode}"{canal_crit})')
            ws.cell(row=row, column=c0 + 2, value=f"={ca_cell}-{remise_cell}")
            ws.cell(row=row, column=c0 + 3, value=f"=IFERROR({remise_cell}/{ca_cell},0)")

        c0 = total_col_start
        ca_cell = f"{get_column_letter(c0)}{row}"
        remise_cell = f"{get_column_letter(c0 + 1)}{row}"
        # Total annuel = somme sur TOUTES les lignes de la combinaison, sans filtre
        # de période (donc robuste même si une période n'est pas dans `periodes`,
        # ex. période "Inconnu" faute de PDF exploitable pour un mois donné).
        ws.cell(row=row, column=c0,
                value=f'=SUMIFS({rng_ca},{rng_labo},$A{row},{rng_type},$B{row}{canal_crit})')
        ws.cell(row=row, column=c0 + 1,
                value=f'=SUMIFS({rng_remise},{rng_labo},$A{row},{rng_type},$B{row}{canal_crit})')
        ws.cell(row=row, column=c0 + 2, value=f"={ca_cell}-{remise_cell}")
        ws.cell(row=row, column=c0 + 3, value=f"=IFERROR({remise_cell}/{ca_cell},0)")

    last_row = first_data_row + len(lignes_a_afficher) - 1

    # Ligne TOTAL GÉNÉRAL — exclut explicitement les lignes de détail par canal
    # Biogaran (OCP/Alliance/Biogaran Direct) pour ne pas compter 3 fois le CA
    # déjà inclus dans la ligne "Total" de chaque type de médicament Biogaran.
    total_row = last_row + 1
    ws.cell(row=total_row, column=1, value="TOTAL GÉNÉRAL").font = BOLD_FONT
    ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=3)
    exclusion_canaux = "".join(f',{get_column_letter(3)}{first_data_row}:{get_column_letter(3)}{last_row},"<>{c}"'
                                for c in CANAUX_BIOGARAN_DETAIL + list(LIGNES_EXCLUSIONS)
                                + list(LIGNES_ASSIETTE))
    for periode in list(periodes) + ["__TOTAL__"]:
        c0 = period_col_start[periode] if periode != "__TOTAL__" else total_col_start
        for offset in (0, 1):  # CA brut, Remise : sommables
            letter = get_column_letter(c0 + offset)
            ws.cell(row=total_row, column=c0 + offset,
                    value=f"=SUMIFS({letter}{first_data_row}:{letter}{last_row}{exclusion_canaux})").font = BOLD_FONT
        ca_cell = f"{get_column_letter(c0)}{total_row}"
        remise_cell = f"{get_column_letter(c0 + 1)}{total_row}"
        ws.cell(row=total_row, column=c0 + 2, value=f"={ca_cell}-{remise_cell}").font = BOLD_FONT
        ws.cell(row=total_row, column=c0 + 3, value=f"=IFERROR({remise_cell}/{ca_cell},0)").font = BOLD_FONT

    # Mise en forme des nombres + police + fond gris sur la ligne total,
    # fond couleur par génériqueur sur les lignes de données. Les lignes de
    # détail par canal Biogaran sont en italique (sous-détail), la ligne
    # "Total" Biogaran repasse en gras (comme l'ancienne ligne unique).
    for row in range(first_data_row, total_row + 1):
        is_total = (row == total_row)
        labo_ligne = ws.cell(row=row, column=1).value
        canal_ligne = ws.cell(row=row, column=3).value
        is_canal_detail = canal_ligne in CANAUX_BIOGARAN_DETAIL
        is_sous_total_biogaran = (canal_ligne == "Total")
        is_ligne_exclusions = (canal_ligne in LIGNES_EXCLUSIONS)
        is_ligne_assiette = (canal_ligne in LIGNES_ASSIETTE)
        fill = labo_fills.get(labo_ligne) if not is_total else None
        for periode in list(periodes) + ["__TOTAL__"]:
            c0 = period_col_start[periode] if periode != "__TOTAL__" else total_col_start
            ws.cell(row=row, column=c0).number_format = EUR_FMT
            ws.cell(row=row, column=c0 + 1).number_format = EUR_FMT
            ws.cell(row=row, column=c0 + 2).number_format = EUR_FMT
            ws.cell(row=row, column=c0 + 3).number_format = PCT_FMT
        for c in range(1, n_cols_total + 1):
            cell = ws.cell(row=row, column=c)
            if is_total:
                cell.fill = TOTAL_FILL
                if cell.font != BOLD_FONT:
                    cell.font = BOLD_FONT
            else:
                if is_ligne_assiette:
                    cell.font = Font(name=FONT_NAME, bold=True, size=9,
                                     color=ASSIETTE_FONT_COLOR)
                elif is_ligne_exclusions:
                    cell.font = Font(name=FONT_NAME, italic=True, bold=True, size=9,
                                     color=EXCL_FONT_COLOR)
                elif is_canal_detail:
                    cell.font = Font(name=FONT_NAME, italic=True, size=9, color="555555")
                elif is_sous_total_biogaran:
                    cell.font = BOLD_FONT
                elif cell.font not in (BOLD_FONT,):
                    cell.font = NORMAL_FONT
                if fill is not None:
                    cell.fill = fill

    # Liste des références exclues, sous le tableau : une ligne par CIP13 avec
    # le même détail mensuel ; leur somme = ligne « dont exclusions répertoire ».
    if EXCLUSIONS_BASE_REMISE:
        row = total_row + 2
        titre = ws.cell(row=row, column=1,
                        value="Exclusions répertoire — références Biogaran entrées au "
                              "répertoire en cours d'année, déduites de l'assiette de "
                              "remontée de remise (incluses dans le CA ci-dessus)")
        titre.font = BOLD_FONT
        row += 1
        types_par_cip = defaultdict(set)
        for r_ in all_rows:
            if r_.get("exclu_base_remise"):
                types_par_cip[cle_cip13(r_["cip13"])].add(r_.get("type_medicament") or "")
        for c, lbl in enumerate(["CIP13", "Libellé", "Classement (BDPM)"], start=1):
            cell = ws.cell(row=row, column=c, value=lbl)
            cell.font = SUBHEADER_FONT
            cell.fill = SUBHEADER_FILL
            cell.border = THIN_BORDER
        row += 1
        first_excl_row = row
        for cip13, libelle in sorted(EXCLUSIONS_BASE_REMISE.items(), key=lambda kv: kv[1]):
            ws.cell(row=row, column=1, value=cip13)
            ws.cell(row=row, column=2, value=libelle)
            ws.cell(row=row, column=3,
                    value=" / ".join(sorted(types_par_cip.get(cip13, set())))
                    or "Non acheté sur la période")
            for periode in list(periodes) + ["__TOTAL__"]:
                c0 = period_col_start[periode] if periode != "__TOTAL__" else total_col_start
                per_crit = f',{rng_periode},"{periode}"' if periode != "__TOTAL__" else ""
                ca_cell = f"{get_column_letter(c0)}{row}"
                remise_cell = f"{get_column_letter(c0 + 1)}{row}"
                ws.cell(row=row, column=c0,
                        value=f'=SUMIFS({rng_ca},{rng_cip},$A{row}{per_crit})')
                ws.cell(row=row, column=c0 + 1,
                        value=f'=SUMIFS({rng_remise},{rng_cip},$A{row}{per_crit})')
                ws.cell(row=row, column=c0 + 2, value=f"={ca_cell}-{remise_cell}")
                ws.cell(row=row, column=c0 + 3, value=f"=IFERROR({remise_cell}/{ca_cell},0)")
            row += 1
        last_excl_row = row - 1
        # Ligne 1 : total de toutes les références listées.
        ws.cell(row=row, column=1, value="Total références exclues")
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
        for periode in list(periodes) + ["__TOTAL__"]:
            c0 = period_col_start[periode] if periode != "__TOTAL__" else total_col_start
            for offset in (0, 1):
                letter = get_column_letter(c0 + offset)
                ws.cell(row=row, column=c0 + offset,
                        value=f"=SUM({letter}{first_excl_row}:{letter}{last_excl_row})")
            ca_cell = f"{get_column_letter(c0)}{row}"
            remise_cell = f"{get_column_letter(c0 + 1)}{row}"
            ws.cell(row=row, column=c0 + 2, value=f"={ca_cell}-{remise_cell}")
            ws.cell(row=row, column=c0 + 3, value=f"=IFERROR({remise_cell}/{ca_cell},0)")
        # Ligne 2 : seules les références classées Générique (répertoire) sont
        # dans l'assiette, donc réellement déduites — égale à la ligne
        # « dont exclusions répertoire » du tableau.
        row += 1
        ws.cell(row=row, column=1,
                value="dont déduit de l'assiette (classé Générique répertoire)")
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
        rng_cls = f"$C${first_excl_row}:$C${last_excl_row}"
        for periode in list(periodes) + ["__TOTAL__"]:
            c0 = period_col_start[periode] if periode != "__TOTAL__" else total_col_start
            for offset in (0, 1):
                letter = get_column_letter(c0 + offset)
                ws.cell(row=row, column=c0 + offset,
                        value=f'=SUMIFS({letter}{first_excl_row}:{letter}{last_excl_row},'
                              f'{rng_cls},"Générique (répertoire)")')
            ca_cell = f"{get_column_letter(c0)}{row}"
            remise_cell = f"{get_column_letter(c0 + 1)}{row}"
            ws.cell(row=row, column=c0 + 2, value=f"={ca_cell}-{remise_cell}")
            ws.cell(row=row, column=c0 + 3, value=f"=IFERROR({remise_cell}/{ca_cell},0)")
        total_excl_row = row
        for r in range(first_excl_row, total_excl_row + 1):
            for periode in list(periodes) + ["__TOTAL__"]:
                c0 = period_col_start[periode] if periode != "__TOTAL__" else total_col_start
                for off in (0, 1, 2):
                    ws.cell(row=r, column=c0 + off).number_format = EUR_FMT
                ws.cell(row=r, column=c0 + 3).number_format = PCT_FMT
            for c in range(1, n_cols_total + 1):
                cell = ws.cell(row=r, column=c)
                cell.border = THIN_BORDER
                if r >= last_excl_row + 1:
                    cell.font = Font(name=FONT_NAME, bold=True, size=9, color=EXCL_FONT_COLOR)
                    cell.fill = TOTAL_FILL
                else:
                    cell.font = NORMAL_FONT
            if r <= last_excl_row:
                ws.cell(row=r, column=2).alignment = Alignment(wrap_text=True, vertical="center")
                ws.cell(row=r, column=3).alignment = Alignment(wrap_text=True, vertical="center")

    # Exclusions EG : références réellement achetées (les règles portent sur
    # le libellé, pas sur une liste fixe de CIP), même présentation que Biogaran.
    bas = total_excl_row if EXCLUSIONS_BASE_REMISE else total_row
    refs_eg = {}
    for r_ in all_rows:
        if r_.get("motif_exclusion_eg"):
            ref = refs_eg.setdefault(r_["cip13"], {"libelle": r_.get("libelle") or "",
                                                   "motifs": set(), "types": set()})
            ref["motifs"].add(r_["motif_exclusion_eg"])
            ref["types"].add(r_.get("type_medicament") or "")
    if any(r_.get("genericqueur") == GENERIQUEUR_EG for r_ in all_rows):
        row = bas + 2
        ws.cell(row=row, column=1,
                value="Exclusions EG LABO — calcium vitamine D3 et nicotine remboursables, "
                      "déduits de l'assiette de remise EG (inclus dans le CA ci-dessus)").font = BOLD_FONT
        row += 1
        if not refs_eg:
            ws.cell(row=row, column=1,
                    value="Aucune référence exclue achetée sur la période.").font = NORMAL_FONT
        else:
            for c, lbl in enumerate(["CIP13", "Libellé — motif", "Classement (BDPM)"], start=1):
                cell = ws.cell(row=row, column=c, value=lbl)
                cell.font, cell.fill, cell.border = SUBHEADER_FONT, SUBHEADER_FILL, THIN_BORDER
            row += 1
            first_eg = row
            for cip, ref in sorted(refs_eg.items(), key=lambda kv: (sorted(kv[1]["motifs"]), kv[1]["libelle"])):
                ws.cell(row=row, column=1, value=cip)
                ws.cell(row=row, column=2,
                        value=f"{ref['libelle']} — {' / '.join(sorted(ref['motifs']))}")
                ws.cell(row=row, column=3, value=" / ".join(sorted(ref["types"])))
                for periode in list(periodes) + ["__TOTAL__"]:
                    c0 = period_col_start[periode] if periode != "__TOTAL__" else total_col_start
                    per_crit = f',{rng_periode},"{periode}"' if periode != "__TOTAL__" else ""
                    ca_cell = f"{get_column_letter(c0)}{row}"
                    remise_cell = f"{get_column_letter(c0 + 1)}{row}"
                    crit = f'{rng_cip},$A{row},{rng_labo},"{GENERIQUEUR_EG}",{rng_exclu_eg},"{EXCL_OUI}"{per_crit}'
                    ws.cell(row=row, column=c0, value=f"=SUMIFS({rng_ca},{crit})")
                    ws.cell(row=row, column=c0 + 1, value=f"=SUMIFS({rng_remise},{crit})")
                    ws.cell(row=row, column=c0 + 2, value=f"={ca_cell}-{remise_cell}")
                    ws.cell(row=row, column=c0 + 3, value=f"=IFERROR({remise_cell}/{ca_cell},0)")
                row += 1
            last_eg = row - 1
            libelles_tot = [("Total références exclues", None),
                            ("dont classé Générique (répertoire) — égal à la ligne « dont exclusions »",
                             "Générique (répertoire)")]
            for libelle_tot, classement in libelles_tot:
                ws.cell(row=row, column=1, value=libelle_tot)
                ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
                for periode in list(periodes) + ["__TOTAL__"]:
                    c0 = period_col_start[periode] if periode != "__TOTAL__" else total_col_start
                    for off in (0, 1):
                        L = get_column_letter(c0 + off)
                        if classement is None:
                            f_ = f"=SUM({L}{first_eg}:{L}{last_eg})"
                        else:
                            f_ = (f'=SUMIFS({L}{first_eg}:{L}{last_eg},'
                                  f'$C${first_eg}:$C${last_eg},"{classement}")')
                        ws.cell(row=row, column=c0 + off, value=f_)
                    ca_cell = f"{get_column_letter(c0)}{row}"
                    remise_cell = f"{get_column_letter(c0 + 1)}{row}"
                    ws.cell(row=row, column=c0 + 2, value=f"={ca_cell}-{remise_cell}")
                    ws.cell(row=row, column=c0 + 3, value=f"=IFERROR({remise_cell}/{ca_cell},0)")
                row += 1
            for r in range(first_eg, row):
                for periode in list(periodes) + ["__TOTAL__"]:
                    c0 = period_col_start[periode] if periode != "__TOTAL__" else total_col_start
                    for off in (0, 1, 2):
                        ws.cell(row=r, column=c0 + off).number_format = EUR_FMT
                    ws.cell(row=r, column=c0 + 3).number_format = PCT_FMT
                for c in range(1, n_cols_total + 1):
                    cell = ws.cell(row=r, column=c)
                    cell.border = THIN_BORDER
                    if r > last_eg:
                        cell.font = Font(name=FONT_NAME, bold=True, size=9, color=EXCL_FONT_COLOR)
                        cell.fill = TOTAL_FILL
                    else:
                        cell.font = NORMAL_FONT
                if r <= last_eg:
                    ws.cell(row=r, column=2).alignment = Alignment(wrap_text=True, vertical="center")
                    ws.cell(row=r, column=3).alignment = Alignment(wrap_text=True, vertical="center")

    widths = {"A": 18, "B": 22, "C": 16}
    for c in range(4, n_cols_total + 1):
        widths[get_column_letter(c)] = 13
    autosize(ws, widths)
    ws.freeze_panes = f"D{first_data_row}"
    return ws


# Plafond légal de remise cumulée sur les génériques remboursables
# (art. L138-9 CSS) : remise facturée + remontée (RDP) ne peut excéder 40 %.
PLAFOND_REMISE_GENERIQUES = 0.40


def build_sheet_assiette_remise(wb, all_rows, n_detail):
    """
    Assiette de la remontée de remise (RDP) Biogaran, mois par mois.

    Part du CA répertoire Biogaran et en déduit les références exclues
    (entrées au répertoire en cours d'année — cf. EXCLUSIONS_BASE_REMISE),
    pour obtenir l'assiette réellement retenue, le taux de remise pondéré
    sur cette assiette, et la remontée théorique restant à percevoir au
    plafond de 40 %.

    Tout est en formules pointant sur l'onglet "Détail lignes" : les
    montants restent vérifiables et recalculables dans Excel.
    """
    ws = wb.create_sheet("Assiette remise Biogaran")
    ws["A1"] = "Assiette de la remontée de remise Biogaran — détail mensuel"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = ("Assiette = génériques Biogaran du répertoire, remboursables, moins les références "
                "entrées au répertoire en cours d'année (déduites sur toute l'année). Les génériques "
                "non remboursés sont hors assiette (colonne C). "
                "La remontée théorique est un calcul au plafond de 40 % "
                "(art. L138-9 CSS) : à rapprocher des avoirs RDP réellement reçus, "
                "ce n'est pas un montant dû constaté.")
    ws["A2"].font = SUBTITLE_FONT

    detail_sheet = "'Détail lignes'"
    # Colonnes de l'onglet Détail lignes (cf. build_sheet_detail) :
    # A=Période, D=Laboratoire, F=Type de médicament, L=CA PPHT, N=Remise HT,
    # S=Exclu base remise
    rng_periode = f"{detail_sheet}!$A$2:$A${n_detail}"
    rng_labo = f"{detail_sheet}!$D$2:$D${n_detail}"
    rng_type = f"{detail_sheet}!$F$2:$F${n_detail}"
    rng_ca = f"{detail_sheet}!$L$2:$L${n_detail}"
    rng_remise = f"{detail_sheet}!$N$2:$N${n_detail}"
    rng_exclu = f"{detail_sheet}!$S$2:$S${n_detail}"
    rng_remb = f"{detail_sheet}!$H$2:$H${n_detail}"

    base_crit = f'{rng_labo},"BIOGARAN",{rng_type},"Générique (répertoire)"'
    nr_crit = f',{rng_remb},"{NON_REMBOURSE}",{rng_exclu},"{EXCL_NON}"'
    garde_crit = f',{rng_remb},"<>{NON_REMBOURSE}",{rng_exclu},"{EXCL_NON}"'

    headers = [
        "Période",
        "CA répertoire Biogaran (€)",
        "dont non remboursés — hors assiette (€)",
        "dont exclu — entrée répertoire en cours d'année (€)",
        "Assiette retenue (€)",
        "Remise facturée sur assiette (€)",
        "Taux de remise pondéré sur assiette",
        "Plafond 40 % de l'assiette (€)",
        "Remontée théorique restant à percevoir (€)",
    ]
    header_row = 4
    for i, h in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=i, value=h)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    style_header_row(ws, header_row, len(headers))
    ws.row_dimensions[header_row].height = 46

    # Périodes réellement présentes sur des lignes répertoire Biogaran : inutile
    # d'afficher un mois sans achat Biogaran au répertoire.
    periodes = sorted(
        {r["periode"] for r in all_rows
         if r.get("genericqueur") == "BIOGARAN"
         and r.get("type_medicament") == "Générique (répertoire)"},
        key=periode_sort_key,
    )

    first_data_row = header_row + 1
    for i, periode in enumerate(periodes):
        row = first_data_row + i
        per_crit = f',{rng_periode},"{periode}"'
        ws.cell(row=row, column=1, value=periode)
        ws.cell(row=row, column=2,
                value=f'=SUMIFS({rng_ca},{base_crit}{per_crit})')
        ws.cell(row=row, column=3,
                value=f'=SUMIFS({rng_ca},{base_crit}{per_crit}{nr_crit})')
        ws.cell(row=row, column=4,
                value=f'=SUMIFS({rng_ca},{base_crit}{per_crit},{rng_exclu},"{EXCL_OUI}")')
        ws.cell(row=row, column=5, value=f"=B{row}-C{row}-D{row}")
        # Remise facturée sur les seules lignes conservées dans l'assiette.
        ws.cell(row=row, column=6,
                value=f'=SUMIFS({rng_remise},{base_crit}{per_crit}{garde_crit})')
        ws.cell(row=row, column=7, value=f"=IFERROR(F{row}/E{row},0)")
        ws.cell(row=row, column=8, value=f"=E{row}*{PLAFOND_REMISE_GENERIQUES}")
        ws.cell(row=row, column=9, value=f"=MAX(0,H{row}-F{row})")

    last_row = first_data_row + len(periodes) - 1
    total_row = last_row + 1
    ws.cell(row=total_row, column=1, value="TOTAL")
    for col in (2, 3, 4, 5, 6):
        letter = get_column_letter(col)
        ws.cell(row=total_row, column=col,
                value=f"=SUM({letter}{first_data_row}:{letter}{last_row})")
    ws.cell(row=total_row, column=7, value=f"=IFERROR(F{total_row}/E{total_row},0)")
    ws.cell(row=total_row, column=8, value=f"=E{total_row}*{PLAFOND_REMISE_GENERIQUES}")
    ws.cell(row=total_row, column=9, value=f"=MAX(0,H{total_row}-F{total_row})")

    for row in range(first_data_row, total_row + 1):
        is_total = (row == total_row)
        for col in (2, 3, 4, 5, 6, 8, 9):
            ws.cell(row=row, column=col).number_format = EUR_FMT
        ws.cell(row=row, column=7).number_format = PCT_FMT
        for col in range(1, len(headers) + 1):
            cell = ws.cell(row=row, column=col)
            cell.font = BOLD_FONT if is_total else NORMAL_FONT
            cell.border = THIN_BORDER
            if is_total:
                cell.fill = TOTAL_FILL

    # Rappel des références exclues, directement sous le tableau, pour que la
    # ligne "dont exclu" soit lisible sans ouvrir le code.
    row = total_row + 2
    ws.cell(row=row, column=1,
            value="Références Biogaran exclues de l'assiette "
                  f"({MOTIF_EXCLUSION_REMISE.lower()})").font = BOLD_FONT
    row += 1
    for cip13, libelle in sorted(EXCLUSIONS_BASE_REMISE.items(), key=lambda kv: kv[1]):
        ws.cell(row=row, column=1, value=cip13).font = NORMAL_FONT
        ws.cell(row=row, column=2, value=libelle).font = NORMAL_FONT
        row += 1

    # Génériques Biogaran non remboursés achetés (hors assiette)
    # Un CIP peut avoir plusieurs libellés selon le canal : regroupement par
    # CIP, avec le libellé le plus long (le plus lisible).
    nr, libelles = defaultdict(float), {}
    for r_ in all_rows:
        if (r_.get("genericqueur") == "BIOGARAN" and r_.get("type_medicament") == "Générique (répertoire)"
                and r_.get("remboursement") == NON_REMBOURSE and not r_.get("exclu_base_remise")):
            nr[r_["cip13"]] += r_["ca_ppht"]
            lib = r_.get("libelle") or ""
            if len(lib) > len(libelles.get(r_["cip13"], "")):
                libelles[r_["cip13"]] = lib
    row += 1
    ws.cell(row=row, column=1,
            value="Génériques Biogaran non remboursés achetés (hors assiette)").font = BOLD_FONT
    if not nr:
        row += 1
        ws.cell(row=row, column=1, value="Aucun sur la période.").font = NORMAL_FONT
    for cip13, ca in sorted(nr.items(), key=lambda kv: -kv[1]):
        libelle = libelles.get(cip13, "")
        row += 1
        ws.cell(row=row, column=1, value=cip13).font = NORMAL_FONT
        ws.cell(row=row, column=2, value=libelle).font = NORMAL_FONT
        c = ws.cell(row=row, column=3, value=round(ca, 2))
        c.font, c.number_format = NORMAL_FONT, EUR_FMT

    _teinter_colonne(ws, 3, first_data_row, last_row, GRIS_CLAIR, Font(name=FONT_NAME, size=10, color="7F7F7F"))
    _teinter_colonne(ws, 4, first_data_row, last_row, "FFF2CC",
                     Font(name=FONT_NAME, size=10, italic=True, color=EXCL_FONT_COLOR))
    _teinter_colonne(ws, 5, first_data_row, total_row, VERT_CLAIR,
                     Font(name=FONT_NAME, size=10, bold=True, color=ASSIETTE_FONT_COLOR))
    widths = {"A": 16, "B": 24, "C": 20, "D": 26, "E": 18, "F": 22, "G": 20, "H": 20, "I": 24}
    autosize(ws, widths)
    ws.freeze_panes = f"B{first_data_row}"
    return ws


def _bandeau_groupes(ws, row, groupes):
    """Ligne de bandeaux colorés au-dessus des en-têtes : groupes =
    [(col_debut, col_fin, libellé, couleur_fond)]."""
    for c1, c2, libelle, couleur in groupes:
        if c2 > c1:
            ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=row, column=c)
            cell.fill = PatternFill("solid", start_color=couleur, end_color=couleur)
            cell.border = THIN_BORDER
        cell = ws.cell(row=row, column=c1, value=libelle)
        cell.font = Font(name=FONT_NAME, bold=True, size=10, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center")


def _teinter_colonne(ws, col, r1, r2, couleur, police=None):
    for r in range(r1, r2 + 1):
        cell = ws.cell(row=r, column=col)
        cell.fill = PatternFill("solid", start_color=couleur, end_color=couleur)
        if police is not None:
            cell.font = police


GRIS_HORS_ASSIETTE, GRIS_CLAIR = "7F7F7F", "F2F2F2"
VERT_ASSIETTE, VERT_CLAIR = "1F6F43", "E2EFDA"
BLEU_REPERTOIRE, BLEU_CLAIR = "2E5395", "DDEBF7"
ORANGE_EXCL = "9C5700"


def build_sheet_assiette_eg(wb, all_rows, n_detail):
    """Assiette de remise EG LABO, mois par mois, tous canaux (décision
    pharmacien du 23/11/2026) : génériques du RÉPERTOIRE remboursables moins
    les exclusions (calcium D3 et nicotine remboursables). Hybrides, autres
    produits hors répertoire (biosimilaires...) et non remboursés sont montrés
    à part, hors assiette. Formules sur 'Détail lignes'."""
    periodes = sorted({r["periode"] for r in all_rows if r.get("genericqueur") == GENERIQUEUR_EG},
                      key=periode_sort_key)
    if not periodes:
        return
    ws = wb.create_sheet("Assiette remise EG")
    ws["A1"] = "Assiette de remise EG LABO — détail mensuel, tous canaux"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = ("Assiette = génériques EG du répertoire, remboursables, moins le calcium vitamine D3 et "
                "la nicotine remboursables. Hors assiette : non remboursés, hybrides, autres produits "
                "hors répertoire (dont biosimilaires). Lignes et motifs : colonnes U/V de 'Détail lignes'.")
    ws["A2"].font = SUBTITLE_FONT
    D = "'Détail lignes'"
    rg = lambda c: f"{D}!${c}$2:${c}${n_detail}"
    PER, LAB, TYP, REM, CA, RMS, EXC, CAN = (rg(c) for c in "ADFHLNUR")
    NR = NON_REMBOURSE
    REP = "Générique (répertoire)"
    base = f'{LAB},"{GENERIQUEUR_EG}"'
    headers = ["Période", "CA EG total (€)",
               "Non remboursés (€)", "Hybrides remb. (€)", "Autres remb. hors répertoire, dont biosimilaires (€)",
               "Génériques répertoire remboursables (€)", "dont exclusions : calcium D3 / nicotine (€)",
               "ASSIETTE RETENUE (€)", "Remise facturée sur assiette (€)", "Taux de remise pondéré"]
    gr, hr = 4, 5
    _bandeau_groupes(ws, gr, [(1, 2, "", NAVY), (3, 5, "Hors assiette", GRIS_HORS_ASSIETTE),
                              (6, 7, "Répertoire", BLEU_REPERTOIRE), (8, 10, "Assiette de remise EG", VERT_ASSIETTE)])
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=hr, column=i, value=h)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    style_header_row(ws, hr, len(headers))
    ws.row_dimensions[hr].height = 58
    first = hr + 1
    for i, per in enumerate(periodes):
        row = first + i
        pc = f'{PER},"{per}"'
        rep_remb = f'{base},{pc},{TYP},"{REP}",{REM},"<>{NR}"'
        ws.cell(row=row, column=1, value=per)
        ws.cell(row=row, column=2, value=f"=SUMIFS({CA},{base},{pc})")
        ws.cell(row=row, column=3, value=f'=SUMIFS({CA},{base},{pc},{REM},"{NR}")')
        ws.cell(row=row, column=4, value=f'=SUMIFS({CA},{base},{pc},{TYP},"Hybride",{REM},"<>{NR}")')
        ws.cell(row=row, column=5, value=f"=B{row}-C{row}-D{row}-F{row}")
        ws.cell(row=row, column=6, value=f"=SUMIFS({CA},{rep_remb})")
        ws.cell(row=row, column=7, value=f'=SUMIFS({CA},{base},{pc},{TYP},"{REP}",{EXC},"{EXCL_OUI}")')
        ws.cell(row=row, column=8, value=f"=F{row}-G{row}")
        ws.cell(row=row, column=9, value=f'=SUMIFS({RMS},{rep_remb},{EXC},"{EXCL_NON}")')
        ws.cell(row=row, column=10, value=f"=IFERROR(I{row}/H{row},0)")
    last = first + len(periodes) - 1
    tot = last + 1
    ws.cell(row=tot, column=1, value="TOTAL")
    for col in range(2, 10):
        L = get_column_letter(col)
        ws.cell(row=tot, column=col, value=f"=SUM({L}{first}:{L}{last})")
    ws.cell(row=tot, column=10, value=f"=IFERROR(I{tot}/H{tot},0)")
    for row in range(first, tot + 1):
        for col in range(1, len(headers) + 1):
            c = ws.cell(row=row, column=col)
            c.font = BOLD_FONT if row == tot else NORMAL_FONT
            c.border = THIN_BORDER
            if row == tot:
                c.fill = TOTAL_FILL
            if 2 <= col <= 9:
                c.number_format = EUR_FMT
        ws.cell(row=row, column=10).number_format = PCT_FMT
    for col in (3, 4, 5):
        _teinter_colonne(ws, col, first, last, GRIS_CLAIR, Font(name=FONT_NAME, size=10, color="7F7F7F"))
    _teinter_colonne(ws, 6, first, last, BLEU_CLAIR)
    _teinter_colonne(ws, 7, first, last, "FFF2CC", Font(name=FONT_NAME, size=10, italic=True, color=ORANGE_EXCL))
    for col in (8, 9, 10):
        _teinter_colonne(ws, col, first, tot, VERT_CLAIR,
                         Font(name=FONT_NAME, size=10, bold=True, color=VERT_ASSIETTE))
    ws.conditional_formatting.add(f"H{first}:H{last}",
                                  DataBarRule(start_type="num", start_value=0, end_type="max",
                                              color="63BE7B", showValue=True))

    # Assiette par canal
    canaux = sorted({r["canal"] for r in all_rows if r.get("genericqueur") == GENERIQUEUR_EG})
    row = tot + 2
    ws.cell(row=row, column=1, value="Assiette retenue par canal").font = BOLD_FONT
    row += 1
    for i, h in enumerate(["Canal", "Assiette retenue (€)", "Remise facturée (€)", "Taux pondéré",
                           "Part de l'assiette"], start=1):
        ws.cell(row=row, column=i, value=h)
    style_header_row(ws, row, 5)
    premier_canal = row + 1
    for canal in canaux:
        row += 1
        cc = f'{base},{CAN},"{canal}",{TYP},"{REP}",{REM},"<>{NR}",{EXC},"{EXCL_NON}"'
        ws.cell(row=row, column=1, value=canal)
        ws.cell(row=row, column=2, value=f"=SUMIFS({CA},{cc})")
        ws.cell(row=row, column=3, value=f"=SUMIFS({RMS},{cc})")
        ws.cell(row=row, column=4, value=f"=IFERROR(C{row}/B{row},0)")
        ws.cell(row=row, column=5, value=f"=IFERROR(B{row}/$H${tot},0)")
        for col in range(1, 6):
            ws.cell(row=row, column=col).font = NORMAL_FONT
            ws.cell(row=row, column=col).border = THIN_BORDER
        ws.cell(row=row, column=2).number_format = EUR_FMT
        ws.cell(row=row, column=3).number_format = EUR_FMT
        ws.cell(row=row, column=4).number_format = PCT_FMT
        ws.cell(row=row, column=5).number_format = PCT_FMT
    if canaux:
        ws.conditional_formatting.add(f"E{premier_canal}:E{row}",
                                      DataBarRule(start_type="num", start_value=0, end_type="num",
                                                  end_value=1, color="5B9BD5", showValue=True))

    # Références exclues rencontrées
    exclues = {}
    for r in all_rows:
        if r.get("motif_exclusion_eg"):
            exclues.setdefault((r["motif_exclusion_eg"], r["cip13"]), r.get("libelle", ""))
    row += 2
    ws.cell(row=row, column=1, value="Références EG exclues de l'assiette (achetées sur la période)").font = Font(
        name=FONT_NAME, bold=True, size=10, color=ORANGE_EXCL)
    if not exclues:
        row += 1
        ws.cell(row=row, column=1, value="Aucune sur la période.").font = NORMAL_FONT
    for (motif, cip), lib in sorted(exclues.items()):
        row += 1
        ws.cell(row=row, column=1, value=cip).font = NORMAL_FONT
        ws.cell(row=row, column=2, value=lib).font = NORMAL_FONT
        ws.cell(row=row, column=5, value=motif).font = NORMAL_FONT
    autosize(ws, {"A": 22, "B": 16, "C": 15, "D": 15, "E": 20, "F": 18, "G": 18, "H": 18, "I": 18, "J": 14})
    ws.freeze_panes = f"B{first}"


def build_sheet_rattrapage_teva(wb, all_rows, n_detail):
    """Rattrapage de remise TEVA par mois, canal (Direct / Grossistes) et
    palier de remise facturée : CA brut, remise facturée, taux cible et
    compensation attendue = CA x cible - remise facturée. Un sous-total par
    mois, puis le total général."""
    eligibles = [r for r in all_rows if palier_teva(r)]
    if not eligibles:
        return
    ws = wb.create_sheet("Rattrapage Teva")
    ws["A1"] = "Rattrapage de remise TEVA — compensation attendue par mois"
    ws["A1"].font = TITLE_FONT
    cibles = ", ".join(f"{p:g} % → {c * 100:g} %".replace(".", ",") for p, c in TEVA_TAUX_CIBLE.items())
    ws["A2"] = ("Génériques TEVA du répertoire, remboursables, tous canaux. Taux cible selon la remise "
                f"facturée : {cibles}. Compensation attendue = CA brut × taux cible − remise facturée. "
                "« Direct » = factures Teva ; « Grossistes » = achats via grossiste (OCP, Alliance). "
                "Les avoirs Teva reçus ne sont pas intégrés : à rapprocher manuellement.")
    ws["A2"].font = SUBTITLE_FONT
    D = "'Détail lignes'"
    rg = lambda c: f"{D}!${c}$2:${c}${n_detail}"
    PER, CA, RMS, CAN, PAL = rg("A"), rg("L"), rg("N"), rg("R"), rg("W")
    mois = sorted({r["periode"] for r in eligibles}, key=periode_sort_key)
    paliers = [f"{p:g} %".replace(".", ",") for p in TEVA_TAUX_CIBLE] + ["autre taux"]
    groupes = (("Direct", f'{CAN},"Teva Direct"', True),
               ("Grossistes", f'{CAN},"<>Teva Direct"', False))
    headers = ["Mois", "Canal", "Remise facturée (palier)", "CA brut (€)", "Remise facturée (€)",
               "Taux cible", "Remise cible (€)", "Compensation attendue (€)"]
    hr = 4
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=hr, column=i, value=h)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    style_header_row(ws, hr, len(headers))
    ws.row_dimensions[hr].height = 40
    row = hr
    sous_totaux = []
    for m in mois:
        debut = row + 1
        for groupe, crit, est_direct in groupes:
            for pal in paliers:
                n = sum(1 for r in eligibles if r["periode"] == m and palier_teva(r) == pal
                        and (r["canal"] == "Teva Direct") == est_direct)
                if not n:
                    continue
                row += 1
                base = f'{PER},"{m}",{crit},{PAL},"{pal}"'
                ws.cell(row=row, column=1, value=m)
                ws.cell(row=row, column=2, value=groupe)
                ws.cell(row=row, column=3, value=pal)
                ws.cell(row=row, column=4, value=f"=SUMIFS({CA},{base})")
                ws.cell(row=row, column=5, value=f"=SUMIFS({RMS},{base})")
                cible = next((c for p, c in TEVA_TAUX_CIBLE.items()
                              if f"{p:g} %".replace(".", ",") == pal), None)
                if cible is not None:
                    ws.cell(row=row, column=6, value=cible)
                    ws.cell(row=row, column=7, value=f"=D{row}*F{row}")
                    ws.cell(row=row, column=8, value=f"=MAX(0,G{row}-E{row})")
                else:
                    ws.cell(row=row, column=6, value="—")
                    ws.cell(row=row, column=8, value=0)
                for col in range(1, len(headers) + 1):
                    c = ws.cell(row=row, column=col)
                    c.font = NORMAL_FONT
                    c.border = THIN_BORDER
                for col in (4, 5, 7, 8):
                    ws.cell(row=row, column=col).number_format = EUR_FMT
                ws.cell(row=row, column=6).number_format = PCT_FMT
        fin = row
        row += 1
        sous_totaux.append(row)
        ws.cell(row=row, column=1, value=f"Total {m}")
        for col in (4, 5, 7, 8):
            L = get_column_letter(col)
            ws.cell(row=row, column=col, value=f"=SUM({L}{debut}:{L}{fin})")
        for col in range(1, len(headers) + 1):
            c = ws.cell(row=row, column=col)
            c.font, c.fill, c.border = BOLD_FONT, SUBTOTAL_FILL, THIN_BORDER
            if col in (4, 5, 7, 8):
                c.number_format = EUR_FMT
    tot = row + 1
    ws.cell(row=tot, column=1, value="TOTAL")
    for col in (4, 5, 7, 8):
        L = get_column_letter(col)
        ws.cell(row=tot, column=col, value="=" + "+".join(f"{L}{r}" for r in sous_totaux))
    for col in range(1, len(headers) + 1):
        c = ws.cell(row=tot, column=col)
        c.font, c.fill, c.border = BOLD_FONT, TOTAL_FILL, THIN_BORDER
        if col in (4, 5, 7, 8):
            c.number_format = EUR_FMT

    # Récapitulatif mensuel : une ligne par mois, Direct / Grossistes côte à côte.
    row = tot + 2
    ws.cell(row=row, column=1, value="Récapitulatif mensuel — compensation attendue (€)").font = BOLD_FONT
    row += 1
    hdr2 = ["Mois", "Direct", "Grossistes", "Total"]
    for i, h in enumerate(hdr2, start=1):
        ws.cell(row=row, column=i, value=h)
    style_header_row(ws, row, len(hdr2))
    premier = row + 1
    for m in mois:
        row += 1
        ws.cell(row=row, column=1, value=m)
        for j, (groupe, _, _) in enumerate(groupes):
            ws.cell(row=row, column=2 + j,
                    value=f'=SUMIFS($H${hr + 1}:$H${tot - 1},$A${hr + 1}:$A${tot - 1},$A{row},'
                          f'$B${hr + 1}:$B${tot - 1},"{groupe}")')
        ws.cell(row=row, column=4, value=f"=B{row}+C{row}")
        for col in range(1, 5):
            c = ws.cell(row=row, column=col)
            c.font, c.border = NORMAL_FONT, THIN_BORDER
            if col > 1:
                c.number_format = EUR_FMT
    row += 1
    ws.cell(row=row, column=1, value="TOTAL")
    for col in (2, 3, 4):
        L = get_column_letter(col)
        ws.cell(row=row, column=col, value=f"=SUM({L}{premier}:{L}{row - 1})")
    for col in range(1, 5):
        c = ws.cell(row=row, column=col)
        c.font, c.fill, c.border = BOLD_FONT, TOTAL_FILL, THIN_BORDER
        if col > 1:
            c.number_format = EUR_FMT
    autosize(ws, {"A": 14, "B": 13, "C": 16, "D": 15, "E": 17, "F": 11, "G": 15, "H": 19})
    ws.freeze_panes = f"A{hr + 1}"


def build_sheet_fuite(wb, all_rows, catalog_biogaran):
    ws = wb.create_sheet("Fuite Biogaran")
    ws["A1"] = "Analyse de fuite — génériques disponibles chez Biogaran achetés ailleurs"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = ("« Disponible chez Biogaran » = constaté par un achat réel sous l'offre "
                "BIOGARAN dans les périodes analysées (voir onglet Méthodologie).")
    ws["A2"].font = SUBTITLE_FONT

    fuite_rows = compute_fuite(all_rows, catalog_biogaran)
    fuite_rows.sort(key=lambda r: -r["ca_ppht"])

    headers = ["Période", "CIP13", "Libellé produit", "Acheté chez", "Groupe générique (BDPM)",
               "Qté fact", "CA PPHT (€)", "Remise HT (€)"]
    start_row = 4
    for i, h in enumerate(headers, start=1):
        ws.cell(row=start_row, column=i, value=h)
    style_header_row(ws, start_row, len(headers))

    row = start_row + 1
    for r in fuite_rows:
        ws.cell(row=row, column=1, value=r["periode"])
        ws.cell(row=row, column=2, value=r["cip13"])
        ws.cell(row=row, column=3, value=r["libelle"])
        ws.cell(row=row, column=4, value=r["genericqueur"])
        ws.cell(row=row, column=5, value=r["groupe_libelle"] or "")
        ws.cell(row=row, column=6, value=r["qte_fact"])
        ws.cell(row=row, column=7, value=r["ca_ppht"])
        ws.cell(row=row, column=7).number_format = EUR_FMT
        ws.cell(row=row, column=8, value=r["remise_ht"])
        ws.cell(row=row, column=8).number_format = EUR_FMT
        for c in range(1, len(headers) + 1):
            ws.cell(row=row, column=c).font = NORMAL_FONT
            ws.cell(row=row, column=c).fill = PatternFill("solid", start_color=RED_LIGHT, end_color=RED_LIGHT)
        row += 1

    last_row = row - 1
    n_fuite = max(0, last_row - start_row)
    if n_fuite > 0:
        tab = Table(displayName="FuiteBiogaran", ref=f"A{start_row}:{get_column_letter(len(headers))}{last_row}")
        tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium11", showRowStripes=True)
        ws.add_table(tab)

        total_row = last_row + 2
        ws.cell(row=total_row, column=3, value="TOTAL FUITE").font = BOLD_FONT
        ws.cell(row=total_row, column=6, value=f"=SUM(F{start_row+1}:F{last_row})").font = BOLD_FONT
        ws.cell(row=total_row, column=7, value=f"=SUM(G{start_row+1}:G{last_row})").font = BOLD_FONT
        ws.cell(row=total_row, column=7).number_format = EUR_FMT
        ws.cell(row=total_row, column=8, value=f"=SUM(H{start_row+1}:H{last_row})").font = BOLD_FONT
        ws.cell(row=total_row, column=8).number_format = EUR_FMT

        # --- Sous-totaux par laboratoire (nouveau), affichés sur la même page,
        # à droite du tableau principal pour rester visibles sans scroller ---
        labos = sorted({r["genericqueur"] for r in fuite_rows})
        sub_col = len(headers) + 2  # 2 colonnes de marge après le tableau principal
        ws.cell(row=start_row, column=sub_col, value="Laboratoire")
        ws.cell(row=start_row, column=sub_col + 1, value="CA brut (€)")
        ws.cell(row=start_row, column=sub_col + 2, value="CA remisé (€)")
        style_header_row(ws, start_row, 3, col_start=sub_col)

        rng_acheteur = f"$D${start_row+1}:$D${last_row}"
        rng_ca_brut = f"$G${start_row+1}:$G${last_row}"
        rng_remise = f"$H${start_row+1}:$H${last_row}"
        sub_row = start_row + 1
        for labo in labos:
            labo_ref = f"{get_column_letter(sub_col)}{sub_row}"
            ws.cell(row=sub_row, column=sub_col, value=labo)
            ws.cell(row=sub_row, column=sub_col + 1,
                    value=f'=SUMIF({rng_acheteur},{labo_ref},{rng_ca_brut})')
            ws.cell(row=sub_row, column=sub_col + 2,
                    value=f'=SUMIF({rng_acheteur},{labo_ref},{rng_ca_brut})-SUMIF({rng_acheteur},{labo_ref},{rng_remise})')
            ws.cell(row=sub_row, column=sub_col + 1).number_format = EUR_FMT
            ws.cell(row=sub_row, column=sub_col + 2).number_format = EUR_FMT
            for c in (sub_col, sub_col + 1, sub_col + 2):
                ws.cell(row=sub_row, column=c).font = NORMAL_FONT
            sub_row += 1
        sub_total_row = sub_row
        ws.cell(row=sub_total_row, column=sub_col, value="TOTAL").font = BOLD_FONT
        for c in (sub_col + 1, sub_col + 2):
            letter = get_column_letter(c)
            ws.cell(row=sub_total_row, column=c,
                    value=f"=SUM({letter}{start_row+1}:{letter}{sub_row-1})").font = BOLD_FONT
            ws.cell(row=sub_total_row, column=c).number_format = EUR_FMT

        autosize(ws, {get_column_letter(sub_col): 20, get_column_letter(sub_col+1): 13, get_column_letter(sub_col+2): 13})
    else:
        ws.cell(row=start_row + 1, column=1, value="Aucune fuite détectée sur la période analysée.")

    widths = {"A": 10, "B": 15, "C": 34, "D": 18, "E": 40, "F": 9, "G": 12, "H": 12}
    autosize(ws, widths)
    ws.freeze_panes = f"A{start_row+1}"
    return ws, n_fuite


def build_sheet_resume(wb, all_rows, n_fuite):
    ws = wb.create_sheet("Résumé", 0)
    ws["A1"] = "Analyse Factures Pharmacie — Récapitulatif"
    ws["A1"].font = TITLE_FONT
    periodes = sorted({r["periode"] for r in all_rows}, key=periode_sort_key)
    ws["A2"] = f"Période(s) analysée(s) : {', '.join(periodes)}"
    ws["A2"].font = SUBTITLE_FONT

    total_ca = sum(r["ca_ppht"] for r in all_rows)
    total_remise = sum(r["remise_ht"] for r in all_rows)
    total_lignes = len(all_rows)
    total_hybrides = sum(1 for r in all_rows if r["type_medicament"] == "Hybride")

    kpis = [
        ("Nombre de lignes produit analysées", total_lignes),
        ("CA PPHT total (€)", total_ca),
        ("Remise HT totale (€)", total_remise),
        ("Nombre de lignes hybrides identifiées", total_hybrides),
        ("Nombre de lignes en fuite Biogaran", n_fuite),
    ]
    row = 4
    for label, val in kpis:
        ws.cell(row=row, column=1, value=label).font = BOLD_FONT
        c = ws.cell(row=row, column=2, value=val)
        if "€" in label:
            c.number_format = EUR_FMT
        c.font = NORMAL_FONT
        row += 1

    row += 1
    ws.cell(row=row, column=1, value="Voir les onglets :").font = BOLD_FONT
    row += 1
    for txt in [
        "→ 'Détail lignes' : chaque ligne produit enrichie (type, remboursement, hybride, fabricant)",
        "→ 'CA par génériqueur' : synthèse CA/remise par génériqueur, toutes périodes confondues",
        "→ 'CA type x laboratoire' : détail mensuel + total annuel par type de médicament et labo",
        "→ 'Assiette remise Biogaran' : assiette de la remontée de remise, hors références "
        "entrées au répertoire en cours d'année",
        "→ 'Fuite Biogaran' : achats faits ailleurs alors que Biogaran couvre le même générique, "
        "avec sous-totaux par laboratoire",
        "→ 'Méthodologie' : règles et limites de l'analyse (à lire avant interprétation)",
    ]:
        ws.cell(row=row, column=1, value=txt).font = NORMAL_FONT
        row += 1

    autosize(ws, {"A": 60, "B": 18})
    return ws


def build_sheet_methodologie(wb):
    ws = wb.create_sheet("Méthodologie")
    ws["A1"] = "Méthodologie & limites"
    ws["A1"].font = TITLE_FONT

    paragraphs = [
        "",
        "SOURCE DES DONNÉES",
        "- Lignes produit extraites des BO-OFFREM OCP (PDF) via parser_bo_offrem.py, "
        "validé au centime sur plusieurs mois (0 anomalie).",
        "- Enrichissement via les fichiers officiels ANSM (BDPM) : CIS_bdpm.txt, "
        "CIS_CIP_bdpm.txt, CIS_GENER_bdpm.txt, ainsi que le registre ANSM des groupes "
        "hybrides (fic02grp.txt, fic03spe.txt).",
        "",
        "GÉNÉRIQUEUR (fournisseur commercial)",
        "- Déterminé par le nom de l'offre BO-OFFREM (ex : 'BIOGARAN Génériques RSF' "
        "-> BIOGARAN), PAS par le titulaire d'AMM officiel.",
        "- Raison : un même produit peut être commercialisé sous une marque (ex. Biogaran) "
        "alors que le titulaire légal de l'AMM est un autre laboratoire (co-exploitation). "
        "Exemple vérifié sur ce jeu de données : MACROGOL 4000 BIOG a pour titulaire BDPM "
        "'MAYOLY PHARMA FRANCE', pas Biogaran — alors qu'il est bien acheté et facturé "
        "sous marque Biogaran.",
        "",
        "TYPE DE MÉDICAMENT",
        "- 'Générique (répertoire)' / 'Princeps' / 'Hors répertoire' : déterminé via le "
        "fichier CIS_GENER_bdpm.txt (groupes génériques officiels ANSM).",
        "- 'Hybride' : déterminé via le registre ANSM des groupes hybrides. Un hybride "
        "est traité comme une précision de 'Hors répertoire' (les hybrides ne sont pas "
        "au répertoire des génériques) — il ressort comme catégorie 'Hybride' distincte "
        "dans ce rapport plutôt que noyé dans 'Hors répertoire'.",
        "- Remboursement : taux issu de CIS_CIP_bdpm.txt (colonne officielle). "
        "Si la BDPM ne donne aucun taux pour un générique du répertoire facturé à 2,1 % de TVA, "
        "le taux commun du groupe générique est repris, avec la mention « déduit du groupe "
        "générique » (cas constaté : CLOPIDOGREL EG 75 mg B/30). "
        "'Non remboursé (ou non renseigné)' regroupe les deux cas faute de pouvoir les "
        "distinguer de façon fiable avec ces seuls fichiers.",
        "- Remboursement restreint : une présentation dont la BDPM réserve la prise en charge "
        "à « certains assurés sociaux de Guyane » (atovaquone/proguanil, Malarone, Lariam, "
        "Doxypalu) est traitée comme non remboursée, ainsi que tout son groupe générique "
        "(la mention manque sur ATOVAQUONE/PROGUANIL BIOGARAN). Elle sort donc de l'assiette "
        "EG et du rattrapage Teva (bdpm.py : REMBOURSEMENT_RESTREINT_MOTIFS).",
        "",
        "FACTURES DIRECTES DES LABORATOIRES (hors Biogaran)",
        "- EG LABO : factures émises par CSP / Movianto pour le compte d'EG (canal « EG Direct »), "
        "contrôlées au centime sur le total net HT de chaque facture. Type de médicament "
        "(répertoire, hors répertoire, hybride, princeps) et remboursement via la BDPM, comme "
        "pour les autres canaux.",
        "- SANDOZ : factures Sandoz (canal « Sandoz Direct »), contrôlées au centime. Sandoz "
        "n'imprime pas le PFHT (« NaN ») : CA PPHT = montant net facturé, remise non connue. "
        "Les avoirs Sandoz (conditions commerciales) ne sont pas pris en compte.",
        "- TEVA : factures Teva Santé (canal « Teva Direct »), deux mises en page (avant / depuis "
        "septembre 2026), contrôlées au centime.",
        "- Avoirs EG (« remise additionnelle »), Sandoz et Teva (ristournes) : ignorés pour l'instant.",
        "",
        "ASSIETTE DE REMISE EG",
        "- Génériques EG du répertoire, remboursables, tous canaux, moins le calcium vitamine D3 "
        "et la nicotine remboursables (règle par mots-clés : EXCLUSIONS_ASSIETTE_EG). Hybrides, "
        "autres produits hors répertoire (dont biosimilaires) et non remboursés : hors assiette, "
        "montrés à part. Onglet 'Assiette remise EG' et ligne « Assiette remise EG » de l'onglet "
        "'CA type x laboratoire' (même montant).",
        "",
        "RATTRAPAGE TEVA",
        "- Génériques TEVA du répertoire remboursables, tous canaux. Remise facturée 10/20/30 % → "
        "cible 39 % ; 2,5 % → cible 12,5 % (TEVA_TAUX_CIBLE). Compensation attendue = CA brut × "
        "cible − remise facturée, par mois, Direct / Grossistes. Onglet 'Rattrapage Teva'.",
        "",
        "BIOSIMILAIRES",
        "- Dans les onglets issus des factures, les biosimilaires ne sont pas distingués : "
        "ils tombent dans 'Hors répertoire'.",
        "- Onglet 'Biosimilaires' : achats directs de biosimilaires (Sandoz...) identifiés par "
        "leur marque dans le relevé OCP, ajoutés au relevé OCP (colonne Source).",
        "- Relevé OCP (si le relevé OCP « Achats des produits "
        "BIOSIMILAIRES » est fourni) : CA par molécule, laboratoire et trimestre, "
        "biosimilaires et bioréférents, tous achats OCP avec ou sans offre. Seul le relevé "
        "le plus récent de chaque année est retenu (cumul annuel, périmètre de molécules "
        "élargi rétroactivement par OCP). Contrôlé à chaque lecture contre les totaux "
        "imprimés du relevé. Non additionné aux autres onglets.",
        "- Relevés mensuels OCP (« BIOSM ») acceptés aussi : colonnes au mois. Si relevés "
        "trimestriels et mensuels sont fournis pour une même année, un trimestre est pris au mois "
        "quand ses 3 relevés mensuels sont présents, sinon dans le relevé trimestriel ; les mois "
        "postérieurs au relevé trimestriel sont pris dans les mensuels. Contrôles du mensuel : "
        "qté x prix net = CA net, section molécule = section laboratoire.",
        "- Prix brut / prix remisé : le relevé OCP donne le CA net (PPHT − remise) ; la remise "
        "de chaque produit est retrouvée par CIP13 et trimestre dans les récaps d'offres OCP "
        "(contrôle : total = remise imprimée sur le relevé, écart signalé sinon). CA brut = CA "
        "net + remise. Achats directs : PFHT facturé (prix fabricant, sans marge grossiste, donc "
        "environ 7 % sous le PPHT d'une même boîte achetée chez OCP). Achats Alliance : PPHT et "
        "remise des factures Alliance.",
        "- Achats hors OCP (Alliance, factures directes) : repris des factures, produit reconnu "
        "par son CIP ou sa marque dans le relevé OCP, sinon par la liste des marques de l'outil "
        "(MARQUES_BIOSIM), complétée automatiquement par la liste ANSM des médicaments biosimilaires "
        "(téléchargée chaque nuit) pour les groupes substituables ; laboratoire = titulaire de l'AMM "
        "dans ce dernier cas. Les lignes OCP ne viennent que du relevé (pas de double compte).",
        "- Taux de substitution, part de marché et fuite : comptés UNIQUEMENT sur les périodes "
        "où la substitution par le pharmacien était autorisée. Une période (mois si relevés "
        "mensuels, trimestre sinon) compte si elle commence à la date d'effet ou après (lendemain "
        "de la publication de l'arrêté au JO). Dates en 2026 : ustékinumab 15/04/2026, dénosumab "
        "23/09/2026 ; les autres molécules l'étaient avant 2026. Table SUBSTITUTION_BIOSIM à "
        "compléter à chaque nouvel arrêté : une molécule absente est signalée à l'analyse et "
        "exclue des taux.",
        f"- Part de marché {LABO_PARTENAIRE_BIOSIM.capitalize()} (partenariat biosimilaires) = CA brut "
        f"{LABO_PARTENAIRE_BIOSIM.capitalize()} / CA brut de la molécule, biosimilaires et bioréférent, "
        "tous canaux. Les remises versées hors facture (avoirs) ne sont pas prises en compte.",
        "",
        "CALCUL DU CA REMISÉ (hypothèse à confirmer)",
        "- CA remisé = CA PPHT − Remise HT. C'est l'hypothèse de calcul retenue pour "
        "l'onglet 'CA type x laboratoire' en l'absence de précision contraire — à "
        "confirmer auprès du pharmacien si un calcul différent (ex. sur la base du "
        "CA PGHT) est attendu.",
        "- Taux de remise pondéré = Remise HT / CA PPHT (donc pondéré par le volume "
        "d'achat, pas une moyenne simple des taux ligne à ligne).",
        "",
        "ASSIETTE DE LA REMONTÉE DE REMISE (RDP) BIOGARAN",
        "- La remise cumulée sur les génériques remboursables est plafonnée à 40 % "
        "(art. L138-9 CSS) : remise facturée + remontée (RDP) ≤ 40 %. L'onglet "
        "'Assiette remise Biogaran' calcule, mois par mois, l'assiette retenue et la "
        "remontée théorique restant à percevoir à ce plafond.",
        "- Les génériques Biogaran NON REMBOURSÉS (ex. cystine B6, minoxidil, vardénafil) "
        "sont hors assiette (décision pharmacien du 23/11/2026), comme pour EG ; ils sont "
        "listés sous le tableau.",
        "- EXCLUSION : les molécules Biogaran entrées au répertoire des génériques EN "
        "COURS D'ANNÉE sont déduites de cette assiette, sur toute l'année. Motif : les "
        "fichiers BDPM sont toujours à jour, donc ces références ressortent 'Générique "
        "(répertoire)' sur l'ensemble des périodes analysées, y compris sur les mois où "
        "elles n'y étaient pas encore — les inclure gonflerait artificiellement "
        "l'assiette.",
        "- Les lignes concernées restent présentes partout ailleurs dans le rapport : le "
        "CA total, la vue 'CA type x laboratoire' et l'analyse de fuite sont inchangés. "
        "Seule l'assiette remise les déduit. Le marquage est tracé ligne à ligne dans "
        "'Détail lignes' (colonnes 'Exclu base remise' et 'Motif exclusion base remise'), "
        "et la liste des références est rappelée sous le tableau de l'onglet "
        "'Assiette remise Biogaran'.",
        "- La remontée théorique affichée est un CALCUL au plafond, pas un montant dû "
        "constaté : elle doit être rapprochée des avoirs RDP réellement reçus de "
        "Biogaran.",
        "- Pour ajouter ou retirer une référence de l'exclusion, modifier le "
        "dictionnaire EXCLUSIONS_BASE_REMISE (scripts/analyse_consolidee.py) : tous les "
        "onglets et formules suivent automatiquement.",
        "",
        "ANALYSE DE FUITE BIOGARAN",
        "- Principe : un groupe générique (molécule + dosage + forme, code officiel "
        "ANSM) est considéré 'disponible chez Biogaran' s'il a été RÉELLEMENT ACHETÉ "
        "sous l'offre BIOGARAN au moins une fois dans les périodes fournies à ce rapport.",
        "- Ce choix (achat réel plutôt que titulaire BDPM) est déterminant : le titulaire "
        "sous-estime fortement le catalogue Biogaran réel à cause des cas de "
        "co-exploitation (cf. exemple Macrogol ci-dessus).",
        "- Limite : si un mois donné n'a pas été inclus dans l'analyse, un générique "
        "acheté chez Biogaran uniquement ce mois-là n'apparaîtra pas dans le catalogue "
        "de référence. Plus vous fournissez de mois d'historique, plus la détection de "
        "fuite est complète et fiable.",
        "- Sont exclues de l'analyse : les lignes dont l'offre n'est pas un génériqueur "
        "(dispositifs médicaux, nutrition, parapharmacie — ex. Coloplast, Sigvaris, "
        "Nestlé, Convatec) et les produits hors répertoire générique (pas de groupe "
        "générique officiel, donc pas de base de comparaison).",
        "- Les sous-totaux par laboratoire de l'onglet 'Fuite Biogaran' (CA brut / CA "
        "remisé) permettent de voir en un coup d'œil chez qui la fuite se concentre.",
        "",
        "SIMULATION DE REMISE ET LISTE D'EXCLUSION (onglet 'Simulation remise')",
        "- Pour un génériqueur au choix : assiette (génériques du répertoire, remboursables, tous canaux, "
        "hors références déjà exclues des assiettes Biogaran et EG), remise promise au taux saisi, comparaison "
        "avec un montant annoncé par le laboratoire.",
        f"- Liste d'exclusion : jusqu'à {NB_LIGNES_EXCLUSION} références, saisies ou collées d'un bloc : une "
        "molécule (tous dosages ou un seul dosage, d'après le groupe générique BDPM, colonnes Y et AA de "
        "'Détail lignes') ou un CIP13. Pour chaque référence : CA brut, remise facturée et taux facturé, taux "
        "convenu (remise totale sur ces lignes, facture comprise : 0 %, 2,5 %, taux de remontée réduit ; vide = "
        "remise facturée seule), remise attendue, complément à percevoir et impact par rapport à la remise "
        "promise.",
        "- Le CA brut de la liste est aussi donné mois par mois, et chaque ligne de facture couverte par la "
        "liste est marquée « Oui » dans la colonne AC de 'Détail lignes' (filtrable).",
        "",
        "HYBRIDES (onglet 'Hybrides')",
        "- Hybrides = spécialités du registre ANSM des groupes hybrides avec le rôle H ; la référence (rôle R) "
        "est le princeps du groupe. Le groupe est rappelé ligne à ligne en colonne AB de 'Détail lignes'.",
        "- Pour chaque groupe hybride acheté : CA du génériqueur choisi et des autres labos, remise facturée, "
        "CA de la référence. Chaque groupe peut être retenu ou non dans la liste remontée par le génériqueur, "
        "au taux général ou à un taux propre (taux total, facture comprise) : remise attendue, complément à "
        "percevoir et remise si tous les hybrides du groupe étaient achetés chez ce génériqueur (sous réserve "
        "qu'il commercialise le produit).",
        "- Tableau par laboratoire : CA hybrides de chaque génériqueur ; les fournisseurs hors génériqueurs "
        "sont regroupés sur une ligne.",
        "",
        "CLASSIFICATION DES OFFRES",
        "- Le mapping offre -> génériqueur est construit à partir de la table "
        "'Total Remise en % par fournisseur et par offre' imprimée en fin de "
        "BO-OFFREM (OFFRE_TO_GENERIQUEUR, scripts/analyse_consolidee.py).",
        "- Offre inédite : rattachée automatiquement d'après ses produits. Génériqueur trouvé dans la "
        "dénomination BDPM ou le titulaire de l'AMM d'au moins la moitié des produits -> offre de ce "
        "génériqueur (biosimilaire si ce sont des biosimilaires) ; sinon, au moins la moitié de génériques "
        "ou d'hybrides -> 'Générique (labo non identifié)' ; sinon hors génériqueur. Chaque rattachement "
        "est signalé dans le journal de l'analyse ; une ligne ajoutée dans OFFRE_TO_GENERIQUEUR le remplace.",
    ]
    row = 3
    for p in paragraphs:
        cell = ws.cell(row=row, column=1, value=p)
        if p and p == p.upper() and not p.startswith("-"):
            cell.font = Font(name=FONT_NAME, bold=True, size=11, color=NAVY)
        else:
            cell.font = NORMAL_FONT
        ws.row_dimensions[row].height = 15 if p else 6
        row += 1

    ws.column_dimensions["A"].width = 110
    for r in range(3, row):
        ws.cell(row=r, column=1).alignment = Alignment(wrap_text=True, vertical="top")
    return ws


# ---------------------------------------------------------------------------
# Biosimilaires — relevé OCP « Achats des produits BIOSIMILAIRES » (BIOST)
# ---------------------------------------------------------------------------
def cle_periode_biosim(libelle):
    """Tri chronologique des périodes de l'onglet Biosimilaires, qui peuvent
    mêler trimestres (« 2026 T1 ») et mois (« 10/2026 »)."""
    m = re.fullmatch(r"(\d{4}) T(\d)", libelle or "")
    if m:
        return (int(m.group(1)), 3 * int(m.group(2)) - 2, 0)
    m = re.fullmatch(r"(\d{2})/(\d{4})", libelle or "")
    if m:
        return (int(m.group(2)), int(m.group(1)), 1)
    return (9999, 99, 9)


def charger_releves_biosimilaires(pdf_paths):
    """Lit les relevés OCP des biosimilaires, trimestriels (BIOST, cumul depuis
    janvier) et/ou mensuels (BIOSM), et choisit sans double compte :

    - trimestriels : pour chaque année, seul le PLUS RÉCENT est gardé (chaque
      relevé reprend tout depuis janvier, et OCP y ajoute des molécules
      rétroactivement : dénosumab, follitropine alfa, ranibizumab absents du
      relevé T1 2026, présents sur T1 dans le relevé T3) ;
    - mensuels : un par mois (le plus récemment édité en cas de doublon) ;
    - si les deux existent pour une même année : un trimestre dont les 3 relevés
      mensuels sont fournis est pris au mois (plus fin) ; sinon il est pris dans
      le relevé trimestriel et les mensuels de ce trimestre sont écartés. Les
      mois postérieurs au relevé trimestriel sont pris dans les mensuels.

    Renvoie (releves, libelle_periode) ; libelle_periode(annee, mois) donne la
    période (« 2026 T1 » ou « 10/2026 ») sous laquelle classer un achat direct
    de ce mois, pour rester aligné sur les colonnes du relevé."""
    from parser_biosimilaires_ocp import lire_releve
    trim, mens = {}, {}
    for chemin in pdf_paths or []:
        r = lire_releve(chemin)
        r["fichier"] = Path(chemin).name
        if not r["annee"] or not r["mois_fin"]:
            print(f"  ⚠️  Relevé biosimilaires illisible (période introuvable) : {r['fichier']}",
                  file=sys.stderr)
            continue
        if r["type"] == "mensuel":
            cle = (r["annee"], r["mois_fin"])
            garde = mens.get(cle)
            ed = lambda x: tuple(reversed((x["edition"] or "00/00/00").split("/")))
            if garde is None or ed(r) > ed(garde):
                if garde is not None:
                    print(f"  Relevé biosimilaires mensuel {garde['fichier']} remplacé par "
                          f"{r['fichier']} (même mois, édition plus récente)")
                mens[cle] = r
            else:
                print(f"  Relevé biosimilaires mensuel {r['fichier']} ignoré : doublon de {garde['fichier']}")
            continue
        cle = (r["mois_fin"] or 0, r["edition"] or "")
        garde = trim.get(r["annee"])
        if garde is None or cle > (garde["mois_fin"] or 0, garde["edition"] or ""):
            if garde is not None:
                print(f"  Relevé biosimilaires {garde['fichier']} remplacé par le plus récent "
                      f"{r['fichier']} (cumul annuel)")
            trim[r["annee"]] = r
        else:
            print(f"  Relevé biosimilaires {r['fichier']} ignoré : un relevé plus récent "
                  f"de {r['annee']} est fourni ({garde['fichier']})")

    au_mois = set()          # (annee, mois) pris dans un relevé mensuel
    trim_exclus = set()      # (annee, n° trimestre) remplacés par des mensuels
    releves = []
    for annee in sorted({a for a in trim} | {a for a, _ in mens}):
        q = trim.get(annee)
        fin_q = q["mois_fin"] if q else 0
        for (a, m), r in sorted(mens.items()):
            if a != annee:
                continue
            n_t = (m - 1) // 3 + 1
            complet = all((annee, mm) in mens for mm in range(3 * n_t - 2, 3 * n_t + 1))
            if m > fin_q or complet:
                au_mois.add((annee, m))
                if m <= fin_q:
                    trim_exclus.add((annee, n_t))
            else:
                print(f"  Relevé biosimilaires mensuel {r['fichier']} ignoré : ce mois est déjà "
                      f"couvert par le relevé trimestriel {q['fichier']} (fournir les 3 mois du "
                      "trimestre pour un suivi mensuel)")
        if q:
            if any(a == annee for a, _ in trim_exclus):
                q["lignes"] = [l for l in q["lignes"]
                               if (annee, int(l["trimestre"][-1])) not in trim_exclus]
                q["recap"] = {}   # le récapitulatif annuel ne correspond plus aux lignes gardées
            releves.append(q)
        releves.extend(mens[(a, m)] for a, m in sorted(au_mois) if a == annee)
    for r in releves:
        for c in r["controles"]:
            print(f"  ⚠️  Biosimilaires {r['fichier']} : {c}", file=sys.stderr)

    def libelle_periode(annee, mois):
        if (annee, mois) in au_mois:
            return f"{mois:02d}/{annee}"
        q = trim.get(annee)
        if q and mois <= q["mois_fin"] and (annee, (mois - 1) // 3 + 1) not in trim_exclus:
            return f"{annee} T{(mois - 1) // 3 + 1}"
        if any(a == annee for a, _ in au_mois):
            return f"{mois:02d}/{annee}"
        return f"{annee} T{(mois - 1) // 3 + 1}"

    return releves, libelle_periode


def _marque(designation):
    m = re.match(r"[A-Z]+", (designation or "").upper())
    return m.group(0) if m else ""


LABO_PARTENAIRE_BIOSIM = "SANDOZ"   # partenariat biosimilaires (parts de marché suivies)

# ---------------------------------------------------------------------------
# Substitution des biosimilaires par le pharmacien d'officine
# ---------------------------------------------------------------------------
# Taux de substitution (part biosimilaire), part de marché du partenaire et
# fuite ne sont calculés que sur les périodes où la substitution était
# légalement possible (décision pharmacien du 25/11/2026) : une période (mois
# ou trimestre, selon le relevé OCP) compte si elle COMMENCE à la date d'effet
# ou après (option « stricte » : aucun achat antérieur à l'autorisation).
# Date d'effet = lendemain de la publication de l'arrêté au Journal officiel.
# Mot-clé = début du nom de molécule du relevé OCP.
# À COMPLÉTER à chaque nouvel arrêté (liste fixée par arrêté du ministre, art.
# L. 5125-23-2 CSP) : une molécule absente de cette table est signalée et
# traitée comme non substituable.
SUBSTITUTION_BIOSIM = [
    # (mot-clé molécule, date d'effet AAAA-MM-JJ, texte affiché « substituable depuis »)
    ("FILGRASTIM", "2025-01-01", "avant 2025"),
    ("PEGFILGRASTIM", "2025-01-01", "avant 2025"),
    ("RANIBIZUMAB", "2025-01-01", "avant 2025"),
    ("TERIPARATIDE", "2025-02-28", "28/02/2025 — arrêté du 20/02/2025 (JO du 27/02/2025)"),
    ("ETANERCEPT", "2025-02-28", "28/02/2025 — arrêté du 20/02/2025 (JO du 27/02/2025)"),
    ("ADALIMUMAB", "2025-02-28", "28/02/2025 — arrêté du 20/02/2025 (JO du 27/02/2025)"),
    ("ENOXAPARINE", "2025-02-28", "28/02/2025 — arrêté du 20/02/2025 (JO du 27/02/2025)"),
    ("FOLLITROPINE", "2025-02-28", "28/02/2025 — arrêté du 20/02/2025 (JO du 27/02/2025)"),
    # groupe époétine (référent Eprex) : époétine alfa et époétine zêta (Retacrit)
    ("EPOETINE", "2025-02-28", "28/02/2025 — arrêté du 20/02/2025 (JO du 27/02/2025)"),
    ("ERYTHROPOIETINE", "2025-02-28", "28/02/2025 — arrêté du 20/02/2025, groupe époétine (Eprex)"),
    # date de publication au JO non vérifiée : fin décembre 2025 retenue (sans effet sur 2026)
    ("AFLIBERCEPT", "2025-12-31", "décembre 2025 — arrêté du 04/12/2025"),
    ("USTEKINUMAB", "2026-04-15", "15/04/2026 — arrêté du 10/04/2026 (JO du 14/04/2026)"),
    ("DENOSUMAB", "2026-09-23", "23/09/2026 — arrêté du 17/09/2026 (JO du 22/09/2026)"),
]


def substitution_biosim(molecule):
    """(date d'effet 'AAAA-MM-JJ', texte) ou (None, "non substituable") —
    le mot-clé le plus long l'emporte (PEGFILGRASTIM avant FILGRASTIM)."""
    m = _normaliser_txt(molecule)
    for cle, date_effet, texte in sorted(SUBSTITUTION_BIOSIM, key=lambda x: -len(x[0])):
        if m.startswith(cle):
            return date_effet, texte
    return None, "non substituable en officine (absent de la liste des arrêtés)"


def _debut_periode_biosim(libelle):
    a, mois, _ = cle_periode_biosim(libelle)
    return f"{a:04d}-{mois:02d}-01"


def periode_substituable(molecule, periode):
    date_effet, _ = substitution_biosim(molecule)
    return date_effet is not None and _debut_periode_biosim(periode) >= date_effet


def _normaliser_txt(t):
    import unicodedata
    return "".join(c for c in unicodedata.normalize("NFKD", t or "")
                   if not unicodedata.combining(c)).upper().strip()
TEAL, TEAL_CLAIR = "00838F", "DDF2F4"   # couleur du partenaire dans les onglets biosimilaires
ROUGE_FUITE, ROUGE_CLAIR = "C00000", "FCE4E4"


def _titre_section(ws, row, texte, ncols, couleur=NAVY):
    """Titre de section : bandeau coloré sur toute la largeur du tableau."""
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    cell = ws.cell(row=row, column=1, value=texte)
    cell.font = Font(name=FONT_NAME, bold=True, size=11, color="FFFFFF")
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c in range(1, ncols + 1):
        ws.cell(row=row, column=c).fill = PatternFill("solid", start_color=couleur, end_color=couleur)
    ws.row_dimensions[row].height = 20


def _echelle_part(ws, plage):
    """Échelle de couleurs rouge → jaune → vert sur une plage de parts (0 à 100 %)."""
    ws.conditional_formatting.add(plage, ColorScaleRule(
        start_type="num", start_value=0, start_color="F8696B",
        mid_type="num", mid_value=0.5, mid_color="FFEB84",
        end_type="num", end_value=1, end_color="63BE7B"))


def _barre(ws, plage, couleur, maxi=1):
    ws.conditional_formatting.add(plage, DataBarRule(
        start_type="num", start_value=0, end_type="num", end_value=maxi, color=couleur, showValue=True))


def imputer_remises_biosimilaires(releves, all_rows):
    """Le relevé OCP ne donne, par produit et trimestre, que le CA net
    (= CA PPHT − remise) et le CA PGHT ; la remise n'existe que pour les achats
    passés dans une offre, qui figurent donc dans le récap BO-OFFREM. On
    retrouve chaque remise par CIP13 et trimestre dans les lignes OCP des
    récaps, d'où CA brut = CA net + remise. Contrôle : total des remises
    imputées = remise totale imprimée sur le relevé."""
    remises = defaultdict(float)
    for r in all_rows:
        if r.get("canal") == "OCP" and r.get("remise_ht"):
            remises[(cle_cip13(r["cip13"]), trimestre_de(r["periode"]))] += r["remise_ht"]
            remises[(cle_cip13(r["cip13"]), r["periode"])] += r["remise_ht"]
    for rel in releves:
        total = 0.0
        for l in rel["lignes"]:
            rem = round(remises.get((cle_cip13(l["cip13"]), l["trimestre"]), 0.0), 2)
            l["remise"] = rem
            l["ca_brut"] = round(l["ca_net"] + rem, 2)
            total += rem
        if not rel.get("recap"):
            continue   # relevé mensuel (ou trimestriel tronqué) : pas de total imprimé à comparer
        attendu = sum((v or {}).get("remise") or 0 for v in rel["recap"].values())
        if abs(total - attendu) > 0.05:
            print(f"  ⚠️  Biosimilaires {rel['fichier']} : remises retrouvées dans les récaps OCP "
                  f"{total:,.2f} € pour {attendu:,.2f} € imprimés sur le relevé — récap OCP d'un mois "
                  "manquant ? Le CA brut de ces lignes est alors sous-estimé de l'écart.",
                  file=sys.stderr)


# Marques de biosimilaires et de bioréférents des groupes substituables, pour
# reconnaître les achats hors relevé OCP (Alliance, factures directes) quand la
# marque n'a jamais été achetée chez OCP. Le relevé OCP reste prioritaire
# (même CIP, puis même marque) ; cette table complète. Laboratoire vide =
# non renseigné (seule l'identification du partenaire Sandoz compte pour les
# parts de marché). À compléter avec SUBSTITUTION_BIOSIM.
MARQUES_BIOSIM = {
    # marque: (molécule telle que nommée par OCP, statut, laboratoire)
    "HUMIRA": ("ADALIMUMAB", "Bioréférent", "ABBVIE"),
    "AMGEVITA": ("ADALIMUMAB", "Biosimilaire", "AMGEN"),
    "IMRALDI": ("ADALIMUMAB", "Biosimilaire", "BIOGEN"),
    "HYRIMOZ": ("ADALIMUMAB", "Biosimilaire", "SANDOZ"),
    "HULIO": ("ADALIMUMAB", "Biosimilaire", "BIOCON FROID"),
    "IDACIO": ("ADALIMUMAB", "Biosimilaire", "FRESENIUS KABI FRANCE"),
    "YUFLYMA": ("ADALIMUMAB", "Biosimilaire", "CELLTRION HEALTHCARE FRA"),
    "HUKYNDRA": ("ADALIMUMAB", "Biosimilaire", ""),
    "LIBMYRIS": ("ADALIMUMAB", "Biosimilaire", ""),
    "ENBREL": ("ETANERCEPT", "Bioréférent", ""),
    "BENEPALI": ("ETANERCEPT", "Biosimilaire", "BIOGEN"),
    "ERELZI": ("ETANERCEPT", "Biosimilaire", "SANDOZ"),
    "NEPEXTO": ("ETANERCEPT", "Biosimilaire", ""),
    "PROLIA": ("DENOSUMAB", "Bioréférent", "AMGEN"),
    "XGEVA": ("DENOSUMAB", "Bioréférent", "AMGEN"),
    "JUBBONTI": ("DENOSUMAB", "Biosimilaire", "SANDOZ"),
    "WYOST": ("DENOSUMAB", "Biosimilaire", "SANDOZ"),
    "STOBOCLO": ("DENOSUMAB", "Biosimilaire", "CELLTRION HEALTHCARE FRA"),
    "OSENVELT": ("DENOSUMAB", "Biosimilaire", "CELLTRION HEALTHCARE FRA"),
    "CONEXXENCE": ("DENOSUMAB", "Biosimilaire", "FRESENIUS KABI FRANCE"),
    "BOMYNTRA": ("DENOSUMAB", "Biosimilaire", "FRESENIUS KABI FRANCE"),
    **{m: ("DENOSUMAB", "Biosimilaire", "") for m in (
        "ACVYBRA", "EVFRAXY", "IZAMBY", "KEFDENSIS", "OBODENCE", "OSVYRTI", "PONLIMSI", "ZADENVI",
        "JUNOD", "BILPREVDA", "DEGEVMA", "DENBRAYCE", "ENWYLMA", "JUBEREQ")},
    "LOVENOX": ("ENOXAPARINE SODIQUE", "Bioréférent", "SANOFI"),
    "INHIXA": ("ENOXAPARINE SODIQUE", "Biosimilaire", ""),
    "NEULASTA": ("PEGFILGRASTIM", "Bioréférent", "AMGEN"),
    "ZIEXTENZO": ("PEGFILGRASTIM", "Biosimilaire", "SANDOZ"),
    "PELGRAZ": ("PEGFILGRASTIM", "Biosimilaire", "ACCORD HEALTHCARE FRA"),
    "STIMUFEND": ("PEGFILGRASTIM", "Biosimilaire", "FRESENIUS KABI FRANCE"),
    "FULPHILA": ("PEGFILGRASTIM", "Biosimilaire", ""),
    "PELMEG": ("PEGFILGRASTIM", "Biosimilaire", ""),
    "NYVEPRIA": ("PEGFILGRASTIM", "Biosimilaire", ""),
    "NEUPOGEN": ("FILGRASTIM", "Bioréférent", "AMGEN"),
    "ZARZIO": ("FILGRASTIM", "Biosimilaire", "SANDOZ"),
    "NIVESTIM": ("FILGRASTIM", "Biosimilaire", ""),
    "ACCOFIL": ("FILGRASTIM", "Biosimilaire", "ACCORD HEALTHCARE FRA"),
    "TEVAGRASTIM": ("FILGRASTIM", "Biosimilaire", ""),
    "EPREX": ("EPOETINE ALFA", "Bioréférent", ""),
    "BINOCRIT": ("EPOETINE ALFA", "Biosimilaire", "SANDOZ"),
    "RETACRIT": ("ERYTHROPOIETINE ZETA", "Biosimilaire", "PFIZER"),
    "LUCENTIS": ("RANIBIZUMAB", "Bioréférent", "NOVARTIS PHARMA"),
    "BYOOVIZ": ("RANIBIZUMAB", "Biosimilaire", ""),
    "XIMLUCI": ("RANIBIZUMAB", "Biosimilaire", ""),
    "EYLEA": ("AFLIBERCEPT", "Bioréférent", "BAYER H"),
    "AFQLIR": ("AFLIBERCEPT", "Biosimilaire", "SANDOZ"),
    "FORSTEO": ("TERIPARATIDE", "Bioréférent", ""),
    "MOVYMIA": ("TERIPARATIDE", "Biosimilaire", "EG LABO"),
    "TERROSA": ("TERIPARATIDE", "Biosimilaire", ""),
    "GONAL": ("FOLLITROPINE ALPHA", "Bioréférent", ""),
    "OVALEAP": ("FOLLITROPINE ALPHA", "Biosimilaire", ""),
    "BEMFOLA": ("FOLLITROPINE ALPHA", "Biosimilaire", ""),
    "STELARA": ("USTEKINUMAB", "Bioréférent", ""),
    "PYZCHIVA": ("USTEKINUMAB", "Biosimilaire", "SANDOZ"),
    "WEZENLA": ("USTEKINUMAB", "Biosimilaire", "AMGEN"),
    "UZPRUVO": ("USTEKINUMAB", "Biosimilaire", ""),
    "STEQEYMA": ("USTEKINUMAB", "Biosimilaire", "CELLTRION HEALTHCARE FRA"),
}


# Liste ANSM des médicaments biosimilaires (data/ansm_biosimilaires.html,
# téléchargée chaque nuit par le workflow GitHub) : reconnaît automatiquement
# une nouvelle marque de biosimilaire ou de bioréférent d'un groupe
# substituable (SUBSTITUTION_BIOSIM), sans la saisir dans MARQUES_BIOSIM.
# Laboratoire = titulaire de l'AMM d'après la BDPM. MARQUES_BIOSIM reste
# prioritaire (laboratoires vérifiés).
FICHIER_BIOSIM_ANSM = "ansm_biosimilaires.html"
CORRECTIONS_SUBSTANCE_ANSM = {"EPOETEINE": "EPOETINE"}   # coquille de la page ANSM


def lire_liste_biosim_ansm(chemin):
    """[(substance, statut, nom de spécialité)] lus sur la page ANSM ;
    statut = « Bioréférent » ou « Biosimilaire ». Liste vide si le fichier
    est absent ou illisible."""
    from html.parser import HTMLParser

    class _Lecteur(HTMLParser):
        def __init__(self):
            super().__init__()
            self.res, self.substance, self.statut = [], None, None
            self.titre = self.lien = False
            self.texte = ""

        def handle_starttag(self, tag, attrs):
            classe = dict(attrs).get("class") or ""
            if tag == "a" and "accordion-heading" in classe:
                self.titre, self.texte, self.statut = True, "", None
            elif tag == "a" and self.substance and self.statut:
                self.lien, self.texte = True, ""

        def handle_data(self, data):
            if self.titre or self.lien:
                self.texte += data
                return
            t = _sans_accents_maj(data)
            if "MEDICAMENT DE REFERENCE" in t:
                self.statut = "Bioréférent"
            elif "MEDICAMENT BIOSIMILAIRE" in t:
                self.statut = "Biosimilaire"

        def handle_endtag(self, tag):
            if tag != "a":
                return
            if self.titre:
                self.substance = " ".join(self.texte.replace("\xa0", " ").split())
                self.titre = False
            elif self.lien:
                nom = " ".join(self.texte.split())
                if nom:
                    self.res.append((self.substance, self.statut, nom))
                self.lien = False

    try:
        lecteur = _Lecteur()
        lecteur.feed(Path(chemin).read_text(encoding="utf-8", errors="replace"))
        return lecteur.res
    except OSError:
        return []


def marques_biosim(data_dir, bdpm):
    """MARQUES_BIOSIM complété par la liste ANSM (groupes substituables
    seulement) : {marque: (molécule, statut, laboratoire)}."""
    marques = dict(MARQUES_BIOSIM)
    connues = sorted({v[0] for v in MARQUES_BIOSIM.values()})
    titulaires_par_marque = defaultdict(lambda: defaultdict(int))
    for cis, denom in bdpm.cis_to_denomination.items():
        tit = bdpm.cis_to_titulaire.get(cis)
        if tit:
            titulaires_par_marque[_marque(_sans_accents_maj(denom))][tit] += 1
    for substance, statut, nom in lire_liste_biosim_ansm(Path(data_dir) / FICHIER_BIOSIM_ANSM):
        sub = _sans_accents_maj(substance)
        sub = CORRECTIONS_SUBSTANCE_ANSM.get(sub.split()[0], sub.split()[0]) + sub[len(sub.split()[0]):]
        if substitution_biosim(sub)[0] is None:
            continue
        marque = _marque(_sans_accents_maj(nom))
        # Une spécialité nommée d'après sa substance (« Filgrastim Hexal ») n'a
        # pas de marque exploitable : le 1er mot désignerait tout le groupe.
        if len(marque) < 3 or marque in marques or marque[:5] == sub.split()[0][:5]:
            continue
        # Nom de molécule déjà employé par l'outil pour ce groupe (« ENOXAPARINE SODIQUE »)
        mol = next((m for m in connues if m.split()[0][:5] == sub.split()[0][:5]), sub)
        tits = titulaires_par_marque.get(marque)
        labo = max(tits, key=tits.get) if tits else ""
        if _sans_accents_maj(labo).startswith(LABO_PARTENAIRE_BIOSIM):
            labo = LABO_PARTENAIRE_BIOSIM
        marques[marque] = (mol, statut, labo)
    return marques


def biosimilaires_des_factures_directes(releves, all_rows, libelle_periode=None, marques=None):
    """Achats de biosimilaires / bioréférents HORS relevé OCP : factures
    Alliance et factures directes des laboratoires (hors Biogaran). Le relevé
    OCP ne couvre que les achats OCP ; les lignes OCP ne sont donc jamais
    reprises ici (pas de double compte). Identification, dans l'ordre :
    1) même CIP qu'un produit du relevé OCP ; 2) même marque (1er mot) qu'un
    produit du relevé ; 3) marque de MARQUES_BIOSIM. Seuls les CIP de
    médicaments (34009...) sont retenus (un stylo réutilisable vendu seul,
    ex. « MOVYMIA PEN », n'est pas un médicament). `marques` : table des
    marques (par défaut MARQUES_BIOSIM, cf. marques_biosim())."""
    marques = MARQUES_BIOSIM if marques is None else marques
    par_cip, par_marque = {}, {}
    for r in releves:
        for l in r["lignes"]:
            par_cip.setdefault(cle_cip13(l["cip13"]), l)
            par_marque.setdefault(_marque(l["designation"]), l)
    hors_releve = [r for r in all_rows
                   if (r.get("canal", "").endswith(" Direct") and r["canal"] != "Biogaran Direct")
                   or r.get("canal") == "Alliance"]
    res = []
    for r in hors_releve:
        cip = cle_cip13(r["cip13"])
        if not str(cip).startswith("34009"):
            continue
        l = par_cip.get(cip) or par_marque.get(_marque(r["libelle"]))
        if l:
            mol, statut, labo = l["molecule"], l["statut"], l["laboratoire"]
        elif _marque(r["libelle"]) in marques:
            mol, statut, labo = marques[_marque(r["libelle"])]
            labo = labo or f"non précisé ({_marque(r['libelle'])})"
        else:
            continue
        mm, aaaa = r["periode"].split("/") if "/" in r["periode"] else ("0", "0")
        res.append({
            "molecule": mol, "statut": statut, "laboratoire": labo,
            "designation": r["libelle"], "cip13": r["cip13"],
            "trimestre": (libelle_periode(int(aaaa), int(mm)) if libelle_periode
                          else f"{aaaa} T{(int(mm) - 1) // 3 + 1}"),
            "qte": r["qte_fact"], "ca_pght": None,
            "ca_brut": round(r["ca_ppht"], 2), "remise": round(r["remise_ht"] or 0, 2),
            "ca_net": round(r["ca_ppht"] - (r["remise_ht"] or 0), 2),
            "source": r["canal"],
        })
    return res


def _mise_en_forme_tableau(ws, premiere, total, ncols, cols_eur, cols_pct):
    for row in range(premiere, total + 1):
        for c in range(1, ncols + 1):
            cell = ws.cell(row=row, column=c)
            cell.font = BOLD_FONT if row == total else NORMAL_FONT
            cell.border = THIN_BORDER
            if row == total:
                cell.fill = TOTAL_FILL
            if c in cols_eur:
                cell.number_format = EUR_FMT
            elif c in cols_pct:
                cell.number_format = PCT_FMT


def build_sheet_biosimilaires_ocp(wb, releves, lignes_directes=None):
    """Onglet « Biosimilaires » : par molécule (CA brut, remise, CA remisé,
    part biosimilaire, part de marché Sandoz), part de marché Sandoz par
    période, par laboratoire, puis détail produit x période (période = trimestre
    ou mois selon les relevés OCP fournis). Sources :
    relevé OCP (achats OCP) + factures directes des laboratoires. Synthèses en
    formules SUMIFS sur le détail du même onglet."""
    lignes_directes = lignes_directes or []
    if not releves and not lignes_directes:
        return
    lignes = []
    for r in releves:
        lignes.extend({**l, "source": "Relevé OCP"} for l in r["lignes"])
    lignes.extend(lignes_directes)
    for l in lignes:   # relevé sans récap OCP imputé : brut = net
        l.setdefault("remise", 0.0)
        l.setdefault("ca_brut", l["ca_net"])
        l["substituable"] = "Oui" if periode_substituable(l["molecule"], l["trimestre"]) else "Non"
    trimestres = sorted({l["trimestre"] for l in lignes}, key=cle_periode_biosim)
    molecules = sorted({l["molecule"] for l in lignes})
    for mol in molecules:
        if substitution_biosim(mol)[0] is None:
            print(f"  ⚠️  Biosimilaires : « {mol} » n'est pas dans la liste des molécules substituables "
                  "de l'outil (SUBSTITUTION_BIOSIM) — exclue des taux de substitution et parts de "
                  "marché. Si un arrêté l'a rendue substituable, ajouter sa date dans l'outil.",
                  file=sys.stderr)
    labos = sorted({l["laboratoire"] for l in lignes})
    P = LABO_PARTENAIRE_BIOSIM
    p_nom = P.capitalize()

    ws = wb.create_sheet("Biosimilaires")
    ws["A1"] = "Biosimilaires et bioréférents — achats OCP et achats directs"
    ws["A1"].font = TITLE_FONT
    sources = " ; ".join(
        (f"{r['fichier']} (mensuel {r['mois_fin']:02d}/{r['annee']}, édité le {r['edition']})"
         if r.get("type") == "mensuel" else
         f"{r['fichier']} (cumul janvier → mois {r['mois_fin']:02d}/{r['annee']}, édité le {r['edition']})")
        for r in releves) or "aucun relevé fourni"
    canaux_directs = sorted({l["source"] for l in lignes_directes})
    ws["A2"] = ("Sources : relevé OCP « Achats des produits BIOSIMILAIRES » — " + sources + ". "
                + (f"Factures hors OCP ({', '.join(canaux_directs)}) : montants facturés, "
                   "période (mois ou trimestre, comme le relevé) de la date de facture, produit "
                   "identifié par son CIP ou sa marque (relevé OCP, puis liste des marques de l'outil). "
                   if canaux_directs else "")
                + "CA brut = prix d'achat avant remise (OCP et Alliance : PPHT ; direct : PFHT facturé) ; "
                "remise OCP retrouvée par CIP et période dans les récaps d'offres OCP ; CA remisé = "
                "CA brut − remise. Taux de substitution (part biosimilaire) et part de marché "
                + p_nom + " calculés sur le CA brut, tous laboratoires d'une même molécule "
                "(biosimilaires et bioréférent), UNIQUEMENT sur les périodes où la substitution par le "
                "pharmacien était autorisée (période commençant à la date d'effet de l'arrêté ou après ; "
                "colonne « Substituable depuis »). Les montants "
                "du relevé OCP ne sont PAS additionnés aux autres onglets ; les achats Alliance et directs figurent "
                "aussi dans 'Détail lignes'. Colonne « Source » du détail pour filtrer.")
    ws["A2"].font = SUBTITLE_FONT
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[2].height = 84
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=14)

    # Emplacements connus à l'avance (le détail, en bas, sert aux formules)
    n_mol, n_lab, nT = len(molecules), len(labos), len(trimestres)
    h1 = 6
    h2 = h1 + n_mol + 5
    h3 = h2 + n_mol + 5
    h4 = h3 + n_lab + 5
    first_det, last_det = h4 + 1, h4 + len(lignes)

    def rng(col):
        return f"${col}${first_det}:${col}${last_det}"
    # Détail : A Molécule, B Statut, C Laboratoire, D Désignation, E CIP13,
    # F Période (trimestre ou mois), G Qté, H CA PGHT, I CA brut, J Remise, K CA remisé, L Source,
    # M Période substituable (Oui / Non)
    R_MOL, R_STAT, R_LAB, R_TRIM, R_QTE = rng("A"), rng("B"), rng("C"), rng("F"), rng("G")
    R_BRUT, R_REM, R_NET, R_SUB = rng("I"), rng("J"), rng("K"), rng("M")
    SUB = f',{R_SUB},"Oui"'

    def texte_subst(mol):
        # forme courte (date) ; référence complète de l'arrêté : onglet fuite et Méthodologie
        d, t = substitution_biosim(mol)
        return t.split(" — ")[0] if d else "non substituable"

    # --- 1. Par molécule -------------------------------------------------
    _titre_section(ws, h1 - 2, f"1. Par molécule — prix brut, prix remisé, taux de substitution, "
                               f"part de marché {p_nom}", 14)
    _bandeau_groupes(ws, h1 - 1, [(1, 2, "", NAVY),
                                  (3, 6, "Achats — tous laboratoires, toute la période", BLEU_REPERTOIRE),
                                  (7, 9, "Taux de substitution (période substituable)", VERT_ASSIETTE),
                                  (10, 14, p_nom, TEAL)])
    headers = ["Molécule", "Substituable depuis", "CA brut (€)", "Remise (€)", "CA remisé (€)",
               "Taux de remise", "CA brut — période substituable (€)", "dont biosimilaires (€)",
               "Taux de substitution (part biosimilaire)",
               f"{p_nom} — CA brut (€)", f"{p_nom} — remise (€)", f"{p_nom} — CA remisé (€)",
               f"{p_nom} — CA brut période substituable (€)", f"Part de marché {p_nom}"]
    for i, h in enumerate(headers, start=1):
        ws.cell(row=h1, column=i, value=h).alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True)
    style_header_row(ws, h1, len(headers))
    ws.row_dimensions[h1].height = 58
    for k, mol in enumerate(molecules):
        row = h1 + 1 + k
        m = f"{R_MOL},$A{row}"
        sp = f'{m},{R_LAB},"{P}"'
        ws.cell(row=row, column=1, value=mol)
        ws.cell(row=row, column=2, value=texte_subst(mol))
        ws.cell(row=row, column=3, value=f"=SUMIFS({R_BRUT},{m})")
        ws.cell(row=row, column=4, value=f"=SUMIFS({R_REM},{m})")
        ws.cell(row=row, column=5, value=f"=C{row}-D{row}")
        ws.cell(row=row, column=7, value=f"=SUMIFS({R_BRUT},{m}{SUB})")
        ws.cell(row=row, column=8, value=f'=SUMIFS({R_BRUT},{m},{R_STAT},"Biosimilaire"{SUB})')
        ws.cell(row=row, column=10, value=f"=SUMIFS({R_BRUT},{sp})")
        ws.cell(row=row, column=11, value=f"=SUMIFS({R_REM},{sp})")
        ws.cell(row=row, column=12, value=f"=J{row}-K{row}")
        ws.cell(row=row, column=13, value=f"=SUMIFS({R_BRUT},{sp}{SUB})")
    t1 = h1 + 1 + n_mol
    ws.cell(row=t1, column=1, value="TOTAL")
    for c in (3, 4, 5, 7, 8, 10, 11, 12, 13):
        L = get_column_letter(c)
        ws.cell(row=t1, column=c, value=f"=SUM({L}{h1 + 1}:{L}{t1 - 1})")
    for row in range(h1 + 1, t1 + 1):
        ws.cell(row=row, column=6, value=f"=IFERROR(D{row}/C{row},0)")
        # « — » si aucun achat en période substituable (hors échelle et barres)
        ws.cell(row=row, column=9, value=f'=IF(G{row}=0,"—",H{row}/G{row})')
        ws.cell(row=row, column=14, value=f'=IF(G{row}=0,"—",M{row}/G{row})')
    _mise_en_forme_tableau(ws, h1 + 1, t1, len(headers), {3, 4, 5, 7, 8, 10, 11, 12, 13}, {6, 9, 14})
    for r in range(h1 + 1, t1):
        c = ws.cell(row=r, column=2)
        c.alignment = Alignment(wrap_text=True, vertical="center")
        c.font = Font(name=FONT_NAME, size=9, color="595959")
        for col in (9, 14):
            ws.cell(row=r, column=col).alignment = Alignment(horizontal="center", vertical="center")
    for c in range(7, 10):
        ws.cell(row=h1, column=c).fill = PatternFill("solid", start_color=VERT_ASSIETTE, end_color=VERT_ASSIETTE)
        _teinter_colonne(ws, c, h1 + 1, t1 - 1, VERT_CLAIR)
    for c in range(10, 15):
        ws.cell(row=h1, column=c).fill = PatternFill("solid", start_color=TEAL, end_color=TEAL)
        _teinter_colonne(ws, c, h1 + 1, t1 - 1, TEAL_CLAIR)
    _barre(ws, f"I{h1 + 1}:I{t1}", "63BE7B")
    _barre(ws, f"N{h1 + 1}:N{t1}", TEAL)

    # --- 2. Part de marché du partenaire par trimestre -------------------
    _titre_section(ws, h2 - 1, f"2. Part de marché {p_nom} par molécule et par période "
                               f"(CA brut {p_nom} / CA brut de la molécule ; vide = aucun achat ; — = aucun produit {p_nom} ; "
                               f"« non subst. » = substitution pas encore autorisée)",
                   max(14, 4 + nT), TEAL)
    headers2 = ["Molécule"] + [f"Part {p_nom} {t}" for t in trimestres] + [
        f"Part {p_nom} cumul (période substituable)", f"{p_nom} — CA brut période substituable (€)",
        "Molécule — CA brut période substituable (€)"]
    for i, h in enumerate(headers2, start=1):
        ws.cell(row=h2, column=i, value=h).alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True)
    style_header_row(ws, h2, len(headers2))
    ws.row_dimensions[h2].height = 58
    c_sp, c_tot = 3 + nT, 4 + nT
    L_sp, L_tot = get_column_letter(c_sp), get_column_letter(c_tot)
    t2 = h2 + 1 + n_mol
    for k in range(n_mol + 1):
        row = h2 + 1 + k
        is_tot = (row == t2)
        ws.cell(row=row, column=1, value="TOTAL" if is_tot else molecules[k])
        m = "" if is_tot else f",{R_MOL},$A{row}"
        for j, t in enumerate(trimestres):
            if not is_tot and not periode_substituable(molecules[k], t):
                ws.cell(row=row, column=2 + j, value="non subst.")
                continue
            tot_t = f'SUMIFS({R_BRUT},{R_TRIM},"{t}"{m}{SUB})'
            ws.cell(row=row, column=2 + j,
                    value=f'=IF({tot_t}=0,"",SUMIFS({R_BRUT},{R_TRIM},"{t}",{R_LAB},"{P}"{m}{SUB})/{tot_t})')
        ws.cell(row=row, column=c_sp, value=f'=SUMIFS({R_BRUT},{R_LAB},"{P}"{m}{SUB})')
        ws.cell(row=row, column=c_tot, value=f"=SUMIFS({R_BRUT}{m}{SUB})")
        ws.cell(row=row, column=2 + nT, value=f'=IF({L_tot}{row}=0,"—",{L_sp}{row}/{L_tot}{row})')
    _mise_en_forme_tableau(ws, h2 + 1, t2, len(headers2), {c_sp, c_tot}, set(range(2, 3 + nT)))
    # Molécules sans aucun produit du partenaire acheté : pas de part à suivre
    # (« — » en gris, hors échelle de couleurs).
    mol_partenaire = {l["molecule"] for l in lignes if l["laboratoire"] == P}
    for k, mol in enumerate(molecules):
        if mol in mol_partenaire:
            continue
        row = h2 + 1 + k
        for c in range(1, 3 + nT):
            cell = ws.cell(row=row, column=c)
            if c > 1:
                cell.value = "—"
            cell.font = Font(name=FONT_NAME, size=10, italic=True, color="A6A6A6")
    for c in range(1, len(headers2) + 1):
        ws.cell(row=h2, column=c).fill = PatternFill("solid", start_color=TEAL, end_color=TEAL)
    _echelle_part(ws, f"B{h2 + 1}:{get_column_letter(2 + nT)}{t2}")
    for r in range(h2 + 1, t2 + 1):
        for c in range(2, 3 + nT):
            cell = ws.cell(row=r, column=c)
            cell.alignment = Alignment(horizontal="center")
            if cell.value == "non subst.":
                cell.font = Font(name=FONT_NAME, size=9, italic=True, color="A6A6A6")
                cell.fill = PatternFill("solid", start_color=GRIS_CLAIR, end_color=GRIS_CLAIR)

    # --- 3. Par laboratoire ---------------------------------------------
    _titre_section(ws, h3 - 1, "3. Par laboratoire — CA brut (€), toute la période", max(14, 7 + nT))
    headers3 = (["Laboratoire"] + [f"CA brut {t}" for t in trimestres]
                + ["CA brut (€)", "Remise (€)", "CA remisé (€)", "dont biosimilaires — CA brut (€)",
                   "Qté", "Part du CA brut total"])
    for i, h in enumerate(headers3, start=1):
        ws.cell(row=h3, column=i, value=h).alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True)
    style_header_row(ws, h3, len(headers3))
    ws.row_dimensions[h3].height = 44
    cB, cR, cN, cBS, cQ, cP = (2 + nT + i for i in range(6))
    t3 = h3 + 1 + n_lab
    for k, lab in enumerate(labos):
        row = h3 + 1 + k
        l_ = f"{R_LAB},$A{row}"
        ws.cell(row=row, column=1, value=lab)
        for j, t in enumerate(trimestres):
            ws.cell(row=row, column=2 + j, value=f'=SUMIFS({R_BRUT},{l_},{R_TRIM},"{t}")')
        ws.cell(row=row, column=cB, value=f"=SUMIFS({R_BRUT},{l_})")
        ws.cell(row=row, column=cR, value=f"=SUMIFS({R_REM},{l_})")
        ws.cell(row=row, column=cN, value=f"={get_column_letter(cB)}{row}-{get_column_letter(cR)}{row}")
        ws.cell(row=row, column=cBS, value=f'=SUMIFS({R_BRUT},{l_},{R_STAT},"Biosimilaire")')
        ws.cell(row=row, column=cQ, value=f"=SUMIFS({R_QTE},{l_})")
    ws.cell(row=t3, column=1, value="TOTAL")
    for c in range(2, cP):
        L = get_column_letter(c)
        ws.cell(row=t3, column=c, value=f"=SUM({L}{h3 + 1}:{L}{t3 - 1})")
    LB = get_column_letter(cB)
    for row in range(h3 + 1, t3 + 1):
        ws.cell(row=row, column=cP, value=f"=IFERROR({LB}{row}/{LB}${t3},0)")
    _mise_en_forme_tableau(ws, h3 + 1, t3, len(headers3),
                           set(range(2, cQ)), {cP})
    if P in labos:
        rp = h3 + 1 + labos.index(P)
        for c in range(1, len(headers3) + 1):
            cell = ws.cell(row=rp, column=c)
            cell.fill = PatternFill("solid", start_color=TEAL_CLAIR, end_color=TEAL_CLAIR)
            cell.font = Font(name=FONT_NAME, bold=True, size=10, color=TEAL)
    _barre(ws, f"{get_column_letter(cP)}{h3 + 1}:{get_column_letter(cP)}{t3 - 1}", "5B9BD5")

    # --- 4. Détail produit x trimestre ------------------------------------
    _titre_section(ws, h4 - 1, f"4. Détail par produit et par période (lignes {p_nom} surlignées)", 14)
    headers_d = ["Molécule", "Statut", "Laboratoire", "Désignation", "CIP13", "Période",
                 "Qté", "CA PGHT (€)", "CA brut (€)", "Remise (€)", "CA remisé (€)", "Source",
                 "Période substituable"]
    for i, h in enumerate(headers_d, start=1):
        ws.cell(row=h4, column=i, value=h)
    style_header_row(ws, h4, len(headers_d))
    for k, l in enumerate(sorted(lignes, key=lambda x: (x["molecule"], x["statut"], x["designation"],
                                                         cle_periode_biosim(x["trimestre"])))):
        row = first_det + k
        vals = [l["molecule"], l["statut"], l["laboratoire"], l["designation"], l["cip13"],
                l["trimestre"], l["qte"], l["ca_pght"], l["ca_brut"], l["remise"],
                f"=I{row}-J{row}", l["source"], l["substituable"]]
        for c, v in enumerate(vals, start=1):
            cell = ws.cell(row=row, column=c, value=v)
            cell.font = NORMAL_FONT
            if 8 <= c <= 11:
                cell.number_format = EUR_FMT
    tab = Table(displayName="Biosimilaires", ref=f"A{h4}:M{last_det}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=True)
    ws.add_table(tab)
    ws.conditional_formatting.add(f"M{first_det}:M{last_det}", FormulaRule(
        formula=[f'$M{first_det}="Non"'], font=Font(italic=True, color="A6A6A6")))
    ws.conditional_formatting.add(f"A{first_det}:M{last_det}", FormulaRule(
        formula=[f'$C{first_det}="{P}"'],
        fill=PatternFill("solid", start_color=TEAL_CLAIR, end_color=TEAL_CLAIR),
        font=Font(color=TEAL, bold=True)))
    ws.conditional_formatting.add(f"B{first_det}:B{last_det}", FormulaRule(
        formula=[f'$B{first_det}="Bioréférent"'], font=Font(italic=True, color="7F7F7F")))

    for r in range(first_det, last_det + 1):
        ws.cell(row=r, column=3).alignment = Alignment(wrap_text=True, vertical="center")
        ws.cell(row=r, column=4).alignment = Alignment(wrap_text=True, vertical="center")
    autosize(ws, {"A": 24, "B": 16, "C": 22, "D": 28, "E": 15, "F": 14, "G": 15,
                  "H": 14, "I": 15, "J": 14, "K": 15, "L": 15, "M": 15, "N": 14,
                  **{get_column_letter(c): 14 for c in range(15, 3 + nT + 7)}})
    ws.freeze_panes = "B4"
    return {"lignes": lignes, "first_det": first_det, "last_det": last_det,
            "trimestres": trimestres}


def build_sheet_fuite_sandoz(wb, info):
    """Onglet « Fuite biosimilaires Sandoz » : pour chaque molécule où le
    partenaire (Sandoz) a au moins un produit acheté sur la période, les
    achats faits chez un autre laboratoire (biosimilaires et bioréférent).
    Formules SUMIFS sur le détail de l'onglet « Biosimilaires »."""
    if not info:
        return
    P = LABO_PARTENAIRE_BIOSIM
    p_nom = P.capitalize()
    lignes, trimestres = info["lignes"], info["trimestres"]
    produits_p = defaultdict(set)
    for l in lignes:
        if l["laboratoire"] == P:
            produits_p[l["molecule"]].add(l["designation"])
    # Fuite comptée seulement sur les périodes où la substitution était autorisée
    molecules = sorted(m for m in produits_p if substitution_biosim(m)[0] is not None)
    fuites = sorted({(l["molecule"], l["statut"], l["laboratoire"], l["designation"], cle_cip13(l["cip13"]))
                     for l in lignes if l["molecule"] in molecules and l["laboratoire"] != P
                     and l["substituable"] == "Oui"})
    ws = wb.create_sheet(f"Fuite biosimilaires {p_nom}")
    ws["A1"] = f"Fuite biosimilaires — molécules disponibles chez {p_nom}, achetées chez un autre laboratoire"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = (f"Molécule « disponible chez {p_nom} » = au moins un produit {p_nom} de cette molécule acheté "
                "sur la période (relevé OCP ou factures directes) : une molécule dont aucun produit "
                f"{p_nom} n'a été acheté n'apparaît pas ici. Bioréférents compris. Montants en CA brut "
                "(prix avant remise), repris de l'onglet « Biosimilaires », comptés UNIQUEMENT sur les "
                "périodes où la substitution par le pharmacien était autorisée (colonne « Substituable "
                "depuis » ; « — » dans le détail = période non substituable).")
    ws["A2"].font = SUBTITLE_FONT
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("A2:J2")
    ws.row_dimensions[2].height = 44
    B = "'Biosimilaires'!"
    f0, f1 = info["first_det"], info["last_det"]
    rb = lambda c: f"{B}${c}${f0}:${c}${f1}"
    R_MOL, R_STAT, R_LAB, R_CIP, R_TRIM, R_QTE = rb("A"), rb("B"), rb("C"), rb("E"), rb("F"), rb("G")
    R_BRUT, R_REM, R_SUB = rb("I"), rb("J"), rb("M")
    SUB = f',{R_SUB},"Oui"'

    # 1. Synthèse par molécule — colonnes alignées sur le détail (2.) pour
    # que les colonnes de texte larges tombent au même endroit.
    h1 = 5
    _titre_section(ws, h1 - 1, "1. Synthèse par molécule (période substituable)", 9, ROUGE_FUITE)
    hdr = ["Molécule", "Laboratoires concernés", f"Produits {p_nom} achetés", "CA brut molécule (€)",
           f"CA brut {p_nom} (€)", f"CA brut hors {p_nom} — fuite (€)", "Part de la fuite",
           f"Qté hors {p_nom}", "Substituable depuis"]
    for i, h in enumerate(hdr, start=1):
        ws.cell(row=h1, column=i, value=h).alignment = Alignment(horizontal="center", vertical="center",
                                                                  wrap_text=True)
    style_header_row(ws, h1, len(hdr))
    ws.row_dimensions[h1].height = 34
    for k, mol in enumerate(molecules):
        row = h1 + 1 + k
        m = f"{R_MOL},$A{row}"
        labs = sorted({f[2] for f in fuites if f[0] == mol})
        ws.cell(row=row, column=1, value=mol)
        ws.cell(row=row, column=2, value=", ".join(labs) if labs else "— (aucune fuite)")
        ws.cell(row=row, column=3, value="\n".join(sorted(produits_p[mol])))
        ws.cell(row=row, column=4, value=f"=SUMIFS({R_BRUT},{m}{SUB})")
        ws.cell(row=row, column=5, value=f'=SUMIFS({R_BRUT},{m},{R_LAB},"{P}"{SUB})')
        ws.cell(row=row, column=6, value=f"=D{row}-E{row}")
        ws.cell(row=row, column=8, value=f'=SUMIFS({R_QTE},{m},{R_LAB},"<>{P}"{SUB})')
        ws.cell(row=row, column=9, value=substitution_biosim(mol)[1])
    t1 = h1 + 1 + len(molecules)
    ws.cell(row=t1, column=1, value="TOTAL")
    for c in (4, 5, 6, 8):
        L = get_column_letter(c)
        ws.cell(row=t1, column=c, value=f"=SUM({L}{h1 + 1}:{L}{t1 - 1})")
    for row in range(h1 + 1, t1 + 1):
        ws.cell(row=row, column=7, value=f"=IFERROR(F{row}/D{row},0)")
    _mise_en_forme_tableau(ws, h1 + 1, t1, len(hdr), {4, 5, 6}, {7})
    ws.row_dimensions[h1].height = 44
    for r in range(h1 + 1, t1):
        for c in range(1, len(hdr) + 1):
            ws.cell(row=r, column=c).alignment = Alignment(wrap_text=(c in (2, 3, 9)), vertical="center")
        ws.cell(row=r, column=3).font = Font(name=FONT_NAME, size=9, color=TEAL)
        ws.cell(row=r, column=9).font = Font(name=FONT_NAME, size=9, color="595959")
        ws.cell(row=r, column=6).font = Font(name=FONT_NAME, size=10, bold=True, color=ROUGE_FUITE)
    _teinter_colonne(ws, 5, h1 + 1, t1 - 1, TEAL_CLAIR)
    _teinter_colonne(ws, 6, h1 + 1, t1 - 1, ROUGE_CLAIR)
    _barre(ws, f"G{h1 + 1}:G{t1}", "F8696B")

    # 2. Détail des achats hors partenaire
    h2 = t1 + 4
    nT = len(trimestres)
    ncol = 5 + nT + 4
    _titre_section(ws, h2 - 1, f"2. Détail des achats hors {p_nom}, par produit (bioréférents en gris)",
                   ncol, ROUGE_FUITE)
    hdr2 = (["Molécule", "Laboratoire", "Désignation", "Statut", "CIP13"]
            + [f"CA brut {t}" for t in trimestres] + ["Qté", "CA brut (€)", "Remise (€)", "CA remisé (€)"])
    for i, h in enumerate(hdr2, start=1):
        ws.cell(row=h2, column=i, value=h).alignment = Alignment(horizontal="center", vertical="center",
                                                                  wrap_text=True)
    style_header_row(ws, h2, len(hdr2))
    ws.row_dimensions[h2].height = 32
    cQ, cB, cR, cN = 6 + nT, 7 + nT, 8 + nT, 9 + nT
    row = h2
    sous_totaux = []
    for mol in molecules:
        prods = [f for f in fuites if f[0] == mol]
        if not prods:
            continue
        debut = row + 1
        for (_, statut, lab, desig, cip) in prods:
            row += 1
            crit = f"{R_CIP},$E{row},{R_LAB},$B{row}{SUB}"
            vals = [mol, lab, desig, statut, cip]
            for c, v in enumerate(vals, start=1):
                ws.cell(row=row, column=c, value=v)
            for j, t in enumerate(trimestres):
                if periode_substituable(mol, t):
                    ws.cell(row=row, column=6 + j, value=f'=SUMIFS({R_BRUT},{crit},{R_TRIM},"{t}")')
                else:
                    ws.cell(row=row, column=6 + j, value="—")
            ws.cell(row=row, column=cQ, value=f"=SUMIFS({R_QTE},{crit})")
            ws.cell(row=row, column=cB, value=f"=SUMIFS({R_BRUT},{crit})")
            ws.cell(row=row, column=cR, value=f"=SUMIFS({R_REM},{crit})")
            ws.cell(row=row, column=cN, value=f"={get_column_letter(cB)}{row}-{get_column_letter(cR)}{row}")
            for c in range(1, len(hdr2) + 1):
                cell = ws.cell(row=row, column=c)
                cell.font = Font(name=FONT_NAME, size=10, italic=(statut == "Bioréférent"),
                                 color="7F7F7F" if statut == "Bioréférent" else "000000")
                cell.border = THIN_BORDER
                if c >= 6 and c != cQ:
                    cell.number_format = EUR_FMT
            for c in (2, 3):
                ws.cell(row=row, column=c).alignment = Alignment(wrap_text=True, vertical="center")
            for j, t in enumerate(trimestres):
                if not periode_substituable(mol, t):
                    cell = ws.cell(row=row, column=6 + j)
                    cell.alignment = Alignment(horizontal="center")
                    cell.font = Font(name=FONT_NAME, size=9, italic=True, color="A6A6A6")
                    cell.fill = PatternFill("solid", start_color=GRIS_CLAIR, end_color=GRIS_CLAIR)
        row += 1
        sous_totaux.append(row)
        ws.cell(row=row, column=1, value=f"Total {mol}")
        for c in list(range(6, 6 + nT)) + [cQ, cB, cR, cN]:
            L = get_column_letter(c)
            ws.cell(row=row, column=c, value=f"=SUM({L}{debut}:{L}{row - 1})")
        for c in range(1, len(hdr2) + 1):
            cell = ws.cell(row=row, column=c)
            cell.font, cell.fill, cell.border = BOLD_FONT, SUBTOTAL_FILL, THIN_BORDER
            if c >= 6 and c != cQ:
                cell.number_format = EUR_FMT
    tot = row + 1
    ws.cell(row=tot, column=1, value="TOTAL FUITE")
    for c in list(range(6, 6 + nT)) + [cQ, cB, cR, cN]:
        L = get_column_letter(c)
        ws.cell(row=tot, column=c, value=("=" + "+".join(f"{L}{r}" for r in sous_totaux)) if sous_totaux else 0)
    for c in range(1, len(hdr2) + 1):
        cell = ws.cell(row=tot, column=c)
        cell.font = Font(name=FONT_NAME, bold=True, size=10, color=ROUGE_FUITE)
        cell.fill, cell.border = TOTAL_FILL, THIN_BORDER
        if c >= 6 and c != cQ:
            cell.number_format = EUR_FMT
    autosize(ws, {"A": 22, "B": 26, "C": 36, "D": 15, "E": 16, "F": 15, "G": 14, "H": 14,
                  **{get_column_letter(c): 14 for c in range(9, ncol + 1)},
                  "I": max(22, 14)})
    ws.freeze_panes = f"B{h1 + 1}"


# ---------------------------------------------------------------------------
# Onglet « Simulation remise » (demandes pharmacien du 04/12 et du 08/12/2026)
# ---------------------------------------------------------------------------
# Pour un génériqueur au choix :
#   - la remise promise sur l'assiette (taux et/ou montant annoncé) ;
#   - une liste d'exclusions de l'assiette (jusqu'à NB_LIGNES_EXCLUSION
#     molécules ou CIP13), chaque référence avec son taux convenu (0 %, 2,5 %
#     sur facture, ou taux de remontée réduit), et le CA brut de cette liste
#     ligne par ligne et mois par mois.
# Tout est en formules sur 'Détail lignes' : changer un paramètre dans Excel
# recalcule l'onglet, sans relancer l'analyse.

# Mots de sel / d'hydratation retirés du nom de molécule (les sels entre
# parenthèses sont retirés par ailleurs).
MOTS_SELS = {
    "CHLORHYDRATE", "DICHLORHYDRATE", "MAGNESIQUE", "SODIQUE", "CALCIQUE", "POTASSIQUE",
    "MONOSODIQUE", "DISODIQUE", "TRIHYDRATE", "TRIHYDRATEE", "DIHYDRATE", "DIHYDRATEE",
    "MONOHYDRATE", "MONOHYDRATEE", "HEMIHYDRATE", "SESQUIHYDRATE", "HYDRATE", "HYDRATEE",
    "ANHYDRE",
}
UNITES_DOSAGE = re.compile(
    r"^(mg|g|µg|ug|mcg|ng|kg|ml|l|ui|u\.i\.|mui|%|mmol|meq|microgrammes?|milligrammes?|"
    r"grammes?|pour|cent|dose|doses|unites?|heures?|h)(/.*)?[.,;]?$", re.I)


def molecule_depuis_groupe(libelle):
    """Molécule (DCI) d'un groupe générique BDPM, sans dosage ni sel, en
    majuscules sans accents : « AMLODIPINE (BESILATE D') 5 mg - AMLOR 5 mg,
    gélule. » -> « AMLODIPINE » ; associations jointes par « + ». Sert à
    exclure une molécule tous dosages confondus (onglet Simulation remise)."""
    if not libelle:
        return ""
    substances = libelle.split(" - ")[0]
    composants = []
    for comp in re.split(r"\s\+\s?", substances):
        parties = re.split(r"[ée]quival\w*\s+[àa]\s+", comp, maxsplit=1, flags=re.I)
        for partie in reversed(parties):   # la substance « équivalente » d'abord
            partie = re.sub(r"\([^)]*\)?", " ", partie)
            mots = [w for w in partie.split()
                    if not re.match(r"^[\d,.]", w) and not UNITES_DOSAGE.match(w)
                    and _sans_accents_maj(w).strip(".,;") not in MOTS_SELS]
            nom = _sans_accents_maj(" ".join(mots)).strip(" .,;-")
            if nom:
                break
        if nom and nom not in composants:
            composants.append(nom)
    return " + ".join(composants)


def annee_de(periode):
    """'MM/AAAA' -> AAAA (int), None si période inconnue."""
    if "/" not in (periode or ""):
        return None
    try:
        return int(periode.split("/")[1])
    except ValueError:
        return None


COULEUR_SAISIE = "FFF9DB"
POLICE_SAISIE = Font(name=FONT_NAME, size=10, bold=True, color="1F4E9E")
NOTE_FONT = Font(name=FONT_NAME, italic=True, size=9, color="666666")
NB_LIGNES_EXCLUSION = 300   # lignes de la liste d'exclusion (onglet Simulation remise)
ZERO_TIRET = EUR_FMT
TOTAL_HEX = GREY_LIGHT
TOUS_DOSAGES = "Tous dosages"
ROUGE = "C00000"
IMPACT_FMT = '#,##0.00 €;[Red]-#,##0.00 €;"-"'
IMPACT_PCT = '0.0%;[Red]-0.0%;"-"'
PCT1 = '0.0%'

# Dosage d'un composant dans le libellé de groupe BDPM : « 10 mg »,
# « 50 000 UI », « 9,5 mg/24 heures », « 12,5 »...
DOSE_RE = re.compile(
    r"(?<![\w-])(\d+(?: \d{3})*(?:,\d+)?)\s*(mg|µg|microgrammes?|g|ml|ui|%|mmol)?(?![\w])"
    r"(?:\s*/\s*((?:\d+(?:,\d+)?\s*)?(?:ml|g|doses?|heures|h)\b))?", re.I)
UNITES_NORMALISEES = {"ml": "mL", "ui": "UI", "microgramme": "µg", "microgrammes": "µg"}


def dosage_depuis_groupe(libelle):
    """Dosage d'un groupe générique BDPM : « ATORVASTATINE CALCIQUE ...
    équivalant à 10 mg ATORVASTATINE - TAHOR 10 mg » -> « 10 mg » ;
    associations : « 5 mg + 160 mg + 12,5 ». Sert à restreindre une exclusion
    de molécule à un dosage (onglet Simulation remise)."""
    if not libelle:
        return ""
    doses = []
    for comp in re.split(r"\s\+\s?", libelle.split(" - ")[0]):
        parties = re.split(r"[ée]quival\w*\s+[àa]\s+", comp, maxsplit=1, flags=re.I)
        for partie in reversed(parties):
            m = DOSE_RE.search(re.sub(r"\([^)]*\)?", " ", partie))
            if m:
                nombre, unite, par = m.group(1), (m.group(2) or ""), (m.group(3) or "")
                unite = UNITES_NORMALISEES.get(unite.lower(), unite.lower()) if unite else ""
                dose = f"{nombre} {unite}".strip()
                if par:
                    par = re.sub(r"\s+", " ", par.strip())
                    dose += "/" + UNITES_NORMALISEES.get(par.lower(), par)
                doses.append(dose)
                break
    return " + ".join(doses)


def _cle_tri_dosage(dosage):
    m = re.match(r"(\d+(?: \d{3})*(?:,\d+)?)", dosage or "")
    return (float(m.group(1).replace(" ", "").replace(",", ".")) if m else 1e12, dosage)


def _saisie(cell, fmt=None):
    cell.fill = PatternFill("solid", start_color=COULEUR_SAISIE, end_color=COULEUR_SAISIE)
    cell.font = POLICE_SAISIE
    cell.border = THIN_BORDER
    if fmt:
        cell.number_format = fmt


def _cellule(ws, ref, valeur=None, fmt=None, font=None, fill=None, bordure=True, align=None):
    c = ws[ref]
    if valeur is not None:
        c.value = valeur
    c.font = font or NORMAL_FONT
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = PatternFill("solid", start_color=fill, end_color=fill)
    if bordure:
        c.border = THIN_BORDER
    if align:
        c.alignment = align
    return c


def _entetes(ws, row, titres, hauteur=44):
    for i, h in enumerate(titres, start=1):
        ws.cell(row=row, column=i, value=h).alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True)
    style_header_row(ws, row, len(titres))
    ws.row_dimensions[row].height = hauteur


def _note(ws, row, texte, hauteur=None, ncols=9):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=texte)
    c.font = NOTE_FONT
    c.alignment = Alignment(wrap_text=True, vertical="top")
    if hauteur:
        ws.row_dimensions[row].height = hauteur


def build_sheet_simulation_remise(wb, all_rows, n_detail):
    """Onglet de simulation : remise promise par un génériqueur et liste
    d'exclusions de l'assiette (molécule tous dosages ou un dosage, ou CIP13),
    chaque référence avec son propre taux (0 %, 2,5 % sur facture, taux de
    remontée réduit...). CA brut de la liste extrait ligne par ligne et mois
    par mois. Tout est en formules sur 'Détail lignes' ; les cellules jaunes
    sont à saisir. Remplit aussi la colonne AC de 'Détail lignes' (ligne de
    facture couverte ou non par la liste)."""
    from openpyxl.worksheet.datavalidation import DataValidation

    ws = wb.create_sheet("Simulation remise")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Simulation de remise génériqueur et liste d'exclusions"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = ("Cellules jaunes à saisir, tout le reste se recalcule. Assiette = génériques du répertoire, "
                "remboursables, du génériqueur choisi, tous canaux, hors références déjà exclues des assiettes "
                "Biogaran et EG (même définition que les onglets Assiette remise).")
    ws["A2"].font = SUBTITLE_FONT

    # ----- Listes (onglet masqué) -------------------------------------------
    li = wb.create_sheet("Listes")
    rep = [r for r in all_rows if r.get("est_genericqueur") and r.get("type_medicament") == "Générique (répertoire)"]
    dosages = defaultdict(set)
    for r in rep:
        if r.get("molecule"):
            dosages[r["molecule"]].add(r.get("dosage") or "")
    molecules = sorted(dosages)
    labos = sorted({r["genericqueur"] for r in rep})
    tous_labos = sorted({r["genericqueur"] for r in all_rows if r.get("est_genericqueur") and r.get("genericqueur")
                         and not r["genericqueur"].startswith(("__", "À CLASSIFIER"))})
    mois_par_annee = defaultdict(set)
    for r in all_rows:
        a = annee_de(r.get("periode"))
        if a:
            mois_par_annee[a].add(r["periode"])
    annees = sorted(mois_par_annee)
    for col, titre in (("A", "Molécules"), ("C", "Génériqueurs (répertoire)"), ("E", "Année"),
                       ("F", "Mois couverts"), ("G", "Molécule"), ("H", "Dosage"), ("J", "Génériqueurs")):
        li[f"{col}1"] = titre
    for i, m in enumerate(molecules, start=2):
        li.cell(row=i, column=1, value=m)
    for i, l in enumerate(labos, start=2):
        li.cell(row=i, column=3, value=l)
    for i, l in enumerate(tous_labos, start=2):
        li.cell(row=i, column=10, value=l)
    for i, a in enumerate(annees, start=2):
        li.cell(row=i, column=5, value=a)
        li.cell(row=i, column=6, value=len(mois_par_annee[a]))
    li.cell(row=len(annees) + 2, column=5, value="Toutes")
    li.cell(row=len(annees) + 2, column=6,
            value=len(set().union(*mois_par_annee.values())) if annees else 12)
    row = 2
    for m in molecules:   # bloc contigu par molécule : « Tous dosages » puis chaque dosage
        for d in [TOUS_DOSAGES] + sorted((d for d in dosages[m] if d), key=_cle_tri_dosage):
            li.cell(row=row, column=7, value=m)
            li.cell(row=row, column=8, value=d)
            row += 1
    fin_dos = max(2, row - 1)
    fin_mol, fin_lab, fin_an = max(2, len(molecules) + 1), max(2, len(labos) + 1), len(annees) + 2
    li.sheet_state = "hidden"

    # ----- Plages de 'Détail lignes' -----------------------------------------
    D = "'Détail lignes'"
    rg = lambda c: f"{D}!${c}$2:${c}${n_detail}"
    PER, CIP, LIB, LAB, TYP, REM, CA, RMS, EXB, EXE, MOL, ANN, DOS, LST = (
        rg(c) for c in ("A", "B", "C", "D", "F", "H", "L", "N", "S", "U", "Y", "Z", "AA", "AC"))
    base = (f'{LAB},$B$5,{TYP},"Générique (répertoire)",{REM},"<>{NON_REMBOURSE}",'
            f'{EXB},"{EXCL_NON}",{EXE},"{EXCL_NON}",{ANN},$N$5')
    periodes = sorted({r["periode"] for r in all_rows if annee_de(r.get("periode"))}, key=periode_sort_key)

    # ----- Disposition ----------------------------------------------------------
    R_DET = 16                                   # détail du calcul : R_DET .. R_DET + 7
    rm = R_DET + 10                              # CA brut de la liste par mois
    m1 = rm + 2
    mt = m1 + len(periodes)                      # total mensuel
    rx = mt + 3                                  # liste d'exclusions
    tx = rx + 3                                  # ligne TOTAL, au-dessus de la liste
    p1 = tx + 1
    pn = p1 + NB_LIGNES_EXCLUSION - 1
    ASS, PROM_SANS, PROM_AVEC = f"$B${R_DET}", f"$B${R_DET + 2}", f"$C${R_DET + 2}"
    TAUX, MOIS = "$B$6", "$F$6"

    # ----- 1. Paramètres -------------------------------------------------------
    _titre_section(ws, 4, "PARAMÈTRES", 12)
    for r_, lib in ((5, "Génériqueur"), (6, "Remise promise sur l'assiette"),
                    (7, "Montant de remise annoncé par le labo (€)")):
        _cellule(ws, f"A{r_}", lib, font=BOLD_FONT, bordure=False)
    for r_, lib in ((5, "Année analysée"), (6, "Mois couverts par les factures"),
                    (7, "Taux correspondant au montant annoncé")):
        ws.merge_cells(f"D{r_}:E{r_}")
        _cellule(ws, f"D{r_}", lib, font=BOLD_FONT, bordure=False)
    ws["B5"] = "BIOGARAN" if "BIOGARAN" in labos else (labos[0] if labos else "")
    _saisie(ws["B5"])
    ws["B6"] = PLAFOND_REMISE_GENERIQUES
    _saisie(ws["B6"], PCT1)
    ws["B6"].font = Font(name=FONT_NAME, size=12, bold=True, color="1F4E9E")
    _saisie(ws["B7"], EUR_FMT)
    ws["F5"] = annees[-1] if annees else "Toutes"
    _saisie(ws["F5"], "0")
    ws["F6"] = f"=IFERROR(VLOOKUP(F5,Listes!$E$2:$F${fin_an},2,FALSE),12)"
    _saisie(ws["F6"], "0")
    _cellule(ws, "F7", f'=IF(B7="","",IFERROR(B7/{ASS},""))', PCT1)
    ws["N5"] = '=IF(F5="Toutes","<>",F5)'   # critère année (colonne technique masquée)
    _note(ws, 8, "Remise promise : 40 % par défaut (plafond légal), à remplacer par le taux annoncé. "
                 "Montant annoncé : facultatif, pour comparer avec le calcul. Mois couverts : sert à "
                 "ramener les montants sur 12 mois.", 26, ncols=12)

    # ----- 2. Synthèse ---------------------------------------------------------
    _titre_section(ws, 10, "SYNTHÈSE", 12)
    kpis = [
        ("A", "A", "Assiette de remise", f"={ASS}", EUR_FMT, NAVY),
        ("B", "C", "CA brut de la liste d'exclusion", f"=D{tx}", EUR_FMT, NAVY),
        ("D", "E", "Remise promise sans exclusion", f"={PROM_SANS}", EUR_FMT, NAVY),
        ("F", "G", "Impact de la liste d'exclusion (€)", f"=K{tx}", IMPACT_FMT, ROUGE),
        ("H", "I", "Remise promise avec exclusions", f"={PROM_AVEC}", EUR_FMT, "1F6F43"),
    ]
    for c1, c2, lib, f, fmt, couleur in kpis:
        if c1 != c2:
            ws.merge_cells(f"{c1}11:{c2}11")
            ws.merge_cells(f"{c1}12:{c2}12")
        t = ws[f"{c1}11"]
        t.value = lib
        t.font = Font(name=FONT_NAME, size=9, bold=True, color="FFFFFF")
        t.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        v = ws[f"{c1}12"]
        v.value, v.number_format = f, fmt
        v.font = Font(name=FONT_NAME, size=15, bold=True, color=couleur)
        v.alignment = Alignment(horizontal="center", vertical="center")
        for col in range(ord(c1) - 64, ord(c2) - 63):
            ws.cell(row=11, column=col).fill = PatternFill("solid", start_color=couleur, end_color=couleur)
            ws.cell(row=12, column=col).fill = PatternFill("solid", start_color="F4F6FA", end_color="F4F6FA")
            ws.cell(row=11, column=col).border = THIN_BORDER
            ws.cell(row=12, column=col).border = THIN_BORDER
    ws.row_dimensions[11].height = 28
    ws.row_dimensions[12].height = 34

    # ----- 3. Détail du calcul ---------------------------------------------------
    r0 = R_DET - 2
    _titre_section(ws, r0, "DÉTAIL DU CALCUL", 12)
    _entetes(ws, r0 + 1, ["", "Sans exclusion", "Avec exclusions", "Écart"], hauteur=20)
    lignes = [
        ("Assiette de remise (€)", f"=SUMIFS({CA},{base})", f"=B{R_DET}", EUR_FMT),
        ("dont CA brut de la liste d'exclusion (€)", "=0", f"=D{tx}", EUR_FMT),
        ("Remise promise (€)", f"=B{R_DET}*{TAUX}", f"=(B{R_DET}-D{tx})*{TAUX}+I{tx}", EUR_FMT),
        ("Taux de remise effectif sur l'assiette", f"=IFERROR(B{R_DET + 2}/B{R_DET},0)",
         f"=IFERROR(C{R_DET + 2}/B{R_DET},0)", PCT1),
        ("Remise déjà facturée (€)", f"=SUMIFS({RMS},{base})", f"=B{R_DET + 4}", EUR_FMT),
        ("Complément à percevoir (€)", f"=MAX(0,B{R_DET + 2}-B{R_DET + 4})",
         f"=MAX(0,C{R_DET + 2}-C{R_DET + 4})", EUR_FMT),
        ("Écart avec le montant annoncé par le labo (€)", f'=IF($B$7="","",B{R_DET + 2}-$B$7)',
         f'=IF($B$7="","",C{R_DET + 2}-$B$7)', IMPACT_FMT),
        ("Remise promise ramenée sur 12 mois (€)", f"=IFERROR(B{R_DET + 2}*12/{MOIS},0)",
         f"=IFERROR(C{R_DET + 2}*12/{MOIS},0)", EUR_FMT),
    ]
    for i, (lib, fb, fc, fmt) in enumerate(lignes):
        r_ = R_DET + i
        gras = i in (0, 2, 5)
        _cellule(ws, f"A{r_}", lib, font=BOLD_FONT if gras else NORMAL_FONT)
        _cellule(ws, f"B{r_}", fb, fmt, BOLD_FONT if gras else NORMAL_FONT)
        _cellule(ws, f"C{r_}", fc, fmt, BOLD_FONT if gras else NORMAL_FONT)
        _cellule(ws, f"D{r_}", f'=IF(OR(B{r_}="",C{r_}=""),"",C{r_}-B{r_})',
                 IMPACT_PCT if fmt == PCT1 else IMPACT_FMT, BOLD_FONT if gras else NORMAL_FONT)
    _note(ws, R_DET + len(lignes), (
        "Avec exclusions : les références de la liste sortent de l'assiette au taux promis et rapportent "
        "seulement la remise convenue pour elles (colonne I de la liste). Complément à percevoir = remise "
        "promise − remise déjà facturée sur toutes les lignes de l'assiette. Écart positif avec le montant "
        "annoncé = le calcul donne plus que l'annonce du labo."), 38, ncols=12)

    # ----- 4. CA brut de la liste, mois par mois ---------------------------------
    _titre_section(ws, rm, "LISTE D'EXCLUSION : CA BRUT MOIS PAR MOIS (génériqueur et année choisis)", 12)
    _entetes(ws, rm + 1, ["Mois", "CA brut de la liste (€)", "Remise facturée sur la liste (€)",
                          "Taux facturé", "Assiette du mois (€)", "Part de l'assiette"], hauteur=32)
    for i, per in enumerate(periodes):
        r_ = m1 + i
        _cellule(ws, f"A{r_}", per, align=Alignment(horizontal="center"))
        _cellule(ws, f"B{r_}", f'=SUMIFS({CA},{base},{PER},$A{r_},{LST},"Oui")', ZERO_TIRET)
        _cellule(ws, f"C{r_}", f'=SUMIFS({RMS},{base},{PER},$A{r_},{LST},"Oui")', ZERO_TIRET)
        _cellule(ws, f"D{r_}", f'=IFERROR(C{r_}/B{r_},"")', PCT1)
        _cellule(ws, f"E{r_}", f"=SUMIFS({CA},{base},{PER},$A{r_})", ZERO_TIRET)
        _cellule(ws, f"F{r_}", f'=IFERROR(B{r_}/E{r_},"")', PCT1)
    _cellule(ws, f"A{mt}", "TOTAL", font=BOLD_FONT, fill=TOTAL_HEX)
    if periodes:
        for c in "BCE":
            _cellule(ws, f"{c}{mt}", f"=SUM({c}{m1}:{c}{mt - 1})", EUR_FMT, BOLD_FONT,
                     TOTAL_HEX)
    _cellule(ws, f"D{mt}", f'=IFERROR(C{mt}/B{mt},"")', PCT1, BOLD_FONT, TOTAL_HEX)
    _cellule(ws, f"F{mt}", f'=IFERROR(B{mt}/E{mt},"")', PCT1, BOLD_FONT, TOTAL_HEX)
    _note(ws, mt + 1, "Une ligne de facture couverte par plusieurs références de la liste n'est comptée qu'une "
                      "fois ici. Le détail ligne à ligne est filtrable dans 'Détail lignes', colonne AC "
                      "« Liste d'exclusion (Simulation remise) ».", 26, ncols=12)

    # ----- 5. Liste d'exclusion --------------------------------------------------
    _titre_section(ws, rx, f"LISTE D'EXCLUSION DE L'ASSIETTE ({NB_LIGNES_EXCLUSION} LIGNES DISPONIBLES)", 12)
    _note(ws, rx + 1, (
        "Colonne A : taper une molécule (premières lettres puis choix dans la liste) ou un CIP13 ; une liste "
        "reçue du labo peut être collée d'un bloc (molécules ou CIP13 en A, dosages éventuels en B, taux en H). "
        "Dosage vide = tous dosages. Taux convenu (H) = remise totale sur ces lignes, facture comprise : 0 %, "
        "2,5 %, ou le taux de remontée réduit ; vide = pas de remontée, seule la remise facturée est retenue. "
        "Ne pas saisir une molécule et l'un de ses CIP13 : la même ligne serait comptée deux fois."), 52, ncols=12)
    _entetes(ws, rx + 2, ["Molécule ou CIP13", "Dosage", "Désignation trouvée", "CA brut (€)",
                          "Part de l'assiette", "Remise facturée (€)", "Taux facturé",
                          "Taux convenu (facture comprise)", "Remise attendue (€)",
                          "Complément à percevoir (€)", "Impact vs remise promise (€)",
                          "Impact (% de la remise promise)"], hauteur=48)
    ws.cell(row=tx, column=1, value="TOTAL — liste d'exclusion")
    for c in "DFIJK":
        ws[f"{c}{tx}"] = f"=SUM({c}{p1}:{c}{pn})"
    ws[f"E{tx}"] = f"=IFERROR(D{tx}/{ASS},0)"
    ws[f"G{tx}"] = f"=IFERROR(F{tx}/D{tx},0)"
    ws[f"H{tx}"] = f"=IFERROR(I{tx}/D{tx},0)"
    ws[f"L{tx}"] = f"=IFERROR(K{tx}/{PROM_SANS},0)"
    for c in range(1, 13):
        cell = ws.cell(row=tx, column=c)
        cell.font, cell.fill, cell.border = BOLD_FONT, TOTAL_FILL, THIN_BORDER
    for c, fmt in (("D", EUR_FMT), ("E", PCT1), ("F", EUR_FMT), ("G", PCT1), ("H", PCT1), ("I", EUR_FMT),
                   ("J", EUR_FMT), ("K", IMPACT_FMT), ("L", IMPACT_PCT)):
        ws[f"{c}{tx}"].number_format = fmt
    ws.row_dimensions[tx].height = 20

    for r_ in range(p1, pn + 1):
        k, n = f"$N{r_}", f"$O{r_}"

        def selon(fonction, somme=""):
            return (f'IF({k}="CIP",{fonction}({somme}{base},{CIP},$A{r_}),'
                    f'IF({k}="MOL",{fonction}({somme}{base},{MOL},$A{r_}),'
                    f'{fonction}({somme}{base},{MOL},$A{r_},{DOS},$B{r_})))')
        _saisie(ws.cell(row=r_, column=1))
        _saisie(ws.cell(row=r_, column=2))
        ws[f"C{r_}"] = (
            f'=IF({k}="","",IF({k}="CIP",IFERROR(INDEX({LIB},MATCH($A{r_}&"",{CIP},0)),"CIP absent des factures"),'
            f'IF(COUNTIF(Listes!$A$2:$A${fin_mol},$A{r_})=0,"Molécule absente des achats du répertoire",'
            f'IF({n}=0,"Aucun achat sur l\'assiette",{n}&" ligne(s) de facture"))))')
        ws[f"D{r_}"] = f'=IF({k}="","",{selon("SUMIFS", CA + ",")})'
        ws[f"E{r_}"] = f'=IF({k}="","",IFERROR(D{r_}/{ASS},0))'
        ws[f"F{r_}"] = f'=IF({k}="","",{selon("SUMIFS", RMS + ",")})'
        ws[f"G{r_}"] = f'=IF({k}="","",IFERROR(F{r_}/D{r_},0))'
        _saisie(ws.cell(row=r_, column=8), PCT1)
        ws[f"I{r_}"] = f'=IF({k}="","",IF(H{r_}="",F{r_},D{r_}*H{r_}))'
        ws[f"J{r_}"] = f'=IF({k}="","",MAX(0,I{r_}-F{r_}))'
        ws[f"K{r_}"] = f'=IF({k}="","",I{r_}-D{r_}*{TAUX})'
        ws[f"L{r_}"] = f'=IF({k}="","",IFERROR(K{r_}/{PROM_SANS},0))'
        ws[f"N{r_}"] = (f'=IF(A{r_}="","",IF(AND(LEN(A{r_})=13,ISNUMBER(--A{r_})),"CIP",'
                        f'IF(OR(B{r_}="",B{r_}="{TOUS_DOSAGES}"),"MOL","DOS")))')
        ws[f"O{r_}"] = f'=IF({k}="","",{selon("COUNTIFS")})'
        for c, fmt in (("C", None), ("D", EUR_FMT), ("E", PCT1), ("F", EUR_FMT), ("G", PCT1),
                       ("I", EUR_FMT), ("J", EUR_FMT), ("K", IMPACT_FMT), ("L", IMPACT_PCT)):
            _cellule(ws, f"{c}{r_}", fmt=fmt)
        ws[f"D{r_}"].font = BOLD_FONT

    # ----- Colonne AC de 'Détail lignes' : ligne couverte par la liste ? ----------
    S = "'Simulation remise'"
    SA, SB, SN = (f"{S}!${c}${p1}:${c}${pn}" for c in ("A", "B", "N"))
    det = wb["Détail lignes"]
    for i in range(2, n_detail + 1):
        det[f"AC{i}"] = (f'=IF(OR(COUNTIFS({SA},$B{i},{SN},"CIP")>0,'
                         f'AND($Y{i}<>"",COUNTIFS({SA},$Y{i},{SN},"MOL")>0),'
                         f'AND($Y{i}<>"",COUNTIFS({SA},$Y{i},{SB},$AA{i},{SN},"DOS")>0)),"Oui","Non")')
        det[f"AC{i}"].font = NORMAL_FONT

    # ----- Validations et mise en page ------------------------------------------
    dv_mol = DataValidation(type="list", formula1=f"=Listes!$A$2:$A${fin_mol}", allow_blank=True,
                            showErrorMessage=False)
    dv_mol.add(f"A{p1}:A{pn}")
    # Formule relative à la première cellule de la plage : chaque ligne propose
    # les dosages de sa propre molécule.
    dv_dos = DataValidation(
        type="list", allow_blank=True, showErrorMessage=False,
        formula1=(f"OFFSET(Listes!$H$1,MATCH($A{p1},Listes!$G$1:$G${fin_dos},0)-1,0,"
                  f"MAX(1,COUNTIF(Listes!$G$1:$G${fin_dos},$A{p1})),1)"))
    dv_dos.add(f"B{p1}:B{pn}")
    dv_lab = DataValidation(type="list", formula1=f"=Listes!$C$2:$C${fin_lab}", allow_blank=False)
    dv_lab.add("B5")
    dv_an = DataValidation(type="list", formula1=f"=Listes!$E$2:$E${fin_an}", allow_blank=False)
    dv_an.add("F5")
    dv_pct = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=True,
                            error="Saisir un pourcentage entre 0 % et 100 %.", errorTitle="Taux")
    dv_pct.add("B6")
    dv_pct.add(f"H{p1}:H{pn}")
    for dv in (dv_mol, dv_dos, dv_lab, dv_an, dv_pct):
        ws.add_data_validation(dv)

    autosize(ws, {"A": 38, "B": 16, "C": 30, "D": 15, "E": 15, "F": 15, "G": 13, "H": 15, "I": 15,
                  "J": 15, "K": 16, "L": 15})
    for c in ("N", "O"):
        ws.column_dimensions[c].hidden = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return ws


# ---------------------------------------------------------------------------
# Onglet « Hybrides » (demande pharmacien du 08/12/2026)
# ---------------------------------------------------------------------------
# Hybrides = spécialités inscrites au registre ANSM des groupes hybrides avec
# le rôle H ; la référence (rôle R) est le princeps du groupe. Une liste de
# molécules hybrides devrait être remontée par un génériqueur à un taux défini :
# l'onglet liste chaque groupe hybride acheté, permet de le retenir ou non dans
# cette liste, avec le taux général ou un taux propre, et chiffre la remise
# attendue, le complément à percevoir et la remise si tous les hybrides du
# groupe étaient achetés chez ce génériqueur.

def build_sheet_hybrides(wb, all_rows, n_detail):
    from openpyxl.worksheet.datavalidation import DataValidation

    hyb = [r for r in all_rows if r.get("groupe_hybride") and r.get("hybride_role") in ("R", "H")]
    groupes = sorted({r["groupe_hybride"] for r in hyb}, key=_sans_accents_maj)
    labos = sorted({r["genericqueur"] for r in hyb
                    if r["hybride_role"] == "H" and r.get("est_genericqueur") and r.get("genericqueur")})
    mois_par_annee = defaultdict(set)
    for r in all_rows:
        a = annee_de(r.get("periode"))
        if a:
            mois_par_annee[a].add(r["periode"])
    annees = sorted(mois_par_annee)
    n_lab = sum(1 for _ in wb["Listes"].iter_rows(min_col=10, max_col=10, min_row=2, values_only=True) if _[0])

    ws = wb.create_sheet("Hybrides")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Hybrides : liste, CA et remise remontée"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = ("Hybrides = spécialités du registre ANSM des groupes hybrides (rôle H) ; référence = princeps du "
                "groupe (rôle R). Tous canaux, remboursés ou non. Cellules jaunes à saisir.")
    ws["A2"].font = SUBTITLE_FONT

    D = "'Détail lignes'"
    rg = lambda c: f"{D}!${c}$2:${c}${n_detail}"
    LAB, CA, RMS, ROLE, ANN, GRP = (rg(c) for c in ("D", "L", "N", "Q", "Z", "AB"))
    AN = "$N$5"

    # ----- Disposition -------------------------------------------------------
    rl = 13                              # liste des groupes hybrides
    gt = rl + 3                          # total au-dessus de la liste
    g1 = gt + 1
    gn = g1 + max(1, len(groupes)) - 1
    rb = gn + 3                          # par laboratoire
    b1 = rb + 2

    # ----- Paramètres ----------------------------------------------------------
    _titre_section(ws, 4, "PARAMÈTRES", 13)
    _cellule(ws, "A5", "Génériqueur", font=BOLD_FONT, bordure=False)
    _cellule(ws, "A6", "Taux convenu sur les hybrides retenus", font=BOLD_FONT, bordure=False)
    for r_, lib in ((5, "Année analysée"), (6, "Mois couverts par les factures")):
        ws.merge_cells(f"D{r_}:E{r_}")
        _cellule(ws, f"D{r_}", lib, font=BOLD_FONT, bordure=False)
    ws["B5"] = "BIOGARAN" if "BIOGARAN" in labos or not labos else labos[0]
    _saisie(ws["B5"])
    _saisie(ws["B6"], PCT1)
    ws["F5"] = annees[-1] if annees else "Toutes"
    _saisie(ws["F5"], "0")
    ws["F6"] = f"=IFERROR(VLOOKUP(F5,Listes!$E$2:$F${len(annees) + 2},2,FALSE),12)"
    _saisie(ws["F6"], "0")
    ws["N5"] = '=IF(F5="Toutes","<>",F5)'
    _note(ws, 7, "Taux convenu = remise totale sur ces lignes, facture comprise, appliqué à tous les groupes "
                 "retenus (colonne B) sauf taux propre (colonne C). Vide : pas de remontée, seule la remise "
                 "facturée est retenue.", 26, ncols=13)

    # ----- Synthèse ------------------------------------------------------------
    _titre_section(ws, 9, "SYNTHÈSE", 13)
    kpis = [
        ("A", "A", "CA hybrides, tous laboratoires", f"=D{gt}+J{gt}", EUR_FMT, NAVY),
        ("B", "C", "dont génériqueur choisi", f"=D{gt}", EUR_FMT, NAVY),
        ("D", "E", "Part du génériqueur", f"=K{gt}", PCT1, NAVY),
        ("F", "G", "Complément à percevoir (€)", f"=I{gt}", EUR_FMT, "1F6F43"),
        ("H", "I", "Remise si tous les hybrides retenus chez le génériqueur", f"=M{gt}", EUR_FMT, "1F6F43"),
    ]
    for c1, c2, lib, f, fmt, couleur in kpis:
        if c1 != c2:
            ws.merge_cells(f"{c1}10:{c2}10")
            ws.merge_cells(f"{c1}11:{c2}11")
        t = ws[f"{c1}10"]
        t.value = lib
        t.font = Font(name=FONT_NAME, size=9, bold=True, color="FFFFFF")
        t.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        v = ws[f"{c1}11"]
        v.value, v.number_format = f, fmt
        v.font = Font(name=FONT_NAME, size=15, bold=True, color=couleur)
        v.alignment = Alignment(horizontal="center", vertical="center")
        for col in range(ord(c1) - 64, ord(c2) - 63):
            ws.cell(row=10, column=col).fill = PatternFill("solid", start_color=couleur, end_color=couleur)
            ws.cell(row=11, column=col).fill = PatternFill("solid", start_color="F4F6FA", end_color="F4F6FA")
            ws.cell(row=10, column=col).border = THIN_BORDER
            ws.cell(row=11, column=col).border = THIN_BORDER
    ws.row_dimensions[10].height = 30
    ws.row_dimensions[11].height = 34

    # ----- Liste des groupes hybrides -----------------------------------------------
    _titre_section(ws, rl, "GROUPES HYBRIDES ACHETÉS (un groupe = une substance, un dosage, une forme)", 13)
    _note(ws, rl + 1, "Retenu : « Oui » si le groupe fait partie de la liste remontée par le génériqueur, "
                      "« Non » sinon. Le détail des lignes de facture se filtre dans 'Détail lignes' sur la "
                      "colonne AB « Groupe hybride ».", 26, ncols=13)
    _entetes(ws, rl + 2, ["Groupe hybride (libellé ANSM)", "Retenu dans la liste", "Taux propre (vide = taux général)",
                          "CA hybrides du génériqueur (€)", "Remise facturée (€)", "Taux facturé",
                          "Taux applicable", "Remise attendue (€)", "Complément à percevoir (€)",
                          "CA hybrides autres labos (€)", "Part du génériqueur", "CA référence / princeps (€)",
                          "Remise si tout chez le génériqueur (€)"], hauteur=48)
    for i, g in enumerate(groupes):
        r_ = g1 + i
        _cellule(ws, f"A{r_}", g, align=Alignment(wrap_text=True, vertical="top"))
        ws[f"B{r_}"] = "Oui"
        _saisie(ws[f"B{r_}"])
        ws[f"B{r_}"].alignment = Alignment(horizontal="center")
        _saisie(ws[f"C{r_}"], PCT1)
        crit = f'{GRP},$A{r_},{ANN},{AN}'
        _cellule(ws, f"D{r_}", f'=SUMIFS({CA},{crit},{ROLE},"H",{LAB},$B$5)', ZERO_TIRET, BOLD_FONT)
        _cellule(ws, f"E{r_}", f'=SUMIFS({RMS},{crit},{ROLE},"H",{LAB},$B$5)', ZERO_TIRET)
        _cellule(ws, f"F{r_}", f'=IFERROR(E{r_}/D{r_},"")', PCT1)
        _cellule(ws, f"G{r_}", f'=IF(B{r_}<>"Oui","",IF(C{r_}<>"",C{r_},IF($B$6="","",$B$6)))', PCT1)
        _cellule(ws, f"H{r_}", f'=IF(G{r_}="",E{r_},D{r_}*G{r_})', ZERO_TIRET)
        _cellule(ws, f"I{r_}", f"=MAX(0,H{r_}-E{r_})", ZERO_TIRET)
        _cellule(ws, f"J{r_}", f'=SUMIFS({CA},{crit},{ROLE},"H")-D{r_}', ZERO_TIRET)
        _cellule(ws, f"K{r_}", f'=IFERROR(D{r_}/(D{r_}+J{r_}),"")', PCT1)
        _cellule(ws, f"L{r_}", f'=SUMIFS({CA},{crit},{ROLE},"R")', ZERO_TIRET)
        _cellule(ws, f"M{r_}", f'=IF(G{r_}="",0,(D{r_}+J{r_})*G{r_})', ZERO_TIRET)
    if not groupes:
        _cellule(ws, f"A{g1}", "Aucun hybride dans les factures analysées")
    ws.cell(row=gt, column=1, value="TOTAL")
    for c in "DEHIJLM":
        ws[f"{c}{gt}"] = f"=SUM({c}{g1}:{c}{gn})"
    ws[f"F{gt}"] = f'=IFERROR(E{gt}/D{gt},"")'
    ws[f"K{gt}"] = f'=IFERROR(D{gt}/(D{gt}+J{gt}),"")'
    for c in range(1, 14):
        cell = ws.cell(row=gt, column=c)
        cell.font, cell.fill, cell.border = BOLD_FONT, TOTAL_FILL, THIN_BORDER
        cell.number_format = PCT1 if c in (6, 11) else EUR_FMT

    # ----- Par laboratoire -------------------------------------------------------
    _titre_section(ws, rb, "HYBRIDES PAR LABORATOIRE (rôle H, année choisie)", 13)
    _entetes(ws, rb + 1, ["Laboratoire", "CA hybrides (€)", "Remise facturée (€)", "Taux facturé",
                          "Part du CA hybrides", "dont groupes retenus (€)"], hauteur=32)
    retenus = f'($B${g1}:$B${gn}="Oui")'
    lignes_lab = labos + ["Autres fournisseurs (hors génériqueurs)"]
    bt = b1 + len(lignes_lab)
    for i, lab in enumerate(lignes_lab):
        r_ = b1 + i
        _cellule(ws, f"A{r_}", lab, font=BOLD_FONT if lab == "BIOGARAN" else NORMAL_FONT)
        if i < len(labos):
            c_lab = f'{LAB},$A{r_},{ROLE},"H",{ANN},{AN}'
            _cellule(ws, f"B{r_}", f"=SUMIFS({CA},{c_lab})", ZERO_TIRET)
            _cellule(ws, f"C{r_}", f"=SUMIFS({RMS},{c_lab})", ZERO_TIRET)
            _cellule(ws, f"F{r_}", f"=SUMPRODUCT(SUMIFS({CA},{c_lab},{GRP},$A${g1}:$A${gn})*{retenus})",
                     ZERO_TIRET)
        else:   # lignes sans génériqueur identifié : total moins les labos
            tous = f'{ROLE},"H",{ANN},{AN}'
            for c, src in (("B", CA), ("C", RMS)):
                somme = f"-SUM({c}{b1}:{c}{r_ - 1})" if labos else ""
                _cellule(ws, f"{c}{r_}", f"=SUMIFS({src},{tous}){somme}", ZERO_TIRET)
            somme = f"-SUM(F{b1}:F{r_ - 1})" if labos else ""
            _cellule(ws, f"F{r_}", f"=SUMPRODUCT(SUMIFS({CA},{tous},{GRP},$A${g1}:$A${gn})*{retenus}){somme}",
                     ZERO_TIRET)
        _cellule(ws, f"D{r_}", f'=IFERROR(C{r_}/B{r_},"")', PCT1)
        _cellule(ws, f"E{r_}", f'=IFERROR(B{r_}/B${bt},"")', PCT1)
    ws.cell(row=bt, column=1, value="TOTAL")
    for c in "BCF":
        ws[f"{c}{bt}"] = f"=SUM({c}{b1}:{c}{bt - 1})"
    ws[f"D{bt}"] = f'=IFERROR(C{bt}/B{bt},"")'
    ws[f"E{bt}"] = f'=IFERROR(B{bt}/B{bt},"")'
    for c in range(1, 7):
        cell = ws.cell(row=bt, column=c)
        cell.font, cell.fill, cell.border = BOLD_FONT, TOTAL_FILL, THIN_BORDER
        cell.number_format = PCT1 if c in (4, 5) else EUR_FMT

    # ----- Validations et mise en page ---------------------------------------------
    dv_lab = DataValidation(type="list", formula1=f"=Listes!$J$2:$J${max(2, n_lab + 1)}", allow_blank=False)
    dv_lab.add("B5")
    dv_an = DataValidation(type="list", formula1=f"=Listes!$E$2:$E${len(annees) + 2}", allow_blank=False)
    dv_an.add("F5")
    dv_oui = DataValidation(type="list", formula1='"Oui,Non"', allow_blank=True)
    dv_oui.add(f"B{g1}:B{gn}")
    dv_pct = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=True,
                            error="Saisir un pourcentage entre 0 % et 100 %.", errorTitle="Taux")
    dv_pct.add("B6")
    dv_pct.add(f"C{g1}:C{gn}")
    for dv in (dv_lab, dv_an, dv_oui, dv_pct):
        ws.add_data_validation(dv)
    autosize(ws, {"A": 60, "B": 13, "C": 14, "D": 15, "E": 14, "F": 11, "G": 11, "H": 14, "I": 14,
                  "J": 15, "K": 12, "L": 15, "M": 16})
    ws.column_dimensions["N"].hidden = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return ws


def build_report(pdf_paths, data_dir, out_path, biogaran_direct_pdfs=None, alliance_pdfs=None,
                 biosimilaires_ocp_pdfs=None, direct_labo_pdfs=None):
    bdpm = BDPM(data_dir)
    releves_biosim, libelle_periode_biosim = charger_releves_biosimilaires(biosimilaires_ocp_pdfs)
    all_rows = enrich_rows(pdf_paths, bdpm, biogaran_direct_pdfs=biogaran_direct_pdfs, alliance_pdfs=alliance_pdfs)
    rows_direct, _ = lire_factures_direct_labo(direct_labo_pdfs, bdpm)
    all_rows.extend(rows_direct)
    catalog_biogaran = compute_biogaran_catalog(all_rows)
    fuite_rows = compute_fuite(all_rows, catalog_biogaran)
    periodes = sorted({r["periode"] for r in all_rows}, key=periode_sort_key)

    wb = Workbook()
    wb.remove(wb.active)

    genericqueurs = sorted(
        {v[0] for v in OFFRE_TO_GENERIQUEUR.values() if v[1] is True}
        | {r["genericqueur"] for r in all_rows if r["est_genericqueur"] is True and r["genericqueur"]}
    )
    labo_fills = build_labo_fill_map(genericqueurs)

    if all_rows:
        _, n_detail = build_sheet_detail(wb, all_rows)
        build_sheet_genericqueur(wb, n_detail, labo_fills, genericqueurs)
        build_sheet_type_labo(wb, all_rows, n_detail, periodes, labo_fills)
        build_sheet_assiette_remise(wb, all_rows, n_detail)
        build_sheet_assiette_eg(wb, all_rows, n_detail)
        build_sheet_rattrapage_teva(wb, all_rows, n_detail)
        build_sheet_simulation_remise(wb, all_rows, n_detail)
        build_sheet_hybrides(wb, all_rows, n_detail)
        _, n_fuite = build_sheet_fuite(wb, all_rows, catalog_biogaran)
        build_sheet_resume(wb, all_rows, n_fuite)
    else:
        # Seul un relevé biosimilaires a été fourni : pas de facture, donc pas
        # d'onglets de CA / fuite (ils ne contiendraient que des divisions par 0).
        print("  Aucune facture fournie : seuls les onglets biosimilaires et méthodologie sont produits.")
    imputer_remises_biosimilaires(releves_biosim, all_rows)
    info_biosim = build_sheet_biosimilaires_ocp(
        wb, releves_biosim,
        biosimilaires_des_factures_directes(releves_biosim, all_rows, libelle_periode_biosim,
                                            marques_biosim(data_dir, bdpm)))
    build_sheet_fuite_sandoz(wb, info_biosim)
    build_sheet_methodologie(wb)

    wb.save(out_path)
    print(f"Rapport généré : {out_path}")
    print(f"  {len(all_rows)} lignes produit, {len(fuite_rows)} lignes de fuite détectées")
    print(f"  Périodes : {', '.join(periodes)}")
    print(f"  CA PPHT total : {sum(r['ca_ppht'] for r in all_rows):,.2f} €")

    # Contrôle de l'exclusion d'assiette : si un CIP13 listé dans
    # EXCLUSIONS_BASE_REMISE n'est jamais rencontré, autant le signaler plutôt
    # que de laisser croire que la déduction a été appliquée.
    lignes_exclues = [r for r in all_rows if r.get("exclu_base_remise")]
    ca_exclu = sum(r["ca_ppht"] for r in lignes_exclues)
    cips_vus = {cle_cip13(r["cip13"]) for r in lignes_exclues}
    ca_deduit = sum(r["ca_ppht"] for r in lignes_exclues
                    if r.get("genericqueur") == "BIOGARAN"
                    and r.get("type_medicament") == "Générique (répertoire)")
    print(f"  Assiette remise : {len(lignes_exclues)} ligne(s) exclue(s), "
          f"{ca_exclu:,.2f} € de CA PPHT au total, dont {ca_deduit:,.2f} € "
          f"classés Générique (répertoire) et donc déduits de l'assiette Biogaran")
    forces = sorted({cle_cip13(r["cip13"]) for r in lignes_exclues
                     if r.get("repertoire_force")})
    for cip in forces:
        print(f"  ℹ️  {cip} ({EXCLUSIONS_BASE_REMISE[cip]}) : absent du répertoire "
              "BDPM, classé Générique (répertoire) d'office (liste des exclusions)",
              file=sys.stderr)
    hors_rep = sorted({cle_cip13(r["cip13"]) for r in lignes_exclues
                       if r.get("genericqueur") == "BIOGARAN"
                       and r.get("type_medicament") != "Générique (répertoire)"})
    for cip in hors_rep:
        print(f"  ⚠️  Exclusion {cip} ({EXCLUSIONS_BASE_REMISE[cip]}) : classée "
              "hors répertoire — n'est pas dans l'assiette, rien à déduire",
              file=sys.stderr)
    cips_absents = sorted(set(EXCLUSIONS_BASE_REMISE) - cips_vus)
    if cips_absents:
        print(f"  ⚠️  {len(cips_absents)} référence(s) d'exclusion jamais rencontrée(s) "
              "dans les factures analysées :", file=sys.stderr)
        for cip in cips_absents:
            print(f"    {cip} — {EXCLUSIONS_BASE_REMISE[cip]}", file=sys.stderr)

    a_classifier = sorted({r["offre"] for r in all_rows if r["genericqueur"] == "À CLASSIFIER"})
    if a_classifier:
        print(f"  ⚠️  {len(a_classifier)} offre(s) non classifiée(s) dans OFFRE_TO_GENERIQUEUR :", file=sys.stderr)
        for o in a_classifier:
            print("   ", o, file=sys.stderr)


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("pdfs", nargs="+", help="Un ou plusieurs BO-OFFREM PDF (canal OCP)")
    ap.add_argument("--data", default="data", help="Dossier des fichiers BDPM")
    ap.add_argument("--out", default="rapport_pharmacie.xlsx", help="Fichier Excel de sortie")
    ap.add_argument("--biogaran-direct", nargs="*", default=None,
                     help="Un ou plusieurs PDF de factures Biogaran Direct (canal Biogaran Direct)")
    ap.add_argument("--alliance", nargs="*", default=None,
                     help="Un ou plusieurs PDF de factures Alliance Healthcare (canal Alliance)")
    ap.add_argument("--biosimilaires-ocp", nargs="*", default=None,
                     help="Relevé(s) OCP « Achats des produits BIOSIMILAIRES » (BIOST)")
    ap.add_argument("--direct-labo", nargs="*", default=None,
                     help="Factures et avoirs directs des laboratoires (EG LABO...)")
    args = ap.parse_args()
    build_report(args.pdfs, args.data, args.out,
                  biogaran_direct_pdfs=args.biogaran_direct, alliance_pdfs=args.alliance,
                  biosimilaires_ocp_pdfs=args.biosimilaires_ocp, direct_labo_pdfs=args.direct_labo)
