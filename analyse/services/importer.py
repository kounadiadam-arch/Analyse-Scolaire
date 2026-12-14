import logging
import re
import time
from decimal import Decimal, InvalidOperation
from typing import Any, Iterable, Iterator, Optional

import pandas as pd
from django.db import transaction

from analyse.models import (
    AnneeScolaire,
    Classe,
    Eleve,
    Resultat,
)


class ImportExcelError(Exception):
    """Erreur métier lors de l'import Excel."""
    pass


# ---------------------------------------------------------------------------
# Constantes
# ---------------------------------------------------------------------------

COLONNES_MATIERES = {
    "COMPOSITION FRANCAISE": "composition_francaise",
    "ORTHOGRAPHE GRAMMAIRE": "orthographe_grammaire",
    "EXPRESSION ORALE": "expression_orale",
    "HIST-GEO": "hist_geo",
    "ESPAGNOL": "espagnol",
    "ALLEMAND": "allemand",
    "ANGLAIS": "anglais",
    "FRANCAIS": "francais",
    "CONDUITE": "conduite",
    "EDHC": "edhc",
    "EPS": "eps",
    "SVT": "svt",
    "PHYSIQUES-CHIMIE": "physiques_chimie",
    "MATHEMATIQUES": "mathematiques",
    "PHILOSOPHIE": "philosophie",
}

COLONNES_OBLIGATOIRES = [
    "ANNEE SCOLAIRE",
    "TRIMESTRE",
    "MATRICULE",
    "NOM",
    "PRENOMS",
    "GENRE",
    "DATE DE NAISSANCE",
    "NATIONALITE",
    "REDOUBLANT",
    "STATUT ELEVE",
    "NIVEAU",
    "CLASSE",
    "MOYENNE TRIMESTRIELLE",
    "RANG",
] + list(COLONNES_MATIERES.keys())

# Champs mis à jour lors d'un upsert (colonnes modifiables hors clés).
CHAMPS_ELEVE = (
    "nom",
    "prenoms",
    "genre",
    "date_naissance",
    "nationalite",
    "redoublant",
    "statut",
)

CHAMPS_RESULTAT = (
    "classe",
    *COLONNES_MATIERES.values(),
    "moyenne_trimestrielle",
    "rang",
)

TAILLE_LOT = 500

# Garde-fou : au-delà, le fichier est refusé (mémoire et timeout).
MAX_LIGNES = 10_000

logger = logging.getLogger(__name__)


def _par_lots(elements: Iterable, taille: int = TAILLE_LOT) -> Iterator[list]:
    """Découpe une collection en lots pour limiter la taille des requêtes."""
    elements = list(elements)
    for debut in range(0, len(elements), taille):
        yield elements[debut:debut + taille]


# ---------------------------------------------------------------------------
# Utilitaires de nettoyage / conversion
# ---------------------------------------------------------------------------

def nettoyer_colonne(nom: Any) -> str:
    """Nettoie le nom d'une colonne Excel."""
    return " ".join(str(nom).strip().upper().split())


def nettoyer_texte(valeur: Any) -> str:
    """Retourne une chaîne propre (jamais 'nan')."""
    if pd.isna(valeur):
        return ""
    texte = str(valeur).strip()
    return "" if texte.lower() == "nan" else texte


def nettoyer_decimal(valeur: Any, colonne: str, ligne: int) -> Optional[Decimal]:
    """Convertit une valeur Excel en Decimal (ou None)."""
    if pd.isna(valeur) or str(valeur).strip() == "":
        return None

    valeur_str = str(valeur).strip().replace(",", ".")

    try:
        return Decimal(valeur_str)
    except InvalidOperation:
        raise ImportExcelError(
            f"Valeur invalide '{valeur}' dans la colonne '{colonne}', ligne {ligne}."
        )


def convertir_genre(valeur: Any) -> str:
    """Convertit le genre en 'M' ou 'F' (ou chaîne vide)."""
    texte = nettoyer_texte(valeur).upper()

    if texte in {"M", "MASCULIN", "HOMME", "MALE"}:
        return "M"
    if texte in {"F", "FEMININ", "FÉMININ", "FEMME", "FEMALE"}:
        return "F"
    return ""


def convertir_booleen(valeur: Any) -> bool:
    """Convertit une valeur en booléen (True uniquement pour les affirmations)."""
    texte = nettoyer_texte(valeur).upper()

    if texte in {"OUI", "O", "YES", "1", "TRUE", "VRAI"}:
        return True
    if texte in {"NON", "N", "NO", "0", "FALSE", "FAUX"}:
        return False
    return False  # Valeur inconnue → False (politique permissive)


def convertir_trimestre(valeur: Any) -> str:
    """Convertit le trimestre en 'T1', 'T2' ou 'T3'."""
    texte = nettoyer_texte(valeur).upper()

    if not texte:
        raise ImportExcelError("Le trimestre est obligatoire.")

    if any(x in texte for x in ("1", "PREMIER", "1ER", "PREMIÈRE")):
        return "T1"
    if any(x in texte for x in ("2", "DEUXIEME", "DEUXIÈME", "2E", "2EME")):
        return "T2"
    if any(x in texte for x in ("3", "TROISIEME", "TROISIÈME", "3E", "3EME")):
        return "T3"

    raise ImportExcelError(f"Trimestre inconnu : '{valeur}'.")


def convertir_rang(valeur: Any, ligne: int) -> Optional[int]:
    """Extrait le rang numérique (ex: '3ème' → 3)."""
    if pd.isna(valeur):
        return None

    match = re.search(r"(\d+)", str(valeur))
    if not match:
        raise ImportExcelError(f"Rang invalide '{valeur}' à la ligne {ligne}.")

    try:
        return int(match.group(1))
    except ValueError:
        raise ImportExcelError(f"Rang invalide '{valeur}' à la ligne {ligne}.")


def convertir_date(valeur: Any) -> Optional[Any]:
    """Convertit une date Excel en date Python (ou None)."""
    date = pd.to_datetime(valeur, errors="coerce", dayfirst=True)
    if pd.isna(date):
        return None
    return date.date()


# ---------------------------------------------------------------------------
# Validation
# ---------------------------------------------------------------------------

def valider_colonnes(df: pd.DataFrame) -> None:
    """Vérifie la présence de toutes les colonnes obligatoires."""
    colonnes_manquantes = [
        col for col in COLONNES_OBLIGATOIRES if col not in df.columns
    ]
    if colonnes_manquantes:
        raise ImportExcelError(
            "Colonnes manquantes dans le fichier Excel : "
            + ", ".join(colonnes_manquantes)
        )


# ---------------------------------------------------------------------------
# Parsing d'une ligne
# ---------------------------------------------------------------------------

def parser_ligne(ligne: pd.Series, numero_ligne: int) -> dict:
    """Parse une ligne du DataFrame et retourne un dictionnaire prêt à l'emploi."""
    matricule = nettoyer_texte(ligne["MATRICULE"])
    if not matricule:
        raise ImportExcelError(f"Matricule manquant à la ligne {numero_ligne}.")

    annee_nom = nettoyer_texte(ligne["ANNEE SCOLAIRE"])
    if not annee_nom:
        raise ImportExcelError(f"Année scolaire manquante à la ligne {numero_ligne}.")

    classe_nom = nettoyer_texte(ligne["CLASSE"])
    if not classe_nom:
        raise ImportExcelError(f"Classe manquante à la ligne {numero_ligne}.")

    niveau = nettoyer_texte(ligne["NIVEAU"])

    # Notes des matières
    notes = {}
    for col_excel, champ in COLONNES_MATIERES.items():
        notes[champ] = nettoyer_decimal(ligne[col_excel], col_excel, numero_ligne)

    moyenne = nettoyer_decimal(
        ligne["MOYENNE TRIMESTRIELLE"],
        "MOYENNE TRIMESTRIELLE",
        numero_ligne,
    )

    return {
        "matricule": matricule,
        "annee_nom": annee_nom,
        "classe_nom": classe_nom,
        "niveau": niveau,
        "trimestre": convertir_trimestre(ligne["TRIMESTRE"]),
        "eleve": {
            "nom": nettoyer_texte(ligne["NOM"]),
            "prenoms": nettoyer_texte(ligne["PRENOMS"]),
            "genre": convertir_genre(ligne["GENRE"]),
            "date_naissance": convertir_date(ligne["DATE DE NAISSANCE"]),
            "nationalite": nettoyer_texte(ligne["NATIONALITE"]),
            "redoublant": convertir_booleen(ligne["REDOUBLANT"]),
            "statut": nettoyer_texte(ligne["STATUT ELEVE"]),
        },
        "resultat": {
            **notes,
            "moyenne_trimestrielle": moyenne,
            "rang": convertir_rang(ligne["RANG"], numero_ligne),
        },
    }


# ---------------------------------------------------------------------------
# Import principal
# ---------------------------------------------------------------------------

@transaction.atomic
def importer_fichier_excel(fichier) -> dict:
    """
    Importe un fichier Excel de résultats scolaires.

    L'écriture est réalisée en masse (quelques requêtes SQL) au lieu d'un
    ``update_or_create`` par ligne : un fichier de plusieurs milliers de
    lignes dépassait sinon le timeout HTTP de l'hébergeur (30 s).

    Retourne :
        {
            "eleves": int,      # élèves distincts
            "resultats": int,   # résultats (élève + année + trimestre)
        }
    """
    try:
        # nrows borne la lecture : on ne charge jamais plus que le plafond
        # (+1 pour détecter un fichier trop grand) même si le fichier
        # contient des centaines de milliers de lignes.
        df = pd.read_excel(fichier, nrows=MAX_LIGNES + 1)
    except Exception:
        logger.warning("Lecture Excel impossible", exc_info=True)
        raise ImportExcelError(
            "Impossible de lire le fichier Excel. "
            "Vérifiez qu'il s'agit d'un fichier .xlsx valide."
        )

    # Nettoyage des noms de colonnes
    df.columns = [nettoyer_colonne(c) for c in df.columns]

    valider_colonnes(df)

    if len(df) > MAX_LIGNES:
        raise ImportExcelError(
            f"Le fichier contient trop de lignes ({len(df)}). "
            f"Maximum autorisé : {MAX_LIGNES}."
        )

    debut = time.monotonic()

    # ------------------------------------------------------------------
    # 1. Lecture et validation de toutes les lignes, sans écrire en base.
    # ------------------------------------------------------------------
    annees_noms: set[str] = set()
    classes_niveaux: dict[str, str] = {}
    eleves_data: dict[str, dict] = {}
    resultats_data: dict[tuple[str, str, str], dict] = {}

    for index, ligne in df.iterrows():
        numero_ligne = index + 2  # +2 car Excel commence à 1 + header

        data = parser_ligne(ligne, numero_ligne)

        annees_noms.add(data["annee_nom"])
        classes_niveaux[data["classe_nom"]] = data["niveau"]
        eleves_data[data["matricule"]] = data["eleve"]
        resultats_data[
            (data["matricule"], data["annee_nom"], data["trimestre"])
        ] = {
            "classe_nom": data["classe_nom"],
            **data["resultat"],
        }

    # ------------------------------------------------------------------
    # 2. Années scolaires
    # ------------------------------------------------------------------
    AnneeScolaire.objects.bulk_create(
        [AnneeScolaire(nom=nom) for nom in annees_noms],
        ignore_conflicts=True,
    )
    annees = {
        annee.nom: annee
        for annee in AnneeScolaire.objects.filter(nom__in=annees_noms)
    }

    # ------------------------------------------------------------------
    # 3. Classes (création des nouvelles, mise à jour du niveau)
    # ------------------------------------------------------------------
    classes = {
        classe.nom: classe
        for classe in Classe.objects.filter(nom__in=classes_niveaux)
    }

    classes_a_creer = [
        Classe(nom=nom, niveau=niveau)
        for nom, niveau in classes_niveaux.items()
        if nom not in classes
    ]
    if classes_a_creer:
        Classe.objects.bulk_create(classes_a_creer, batch_size=TAILLE_LOT)
        for classe in Classe.objects.filter(
            nom__in=[classe.nom for classe in classes_a_creer]
        ):
            classes.setdefault(classe.nom, classe)

    classes_a_modifier = []
    for nom, niveau in classes_niveaux.items():
        classe = classes[nom]
        if niveau and classe.niveau != niveau:
            classe.niveau = niveau
            classes_a_modifier.append(classe)
    if classes_a_modifier:
        Classe.objects.bulk_update(
            classes_a_modifier,
            ["niveau"],
            batch_size=TAILLE_LOT,
        )

    # ------------------------------------------------------------------
    # 4. Élèves : un seul INSERT ... ON CONFLICT (matricule) DO UPDATE.
    #    Plus rapide qu'un bulk_update, qui génère un CASE WHEN par ligne.
    # ------------------------------------------------------------------
    Eleve.objects.bulk_create(
        [
            Eleve(matricule=matricule, **champs)
            for matricule, champs in eleves_data.items()
        ],
        batch_size=TAILLE_LOT,
        update_conflicts=True,
        unique_fields=["matricule"],
        update_fields=list(CHAMPS_ELEVE),
    )

    # Relecture afin de disposer des identifiants (bulk_create ne les renvoie
    # pas lorsqu'un ON CONFLICT est utilisé).
    eleves = {}
    for lot in _par_lots(eleves_data):
        for eleve in Eleve.objects.filter(matricule__in=lot):
            eleves[eleve.matricule] = eleve

    # ------------------------------------------------------------------
    # 5. Résultats : un seul INSERT ... ON CONFLICT DO UPDATE également.
    # ------------------------------------------------------------------
    Resultat.objects.bulk_create(
        [
            Resultat(
                eleve=eleves[matricule],
                annee_scolaire=annees[annee_nom],
                trimestre=trimestre,
                classe=classes[data["classe_nom"]],
                **{
                    champ: valeur
                    for champ, valeur in data.items()
                    if champ != "classe_nom"
                },
            )
            for (matricule, annee_nom, trimestre), data in resultats_data.items()
        ],
        batch_size=TAILLE_LOT,
        update_conflicts=True,
        unique_fields=["eleve", "annee_scolaire", "trimestre"],
        update_fields=list(CHAMPS_RESULTAT),
    )

    logger.info(
        "Import Excel terminé : %s élèves, %s résultats en %.2f s",
        len(eleves_data),
        len(resultats_data),
        time.monotonic() - debut,
    )

    return {
        "eleves": len(eleves_data),
        "resultats": len(resultats_data),
    }