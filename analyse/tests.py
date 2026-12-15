from decimal import Decimal
from unittest.mock import patch

from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import TestCase
from django.urls import reverse

from .forms import ImportExcelForm
from .models import AnneeScolaire, Classe, Eleve, Resultat
from .views import (
    _construire_bilan,
    _decision_fin_annee,
    _id_filtre_valide,
    _ids_annees_completes,
    _moyenne_classee,
    _moyenne_ponderee,
    _trimestre_valide,
    _trimestres_disponibles,
)


class JeuDeDonneesMixin:
    """Crée deux années, deux classes et trois trimestres de résultats."""

    @staticmethod
    def creer_resultat(eleve, annee, classe, trimestre, moyenne):
        return Resultat.objects.create(
            eleve=eleve,
            annee_scolaire=annee,
            classe=classe,
            trimestre=trimestre,
            moyenne_trimestrielle=Decimal(moyenne),
        )

    def setUp(self):
        self.annee_a = AnneeScolaire.objects.create(nom="2024-2025")
        self.annee_b = AnneeScolaire.objects.create(nom="2025-2026")

        self.classe_6a = Classe.objects.create(nom="6e A", niveau="6e")
        self.classe_5b = Classe.objects.create(nom="5e B", niveau="5e")

        self.eleve = Eleve.objects.create(
            matricule="M001", nom="Dupont", prenoms="Awa"
        )

        self.creer_resultat(self.eleve, self.annee_a, self.classe_6a, "T1", "12")
        self.creer_resultat(self.eleve, self.annee_a, self.classe_6a, "T2", "14")
        self.creer_resultat(self.eleve, self.annee_b, self.classe_5b, "T3", "10")


class OutilsFiltresTests(JeuDeDonneesMixin, TestCase):
    def test_id_filtre_valide(self):
        self.assertEqual(_id_filtre_valide("12"), "12")
        self.assertIsNone(_id_filtre_valide("abc"))
        self.assertIsNone(_id_filtre_valide(""))
        self.assertIsNone(_id_filtre_valide(None))

    def test_trimestres_disponibles_globaux(self):
        codes = [t["code"] for t in _trimestres_disponibles()]
        self.assertEqual(codes, ["T1", "T2", "T3"])

    def test_trimestres_disponibles_par_annee(self):
        codes = [t["code"] for t in _trimestres_disponibles(self.annee_a.id)]
        self.assertEqual(codes, ["T1", "T2"])

    def test_trimestres_disponibles_par_classe_et_niveau(self):
        codes = [t["code"] for t in _trimestres_disponibles(
            classe_id=self.classe_5b.id
        )]
        self.assertEqual(codes, ["T3"])

        codes = [t["code"] for t in _trimestres_disponibles(niveau="6e")]
        self.assertEqual(codes, ["T1", "T2"])

    def test_trimestres_disponibles_annee_malformee(self):
        # Une année invalide est ignorée plutôt que de lever une erreur.
        codes = [t["code"] for t in _trimestres_disponibles("abc")]
        self.assertEqual(codes, ["T1", "T2", "T3"])

    def test_trimestre_valide(self):
        disponibles = _trimestres_disponibles(self.annee_a.id)
        self.assertEqual(_trimestre_valide("T1", disponibles), "T1")
        self.assertIsNone(_trimestre_valide("T3", disponibles))
        self.assertIsNone(_trimestre_valide("", disponibles))


class PagesFiltresTests(JeuDeDonneesMixin, TestCase):
    def test_dashboard_ne_propose_que_les_trimestres_importes(self):
        response = self.client.get(
            reverse("dashboard"), {"annee": self.annee_a.id}
        )

        self.assertEqual(response.status_code, 200)
        codes = [t["code"] for t in response.context["trimestres"]]
        self.assertEqual(codes, ["T1", "T2"])

        self.assertContains(response, 'value="T1"')
        self.assertContains(response, 'value="T2"')
        self.assertNotContains(response, 'value="T3"')

    def test_trimestre_non_importe_retombe_sur_tous(self):
        response = self.client.get(
            reverse("dashboard"),
            {"annee": self.annee_a.id, "trimestre": "T3"},
        )

        self.assertEqual(response.status_code, 200)
        self.assertIsNone(response.context["trimestre_selectionne"])

    def test_parametres_malformes_ne_plantent_pas(self):
        cas = [
            (reverse("dashboard"), {"annee": "abc"}),
            (reverse("resultats"), {"classe": "abc"}),
            (reverse("statistiques"), {"annee": "xyz"}),
            (reverse("eleves_a_suivre"), {"classe": "abc"}),
            (reverse("statistiques_matieres"), {"annee": "abc"}),
        ]

        for url, parametres in cas:
            with self.subTest(url=url, parametres=parametres):
                self.assertEqual(
                    self.client.get(url, parametres).status_code, 200
                )


class CalculsBilanTests(TestCase):
    def test_moyenne_ponderee(self):
        valeurs = {
            "T1": Decimal("10"),
            "T2": Decimal("12"),
            "T3": Decimal("14"),
        }
        # 10x1 + 12x2 + 14x2 = 62 ; 62 / 5 = 12,40
        self.assertEqual(_moyenne_ponderee(valeurs), Decimal("12.40"))

    def test_moyenne_ponderee_ignore_les_trimestres_manquants(self):
        valeurs = {"T1": Decimal("10"), "T2": None, "T3": Decimal("20")}
        # 10x1 + 20x2 = 50 ; 50 / 3 = 16,666... -> 16,67
        self.assertEqual(_moyenne_ponderee(valeurs), Decimal("16.67"))

    def test_moyenne_ponderee_sans_valeur(self):
        self.assertIsNone(_moyenne_ponderee({"T1": None, "T2": None, "T3": None}))

    def test_decision_fin_annee(self):
        self.assertEqual(_decision_fin_annee(Decimal("10")), "passe")
        self.assertEqual(_decision_fin_annee(Decimal("9")), "redouble")
        self.assertEqual(_decision_fin_annee(Decimal("8.49")), "exclu")


class CasNonClasseTests(TestCase):
    """Une moyenne 0 = non classé, jamais une absence."""

    def setUp(self):
        self.annee = AnneeScolaire.objects.create(nom="2023-2024")
        self.classe = Classe.objects.create(nom="4e A", niveau="4e")

        self.eleve_zero = Eleve.objects.create(
            matricule="NC001", nom="Zero", prenoms="Nina"
        )
        self.eleve_absent = Eleve.objects.create(
            matricule="AB001", nom="Absent", prenoms="Ali"
        )
        self.eleve_classe = Eleve.objects.create(
            matricule="CL001", nom="Classe", prenoms="Chloé"
        )

        # Non classé au T1 (0), classé aux deux autres trimestres.
        self.creer_resultat(
            self.eleve_zero, self.annee, self.classe, "T1", "0"
        )
        self.creer_resultat(
            self.eleve_zero, self.annee, self.classe, "T2", "12"
        )
        self.creer_resultat(
            self.eleve_zero, self.annee, self.classe, "T3", "13"
        )

        # Absence réelle au T3 (aucune ligne).
        self.creer_resultat(
            self.eleve_absent, self.annee, self.classe, "T1", "12"
        )
        self.creer_resultat(
            self.eleve_absent, self.annee, self.classe, "T2", "13"
        )

        # Élève classé aux trois trimestres.
        for trimestre, moyenne in (("T1", "10"), ("T2", "11"), ("T3", "12")):
            self.creer_resultat(
                self.eleve_classe, self.annee, self.classe, trimestre, moyenne
            )

    @staticmethod
    def creer_resultat(eleve, annee, classe, trimestre, moyenne):
        return Resultat.objects.create(
            eleve=eleve,
            annee_scolaire=annee,
            classe=classe,
            trimestre=trimestre,
            moyenne_trimestrielle=Decimal(moyenne),
        )

    def test_moyenne_zero_nest_pas_une_moyenne_classee(self):
        resultat = Resultat.objects.get(
            eleve=self.eleve_zero, trimestre="T1"
        )
        self.assertIsNone(_moyenne_classee(resultat))

    def test_trimestre_avec_zero_reste_disponible(self):
        codes = [t["code"] for t in _trimestres_disponibles(self.annee.id)]
        self.assertEqual(codes, ["T1", "T2", "T3"])

    def test_annee_avec_zero_reste_complete(self):
        self.assertIn(self.annee.id, _ids_annees_completes())

    def test_bilan_distingue_non_classe_et_absent(self):
        lignes, incomplets, non_classes, _ = _construire_bilan(self.annee)

        self.assertEqual([l["eleve"] for l in lignes], [self.eleve_classe])

        self.assertEqual(len(incomplets), 1)
        self.assertEqual(incomplets[0]["eleve"], self.eleve_absent)
        self.assertEqual(incomplets[0]["manquants"], ["T3"])

        self.assertEqual(len(non_classes), 1)
        self.assertEqual(non_classes[0]["eleve"], self.eleve_zero)
        self.assertEqual(non_classes[0]["trimestres"], ["T1"])

    def test_dashboard_affiche_non_classe_sans_rang(self):
        response = self.client.get(
            reverse("dashboard"), {"annee": self.annee.id}
        )

        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Non classé")

        resultats = {
            r.eleve_id: r for r in response.context["classement"].object_list
        }

        self.assertIsNone(resultats[self.eleve_zero.id].rang)
        self.assertEqual(
            resultats[self.eleve_zero.id].performance, "Non classé"
        )
        self.assertIsNotNone(resultats[self.eleve_classe.id].rang)

    def test_bilan_annuel_liste_les_non_classes_a_part(self):
        response = self.client.get(
            reverse("bilan_annuel"), {"annee": self.annee.id}
        )

        self.assertEqual(response.status_code, 200)
        self.assertEqual(
            [i["eleve"] for i in response.context["non_classes"]],
            [self.eleve_zero],
        )
        self.assertEqual(
            [i["eleve"] for i in response.context["incomplets"]],
            [self.eleve_absent],
        )

    def test_bilan_trimestre_avec_zero_est_disponible(self):
        response = self.client.get(
            reverse("bilan_trimestre"),
            {"annee": self.annee.id, "trimestre": "T1"},
        )

        self.assertEqual(response.status_code, 200)
        self.assertIn("T1", [t["code"] for t in response.context["trimestres"]])
        self.assertEqual(
            [i["eleve"] for i in response.context["non_classes"]],
            [self.eleve_zero],
        )


class ImportExcelFormTests(TestCase):
    def test_fichier_xlsx_accepte(self):
        form = ImportExcelForm(
            files={"fichier": SimpleUploadedFile("notes.xlsx", b"abc")}
        )
        self.assertTrue(form.is_valid())

    def test_extension_refusee(self):
        form = ImportExcelForm(
            files={"fichier": SimpleUploadedFile("notes.csv", b"abc")}
        )
        self.assertFalse(form.is_valid())
        self.assertIn("fichier", form.errors)

    def test_taille_maximale(self):
        with patch("analyse.forms.TAILLE_MAX_FICHIER", 3):
            form = ImportExcelForm(
                files={"fichier": SimpleUploadedFile("notes.xlsx", b"abcd")}
            )
            self.assertFalse(form.is_valid())
            self.assertIn("fichier", form.errors)
