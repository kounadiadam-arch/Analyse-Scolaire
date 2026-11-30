from django.core.management.base import BaseCommand

from analyse.models import (
    AnneeScolaire,
    Classe,
    Eleve,
    Resultat,
)


class Command(BaseCommand):
    help = (
        "Supprime toutes les données importées (résultats, élèves, classes, "
        "années scolaires). Utilisé pour repartir d'une base vide avant un "
        "nouvel import. Nécessite --confirmer."
    )

    def add_arguments(self, parser):
        parser.add_argument(
            "--confirmer",
            action="store_true",
            help="Supprime réellement les données (sans ce drapeau, simple simulation).",
        )

    def handle(self, *args, **options):
        compteurs = {
            "resultats": Resultat.objects.count(),
            "eleves": Eleve.objects.count(),
            "classes": Classe.objects.count(),
            "annees": AnneeScolaire.objects.count(),
        }

        self.stdout.write("Contenu actuel de la base :")
        for nom, nombre in compteurs.items():
            self.stdout.write(f"  - {nom} : {nombre}")

        if not options["confirmer"]:
            self.stdout.write(
                self.style.WARNING(
                    "Simulation uniquement : aucune donnée n'a été supprimée.\n"
                    "Relancez avec --confirmer pour effacer."
                )
            )
            return

        # L'ordre importe : résultats -> élèves -> classes -> années.
        Resultat.objects.all().delete()
        Eleve.objects.all().delete()
        Classe.objects.all().delete()
        AnneeScolaire.objects.all().delete()

        self.stdout.write(self.style.SUCCESS("Base vidée."))
        for nom, nombre in compteurs.items():
            self.stdout.write(f"  - {nom} supprimés : {nombre}")
