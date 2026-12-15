# Analyse scolaire

Application Django d'import et d'analyse de résultats scolaires : tableau de bord, statistiques par niveau et par matière, meilleurs élèves, élèves à suivre, fiches individuelles, bilans annuels et trimestriels (pages + exports Excel/PDF).

## Stack

- Python 3.11, Django 5.2
- SQLite en local, PostgreSQL (Neon) en production
- pandas + openpyxl pour l'import `.xlsx`, reportlab pour les PDF
- Déploiement prévu sur Render (`build.sh`, `whitenoise` pour les fichiers statiques)

## Installation locale

```powershell
python -m venv env
.\env\Scripts\Activate.ps1
pip install -r requirements.txt
.\env\Scripts\python.exe manage.py migrate
.\env\Scripts\python.exe manage.py runserver
```

Variables d'environnement utiles (toutes optionnelles en développement) :

| Variable | Rôle | Défaut local |
|---|---|---|
| `DEBUG` | mode debug | `False` |
| `SECRET_KEY` | clé de signature Django | clé de dev prévisible (interdite en production) |
| `DATABASE_URL` | connexion PostgreSQL | SQLite locale |
| `ALLOWED_HOSTS` | hôtes autorisés (séparés par des virgules) | `localhost,127.0.0.1` |
| `CSRF_TRUSTED_ORIGINS` | origines de confiance (séparées par des virgules) | vide |
| `TIME_ZONE` | fuseau horaire | `UTC` |
| `SECURE_SSL_REDIRECT` | redirection HTTPS en production | `True` |
| `RENDER` / `RENDER_EXTERNAL_HOSTNAME` | active les réglages de production et ajoute l'hôte Render | vide |

En production (`RENDER=true` ou `RENDER_EXTERNAL_HOSTNAME` défini), l'application :
- refuse de démarrer si `SECRET_KEY` est absente ;
- active la redirection HTTPS, les cookies sécurisés et HSTS ;
- n'accepte que l'hôte Render exact (plus de wildcard `.onrender.com`).

## Tests

```powershell
.\env\Scripts\python.exe manage.py test analyse
```

Les tests couvrent les filtres (trimestres réellement importés, paramètres malformés), les calculs de bilan (moyenne pondérée, décision de fin d'année) et la validation du formulaire d'import.

## Import Excel

- Format accepté : `.xlsx`, 10 Mo maximum, 10 000 lignes maximum.
- Import transactionnel par lots de 500, upsert sur le matricule de l'élève.
- Un fichier plus gros ou d'un autre format est refusé avec un message clair ; les erreurs techniques restent dans les logs.

## Conventions de données à connaître

- **`moyenne_trimestrielle = 0` signifie « non classé », pas « absent ».** La ligne existe et l'élève reste compté dans les effectifs ; il apparaît comme « Non classé » dans les listes et bilans. Il est exclu des moyennes, classements et décisions (aucun rang ne lui est attribué).
- **Absence** = aucune ligne de résultat pour le trimestre (ou moyenne nulle), ce qui rend le trimestre manquant.
- **Un trimestre est considéré « importé »** dès qu'au moins un résultat avec une moyenne enregistrée existe (0 inclus) ; le menu « Trimestre » ne propose que ceux-là.
- **Bilan annuel** : moyenne pondérée T1 × 1, T2 × 2, T3 × 2 ; décision de passage à partir de 10, maintien entre 8,5 et 10, exclusion en dessous de 8,5.
- **Bilan annuel disponible** uniquement lorsque les trois trimestres sont renseignés (une moyenne 0 compte comme renseignée) ; les élèves non classés sont listés à part, sans décision.
- `matricule` est unique au niveau global.

## Sécurité — état actuel

L'authentification n'est **pas encore** en place : toutes les vues (consultation, import, suppression des données) sont accessibles sans connexion. Voir `AUDIT.md` pour le détail et les correctifs restant à faire avant une mise en production avec des données réelles.

## Scripts

- `scripts/provision_render.py` : provisionne/actualise le service Render (nécessite `pip install -r requirements-dev.txt` pour `requests`).
