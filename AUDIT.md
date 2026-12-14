# Audit du projet `analyse_scolaire`

- **Date :** 2026-12-14
- **Périmètre :** dépôt local `C:\Users\KOUNADI\Desktop\analyse_scolaire` (branche `main`, git propre)
- **Stack :** Django 5.2.17, SQLite en local / PostgreSQL (Neon) en prod, déploiement Render, pandas + openpyxl pour l'import, reportlab pour les PDF
- **Méthode :** lecture du code, `manage.py check --deploy`, `makemigrations --check`, `pip check`, tests de requêtes anonymes via le client de test Django, vérification de la visibilité du dépôt GitHub

---

## 1. Synthèse

Le projet est fonctionnel et bien structuré côté métier (modèle propre, import Excel transactionnel en masse, calculs séparés, interface soignée). **Le point bloquant est la sécurité : l'application est entièrement ouverte, sans aucune authentification, et le dépôt GitHub est public.** Un visiteur anonyme peut importer des données et **effacer toute la base** en un clic. C'est à corriger avant toute mise en production réelle.

| Gravité | Nombre | Thèmes |
|---|---|---|
| 🔴 Critique | 3 | Accès anonyme, suppression totale exposée, import anonyme |
| 🟠 Élevé | 4 | Durcissement HTTPS/secrets, 500 sur paramètres, wildcard hosts, upload non borné |
| 🟡 Moyen | 5 | Monolithe `views.py`, zéro test, fuite d'erreurs, inline CSS/JS, wildcard CSRF |
| 🔵 Analyse | 6 | Biais de conventions de données (0 = non classé, redoublant inconnu, etc.) |

---

## 2. Points critiques

### C1. Aucune authentification sur les vues métier
Toutes les pages répondent **200 en anonyme** : `/`, `/dashboard/`, `/resultats/`, `/statistiques/`, `/meilleurs-eleves/`, `/eleves-a-suivre/`, `/fiche-eleve/`, `/bilan-annuel/`, `/bilan-trimestre/`, `/rapports/*`, `/statistiques-matieres/`.

Preuve (client de test, sans connexion) :
```
/ 200   /dashboard/ 200   /resultats/ 200   ...   /statistiques-matieres/ 200
```
Aucun `@login_required`, `LoginRequiredMixin`, `PermissionRequiredMixin` ni `request.user` dans `analyse/views.py`. Seul `/admin/` est protégé.

**Correctif :** protéger l'ensemble des vues (`@login_required` / middleware de login), ou au minimum les actions d'écriture. Créer un compte administrateur et interdire l'inscription libre.

### C2. Suppression de toutes les données accessible anonymement
`supprimer_donnees_importees` (`analyse/views.py:987`) vide `Resultat`, `Eleve`, `Classe`, `AnneeScolaire`. Elle n'est protégée que par `POST` + CSRF.

Preuve : un POST anonyme (client de test) a bien vidé la table :
```
avant: 1   POST anonyme -> 302   apres: 0
```
Le CSRF ne suffit pas : un attaquant visite le site lui-même, récupère le jeton dans la page, puis poste. Et le dépôt étant **public** (`kounadiadam-arch/Analyse-Scolaire`, `visibility: public`), l'URL de l'endpoint est publique.

**Correctif :** `@login_required` + `@require_POST` + `request.user.is_staff` (ou rôle dédié), confirmation serveur, et ne pas exposer le bouton hors session administrateur.

### C3. Import Excel anonyme et non borné
Le `POST` de `dashboard` (`analyse/views.py:604`) accepte un fichier Excel de n'importe qui. L'import fait un **upsert sur `matricule`** : un anonyme peut écraser les notes d'élèves existants ou injecter de fausses données.

**Correctif :** même protection que C2 ; journaliser l'auteur de chaque import.

---

## 3. Points élevés

### E1. Durcissement production incomplet — `manage.py check --deploy`
5 avertissements :
- `SECURE_HSTS_SECONDS` non défini
- `SECURE_SSL_REDIRECT` non défini
- `SESSION_COOKIE_SECURE` non défini
- `CSRF_COOKIE_SECURE` non défini
- `SECRET_KEY` de secours `django-insecure-...` (clé prévisible)

`config/settings.py:25` retombe silencieusement sur une clé de dev si `SECRET_KEY` est absente. En prod, si la variable manque, toute la sécurité de signature (sessions, CSRF, reset password) est compromise.

**Correctif :** en production, lever une erreur si `SECRET_KEY` est absente ; ajouter les 4 réglages ci-dessus (HSTS seulement après validation HTTPS) ; `STATIC_URL` devrait être `'/static/'` (slash initial).

### E2. Paramètres GET malformés → HTTP 500
Les filtres passent la chaîne brute à l'ORM (`analyse/views.py:681,686,1054,1057,…`). Preuve :
```
/resultats/?annee=abc    -> ValueError: Field 'id' expected a number but got 'abc'  (500)
/resultats/?classe=abc   -> idem
/statistiques/?annee=xyz -> idem
```
**Correctif :** valider les identifiants (`.isdigit()`, `get_object_or_404`, ou un formulaire de filtres) avant filtrage.

### E3. Hôtes et origines trop permissifs
`ALLOWED_HOSTS` contient `.onrender.com` et `CSRF_TRUSTED_ORIGINS` `https://*.onrender.com` : accepte **n'importe quel** service Render, pas seulement le vôtre. Restreindre au domaine exact du service.

### E4. Upload sans limite de taille ni de type
`ImportExcelForm.fichier` est un `FileField` nu (aucun validateur d'extension/taille), aucun `DATA_UPLOAD_MAX_MEMORY_SIZE` / `FILE_UPLOAD_MAX_MEMORY_SIZE`, et `pd.read_excel` charge tout le classeur en mémoire **avant** le contrôle des 10 000 lignes. Risque de saturation mémoire (plan gratuit Render ≈ 512 Mo) et de « zip bomb » `.xlsx`.

**Correctif :** valider l'extension et la taille, fixer les limites d'upload, et idéalement lire en flux / plafonner avant chargement complet.

---

## 4. Points moyens (qualité / maintenabilité)

- **M1. Monolithe :** `analyse/views.py` = **5 993 lignes / 193 Ko**. La lecture des filtres (`annee`/`classe`/`trimestre`/`niveau`) est **dupliquée 7 fois**, d'où la propagation du bug E2. Découper en `views/` + `selectors.py` + `services/`.
- **M2. Zéro test :** `analyse/tests.py` est vide. Pour une application qui calcule moyennes, rangs, bilans et décisions de passage, l'absence de tests est le principal risque de régression analytique. Prioriser des tests sur `_construire_bilan`, `_moyenne_ponderee`, `_decision_fin_annee`, `_synthese_par_classe` et l'import.
- **M3. Fuite d'information :** les erreurs sont renvoyées à l'utilisateur (`f"Échec de l'importation : {str(e)}"` `views.py:635`, `f"Échec de la suppression : {str(e)}"` `views.py:1016`). Afficher un message générique, garder le détail dans les logs.
- **M4. CSS/JS inline :** aucun dossier `static/`. Chaque template embarque son `<style>` et ses `<script>` (base 23 Ko, dashboard 58 Ko) ; `document.write(xhr.responseText)` dans `dashboard.html:1754` est fragile et empêche une CSP stricte. Externaliser dans `static/`.
- **M5. Dépendance non déclarée :** `scripts/provision_render.py` importe `requests`, absent de `requirements.txt` (script de dev, mais à déclarer dans un `requirements-dev.txt`).
- **M6. Divers :** pas de `README.md`/documentation de déploiement ; `TIME_ZONE='UTC'` avec `LANGUAGE_CODE='fr-fr'` (dates affichées en UTC) ; `build.sh` duplique la commande de build Render.

---

## 5. Points d'analyse de données (biais à documenter)

Ces points ne sont pas des bugs techniques mais des **conventions qui peuvent fausser l'interprétation** — important pour une application d'analyse scolaire.

1. **`moyenne_trimestrielle == 0` = « non classé ».** Tous les calculs excluent les moyennes à 0 (`exclude(moyenne_trimestrielle=0)`, `__gt=0`). Un élève ayant réellement **0/20** est donc traité comme absent et exclu des moyennes/classements. Cela peut **surestimer** les moyennes de classe. Préférer `NULL` pour l'absence et un booléen `non_classe`.
2. **`convertir_booleen` : valeur inconnue → `False`.** Les redoublants mal saisis sont silencieusement sous-estimés (`importer.py:143`).
3. **`convertir_trimestre` par recherche de chiffre.** Fragile : une valeur comme `"11"` ou `"13"` tombe sur T1 (`importer.py:153`).
4. **Genre inconnu → chaîne vide.** Les statistiques par genre perdent ces élèves sans avertissement.
5. **`matricule` unique global.** Deux établissements avec le même matricule fusionneraient des élèves différents. À documenter ou préfixer par établissement.
6. **Bilan annuel pondéré T1×1, T2×2, T3×2** (`_moyenne_ponderee`) : convention à valider avec la règle officielle et à rendre configurable/explicite.

---

## 6. Points solides (à conserver)

- Modèle cohérent : clés étrangères `CASCADE`, contrainte `UniqueConstraint(eleve, annee_scolaire, trimestre)`, `matricule` unique.
- Import Excel **transactionnel** (`@transaction.atomic`) et **en masse** (`bulk_create` + `ON CONFLICT`), avec lots de 500 et plafond de 10 000 lignes — bon réflexe face aux timeouts Render.
- `select_related` largement utilisé ; évolution des moyennes calculée en **une seule requête** pour toute la page.
- `CsrfViewMiddleware` actif ; admin Django protégé ; `SECURE_PROXY_SSL_HEADER` correctement configuré pour Render.
- **Aucun secret ni base de données dans le dépôt Git** : `.render_secret_key` et `db.sqlite3` sont bien ignorés (vérifié avec `git check-ignore`).
- Migrations cohérentes (`makemigrations --check` : aucune modification) et dépendances saines (`pip check` : OK).
- Templates accessibles (attributs `aria`, `role`, labels).

---

## 7. Plan d'action recommandé

1. **Immédiat (avant prod) :** authentification + protection de `supprimer_donnees` et de l'import (C1–C3) ; retirer le bouton de suppression du dashboard public.
2. **Court terme :** durcissement `settings` (E1), validation des filtres (E2), restriction `ALLOWED_HOSTS`/CSRF (E3), limites d'upload (E4), messages d'erreur génériques (M3).
3. **Ensuite :** découpage de `views.py` (M1) et premiers tests de non-régression (M2) sur les calculs.
4. **Documentation :** README + note sur les conventions de données (section 5) pour que les conclusions restent valides.

---

## 8. Vérifications à faire par vous (hors code)

- L'URL Render du service est-elle réellement publique et indexable ? La restreindre ou activer un mot de passe d'accès.
- Le dépôt GitHub doit-il rester public ? Le passer en privé réduit fortement la surface d'attaque.
- Y a-t-il des données d'élèves réelles (mineurs) en production ? Vérifier la base Neon : consentement, rétention, accès. Une app sans auth exposant des notes d'élèves est un problème de conformité, pas seulement technique.
