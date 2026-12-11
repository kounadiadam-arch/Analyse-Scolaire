#!/usr/bin/env python
"""
Crée (ou met à jour) le service Web Render de l'application Analyse Scolaire,
y injecte les variables d'environnement de production, déclenche le
déploiement, puis vérifie que l'application répond.

Prérequis :
    RENDER_API_KEY   clé API Render (dashboard.render.com/u/settings#api-keys)
    DATABASE_URL     chaîne de connexion Neon (sslmode=require)

Usage :
    python scripts/provision_render.py
    python scripts/provision_render.py --check-only
    python scripts/provision_render.py --app-name mon-service
"""

from __future__ import annotations

import argparse
import os
import secrets
import string
import sys
import time
from pathlib import Path

import requests

BASE_DIR = Path(__file__).resolve().parent.parent
API = "https://api.render.com/v1"
REPO = "https://github.com/kounadiadam-arch/Analyse-Scolaire"
NAME = "analyse-scolaire-neon"
BRANCH = "main"
REGION = "frankfurt"
HEALTH_PATH = "/"

BUILD_COMMAND = (
    "pip install -r requirements.txt && python manage.py collectstatic --noinput"
)
START_COMMAND = (
    "python manage.py migrate --noinput && "
    "gunicorn config.wsgi:application --timeout 120"
)


def die(message: str) -> None:
    print(f"ERREUR : {message}", file=sys.stderr)
    raise SystemExit(1)


def load_secrets() -> None:
    """Charge .secrets.env local s'il existe (sans dépendance externe)."""
    path = BASE_DIR / ".secrets.env"
    if not path.exists():
        return
    for raw_line in path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        os.environ.setdefault(key.strip(), value.strip().strip("'\""))


def api_key() -> str:
    key = os.getenv("RENDER_API_KEY", "").strip()
    if not key:
        die(
            "RENDER_API_KEY absente. Crée une clé sur "
            "https://dashboard.render.com/u/settings#api-keys."
        )
    return key


def request(method: str, path: str, **kwargs):
    headers = {
        "Authorization": f"Bearer {api_key()}",
        "Accept": "application/json",
        "Content-Type": "application/json",
    }
    response = requests.request(
        method, f"{API}{path}", headers=headers, timeout=90, **kwargs
    )
    if response.status_code >= 400:
        try:
            detail = response.json()
        except Exception:
            detail = response.text[:500]
        die(f"Render API {response.status_code} sur {method} {path} : {detail}")
    if response.status_code == 204 or not response.content:
        return None
    return response.json()


def owner_id() -> str:
    explicit = os.getenv("RENDER_OWNER_ID", "").strip()
    if explicit:
        return explicit
    owners = request("GET", "/owners") or []
    for item in owners:
        owner = item.get("owner") or {}
        if owner.get("type") == "user" and owner.get("id"):
            return owner["id"]
    for item in owners:
        owner = item.get("owner") or {}
        if owner.get("id"):
            return owner["id"]
    die("Aucun workspace Render trouvé pour cette clé API.")


def find_service(name: str) -> dict | None:
    services = request("GET", "/services", params={"limit": 100}) or []
    for item in services:
        service = item.get("service") or {}
        if service.get("name") == name:
            return service
    return None


def production_secret_key() -> str:
    path = BASE_DIR / ".render_secret_key"
    if path.exists():
        value = path.read_text(encoding="utf-8").strip()
        if len(value) >= 40:
            return value
    alphabet = string.ascii_letters + string.digits + "!@#$%^&*(-_=+)"
    value = "".join(secrets.choice(alphabet) for _ in range(64))
    path.write_text(value + "\n", encoding="utf-8")
    return value


def env_vars() -> list[dict]:
    database_url = os.getenv("DATABASE_URL", "").strip()
    if not database_url:
        die("DATABASE_URL absente (chaîne de connexion Neon).")
    return [
        {"key": "DATABASE_URL", "value": database_url},
        {"key": "SECRET_KEY", "value": production_secret_key()},
        {"key": "DEBUG", "value": "False"},
        {"key": "ALLOWED_HOSTS", "value": ".onrender.com"},
        {"key": "CSRF_TRUSTED_ORIGINS", "value": "https://*.onrender.com"},
        {"key": "PYTHON_VERSION", "value": "3.11.9"},
    ]


def create_service(owner: str, name: str) -> dict:
    payload = {
        "type": "web_service",
        "name": name,
        "ownerId": owner,
        "repo": REPO,
        "branch": BRANCH,
        "autoDeployTrigger": "commit",
        "envVars": env_vars(),
        "serviceDetails": {
            "runtime": "python",
            "plan": "free",
            "region": REGION,
            "healthCheckPath": HEALTH_PATH,
            "envSpecificDetails": {
                "buildCommand": BUILD_COMMAND,
                "startCommand": START_COMMAND,
            },
        },
    }
    data = request("POST", "/services", json=payload)
    print("Service Render créé.")
    return (data or {}).get("service") or {}


def latest_deploy(service_id: str) -> dict | None:
    deploys = request(
        "GET", f"/services/{service_id}/deploys", params={"limit": 1}
    ) or []
    return (deploys[0].get("deploy") or {}) if deploys else None


def wait_deploy(service_id: str, deploy_id: str, timeout: int = 1800) -> dict:
    started = time.time()
    last = ""
    while time.time() - started < timeout:
        deploy = request("GET", f"/services/{service_id}/deploys/{deploy_id}") or {}
        status = deploy.get("status", "?")
        if status != last:
            print(f"  déploiement : {status}")
            last = status
        if status in {"live", "build_failed", "update_failed", "canceled"}:
            return deploy
        time.sleep(15)
    die(f"Délai dépassé, dernier statut : {last}")


def check_live(url: str) -> None:
    target = url.rstrip("/") + HEALTH_PATH
    print(f"Vérification de {target} ...")
    for attempt in range(1, 13):
        try:
            response = requests.get(target, timeout=60, allow_redirects=True)
            print(f"  essai {attempt} : HTTP {response.status_code}")
            if response.status_code == 200:
                return
        except Exception as exc:
            print(f"  essai {attempt} : {type(exc).__name__}")
        time.sleep(10)
    die("L'application ne répond pas correctement (voir les logs Render).")


def main() -> None:
    load_secrets()
    parser = argparse.ArgumentParser()
    parser.add_argument("--app-name", default=NAME)
    parser.add_argument("--check-only", action="store_true")
    args = parser.parse_args()

    service = find_service(args.app_name)
    if service is None:
        if args.check_only:
            die("Aucun service Render trouvé.")
        service = create_service(owner_id(), args.app_name)
    else:
        print(f"Service existant réutilisé : {service.get('id')}")

    service_id = service.get("id")
    if not service_id:
        die("Réponse Render inattendue : service.id manquant.")

    if not args.check_only:
        request("PUT", f"/services/{service_id}/env-vars", json=env_vars())
        print("Variables d'environnement enregistrées.")

    deploy = latest_deploy(service_id)
    if deploy and deploy.get("status") in {
        "created",
        "build_in_progress",
        "update_in_progress",
        "pre_deploy_in_progress",
    }:
        print(f"Suivi du déploiement en cours {deploy.get('id')} ...")
        wait_deploy(service_id, deploy["id"])
    elif not args.check_only:
        data = request("POST", f"/services/{service_id}/deploys", json={}) or {}
        deploy_id = data.get("id") or (data.get("deploy") or {}).get("id")
        if deploy_id:
            print(f"Déploiement déclenché : {deploy_id}")
            wait_deploy(service_id, deploy_id)

    data = request("GET", f"/services/{service_id}") or {}
    current = data.get("service") or data
    details = current.get("serviceDetails") or {}
    url = details.get("url") or ""
    final = latest_deploy(service_id) or {}
    print(f"URL : {url}")
    print(f"Dernier déploiement : {final.get('status')}")
    if url:
        check_live(url)
        print("Application en ligne.")


if __name__ == "__main__":
    main()
