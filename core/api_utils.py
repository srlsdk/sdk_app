"""
core/api_utils.py
-----------------
Outils communs aux modules d'extraction (factures fournisseurs, situations clients) :

- create_message()  : appel à l'API Claude avec limitation de la concurrence, pause partagée
                      en cas de rate limit, nouvelles tentatives, et erreur explicite
                      (ExtractionError) au lieu d'un résultat vide silencieux.
- dedupe_rows()     : fusion des lignes en double (même facture / même BL vue dans deux lots).

Aucun appel à l'interface Streamlit ici : les fonctions sont appelées depuis des threads,
elles écrivent uniquement dans la fonction `log` fournie (list.append est thread-safe).
"""

import math
import threading
import time

import anthropic

# --- réglages ------------------------------------------------------------------------
MAX_CONCURRENT_REQUESTS = 3   # requêtes API simultanées, tous fichiers et lots confondus
MAX_ATTEMPTS = 5              # tentatives par requête avant d'abandonner
RETRY_WAIT = 5                # secondes de base pour les erreurs réseau / serveur
MAX_RATE_LIMIT_WAIT = 180     # on n'attend jamais plus de 3 minutes d'un coup

ERROR_MARK = "⚠ ERREUR"       # préfixe des lignes d'erreur ajoutées dans les Excel

_slots = threading.BoundedSemaphore(MAX_CONCURRENT_REQUESTS)
_cooldown_lock = threading.Lock()
_cooldown_until = 0.0


class ExtractionError(Exception):
    """Une requête d'extraction a définitivement échoué (message lisible pour l'utilisateur)."""


# --- pause partagée en cas de rate limit ---------------------------------------------
def _set_cooldown(seconds: float) -> None:
    global _cooldown_until
    with _cooldown_lock:
        _cooldown_until = max(_cooldown_until, time.time() + seconds)


def _wait_for_cooldown() -> None:
    """Toutes les requêtes attendent la fin d'une pause décidée par l'une d'elles."""
    while True:
        with _cooldown_lock:
            remaining = _cooldown_until - time.time()
        if remaining <= 0:
            return
        time.sleep(min(remaining, 5))


def _retry_after_seconds(error, default: float) -> int:
    try:
        header = error.response.headers.get("retry-after")
        if header:
            return min(int(math.ceil(float(header))) + 1, MAX_RATE_LIMIT_WAIT)
    except Exception:
        pass
    return int(min(default, MAX_RATE_LIMIT_WAIT))


def _short(error) -> str:
    text = str(getattr(error, "message", None) or error)
    return text if len(text) <= 200 else text[:200] + "…"


# --- appel API -----------------------------------------------------------------------
def create_message(client, log, **kwargs):
    """client.messages.create(**kwargs) avec tentatives. Lève ExtractionError si abandon.

    - 429 (rate limit)            : pause partagée (en-tête retry-after sinon 30 s x tentative)
    - erreurs réseau, 5xx, 529    : nouvelle tentative après une courte pause croissante
    - autres 4xx (requête trop grosse, clé invalide...) : inutile de réessayer, erreur immédiate
    """
    last_error = None
    for attempt in range(1, MAX_ATTEMPTS + 1):
        _wait_for_cooldown()
        try:
            with _slots:
                return client.messages.create(**kwargs)

        except anthropic.RateLimitError as e:
            last_error = e
            wait = _retry_after_seconds(e, default=30 * attempt)
            _set_cooldown(wait)
            log(f"     Limite de débit atteinte (tentative {attempt}/{MAX_ATTEMPTS}) — pause {wait}s")

        except (anthropic.APIConnectionError, anthropic.InternalServerError) as e:
            last_error = e
            wait = RETRY_WAIT * attempt
            log(f"     Erreur réseau/serveur (tentative {attempt}/{MAX_ATTEMPTS}) : {_short(e)}")
            if attempt < MAX_ATTEMPTS:
                time.sleep(wait)

        except anthropic.APIStatusError as e:
            raise ExtractionError(f"erreur API {e.status_code} : {_short(e)}") from e

    raise ExtractionError(f"échec après {MAX_ATTEMPTS} tentatives : {_short(last_error)}")


# --- fusion des doublons -------------------------------------------------------------
def _is_empty(value) -> bool:
    if value is None:
        return True
    if isinstance(value, str):
        return value.strip() == "" or value.strip().upper() == "N/A"
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return value == 0
    return False


def _norm_key(value) -> str:
    return "".join(str(value or "").split()).upper()


def _merge_group(group: list, fields: list) -> dict:
    """La ligne la plus complète sert de base ; ses champs vides sont comblés par les autres."""
    scored = sorted(
        enumerate(group),
        key=lambda t: (sum(not _is_empty(t[1].get(f)) for f in fields), t[0]),
        reverse=True,
    )
    merged = dict(scored[0][1])
    for _, other in scored[1:]:
        for f in fields:
            if _is_empty(merged.get(f)) and not _is_empty(other.get(f)):
                merged[f] = other[f]
    return merged


def dedupe_rows(rows: list, key_fields: tuple, fields: list) -> list:
    """Fusionne les lignes qui ont la même clé (tous les `key_fields` renseignés).

    Une ligne dont un champ de la clé est vide n'est jamais fusionnée (on garde plutôt
    un doublon qu'une perte). L'ordre d'origine est conservé.
    """
    slots, groups = [], {}
    for r in rows:
        key = tuple(_norm_key(r.get(f)) for f in key_fields)
        if not all(key):
            slots.append(("row", r))
            continue
        if key not in groups:
            groups[key] = []
            slots.append(("key", key))
        groups[key].append(r)

    out = []
    for kind, value in slots:
        if kind == "row":
            out.append(value)
        else:
            group = groups[value]
            out.append(group[0] if len(group) == 1 else _merge_group(group, fields))
    return out


def error_summary(filename: str, errors: list) -> str:
    """Texte court pour la ligne d'erreur de l'Excel."""
    first = errors[0] if errors else "problème inconnu"
    extra = f" (+{len(errors) - 1} autre(s))" if len(errors) > 1 else ""
    text = f"{ERROR_MARK} — {filename} : {first}{extra}"
    return text if len(text) <= 250 else text[:250] + "…"
