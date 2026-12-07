"""Cache disque des lectures Excel lentes, pour accélérer le démarrage de l'application.

Streamlit Community Cloud met l'application en veille après 12 heures sans visite.
Au réveil, la relecture des classeurs Excel prenait environ une minute. Les tables
lues sont donc enregistrées dans le dossier ``cache/`` du dépôt.

Chaque fichier du cache est identifié par une empreinte qui combine le contenu des
fichiers lus, les autres arguments et le code de la fonction de lecture. Si l'un de
ces éléments change, l'empreinte change : le cache est ignoré et le fichier Excel est
relu normalement. Un cache absent, illisible ou périmé ne peut donc que ralentir le
démarrage, jamais modifier les résultats.

Pour régénérer le cache après une modification des données : supprimer le dossier
``cache/``, lancer l'application une fois en local, puis committer le dossier.
"""

import functools
import hashlib
import inspect
import os
import pickle
from pathlib import Path

CACHE_DIR = Path(__file__).resolve().parent / "cache"
CACHE_FORMAT = 2  # À incrémenter si la structure des fichiers du cache change.


def _file_digest(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for block in iter(lambda: handle.read(1 << 20), b""):
            digest.update(block)
    return digest.hexdigest()


def _argument_token(value):
    """Contenu pour un fichier existant, représentation textuelle sinon."""
    if isinstance(value, (str, os.PathLike)):
        path = Path(value)
        if path.is_file():
            return f"fichier:{path.name}:{_file_digest(path)}"
    if isinstance(value, (int, float, bool, str, type(None))):
        return f"valeur:{value!r}"
    raise TypeError(f"Argument non pris en charge par le cache disque : {type(value).__name__}")


def disk_cached(function):
    """Mettre en cache sur disque le résultat d'une fonction de lecture de fichiers."""
    if getattr(function, "_disk_cached", False):
        return function
    source = inspect.getsource(function)

    @functools.wraps(function)
    def wrapper(*args, **kwargs):
        try:
            tokens = [_argument_token(value) for value in args]
            tokens += [f"{name}={_argument_token(kwargs[name])}" for name in sorted(kwargs)]
        except (OSError, TypeError):
            return function(*args, **kwargs)
        # Le nom du module n'entre pas dans l'empreinte : app.py s'appelle « __main__ »
        # sous « streamlit run » mais « app » à l'import (tests, préparation du cache).
        digest = hashlib.sha256("\n".join(
            [str(CACHE_FORMAT), function.__qualname__, source, *tokens]
        ).encode()).hexdigest()[:24]
        target = CACHE_DIR / f"{function.__name__}-{digest}.pkl"
        if target.is_file():
            try:
                with open(target, "rb") as handle:
                    return pickle.load(handle)
            except Exception:  # Cache illisible : on relit simplement les sources.
                pass
        result = function(*args, **kwargs)
        try:
            CACHE_DIR.mkdir(exist_ok=True)
            temporary = target.with_suffix(f".{os.getpid()}.tmp")
            with open(temporary, "wb") as handle:
                pickle.dump(result, handle, protocol=5)  # Lisible par Python 3.8 et plus.
            os.replace(temporary, target)
        except OSError:  # Dossier en lecture seule : le résultat reste valable.
            pass
        return result

    wrapper._disk_cached = True
    return wrapper
