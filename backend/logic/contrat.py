"""
Contrat de données côté backend.

La seule version du contrat est frontend/contrat.py (lue par le tableau de
bord). Ce module la charge telle quelle, pour que les calculs du backend
valident leurs tables avec exactement les mêmes règles, sans copie à tenir
à jour en double.
"""
import importlib.util as _importlib_util
import sys as _sys
from pathlib import Path as _Path

_deja = _sys.modules.get("contrat")
if _deja is not None and getattr(_deja, "__file__", None) not in (None, __file__):
    _source = _deja
else:
    _chemin = _Path(__file__).resolve().parents[2] / "frontend" / "contrat.py"
    _spec = _importlib_util.spec_from_file_location("_contrat_frontend", _chemin)
    _source = _importlib_util.module_from_spec(_spec)
    _spec.loader.exec_module(_source)

globals().update({k: v for k, v in vars(_source).items() if not k.startswith("__")})
