import json
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
sys.path.insert(0, str(ROOT / "tests"))

import importlib.util as _u
_spec = _u.spec_from_file_location("build", ROOT / "src" / "build.py")
_b = _u.module_from_spec(_spec)
_spec.loader.exec_module(_b)
SLUGS = list(_b.TEMPLATES)


def manifest(slug):
    return json.loads((ROOT / "build" / slug / "manifest.json").read_text())


@pytest.fixture(params=SLUGS)
def slug(request):
    return request.param
