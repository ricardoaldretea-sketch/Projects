import json
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
sys.path.insert(0, str(ROOT / "tests"))

SLUGS = ["invoice-generator", "monthly-budget", "gantt-chart-planner"]


def manifest(slug):
    return json.loads((ROOT / "build" / slug / "manifest.json").read_text())


@pytest.fixture(params=SLUGS)
def slug(request):
    return request.param
