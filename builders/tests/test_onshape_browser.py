"""Include the browser driver's adjacent offline tests in the Onshape suite."""
import importlib.util
import sys
from pathlib import Path


def load_tests(loader, tests, pattern):
    folder = Path(__file__).resolve().parents[1] / "onshape_browser"
    sys.path.insert(0, str(folder))
    spec = importlib.util.spec_from_file_location(
        "onshape_browser_offline_tests", folder / "test_onshape_browser.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return loader.loadTestsFromModule(module)
