"""Stable checkout paths shared by all entry points, independent of cwd."""
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[1]


def config_path(name, root=None):
    """Existing workstation configs take precedence; new installs use config/."""
    root = Path(root) if root is not None else PROJECT_ROOT
    legacy = root / name
    return legacy if legacy.is_file() else root / "config" / name
