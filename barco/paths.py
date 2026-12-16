"""Stable checkout paths shared by all entry points, independent of cwd."""
from pathlib import Path
import os

CODE_ROOT = Path(__file__).resolve().parents[1]
# Packaged releases are immutable; workstation state lives outside release folders.
PROJECT_ROOT = Path(os.environ.get('BARCO_DATA_ROOT', str(CODE_ROOT)))
if not PROJECT_ROOT.is_absolute():
    raise ValueError('BARCO_DATA_ROOT must be an absolute path')


def config_path(name, root=None):
    """Existing workstation configs take precedence; new installs use config/."""
    root = Path(root) if root is not None else PROJECT_ROOT
    legacy = root / name
    return legacy if legacy.is_file() else root / "config" / name
