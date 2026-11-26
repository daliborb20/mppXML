import json
import os

DEFAULTS = {
    'server': 'localhost',
    'instance': 'PSIT2005',
    'port': '',
    'database': 'mAS2',
    'windows_auth': True,
    'username': 'sa',
    'preduzece': '',
}


def config_path():
    base = os.environ.get('APPDATA') or os.path.expanduser('~')
    return os.path.join(base, 'mppxml', 'config.json')


def load(path=None):
    cfg = dict(DEFAULTS)
    try:
        with open(path or config_path(), encoding='utf-8') as f:
            saved = json.load(f)
        cfg.update({k: v for k, v in saved.items() if k in DEFAULTS})
    except (OSError, ValueError, AttributeError):
        pass
    return cfg


def save(cfg, path=None):
    """Čuva podešavanja konekcije. Lozinka se namerno ne čuva."""
    path = path or config_path()
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, 'w', encoding='utf-8') as f:
        json.dump({k: cfg[k] for k in DEFAULTS if k in cfg}, f, ensure_ascii=False, indent=2)
