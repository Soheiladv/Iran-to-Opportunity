from __future__ import annotations
import shutil
from datetime import datetime
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[1]
DB = PROJECT_ROOT / 'data' / 'migrationhunter.db'
BACKUPS = PROJECT_ROOT / 'data' / 'backups'


def main():
    if not DB.exists():
        raise SystemExit(f'DB not found: {DB}')
    BACKUPS.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime('%Y%m%d_%H%M%S')
    out = BACKUPS / f'migrationhunter_{ts}.db.bak'
    shutil.copy2(DB, out)
    print(out)


if __name__ == '__main__':
    main()
