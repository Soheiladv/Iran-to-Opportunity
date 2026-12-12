from __future__ import annotations
import json
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from db.services import ensure_database_ready, get_session_factory_for_db, dashboard_metrics

def main():
    url = ensure_database_ready()
    SF = get_session_factory_for_db(url)
    with SF() as s:
        m = dashboard_metrics(s)
    print(json.dumps({'ok': True, 'db_url': url, 'metrics': m}, ensure_ascii=False))

if __name__ == '__main__':
    main()
