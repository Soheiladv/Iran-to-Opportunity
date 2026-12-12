from __future__ import annotations

import json
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from sqlalchemy import select

from .models import Followup, Opportunity
from .opportunity_validation import validate_opportunities
from .matching import compute_and_store_matches

PROJECT_ROOT = Path(__file__).resolve().parents[1]
RUNS_PATH = PROJECT_ROOT / 'data' / 'automation_runs.json'
LOCK_PATH = PROJECT_ROOT / 'data' / 'automation.lock'


def _now() -> str:
    return datetime.now(timezone.utc).isoformat()


def _load() -> dict[str, Any]:
    if not RUNS_PATH.exists():
        return {'runs': [], 'paused': False}
    try:
        return json.loads(RUNS_PATH.read_text(encoding='utf-8'))
    except Exception:
        return {'runs': [], 'paused': False, 'error': 'corrupt_runs_file'}


def _save(data: dict[str, Any]) -> None:
    RUNS_PATH.parent.mkdir(parents=True, exist_ok=True)
    RUNS_PATH.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')


def get_status() -> dict[str, Any]:
    data = _load()
    runs = data.get('runs') or []
    return {
        'paused': bool(data.get('paused')),
        'last_run': runs[-1] if runs else None,
        'runs_count': len(runs),
        'lock_exists': LOCK_PATH.exists(),
    }


def set_paused(paused: bool) -> dict[str, Any]:
    data = _load()
    data['paused'] = bool(paused)
    _save(data)
    return get_status()


def list_runs(limit: int = 50) -> list[dict[str, Any]]:
    runs = (_load().get('runs') or [])
    return list(reversed(runs[-limit:]))


def run_safe_jobs(session, *, actor: str = 'manual') -> dict[str, Any]:
    data = _load()
    if data.get('paused'):
        return {'ok': False, 'error': 'automation_paused'}
    if LOCK_PATH.exists():
        return {'ok': False, 'error': 'lock_exists'}
    LOCK_PATH.parent.mkdir(parents=True, exist_ok=True)
    LOCK_PATH.write_text(_now(), encoding='utf-8')
    started = _now()
    result: dict[str, Any] = {'started_at': started, 'actor': actor, 'ok': True, 'steps': {}}
    try:
        # Safe jobs only: validate opportunities, compute matches, compute followup overdue stats.
        result['steps']['validate_opportunities'] = validate_opportunities(session, limit=1000, only_unvalidated=False, actor=f'automation:{actor}')
        result['steps']['matching'] = compute_and_store_matches(session, limit_opportunities=500)
        now = datetime.now(timezone.utc)
        overdue = session.execute(select(Followup).where(Followup.due_at.is_not(None), Followup.due_at < now, Followup.status != 'completed')).scalars().all()
        result['steps']['followups_overdue'] = {'count': len(overdue)}
        result['steps']['opportunities_total'] = len(session.execute(select(Opportunity.id)).all())
    except Exception as e:
        result['ok'] = False
        result['error'] = str(e)
    finally:
        result['finished_at'] = _now()
        try:
            LOCK_PATH.unlink(missing_ok=True)
        except Exception:
            pass
        data = _load()
        runs = data.get('runs') or []
        runs.append(result)
        data['runs'] = runs[-200:]
        _save(data)
    return result
