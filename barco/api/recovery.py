"""Managed API crash barrier. Never replay a command or silently clear ambiguity."""
from datetime import datetime, timezone
import json
import os
from pathlib import Path


class RecoveryJournal:
    def __init__(self, path):
        self.path = Path(path)

    def enabled(self):
        return os.getenv('BARCO_MANAGED_API') == '1' or self.path.exists()

    def read(self):
        if not self.path.exists():
            return {}
        value = json.loads(self.path.read_text(encoding='utf-8'))
        if not isinstance(value, dict) or value.get('status') not in ('active', 'finished', 'reviewed'):
            raise ValueError('Invalid API recovery journal')
        return value

    def write(self, value):
        self.path.parent.mkdir(parents=True, exist_ok=True)
        temporary = self.path.with_suffix('.tmp')
        temporary.write_text(json.dumps(value), encoding='utf-8')
        temporary.replace(self.path)

    def begin(self, job_id, action):
        if self.enabled():
            self.write({'status': 'active', 'job_id': job_id, 'action': action,
                        'started_at': datetime.now(timezone.utc).isoformat()})

    def finish(self, job_id, result, reviewed=False):
        if self.enabled():
            value = self.read()
            if value.get('job_id') != job_id:
                return
            value.update(status='reviewed' if reviewed else 'finished', result=result,
                         finished_at=datetime.now(timezone.utc).isoformat())
            self.write(value)
