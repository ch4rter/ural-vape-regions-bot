"""Personal salary ledger. Money is calculated with Decimal, never binary floats."""
from __future__ import annotations

import json
import re
import sqlite3
from contextlib import contextmanager
from datetime import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from zoneinfo import ZoneInfo

from moysklad_bonus import (
    EXCLUDED_CATEGORY, OTHER_CATEGORY, UNCLASSIFIED_CATEGORY,
    load_classification, fetch_month_documents, prepare_documents,
    _assortment_paths,
)
from moysklad_price import MoySkladClient

GUARANTEE = Decimal('80000')


def now() -> str:
    return datetime.now(ZoneInfo('Europe/Moscow')).isoformat(timespec='seconds')


def month_value(value: str) -> str:
    if not isinstance(value, str) or not re.fullmatch(r'20\d{2}-(0[1-9]|1[0-2])', value):
        raise ValueError('Некорректный месяц.')
    return value


def number(value, maximum='100000000000', places=2) -> str:
    try:
        if isinstance(value, bool):
            raise ValueError()
        amount = Decimal(str(value).replace(',', '.').replace(' ', ''))
        if not amount.is_finite() or amount < 0 or amount > Decimal(maximum):
            raise ValueError()
        return str(amount.quantize(Decimal(10) ** -places, rounding=ROUND_HALF_UP))
    except (ValueError, InvalidOperation):
        raise ValueError('Введите неотрицательное число в допустимом диапазоне.') from None


def calculate(settings: dict, snapshot: dict | None, categories: list[str]) -> dict:
    snapshot = snapshot or {}
    amounts = snapshot.get('amounts', {})
    rows = []
    premium = Decimal(0)
    target = Decimal(0)
    plan_total = Decimal(0)
    for category in dict.fromkeys([*categories, *amounts]):
        config = settings.get(category, {})
        rate = Decimal(config.get('rate', '0')) if category != UNCLASSIFIED_CATEGORY else Decimal(0)
        plan = Decimal(config.get('plan', '0'))
        revenue = Decimal(amounts.get(category, '0'))
        earned = (revenue * rate / 100).quantize(Decimal('.01'), rounding=ROUND_HALF_UP)
        premium += earned
        target += (plan * rate / 100).quantize(Decimal('.01'), rounding=ROUND_HALF_UP)
        plan_total += plan
        rows.append(dict(name=category, rate=str(rate), plan=str(plan), revenue=str(revenue),
                         premium=str(earned), configured=category in settings,
                         readonly=category == UNCLASSIFIED_CATEGORY))
    return dict(rows=rows, premium=str(premium), salary=str(max(GUARANTEE, premium)),
                guarantee=str(GUARANTEE), top_up=str(max(Decimal(0), GUARANTEE-premium)),
                target=str(target), plan_total=str(plan_total),
                revenue=snapshot.get('revenue', '0'),
                updated_at=snapshot.get('updated_at'), documents=snapshot.get('documents', []),
                unknown=snapshot.get('unknown', []),
                difference=snapshot.get('difference', '0'))


def categories_for(root: Path, month: str) -> list[str]:
    path = root / 'classifications' / f'{month_value(month)}.json'
    if not path.exists():
        return []
    classification = load_classification(path)
    return list(dict.fromkeys([c for c in classification.categories if c != EXCLUDED_CATEGORY]
                             + [OTHER_CATEGORY, UNCLASSIFIED_CATEGORY]))


def fetch_snapshot(token: str, root: Path, month: str, channel: tuple[str, str]) -> dict:
    # Reuse the exact classification and aggregation used by the bonus report.
    classification = load_classification(root / 'classifications' / f'{month_value(month)}.json')
    client = MoySkladClient(token)
    raw = fetch_month_documents(client, month, channel[1])
    # One shared daily directory for all managers, not a catalog request per refresh.
    cache_path = root / 'salary_assortment_paths.json'
    cached = {}
    if cache_path.exists():
        try:
            cached = json.loads(cache_path.read_text(encoding='utf-8'))
        except (ValueError, OSError):
            pass
    if cached.get('day') != now()[:10]:
        cached = {'day': now()[:10], 'paths': _assortment_paths(client)}
        root.mkdir(parents=True, exist_ok=True)
        temporary = cache_path.with_suffix('.tmp')
        temporary.write_text(json.dumps(cached, ensure_ascii=False), encoding='utf-8')
        temporary.replace(cache_path)
    documents, unknown = prepare_documents(client, raw, classification, channel[0], channel[1], cached['paths'])
    amounts: dict[str, Decimal] = {}
    revenue = Decimal(0)
    serialized = []
    for doc in documents:
        revenue += doc.total
        for key, value in doc.categories.items():
            amounts[key] = amounts.get(key, Decimal(0)) + value
        serialized.append(dict(name=doc.name, date=doc.moment, client=doc.agent,
                               total=str(doc.total), categories={k: str(v) for k, v in doc.categories.items()}))
    return dict(updated_at=now(), channel_name=channel[0], channel_href=channel[1],
                revenue=str(revenue), amounts={k: str(v) for k, v in amounts.items()},
                documents=serialized, unknown=sorted(unknown),
                difference=str(revenue-sum(amounts.values(), Decimal(0))))


class SalaryDB:
    def __init__(self, path: Path):
        self.path = path
        path.parent.mkdir(parents=True, exist_ok=True)
        with self.connect() as db:
            db.executescript('''
                CREATE TABLE IF NOT EXISTS salary_months (
                    user_id INTEGER NOT NULL, month TEXT NOT NULL,
                    settings TEXT NOT NULL DEFAULT '{}', snapshot TEXT,
                    actual TEXT, comment TEXT NOT NULL DEFAULT '', closed TEXT,
                    version INTEGER NOT NULL DEFAULT 0,
                    PRIMARY KEY(user_id, month)
                );
                CREATE TABLE IF NOT EXISTS salary_audit (
                    id INTEGER PRIMARY KEY, actor_id INTEGER NOT NULL, user_id INTEGER NOT NULL,
                    month TEXT NOT NULL, action TEXT NOT NULL, previous TEXT NOT NULL,
                    created_at TEXT NOT NULL
                );
            ''')

    @contextmanager
    def connect(self):
        db = sqlite3.connect(self.path, timeout=15)
        db.row_factory = sqlite3.Row
        try:
            with db:
                yield db
        finally:
            db.close()

    def get(self, user_id: int, month: str) -> dict:
        with self.connect() as db:
            row = db.execute('SELECT * FROM salary_months WHERE user_id=? AND month=?', (user_id, month)).fetchone()
        if not row:
            return dict(settings={}, snapshot=None, actual=None, comment='', closed=None, version=0)
        result = dict(row)
        for key in ('settings', 'snapshot', 'closed'):
            result[key] = json.loads(result[key]) if result[key] else ({} if key == 'settings' else None)
        return result

    def previous_settings(self, user_id: int, month: str) -> dict:
        with self.connect() as db:
            row = db.execute('SELECT settings FROM salary_months WHERE user_id=? AND month<? '
                             'ORDER BY month DESC LIMIT 1', (user_id, month)).fetchone()
        return json.loads(row[0]) if row else {}

    def update(self, user_id: int, month: str, actor: int, action: str, version: int | None = None, **changes):
        allowed = {'settings', 'snapshot', 'actual', 'comment', 'closed'}
        if not changes or not set(changes) <= allowed:
            raise ValueError('Неизвестное поле.')
        with self.connect() as db:
            db.execute('BEGIN IMMEDIATE')
            db.execute('INSERT OR IGNORE INTO salary_months(user_id,month) VALUES(?,?)', (user_id, month))
            old = dict(db.execute('SELECT * FROM salary_months WHERE user_id=? AND month=?', (user_id,month)).fetchone())
            if version is not None and old['version'] != version:
                raise ValueError('Расчёт изменился. Обновите страницу и повторите действие.')
            if old['closed'] and action not in ('actual', 'reopen'):
                raise ValueError('Месяц зафиксирован. Сначала откройте его для пересчёта.')
            db.execute('INSERT INTO salary_audit(actor_id,user_id,month,action,previous,created_at) VALUES(?,?,?,?,?,?)',
                       (actor,user_id,month,action,json.dumps(old,ensure_ascii=False),now()))
            values = {k: json.dumps(v,ensure_ascii=False) if k in ('settings','snapshot','closed') and v is not None else v
                      for k,v in changes.items()}
            db.execute('UPDATE salary_months SET '+','.join(k+'=?' for k in values)+
                       ',version=version+1 WHERE user_id=? AND month=?', (*values.values(),user_id,month))

    def months(self, user_id: int) -> list[str]:
        with self.connect() as db:
            return [r[0] for r in db.execute('SELECT month FROM salary_months WHERE user_id=? ORDER BY month', (user_id,))]
