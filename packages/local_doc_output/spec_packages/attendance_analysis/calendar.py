"""离线读取可追溯年度日历；缺失或损坏只影响日历判定，不中断输出。"""
from datetime import date, timedelta
from functools import lru_cache
from pathlib import Path
import json

CALENDARS = Path(__file__).parent / 'data' / 'calendars'


def validate_calendar(data, year):
    if type(data.get('year')) is not int or data['year'] != year:
        raise ValueError('年度不匹配')
    if not isinstance(data.get('source_url'), str) or not data['source_url'].startswith(('https://', 'http://')):
        raise ValueError('缺少来源')
    holidays, workdays = {}, set()
    if not isinstance(data['holidays'], list) or not isinstance(data['workdays'], list):
        raise ValueError('日历格式错误')
    if not data['holidays']:
        raise ValueError('不完整年度')
    for item in data['holidays']:
        if not isinstance(item, list) or len(item) != 3:
            raise ValueError('假期格式错误')
        start, end = date.fromisoformat(item[0]), date.fromisoformat(item[1])
        label = item[2]
        if start.year != year or end.year != year or start > end or not isinstance(label, str) or not label.strip():
            raise ValueError('假期范围错误')
        for offset in range((end - start).days + 1):
            day = start + timedelta(days=offset)
            if day in holidays:
                raise ValueError('假期重叠')
            holidays[day] = label
    for value in data['workdays']:
        day = date.fromisoformat(value)
        if day.year != year or day in workdays or day in holidays:
            raise ValueError('补班冲突')
        workdays.add(day)
    return holidays, workdays, data['source_url']


@lru_cache(maxsize=32)
def _year_calendar(year):
    """Installed package data is immutable; validate and read once per year."""
    path = CALENDARS / f'{year}.json'
    try:
        data = json.loads(path.read_text(encoding='utf-8'))
        return validate_calendar(data, year), ''
    except FileNotFoundError:
        return None, f'{year}年国家放假及补班安排未核实，已保留明细，考勤判定待核'
    except (OSError, ValueError, TypeError, KeyError, AttributeError):
        return None, f'{year}年日历资料不可用或存在冲突，已保留明细，考勤判定待核'


def day_rule(day, overrides=(), calendar_data=None):
    calendar, issue = calendar_data if calendar_data is not None else _year_calendar(day.year)
    base = None
    if calendar:
        holidays, workdays, source = calendar
        base = (day.weekday() < 5, '', source)
        if day in holidays:
            base = (False, holidays[day], source)
        if day in workdays:
            base = (True, '调休上班', source)
    matching = [x for x in overrides if x.get('date') == day.isoformat()]
    if matching:
        states = {(x.get('working'), x.get('label', '公司安排')) for x in matching}
        if len({x[0] for x in states}) != 1 or type(next(iter(states))[0]) is not bool:
            return None, '日历安排冲突，待核', ''
        working, label = sorted(states)[0]
        return working, label, '公司安排'
    return base or (None, issue, '')
