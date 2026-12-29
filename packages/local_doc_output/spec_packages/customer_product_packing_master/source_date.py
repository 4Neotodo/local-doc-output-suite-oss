"""核对模型引用的单据日期，不从文件时间或其他单元格推断。"""
from datetime import date, datetime
import re


def business_day(value):
    if isinstance(value, datetime):
        value = value.date()
    try:
        return date.fromisoformat(str(value).strip()).isoformat()
    except ValueError:
        return ''


def verified_day(value, original):
    day = business_day(value)
    if not day:
        return ''
    if isinstance(original, date):
        return day if business_day(original) == day else ''
    y, m, d = map(int, day.split('-'))
    month = 'January February March April May June July August September October November December'.split()[m - 1]
    short = 'Sept?' if m == 9 else month[:3]
    name = rf'(?:{month}|{short}\.?)'
    formats = (rf'{y}\s*[年./-]\s*0?{m}\s*[月./-]\s*0?{d}',
               rf'{name}\s+0?{d}[,\s]+{y}', rf'0?{d}[\s-]+{name}[,\s-]+{y}')
    return day if any(re.search(rf'(?<!\d){pattern}(?!\d)', str(original), re.I) for pattern in formats) else ''
