"""规格内的确定性人员日规则；不从样例或模型生成计算预期。"""
from datetime import date, datetime, time, timedelta
from decimal import Decimal
import calendar
from .calendar import day_rule

AM = (9 * 3600, 12 * 3600)
PM = (14 * 3600, 18 * 3600)


def seconds(value):
    t = time.fromisoformat(value)
    return t.hour * 3600 + t.minute * 60 + t.second + Decimal(t.microsecond) / 1000000


def hours(start, end):
    s, e = seconds(start), seconds(end)
    if s >= e:
        return None
    return sum(max(0, min(e, b) - max(s, a)) for a, b in (AM, PM)) / Decimal(3600)


def covers(intervals, target):
    a, b = target
    if a == b:
        return any(x <= a <= y for x, y in intervals)
    for x, y in sorted(intervals):
        if x > a:
            break
        if y > a:
            a = y
        if a >= b:
            return True
    return False


def reason_slice(reason, day):
    if not reason.get('start') or not reason.get('end'):
        return None
    try:
        start, end = datetime.fromisoformat(reason['start']), datetime.fromisoformat(reason['end'])
    except (ValueError, TypeError):
        return None
    if end < start or not start.date() <= day <= end.date():
        return None
    lo = seconds(start.time().isoformat()) if start.date() == day else 0
    hi = seconds(end.time().isoformat()) if end.date() == day else 86400
    return lo, hi


def pending_slice(reason, day):
    """Potential scope of incomplete evidence; never grants an explanation."""
    bounds=[]
    for field in ('start','end'):
        try:
            bounds.append(datetime.fromisoformat(reason[field]) if reason.get(field) else None)
        except (ValueError,TypeError):
            bounds.append(None)
    start,end=bounds
    if start and end and end < start:
        start=end=None
    if (start and day < start.date()) or (end and day > end.date()):
        return None
    return (seconds(start.time().isoformat()) if start and day == start.date() else 0,
            seconds(end.time().isoformat()) if end and day == end.date() else 86400)


def analyze_day(employee, day, punches, reasons, snapshot=None, overrides=(), uncertain=(), calendar_data=None):
    working, label, _ = day_rule(day, overrides, calendar_data)
    known = [p for p in punches if p.get('time')]
    distinct = sorted({seconds(p['time']) for p in known})
    issues = list(uncertain)
    reliable = [p for p in known if p['role'] == p.get('original_role',p['role']) and not p.get('uncertain')]
    starts = {p['time'] for p in reliable if p['role'] == 'am_in' and seconds(p['time']) < 12 * 3600}
    ends = {p['time'] for p in reliable if p['role'] == 'pm_out' and seconds(p['time']) >= 12 * 3600}
    conflict = len(starts) > 1 or len(ends) > 1 or any(p.get('uncertain') or p['role'] != p.get('original_role',p['role']) for p in punches)
    start = next(iter(starts)) if len(starts) == 1 else None
    end = next(iter(ends)) if len(ends) == 1 else None
    if start and end and seconds(start) >= seconds(end):
        conflict = True
        start = end = None
    incomplete = bool(snapshot and day >= snapshot.date() and
                      (day > snapshot.date() or snapshot.time() < time(18)))
    if conflict:
        issues.append('上下班时间不能确定，待复核')
    if incomplete:
        issues.append('数据未截止，待复核')
    matched = [(r, reason_slice(r, day)) for r in reasons]
    matched = [(r, span) for r, span in matched if span is not None]
    unresolved = [r for r in reasons if r.get('uncertain') and pending_slice(r,day) is not None]
    if unresolved:
        issues.append('请假或出差材料的人员、类型或时间不完整，待核')
        if any(r.get('identity_uncertain') for r in unresolved):
            issues.append('材料里的人员归属不唯一，没有用来解释；请核对同名或英文名对照')
    anomalies = []
    # Every anomaly retains the part of the workday that needs explanation.
    if working is True:
        if start and seconds(start) > AM[0]:
            anomalies.append(('迟到', (AM[0], min(seconds(start), AM[1]))))
        if end and seconds(end) < PM[1] and not incomplete:
            anomalies.append(('早退', (max(seconds(end), PM[0]), PM[1])))
        if not any(x < AM[1] for x in distinct):
            anomalies.append(('上午没打卡', AM))
        if not any(x >= AM[1] for x in distinct) and not incomplete:
            anomalies.append(('下午没打卡', PM))
        if len(distinct) == 1:
            # A single card is explained by the missing endpoints, not by an
            # unrelated reason covering an arbitrary point of that day.
            missing = []
            if start is None:
                missing.append(AM)
            if end is None and not incomplete:
                missing.append(PM)
            for span in missing or ([AM] if not incomplete else []):
                anomalies.append(('只打一次卡', span))
        if distinct and start is None and any(x < AM[1] for x in distinct):
            anomalies.append(('缺少上午上班记录', AM))
        if distinct and end is None and any(x >= AM[1] for x in distinct) and not incomplete:
            anomalies.append(('缺少下午下班记录', PM))
    elif working is None:
        issues.append(label)
    allowed = []
    leave_conflicts = []
    for reason, span in matched:
        if reason.get('uncertain'):
            continue
        allowed.append(span)
        if reason['kind'] != '出差' and any(span[0] <= x < span[1] for x in distinct):
            leave_conflicts.append(reason['kind'])
    explained = [name for name, span in anomalies if covers(allowed, span)]
    unexplained = [name for name, span in anomalies if not covers(allowed, span)]
    decision = None
    if working is True and not incomplete and not conflict:
        if leave_conflicts:
            decision = '不可解释'
            issues.append('请假/调休时段内仍有打卡，需关注是否变更请假/调休；交人工复核')
        elif unexplained:
            # Pending evidence affects only potentially covered intervals.
            definite = []
            for name, span in anomalies:
                if covers(allowed, span):
                    continue
                possible = [pending_slice(r, day) for r in unresolved]
                if not any(p[0] < span[1] and p[1] > span[0] for p in possible):
                    definite.append(name)
            if definite:
                decision = '不可解释'
            issues.append('未解释：' + '、'.join(dict.fromkeys(unexplained)) +
                          '；当前材料未提供可匹配依据' if not unresolved else
                          '未解释部分仍有待核材料：' + '、'.join(dict.fromkeys(unexplained)))
        elif anomalies:
            decision = '可解释'
    if explained:
        issues.append('已解释：' + '、'.join(dict.fromkeys(explained)))
    if unresolved and not matched:
        issues.append('不完整的材料没有用来解释当天异常')
    duration = hours(start, end) if working is True and start and end and not incomplete and not conflict else None
    if employee.get('identity_uncertain'):
        decision=duration=None
        issues.append('对应的员工待核，工时及考勤结论留空')
    displayed=[r for r in reasons if reason_slice(r,day) is not None or r in unresolved]
    labels = list(dict.fromkeys(name for name, _ in anomalies))
    facts = {'迟到': f'上班 {start} 晚于 09:00', '早退': f'下班 {end} 早于 18:00', '上午没打卡': '12:00 前没有打卡',
             '下午没打卡': '12:00 及以后没有打卡', '只打一次卡': '当天只有一次打卡',
             '缺少上午上班记录': '上午有打卡，但没有上班记录', '缺少下午下班记录': '下午有打卡，但没有下班记录'}
    rule = [facts[name] for name in labels]
    if working is False:
        rule.append(label or '休息日，无明确出勤安排')
    if working is None:
        rule.append('日历未确定，不作缺勤结论')
    if start and end:
        rule.append(f'按 {start}—{end} 计算工时')
    return dict(employee=employee, date=day, hours=duration, anomalies='；'.join(labels),
                rule='；'.join(rule), start=start, end=end,
                reasons='；'.join(dict.fromkeys(r['kind'] + ('（待核）' if r.get('uncertain') else '') +
                                              ('：' + r['detail'] if r.get('detail') else '') for r in displayed)),
                intervals='；'.join(dict.fromkeys(r.get('raw_interval') or f"{r.get('start') or '起始待核'}—{r.get('end') or '终止待核'}" for r in displayed)),
                decision=decision, notes='；'.join(dict.fromkeys(issues)), working=working, holiday=label, punches=punches,
                leave_conflict=bool(leave_conflicts) and decision is not None, incomplete=incomplete and working is not False,
                reason_pending=bool(unresolved))


def analyze(data, calendar_data=None):
    year, month = map(int, data['month'].split('-'))
    employees = data['employees']
    alias_map = {}
    for alias in data.get('aliases', []):
        alias_map.setdefault(alias['alias'].casefold().strip(), set()).add(alias['name'].strip())
    names = {}
    for emp in employees:
        names.setdefault(emp['name'], []).append(emp['key'])
    matched = {emp['key']: [] for emp in employees}
    issues = list(data.get('issues', []))
    for reason in data.get('reasons', []):
        original = reason['name'].strip()
        choices = alias_map.get(original.casefold(), {original})
        keys = [key for name in choices for key in names.get(name, [])]
        if len(set(keys)) != 1:
            issues.append(dict(message='事由人员无法唯一匹配：' + original, person=original, ref=reason.get('ref', {})))
            for key in set(keys):
                matched[key].append(dict(reason,uncertain=True,identity_uncertain=True))
            continue
        matched[keys[0]].append(reason)
    rows = []
    for emp in employees:
        snapshot = datetime.fromisoformat(emp['snapshot']) if emp.get('snapshot') else None
        for number in range(1, calendar.monthrange(year, month)[1] + 1):
            day = date(year, month, number)
            rows.append(analyze_day(emp, day, emp['days'].get(day.isoformat(), []),
                                    matched[emp['key']], snapshot, data.get('calendar', []),
                                    emp.get('uncertainty', {}).get(day.isoformat(), []), calendar_data))
    return rows, issues
