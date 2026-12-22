"""How many plates are being made: per day, week or month, split by press family (GTO / SM 74).

A request's plate count is PlateRequest.plate_quantity. "Made" is dated by the day the plates came back from the
vendor (received_at); the same report can instead be dated by the day they were requested or sent. Archived
(cancelled) requests are left out. The press is the request's own machine, or - for older requests that never had
one - the machine written on the planning job (for example "GTO 1").
"""
from __future__ import annotations

from collections import OrderedDict
from datetime import date, timedelta

from django.utils import timezone

from .models import PlateRequest

BASIS_FIELDS = OrderedDict([
    ('received', ('received_at', 'Received from vendor')),
    ('sent', ('sent_at', 'Sent to vendor')),
    ('requested', ('requested_at', 'Requested')),
])
GRAINS = OrderedDict([('daily', 'Daily'), ('weekly', 'Weekly'), ('monthly', 'Monthly')])
FAMILIES = ('gto', 'sm74', 'other')
FAMILY_LABELS = {'gto': 'GTO', 'sm74': 'SM 74', 'other': 'Other'}


def machine_label(request) -> str:
    if request.machine_id:
        return request.machine.name
    job = request.planning_job
    return (job.machine_name or '').strip() if job else ''


def press_family(label: str) -> str:
    key = (label or '').replace(' ', '').upper()
    if key.startswith('GTO'):
        return 'gto'
    if key.startswith('SM') and '74' in key:
        return 'sm74'
    return 'other'


def bucket_start(day: date, grain: str) -> date:
    if grain == 'weekly':
        return day - timedelta(days=day.weekday())
    if grain == 'monthly':
        return day.replace(day=1)
    return day


def bucket_label(start: date, grain: str) -> str:
    if grain == 'weekly':
        end = start + timedelta(days=6)
        return f"{start:%d %b} - {end:%d %b %Y}"
    if grain == 'monthly':
        return f"{start:%B %Y}"
    return f"{start:%a %d %b %Y}"


def _empty_row():
    return {'gto': 0, 'sm74': 0, 'other': 0, 'total': 0, 'replacement': 0, 'requests': 0}


def build_plate_report(date_from: date, date_to: date, basis: str = 'received', grain: str = 'daily', machine_id=None):
    basis = basis if basis in BASIS_FIELDS else 'received'
    grain = grain if grain in GRAINS else 'daily'
    field, basis_label = BASIS_FIELDS[basis]

    qs = (
        PlateRequest.objects
        .exclude(status=PlateRequest.STATUS_ARCHIVED)
        .exclude(**{f'{field}__isnull': True})
        .filter(**{f'{field}__date__gte': date_from, f'{field}__date__lte': date_to})
        .select_related('machine', 'planning_job')
    )
    if machine_id:
        qs = qs.filter(machine_id=machine_id)

    periods = {}
    machines = {}
    totals = _empty_row()
    totals['sets'] = 0
    no_quantity = 0

    for request in qs:
        plates = int(request.plate_quantity or 0)
        if not plates:
            no_quantity += 1
        moment = getattr(request, field)
        day = timezone.localtime(moment).date()
        label = machine_label(request) or 'No machine recorded'
        family = press_family(label)
        replacement = request.source == PlateRequest.SOURCE_REPLACEMENT

        start = bucket_start(day, grain)
        row = periods.setdefault(start, _empty_row())
        mrow = machines.setdefault(label, {**_empty_row(), 'sets': 0, 'family': family})
        for target in (row, mrow, totals):
            target[family] += plates
            target['total'] += plates
            target['requests'] += 1
            if replacement:
                target['replacement'] += plates
        mrow['sets'] += int(request.sets_required or 0)
        totals['sets'] += int(request.sets_required or 0)

    # Every period in the range is listed, so a quiet day or week shows 0 instead of vanishing.
    rows = []
    cursor = bucket_start(date_from, grain)
    while cursor <= date_to:
        data = periods.get(cursor, _empty_row())
        rows.append({'start': cursor, 'label': bucket_label(cursor, grain), **data})
        if grain == 'monthly':
            cursor = (cursor.replace(day=28) + timedelta(days=4)).replace(day=1)
        else:
            cursor += timedelta(days=7 if grain == 'weekly' else 1)
    peak = max((r['total'] for r in rows), default=0) or 1
    for r in rows:
        r['bar'] = {name: round(r[name] * 100 / peak, 1) for name in FAMILIES}

    machine_rows = sorted(
        ({'machine': name, 'family_label': FAMILY_LABELS[data['family']], **data} for name, data in machines.items()),
        key=lambda item: (-item['total'], item['machine']),
    )
    days = (date_to - date_from).days + 1
    # Right now, whatever the date range: sent by planning but not back from the vendor yet.
    waiting = PlateRequest.objects.filter(status__in=(PlateRequest.STATUS_DRAFT, PlateRequest.STATUS_SENT))
    if machine_id:
        waiting = waiting.filter(machine_id=machine_id)
    waiting_draft = waiting.filter(status=PlateRequest.STATUS_DRAFT).count()
    waiting_sent = waiting.filter(status=PlateRequest.STATUS_SENT).count()
    return {
        'waiting_draft': waiting_draft, 'waiting_sent': waiting_sent, 'waiting_total': waiting_draft + waiting_sent,
        'date_from': date_from, 'date_to': date_to, 'basis': basis, 'basis_label': basis_label,
        'grain': grain, 'days': days, 'rows': rows, 'machine_rows': machine_rows, 'totals': totals,
        'avg_per_day': round(totals['total'] / days, 1) if days else 0,
        'avg_per_working_period': round(totals['total'] / max(len([r for r in rows if r['total']]), 1), 1),
        'replacement_pct': round(totals['replacement'] * 100 / totals['total'], 1) if totals['total'] else 0,
        'no_quantity': no_quantity,
    }


def plate_report_workbook(report):
    from openpyxl import Workbook
    from openpyxl.styles import Font

    wb = Workbook()
    ws = wb.active
    ws.title = report['grain'].title()
    ws.append([f"Plates - {report['basis_label']}, {report['date_from']} to {report['date_to']}"])
    ws['A1'].font = Font(bold=True)
    ws.append(['Period', 'GTO plates', 'SM 74 plates', 'Other plates', 'Total plates', 'Replacement plates', 'Requests'])
    for cell in ws[2]:
        cell.font = Font(bold=True)
    for r in report['rows']:
        ws.append([r['label'], r['gto'], r['sm74'], r['other'], r['total'], r['replacement'], r['requests']])
    t = report['totals']
    ws.append(['Total', t['gto'], t['sm74'], t['other'], t['total'], t['replacement'], t['requests']])
    for cell in ws[ws.max_row]:
        cell.font = Font(bold=True)
    ws.column_dimensions['A'].width = 30

    by_machine = wb.create_sheet('By machine')
    by_machine.append(['Machine', 'Press', 'Plates', 'Sets', 'Replacement plates', 'Requests'])
    for cell in by_machine[1]:
        cell.font = Font(bold=True)
    for r in report['machine_rows']:
        by_machine.append([r['machine'], FAMILY_LABELS[r['family']], r['total'], r['sets'], r['replacement'], r['requests']])
    by_machine.column_dimensions['A'].width = 28
    return wb


def _date_param(raw, default):
    try:
        return date.fromisoformat((raw or '').strip())
    except ValueError:
        return default


def report_from_request(request):
    """The report for the page's filters (from, to, grain, basis, machine). Bad values fall back to the defaults."""
    today = timezone.localdate()
    params = request.GET
    date_to = _date_param(params.get('to'), today)
    date_from = _date_param(params.get('from'), date_to - timedelta(days=29))
    if date_from > date_to:
        date_from, date_to = date_to, date_from
    machine_id = params.get('machine') if (params.get('machine') or '').isdigit() else None
    return build_plate_report(date_from, date_to, params.get('basis', 'received'), params.get('grain', 'daily'), machine_id), machine_id


def plate_report_page_context(request):
    from core.models import Machine

    report, machine_id = report_from_request(request)
    today = timezone.localdate()
    return {
        'report': report,
        'basis_options': [(key, value[1]) for key, value in BASIS_FIELDS.items()],
        'grain_options': list(GRAINS.items()),
        'machines': Machine.objects.filter(machine_type='offset_printing', is_active=True).order_by('name'),
        'machine_id': machine_id or '',
        'quick_ranges': [
            ('Today', today, today),
            ('Last 7 days', today - timedelta(days=6), today),
            ('Last 30 days', today - timedelta(days=29), today),
            ('This month', today.replace(day=1), today),
            ('Last 90 days', today - timedelta(days=89), today),
        ],
    }
