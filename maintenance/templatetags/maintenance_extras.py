from django import template

register = template.Library()

_PRIORITY_BADGES = {
    'CRITICAL': 'erp-badge-rejected',
    'MAJOR': 'erp-badge-pending',
    'MEDIUM': 'erp-badge-hold',
    'LOW': 'erp-badge-neutral',
}

_STATUS_BADGES = {
    'OPEN': 'erp-badge-pending',
    'IN_PROGRESS': 'erp-badge-hold',
    'WAITING': 'erp-badge-pending',
    'DONE': 'erp-badge-hold',
    'APPROVED': 'erp-badge-approved',
    'CANCELLED': 'erp-badge-rejected',
}


@register.filter
def priority_badge(priority):
    return _PRIORITY_BADGES.get(priority, 'erp-badge-neutral')


@register.filter
def status_badge(status):
    return _STATUS_BADGES.get(status, 'erp-badge-neutral')


_STATUS_TONES = {'OPEN': '', 'IN_PROGRESS': 'blue', 'WAITING': 'amber', 'DONE': 'amber', 'APPROVED': 'green', 'CANCELLED': ''}
_TYPE_TONES = {'BREAKDOWN': 'red', 'CORRECTIVE': 'blue', 'PREVENTIVE': 'green', 'IMPROVEMENT': 'amber'}
_CARD_TONES = {'IN_PROGRESS': 'work', 'WAITING': 'wait', 'DONE': 'done', 'APPROVED': 'done'}


@register.filter
def status_tone(status):
    return _STATUS_TONES.get(status, '')


@register.filter
def type_tone(maintenance_type):
    return _TYPE_TONES.get(maintenance_type, '')


@register.filter
def card_tone(record):
    if record.machine_stopped and record.status in record.OPEN_STATUSES:
        return 'stop'
    return _CARD_TONES.get(record.status, '')


@register.filter
def get_item(mapping, key):
    """Dictionary lookup by a variable key: {{ row.teams|get_item:team }}."""
    try:
        return mapping.get(key, '')
    except AttributeError:
        return ''
