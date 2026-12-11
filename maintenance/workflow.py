"""The single authoritative workflow for maintenance tickets.

    OPEN --start--> IN_PROGRESS --done--> DONE --approve--> APPROVED
                      |      ^
                      v      |
                      WAITING (parts / outside work)

Every status change - from a view, a command or a test - goes through a function
here, which also enforces who may do it. Views and templates never encode their
own rules.

* Downtime and the planning block for a stopped machine end when the job is DONE
  with the machine running. Approval never holds up the machine.
* "Still not fixed" reopens the ticket; if the machine is stopped, both start again.
* If another unfinished ticket on the same machine is also stopping it, the
  downtime interval is handed over to that ticket instead of being closed.
"""
import logging
from datetime import timedelta
from decimal import Decimal, InvalidOperation

from django.conf import settings
from django.db import transaction
from django.utils import timezone

from .models import MaintenanceRecord, MaintenanceServiceJob, MaintenanceSparePart
from .permissions import can_approve, can_work
from .services import (
    advance_pm_plan, log_activity, notify_approval_needed, notify_planning_blocked, notify_status_update,
    open_downtime, raise_service_demand, raise_spare_part_demand, release_downtime, sync_downtime_phase,
)

logger = logging.getLogger(__name__)

AUTO_APPROVE_DAYS = 3
PLANNED_TYPES = ('PREVENTIVE', 'IMPROVEMENT')

STATUS_HELP = {
    'OPEN': 'Reported - waiting for maintenance to start.',
    'IN_PROGRESS': 'Maintenance is working on it.',
    'WAITING': 'Waiting for parts or an outside company.',
    'DONE': 'Work finished - waiting for production or a manager to approve.',
    'APPROVED': 'Finished and approved.',
    'CANCELLED': 'Cancelled.',
}


class TransitionError(ValueError):
    """A rejected action. The message is safe to show to users."""


def auto_approve_days():
    return int(getattr(settings, 'MAINTENANCE_AUTO_APPROVE_DAYS', AUTO_APPROVE_DAYS))


def is_planned(record):
    return record.maintenance_type in PLANNED_TYPES


def available_actions(record, user):
    """Which buttons ``user`` may use on ``record``."""
    actions = set()
    status = record.status
    if can_work(user):
        if status == 'OPEN':
            actions |= {'start', 'cancel'}
        elif status == 'IN_PROGRESS':
            actions |= {'done', 'part', 'service', 'cancel'}
        elif status == 'WAITING':
            actions |= {'resume', 'part', 'service', 'cancel'}
    if can_approve(user):
        if status == 'DONE':
            actions |= {'approve', 'reopen'}
        elif status == 'APPROVED':
            actions.add('reopen')
    return actions


def _locked(record, actor, action, allowed_from, role_check, who):
    record = MaintenanceRecord.objects.select_for_update().get(pk=record.pk)
    if not role_check(actor):
        raise TransitionError(f'Only {who} can {action}.')
    if record.status not in allowed_from:
        raise TransitionError(f'This ticket is {record.get_status_display()}, so you cannot {action}.')
    return record


def _after_commit(func, *args):
    """Notifications must never undo or break a committed business change."""
    def _run():
        try:
            func(*args)
        except Exception:
            logger.exception('Maintenance notification failed')

    transaction.on_commit(_run)


def _log_status(record, actor, from_status, note=''):
    log_activity(record, actor, 'Status changed', from_status=from_status, to_status=record.status, note=note)


def _stop_reason(record):
    return {'PREVENTIVE': 'PLANNED_PM', 'IMPROVEMENT': 'IMPROVEMENT'}.get(record.maintenance_type, 'BREAKDOWN')


def _begin_work(record, actor, now):
    if not record.work_start_at:
        record.work_start_at = now
    if not record.assigned_to_id:
        record.assigned_to = actor


@transaction.atomic
def start(record, actor, machine_stopped=None, expected_back=None):
    record = _locked(record, actor, 'start work', {'OPEN'}, can_work, 'maintenance or a manager')
    if is_planned(record):
        if machine_stopped is None:
            raise TransitionError('Say whether the machine is stopped for this work.')
        if machine_stopped and not expected_back:
            raise TransitionError('Say when the machine will be back, so planning can be blocked.')
        record.machine_stopped = bool(machine_stopped)
    now = timezone.now()
    if expected_back:
        if expected_back <= now:
            raise TransitionError('The expected return time must be in the future.')
        record.expected_back_at = expected_back
    record.status = 'IN_PROGRESS'
    _begin_work(record, actor, now)
    record.save()
    if record.machine_stopped:
        open_downtime(record, reason=_stop_reason(record))
        if is_planned(record):
            _after_commit(notify_planning_blocked, record, actor)
    sync_downtime_phase(record, now=now)
    _log_status(record, actor, 'OPEN')
    return record


def _wait(record, actor, waiting_for):
    from_status = record.status
    record.status = 'WAITING'
    record.waiting_for = waiting_for
    _begin_work(record, actor, timezone.now())
    record.save()
    sync_downtime_phase(record)
    if from_status != 'WAITING':
        _log_status(record, actor, from_status)


@transaction.atomic
def request_parts(record, actor, lines):
    """``lines``: dicts with description, quantity and uom. Each becomes its own Item Request."""
    from supply_chain.models import ItemRequestType

    record = _locked(record, actor, 'request parts', {'IN_PROGRESS', 'WAITING'}, can_work, 'maintenance or a manager')
    cleaned = []
    for line in lines:
        description = (line.get('description') or '').strip()
        if not description:
            continue
        try:
            quantity = Decimal(str(line.get('quantity') or '').strip())
        except InvalidOperation:
            raise TransitionError(f'Enter a quantity for {description}.')
        if not quantity.is_finite() or quantity <= 0 or quantity >= Decimal('1000000000'):
            raise TransitionError(f'Enter a quantity above zero for {description}.')
        extra = {key: line.get(key) for key in ('part_number', 'needed_by', 'attachment') if line.get(key)}
        cleaned.append((description[:255], quantity, (line.get('uom') or 'Pcs').strip()[:30], extra))
    if not cleaned:
        raise TransitionError('Say which part you need.')
    if not ItemRequestType.objects.filter(code='MNT', is_active=True).exists():
        raise TransitionError('Supply Chain has no active "MNT" (maintenance) request type set up.')
    for description, quantity, uom, extra in cleaned:
        part = MaintenanceSparePart.objects.create(record=record, description=description, quantity=quantity, uom=uom)
        raise_spare_part_demand(part, actor, **extra)
    record.spare_parts_needed = True
    _wait(record, actor, 'PARTS')
    return record


@transaction.atomic
def request_service(record, actor, scope, vendor='', needed_by=None, attachment=None):
    from supply_chain.models import ItemRequestType

    record = _locked(record, actor, 'request outside work', {'IN_PROGRESS', 'WAITING'}, can_work, 'maintenance or a manager')
    scope = (scope or '').strip()
    if not scope:
        raise TransitionError('Say what needs doing.')
    if not ItemRequestType.objects.filter(code='SRV', is_active=True).exists():
        raise TransitionError('Supply Chain has no active "SRV" (service) request type set up.')
    job = MaintenanceServiceJob.objects.create(record=record, scope=scope, vendor=(vendor or '').strip()[:150])
    raise_service_demand(job, actor, needed_by=needed_by, attachment=attachment)
    record.repair_needed = True
    _wait(record, actor, 'VENDOR')
    return record


@transaction.atomic
def resume(record, actor):
    record = _locked(record, actor, 'resume work', {'WAITING'}, can_work, 'maintenance or a manager')
    record.status = 'IN_PROGRESS'
    record.waiting_for = ''
    record.save()
    sync_downtime_phase(record)
    _log_status(record, actor, 'WAITING')
    return record


@transaction.atomic
def mark_done(record, actor, what, machine_running, done_by_kinds, labour_hours=None):
    """Finish the job. If the machine is still stopped the ticket stays open."""
    record = _locked(record, actor, 'mark it done', {'IN_PROGRESS'}, can_work, 'maintenance or a manager')
    what = (what or '').strip()
    if not what:
        raise TransitionError('Write what you did.')
    if machine_running is None:
        raise TransitionError('Say whether the machine is running now.')
    kinds = set(done_by_kinds or [])
    if not kinds or kinds - {'IN_HOUSE', 'OUTSOURCE'}:
        raise TransitionError('Pick who did the work.')
    if record.checklist_items.filter(is_done=False).exists():
        raise TransitionError('Tick every item on the checklist first.')
    if labour_hours not in (None, ''):
        try:
            hours = Decimal(str(labour_hours))
        except InvalidOperation:
            raise TransitionError('Hours must be a number.')
        if not hours.is_finite() or hours < 0 or hours >= Decimal('100000'):
            raise TransitionError('Hours cannot be negative.')
        record.labour_hours = hours
    now = timezone.now()
    record.repair_action = what
    record.execution_type = 'BOTH' if len(kinds) == 2 else kinds.pop()

    if not machine_running:
        record.machine_stopped = True
        record.save()
        open_downtime(record, reason=_stop_reason(record))
        sync_downtime_phase(record, now=now)
        log_activity(record, actor, 'Work noted, machine still stopped', note=what)
        return record

    record.status = 'DONE'
    record.waiting_for = ''
    record.done_by = actor
    record.work_end_at = now
    record.expected_back_at = None
    record.save()
    release_downtime(record, actor, 'Job done - machine running', at=now)
    if record.pm_plan_id:
        advance_pm_plan(record.pm_plan, done=True)
    _log_status(record, actor, 'IN_PROGRESS', note=what)
    _after_commit(notify_approval_needed, record, actor)
    return record


def _set_approved(record, actor, note=''):
    record.status = 'APPROVED'
    record.approved_by = actor
    record.approved_at = timezone.now()
    record.save()
    _log_status(record, actor, 'DONE', note=note)
    _after_commit(notify_status_update, record, actor)


@transaction.atomic
def approve(record, actor):
    record = _locked(record, actor, 'approve', {'DONE'}, can_approve, 'production or a manager')
    _set_approved(record, actor)
    return record


def auto_approve(now=None):
    """Approve every job left waiting longer than the limit. Safe to run repeatedly."""
    now = now or timezone.now()
    days = auto_approve_days()
    approved = []
    stale = MaintenanceRecord.objects.filter(is_active=True, status='DONE', work_end_at__lte=now - timedelta(days=days))
    for pk in list(stale.values_list('pk', flat=True)):
        with transaction.atomic():
            record = MaintenanceRecord.objects.select_for_update().get(pk=pk)
            if record.status != 'DONE':
                continue
            _set_approved(record, None, note=f'Approved automatically after {days} days')
            approved.append(record)
    return approved


@transaction.atomic
def reopen(record, actor, note, machine_stopped):
    record = _locked(record, actor, 'reopen it', {'DONE', 'APPROVED'}, can_approve, 'production or a manager')
    note = (note or '').strip()
    if not note:
        raise TransitionError('Say what is still wrong.')
    if machine_stopped is None:
        raise TransitionError('Say whether the machine is stopped.')
    from_status = record.status
    record.status = 'OPEN'
    record.machine_stopped = bool(machine_stopped)
    record.blocks_planning = True
    record.work_end_at = None
    record.done_by = record.approved_by = None
    record.approved_at = None
    record.save()
    if record.machine_stopped:
        open_downtime(record, reason='BREAKDOWN')
        _after_commit(notify_planning_blocked, record, actor)
    sync_downtime_phase(record)
    _log_status(record, actor, from_status, note=note)
    return record


@transaction.atomic
def cancel(record, actor, note, machine_state=''):
    record = _locked(record, actor, 'cancel it', MaintenanceRecord.OPEN_STATUSES, can_work, 'maintenance or a manager')
    note = (note or '').strip()
    if not note:
        raise TransitionError('A reason is required to cancel a ticket.')
    stopped = record.machine_stopped and record.downtime_intervals.filter(end_at__isnull=True).exists()
    if stopped:
        if machine_state not in ('restored', 'still_down'):
            raise TransitionError('Confirm whether the machine is running again or is still down.')
        others = MaintenanceRecord.objects.filter(
            machine_id=record.machine_id, is_active=True, machine_stopped=True,
            status__in=MaintenanceRecord.OPEN_STATUSES,
        ).exclude(pk=record.pk)
        if machine_state == 'still_down' and not others.exists():
            raise TransitionError(
                'The machine is still down but no other open ticket covers it. Keep this one open, '
                'or confirm the machine is running.'
            )
    from_status = record.status
    record.status = 'CANCELLED'
    record.waiting_for = ''
    record.save()
    sync_downtime_phase(record)
    if stopped and machine_state == 'still_down':
        release_downtime(record, actor, 'Cancelled - downtime continued by another ticket', handover_only=True)
    else:
        release_downtime(record, actor, f'Cancelled - machine running. {note}')
    if record.pm_plan_id:
        advance_pm_plan(record.pm_plan, done=False)
    _log_status(record, actor, from_status, note=note)
    return record
