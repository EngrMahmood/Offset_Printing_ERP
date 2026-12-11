"""What maintenance takes away from production planning.

``slot_losses`` answers, for each machine/day/shift, how much of the shift is lost:
``1.0`` the whole shift, ``0.25`` a three hour service in a twelve hour shift.

* A preventive plan takes its own duration out of the shift on its due date.
* An unfinished ticket that has the machine stopped blocks every shift until the
  expected return, or - with no return time, or once it has passed - every shift
  in the horizon. The block ends when the job is marked Done.
"""
from django.utils import timezone

from .models import MaintenanceRecord, PreventiveMaintenancePlan

SHIFTS = ('D', 'N')
NIGHT_STARTS_AT_HOUR = 20


def _until_covers(expected_back, day, shift):
    back = timezone.localtime(expected_back)
    if day != back.date():
        return day < back.date()
    return shift == 'D' or back.hour >= NIGHT_STARTS_AT_HOUR


def slot_losses(machine_ids, dates, shift_hours=12, pm_shift='D', now=None):
    """{(machine_id, date, shift): (fraction lost, reason)}"""
    now = now or timezone.now()
    today = timezone.localtime(now).date()
    losses = {}

    def lose(key, fraction, reason):
        current = losses.get(key)
        total = min(1.0, fraction + (current[0] if current else 0.0))
        losses[key] = (total, f'{current[1]}; {reason}' if current else reason)

    for plan in PreventiveMaintenancePlan.objects.filter(
        is_active=True, machine_id__in=machine_ids, next_due_at__in=dates,
    ):
        shift = plan.shift or pm_shift
        hours = float(plan.duration_hours or 0)
        fraction = min(hours / shift_hours, 1.0) if hours > 0 and shift_hours else 1.0
        reason = f'preventive maintenance: {plan.title}' + (f' ({hours:g} h)' if hours else '')
        for one in (SHIFTS if shift == 'B' else (shift,)):
            lose((plan.machine_id, plan.next_due_at, one), fraction, reason)

    stopped = MaintenanceRecord.objects.filter(
        is_active=True, machine_stopped=True, blocks_planning=True,
        status__in=MaintenanceRecord.OPEN_STATUSES, machine_id__in=machine_ids,
    )
    for record in stopped:
        back = record.expected_back_at
        if back and back <= now:
            back = None
        for day in dates:
            if day < today:
                continue
            for shift in SHIFTS:
                if back is None or _until_covers(back, day, shift):
                    lose((record.machine_id, day, shift), 1.0, f'machine stopped ({record.record_no})')
    return losses
