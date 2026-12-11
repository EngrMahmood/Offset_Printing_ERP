"""Dispatch-vs-production variance.

Dispatch is recorded as it physically happened and is never blocked because
printing/packing were under-logged. Instead the gap (dispatched pcs beyond what
was packed plus carried-forward stock) is computed here and shown to the people
who own the missing entries, who either log them (``record_correction``) or a
manager accepts the gap with a reason (``accept``).
"""
import math
from datetime import date

from django.core.exceptions import ValidationError
from django.db import transaction
from django.db.models import Max, Sum

from .models import Dispatch, JobCard, JobCardVariance, Production

# Jobs whose last dispatch is before this date are the "historic" backlog, so
# the supervisors' working list starts with current jobs only.
LIVE_FROM = date(2026, 12, 10)


def _stock(job):
    pj = job.planning_job if job.planning_job_id else None
    return int(pj.stock_qty or 0) if pj else 0


def print_ups(job):
    """Ups at which a NEW printing entry on this card will be counted.

    The lead card of a combined (merge) layout only owns part of each sheet: the
    split signal stamps its entries with that share, not the card's own ups.
    """
    pj = job.planning_job if job.planning_job_id else None
    group = pj.active_merge_group if pj else None
    if group and group.lead_job_id == pj.id:
        item = group.items.filter(planning_job_id=pj.id).first()
        if item and item.allocated_ups:
            return int(item.allocated_ups)
    return int(job.ups or 0)


def describe(job, dispatched_qty, last_dispatch, accepted_gap=None):
    """Variance figures for one job (all in pcs), or None when there is no gap."""
    ppu = max(1, int(job.pcs_per_unit or 1))
    dispatched = int(dispatched_qty or 0) * ppu
    packed = int(job.total_packed_pcs or 0)
    stock = _stock(job)
    gap = dispatched - stock - packed
    if gap <= 0:
        return None
    printed = int(job.total_printed_pcs or 0) if job.is_print_job else 0
    missing_print = max(0, dispatched - stock - printed) if job.is_print_job else 0
    ups = print_ups(job) if missing_print else int(job.ups or 0)
    return {
        'job': job,
        'order_qty': job.order_qty,
        'dispatched': dispatched,
        'printed': printed,
        'packed': packed,
        'stock': stock,
        'gap': gap,
        'logged_waste': int(job.total_sorting_waste_pcs or 0),
        'print_ups': ups,
        'combined_layout': bool(missing_print) and ups != int(job.ups or 0),
        'missing_print_pcs': missing_print,
        'missing_print_sheets': math.ceil(missing_print / ups) if (missing_print and ups) else 0,
        'last_dispatch': last_dispatch,
        'historic': bool(last_dispatch and last_dispatch < LIVE_FROM),
        'accepted_gap': accepted_gap,
        'is_open': accepted_gap is None or gap > accepted_gap,
    }


def _candidates():
    disp = {
        r['job_card']: r
        for r in Dispatch.objects.filter(is_active=True).values('job_card').annotate(q=Sum('dispatch_qty'), last=Max('dispatch_date'))
    }
    packed = {
        r['job_card']: int(r['p'] or 0)
        for r in Production.objects.filter(is_active=True, entry_type='packing').values('job_card').annotate(p=Sum('packing_qty'))
    }
    # coarse filter first: dispatch (in order units) must exceed packed pcs / large pcs_per_unit is handled in describe()
    ids = [jid for jid, r in disp.items() if int(r['q'] or 0) > 0]
    jobs = JobCard.objects.filter(pk__in=ids, parent_job_card__isnull=True).select_related('planning_job')
    for job in jobs:
        ppu = max(1, int(job.pcs_per_unit or 1))
        if int(disp[job.pk]['q'] or 0) * ppu <= packed.get(job.pk, 0):
            continue
        yield job, disp[job.pk]


def variances(*, only_open=True, historic=None, job_card_id=None):
    """Variance rows for jobs where more was dispatched than packed + stock."""
    accepted = {a.job_card_id: a for a in JobCardVariance.objects.all()}
    rows = []
    for job, d in _candidates():
        if job_card_id and job.pk != job_card_id:
            continue
        if len(job.pack_group_members) > 1:  # multi-form book: packed per group, not per card
            continue
        acc = accepted.get(job.pk)
        row = describe(job, d['q'], d['last'], acc.accepted_gap if acc else None)
        if not row:
            continue
        if acc:
            row['accepted_reason'] = acc.reason
        if only_open and not row['is_open']:
            continue
        if historic is not None and row['historic'] != historic:
            continue
        rows.append(row)
    rows.sort(key=lambda r: -r['gap'])
    return rows


def variance_for_job(job):
    """Open variance for a single job card, or None."""
    rows = variances(job_card_id=job.pk)
    return rows[0] if rows else None


@transaction.atomic
def accept(job, user, reason, gap):
    JobCardVariance.objects.update_or_create(
        job_card=job,
        defaults={'accepted_gap': gap, 'reason': reason[:255], 'accepted_by': user},
    )


def _reclassify_waste(job, qty, note):
    """Turn ``qty`` pcs of wrongly logged sorting waste back into good stock.

    Reduces sorting_waste_qty on the job's packing rows, newest first, and stamps
    each touched row's remarks. A row left with nothing (no packed, no waste) is
    deactivated. Uses update() so the packing limit is not re-checked mid-change.
    """
    left = int(qty)
    rows = Production.objects.filter(job_card=job, entry_type='packing', is_active=True, sorting_waste_qty__gt=0).order_by('-date', '-id')
    for p in rows:
        if left <= 0:
            break
        take = min(left, int(p.sorting_waste_qty))
        new_waste = int(p.sorting_waste_qty) - take
        stamp = f'{note} (sorting waste {p.sorting_waste_qty:,} -> {new_waste:,}, {take:,} pcs reclassified as packed)'
        fields = {'sorting_waste_qty': new_waste, 'remark_notes': ((p.remark_notes + ' | ') if p.remark_notes else '') + stamp}
        if new_waste == 0 and not (p.packing_qty or 0):
            fields['is_active'] = False
        Production.objects.filter(pk=p.pk).update(**fields)
        left -= take


@transaction.atomic
def record_correction(job, user, *, entry_date, reason, print_sheets=0, print_shift='A', pack_qty=0,
                      pack_shift='A', sorter=None, operator=None, machine=None, waste_to_pack=0):
    """Log the printing and packing that were done but never entered.

    Printing goes first because packing is capped at printed pcs. Both rows are
    flagged ``is_variance_correction`` so the release-status and sheet-tolerance
    checks do not reject the very quantities being corrected.

    ``waste_to_pack``: pcs that were logged as sorting waste but really were packed
    and shipped. They are taken off the waste and added to the packing entry.
    """
    from production.printing_pass_helpers import get_job_card_pass_count

    note = f'Variance correction: {reason}'
    created = []
    waste_to_pack = int(waste_to_pack or 0)
    if waste_to_pack:
        logged = int(job.total_sorting_waste_pcs or 0)
        if waste_to_pack > logged:
            raise ValidationError(f'Only {logged:,} pcs of sorting waste are logged on this job; cannot reclassify {waste_to_pack:,}.')
        _reclassify_waste(job, waste_to_pack, note)
        pack_qty = int(pack_qty or 0) + waste_to_pack
    if print_sheets and job.is_print_job:
        p = Production(
            job_card=job, entry_type='printing', date=entry_date, shift=print_shift,
            machine=machine, operator=operator, output_sheets=int(print_sheets),
            print_pass_number=get_job_card_pass_count(job), status='completed',
            remark_notes=note, change_reason=note, created_by=user, is_variance_correction=True,
        )
        p.save()
        created.append(p)
    if pack_qty:
        q = Production(
            job_card=job, entry_type='packing', date=entry_date, shift=pack_shift,
            sorter=sorter, packing_qty=int(pack_qty), status='completed',
            remark_notes=note, change_reason=note, created_by=user, is_variance_correction=True,
        )
        q.save()
        created.append(q)
    return created
