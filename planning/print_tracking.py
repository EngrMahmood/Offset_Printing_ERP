"""Job card print control: every print / PDF download of a job card is recorded, and a second copy is stamped DUPLICATE.

The problem this solves: a job card is released to production, then a second person prints the same card, and the floor
works from two cards. Rules:
  * The first print is the original (copy 1) and carries no mark.
  * Opening the same print again by the same user within REUSE_MINUTES (a reload, or Ctrl+P after the preview) is the same
    print: no new copy.
  * Any other print is a duplicate: the user first sees who printed the original and when, must give a reason, and the copy is
    printed with a DUPLICATE COPY n watermark and a line naming the original and this copy's printer.
"""
from __future__ import annotations

import datetime

from django.shortcuts import redirect, render
from django.utils import timezone

from .models import JobCardPrint

REUSE_MINUTES = 10
REASONS = [
    'Original lost or damaged',
    'Original not at the machine / department',
    'Needed for another department',
    'Other (write below)',
]


def _name(user) -> str:
    if not user:
        return 'unknown'
    return (user.get_full_name() or '').strip() or user.username


def print_summary(job) -> dict:
    prints = list(job.card_prints.select_related('printed_by').order_by('printed_at', 'id'))
    first = prints[0] if prints else None
    return {
        'prints': prints,
        'count': len(prints),
        'first': first,
        'first_by': _name(first.printed_by) if first else '',
        'first_at': timezone.localtime(first.printed_at) if first else None,
    }


def _reusable(job, user):
    if not getattr(user, 'is_authenticated', False):
        return None
    since = timezone.now() - datetime.timedelta(minutes=REUSE_MINUTES)
    return job.card_prints.filter(printed_by=user, printed_at__gte=since).order_by('-printed_at', '-id').first()


def record_print(job, user, kind, reason='') -> JobCardPrint:
    last = job.card_prints.order_by('-copy_no').first()
    return JobCardPrint.objects.create(
        planning_job=job, copy_no=(last.copy_no + 1) if last else 1, kind=kind,
        printed_by=user if getattr(user, 'is_authenticated', False) else None, reason=(reason or '')[:200],
    )


def duplicate_context(job, entry: JobCardPrint) -> dict:
    """What the card shows for this copy ({} for the original)."""
    if entry.copy_no <= 1:
        return {}
    summary = print_summary(job)
    return {
        'copy_no': entry.copy_no,
        'first_by': summary['first_by'],
        'first_at': summary['first_at'],
        'this_by': _name(entry.printed_by),
        'this_at': timezone.localtime(entry.printed_at),
        'reason': entry.reason,
    }


def gate_print(request, job, kind):
    """Returns (response, entry). `response` is set when the user must confirm first (or has just confirmed);
    otherwise `entry` is the print to render."""
    token = request.GET.get('p')
    if token and token.isdigit():
        entry = job.card_prints.filter(pk=int(token), printed_by=request.user).first()
        if entry and entry.printed_at >= timezone.now() - datetime.timedelta(minutes=60):
            return None, entry

    if request.method == 'POST':
        reason = (request.POST.get('reason') or '').strip()
        other = (request.POST.get('reason_other') or '').strip()
        if reason.startswith('Other') and other:
            reason = other
        if not reason or reason.startswith('Other'):
            return _confirm_page(request, job, kind, error='Choose a reason (or write one) before printing another copy.'), None
        entry = record_print(job, request.user, kind, reason)
        return redirect(f'{request.path}?p={entry.pk}'), None

    reused = _reusable(job, request.user)
    if reused:
        return None, reused
    summary = print_summary(job)
    if summary['count']:
        return _confirm_page(request, job, kind), None
    return None, record_print(job, request.user, kind)


def _confirm_page(request, job, kind, error=''):
    return render(request, 'planning/job_card_print_confirm.html', {
        'job': job, 'summary': print_summary(job), 'reasons': REASONS, 'kind': kind, 'error': error,
        'action': request.path,
    })
