"""Screens for the dispatch-vs-production variance list (see core.variance)."""
from datetime import date, datetime

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.core.exceptions import ValidationError
from django.http import Http404
from django.shortcuts import get_object_or_404, redirect, render
from django.urls import reverse
from django.views.decorators.http import require_POST

from . import variance
from .models import JobCard, Machine, Operator, Production, Sorter


def _profile_allows(user, *methods):
    if user.is_superuser:
        return True
    profile = getattr(user, 'profile', None)
    return bool(profile and any(getattr(profile, m)() for m in methods))


def _can_view(user):
    # Read-only list of gaps; open to every signed-in user so printing, packing and
    # dispatch staff can all see what needs correcting. Fix / Accept stay restricted.
    return user.is_authenticated


def _can_fix(user):
    return _profile_allows(user, 'can_edit_production', 'can_approve_pm')


def _can_accept(user):
    return _profile_allows(user, 'can_approve_pm')


MIN_REASON_LEN = 8


def _reason_problem(reason):
    """Why a reason is not good enough to close variances (None when fine)."""
    if len(reason) < MIN_REASON_LEN or not any(ch.isalpha() for ch in reason):
        return f'Write a real reason (at least {MIN_REASON_LEN} characters, in words), not just a number or a short code.'
    return None


def _deny(request):
    messages.error(request, 'You do not have permission to access this feature.')
    return redirect('home')


@login_required
def dispatch_variances(request):
    if not _can_view(request.user):
        return _deny(request)
    show_historic = request.GET.get('historic') == '1'
    all_rows = variance.variances()
    current_rows = [r for r in all_rows if not r['historic']]
    historic_rows = [r for r in all_rows if r['historic']]
    rows = historic_rows if show_historic else current_rows
    return render(request, 'dispatch_variances.html', {
        'rows': rows,
        'show_historic': show_historic,
        'total_gap': sum(r['gap'] for r in rows),
        'current_count': len(current_rows),
        'current_gap': sum(r['gap'] for r in current_rows),
        'historic_count': len(historic_rows),
        'historic_gap': sum(r['gap'] for r in historic_rows),
        'live_from': variance.LIVE_FROM,
        'can_fix': _can_fix(request.user),
        'can_accept': _can_accept(request.user),
    })


def _parse_int(raw):
    try:
        return max(0, int(str(raw or '0').replace(',', '').strip() or 0))
    except ValueError:
        return 0


@login_required
def dispatch_variance_fix(request, job_card_id):
    if not _can_fix(request.user):
        return _deny(request)
    job = get_object_or_404(JobCard, pk=job_card_id)
    row = variance.variance_for_job(job)
    if not row:
        messages.success(request, f'{job.job_card_no} has no open variance.')
        return redirect('dispatch_variances')

    if request.method == 'POST':
        reason = (request.POST.get('reason') or '').strip()
        print_sheets = _parse_int(request.POST.get('print_sheets'))
        pack_qty = _parse_int(request.POST.get('pack_qty'))
        waste_to_pack = _parse_int(request.POST.get('waste_to_pack'))
        try:
            if not reason:
                raise ValidationError('A reason is required.')
            if not print_sheets and not pack_qty and not waste_to_pack:
                raise ValidationError('Enter the printing sheets, the packing quantity and/or the sorting waste to reclassify.')
            entry_date = datetime.strptime(request.POST.get('entry_date') or '', '%Y-%m-%d').date()
            sorter = Sorter.objects.filter(pk=request.POST.get('sorter') or None).first()
            if (pack_qty or waste_to_pack) and not sorter:
                raise ValidationError('Choose the sorter for the packing entry.')
            variance.record_correction(
                job, request.user, entry_date=entry_date, reason=reason,
                print_sheets=print_sheets, print_shift=request.POST.get('print_shift') or 'A',
                pack_qty=pack_qty, waste_to_pack=waste_to_pack, pack_shift=request.POST.get('pack_shift') or 'A', sorter=sorter,
                operator=Operator.objects.filter(pk=request.POST.get('operator') or None).first(),
                machine=Machine.objects.filter(pk=request.POST.get('machine') or None).first(),
            )
        except (ValidationError, ValueError) as exc:
            msg = '; '.join(exc.messages) if isinstance(exc, ValidationError) else 'Enter a valid date.'
            messages.error(request, f'Not saved: {msg}')
        else:
            left = variance.variance_for_job(job)
            if left:
                messages.warning(request, f'{job.job_card_no}: saved. {left["gap"]:,} pcs of the gap is still open.')
            else:
                messages.success(request, f'{job.job_card_no}: saved. Printed, packed and dispatched now agree.')
            return redirect('dispatch_variances')

    # Packing room once the missing printing is logged; whatever does not fit is
    # most likely sorting waste that was really packed, so suggest reclassifying it.
    room = max(0, int(job.packing_limit_pcs) - int(job.total_packing_used_pcs)) + int(row['missing_print_pcs'])
    default_waste = min(row['logged_waste'], max(0, row['gap'] - room))
    return render(request, 'dispatch_variance_fix.html', {
        'default_waste': default_waste,
        'default_pack': row['gap'] - default_waste,
        'row': row,
        'job': job,
        'today': row['last_dispatch'] or date.today(),
        'sorters': Sorter.objects.filter(is_active=True).order_by('name'),
        'operators': Operator.objects.filter(is_active=True).order_by('name'),
        'machines': Machine.objects.filter(is_active=True).order_by('name') if hasattr(Machine, 'is_active') else Machine.objects.order_by('name'),
        'post': request.POST,
    })


@login_required
@require_POST
def dispatch_variance_accept(request, job_card_id):
    if not _can_accept(request.user):
        return _deny(request)
    job = get_object_or_404(JobCard, pk=job_card_id)
    reason = (request.POST.get('reason') or '').strip()
    row = variance.variance_for_job(job)
    if not reason:
        messages.error(request, 'A reason is required to accept a variance.')
    elif _reason_problem(reason):
        messages.error(request, _reason_problem(reason))
    elif row:
        variance.accept(job, request.user, reason, row['gap'])
        messages.success(request, f'{job.job_card_no}: accepted ({row["gap"]:,} pcs) - {reason}')
    return redirect(request.POST.get('next') or 'dispatch_variances')


@login_required
@require_POST
def dispatch_variance_accept_historic(request):
    if not _can_accept(request.user):
        return _deny(request)
    reason = (request.POST.get('reason') or '').strip()
    rows = variance.variances(historic=True)
    phrase = f'ACCEPT ALL {len(rows)}'
    if _reason_problem(reason):
        messages.error(request, 'Nothing was accepted. ' + _reason_problem(reason))
        return redirect(reverse('dispatch_variances') + '?historic=1')
    if (request.POST.get('confirm') or '').strip().upper() != phrase:
        messages.error(request, f'Nothing was accepted. To confirm, type exactly: {phrase}')
        return redirect(reverse('dispatch_variances') + '?historic=1')
    for row in rows:
        variance.accept(row['job'], request.user, reason, row['gap'])
    messages.success(request, f'{len(rows)} historic variance(s) accepted - {reason}')
    return redirect('dispatch_variances')
