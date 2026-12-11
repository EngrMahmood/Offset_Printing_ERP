import datetime
import io

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.http import HttpResponse, HttpResponseForbidden, JsonResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.urls import reverse
from django.utils import timezone
from django.views.decorators.http import require_POST

from core.models import Machine
from planning.models import PlanningJob
from production_plan import engine, services
from production_plan.models import PRIORITY_LABELS, PlanBlock, PlanItem, PlanSettings, ProductionPlan


def _back(plan_lane=''):
    url = reverse('production_plan:board')
    return redirect(f'{url}?lane={plan_lane}' if plan_lane else url)


def _slot_options(plan, settings_obj):
    out = []
    for d in plan.horizon_dates:
        day = datetime.date.fromisoformat(d)
        for shift in engine.SHIFTS:
            out.append({'value': f'{d}|{shift}', 'label': services.slot_label(day, shift)})
    return out


@login_required
def board(request):
    settings_obj = PlanSettings.get()
    plan = None
    plan_id = request.GET.get('plan')
    if plan_id and plan_id.isdigit():
        plan = ProductionPlan.objects.filter(pk=int(plan_id)).first()
    plan = plan or services.current_plan()
    can_edit = services.can_edit_plan(request.user)
    lane = request.GET.get('lane') if request.GET.get('lane') in engine.LANES else 'black'
    tab = request.GET.get('tab') if request.GET.get('tab') in ('plan', 'actual', 'history', 'hold', 'near') else 'plan'
    context = {
        'plan': plan, 'can_edit': can_edit, 'can_cant_run': services.can_report_cant_run(request.user),
        'cant_run_reasons': list(services.CANT_RUN_REASONS.items()), 'is_admin': request.user.is_superuser or request.user.is_staff,
        'lane': lane, 'tab': tab, 'lanes': [(k, engine.LANE_LABELS[k]) for k in engine.LANES],
        'priority_choices': sorted(PRIORITY_LABELS.items()), 'settings': settings_obj,
        'gated': services.pending_draft() is not None,
    }
    if plan is None:
        return render(request, 'production_plan/board.html', context)
    grid = services.plan_grid(plan, settings_obj)
    context.update({
        'grid': grid[lane], 'lane_stats': (plan.summary or {}).get('lanes', {}), 'overflow_new': (plan.summary or {}).get('overflow_new', []),
        'diff': (plan.summary or {}).get('diff', {}), 'slot_options': _slot_options(plan, settings_obj),
        'lane_tabs': [{'key': k, 'label': engine.LANE_LABELS[k], 'planned': g['planned'], 'capacity': g['capacity']} for k, g in grid.items()],
        'stats': (plan.summary or {}).get('lanes', {}).get(lane),
        'machines_all': [m for g in grid.values() for m in g['machines']],
        'blocks': PlanBlock.objects.filter(date__gte=timezone.localdate()).select_related('machine'),
    })
    cells = []
    for m in grid[lane]['machines']:
        row = {'machine': m, 'cells': []}
        for d, sh in grid[lane]['slots']:
            cell = grid[lane]['cells'][(m.id, d, sh)]
            row['cells'].append({'date': d, 'shift': sh, 'slot_value': f'{d.isoformat()}|{sh}', **cell})
        cells.append(row)
    context['rows'] = cells
    context['slot_headers'] = [{'date': d, 'shift': sh, 'label': services.slot_label(d, sh)} for d, sh in grid[lane]['slots']]
    context['hold_count'] = PlanningJob.objects.filter(
        is_active=True, is_on_hold=True, status__in=('released', 'in_production'),
    ).exclude(job_process_type='cut_and_pack').count()
    if tab == 'hold':
        context['held'] = _held_rows(plan, settings_obj)
    context['standby'] = services.standby_list(plan, settings_obj, limit=6).get(lane, [])
    near = _near_rows(settings_obj)
    context['near_count'] = len(near)
    if tab == 'near':
        context['near'] = near
    if tab == 'actual':
        context['actual_rows'] = [r for r in services.plan_vs_actual(plan, settings_obj) if r['lane'] == lane]
    if tab == 'history':
        context['events'] = plan.events.select_related('user')[:80]
    night_date, missing = services.night_entries_missing(plan.morning_date, settings_obj)
    context['night_missing'] = {'date': night_date, 'machines': missing}
    return render(request, 'production_plan/board.html', context)


def _near_rows(settings_obj):
    """Part-printed jobs whose remainder is inside the close tolerance: not planned, to be checked and closed by hand."""
    info = engine.load_jobs(settings_obj, timezone.localdate(), only_near=True)
    rows = []
    for v in info.values():
        planned = v['planned'] or 1
        rows.append({
            'job': v['job'], 'lane_label': engine.LANE_LABELS.get(v['lane'], 'No colour data'), 'planned': v['planned'], 'printed': v['printed'],
            'remaining': v['remaining'], 'pct_left': round(v['remaining'] * 100 / planned, 1), 'order_date': v['order_date'],
        })
    rows.sort(key=lambda r: (r['order_date'], r['job'].jc_number))
    return rows


def _held_rows(plan, settings_obj):
    """Jobs on hold that would otherwise be planned, with what is needed to put them back."""
    info = engine.load_jobs(settings_obj, timezone.localdate(), only_held=True)
    machines = engine.lane_machines(settings_obj)
    cap = int(settings_obj.shift_capacity)
    rows = []
    for job_id, v in info.items():
        job = v['job']
        lane = v['lane']
        rows.append({
            'job': job, 'lane': lane, 'lane_label': engine.LANE_LABELS.get(lane, 'No colour data'), 'remaining': v['remaining'],
            'order_date': v['order_date'], 'is_new': v['is_new'], 'priority': PRIORITY_LABELS.get(v['priority'], v['priority']),
            'reason': job.hold_reason, 'held_by': (job.hold_by.get_full_name() or job.hold_by.username) if job.hold_by_id else '',
            'held_at': job.hold_at, 'machines': machines.get(lane, []), 'default_qty': min(v['remaining'], cap),
            'can_add': bool(lane) and v['remaining'] > 0,
        })
    rows.sort(key=lambda r: (r['order_date'], r['job'].jc_number))
    return rows


def _require_editor(request):
    return None if services.can_edit_plan(request.user) else HttpResponseForbidden('Only planners and admins can change the plan.')


def _editable_plan(plan_id):
    plan = get_object_or_404(ProductionPlan, pk=plan_id)
    if plan.status == 'superseded':
        raise ValueError('This plan has been replaced by a newer one; open the current plan.')
    return plan


@login_required
@require_POST
def approve(request, plan_id):
    denied = _require_editor(request)
    if denied:
        return denied
    plan = get_object_or_404(ProductionPlan, pk=plan_id)
    try:
        services.approve(plan, request.user)
        messages.success(request, 'Plan approved. It goes out by email at the usual time, and planning is open again.')
    except ValueError as exc:
        messages.error(request, str(exc))
    return _back()


@login_required
@require_POST
def recalculate(request, plan_id):
    denied = _require_editor(request)
    if denied:
        return denied
    plan = get_object_or_404(ProductionPlan, pk=plan_id)
    services.rebalance(plan)
    services.log_event(plan, request.user, 'recalculated', 'planner asked for a recalculation')
    messages.success(request, 'Plan recalculated: your changes were kept, printed jobs removed, free capacity refilled.')
    return _back(request.POST.get('lane', ''))


def _job_remaining(job_id):
    info = engine.load_jobs(PlanSettings.get(), timezone.localdate()).get(job_id)
    return info


def _refuse_blocked_slot(machine, day, shift, settings_obj):
    lost, reason = engine.slot_losses([machine], [day], settings_obj).get((machine.id, day, shift), (0, ''))
    if lost >= 1:
        raise ValueError(f'{machine.name} cannot take work in that shift: {reason}.')


def _add_job(plan, user, post):
    """Put a job into a slot of the plan from form data. Raises ValueError with a message the planner can act on."""
    settings_obj = PlanSettings.get()
    try:
        job_id = int(post.get('job_id') or 0)
        info = _job_remaining(job_id)
        if info is None or not info['lane']:
            raise ValueError('That job cannot be planned: it must be released, have its plates, and not be on hold or merged under another job.')
        date_text, shift = (post.get('slot') or '').split('|')
        day = datetime.date.fromisoformat(date_text)
        machine = Machine.objects.get(pk=int(post.get('machine_id')))
        qty = int(post.get('qty') or 0)
    except (TypeError, ValueError, Machine.DoesNotExist) as exc:
        raise ValueError(str(exc) if isinstance(exc, ValueError) and str(exc).startswith('That job') else 'Pick the job, machine, shift and quantity.')
    if qty <= 0:
        raise ValueError('Enter how many impressions to plan.')
    _refuse_blocked_slot(machine, day, shift, settings_obj)
    already = sum(i.qty for i in plan.items.filter(planning_job_id=job_id))
    if qty > max(info['remaining'] - already, 0):
        raise ValueError(f"Only {max(info['remaining'] - already, 0):,} impressions of {info['job'].jc_number} are left to plan.")
    if shift == 'N' and info['is_new']:
        raise ValueError('A new job runs in a day shift. Move it to a day shift.')
    reason = (post.get('fifo_reason') or '').strip()
    window_jobs = _fifo_window_jobs(plan, info['lane'], settings_obj)
    if job_id not in window_jobs and not reason:
        raise ValueError('This job is outside the FIFO order for its lane. Write the reason in the FIFO reason box to plan it anyway.')
    last = plan.items.filter(machine=machine, plan_date=day, shift=shift).order_by('-sequence').first()
    PlanItem.objects.create(
        plan=plan, lane=info['lane'], machine=machine, plan_date=day, shift=shift, sequence=(last.sequence + 1) if last else 1,
        planning_job=info['job'], jc_number=info['job'].jc_number, sku=info['job'].sku or '', order_date=info['order_date'], qty=qty,
        remaining_at_plan=info['remaining'], priority=info['priority'], is_new=info['is_new'], pinned=True, manual=True,
        fifo_reason=reason if job_id not in window_jobs else '',
    )
    services.resequence(plan)
    services.log_event(plan, user, 'item_added', f"{info['job'].jc_number} {qty:,} on {machine.name} {date_text} {shift}" + (f' (FIFO jump: {reason})' if reason else ''))
    return info['job'], qty, machine


@login_required
@require_POST
def item_add(request, plan_id):
    denied = _require_editor(request)
    if denied:
        return denied
    lane = request.POST.get('lane', '')
    try:
        job, qty, machine = _add_job(_editable_plan(plan_id), request.user, request.POST)
        messages.success(request, f'Added {job.jc_number}: {qty:,} impressions on {machine.name}.')
    except ValueError as exc:
        messages.error(request, str(exc) or 'Could not add the job.')
    return _back(lane)


def _fifo_window_jobs(plan, lane, settings_obj):
    """Job ids that FIFO order would already put in this lane's plan (what is planned plus the oldest waiting)."""
    info = engine.load_jobs(settings_obj, timezone.localdate())
    planned = {i.planning_job_id: i.qty for i in plan.items.filter(lane=lane)}
    waiting = sorted(
        (j for j, v in info.items() if v['lane'] == lane and v['remaining'] > planned.get(j, 0)),
        key=lambda j: (-info[j]['priority'], info[j]['order_date'], info[j]['job'].jc_number),
    )
    window, acc = set(planned), 0
    cap = sum(c['cap'] for c in services.plan_grid(plan, settings_obj)[lane]['cells'].values()) - sum(planned.values())
    for j in waiting:
        if acc >= max(cap, 0):
            break
        window.add(j)
        acc += info[j]['remaining'] - planned.get(j, 0)
    return window


@login_required
@require_POST
def item_remove(request, plan_id, item_id):
    denied = _require_editor(request)
    if denied:
        return denied
    plan = get_object_or_404(ProductionPlan, pk=plan_id)
    item = get_object_or_404(PlanItem, pk=item_id, plan=plan)
    services.log_event(plan, request.user, 'item_removed', f'{item.jc_number} {item.qty:,} from {item.machine.name} {item.plan_date} {item.shift}')
    lane = item.lane
    item.delete()
    messages.success(request, f'Removed {item.jc_number} from the plan. It stays eligible and may return when the plan is recalculated; pin other jobs or put the job on hold to keep it out.')
    return _back(lane)


@login_required
@require_POST
def item_move(request, plan_id, item_id):
    denied = _require_editor(request)
    if denied:
        return denied
    plan = get_object_or_404(ProductionPlan, pk=plan_id)
    item = get_object_or_404(PlanItem, pk=item_id, plan=plan)
    try:
        date_text, shift = (request.POST.get('slot') or '').split('|')
        day = datetime.date.fromisoformat(date_text)
        machine = Machine.objects.get(pk=int(request.POST.get('machine_id')))
        if shift == 'N' and item.is_new:
            raise ValueError('A new job runs in a day shift.')
        qty = int(request.POST.get('qty') or item.qty)
        if qty <= 0 or qty > item.qty:
            raise ValueError(f'Move between 1 and {item.qty:,} impressions.')
        _refuse_blocked_slot(machine, day, shift, PlanSettings.get())
        last = plan.items.filter(machine=machine, plan_date=day, shift=shift).order_by('-sequence').first()
        target = dict(plan=plan, lane=item.lane, machine=machine, plan_date=day, shift=shift, sequence=(last.sequence + 1) if last else 1,
                      planning_job=item.planning_job, jc_number=item.jc_number, sku=item.sku, order_date=item.order_date, qty=qty,
                      remaining_at_plan=item.remaining_at_plan, priority=item.priority, is_new=item.is_new, is_chunk=item.is_chunk,
                      pinned=True, manual=True, fifo_reason=item.fifo_reason)
        PlanItem.objects.create(**target)
        if qty == item.qty:
            item.delete()
        else:
            item.qty -= qty
            item.save(update_fields=['qty'])
        services.resequence(plan)
        services.log_event(plan, request.user, 'item_moved', f'{item.jc_number} {qty:,} to {machine.name} {date_text} {shift}')
        messages.success(request, f'Moved {qty:,} impressions of {item.jc_number} to {machine.name}.')
    except (ValueError, Machine.DoesNotExist) as exc:
        messages.error(request, str(exc) or 'Could not move the job.')
    return _back(item.lane)


@login_required
@require_POST
def item_pin(request, plan_id, item_id):
    denied = _require_editor(request)
    if denied:
        return denied
    plan = get_object_or_404(ProductionPlan, pk=plan_id)
    item = get_object_or_404(PlanItem, pk=item_id, plan=plan)
    item.pinned = not item.pinned
    item.save(update_fields=['pinned'])
    services.log_event(plan, request.user, 'item_pinned' if item.pinned else 'item_unpinned', item.jc_number)
    return _back(item.lane)


@login_required
@require_POST
def set_priority(request, plan_id):
    """Priority lives on the planning job (Urgent..Low); the engine puts higher priority ahead of age."""
    denied = _require_editor(request)
    if denied:
        return denied
    plan = get_object_or_404(ProductionPlan, pk=plan_id)
    job = get_object_or_404(PlanningJob, pk=int(request.POST.get('job_id') or 0))
    try:
        priority = int(request.POST.get('priority'))
        if priority not in PRIORITY_LABELS:
            raise ValueError
    except (TypeError, ValueError):
        messages.error(request, 'Pick a priority from Low to Urgent.')
        return _back(request.POST.get('lane', ''))
    old = job.priority
    job.priority = priority
    job.save(update_fields=['priority'])
    plan.items.filter(planning_job=job).update(priority=priority)
    services.resequence(plan)
    services.log_event(plan, request.user, 'priority', f'{job.jc_number}: {PRIORITY_LABELS.get(old, old)} -> {PRIORITY_LABELS[priority]}')
    messages.success(request, f'{job.jc_number} is now {PRIORITY_LABELS[priority]} priority. The rows are re-ordered now; Recalculate to also let it take free capacity.')
    return _back(request.POST.get('lane', ''))


@login_required
@require_POST
def block_add(request, plan_id):
    denied = _require_editor(request)
    if denied:
        return denied
    plan = get_object_or_404(ProductionPlan, pk=plan_id)
    try:
        machine = Machine.objects.get(pk=int(request.POST.get('machine_id')))
        day = datetime.date.fromisoformat(request.POST.get('date'))
        shift = request.POST.get('shift') if request.POST.get('shift') in ('D', 'N', 'B') else 'B'
        PlanBlock.objects.get_or_create(machine=machine, date=day, shift=shift, defaults={
            'reason': (request.POST.get('reason') or 'Blocked by planner')[:200], 'created_by': request.user})
        services.log_event(plan, request.user, 'block_added', f'{machine.name} {day} {shift}')
        messages.success(request, f'{machine.name} is blocked on {day:%a %d %b}. Recalculate to move its jobs.')
    except (ValueError, TypeError, Machine.DoesNotExist):
        messages.error(request, 'Pick a machine and a date.')
    return _back(request.POST.get('lane', ''))


@login_required
@require_POST
def block_remove(request, plan_id, block_id):
    denied = _require_editor(request)
    if denied:
        return denied
    plan = get_object_or_404(ProductionPlan, pk=plan_id)
    PlanBlock.objects.filter(pk=block_id).delete()
    services.log_event(plan, request.user, 'block_removed', str(block_id))
    return _back(request.POST.get('lane', ''))


def _notify_cant_run(plan, user, title, message):
    from core.notifications import notify_roles

    try:
        notify_roles(
            ['planner', 'admin', 'manager', 'production_manager', 'production'], event_type='production_plan.cant_run',
            title=title, message=message, link=reverse('production_plan:board'), entity_type='production_plan', entity_id=plan.pk, actor=user,
        )
    except Exception:  # noqa: BLE001 - a notification failure must never undo the swap
        pass


@login_required
@require_POST
def item_cant_run(request, plan_id, item_id):
    """A planned job cannot run (plate, material, machine): keep it out and fill the freed shift from the standby list.

    Plate / material / other: the job is put on hold with the reason (it stays out until released) and every shift it
    held is refilled with the first jobs on the standby list. Machine: that machine is blocked for the shift and its
    jobs move to another machine of the lane that has room (what does not fit is taken out for the next recalculation)."""
    if not services.can_report_cant_run(request.user):
        return HttpResponseForbidden('Only planners, admins and the production side can report a job that cannot run.')
    plan = get_object_or_404(ProductionPlan, pk=plan_id)
    if plan.status == 'superseded':
        messages.error(request, 'This plan has been replaced by a newer one; open the current plan.')
        return _back()
    item = get_object_or_404(PlanItem, pk=item_id, plan=plan)
    key = request.POST.get('reason') if request.POST.get('reason') in services.CANT_RUN_REASONS else 'other'
    label = services.CANT_RUN_REASONS[key]
    note = (request.POST.get('note') or '').strip()[:150]
    why = f'{label}: {note}' if note else label
    machine, day, shift, lane, job, jc = item.machine, item.plan_date, item.shift, item.lane, item.planning_job, item.jc_number
    slot_text = services.slot_label(day, shift)
    settings_obj = PlanSettings.get()

    if key == 'machine':
        PlanBlock.objects.get_or_create(machine=machine, date=day, shift=shift, defaults={'reason': why[:200], 'created_by': request.user})
        siblings = list(plan.items.filter(machine=machine, plan_date=day, shift=shift).order_by('sequence'))
        others = [m for m in engine.lane_machines(settings_obj).get(lane, []) if m.id != machine.id]
        moved, dropped = [], []
        for it in siblings:
            target = None
            for m in others:
                used = sum(i.qty for i in plan.items.filter(machine=m, plan_date=day, shift=shift))
                if engine.available_capacity(m.id, day, shift, settings_obj, engine.slot_losses([m], [day], settings_obj)) - used >= it.qty:
                    target = m
                    break
            if target is None:
                dropped.append(it.jc_number)
                it.delete()
                continue
            last = plan.items.filter(machine=target, plan_date=day, shift=shift).order_by('-sequence').first()
            it.machine, it.sequence, it.pinned, it.manual = target, (last.sequence + 1) if last else 1, True, True
            it.save(update_fields=['machine', 'sequence', 'pinned', 'manual'])
            moved.append(f'{it.jc_number} to {target.name}')
        services.resequence(plan)
        detail = f'{machine.name} cannot run {slot_text} ({why}). Moved: {", ".join(moved) or "none"}.' + (f' No room for: {", ".join(dropped)}.' if dropped else '')
        services.log_event(plan, request.user, 'cant_run', detail)
        _notify_cant_run(plan, request.user, f'{machine.name} cannot run {slot_text}', detail)
        messages.success(request, detail + (' Recalculate to re-place the jobs that had no room.' if dropped else ''))
        return _back(lane)

    if job is not None:
        job.is_on_hold = True
        job.hold_reason = why[:500]
        job.hold_by = request.user
        job.hold_at = timezone.now()
        job.save(update_fields=['is_on_hold', 'hold_reason', 'hold_by', 'hold_at', 'updated_at'])
    freed = sorted(plan.items.filter(planning_job=job).values_list('machine_id', 'plan_date', 'shift', 'qty'), key=lambda r: (r[1], r[2])) if job else [(machine.id, day, shift, item.qty)]
    if job:
        plan.items.filter(planning_job=job).delete()
    else:
        item.delete()
    placed = []
    for machine_id, d, sh, qty in freed:
        placed += [(d, sh, jc2, q) for jc2, q in services.swap_in_standby(plan, request.user, Machine.objects.get(pk=machine_id), d, sh, qty, f'{jc} {label.lower()}', settings_obj)]
    services.resequence(plan)
    swapped = ', '.join(f'{jc2} {q:,} ({services.slot_label(d, sh)})' for d, sh, jc2, q in placed) or 'nothing fitted from the standby list'
    detail = f'{jc} cannot run ({why}); put on hold. Standby in: {swapped}.'
    services.log_event(plan, request.user, 'cant_run', detail)
    _notify_cant_run(plan, request.user, f'{jc} cannot run on {machine.name}, {slot_text}', detail)
    messages.success(request, detail + ' Release it from the "On hold" tab when the problem is fixed.')
    return _back(lane)


@login_required
@require_POST
def item_hold(request, plan_id, item_id):
    """Remove the job from the plan and put it on hold, so no recalculation brings it back."""
    denied = _require_editor(request)
    if denied:
        return denied
    plan = get_object_or_404(ProductionPlan, pk=plan_id)
    item = get_object_or_404(PlanItem, pk=item_id, plan=plan)
    job, lane = item.planning_job, item.lane
    if job is None:
        messages.error(request, 'This entry has no planning job to hold.')
        return _back(lane)
    reason = (request.POST.get('reason') or '').strip() or 'Kept out of the production plan'
    job.is_on_hold = True
    job.hold_reason = reason[:500]
    job.hold_by = request.user
    job.hold_at = timezone.now()
    job.save(update_fields=['is_on_hold', 'hold_reason', 'hold_by', 'hold_at', 'updated_at'])
    removed = plan.items.filter(planning_job=job).delete()[0]
    services.log_event(plan, request.user, 'job_held', f'{job.jc_number}: {reason} ({removed} entr{"y" if removed == 1 else "ies"} removed)')
    messages.success(request, f'{job.jc_number} was removed from the plan and put on hold. Release it from the "On hold" tab to plan it again.')
    return _back(lane)


@login_required
@require_POST
def hold_release(request, plan_id, job_id):
    """Take a job off hold; with a machine, shift and quantity it is also added straight to the plan."""
    denied = _require_editor(request)
    if denied:
        return denied
    plan = get_object_or_404(ProductionPlan, pk=plan_id)
    job = get_object_or_404(PlanningJob, pk=job_id, is_on_hold=True)
    job.is_on_hold = False
    job.hold_reason = ''
    job.hold_by = None
    job.hold_at = None
    job.save(update_fields=['is_on_hold', 'hold_reason', 'hold_by', 'hold_at', 'updated_at'])
    services.log_event(plan, request.user, 'hold_released', job.jc_number)
    if request.POST.get('mode') == 'add':
        try:
            _, qty, machine = _add_job(_editable_plan(plan_id), request.user, {**request.POST.dict(), 'job_id': job.id})
            messages.success(request, f'{job.jc_number}: hold released and {qty:,} impressions added on {machine.name}.')
        except ValueError as exc:
            messages.warning(request, f'{job.jc_number}: hold released, but it was not added to the plan. {exc}')
    else:
        messages.success(request, f'{job.jc_number}: hold released. It is eligible again and joins the plan at the next recalculation.')
    return redirect(f"{reverse('production_plan:board')}?tab=hold")


@login_required
def job_search(request):
    """Type-ahead for the add-job box: eligible jobs matching a JC or SKU."""
    if not services.can_edit_plan(request.user):
        return JsonResponse({'results': []}, status=403)
    q = (request.GET.get('q') or '').strip().lower()
    if len(q) < 2:
        return JsonResponse({'results': []})
    info = engine.load_jobs(PlanSettings.get(), timezone.localdate())
    rows = []
    for job_id, v in info.items():
        job = v['job']
        if v['lane'] and v['remaining'] > 0 and (q in job.jc_number.lower() or q in (job.sku or '').lower()):
            rows.append({'id': job_id, 'jc': job.jc_number, 'sku': job.sku, 'lane': v['lane'], 'remaining': v['remaining'],
                         'new': v['is_new'], 'order_date': v['order_date'].isoformat()})
    rows.sort(key=lambda r: (r['order_date'], r['jc']))
    return JsonResponse({'results': rows[:12]})


@login_required
def export(request, plan_id, kind):
    from reports.export.services import export_as_pdf, export_as_xlsx

    plan = get_object_or_404(ProductionPlan, pk=plan_id)
    payload = services.export_payload(plan)
    stem = f'production-plan-{plan.morning_date.isoformat()}'
    if kind == 'xlsx':
        response = HttpResponse(export_as_xlsx(payload), content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    elif kind == 'pdf':
        response = HttpResponse(export_as_pdf(payload), content_type='application/pdf')
    else:
        return HttpResponse(status=404)
    response['Content-Disposition'] = f'attachment; filename="{stem}.{kind}"'
    return response


@login_required
def share_text(request, plan_id):
    """The WhatsApp message for a plan (text); the picture comes from share_image."""
    plan = get_object_or_404(ProductionPlan, pk=plan_id)
    return JsonResponse({'text': services.whatsapp_text(plan), 'image_url': reverse('production_plan:share_image', args=[plan.pk]),
                         'pdf_url': reverse('production_plan:export', args=[plan.pk, 'pdf'])})


@login_required
def share_image(request, plan_id):
    plan = get_object_or_404(ProductionPlan, pk=plan_id)
    response = HttpResponse(services.render_plan_image(plan), content_type='image/png')
    response['Content-Disposition'] = 'inline; filename="production-plan.png"'
    response['Cache-Control'] = 'no-store'
    return response


@login_required
@require_POST
def email_now(request, plan_id):
    """Admin: send the plan email right now (for a test or a resend)."""
    if not (request.user.is_superuser or request.user.is_staff):
        return HttpResponseForbidden('Admin only.')
    plan = get_object_or_404(ProductionPlan, pk=plan_id)
    try:
        services.send_plan_email(plan)
        messages.success(request, 'Plan email sent to the planners with printing in CC.')
    except Exception as exc:
        messages.error(request, f'Could not send the email: {exc}')
    return _back()


@login_required
def settings_page(request):
    if not (request.user.is_superuser or request.user.is_staff):
        return HttpResponseForbidden('Admin only.')
    from production_plan.forms import PlanSettingsForm

    obj = PlanSettings.get()
    form = PlanSettingsForm(request.POST or None, instance=obj)
    if request.method == 'POST' and form.is_valid():
        form.save()
        messages.success(request, 'Plan settings saved.')
        return redirect('production_plan:settings')
    return render(request, 'production_plan/settings.html', {'form': form})
