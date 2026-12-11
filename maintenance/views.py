import logging
from datetime import date, datetime, timedelta

from django.conf import settings
from django.contrib import messages
from django.core.exceptions import PermissionDenied, ValidationError
from django.db import transaction
from django.db.models import Q, Sum
from django.http import HttpResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.urls import reverse
from django.utils import timezone
from django.views.decorators.http import require_POST

from core.models import Production
from core.permissions import user_has_permission

from . import workflow
from .decorators import maintenance_required, maintenance_requests_required, maintenance_staff_required
from .downtime_analysis import build_downtime_analysis, fmt_duration, interval_timeline, recent_intervals
from .forms import ComplaintForm, MaintenanceAttachmentForm, MaintenanceRequestForm, PreventiveMaintenancePlanForm
from .models import (
    FaultCategory, MaintenanceAttachment, MaintenanceRecord, MaintenanceServiceJob, MaintenanceSparePart,
    PreventiveMaintenancePlan,
)
from .permissions import WORK_ROLES, can_work, is_maintenance_staff, require_record_access, role_of
from .reporting import build_report
from .services import (
    create_pm_record, generate_record_no, log_activity, notify_assigned, notify_complaint_raised,
    notify_planning_blocked, open_downtime, open_pm_record, pm_plan_status, raise_request, soft_delete_record,
)

logger = logging.getLogger(__name__)

DUPLICATE_SUBMIT_WINDOW = timedelta(minutes=2)
MAINTENANCE_TYPE_CODES = ('MNT', 'SRV')


def workers():
    from django.contrib.auth import get_user_model

    return get_user_model().objects.filter(is_active=True, profile__role__in=WORK_ROLES).select_related('profile')


def _parse_date(value):
    try:
        return date.fromisoformat((value or '').strip())
    except ValueError:
        return None


def _parse_datetime(value):
    try:
        parsed = datetime.fromisoformat((value or '').strip())
    except ValueError:
        return None
    return parsed if timezone.is_aware(parsed) else timezone.make_aware(parsed)


def _yes_no(value):
    return {'yes': True, 'no': False}.get(value)


# --------------------------------------------------------------------------- board

@maintenance_required
def dashboard(request):
    """One board: what is stopped, what needs doing and what waits for approval."""
    is_staff = is_maintenance_staff(request.user)
    tickets = MaintenanceRecord.objects.filter(is_active=True).select_related('machine', 'assigned_to', 'pm_plan').prefetch_related('fault_types')
    if not is_staff:
        tickets = tickets.filter(reported_by=request.user)

    q = request.GET.get('q', '').strip()
    show_all = request.GET.get('show') == 'all' or bool(q)
    if q:
        tickets = tickets.filter(
            Q(record_no__icontains=q) | Q(machine__name__icontains=q) | Q(fault_description__icontains=q)
        )
    if request.GET.get('export') == 'xlsx':
        if not is_staff:
            raise PermissionDenied
        return _export_records_xlsx(tickets.order_by('-created_at'))

    context = {'is_staff': is_staff, 'q': q, 'show_all': show_all}
    if show_all:
        context['tickets'] = tickets.order_by('-created_at')[:500]
    else:
        unfinished = list(tickets.filter(status__in=MaintenanceRecord.OPEN_STATUSES).order_by('created_at'))
        stopped = [r for r in unfinished if r.machine_stopped]
        running = [r for r in unfinished if not r.machine_stopped]
        week_ago = timezone.now() - timedelta(days=7)
        context['columns'] = [
            {'title': 'Stopped now', 'tone': 'stop', 'tickets': stopped},
            {'title': 'To do', 'tone': '', 'tickets': [r for r in running if r.status == 'OPEN']},
            {'title': 'In progress', 'tone': '', 'tickets': [r for r in running if r.status == 'IN_PROGRESS']},
            {'title': 'Waiting for parts / outside work', 'tone': 'wait',
             'tickets': [r for r in running if r.status == 'WAITING']},
            {'title': 'Done, waiting for approval', 'tone': 'wait',
             'tickets': list(tickets.filter(status='DONE').order_by('work_end_at'))},
            {'title': 'Approved this week', 'tone': 'ok',
             'tickets': list(tickets.filter(status='APPROVED', approved_at__gte=week_ago).order_by('-approved_at'))},
        ]
    return render(request, 'maintenance/dashboard.html', context)


def _export_records_xlsx(records):
    import openpyxl

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = 'Maintenance Tickets'
    sheet.append([
        'Ticket', 'Machine', 'Reported', 'Type', 'Done by', 'Machine stopped', 'Status', 'Problem', 'What was done',
        'Assigned to', 'Hours', 'Total cost',
    ])
    for record in records:
        sheet.append([
            record.record_no, str(record.machine), str(record.reported_date), record.get_maintenance_type_display(),
            record.get_execution_type_display() if record.status in MaintenanceRecord.FINISHED_STATUSES else '',
            'Yes' if record.machine_stopped else 'No', record.get_status_display(), record.fault_description,
            record.repair_action, str(record.assigned_to or ''), float(record.labour_hours), float(record.total_cost),
        ])
    response = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    response['Content-Disposition'] = 'attachment; filename=maintenance_tickets.xlsx'
    workbook.save(response)
    return response


# --------------------------------------------------------------------------- report a problem

@maintenance_required
def complaint_create(request):
    """Pick a machine, say what is wrong and whether it has stopped. Nothing else."""
    duplicate_records = None
    if request.method == 'POST':
        form = ComplaintForm(request.POST, request.FILES)
        if form.is_valid():
            machine = form.cleaned_data['machine']
            description = form.cleaned_data['fault_description'].strip()

            # Double-click / refresh guard.
            recent = MaintenanceRecord.objects.filter(
                reported_by=request.user, machine=machine, fault_description=description, is_active=True,
                created_at__gte=timezone.now() - DUPLICATE_SUBMIT_WINDOW,
            ).first()
            if recent:
                messages.info(request, f'{recent.record_no} was already reported.')
                return redirect('maintenance:record_detail', pk=recent.pk)

            duplicate_records = MaintenanceRecord.objects.filter(
                machine=machine, is_active=True, status__in=MaintenanceRecord.OPEN_STATUSES,
            )
            if not duplicate_records.exists() or request.POST.get('confirm_duplicate') == '1':
                stopped = form.cleaned_data['machine_stopped'] == 'yes'
                with transaction.atomic():
                    record = form.save(commit=False)
                    record.reported_by = request.user
                    record.reported_date = timezone.localdate()
                    record.status = 'OPEN'
                    if form.cleaned_data.get('improvement'):
                        record.maintenance_type = 'IMPROVEMENT'
                    else:
                        record.maintenance_type = 'BREAKDOWN' if stopped else 'CORRECTIVE'
                    record.priority = 'CRITICAL' if stopped else 'MEDIUM'
                    record.machine_stopped = stopped
                    record.save()
                    generate_record_no(record)
                    log_activity(record, request.user, 'Problem reported', to_status=record.status)
                    if stopped:
                        open_downtime(record, reason='BREAKDOWN')
                    photo = form.cleaned_data.get('photo')
                    if photo:
                        MaintenanceAttachment.objects.create(record=record, file=photo, uploaded_by=request.user)
                try:
                    notify_complaint_raised(record, request.user)
                    if stopped:
                        notify_planning_blocked(record, request.user)
                except Exception:
                    logger.exception('Complaint notification failed for %s', record.pk)
                messages.success(request, f'{record.record_no} reported. Maintenance has been told.')
                return redirect('maintenance:record_detail', pk=record.pk)
    else:
        form = ComplaintForm(initial={'machine': request.GET.get('machine')})
    return render(request, 'maintenance/complaint_form.html', {'form': form, 'duplicate_records': duplicate_records})


# --------------------------------------------------------------------------- ticket

def _request_card(item_request, kind):
    """One linked Item Request, in the words the ticket uses."""
    procurement = getattr(item_request, 'procurement', None)
    status = item_request.status
    if kind == 'SRV':
        steps = ['Submitted', 'Approved', 'Code opening / PO', 'Vendor working', 'Returned']
        reached = {'APPROVED': 1, 'IN_PROCUREMENT': 2, 'RECEIVED': 4, 'CLOSED': 4}.get(status, 0)
        if reached == 2 and procurement and procurement.po_date:
            reached = 3
    else:
        steps = ['Submitted', 'Approved', 'In procurement', 'Received']
        reached = {'APPROVED': 1, 'IN_PROCUREMENT': 2, 'RECEIVED': 3, 'CLOSED': 3}.get(status, 0)
    return {
        'request': item_request,
        'procurement': procurement,
        'steps': [{'label': label, 'done': index <= reached} for index, label in enumerate(steps)],
        'problem': status in ('REJECTED', 'NEEDS_REVISION'),
    }


def _request_cards(record):
    cards = [
        _request_card(line.item_request, 'MNT')
        for line in record.spare_parts.select_related('item_request__procurement') if line.item_request_id
    ]
    cards += [
        _request_card(job.item_request, 'SRV')
        for job in record.service_jobs.select_related('item_request__procurement') if job.item_request_id
    ]
    return cards


def _linkable_requests(record):
    """Requests raised directly that could belong to this ticket."""
    from supply_chain.models import ItemRequest

    return (
        ItemRequest.objects.filter(
            Q(machine=record.machine) | Q(machine__isnull=True),
            is_active=True, request_type__code__in=MAINTENANCE_TYPE_CODES,
            created_at__gte=timezone.now() - timedelta(days=90),
            maintenance_spare_lines__isnull=True, maintenance_service_jobs__isnull=True,
        ).exclude(status='REJECTED').select_related('request_type').order_by('-created_at')[:60]
    )


@maintenance_required
def record_detail(request, pk):
    record = get_object_or_404(
        MaintenanceRecord.objects.select_related('machine', 'assigned_to', 'approved_by', 'done_by', 'pm_plan'),
        pk=pk, is_active=True,
    )
    require_record_access(request.user, record)
    worker = can_work(request.user)
    editable = worker and record.status != 'CANCELLED'
    context = {
        'record': record,
        'actions': workflow.available_actions(record, request.user),
        'can_work': worker,
        'editable': editable,
        'planned': workflow.is_planned(record),
        'status_help': workflow.STATUS_HELP.get(record.status, ''),
        'auto_days': workflow.auto_approve_days(),
        'request_cards': _request_cards(record),
        'checklist_items': record.checklist_items.select_related('done_by'),
        'checklist_open': record.checklist_items.filter(is_done=False).exists(),
        'activity_log': record.activity_log.select_related('actor'),
        'attachments': record.attachments.select_related('uploaded_by'),
        'attachment_form': MaintenanceAttachmentForm(),
        'downtime_intervals': [
            {'interval': interval, 'steps': interval_timeline(interval)}
            for interval in record.downtime_intervals.prefetch_related('phases__record')
        ],
        'areas': FaultCategory.objects.filter(is_active=True),
        'chosen_areas': set(record.fault_types.values_list('pk', flat=True)),
        'workers': workers() if editable else None,
        'linkable': _linkable_requests(record) if editable and record.status in MaintenanceRecord.OPEN_STATUSES else None,
        'is_manager': request.user.is_superuser or role_of(request.user) in ('admin', 'manager'),
        'priority_choices': MaintenanceRecord.PRIORITY_CHOICES,
        'can_delete': request.user.is_superuser,
    }
    return render(request, 'maintenance/record_detail.html', context)


def _checked_upload(upload):
    if upload is None:
        return None
    from supply_chain.forms import compress_image_upload

    from .forms import validate_attachment

    try:
        validate_attachment(upload)
    except ValidationError as exc:
        raise workflow.TransitionError(' '.join(exc.messages))
    return compress_image_upload(upload)


def _part_lines(request):
    names = request.POST.getlist('part_description')
    quantities = request.POST.getlist('part_quantity')
    units = request.POST.getlist('part_uom')
    numbers = request.POST.getlist('part_number')
    needed = request.POST.getlist('part_needed_by')
    lines = []
    for index, name in enumerate(names):
        def at(values):
            return values[index] if index < len(values) else ''

        lines.append({
            'description': name, 'quantity': at(quantities), 'uom': at(units), 'part_number': at(numbers).strip(),
            'needed_by': _parse_date(at(needed)), 'attachment': _checked_upload(request.FILES.get(f'part_photo_{index}')),
        })
    return lines


@maintenance_required
@require_POST
def record_action(request, pk):
    """Every button on the ticket. The workflow decides who may do what."""
    record = get_object_or_404(MaintenanceRecord, pk=pk, is_active=True)
    require_record_access(request.user, record)
    user, post = request.user, request.POST
    action = post.get('action', '')
    back = redirect('maintenance:record_detail', pk=record.pk)
    try:
        if action == 'start':
            workflow.start(record, user, machine_stopped=_yes_no(post.get('stopped')),
                           expected_back=_parse_datetime(post.get('expected_back')))
            messages.success(request, 'Started.')
        elif action == 'parts':
            workflow.request_parts(record, user, _part_lines(request))
            messages.success(request, 'Part request sent to Supply Chain.')
        elif action == 'service':
            workflow.request_service(
                record, user, post.get('scope'), post.get('vendor'), needed_by=_parse_date(post.get('needed_by')),
                attachment=_checked_upload(request.FILES.get('photo')),
            )
            messages.success(request, 'Outside work request sent to Supply Chain.')
        elif action == 'resume':
            workflow.resume(record, user)
            messages.success(request, 'Work resumed.')
        elif action == 'done':
            record = workflow.mark_done(
                record, user, post.get('what'), _yes_no(post.get('running')), post.getlist('done_by'),
                labour_hours=post.get('labour_hours', '').strip(),
            )
            messages.success(request, 'Done. Waiting for approval.' if record.status == 'DONE'
                             else 'Saved. The ticket stays open because the machine is still stopped.')
        elif action == 'approve':
            workflow.approve(record, user)
            messages.success(request, 'Approved.')
        elif action == 'reopen':
            workflow.reopen(record, user, post.get('note'), _yes_no(post.get('stopped')))
            messages.success(request, 'Reopened. Maintenance will see it on the board.')
        elif action == 'cancel':
            workflow.cancel(record, user, post.get('note'), machine_state=post.get('machine_state', ''))
            messages.success(request, 'Ticket cancelled.')
        elif action == 'comment':
            note = post.get('note', '').strip()
            if not note:
                raise workflow.TransitionError('Write a comment first.')
            log_activity(record, user, 'Comment', note=note)
            messages.success(request, 'Comment added.')
        elif action == 'delete':
            if not user.is_superuser:
                raise PermissionDenied
            soft_delete_record(record, user, post.get('note', ''))
            messages.success(request, f'{record.record_no} deleted.')
            return redirect('maintenance:dashboard')
        elif action in ('areas', 'assign', 'priority', 'link', 'checklist'):
            _edit_details(request, record, action)
        else:
            raise workflow.TransitionError('Unknown action.')
    except ValueError as exc:          # TransitionError is a ValueError
        messages.error(request, str(exc))
    return back


def _edit_details(request, record, action):
    user, post = request.user, request.POST
    if not can_work(user):
        raise workflow.TransitionError('Only maintenance or a manager can change this.')
    if record.status == 'CANCELLED':
        raise workflow.TransitionError('This ticket is cancelled.')
    if action == 'areas':
        record.fault_types.set(FaultCategory.objects.filter(
            is_active=True, pk__in=[value for value in post.getlist('areas') if value.isdigit()],
        ))
        messages.success(request, 'Problem area saved.')
    elif action == 'assign':
        value = post.get('assigned_to', '')
        person = workers().filter(pk=value).first() if value.isdigit() else None
        if person is None:
            raise workflow.TransitionError('Pick who to assign.')
        record.assigned_to = person
        record.save(update_fields=['assigned_to', 'updated_at'])
        log_activity(record, user, 'Assigned', note=f'To {person}')
        notify_assigned(record, user)
        messages.success(request, f'Assigned to {person}.')
    elif action == 'priority':
        if not (user.is_superuser or role_of(user) in ('admin', 'manager')):
            raise workflow.TransitionError('Only a manager can change the priority.')
        priority = post.get('priority')
        if priority not in dict(MaintenanceRecord.PRIORITY_CHOICES):
            raise workflow.TransitionError('Pick a priority.')
        record.priority = priority
        record.save(update_fields=['priority', 'updated_at'])
        log_activity(record, user, 'Priority changed', note=record.get_priority_display())
        messages.success(request, 'Priority saved.')
    elif action == 'link':
        value = post.get('item_request', '')
        with transaction.atomic():
            item_request = next((r for r in _linkable_requests(record) if str(r.pk) == value), None)
            if item_request is None:
                raise workflow.TransitionError('Pick a request that is not linked to another ticket.')
            if item_request.request_type.code == 'SRV':
                MaintenanceServiceJob.objects.create(
                    record=record, scope=item_request.item_title, item_request=item_request)
            else:
                MaintenanceSparePart.objects.create(
                    record=record, description=item_request.item_title[:255], quantity=item_request.required_quantity,
                    uom=item_request.uom[:30], item_request=item_request,
                )
            log_activity(record, user, 'Request linked', note=item_request.request_no or str(item_request.pk))
        messages.success(request, 'Request linked to this ticket.')
    elif action == 'checklist':
        now = timezone.now()
        changed = 0
        for item in record.checklist_items.all():
            done = post.get(f'done_{item.pk}') == 'on'
            finding = post.get(f'finding_{item.pk}', '').strip()
            if done == item.is_done and finding == item.finding:
                continue
            item.is_done, item.finding = done, finding
            if done and not item.done_at:
                item.done_by, item.done_at = user, now
            if not done:
                item.done_by, item.done_at = None, None
            item.save()
            changed += 1
        if changed:
            log_activity(record, user, 'Checklist updated', note=f'{changed} item(s) changed')
        messages.success(request, 'Checklist saved.')


@maintenance_required
def attachment_add(request, pk):
    record = get_object_or_404(MaintenanceRecord, pk=pk, is_active=True)
    require_record_access(request.user, record)
    if request.method == 'POST':
        form = MaintenanceAttachmentForm(request.POST, request.FILES)
        if form.is_valid():
            attachment = form.save(commit=False)
            attachment.record = record
            attachment.uploaded_by = request.user
            attachment.save()
            messages.success(request, 'File uploaded.')
        else:
            messages.error(request, 'Could not upload the file.')
    return redirect('maintenance:record_detail', pk=record.pk)


# --------------------------------------------------------------------------- requests

@maintenance_requests_required
def requests_view(request):
    """Parts and outside services, with or without a ticket. The only place MNT and SRV are raised."""
    from supply_chain.models import ItemRequest

    user = request.user
    worker = can_work(user)
    sees_all = user.is_superuser or (is_maintenance_staff(user) and user_has_permission(user, 'nav.maintenance'))
    may_raise = worker or user_has_permission(user, 'nav.maintenance_requests')

    form = MaintenanceRequestForm(with_ticket=worker)
    if request.method == 'POST':
        if not may_raise:
            raise PermissionDenied
        form = MaintenanceRequestForm(request.POST, request.FILES, with_ticket=worker)
        if form.is_valid():
            data = form.cleaned_data
            record = data.get('ticket')
            is_service = data['kind'] == 'SRV'
            title = data['item']
            machine = data.get('machine') or (record.machine if record else None)
            description = (data.get('purpose') or '').strip()
            if record is not None:
                description = f'Maintenance ticket {record.record_no}\n{description}'.strip()
            if data.get('vendor'):
                description = f'{description}\nSuggested vendor: {data["vendor"]}'.strip()
            try:
                with transaction.atomic():
                    item_request = raise_request(
                        type_code=data['kind'], user=user,
                        title=f'Outside repair - {title}' if is_service else title,
                        quantity=1 if is_service else data['quantity'], uom='Job' if is_service else data['uom'],
                        machine=machine, specifications=title, description=description,
                        part_number=data.get('part_number', ''), needed_by=data.get('needed_by'),
                        attachment=data.get('photo'),
                    )
                    if record is not None:
                        if is_service:
                            MaintenanceServiceJob.objects.create(
                                record=record, scope=title, vendor=data.get('vendor', ''), item_request=item_request)
                        else:
                            MaintenanceSparePart.objects.create(
                                record=record, description=title, quantity=data['quantity'], uom=data['uom'],
                                item_request=item_request)
                        log_activity(record, user, 'Request linked', note=item_request.request_no)
            except ValueError as exc:
                messages.error(request, str(exc))
            else:
                messages.success(request, f'{item_request.request_no} sent for approval.')
                return redirect('maintenance:requests')

    rows = (
        ItemRequest.objects.filter(is_active=True, request_type__code__in=MAINTENANCE_TYPE_CODES)
        .select_related('request_type', 'machine', 'raised_by')
        .prefetch_related('maintenance_spare_lines__record', 'maintenance_service_jobs__record')
        .order_by('-created_at')
    )
    if not sees_all:
        rows = rows.filter(raised_by=user)
    table = []
    for item_request in rows[:300]:
        links = list(item_request.maintenance_spare_lines.all()) + list(item_request.maintenance_service_jobs.all())
        record = next((link.record for link in links if not link.record.archived_at and link.record.is_active), None)
        table.append({'request': item_request, 'record': record})
    return render(request, 'maintenance/requests.html', {
        'rows': table, 'form': form, 'may_raise': may_raise, 'sees_all': sees_all,
    })


# --------------------------------------------------------------------------- preventive

@maintenance_staff_required
def pm_plan_list(request):
    plans = list(PreventiveMaintenancePlan.objects.select_related('machine', 'assigned_to'))
    machine_ids = {plan.machine_id for plan in plans if plan.interval_type == 'IMPRESSIONS'}
    totals = {
        row['machine_id']: row['total'] or 0
        for row in Production.objects.filter(machine_id__in=machine_ids, is_active=True)
        .values('machine_id').annotate(total=Sum('impressions'))
    }
    rank = {'overdue': 0, 'soon': 1, 'upcoming': 2, 'unset': 3, 'inactive': 4}
    rows = []
    for plan in plans:
        state, label = pm_plan_status(plan, impression_total=totals.get(plan.machine_id, 0))
        rows.append({
            'plan': plan, 'state': state, 'label': label, 'impressions_run': totals.get(plan.machine_id),
            'open_job': open_pm_record(plan),
        })
    rows.sort(key=lambda row: (rank[row['state']], row['plan'].machine.name))
    return render(request, 'maintenance/pm_plan_list.html', {'rows': rows, 'can_work': can_work(request.user)})


def _require_worker(user):
    if not can_work(user):
        raise PermissionDenied


@maintenance_staff_required
def pm_plan_form(request, pk=None):
    _require_worker(request.user)
    plan = get_object_or_404(PreventiveMaintenancePlan, pk=pk) if pk else None
    if request.method == 'POST':
        form = PreventiveMaintenancePlanForm(request.POST, instance=plan)
        if form.is_valid():
            form.save()
            messages.success(request, 'Preventive maintenance plan saved.')
            return redirect('maintenance:pm_plan_list')
    else:
        form = PreventiveMaintenancePlanForm(instance=plan)
    return render(request, 'maintenance/pm_plan_form.html', {'form': form, 'is_create': plan is None, 'plan': plan})


@maintenance_staff_required
@require_POST
def pm_plan_toggle(request, pk):
    _require_worker(request.user)
    plan = get_object_or_404(PreventiveMaintenancePlan, pk=pk)
    plan.is_active = not plan.is_active
    plan.save(update_fields=['is_active'])
    messages.success(request, f'Plan "{plan.title}" {"switched on" if plan.is_active else "switched off"}.')
    return redirect('maintenance:pm_plan_list')


@maintenance_staff_required
@require_POST
def pm_plan_service_now(request, pk):
    """Give the machine for service today, without waiting for the due date."""
    _require_worker(request.user)
    with transaction.atomic():
        plan = get_object_or_404(PreventiveMaintenancePlan.objects.select_for_update(), pk=pk, is_active=True)
        record = open_pm_record(plan)
        if record is None:
            now = timezone.now()
            record = create_pm_record(
                plan, request.user, timezone.localdate(), f'now:{now:%y%m%d%H%M%S%f}', 'given for service')
    messages.info(request, 'Press Start when the machine is handed over.')
    return redirect('maintenance:record_detail', pk=record.pk)


# --------------------------------------------------------------------------- reports

def _date_range(request, days):
    today = timezone.localdate()
    date_to = _parse_date(request.GET.get('date_to')) or today
    date_from = _parse_date(request.GET.get('date_from')) or (date_to - timedelta(days=days))
    return (date_to, date_from) if date_from > date_to else (date_from, date_to)


@maintenance_staff_required
def downtime_list(request):
    """Old address of the downtime page; it is now the Details view of Reports."""
    query = request.GET.copy()
    query['view'] = 'details'
    return redirect(f"{reverse('maintenance:reports')}?{query.urlencode()}")


@maintenance_staff_required
def reports(request):
    """Headline figures and machines (Summary), or where the stopped time went (Details)."""
    from core.models import Machine

    date_from, date_to = _date_range(request, 30)
    machine_id = request.GET.get('machine') or ''
    machine_id = machine_id if machine_id.isdigit() else ''
    context = build_report(date_from, date_to, machine_id or None)
    mttr = context['overall_mttr_minutes']
    context.update({
        'view': 'details' if request.GET.get('view') == 'details' else 'summary',
        'date_from': date_from.isoformat(), 'date_to': date_to.isoformat(),
        'machines': Machine.objects.filter(is_active=True).order_by('name'),
        'selected_machine': machine_id,
        'mttr_text': fmt_duration(mttr * 60) if mttr is not None else '',
        'labour_rate': getattr(settings, 'MAINTENANCE_LABOUR_HOURLY_RATE', 500),
        'analysis': build_downtime_analysis(date_from, date_to, machine_id or None),
    })
    if context['view'] == 'details':
        context['intervals'] = recent_intervals(date_from, date_to, machine_id or None)
    today = timezone.localdate()
    context['periods'] = [
        {'days': days, 'date_from': (today - timedelta(days=days)).isoformat(), 'date_to': today.isoformat(),
         'on': date_to == today and date_from == today - timedelta(days=days)}
        for days in (7, 30, 90)
    ]
    context.update(_report_bars(context, date_from, date_to, machine_id))
    return render(request, 'maintenance/reports.html', context)


def _bars(pairs):
    """(label, value) pairs as rows with a bar width relative to the largest."""
    pairs = sorted([pair for pair in pairs if pair[1]], key=lambda pair: -pair[1])
    largest = pairs[0][1] if pairs else 0
    return [{'label': label, 'value': value, 'width': round(value * 100 / largest)} for label, value in pairs]


def _report_bars(report, date_from, date_to, machine_id):
    finished = MaintenanceRecord.objects.filter(
        is_active=True, reported_date__gte=date_from, reported_date__lte=date_to,
        status__in=MaintenanceRecord.FINISHED_STATUSES)
    if machine_id:
        finished = finished.filter(machine_id=machine_id)
    kinds = dict(MaintenanceRecord.EXECUTION_TYPE_CHOICES)
    types = dict(MaintenanceRecord.MAINTENANCE_TYPE_CHOICES)
    done_by = list(finished.values_list('execution_type', flat=True))
    return {
        'machine_bars': _bars((row['machine'], row['downtime_hours']) for row in report['by_machine']),
        'why_bars': _bars((step['label'], step['hours']) for step in report['analysis']['steps']),
        'type_bars': _bars((types.get(key, 'Not classified'), count) for key, count in report['by_type'].items()),
        'who_bars': _bars((label, done_by.count(key)) for key, label in kinds.items()),
    }
