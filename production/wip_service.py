from django.utils import timezone
from core.models import JobCard, ProductionWipStatus, JobCardWipStatus, ChangeLog, Production, Dispatch
from django.db.models import Sum

def get_or_create_wip_status(name, user=None):
    """Safely get or create a WIP status by name."""
    status, created = ProductionWipStatus.objects.get_or_create(
        name=name,
        defaults={'created_by': user}
    )
    return status

def get_system_calculated_status_name(job_card):
    """
    Calculates the system WIP status strictly from logged data (production/dispatch entries).
    """
    # 0. A completed or closed job is Completed, whatever its dispatch % (a short-closed job never reaches 100%).
    if job_card.workflow_status in ('completed', 'closed'):
        return 'Completed'

    # 1. Dispatch check
    dispatches = Dispatch.objects.filter(job_card=job_card, is_active=True)
    total_dispatched = dispatches.aggregate(total=Sum('dispatch_qty'))['total'] or 0
    if total_dispatched >= job_card.order_qty and job_card.order_qty > 0:
        return 'Completed'
    if total_dispatched > 0:
        return 'Partial Dispatch'

    # 2. Packing check — packed pcs plus any carried-forward stock the job is
    # declared to have (JobCard.stock_covered_qty) counts the same way
    # job_card_completion_blockers treats it: a job fulfilled entirely from
    # stock never gets a packing entry (or a printing entry — see step 4
    # below) of its own, so it must not fall through to "Printing"/"Cutting"
    # just because no production has been logged.
    packing_records = Production.objects.filter(job_card=job_card, is_active=True, entry_type='packing')
    if job_card.order_qty > 0 and job_card.stock_covered_qty >= job_card.order_qty:
        return 'Ready for Dispatch'
    if packing_records.exists():
        return 'Sorting / Packing'

    # 3. Cut & Pack jobs skip printing entirely — cutting is their first stage.
    if not job_card.is_print_job:
        if job_card.workflow_status in ('released', 'in_production'):
            return 'Cutting'
        return 'Not Set'

    # 4. Printing check — a Production row logged on the final pass only means
    # that pass has STARTED producing good sheets, not that the run is done:
    # an operator can log the final pass in several partial entries before
    # the order quantity is actually met. "Printing Completed" requires the
    # produced pcs to actually reach order_qty_pcs — NOT the bare order_qty —
    # since total_printed_pcs counts physical sheets x ups (pages), while
    # order_qty is stated in the PO's own unit (e.g. books). For a plain SKU
    # (pcs_per_unit=1) the two are identical, so this only changes behavior
    # for multi-page-per-unit SKUs (book covers/inner pages): a 1020-book
    # Inner form needing 10 pages/book must print 10200 pages, not 1020, to
    # actually be done — order_qty alone under-counted it by 10x.
    printing_records = Production.objects.filter(job_card=job_card, is_active=True, entry_type='printing')

    # "Printing Completed" follows the one shared definition (production.printing_completion): order
    # quantity reached, every planned sheet used (good + waste), completed within tolerance, or a
    # Production Manager approval. The bare "printed pcs >= order qty" rule left jobs whose waste used
    # up the last sheets stuck at Partial Printing.
    from production.printing_completion import printing_completion_status

    completion = printing_completion_status(job_card)
    if completion['final_pass_started']:
        return 'Printing Completed' if completion['complete'] else 'Partial Printing'

    if printing_records.exists() or job_card.workflow_status == 'released':
        return 'Printing'

    return 'Not Set'

def update_wip_status_for_job(job_card, target_status_name, user=None, is_manual=False, force=False):
    """
    Updates the WIP status of a Job Card.
    If is_manual is False (auto-transition) and the job already has a manual override,
    the update is skipped unless force=True.
    """
    wip_status = get_or_create_wip_status(target_status_name, user=user)
    
    # Check existing status
    existing = JobCardWipStatus.objects.filter(job_card=job_card).first()
    
    if existing:
        # If it was manually set, skip auto updates unless forced
        if existing.is_manual and not is_manual and not force:
            return False
            
        old_status_name = existing.status.name
        if old_status_name == target_status_name:
            # Already set to this status
            if existing.is_manual != is_manual:
                existing.is_manual = is_manual
                existing.updated_by = user
                existing.save(update_fields=['is_manual', 'updated_by'])
            return False
            
        existing.status = wip_status
        existing.is_manual = is_manual
        existing.updated_by = user
        existing.save()
    else:
        old_status_name = 'Not Set'
        existing = JobCardWipStatus.objects.create(
            job_card=job_card,
            status=wip_status,
            is_manual=is_manual,
            updated_by=user
        )
        
    # Log the transition in ChangeLog
    ChangeLog.objects.create(
        entity_type='job_card',
        record_id=job_card.pk,
        record_label=str(job_card),
        action='update',
        changed_by=user,
        change_reason=f"WIP Status updated to '{target_status_name}' ({'Manual Override' if is_manual else 'Auto-transition'})",
        field_changes={
            'wip_status': {
                'label': 'WIP Status',
                'from': old_status_name,
                'to': target_status_name
            }
        }
    )
    return True

def evaluate_and_update_job_wip_status(job_card, user=None, force=False):
    """
    Evaluates the current operational state of a Job Card and updates its WIP status
    in the database if not manually overridden by a supervisor.
    """
    target_status = get_system_calculated_status_name(job_card)
    if target_status == 'Not Set':
        return False
    return update_wip_status_for_job(job_card, target_status, user=user, is_manual=False, force=force)
