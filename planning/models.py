import math
import re
from decimal import Decimal, ROUND_HALF_UP

from django.conf import settings
from django.core.exceptions import ValidationError
from django.db import models


PLANNING_STATUS_CHOICES = [
    ('draft', 'Draft'),
    ('pending_qc', 'Pending QC'),
    ('qc_approved', 'QC Approved'),
    ('released', 'Released'),
    ('in_production', 'In Production'),
    ('completed', 'Completed'),
    ('cancelled', 'Cancelled'),
]

PLANNING_CANCEL_REASON_CHOICES = [
    ('customer_cancelled', 'Customer Cancelled the SKU'),
    ('po_amended', 'PO Amended / Quantity Removed'),
    ('duplicate_entry', 'Duplicate Planning Entry'),
    ('superseded', 'Superseded by Another Job'),
    ('other', 'Other'),
]

JOB_CANCEL_REQUEST_TYPE = 'cancel_job'

# Jobs at or before these statuses can be cancelled directly by a planner.
# Anything later requires PM approval via JobCardChangeRequest.
PLANNING_PRE_RELEASE_STATUSES = {'draft', 'pending_qc', 'qc_approved'}

PLANNING_STATUS_ALIASES = {
    'open': 'draft',
    'pending': 'draft',
    'reviewed': 'pending_qc',
    'approved': 'qc_approved',
    'closed': 'completed',
}

PLANNING_QC_GATE_STATUSES = {
    'pending_qc',
    'qc_approved',
    'released',
    'in_production',
    'completed',
}

PURCHASE_MATERIAL_ORIGIN_CHOICES = [
    ('', 'Select Origin'),
    ('local', 'Local'),
    ('import', 'Import'),
]

PLANNING_STAGE_CHOICES = [
    ('', 'Not Set'),
    ('jc_ready', 'JC Ready'),
    ('new_plate_making', 'New Plate Making'),
    ('repeat_plate_making', 'Repeat Plate Making'),
    ('plate_received', 'Plate Received'),
    ('planning_done', 'Planning Done'),
]

PLANNING_STAGE_DONE = 'planning_done'



class PlanningJob(models.Model):
    jc_number = models.CharField(max_length=50, unique=True)
    plan_month = models.CharField(max_length=20, blank=True)
    plan_date = models.DateField(null=True, blank=True)
    po_approval_date = models.DateField(null=True, blank=True)
    delivery_date = models.DateField(null=True, blank=True)

    po_number = models.CharField(max_length=120, blank=True, db_index=True)
    sku = models.CharField(max_length=255, blank=True, db_index=True)
    job_name = models.CharField(max_length=255, blank=True)
    repeat_flag = models.CharField(max_length=50, blank=True)

    material = models.CharField(max_length=120, blank=True)
    color_spec = models.CharField(max_length=60, blank=True)
    application = models.CharField(max_length=120, blank=True)

    size_w_mm = models.IntegerField(null=True, blank=True)
    size_h_mm = models.IntegerField(null=True, blank=True)
    size_w_inch = models.DecimalField(max_digits=10, decimal_places=2, null=True, blank=True)
    size_h_inch = models.DecimalField(max_digits=10, decimal_places=2, null=True, blank=True)

    order_qty = models.PositiveIntegerField(null=True, blank=True)
    print_pcs = models.PositiveIntegerField(null=True, blank=True)
    ups = models.IntegerField(null=True, blank=True)

    print_sheet_size = models.CharField(max_length=80, blank=True)
    print_sheets = models.PositiveIntegerField(null=True, blank=True)
    wastage_sheets = models.PositiveIntegerField(null=True, blank=True)
    actual_sheet_required = models.PositiveIntegerField(null=True, blank=True)

    purchase_sheet_size = models.CharField(max_length=80, blank=True)
    purchase_sheet_ups = models.IntegerField(null=True, blank=True)
    purchase_sheet_required = models.PositiveIntegerField(null=True, blank=True)

    parent_planning_job = models.ForeignKey(
        'self',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='child_forms',
        help_text=(
            "Set when this planning job is one form/ply of a multi-form book job "
            "(e.g. an NCR ply). Points to the group's root planning job."
        ),
    )
    form_label = models.CharField(
        max_length=50,
        blank=True,
        help_text="Name of this form/ply within its group, e.g. 'White', 'Pink', 'Cover'.",
    )
    reprint_of = models.ForeignKey(
        'self',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='reprints',
        help_text='Set when this job reprints the unfinished quantity of an earlier job (short-closed because of high wastage).',
    )
    reprint_reason = models.TextField(blank=True)
    UNIT_TYPE_CHOICES = [
        ('pcs', 'Pieces'),
        ('rim', 'Rims'),
        ('book', 'Books'),
        ('box', 'Boxes'),
    ]
    unit_type = models.CharField(max_length=10, choices=UNIT_TYPE_CHOICES, default='pcs')
    pcs_per_unit = models.PositiveIntegerField(
        default=1,
        help_text="Pieces per order unit — 500 for a rim, pages-per-book for a book SKU, etc; 1 for standard pcs jobs.",
    )

    pkt_value = models.DecimalField(max_digits=12, decimal_places=2, null=True, blank=True)
    remarks = models.TextField(blank=True)
    requirement = models.TextField(blank=True)

    front_colors = models.PositiveIntegerField(null=True, blank=True)
    back_colors = models.PositiveIntegerField(null=True, blank=True)
    total_colors = models.PositiveIntegerField(null=True, blank=True)
    total_mr_time_minutes = models.PositiveIntegerField(null=True, blank=True)

    front_pass = models.PositiveIntegerField(null=True, blank=True)
    back_pass = models.PositiveIntegerField(null=True, blank=True)
    JOB_PROCESS_TYPE_CHOICES = [
        ('print_and_pack', 'Print + Pack'),
        ('cut_and_pack', 'Cut & Pack (no printing)'),
    ]
    job_process_type = models.CharField(
        max_length=20,
        choices=JOB_PROCESS_TYPE_CHOICES,
        default='print_and_pack',
        db_index=True,
    )
    print_passes = models.PositiveSmallIntegerField(
        null=True,
        blank=True,
        help_text='Number of press passes (1, 2, 3, or 4). Total impressions = print sheets × passes.',
    )
    planned_total_impressions = models.PositiveIntegerField(null=True, blank=True)

    mi_quantity = models.PositiveIntegerField(null=True, blank=True)
    mi_balance = models.PositiveIntegerField(null=True, blank=True)

    remaining_sheet = models.PositiveIntegerField(null=True, blank=True)
    status = models.CharField(max_length=40, choices=PLANNING_STATUS_CHOICES, default='draft', blank=True, db_index=True)
    planning_stage = models.CharField(max_length=40, choices=PLANNING_STAGE_CHOICES, default='', blank=True)
    planning_stage_changed_at = models.DateTimeField(null=True, blank=True)
    planning_stage_changed_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='planning_jobs_stage_changed',
    )
    pr_reference = models.CharField(max_length=120, blank=True)
    change_request_pending = models.BooleanField(default=False)
    change_request_reason = models.TextField(blank=True)
    change_requested_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='planning_jobs_change_requested',
    )
    change_requested_at = models.DateTimeField(null=True, blank=True)

    master_sync_requested = models.BooleanField(default=False)
    master_sync_reason = models.TextField(blank=True)
    master_sync_requested_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='planning_jobs_master_sync_requested',
    )
    master_sync_requested_at = models.DateTimeField(null=True, blank=True)
    master_sync_applied_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='planning_jobs_master_sync_applied',
    )
    master_sync_applied_at = models.DateTimeField(null=True, blank=True)

    rejected_qty = models.PositiveIntegerField(null=True, blank=True)
    balance_qty = models.PositiveIntegerField(null=True, blank=True)
    destination = models.CharField(max_length=120, blank=True)

    unit_cost = models.DecimalField(max_digits=12, decimal_places=2, null=True, blank=True)
    stock_bag = models.DecimalField(max_digits=12, decimal_places=1, null=True, blank=True)

    machine_name = models.CharField(max_length=120, blank=True)
    purchase_material_origin = models.CharField(max_length=20, choices=PURCHASE_MATERIAL_ORIGIN_CHOICES, blank=True)
    stock_qty = models.DecimalField(max_digits=12, decimal_places=1, null=True, blank=True)
    daily_demand = models.DecimalField(max_digits=12, decimal_places=1, null=True, blank=True)

    department = models.CharField(max_length=120, blank=True)
    plate_set_no = models.CharField(max_length=120, blank=True)
    aging_days = models.PositiveIntegerField(null=True, blank=True)

    issued_to_production = models.BooleanField(default=False)
    PRIORITY_CHOICES = [
        (0, 'Low'),
        (1, 'Normal'),
        (2, 'Medium'),
        (3, 'High'),
        (4, 'Urgent'),
    ]
    priority = models.IntegerField(choices=PRIORITY_CHOICES, default=1, db_index=True)
    is_active = models.BooleanField(default=True, db_index=True)
    is_on_hold = models.BooleanField(default=False)
    hold_reason = models.TextField(blank=True)
    hold_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='planning_jobs_held',
    )
    hold_at = models.DateTimeField(null=True, blank=True)
    archived_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='planning_jobs_archived',
    )
    archived_at = models.DateTimeField(null=True, blank=True)
    archive_reason = models.TextField(blank=True)
    is_cancelled = models.BooleanField(default=False, db_index=True)
    cancel_reason_code = models.CharField(
        max_length=40,
        choices=PLANNING_CANCEL_REASON_CHOICES,
        blank=True,
    )
    cancel_reason = models.TextField(blank=True)
    cancelled_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='planning_jobs_cancelled',
    )
    cancelled_at = models.DateTimeField(null=True, blank=True)
    restored_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='planning_jobs_restored',
    )
    restored_at = models.DateTimeField(null=True, blank=True)
    restore_reason = models.TextField(blank=True)
    job_card_version = models.PositiveIntegerField(default=1)
    has_edits_since_creation = models.BooleanField(default=False)
    edited_fields_list = models.JSONField(default=list, blank=True)

    created_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='planning_jobs_created',
    )
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)
    last_edited_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='planning_jobs_edited',
    )
    last_edited_at = models.DateTimeField(null=True, blank=True)

    class Meta:
        ordering = ['-plan_date', '-id']

    def __str__(self):
        return f"{self.jc_number} | {self.sku}" if self.sku else self.jc_number

    @property
    def workflow_status(self):
        raw_status = (self.status or '').strip().lower()
        return PLANNING_STATUS_ALIASES.get(raw_status, raw_status or 'draft')

    @property
    def workflow_status_label(self):
        normalized_status = self.workflow_status
        status_labels = dict(PLANNING_STATUS_CHOICES)
        return status_labels.get(normalized_status, normalized_status.replace('_', ' ').title())

    @property
    def effective_status(self):
        if self.is_cancelled:
            return 'cancelled'
        status_rank = {
            'draft': 0,
            'pending_qc': 1,
            'qc_approved': 2,
            'released': 3,
            'in_production': 4,
            'completed': 5,
        }
        raw_status = (self.status or '').strip().lower()
        planning_status = PLANNING_STATUS_ALIASES.get(raw_status, raw_status or 'draft')
        if planning_status not in dict(PLANNING_STATUS_CHOICES):
            planning_status = 'draft'

        job_card_status = None
        card_status = None
        if hasattr(self, 'job_card') and self.job_card:
            try:
                card_status = (self.job_card.workflow_status or '').strip().lower()
            except Exception:
                card_status = None

            if card_status in {'planning_approved', 'pending_qc'}:
                job_card_status = 'pending_qc'
            elif card_status == 'qc_approved':
                job_card_status = 'qc_approved'
            elif card_status in {'pending_pm_approval', 'production_approved', 'released', 'in_production', 'completed', 'closed'}:
                job_card_status = 'released'
            elif card_status in status_rank:
                job_card_status = card_status

        if planning_status == 'draft':
            return 'draft'
        if card_status in {'qc_rejected', 'pm_rejected'}:
            return 'draft'
        if planning_status not in status_rank:
            return job_card_status or planning_status or 'draft'
        if not job_card_status:
            return planning_status

        return planning_status if status_rank[planning_status] >= status_rank[job_card_status] else job_card_status

    @property
    def can_cancel_directly(self):
        """Pre-release jobs are cancelled outright; later ones need PM approval."""
        return self.effective_status in PLANNING_PRE_RELEASE_STATUSES

    def cancellation_blockers(self):
        """Human-readable reasons this job may not be cancelled right now."""
        blockers = []
        if self.is_cancelled:
            blockers.append('This job is already cancelled.')
            return blockers

        from printing_plates.models import PlateRequest

        open_plates = self.plate_requests.filter(
            status__in=[
                PlateRequest.STATUS_DRAFT,
                PlateRequest.STATUS_SENT,
                PlateRequest.STATUS_RECEIVED,
            ]
        ).count()
        if open_plates:
            blockers.append(
                f'{open_plates} plate request(s) are still open. Cancel or close them first.'
            )

        job_card = getattr(self, 'job_card', None)
        if job_card:
            card_status = (job_card.workflow_status or '').strip().lower()
            if card_status in {'in_production', 'completed', 'closed'}:
                blockers.append(
                    f'Job Card {job_card.job_card_no} is already {card_status.replace("_", " ")}; '
                    'it cannot be cancelled.'
                )

        if self.print_runs.exists():
            blockers.append('Production has already been booked against this job.')

        return blockers

    @property
    def effective_status_label(self):
        eff_status = self.effective_status
        if eff_status == 'released' and hasattr(self, 'job_card') and self.job_card:
            try:
                card_status = (self.job_card.workflow_status or '').strip().lower()
            except Exception:
                card_status = ''
            if card_status == 'production_approved':
                return 'Production Approved'
            if card_status == 'pending_pm_approval':
                return 'Pending PM Approval'
            if card_status == 'qc_approved':
                return 'QC Approved'
            if card_status in {'released', 'in_production', 'completed', 'closed'}:
                return 'Released'
        status_labels = dict(PLANNING_STATUS_CHOICES)
        return status_labels.get(eff_status, eff_status.replace('_', ' ').title())

    @property
    def total_sheet_quantity(self):
        return self.calculated_sheets_required

    @property
    def po_received_date(self):
        if self.plan_date:
            return self.plan_date
        po_document = self.po_documents.order_by('created_at').first() if hasattr(self, 'po_documents') else None
        if po_document and po_document.created_at:
            return po_document.created_at.date()
        if self.created_at:
            return self.created_at.date()
        return self.plan_date

    @property
    def order_qty_pcs(self):
        """order_qty converted to pieces for press-sheet/ups planning only.
        order_qty itself stays in the SAME unit as the customer's WO/PO
        (pcs/rim/book/box) — see core.JobCard.order_qty_pcs, which this
        mirrors on the planning side."""
        if self.order_qty is None:
            return None
        return int(self.order_qty) * int(self.pcs_per_unit or 1)

    @property
    def net_print_qty(self):
        """Net production qty (in pcs) after stock absorption; negative values are clamped to zero."""
        order_qty_pcs = self.order_qty_pcs
        if order_qty_pcs is None:
            return None
        stock_consumption = int(self.stock_qty or 0)
        return max(order_qty_pcs - stock_consumption, 0)

    @property
    def ups_value(self):
        if self.ups is not None:
            return self.ups
        recipe = self.sku_recipe
        if recipe and recipe.ups is not None:
            return recipe.ups
        return None

    @property
    def calculated_sheets_required(self):
        """Auto-calculate total sheets required from net print qty, UPS and wastage."""
        net_qty = self.net_print_qty
        ups_value = self.ups_value
        if net_qty is not None and ups_value:
            return math.ceil(net_qty / ups_value) + (self.wastage_sheets or 0)
        if self.print_sheets is not None:
            return self.print_sheets + (self.wastage_sheets or 0)
        if self.actual_sheet_required is not None:
            return self.actual_sheet_required
        return None

    @property
    def calculated_purchase_sheet_required(self):
        sheets_required = self.calculated_sheets_required
        if sheets_required is None:
            return None
        purchase_sheet_ups_value = self.purchase_sheet_ups_display
        if not purchase_sheet_ups_value:
            return None
        return math.ceil(sheets_required / purchase_sheet_ups_value)

    @property
    def calculated_pkt_value(self):
        purchase_sheets = self.purchase_sheet_required_display
        if purchase_sheets is None:
            return None
        return (Decimal(purchase_sheets) / Decimal('100')).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)

    @property
    def sku_recipe(self):
        if hasattr(self, '_cached_sku_recipe'):
            return self._cached_sku_recipe
        if not (self.sku or '').strip():
            return None
        self._cached_sku_recipe = SkuRecipe.objects.filter(sku__iexact=self.sku).order_by('-updated_at').first()
        return self._cached_sku_recipe

    @property
    def active_merge_group(self):
        """Open merge group this job belongs to, if any."""
        item = (
            self.merge_items.filter(merge_group__status__in=MERGE_GROUP_OPEN_STATUSES)
            .select_related('merge_group')
            .first()
        )
        return item.merge_group if item else None

    @property
    def active_merge_item(self):
        return (
            self.merge_items.filter(merge_group__status__in=MERGE_GROUP_OPEN_STATUSES)
            .select_related('merge_group')
            .first()
        )

    @property
    def is_merge_lead(self):
        item = self.active_merge_item
        return bool(item and item.is_lead)

    @property
    def is_merge_member_follower(self):
        """In an open merge group but NOT the lead — plates/printing come from the lead."""
        item = self.active_merge_item
        return bool(item and not item.is_lead)

    @property
    def approved_sku_recipe(self):
        if not (self.sku or '').strip():
            return None
        return SkuRecipe.objects.filter(
            sku__iexact=self.sku,
            is_active=True,
            master_data_status='approved',
        ).first()

    def master_data_sync_blocked(self):
        return self.workflow_status == 'completed'

    @property
    def awc_no_display(self):
        """AWC lives on SKU master; fall back to plate requests for the same SKU/job."""
        from planning.services import normalize_awc_no

        recipe = self.sku_recipe
        if recipe:
            value = normalize_awc_no(recipe.awc_no)
            if value:
                return value

        from django.db.models import Q
        from printing_plates.models import PlateRequest

        plate_qs = PlateRequest.objects.exclude(awc_no='').order_by('-updated_at')
        filters = Q(planning_job_id=self.pk)
        if recipe is not None:
            filters |= Q(sku_recipe_id=recipe.pk)
        sku = (self.sku or '').strip()
        if sku:
            filters |= Q(job_card__SKU__iexact=sku) | Q(sku_recipe__sku__iexact=sku)
        plate = plate_qs.filter(filters).first()
        if plate:
            return normalize_awc_no(plate.awc_no)
        return ''

    @property
    def die_cutting_display(self):
        """Die cutting is Yes/No on master; fall back to plate request."""
        from planning.services import normalize_die_cutting

        recipe = self.sku_recipe
        if recipe:
            value = normalize_die_cutting(recipe.die_cutting)
            if value:
                return value

        from django.db.models import Q
        from printing_plates.models import PlateRequest

        plate_qs = PlateRequest.objects.exclude(die_cutting='').order_by('-updated_at')
        filters = Q(planning_job_id=self.pk)
        if recipe is not None:
            filters |= Q(sku_recipe_id=recipe.pk)
        sku = (self.sku or '').strip()
        if sku:
            filters |= Q(job_card__SKU__iexact=sku) | Q(sku_recipe__sku__iexact=sku)
        plate = plate_qs.filter(filters).first()
        if plate:
            return normalize_die_cutting(plate.die_cutting)
        return ''

    @property
    def material_display(self):
        recipe = self.sku_recipe
        if (self.material or '').strip():
            return self.material
        if recipe and (recipe.material or '').strip():
            return recipe.material
        return ''

    @property
    def color_spec_display(self):
        recipe = self.approved_sku_recipe or self.sku_recipe
        if (self.color_spec or '').strip():
            return self.color_spec
        if recipe and (recipe.color_spec or '').strip():
            return recipe.color_spec
        return ''

    @property
    def application_display(self):
        recipe = self.sku_recipe
        if (self.application or '').strip():
            return self.application
        if recipe and (recipe.application or '').strip():
            return recipe.application
        return ''

    @property
    def size_w_mm_display(self):
        recipe = self.sku_recipe
        if self.size_w_mm is not None:
            return self.size_w_mm
        if recipe and recipe.size_w_mm is not None:
            return recipe.size_w_mm
        return None

    @property
    def size_h_mm_display(self):
        recipe = self.sku_recipe
        if self.size_h_mm is not None:
            return self.size_h_mm
        if recipe and recipe.size_h_mm is not None:
            return recipe.size_h_mm
        return None

    @property
    def print_sheet_size_display(self):
        recipe = self.sku_recipe
        if (self.print_sheet_size or '').strip():
            return self.print_sheet_size
        if recipe and (recipe.print_sheet_size or '').strip():
            return recipe.print_sheet_size
        return ''

    @property
    def purchase_sheet_size_display(self):
        recipe = self.sku_recipe
        if (self.purchase_sheet_size or '').strip():
            return self.purchase_sheet_size
        if recipe and (recipe.purchase_sheet_size or '').strip():
            return recipe.purchase_sheet_size
        return ''

    @property
    def ups_display(self):
        recipe = self.sku_recipe
        if self.ups is not None:
            return self.ups
        if recipe and recipe.ups is not None:
            return recipe.ups
        return None

    @property
    def purchase_sheet_ups_display(self):
        recipe = self.sku_recipe
        if self.purchase_sheet_ups is not None:
            return self.purchase_sheet_ups
        if recipe and recipe.purchase_sheet_ups is not None:
            return recipe.purchase_sheet_ups
        return None

    @property
    def purchase_sheet_required_display(self):
        calculated = self.calculated_purchase_sheet_required
        if calculated is not None:
            return calculated
        return self.purchase_sheet_required

    @property
    def actual_sheet_required_display(self):
        calculated = self.calculated_sheets_required
        if calculated is not None:
            return calculated
        return self.actual_sheet_required

    @property
    def number_of_colors(self):
        from core.print_colors import print_color_total_units

        units = print_color_total_units(self.color_spec_display)
        if units:
            return units
        if self.total_colors is not None:
            return self.total_colors
        if self.front_colors is not None or self.back_colors is not None:
            return (self.front_colors or 0) + (self.back_colors or 0)
        return None

    @property
    def remarks_display(self):
        """JC Remarks column shows SKU master notes (sheet Remarks), not SKU remarks field."""
        recipe = self.approved_sku_recipe or self.sku_recipe
        recipe_notes = (recipe.notes or '').strip() if recipe else ''
        if recipe_notes and recipe_notes != '-':
            return recipe_notes
        remarks_text = (self.remarks or '').strip()
        if remarks_text and remarks_text != '-':
            return remarks_text
        return ''

    @property
    def effective_print_passes(self):
        """Passes owned by SKU master; job field is a synced snapshot for production."""
        if self.is_cut_and_pack():
            return None
        if self.print_passes:
            return int(self.print_passes)
        recipe = self.approved_sku_recipe or self.sku_recipe
        if recipe and recipe.print_passes:
            return int(recipe.print_passes)
        return None

    @property
    def calculated_planned_total_impressions(self):
        """Auto impressions = total print sheets × no. of passes."""
        sheets = self.calculated_sheets_required
        passes = self.effective_print_passes
        if sheets is None or not passes:
            return None
        return int(sheets) * int(passes)

    def sync_planned_total_impressions(self):
        calculated = self.calculated_planned_total_impressions
        if calculated is not None:
            self.planned_total_impressions = calculated
        return self.planned_total_impressions

    @property
    def has_completed_plate_request(self):
        return self.plate_requests.filter(status='available_for_production').exists()

    @property
    def latest_cancelled_plate_request(self):
        """Most recent plate request cancelled by graphics (plates not required)."""
        is_prefetched = (
            hasattr(self, '_prefetched_objects_cache')
            and 'plate_requests' in self._prefetched_objects_cache
        )
        for req in self.plate_requests.all():
            if getattr(req, 'is_cancelled', False):
                return req
        if is_prefetched:
            # plate_requests was prefetched with no filter, so .all() above already
            # checked every request for this job — no need to hit the DB again.
            return None
        # Fallback when not prefetched (single-job lookups elsewhere).
        return (
            self.plate_requests.filter(progress__istartswith='Cancelled')
            .order_by('-requested_at', '-created_at', '-id')
            .first()
        )

    @property
    def effective_machine_name(self):
        if str(self.machine_name or '').strip():
            return str(self.machine_name).strip()
        recipe = self.approved_sku_recipe or self.sku_recipe
        if recipe and str(recipe.machine_name or '').strip():
            return str(recipe.machine_name).strip()
        return ''

    @property
    def effective_plate_set_no(self):
        if str(self.plate_set_no or '').strip():
            return str(self.plate_set_no).strip()
        recipe = self.approved_sku_recipe or self.sku_recipe
        if recipe and str(recipe.plate_set_no or '').strip():
            return str(recipe.plate_set_no).strip()
        return ''

    @property
    def job_process_type_display(self):
        """Job process is owned by SKU master; planning does not override."""
        recipe = self.approved_sku_recipe or self.sku_recipe
        if recipe and (recipe.job_process_type or '').strip():
            return recipe.job_process_type.strip()
        return (self.job_process_type or 'print_and_pack').strip() or 'print_and_pack'

    @property
    def job_process_type_label(self):
        value = self.job_process_type_display
        return dict(self.JOB_PROCESS_TYPE_CHOICES).get(value, value)

    def is_cut_and_pack(self):
        return self.job_process_type_display == 'cut_and_pack'

    def sync_job_process_type_from_sku_master(self):
        """Copy job process from SKU master onto this job (no planning override)."""
        recipe = self.approved_sku_recipe or self.sku_recipe
        if not recipe and (self.sku or '').strip():
            from planning.services import get_best_sku_recipe_for_sku
            recipe = get_best_sku_recipe_for_sku(self.sku)
        process = ''
        if recipe and (recipe.job_process_type or '').strip():
            process = recipe.job_process_type.strip()
        if not process:
            return False
        if (self.job_process_type or 'print_and_pack') == process:
            return False
        self.job_process_type = process
        return True

    def sync_unit_type_from_sku_master(self):
        """Copy unit_type/pcs_per_unit from the SKU master onto this job.

        This is how the system knows a PO line quantity — always a plain
        number — should be read as rims (e.g. A4 paper) rather than pieces:
        the SKU itself is marked 'rim' once on its master record, the same
        way job_process_type marks a SKU as Cut & Pack. Every job raised for
        that SKU then inherits it automatically; frozen after QC approval so
        an in-flight job's units can't shift under it.
        """
        if self._print_passes_frozen():
            return False

        recipe = self.approved_sku_recipe or self.sku_recipe
        if not recipe and (self.sku or '').strip():
            from planning.services import get_best_sku_recipe_for_sku
            recipe = get_best_sku_recipe_for_sku(self.sku)
        if not recipe:
            return False

        recipe_unit_type = recipe.unit_type or 'pcs'
        changed = False
        if self.unit_type != recipe_unit_type:
            self.unit_type = recipe_unit_type
            changed = True

        # pcs_per_unit varies per form on a heterogeneous multi-form book
        # (e.g. a booklet's Cover vs Inner pages have different page counts)
        # — once this job carries its own form_label it's a member of a form
        # group and its pcs_per_unit is per-form data, not something to keep
        # re-syncing from the shared SKU master on every save. unit_type
        # still syncs (the whole group shares one unit), just not the count.
        if not self.form_label:
            recipe_pcs_per_unit = recipe.pcs_per_unit or 1
            if self.pcs_per_unit != recipe_pcs_per_unit:
                self.pcs_per_unit = recipe_pcs_per_unit
                changed = True

        return changed

    def _print_passes_frozen(self):
        return (self.workflow_status or '').strip().lower() in {
            'qc_approved',
            'released',
            'in_production',
            'completed',
            'closed',
        }

    def sync_print_passes_from_sku_master(self):
        """Copy print passes from SKU master onto open jobs; freeze after QC approval."""
        if self._print_passes_frozen():
            return False

        if self.is_cut_and_pack():
            if self.print_passes is not None:
                self.print_passes = None
                return True
            return False

        # print_passes varies per form on a heterogeneous multi-form book
        # (e.g. a booklet's Cover at 1 pass vs its Inner pages at 5) — once
        # this job carries its own form_label it's a member of a form group
        # and its print_passes is per-form data set at sibling-creation time,
        # not something to keep re-syncing from the shared SKU master on
        # every save. Mirrors the same guard in sync_unit_type_from_sku_master
        # for pcs_per_unit.
        if self.form_label:
            return False

        recipe = self.approved_sku_recipe or self.sku_recipe
        if not recipe and (self.sku or '').strip():
            from planning.services import get_best_sku_recipe_for_sku
            recipe = get_best_sku_recipe_for_sku(self.sku)
        master_passes = getattr(recipe, 'print_passes', None) if recipe else None
        if master_passes is None:
            return False
        master_passes = int(master_passes)
        if self.print_passes == master_passes:
            return False
        self.print_passes = master_passes
        return True

    def pre_submit_qc_validation_errors(self):
        errors = {}
        if self.is_cut_and_pack:
            if self.wastage_sheets is None:
                errors['wastage_sheets'] = 'Wastage is required before QC approval.'
            if not str(self.purchase_material_origin or '').strip():
                errors['purchase_material_origin'] = 'Purchase Material Origin is required before QC approval.'
            return errors
        if self.wastage_sheets is None:
            errors['wastage_sheets'] = 'Wastage is required before QC approval.'
        if not self.effective_machine_name:
            errors['machine_name'] = 'Machine Name is required before QC approval.'
        if not str(self.purchase_material_origin or '').strip():
            errors['purchase_material_origin'] = 'Purchase Material Origin is required before QC approval.'
        passes = self.effective_print_passes
        if not passes:
            errors['print_passes'] = 'No. of Passes is required on SKU master before QC approval.'
        elif self.calculated_sheets_required is None:
            errors['print_passes'] = 'Cannot calculate impressions until print sheets are available (order qty, UPS, wastage).'
        return errors

    def qc_validation_errors(self):
        if self.workflow_status not in PLANNING_QC_GATE_STATUSES:
            return {}
        return self.pre_submit_qc_validation_errors()

    def qc_missing_fields(self):
        errors = self.qc_validation_errors()
        return [field.replace('_', ' ').title() for field in errors.keys()]

    def clean(self):
        super().clean()

    def save(self, *args, **kwargs):
        from core.print_colors import apply_print_color_to_planning_job

        update_fields = kwargs.get('update_fields')
        if update_fields is not None:
            update_fields = set(update_fields)

        self.status = self.workflow_status
        if update_fields is not None:
            update_fields.add('status')

        if apply_print_color_to_planning_job(self):
            if update_fields is not None:
                update_fields.add('color_spec')
                update_fields.add('total_colors')

        job_process_type_changed = self.sync_job_process_type_from_sku_master()
        if job_process_type_changed:
            if update_fields is not None:
                update_fields.add('job_process_type')

        if self.sync_print_passes_from_sku_master():
            if update_fields is not None:
                update_fields.add('print_passes')

        if self.sync_unit_type_from_sku_master():
            if update_fields is not None:
                update_fields.update({'unit_type', 'pcs_per_unit'})

        calculated_total_sheet_quantity = self.calculated_sheets_required
        if calculated_total_sheet_quantity is not None:
            self.actual_sheet_required = calculated_total_sheet_quantity
            if update_fields is not None:
                update_fields.add('actual_sheet_required')

        calculated_purchase_sheet_required = self.calculated_purchase_sheet_required
        if calculated_purchase_sheet_required is not None:
            self.purchase_sheet_required = calculated_purchase_sheet_required
            if update_fields is not None:
                update_fields.add('purchase_sheet_required')

        calculated_pkt_value = self.calculated_pkt_value
        if calculated_pkt_value is not None:
            self.pkt_value = calculated_pkt_value
            if update_fields is not None:
                update_fields.add('pkt_value')

        delivered_qty_sum = self.dispatch_runs.aggregate(total= models.Sum('delivered_qty'))['total'] if self.pk else None
        if self.order_qty is not None:
            self.balance_qty = max((self.order_qty or 0) - int(delivered_qty_sum or 0), 0)
            if update_fields is not None:
                update_fields.add('balance_qty')

        calculated_number_of_colors = self.number_of_colors
        if calculated_number_of_colors is not None:
            self.total_colors = calculated_number_of_colors
            if update_fields is not None:
                update_fields.add('total_colors')

        passes = self.effective_print_passes
        if passes and self.calculated_sheets_required is not None:
            self.planned_total_impressions = int(self.calculated_sheets_required) * int(passes)
            if update_fields is not None:
                update_fields.add('planned_total_impressions')

        self.full_clean()
        if update_fields is not None:
            kwargs['update_fields'] = list(update_fields)
        result = super().save(*args, **kwargs)

        if job_process_type_changed:
            from core.jobcard_service import sync_job_card_process_type

            sync_job_card_process_type(self)

        from core.jobcard_service import sync_job_card_impression_ceiling

        sync_job_card_impression_ceiling(self)

        # Backfill: a job is very often created before its SKU master gets
        # Cover/Inner set up (or before default_form_labels is corrected), so
        # the auto-raise that normally fires at job-creation time (see
        # planning.services.create_planning_job_for_sku_recipe_draft) never
        # got a chance to run for it. Retrying on every save of a still-draft,
        # not-yet-split root job means simply opening/saving it again after
        # the SKU master is fixed is enough — no separate manual step needed.
        # Safe to call unconditionally: create_sibling_forms_from_sku_master
        # itself is idempotent (no-ops once child_forms already exist or
        # default_form_labels has fewer than 2 forms).
        if (
            self.status == 'draft'
            and not self.parent_planning_job_id
            and not getattr(self, '_auto_splitting_forms', False)
        ):
            # Reentrancy guard: create_sibling_forms_from_sku_master sets
            # form_label/pcs_per_unit/ups/print_passes on this SAME instance
            # and saves it (to persist them) BEFORE the sibling rows actually
            # exist — that nested save() would otherwise see child_forms
            # still empty and re-enter this block, creating every sibling
            # twice.
            from planning.services import create_sibling_forms_from_sku_master, get_best_sku_recipe_for_sku

            recipe = self.approved_sku_recipe or self.sku_recipe
            if not recipe and (self.sku or '').strip():
                recipe = get_best_sku_recipe_for_sku(self.sku)
            if recipe:
                self._auto_splitting_forms = True
                try:
                    create_sibling_forms_from_sku_master(self, recipe, actor=self.created_by)
                finally:
                    self._auto_splitting_forms = False

        return result


class PlanningPrintRun(models.Model):
    planning_job = models.ForeignKey(PlanningJob, on_delete=models.CASCADE, related_name='print_runs')
    run_index = models.PositiveSmallIntegerField()
    print_date = models.DateField(null=True, blank=True)
    print_qty = models.PositiveIntegerField(null=True, blank=True)
    wastage_qty = models.PositiveIntegerField(null=True, blank=True)

    class Meta:
        unique_together = ('planning_job', 'run_index')
        ordering = ['run_index']


class JobCardPrint(models.Model):
    """One printed (or downloaded) copy of a job card. Copy 1 is the original; every later copy is stamped DUPLICATE."""

    KIND_CHOICES = [('html', 'A4 print'), ('pdf', 'PDF download')]

    planning_job = models.ForeignKey(PlanningJob, on_delete=models.CASCADE, related_name='card_prints')
    copy_no = models.PositiveSmallIntegerField(default=1)
    kind = models.CharField(max_length=8, choices=KIND_CHOICES, default='html')
    printed_by = models.ForeignKey(
        settings.AUTH_USER_MODEL, on_delete=models.SET_NULL, null=True, blank=True, related_name='job_card_prints',
    )
    printed_at = models.DateTimeField(auto_now_add=True)
    reason = models.CharField(max_length=200, blank=True, help_text='Why another copy was printed (required from copy 2).')

    class Meta:
        ordering = ['printed_at', 'id']
        indexes = [models.Index(fields=['planning_job', 'printed_at'])]

    def __str__(self):
        return f'{self.planning_job.jc_number} copy {self.copy_no}'


class PlanningDispatchRun(models.Model):
    planning_job = models.ForeignKey(PlanningJob, on_delete=models.CASCADE, related_name='dispatch_runs')
    dispatch_index = models.PositiveSmallIntegerField()
    delivery_date = models.DateField(null=True, blank=True)
    dc_no = models.CharField(max_length=80, blank=True)
    delivered_qty = models.PositiveIntegerField(null=True, blank=True)

    class Meta:
        unique_together = ('planning_job', 'dispatch_index')
        ordering = ['dispatch_index']


class PoDocument(models.Model):
    STATUS_CHOICES = [
        ('pending', 'Pending'),
        ('processed', 'Processed'),
        ('failed', 'Failed'),
    ]

    planning_job = models.ForeignKey(
        PlanningJob,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='po_documents',
    )
    po_file = models.FileField(
        upload_to='planning/po_docs/', blank=True,
        help_text='The uploaded PDF. Not stored unless PO_KEEP_PDF_FILES is on: the data is extracted once and kept in extracted_payload.',
    )
    extracted_payload = models.JSONField(null=True, blank=True)
    extraction_status = models.CharField(max_length=20, choices=STATUS_CHOICES, default='pending')
    uploaded_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='uploaded_po_documents',
    )
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-created_at']


class SkuRecipe(models.Model):
    lamination_front_and_back = models.BooleanField(default=False, help_text='Lamination is applied on both front and back')
    MASTER_DATA_STATUS_CHOICES = [
        ('draft', 'Draft'),
        ('pending_review', 'Pending Review'),
        ('reviewed', 'Pending Approval (Manager)'),
        ('approved', 'Approved'),
    ]

    sku = models.CharField(max_length=255, unique=True)
    legacy_produced = models.BooleanField(
        default=False,
        help_text='True when SKU master came from Google Sheet / bulk upload and was produced before ERP go-live.',
    )
    job_name = models.CharField(max_length=255, blank=True)

    material = models.CharField(max_length=120, blank=True)
    color_spec = models.CharField(max_length=60, blank=True)
    application = models.CharField(max_length=120, blank=True)
    product_type = models.CharField(max_length=100, blank=True)
    machine_name = models.CharField(max_length=120, blank=True)
    machine_name_locked = models.BooleanField(
        default=False,
        help_text='When set, actual production machine tracking will not auto-update machine_name for this SKU.',
    )
    JOB_PROCESS_TYPE_CHOICES = [
        ('print_and_pack', 'Print + Pack'),
        ('cut_and_pack', 'Cut & Pack (no printing)'),
    ]
    job_process_type = models.CharField(
        max_length=20,
        choices=JOB_PROCESS_TYPE_CHOICES,
        default='print_and_pack',
        help_text='Default process for jobs using this SKU. Cut & Pack skips printing/plates.',
    )
    print_passes = models.PositiveSmallIntegerField(
        null=True,
        blank=True,
        help_text='Number of press passes (1, 2, 3, or 4) for Print + Pack SKUs.',
    )
    plate_set_no = models.CharField(max_length=120, blank=True)

    UNIT_TYPE_CHOICES = [
        ('pcs', 'Pieces'),
        ('rim', 'Rims'),
        ('book', 'Books'),
        ('box', 'Boxes'),
    ]
    unit_type = models.CharField(
        max_length=10,
        choices=UNIT_TYPE_CHOICES,
        default='pcs',
        help_text=(
            "Order-qty unit for jobs using this SKU, matching the unit the "
            "customer's WO/PO actually orders in for this SKU (their PO's own "
            "unit label can't be trusted — it's often just 'PIECE' regardless "
            "of whether the real unit is a sheet, a rim, or a book). Declared "
            "once here; every job for this SKU then inherits it."
        ),
    )
    pcs_per_unit = models.PositiveIntegerField(
        default=1,
        help_text="Pieces per order unit when unit_type='rim' (500 for 1 rim = 500 pcs). Ignored for 'pcs'.",
    )
    default_form_labels = models.CharField(
        max_length=500,
        blank=True,
        help_text=(
            "Comma-separated form names for a multi-form book SKU. Leave blank "
            "for a normal single-form job; creating a job for this SKU then "
            "also creates one sibling job card per extra label. Each form is "
            "'Label', 'Label:pages', 'Label:pages:ups', "
            "'Label:pages:ups:passes', or 'Label:pages:ups:passes:material' — "
            "every part after Label is optional and left blank inherits from "
            "Pieces per Order Unit / UPS / No. of Passes / Material Type "
            "above. 'White,Pink,Yellow' is a uniform book (e.g. an NCR "
            "triplicate — every ply shares the same page count/ups/passes); "
            "'White::::NCR White,Pink::::NCR Pink,Yellow::::NCR Yellow' gives "
            "each ply its own paper. 'Cover:2:1:1,Inner:10:2:5' is a "
            "heterogeneous book (e.g. a booklet's cover — 2 pages, 1-up, 1 "
            "pass — vs its inner pages — 10 pages, 2-up, 5 passes) where each "
            "form differs."
        ),
    )

    size_w_mm = models.IntegerField(null=True, blank=True)
    size_h_mm = models.IntegerField(null=True, blank=True)
    ups = models.IntegerField(null=True, blank=True)

    print_sheet_size = models.CharField(max_length=80, blank=True)
    purchase_sheet_size = models.CharField(max_length=80, blank=True)
    purchase_sheet_ups = models.IntegerField(null=True, blank=True)

    default_unit_cost = models.DecimalField(max_digits=12, decimal_places=2, null=True, blank=True)
    daily_demand = models.DecimalField(max_digits=12, decimal_places=1, null=True, blank=True)
    awc_no = models.CharField(max_length=120, blank=True)
    die_cutting = models.CharField(max_length=120, blank=True)
    notes = models.TextField(blank=True)
    remarks = models.TextField(blank=True)
    is_active = models.BooleanField(default=True)
    archive_reason = models.TextField(blank=True)
    archived_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='sku_recipes_archived',
    )
    archived_at = models.DateTimeField(null=True, blank=True)
    master_data_status = models.CharField(
        max_length=20,
        choices=MASTER_DATA_STATUS_CHOICES,
        default='draft',
    )
    reviewed_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='sku_recipes_reviewed',
    )
    reviewed_at = models.DateTimeField(null=True, blank=True)
    approved_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='sku_recipes_approved',
    )
    approved_at = models.DateTimeField(null=True, blank=True)

    rejection_comment = models.TextField(blank=True)
    last_rejected_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='sku_recipes_rejected',
    )
    last_rejected_at = models.DateTimeField(null=True, blank=True)

    created_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='sku_recipes_created',
    )
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['sku']

    def __str__(self):
        return self.sku

    def sync_unit_defaults_from_product_type(self):
        """Fill unit_type/pcs_per_unit from the chosen Product Type's own
        defaults (e.g. 'A4 Rim' -> rim/500) the first time this SKU picks
        that category — so a planner doesn't have to separately declare
        'this SKU is a rim job' on top of the Product Type they already pick
        from the master-data dropdown. Never overwrites a value the SKU
        master has already been customised away from the pcs/1 default, so
        a deliberate per-SKU override (e.g. a page count Product Type can't
        know) always wins.
        """
        product_type_name = (self.product_type or '').strip()
        if not product_type_name:
            return False
        if self.unit_type != 'pcs' or self.pcs_per_unit != 1:
            return False

        from core.models import ProductType
        product_type = ProductType.objects.filter(name__iexact=product_type_name).first()
        if not product_type or product_type.default_unit_type == 'pcs':
            return False

        self.unit_type = product_type.default_unit_type
        if product_type.default_pcs_per_unit:
            self.pcs_per_unit = product_type.default_pcs_per_unit
        return True

    def save(self, *args, **kwargs):
        self.sync_unit_defaults_from_product_type()
        super().save(*args, **kwargs)

    def get_next_notification_roles(self):
        status = (self.master_data_status or '').strip().lower()
        if status == 'draft':
            return ['qc']
        elif status == 'pending_review':
            return ['qc']
        elif status == 'reviewed':
            return ['admin', 'manager']
        return []


class JobCardChangeRequest(models.Model):
    STATUS_CHOICES = [
        ('pending', 'Pending PM Approval'),
        ('approved', 'Approved'),
        ('rejected', 'Rejected'),
    ]

    planning_job = models.ForeignKey(
        PlanningJob,
        on_delete=models.CASCADE,
        related_name='change_requests'
    )
    
    request_type = models.CharField(max_length=50, default='reopen_to_draft')
    
    current_wastage_sheets = models.PositiveIntegerField(null=True, blank=True)
    proposed_wastage_sheets = models.PositiveIntegerField(null=True, blank=True)
    
    current_machine_name = models.CharField(max_length=120, blank=True, null=True)
    proposed_machine_name = models.CharField(max_length=120, blank=True, null=True)
    
    reason = models.TextField()
    status = models.CharField(max_length=20, choices=STATUS_CHOICES, default='pending')
    
    requested_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        related_name='requested_job_changes'
    )
    requested_at = models.DateTimeField(auto_now_add=True)
    
    approved_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='reviewed_job_changes'
    )
    approved_at = models.DateTimeField(null=True, blank=True)
    rejection_reason = models.TextField(blank=True, null=True)

    class Meta:
        ordering = ['-requested_at']

    def __str__(self):
        return f"Reopen Request for {self.planning_job.jc_number} ({self.status})"

    @property
    def is_cancellation(self):
        return self.request_type == JOB_CANCEL_REQUEST_TYPE

    def _split_cancel_reason(self):
        """Cancellation reasons are stored as '[reason_code] free text'."""
        match = re.match(r'^\[([a-z_]+)\]\s*(.*)$', (self.reason or '').strip(), re.DOTALL)
        if not match:
            return '', (self.reason or '').strip()
        return match.group(1), match.group(2).strip()

    @property
    def cancel_reason_code(self):
        return self._split_cancel_reason()[0]

    @property
    def cancel_reason_text(self):
        return self._split_cancel_reason()[1]

    @property
    def cancel_reason_label(self):
        return dict(PLANNING_CANCEL_REASON_CHOICES).get(self.cancel_reason_code, '')




MERGE_GROUP_STATUS_CHOICES = [
    ('accepted', 'Accepted'),
    ('layout_approved', 'Layout Approved for Production'),
    ('artwork_requested', 'Artwork Requested'),
    ('artwork_ready', 'Artwork Ready'),
    ('layout_done', 'Layout Done'),
    ('cancelled', 'Cancelled'),
]

MERGE_GROUP_OPEN_STATUSES = {
    'accepted', 'layout_approved', 'artwork_requested', 'artwork_ready', 'layout_done',
}


class MergeGroup(models.Model):
    """A set of planning jobs approved to print together on one combined sheet."""

    code = models.CharField(max_length=30, unique=True)
    artwork_code = models.CharField(
        max_length=40,
        blank=True,
        help_text='Combined artwork code for the merged layout, e.g. AWC-MG-2026-0001.',
    )
    status = models.CharField(max_length=30, choices=MERGE_GROUP_STATUS_CHOICES, default='accepted', db_index=True)

    print_sheet_size = models.CharField(max_length=80, blank=True)
    material = models.CharField(max_length=120, blank=True)
    total_sheet_ups = models.PositiveIntegerField(null=True, blank=True)
    run_sheets = models.PositiveIntegerField(null=True, blank=True)
    total_colors = models.PositiveIntegerField(null=True, blank=True)

    # Combined run inputs captured once at layout approval and reflected onto every
    # member job: one material origin for the shared sheet, and the run's total
    # wastage which is divided across members by their ups share.
    combined_wastage_sheets = models.PositiveIntegerField(null=True, blank=True)
    purchase_material_origin = models.CharField(
        max_length=20, choices=PURCHASE_MATERIAL_ORIGIN_CHOICES, blank=True,
    )

    lead_job = models.ForeignKey(
        PlanningJob,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='led_merge_groups',
        help_text='The job that carries the shared plate request and printing run for the whole group.',
    )

    plates_saved = models.IntegerField(default=0)
    makereadies_saved = models.IntegerField(default=0)
    setup_sheets_saved = models.IntegerField(default=0)
    mr_minutes_saved = models.IntegerField(default=0)
    impressions_saved = models.IntegerField(default=0)

    notes = models.TextField(blank=True)
    designer_notes = models.TextField(blank=True)
    designer_requested_at = models.DateTimeField(null=True, blank=True)

    layout_approved_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='merge_groups_layout_approved',
    )
    layout_approved_at = models.DateTimeField(null=True, blank=True)

    created_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='merge_groups_created',
    )
    created_at = models.DateTimeField(auto_now_add=True)
    accepted_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='merge_groups_accepted',
    )
    accepted_at = models.DateTimeField(null=True, blank=True)
    cancelled_at = models.DateTimeField(null=True, blank=True)

    class Meta:
        ordering = ['-created_at']

    def __str__(self):
        return self.code

    @property
    def is_open(self):
        return self.status in MERGE_GROUP_OPEN_STATUSES

    @property
    def is_layout_approved(self):
        """The combined layout has passed the group production gate."""
        return self.status in {'layout_approved', 'artwork_requested', 'artwork_ready', 'layout_done'}

    def combined_impressions(self):
        """Impressions for the whole combined run = (run sheets + combined wastage) × print passes."""
        passes = 1
        if self.lead_job and self.lead_job.print_passes:
            passes = self.lead_job.print_passes
        return self.total_run_sheets * passes

    @property
    def total_run_sheets(self):
        """Sheets to actually purchase/feed for this run: required run sheets
        plus the combined wastage allowance — what the Combined Layout Sheet's
        'Run' figure alone doesn't capture."""
        return (self.run_sheets or 0) + (self.combined_wastage_sheets or 0)

    @classmethod
    def next_code(cls):
        from django.utils import timezone

        year = timezone.now().year
        prefix = f'MG-{year}-'
        last = cls.objects.filter(code__startswith=prefix).order_by('-code').first()
        sequence = int(last.code.rsplit('-', 1)[1]) + 1 if last else 1
        return f'{prefix}{sequence:04d}'

    @staticmethod
    def artwork_code_for(code):
        """Combined artwork code derived from the group code."""
        return f'AWC-{code}'

    @property
    def member_jobs(self):
        return [item.planning_job for item in self.items.all()]

    def propagate_planning_stage(self, stage):
        """Set the same planning stage on every member job (e.g. plate_received)."""
        for item in self.items.select_related('planning_job'):
            job = item.planning_job
            if job.planning_stage != stage:
                job.planning_stage = stage
                job.save(update_fields=['planning_stage', 'updated_at'])


class MergeGroupItem(models.Model):
    merge_group = models.ForeignKey(MergeGroup, on_delete=models.CASCADE, related_name='items')
    planning_job = models.ForeignKey(PlanningJob, on_delete=models.CASCADE, related_name='merge_items')
    allocated_ups = models.PositiveIntegerField()
    is_lead = models.BooleanField(default=False)
    source_awc_no = models.CharField(
        max_length=120,
        blank=True,
        help_text="The SKU's own artwork code at the time of merging, so the designer can find the source file.",
    )
    planned_produced_qty = models.PositiveIntegerField(null=True, blank=True)
    net_qty = models.PositiveIntegerField(null=True, blank=True)
    overage_pct = models.DecimalField(max_digits=6, decimal_places=2, null=True, blank=True)

    class Meta:
        unique_together = ('merge_group', 'planning_job')
        ordering = ['-allocated_ups', 'id']

    def __str__(self):
        return f'{self.merge_group.code} / {self.planning_job.jc_number}'
