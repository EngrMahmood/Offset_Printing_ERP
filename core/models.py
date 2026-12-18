import math
import re

from django.db import models, transaction, IntegrityError
from django.core.exceptions import ValidationError
from django.db.models import Sum
from django.contrib.auth import get_user_model

from core.merge_sheets import standalone_sheets_expr

from production.services import OEECalculator


# =========================
# MASTER TABLES
# =========================

class Machine(models.Model):
    MACHINE_TYPE_CHOICES = [
        ('offset_printing', 'Offset Printing'),
        ('digital_printing', 'Digital Printing'),
        ('flexo_printing', 'Flexo Printing'),
        ('cutting', 'Cutting'),
        ('other', 'Other'),
    ]

    name = models.CharField(max_length=100, unique=True)
    machine_type = models.CharField(
        max_length=30,
        choices=MACHINE_TYPE_CHOICES,
        default='other',
        blank=True,
        help_text="What kind of machine this is. Colour/size fields below only apply to "
                  "Offset Printing machines - fill them in only where they're relevant.",
    )
    standard_impressions_per_hour = models.FloatField(default=4000, help_text="Standard printing speed in impressions per hour")
    standard_setup_minutes_per_color = models.FloatField(
        default=15,
        help_text="Default setup/make-ready minutes per color for planning"
    )
    plate_life_impressions = models.PositiveIntegerField(
        default=25000,
        help_text="Impressions one plate set can run before a replacement set is needed",
    )

    default_colors = models.PositiveSmallIntegerField(
        null=True, blank=True,
        help_text="Nominal colour capacity of the machine (e.g. 1 or 2). Offset printing machines only.",
    )
    operational_colors = models.PositiveSmallIntegerField(
        null=True, blank=True,
        help_text="Currently working colour units. 0 = under maintenance; "
                   "lower than default_colors = temporarily degraded. Offset printing machines only.",
    )
    min_print_length_mm = models.DecimalField(max_digits=8, decimal_places=2, null=True, blank=True)
    min_print_width_mm = models.DecimalField(max_digits=8, decimal_places=2, null=True, blank=True)
    max_print_length_mm = models.DecimalField(max_digits=8, decimal_places=2, null=True, blank=True)
    max_print_width_mm = models.DecimalField(max_digits=8, decimal_places=2, null=True, blank=True)
    machine_group_code = models.CharField(
        max_length=20,
        blank=True,
        help_text="Stable code used to group machines by colour class, e.g. GTO1, GTO2, SM74",
    )

    is_active = models.BooleanField(default=True)

    def __str__(self):
        return self.name

    @property
    def is_under_maintenance(self):
        return self.operational_colors == 0

    @property
    def effective_colors(self):
        if self.operational_colors:
            return self.operational_colors
        return self.default_colors or 1


class Department(models.Model):
    name = models.CharField(max_length=100, unique=True)

    def __str__(self):
        return self.name


class DeliveryLocation(models.Model):
    name = models.CharField(max_length=120, unique=True)

    class Meta:
        ordering = ['name']
        verbose_name = 'Delivery Location'
        verbose_name_plural = 'Delivery Locations'

    def __str__(self):
        return self.name


class ProductType(models.Model):
    name = models.CharField(max_length=100, unique=True)

    UNIT_TYPE_CHOICES = [
        ('pcs', 'Pieces'),
        ('rim', 'Rims'),
        ('book', 'Books'),
        ('box', 'Boxes'),
    ]
    default_unit_type = models.CharField(
        max_length=10,
        choices=UNIT_TYPE_CHOICES,
        default='pcs',
        help_text=(
            "Order-qty unit every SKU of this product type uses, regardless of what "
            "the WO/PO's own unit column happens to say (that text is unreliable — "
            "'PIECE' is used for plain pcs, rims, and books alike). E.g. 'A4 Rim' "
            "product type -> rim, so any SKU classified under it is a rim job "
            "without a planner having to set that per SKU."
        ),
    )
    default_pcs_per_unit = models.PositiveIntegerField(
        null=True,
        blank=True,
        help_text=(
            "Pieces per order unit for this product type, when it's fixed across "
            "the category (e.g. 500 for 'A4 Rim' — every rim is 500 sheets). Leave "
            "blank when it varies per SKU (e.g. 'Report Books' — page count differs "
            "per document) so each SKU's master record sets its own."
        ),
    )

    class Meta:
        ordering = ['name']
        verbose_name = 'Product Type'
        verbose_name_plural = 'Product Types'

    def __str__(self):
        return self.name


class ApplicationType(models.Model):
    """Master list for SkuRecipe/PlanningJob 'application' values
    (UV, Lamination Gloss, Lamination Matt, NO, ...), editable by
    planners/admins instead of being hard-coded in planning/forms.py."""
    name = models.CharField(max_length=100, unique=True)

    class Meta:
        ordering = ['name']
        verbose_name = 'Application Type'
        verbose_name_plural = 'Application Types'

    def __str__(self):
        return self.name


class PrintColor(models.Model):
    """Production print-colour patterns (1, 2, 4, 1+1, 2+1, …). Admin-managed master."""

    name = models.CharField(
        max_length=20,
        unique=True,
        help_text='Production colour pattern, e.g. 1, 2, 4, 1+1, 2+1',
    )
    is_active = models.BooleanField(default=True)
    sort_order = models.PositiveSmallIntegerField(default=0)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['sort_order', 'name']
        verbose_name = 'Print Color'
        verbose_name_plural = 'Print Colors'

    def __str__(self):
        return self.name

    @property
    def total_units(self):
        """Numeric colour units for setup/pass logic (1+1 → 2, 4 → 4)."""
        import re
        raw = (self.name or '').strip()
        match = re.fullmatch(r'(\d+)\s*\+\s*(\d+)', raw)
        if match:
            return int(match.group(1)) + int(match.group(2))
        match = re.fullmatch(r'(\d+)', raw)
        if match:
            return int(match.group(1))
        return 0


class PrintPassOption(models.Model):
    """Master list for SkuRecipe/PlanningJob 'print_passes' values (1, 2, 3, 4, ...),
    editable by admins from Master Data instead of being hard-coded in planning/forms.py."""

    name = models.CharField(
        max_length=10,
        unique=True,
        help_text='Number of press passes, e.g. 1, 2, 3, 4',
    )
    is_active = models.BooleanField(default=True)
    sort_order = models.PositiveSmallIntegerField(default=0)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['sort_order', 'name']
        verbose_name = 'Print Pass Option'
        verbose_name_plural = 'Print Pass Options'

    def __str__(self):
        return self.name


class Material(models.Model):
    name = models.CharField(max_length=100, unique=True)

    def __str__(self):
        return self.name


class Operator(models.Model):
    name = models.CharField(max_length=100)
    employee_code = models.CharField(max_length=50, null=True, blank=True)
    is_active = models.BooleanField(default=True)

    def __str__(self):
        return self.name


class Supervisor(models.Model):
    name = models.CharField(max_length=100)
    employee_code = models.CharField(max_length=50, null=True, blank=True)
    is_active = models.BooleanField(default=True)

    def __str__(self):
        return self.name


class Sorter(models.Model):
    name = models.CharField(max_length=100)
    employee_code = models.CharField(max_length=50, null=True, blank=True)
    is_active = models.BooleanField(default=True)

    def __str__(self):
        if self.employee_code:
            return f'{self.name} ({self.employee_code})'
        return self.name


class Vendor(models.Model):
    name = models.CharField(max_length=120, unique=True)
    is_active = models.BooleanField(default=True)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['name']
        verbose_name = 'Vendor'
        verbose_name_plural = 'Vendors'

    def __str__(self):
        return self.name


class SequenceCounter(models.Model):
    """Generic counters for business document serials (e.g., JC numbers)."""

    key = models.CharField(max_length=50, unique=True)
    last_value = models.PositiveIntegerField(default=0)
    updated_at = models.DateTimeField(auto_now=True)

    def __str__(self):
        return f"{self.key}: {self.last_value}"


JOB_CARD_STATUS_CHOICES = [
    ('draft', 'Draft'),
    ('pending_data', 'Pending Data'),
    ('planning_approved', 'Planning Approved'),
    ('pending_qc', 'Pending QC'),
    ('qc_approved', 'QC Approved'),
    ('qc_rejected', 'QC Rejected'),
    ('pending_pm_approval', 'Pending Production Manager Approval'),
    ('production_approved', 'Production Approved'),
    ('pm_rejected', 'PM Rejected'),
    ('released', 'Released'),
    ('in_production', 'In Production'),
    ('completed', 'Completed'),
    ('closed', 'Closed'),
]

JOB_CARD_STATUS_ALIASES = {
    'open': 'pending_data',
    'pending': 'pending_data',
    'in progress': 'in_production',
    'in_progress': 'in_production',
    'approved': 'production_approved',
    'printed': 'released',
    'done': 'completed',
    'finished': 'completed',
    'archived': 'closed',
}

JOB_CARD_PLANNING_EDITABLE_STATUSES = {'draft', 'pending_data', 'qc_rejected'}
JOB_CARD_PLANNING_APPROVAL_STATUSES = {
    'planning_approved',
    'pending_qc',
    'qc_approved',
    'pending_pm_approval',
    'production_approved',
    'pm_rejected',
    'released',
    'in_production',
    'completed',
    'closed',
}
JOB_CARD_EXECUTION_STATUSES = {'in_production', 'completed', 'closed'}
JOB_CARD_PRODUCTION_START_STATUSES = {'released', 'in_production'}
# Job cards where printing/packing entries may still be logged — includes
# 'completed'/'closed' because Dispatch can push a job to those statuses
# (e.g. an urgent dispatch crossing 95% of order qty) before production has
# been fully logged; catching up the record afterward must not be blocked.
JOB_CARD_PRODUCTION_CONTINUE_STATUSES = JOB_CARD_PRODUCTION_START_STATUSES | {'completed', 'closed'}
JOB_CARD_DISPATCHABLE_STATUSES = {'in_production', 'completed', 'closed'}
JOB_CARD_PRINTABLE_STATUSES = {'production_approved', 'released', 'in_production', 'completed', 'closed'}
JOB_CARD_PLANNING_REQUIRED_FIELDS = (
    ('po_date', 'PO Received Date'),
    ('total_sheet_quantity', 'Total Sheet Quantity'),
    ('total_colors', 'Number of Colors'),
    ('wastage', 'Wastage'),
    ('machine_name', 'Machine Name'),
)

# =========================
# JOB CARD
# =========================

class JobCard(models.Model):
    job_card_no = models.CharField(max_length=50, unique=True)
    planning_job = models.OneToOneField(
        'planning.PlanningJob',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='job_card',
    )

    month = models.CharField(max_length=20, null=True, blank=True)
    po_date = models.DateField(null=True, blank=True)
    PO_No = models.CharField(max_length=50, null=True, blank=True, db_index=True)

    SKU = models.CharField(max_length=100, db_index=True)

    material = models.ForeignKey(Material, on_delete=models.SET_NULL, null=True, blank=True)

    colour = models.CharField(max_length=20, null=True, blank=True, help_text="Supports values like 4, 1+1, 2+0")
    application = models.CharField(max_length=100, null=True, blank=True)

    order_qty = models.IntegerField()

    total_impressions_required = models.IntegerField(
        null=True, 
        blank=True,
        help_text="Total impressions required for this job (manually entered based on machine config - 1/2/5 color, front-back, etc.)"
    )

    estimated_run_time_minutes = models.FloatField(
        null=True,
        blank=True,
        help_text="Auto-estimated run time in minutes from impressions and machine speed"
    )
    estimated_setup_time_minutes = models.FloatField(
        null=True,
        blank=True,
        help_text="Auto-estimated setup time in minutes from colors and machine setup rate"
    )
    estimated_total_time_minutes = models.FloatField(
        null=True,
        blank=True,
        help_text="Auto-estimated total planned time in minutes (run + setup)"
    )
    production_tolerance_percent = models.FloatField(
        default=5,
        help_text="Allowed extra production over planned sheets in percent"
    )

    ups = models.IntegerField(null=True, blank=True)
    print_sheet_size = models.CharField(max_length=50, null=True, blank=True)
    plate_set_no = models.CharField(max_length=120, null=True, blank=True)

    wastage = models.IntegerField(default=0, help_text="in Sheets")
    total_sheet_quantity = models.PositiveIntegerField(null=True, blank=True)
    total_colors = models.PositiveIntegerField(null=True, blank=True)

    purchase_sheet_size = models.CharField(max_length=50, null=True, blank=True)
    purchase_sheet_ups = models.IntegerField(null=True, blank=True)

    parent_job_card = models.ForeignKey(
        'self',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='child_forms',
        help_text=(
            "Set when this job card is one form/ply of a multi-form book job "
            "(e.g. an NCR ply). Points to the base job card of the group; always "
            "points to the group's root, never to another child."
        ),
    )
    form_label = models.CharField(
        max_length=50,
        null=True,
        blank=True,
        help_text="Name of this form/ply within its group, e.g. 'White', 'Pink', 'Cover'.",
    )

    UNIT_TYPE_CHOICES = [
        ('pcs', 'Pieces'),
        ('rim', 'Rims'),
        ('book', 'Books'),
        ('box', 'Boxes'),
    ]
    unit_type = models.CharField(max_length=10, choices=UNIT_TYPE_CHOICES, default='pcs')
    pcs_per_unit = models.PositiveIntegerField(
        default=1,
        help_text=(
            "Pieces per order unit — 500 for a rim, pages-per-book for a book "
            "SKU, etc. Used only for internal press-sheet/ups planning; 1 for "
            "standard pcs jobs."
        ),
    )

    remarks = models.TextField(null=True, blank=True)

    destination = models.CharField(max_length=100, null=True, blank=True)

    machine_name = models.ForeignKey('Machine', on_delete=models.SET_NULL, null=True, blank=True)
    department = models.ForeignKey(Department, on_delete=models.SET_NULL, null=True, blank=True)

    die_cutting = models.CharField(max_length=100, null=True, blank=True)

    is_print_job = models.BooleanField(
        default=True,
        help_text="Uncheck for Cut & Pack jobs (no printing, dispatch directly against order qty)"
    )

    pass_count_override = models.PositiveSmallIntegerField(
        null=True,
        blank=True,
        help_text=(
            "Supervisor override for the number of print passes on this job "
            "(e.g. 2→4 when a machine colour unit is under maintenance). "
            "Leave blank to use the planned pass count."
        ),
    )
    pass_count_override_reason = models.CharField(
        max_length=255,
        null=True,
        blank=True,
        help_text="Why the pass count was overridden (required when an override is set).",
    )
    pass_count_override_by = models.ForeignKey(
        'auth.User',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='pass_overrides_set',
        editable=False,
    )
    pass_count_override_at = models.DateTimeField(null=True, blank=True, editable=False)

    created_by = models.ForeignKey(
        'auth.User',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='jobcards_created',
        editable=False,
    )

    short_close_closed_qty = models.PositiveIntegerField(
        default=0,
        help_text="Quantity manager has explicitly short-closed from pending completion gap"
    )
    short_close_wastage_qty = models.PositiveIntegerField(
        default=0,
        help_text="Short-close quantity moved to wastage bucket by manager decision"
    )
    short_close_closed_by = models.ForeignKey(
        'auth.User',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='jobcards_short_closed',
        editable=False,
    )
    short_close_closed_at = models.DateTimeField(null=True, blank=True)
    short_close_close_reason = models.TextField(null=True, blank=True)

    is_active = models.BooleanField(default=True, db_index=True)
    created_at = models.DateTimeField(auto_now_add=True, db_index=True)
    updated_at = models.DateTimeField(auto_now=True)

    status = models.CharField(max_length=40, choices=JOB_CARD_STATUS_CHOICES, default='pending_data', blank=True, db_index=True)

    def __str__(self):
        return self.job_card_no

    @property
    def workflow_status(self):
        raw_status = (self.status or '').strip().lower()
        return JOB_CARD_STATUS_ALIASES.get(raw_status, raw_status or 'pending_data')

    @property
    def workflow_status_label(self):
        labels = dict(JOB_CARD_STATUS_CHOICES)
        normalized_status = self.workflow_status
        return labels.get(normalized_status, normalized_status.replace('_', ' ').title())

    @property
    def machine_name_display(self):
        if self.machine_name_id:
            return str(self.machine_name)
        if self.planning_job and str(self.planning_job.machine_name or '').strip():
            return self.planning_job.machine_name
        return ''

    @property
    def total_sheet_quantity_display(self):
        if self.total_sheet_quantity is not None:
            return self.total_sheet_quantity
        if self.planning_job and self.planning_job.total_sheet_quantity is not None:
            return self.planning_job.total_sheet_quantity
        return None

    @property
    def total_colors_display(self):
        if self.total_colors is not None:
            return self.total_colors
        if self.planning_job and self.planning_job.number_of_colors is not None:
            return self.planning_job.number_of_colors
        return None

    @property
    def is_planning_editable(self):
        return self.workflow_status in JOB_CARD_PLANNING_EDITABLE_STATUSES

    @property
    def latest_rejection_reason(self):
        log = ChangeLog.objects.filter(
            entity_type='job_card',
            record_id=self.pk,
            action='reject',
        ).order_by('-created_at').first()
        if not log:
            return ''
        if log.change_reason:
            return log.change_reason
        note = log.field_changes.get('note') if isinstance(log.field_changes, dict) else None
        if isinstance(note, dict):
            return note.get('to') or ''
        return ''

    @property
    def po_received_date(self):
        if self.po_date:
            return self.po_date
        if self.created_at:
            return self.created_at.date()
        return None

    def planning_missing_fields(self):
        if self.workflow_status in JOB_CARD_PLANNING_EDITABLE_STATUSES:
            return []

        missing_fields = []
        for field_name, label in JOB_CARD_PLANNING_REQUIRED_FIELDS:
            if field_name == 'machine_name':
                if getattr(self, 'machine_name_id', None):
                    continue
                if self.planning_job and str(self.planning_job.machine_name or '').strip():
                    continue
                missing_fields.append(label)
                continue

            if field_name == 'total_sheet_quantity':
                if getattr(self, 'total_sheet_quantity', None) is not None:
                    continue
                if self.planning_job and self.planning_job.total_sheet_quantity is not None:
                    continue
                missing_fields.append(label)
                continue

            if field_name == 'total_colors':
                if getattr(self, 'total_colors', None) is not None:
                    continue
                if self.planning_job and self.planning_job.number_of_colors is not None:
                    continue
                missing_fields.append(label)
                continue

            if field_name in {'po_date', 'wastage'}:
                if getattr(self, field_name, None) is None:
                    missing_fields.append(label)
                continue

            value = getattr(self, field_name, None)
            if not str(value or '').strip():
                missing_fields.append(label)
        return missing_fields

    @property
    def wip_status_name(self):
        if hasattr(self, 'production_wip_status') and self.production_wip_status.status:
            return self.production_wip_status.status.name
        return 'Not Set'

    @property
    def supervisor_status_display(self):
        """Manual-override-only Supervisor Status — blank unless a supervisor
        has explicitly set it, matching the Production WIP page's display rule.
        `wip_status_name` above shows the stored status regardless of manual
        flag and is used elsewhere for the general shop-floor stage."""
        if (
            hasattr(self, 'production_wip_status')
            and self.production_wip_status.is_manual
            and self.production_wip_status.status
        ):
            return self.production_wip_status.status.name
        return None

    def planning_validation_errors(self):
        missing_fields = self.planning_missing_fields()
        if not missing_fields:
            return {}

        errors = {}
        for field_name, label in JOB_CARD_PLANNING_REQUIRED_FIELDS:
            if label not in missing_fields:
                continue
            errors[field_name] = f'{label} is required before the Job Card can move past planning approval.'
        return errors

    @property
    def number_of_colors(self):
        if self.total_colors is not None:
            return self.total_colors

        raw_value = (self.colour or '').strip()
        if not raw_value:
            return None

        plus_match = re.fullmatch(r'(\d+)\s*\+\s*(\d+)', raw_value)
        if plus_match:
            return int(plus_match.group(1)) + int(plus_match.group(2))

        single_match = re.fullmatch(r'(\d+)\s*(?:colou?r(?:s)?)?', raw_value, re.IGNORECASE)
        if single_match:
            return int(single_match.group(1))

        numbers = re.findall(r'\d+', raw_value)
        if len(numbers) == 1:
            return int(numbers[0])
        if len(numbers) == 2:
            return int(numbers[0]) + int(numbers[1])
        return None

    def can_print_job_card(self):
        return self.workflow_status in JOB_CARD_PRINTABLE_STATUSES and not self.planning_missing_fields()

    def clean(self):
        super().clean()
        planning_errors = self.planning_validation_errors()
        if planning_errors:
            raise ValidationError(planning_errors)

    def save(self, *args, **kwargs):
        update_fields = kwargs.get('update_fields')
        if update_fields is not None:
            update_fields = set(update_fields)

        self.status = self.workflow_status
        if update_fields is not None:
            update_fields.add('status')

        self.full_clean()

        if update_fields is not None:
            kwargs['update_fields'] = list(update_fields)
        return super().save(*args, **kwargs)

    # ===== ERP PROPERTIES =====

    @property
    def order_qty_pcs(self):
        """order_qty converted to pieces, for internal press-sheet/ups planning
        only. order_qty itself is entered and tracked in the SAME unit and
        quantity stated on the customer's WO/PO (pieces, rims, books, boxes,
        ...) — dispatch must match that unit and number exactly, so order_qty
        is never silently rewritten into pcs. pcs_per_unit is the SKU's known
        pieces-per-unit conversion (e.g. 500 for a rim, or pages-per-book for
        a book SKU), declared once on the SKU master — the same place that
        already distinguishes SKUs whose PO line just says a plain 'PIECE'."""
        return int(self.order_qty or 0) * int(self.pcs_per_unit or 1)

    @property
    def sibling_forms(self):
        """All job cards in this multi-form group (self included), ordered by
        JC number suffix. Empty list for a standalone (non-multi-form) job card
        that has no parent and no children."""
        root = self.parent_job_card or self
        if root.pk is None:
            return []
        children = list(root.child_forms.order_by('job_card_no'))
        if root.pk == self.pk and not children:
            return []
        return [root] + children

    @property
    def required_sheets(self):
        if self.ups:
            return self.order_qty_pcs / self.ups
        return 0
    
    @property
    def total_sheets_planned(self):
        if self.total_sheet_quantity is not None:
            return self.total_sheet_quantity
        return int(self.required_sheets + self.wastage)

    @property
    def tolerance_sheets(self):
        return int(round((self.total_sheets_planned * (self.production_tolerance_percent or 0)) / 100))

    @property
    def total_sheets_allowed_with_tolerance(self):
        return self.total_sheets_planned + self.tolerance_sheets

    @property
    def impression_pass_multiplier(self):
        """Compute the number of passes that should be applied when calculating impressions.

        When planning has an explicit pass count, `total_impressions_required`
        already bakes it in (see resolve_total_impressions_required), so the
        multiplier here must stay 1 to avoid double-counting. Otherwise this
        defers to the same shop-rule/legacy pass inference that drives the
        Production Entry UI (production.printing_pass_helpers), so the
        impression ceiling always agrees with the pass count actually shown
        and used there — previously this used a separate, narrower calculation
        (front/back pass fields or a bare colour-count regex) that could
        disagree with the UI's inferred pass count and under-size the ceiling.
        """
        if self.planning_job and self.planning_job.print_passes:
            return 1

        from production.printing_pass_helpers import get_planned_pass_count
        return max(1, get_planned_pass_count(self))

    @property
    def planned_pass_baseline(self):
        """Passes represented in the un-overridden impression allowance."""
        if self.planning_job and self.planning_job.print_passes:
            return max(1, int(self.planning_job.print_passes))
        return max(1, int(self.impression_pass_multiplier))

    @property
    def total_impressions_allowed_with_tolerance(self):
        tolerance = float(self.production_tolerance_percent or 0) / 100
        base = self.total_impressions_required * self.impression_pass_multiplier
        if self.pass_count_override:
            # Scale the impression ceiling to the actually-run pass count so a
            # supervisor-authorised extra-pass run (e.g. a degraded machine forcing
            # 2→4 passes) is not blocked by the planned-passes ceiling.
            base = base * (int(self.pass_count_override) / self.planned_pass_baseline)
        return int(round(base * (1 + tolerance)))

    @property
    def sheets_consumed_standalone(self):
        """Good + waste sheets used, measured at this job's standalone ups so that sheets printed
        on a combined layout (where the job owns only part of the sheet) compare fairly with its plan."""
        return sum(p.standalone_total_sheets for p in self.printing_productions)

    @property
    def extra_sheets_used(self):
        return max(self.sheets_consumed_standalone - self.total_sheets_planned, 0)
    
    def _is_prefetched(self, related_name):
        """True when `related_name` was loaded via prefetch_related(), so `.all()`
        on it is free — used to avoid a fresh `.filter()`/`.aggregate()` query in
        the properties below when the caller already prefetched the data (e.g.
        list/queue views looping over many job cards)."""
        return (
            hasattr(self, '_prefetched_objects_cache')
            and related_name in self._prefetched_objects_cache
        )

    @property
    def total_production(self):
        if self._is_prefetched('productions'):
            return sum((p.output_sheets or 0) for p in self.printing_productions)
        return self.printing_productions.aggregate(total=Sum('output_sheets'))['total'] or 0

    @property
    def printing_productions(self):
        if self._is_prefetched('productions'):
            return [p for p in self.productions.all() if p.is_active and p.entry_type == 'printing']
        return self.productions.filter(is_active=True, entry_type='printing')

    @property
    def packing_productions(self):
        if self._is_prefetched('productions'):
            return [p for p in self.productions.all() if p.is_active and p.entry_type == 'packing']
        return self.productions.filter(is_active=True, entry_type='packing')

    @property
    def total_printed_pcs(self):
        return sum(p.pcs_produced for p in self.printing_productions)

    @property
    def total_production_pcs(self):
        return self.total_printed_pcs

    @property
    def total_packed_pcs(self):
        if self._is_prefetched('productions'):
            return sum((p.packing_qty or 0) for p in self.packing_productions)
        return self.packing_productions.aggregate(total=Sum('packing_qty'))['total'] or 0

    @property
    def total_sorting_waste_pcs(self):
        if self._is_prefetched('productions'):
            return sum((p.sorting_waste_qty or 0) for p in self.packing_productions)
        return self.packing_productions.aggregate(total=Sum('sorting_waste_qty'))['total'] or 0

    @property
    def total_packing_used_pcs(self):
        return int(self.total_packed_pcs or 0) + int(self.total_sorting_waste_pcs or 0)

    @property
    def pack_group_members(self):
        """This job card and its Cover/Inner siblings, if any (self alone
        otherwise). Packing for a multi-form book binds all its forms into
        one physical unit, so packing is tracked and limited per group, not
        per individual job card — see group_ready_to_pack_pcs."""
        return self.sibling_forms or [self]

    @property
    def group_ready_to_pack_pcs(self):
        """Whole units (e.g. books) that can be packed right now, expressed in
        this job card's own pcs_per_unit. Limited by whichever form in the
        group has the least printed stock relative to its own pieces-per-unit
        requirement (e.g. a book needs 1 Cover pc and 10 Inner pcs per copy —
        printing only 40 Inner pages caps the group at 4 copies even if the
        Cover run finished all of them)."""
        root = self.parent_job_card or self
        print_members = [m for m in self.pack_group_members if m.is_print_job]
        if not print_members:
            return root.order_qty_pcs
        whole_units = min(
            int(m.total_printed_pcs or 0) // max(1, int(m.pcs_per_unit or 1))
            for m in print_members
        )
        return whole_units * max(1, int(root.pcs_per_unit or 1))

    @property
    def group_total_packing_used_pcs(self):
        """Packed + sorting-waste pcs already logged against any form in this
        job card's group, so a group's shared PO quantity is only ever
        consumed once even if entries were historically split across forms."""
        return sum(int(m.total_packing_used_pcs or 0) for m in self.pack_group_members)

    @property
    def packing_limit_pcs(self):
        if len(self.pack_group_members) > 1:
            return min(self.order_qty_pcs, self.group_ready_to_pack_pcs)
        if self.is_print_job:
            return int(self.total_printed_pcs or 0)
        return self.order_qty_pcs

    @property
    def remaining_packing_allowance_pcs(self):
        return max(0, self.packing_limit_pcs - self.total_packing_used_pcs)

    @property
    def process_type_label(self):
        return 'Print + Pack' if self.is_print_job else 'Cut & Pack'

    @property
    def stock_covered_qty(self):
        """Packed pcs plus any carried-forward stock the planning job is
        declared to have (PlanningJob.stock_qty). A repeat job fulfilled
        entirely from stock never needs a packing/printing entry of its own,
        so this combined figure — not bare total_packed_pcs — is what's
        actually available to dispatch. Shared by
        core.jobcard_service.job_card_completion_blockers,
        transition_job_card_status's released->in_production cascade, and
        production.wip_service.get_system_calculated_status_name."""
        stock_qty = self.planning_job.stock_qty if self.planning_job_id else 0
        return int(self.total_packed_pcs or 0) + int(stock_qty or 0)

    @property
    def total_dispatch(self):
        """Sum of Dispatch.dispatch_qty — tracked in the SAME unit as
        order_qty (pcs, rims, books, ...), matching the customer's WO/PO, not
        converted to pcs."""
        if self._is_prefetched('dispatch_set'):
            return sum((d.dispatch_qty or 0) for d in self.dispatch_set.all() if d.is_active)
        return self.dispatch_set.filter(is_active=True).aggregate(total=Sum('dispatch_qty'))['total'] or 0

    @property
    def total_waste(self):
        if self._is_prefetched('productions'):
            return sum((p.waste_sheets or 0) for p in self.productions.all() if p.is_active)
        return self.productions.filter(is_active=True).aggregate(total=Sum('waste_sheets'))['total'] or 0

    @property
    def balance_qty(self):
        return self.order_qty - self.total_dispatch

    @property
    def dispatch_completion_percent(self):
        if self.order_qty <= 0:
            return 0
        return round((self.total_dispatch / self.order_qty) * 100, 2)

    @property
    def short_close_qty(self):
        if self.job_status == "Completed" and self.total_dispatch < self.order_qty:
            gap = self.order_qty - self.total_dispatch
            return max(gap - (self.short_close_closed_qty or 0), 0)
        return 0

    @property
    def waste_percentage(self):
        if self.total_production == 0:
            return 0
        return round((self.total_waste / self.total_production) * 100, 2)

    @property
    def job_status(self):
        if not self.is_active:
            return "Archived"
        if self.order_qty == 0:
            return "Open"

        dispatch_ratio = self.dispatch_completion_percent

        if dispatch_ratio >= 95:
            return "Completed"
        elif self.total_production > 0:
            return "In Progress"
        return "Open"


# =========================
# PRODUCTION
# =========================

User = get_user_model()


class Production(models.Model):

    SHIFT_CHOICES = [
        ('A', 'Shift A'),
        ('B', 'Shift B'),
        
            ]

    ENTRY_TYPE_CHOICES = [
        ('printing', 'Printing'),
        ('packing', 'Packing'),
    ]

    entry_type = models.CharField(
        max_length=20,
        choices=ENTRY_TYPE_CHOICES,
        default='printing',
        db_index=True,
    )

    job_card = models.ForeignKey('JobCard', on_delete=models.CASCADE, related_name='productions')

    date = models.DateField(db_index=True)
    shift = models.CharField(max_length=1, choices=SHIFT_CHOICES)

    machine = models.ForeignKey('Machine', on_delete=models.PROTECT, null=True, blank=True)

    output_sheets = models.PositiveIntegerField(default=0)
    waste_sheets = models.PositiveIntegerField(default=0)
    intermediate_pass = models.BooleanField(default=False, help_text="Mark as an intermediate print pass with no final usable output")
    print_pass_number = models.PositiveSmallIntegerField(
        null=True,
        blank=True,
        help_text='Which print pass this run belongs to (1..N from planning).',
    )

    WASTE_CHOICES = [
        ('paper_jam', 'Paper Jam (Affects OEE Quality)'),
        ('color_issue', 'Color/Registration Issue (Affects OEE Quality)'),
        ('material_defect', 'Material Defect (External - Excluded from OEE)'),
        ('operator_error', 'Operator Error (Affects OEE Quality)'),
        ('machine_issue', 'Machine Issue (Affects OEE Quality)'),
        ('other', 'Other (Affects OEE Quality)'),
    ]

    waste_reason = models.CharField(
        max_length=20,
        choices=WASTE_CHOICES,
        null=True,
        blank=True,
        help_text="Primary reason for waste"
    )

    impressions = models.PositiveIntegerField(
        default=0,
        help_text="Total impressions produced (sheets × passes)",
    )

    is_variance_correction = models.BooleanField(
        default=False,
        help_text='Late entry made from the dispatch variance screen to record production that was not logged at the time. Skips the release-status and sheet-tolerance checks.',
    )

    packing_qty = models.PositiveIntegerField(
        default=0,
        help_text="Good pieces packed (dispatchable)",
    )
    sorting_waste_qty = models.PositiveIntegerField(
        default=0,
        help_text="Pieces rejected during sorting",
    )
    sorter = models.ForeignKey(
        'Sorter',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        limit_choices_to={'is_active': True},
    )

    planned_time = models.FloatField(default=0, help_text="in minutes")
    run_time = models.FloatField(default=0, help_text="in minutes")
    downtime_minutes = models.FloatField(default=0, help_text="in minutes")
    make_ready_time = models.FloatField(default=0, help_text="in minutes")

    DOWNTIME_CHOICES = [
        ('maintenance', 'Maintenance (Planned - Excluded from OEE)'),
        ('breakdown', 'Machine Breakdown (Unplanned - Affects OEE)'),
        ('material', 'Material Issue (External - Excluded from OEE)'),
        ('operator', 'Operator Issue (Affects OEE)'),
        ('other', 'Other (Affects OEE)'),
    ]

    downtime_category = models.CharField(
        max_length=20,
        choices=DOWNTIME_CHOICES,
        null=True,
        blank=True,
        help_text="Category of downtime"
    )

    downtime_category_other = models.CharField(max_length=255, null=True, blank=True)
    waste_reason_other = models.CharField(max_length=255, null=True, blank=True)

    counter_start = models.PositiveIntegerField(default=0)
    counter_end = models.PositiveIntegerField(default=0)
    start_time = models.TimeField(null=True, blank=True)
    end_time = models.TimeField(null=True, blank=True)

    PRODUCTION_STATUS_CHOICES = [
        ('in_progress', 'In Progress'),
        ('completed', 'Completed'),
        ('hold', 'Hold'),
        ('cancelled', 'Cancelled'),
    ]
    status = models.CharField(max_length=20, choices=PRODUCTION_STATUS_CHOICES, default='in_progress')

    supervisor = models.ForeignKey(
        'Supervisor',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        limit_choices_to={'is_active': True}
    )

    remark_notes = models.TextField(null=True, blank=True)
    change_reason = models.TextField(null=True, blank=True)

    ideal_run_rate = models.FloatField(null=True, blank=True)

    operator = models.ForeignKey('Operator',on_delete=models.SET_NULL,null=True,blank=True,limit_choices_to={'is_active': True})

    created_by = models.ForeignKey(
        'auth.User',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='productions_created',
        editable=False,
    )

    is_active = models.BooleanField(default=True, db_index=True)
    created_at = models.DateTimeField(auto_now_add=True)

    # Smart layout merge: when a ganged sheet is printed, one operator entry on
    # the lead job card is auto-split to each member SKU's card. Derived entries
    # point back to the operator's entry via merge_parent and count pieces at the
    # SKU's ups share on the combined sheet, not its original full-sheet ups.
    merge_parent = models.ForeignKey(
        'self',
        on_delete=models.CASCADE,
        null=True,
        blank=True,
        related_name='merge_children',
    )
    merge_allocated_ups = models.PositiveIntegerField(
        null=True,
        blank=True,
        help_text="This SKU's ups on the combined merge sheet; overrides job-card ups for piece counting.",
    )

    #Calculated Fields

    @property
    def effective_ups(self):
        """Ups used for piece counting — merge allocation wins over job-card ups."""
        if self.merge_allocated_ups:
            return self.merge_allocated_ups
        return self.job_card.ups

    @property
    def pcs_produced(self):
        if self.entry_type != 'printing':
            return 0
        if self.effective_ups:
            return self.output_sheets * self.effective_ups
        return 0
    
    @property
    def good_sheets(self):
        return self.output_sheets
    
    @property
    def total_sheets(self):
        return self.output_sheets + self.waste_sheets

    @property
    def standalone_total_sheets(self):
        """Good + waste sheets at the job's standalone ups (see core.merge_sheets)."""
        from core.merge_sheets import standalone_sheets

        return standalone_sheets(self.total_sheets, self.merge_allocated_ups, self.job_card.ups)

    def minimum_impressions_for_output(self):
        """Calculate the minimum impressions required for the current output based on pass count."""
        if not self.job_card or self.output_sheets <= 0:
            return 0

        passes = 1
        if getattr(self.job_card, 'planning_job', None):
            front_pass = int(self.job_card.planning_job.front_pass or 0)
            back_pass = int(self.job_card.planning_job.back_pass or 0)
            if front_pass > 0 and back_pass > 0:
                passes = 2
        else:
            colour = (self.job_card.colour or '').strip()
            match = re.fullmatch(r'(\d+)\s*\+\s*(\d+)', colour)
            if match:
                front = int(match.group(1))
                back = int(match.group(2))
                if front > 0 and back > 0:
                    passes = 2

        return self.output_sheets * passes

    def clean(self):
        errors = {}

        if (
            not self.is_variance_correction
            and self.job_card
            and self.job_card.workflow_status not in JOB_CARD_PRODUCTION_CONTINUE_STATUSES
        ):
            errors['job_card'] = (
                'Production can only start after the Job Card has been released for execution.'
            )

        if self.entry_type == 'packing':
            packing_qty = int(self.packing_qty or 0)
            sorting_waste = int(self.sorting_waste_qty or 0)
            if packing_qty < 0 or sorting_waste < 0:
                errors['packing_qty'] = 'Packing and sorting waste quantities cannot be negative.'
            if packing_qty == 0 and sorting_waste == 0:
                errors['packing_qty'] = 'Enter packing qty and/or sorting waste qty.'
            # Packing is where loose printed/cut pieces get bundled into the
            # job's own order unit (a rim of 500, a book of N pages, ...), so
            # the packed pcs must round to a whole unit for any SKU whose
            # pcs_per_unit isn't 1 — not just rim-labelled jobs.
            if self.job_card and (self.job_card.pcs_per_unit or 1) > 1 and packing_qty:
                pcs_per_unit = self.job_card.pcs_per_unit
                if packing_qty % pcs_per_unit != 0:
                    errors['packing_qty'] = (
                        f'Packing qty must be in whole units (multiples of {pcs_per_unit} pcs) for this job.'
                    )
            if not self.sorter_id:
                errors['sorter'] = 'Sorter is required for packing entry.'
            if not self.shift:
                errors['shift'] = 'Shift is required.'

            group_member_ids = [m.pk for m in self.job_card.pack_group_members] if self.job_card else []
            existing_used = Production.objects.filter(
                job_card_id__in=group_member_ids,
                is_active=True,
                entry_type='packing',
            ).exclude(id=self.id).aggregate(
                packed=Sum('packing_qty'),
                waste=Sum('sorting_waste_qty'),
            )
            already_used = int(existing_used['packed'] or 0) + int(existing_used['waste'] or 0)
            limit = self.job_card.packing_limit_pcs if self.job_card else 0
            if already_used + packing_qty + sorting_waste > limit:
                errors['packing_qty'] = (
                    f'Packing qty + sorting waste cannot exceed allowed limit ({limit:,} pcs). '
                    f'Already logged: {already_used:,}; remaining: {max(0, limit - already_used):,}.'
                )
            if errors:
                raise ValidationError(errors)
            return

        # A variance correction records sheets that really were printed but never
        # logged, so the sheet/impression tolerance (the very limit that was
        # exceeded) cannot be applied to it.
        if self.is_variance_correction:
            if errors:
                raise ValidationError(errors)
            return

        # Entries derived from a smart-merge run are governed by the combined
        # layout's run, not this SKU's standalone sheet/impression plan, so the
        # per-job ceilings below do not apply to them.
        if self.merge_parent_id:
            if errors:
                raise ValidationError(errors)
            return

        # A follower in a combined layout is printed by the lead's run, and its
        # printing entry is written automatically as a split of that run (see
        # _split_printing_to_merge_members). A hand-entered printing record here
        # would double-count the same physical sheets, so refuse it and name the
        # lead to enter against. Packing and dispatch stay per-job and are not
        # affected — only printing is shared across the combined sheet.
        # Deliberately after the merge_parent_id return above, so the system's
        # own split entries are never blocked by this. Skipped for inactive
        # rows too: this guards data going in, and must not stand in the way of
        # archiving a bad entry that predates it (save() runs full_clean(), so
        # without this the rule would make its own violations unfixable).
        if self.entry_type == 'printing' and self.is_active and self.job_card and self.job_card.planning_job:
            planning_job = self.job_card.planning_job
            if planning_job.is_merge_member_follower:
                group = planning_job.active_merge_group
                lead_item = group.items.filter(is_lead=True).select_related('planning_job').first() if group else None
                lead_number = lead_item.planning_job.jc_number if lead_item else 'the lead job card'
                errors['job_card'] = (
                    f'{planning_job.jc_number} is part of combined layout {group.code if group else ""} '
                    f'and is not printed on its own. Record the printing entry on the lead job card '
                    f'({lead_number}) — this job\'s printed quantity is filled in automatically from '
                    f'that run. Packing and dispatch are still entered against this job card.'
                ).replace('  ', ' ')

        # The lead of a merge group prints for every SKU on the combined sheet.
        # Recording that run before every follower card is released for
        # production would silently under-report their production, since the
        # split can only write to a card that already exists in that state.
        if self.entry_type == 'printing' and self.job_card and self.job_card.planning_job:
            planning_job = self.job_card.planning_job
            if planning_job.is_merge_lead:
                group = planning_job.active_merge_group
                if group:
                    unreleased = []
                    for item in group.items.select_related('planning_job__job_card'):
                        if item.planning_job_id == planning_job.id:
                            continue
                        member_card = getattr(item.planning_job, 'job_card', None)
                        if not member_card or member_card.workflow_status not in JOB_CARD_PRODUCTION_CONTINUE_STATUSES:
                            unreleased.append(item.planning_job.jc_number)
                    if unreleased:
                        errors['job_card'] = (
                            f'Cannot record printing yet — {group.code} is a combined layout and these '
                            f'member job cards are not released for production: {", ".join(unreleased)}.'
                        )
                    if errors:
                        raise ValidationError(errors)
                    # The lead runs the whole combined sheet, so its output is
                    # governed by the group's run, not this SKU's standalone
                    # sheet/impression plan. Skip the per-job ceilings below.
                    return

        if errors:
            raise ValidationError(errors)

        existing = Production.objects.filter(
            job_card=self.job_card,
            is_active=True,
            entry_type='printing',
        ).exclude(id=self.id).aggregate(
            total_output=Sum(standalone_sheets_expr('output_sheets')),
            total_waste=Sum(standalone_sheets_expr('waste_sheets')),
        )

        existing_output = int(round(existing['total_output'] or 0))
        existing_waste = int(round(existing['total_waste'] or 0))

        total_existing_consumption = existing_output + existing_waste
        current_consumption = (self.output_sheets or 0) + (self.waste_sheets or 0)

        sheets_allowed = self.job_card.total_sheets_allowed_with_tolerance
        if total_existing_consumption + current_consumption > sheets_allowed:
            sheets_remaining = max(0, sheets_allowed - total_existing_consumption)
            errors['output_sheets'] = (
                "Total sheets (production + waste) exceed allowed sheets with tolerance! "
                f"Job card sheet budget: {sheets_allowed} total, {sheets_remaining} remaining "
                f"after {total_existing_consumption} already used on earlier passes."
            )

        if self.print_pass_number and self.job_card:
            from production.printing_pass_helpers import get_job_card_pass_count
            total_passes = get_job_card_pass_count(self.job_card)
            if self.print_pass_number < 1 or self.print_pass_number > total_passes:
                errors['print_pass_number'] = f'Print pass must be between 1 and {total_passes}.'
            elif self.print_pass_number < total_passes and (self.output_sheets or 0) > 0:
                errors['output_sheets'] = 'Good sheets are only allowed on the final print pass.'
            elif self.print_pass_number >= total_passes and (self.output_sheets or 0) <= 0:
                errors['output_sheets'] = 'Good sheets are required on the final print pass.'
            self.intermediate_pass = self.print_pass_number < total_passes

        # Impressions validation
        if self.impressions < 0:
            errors['impressions'] = "Impressions must be greater than or equal to 0"

        existing_impressions = Production.objects.filter(
            job_card=self.job_card,
            is_active=True,
            entry_type='printing',
        ).exclude(id=self.id).aggregate(total_impressions=Sum('impressions'))
        total_existing_impressions = existing_impressions['total_impressions'] or 0
        total_impressions = total_existing_impressions + (self.impressions or 0)
        allowed_impressions = self.job_card.total_impressions_allowed_with_tolerance
        if total_impressions > allowed_impressions:
            errors['impressions'] = (
                "Total impressions exceed allowed tolerance. "
                f"Allowed: {allowed_impressions}"
            )

    # ⏱ TIME VALIDATIONS
        # Overruns are allowed. Run time can exceed planned allocation for a session.

    # ⚙️ RATE VALIDATION
        if self.ideal_run_rate is not None and self.ideal_run_rate <= 0:
            errors['ideal_run_rate'] = "Must be > 0"

    # 🔥 VERY IMPORTANT (OUTSIDE ALL BLOCKS)
        if errors:
         raise ValidationError(errors)

    def save(self, *args, **kwargs):
        if not self.ideal_run_rate and self.machine:
            self.ideal_run_rate = self.machine.standard_impressions_per_hour

        # Merge-derived entries are system-generated mirrors of the lead job's
        # run; they are validated by the lead entry, not against this SKU's own
        # standalone plan or release state.
        # Archiving is exempt too (is_active=False): these rules exist to keep
        # bad data from going in, and a row that is already invalid — a sheet
        # budget since exceeded, a rule added after it was written — must still
        # be removable. Restoring flips is_active back to True and is validated
        # again, so an invalid row can never be brought back silently.
        if not self.merge_parent_id and self.is_active:
            self.full_clean()

        try:
            with transaction.atomic():
                super().save(*args, **kwargs)
                from production.wip_service import evaluate_and_update_job_wip_status
                evaluate_and_update_job_wip_status(self.job_card, user=self.created_by)
                if self.entry_type == 'packing' and not self.merge_parent_id:
                    self._sync_excess_production_to_stock()
        except IntegrityError:
            raise ValidationError("DB error while saving Production")

    def _sync_excess_production_to_stock(self):
        """Once packed qty reaches order qty, anything packed beyond it is
        carried forward as stock for the next repeat run of this SKU.

        Only ever raises stock_qty to a newly-detected excess — never lowers
        it. This same field also holds stock an admin/manager records
        manually to explain a shortfall on THIS job (see
        core.job_card_finalization's "Set Stock" action, used when dispatch
        outran what was printed/packed because part of it shipped from
        existing warehouse stock). A packing entry that hasn't reached
        order_qty yet says nothing about whether that manually-entered figure
        is still accurate, so it must not get silently reset to 0 just
        because this job's own packing hasn't caught up to its order.
        """
        job_card = self.job_card
        planning_job = getattr(job_card, 'planning_job', None)
        if not planning_job or not job_card.order_qty:
            return
        excess = max(int(job_card.total_packed_pcs or 0) - int(job_card.order_qty), 0)
        if excess > int(planning_job.stock_qty or 0):
            planning_job.stock_qty = excess
            planning_job.save(update_fields=['stock_qty', 'updated_at'])

    # ===== OEE =====

    @property
    def expected_impressions(self):
        """Expected impressions based on machine capacity and run time"""
        if not self.machine or not self.machine.standard_impressions_per_hour:
            return 0
        run_time_hours = self.run_time / 60
        return self.machine.standard_impressions_per_hour * run_time_hours

    @property
    def availability(self):
        return OEECalculator.availability(self.run_time, self.downtime_minutes)

    @property
    def press_utilization(self):
        return OEECalculator.press_utilization(self.make_ready_time, self.run_time, self.downtime_minutes)

    @property
    def unplanned_downtime_minutes(self):
        """Unplanned downtime minutes used in OEE availability logic."""
        unplanned_categories = {'breakdown', 'operator', 'other'}
        detail_rows = list(self.downtime_entries.all())
        if detail_rows:
            return float(sum(
                row.minutes for row in detail_rows
                if row.category in unplanned_categories
            ))
        return float(self.downtime_minutes or 0) if self.downtime_category in unplanned_categories else 0.0

    @property
    def downtime_breakdown_text(self):
        """Readable downtime split for UI/reporting, with fallback for legacy rows."""
        detail_rows = list(self.downtime_entries.all())
        if detail_rows:
            labels = dict(self.DOWNTIME_CHOICES)
            return ', '.join(
                f"{labels.get(row.category, row.category)}: {row.minutes:g}m"
                for row in detail_rows
            )
        if self.downtime_minutes and self.downtime_category:
            labels = dict(self.DOWNTIME_CHOICES)
            return f"{labels.get(self.downtime_category, self.downtime_category)}: {float(self.downtime_minutes):g}m"
        return '-'

    @property
    def performance(self):
        if not self.machine or not self.machine.standard_impressions_per_hour:
            return 0
        
        run_time_hours = self.run_time/60

        expected_impressions = self.machine.standard_impressions_per_hour * run_time_hours
        if expected_impressions == 0:
            return 0

        return self.impressions / expected_impressions
    


    @property
    def quality(self):
        if self.total_sheets == 0:
            return 0
        # OEE Quality excludes wastes not caused by production process
        # Only count wastes that affect machine/process quality
        quality_affecting_wastes = ['paper_jam', 'color_issue', 'operator_error', 'machine_issue', 'other']
        quality_waste = self.waste_sheets if self.waste_reason in quality_affecting_wastes else 0
        good_sheets = self.output_sheets  # assuming output_sheets are good
        total_quality_sheets = good_sheets + quality_waste
        if total_quality_sheets == 0:
            return 0
        return good_sheets / total_quality_sheets
    

    @property
    def oee(self):
        return round((self.availability * self.performance * self.quality),2)
    


    @property
    def overrun_minutes(self):
        """Minutes by which total time exceeded planned time (0 if on schedule)."""
        total = (self.run_time or 0) + (self.downtime_minutes or 0) + (self.make_ready_time or 0)
        return max(0, total - (self.planned_time or 0))

    @property
    def actual_total_time_minutes(self):
        """Actual consumed time for this production entry."""
        return (self.run_time or 0) + (self.downtime_minutes or 0) + (self.make_ready_time or 0)

    @property
    def planned_variance_minutes(self):
        """Actual minus planned. Positive means overrun, negative means underrun."""
        return self.actual_total_time_minutes - (self.planned_time or 0)

    def operator_efficiency(self):
        if self.run_time and self.ideal_run_rate:
            run_time_hours = self.run_time/60
            expected_impressions = self.ideal_run_rate * run_time_hours
            if expected_impressions == 0:
                return 0
            return (self.impressions / expected_impressions) * 100
        return 0

    def __str__(self):
        return f"{self.job_card.job_card_no} - {self.date}"


class ProductionDowntime(models.Model):
    """Detailed downtime rows to capture multiple reasons per production entry."""

    production = models.ForeignKey(
        Production,
        on_delete=models.CASCADE,
        related_name='downtime_entries'
    )
    category = models.CharField(max_length=20, choices=Production.DOWNTIME_CHOICES)
    minutes = models.FloatField(help_text="Downtime minutes for this category")
    note = models.CharField(max_length=200, null=True, blank=True)

    class Meta:
        ordering = ['id']

    def __str__(self):
        return f"{self.production} - {self.get_category_display()} ({self.minutes:g}m)"


class ProductionWipStatus(models.Model):
    name = models.CharField(max_length=100, unique=True)
    is_active = models.BooleanField(default=True)
    created_by = models.ForeignKey(
        User,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='production_wip_statuses_created',
        editable=False,
    )
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['name']
        verbose_name = 'Production WIP Status'
        verbose_name_plural = 'Production WIP Statuses'

    def __str__(self):
        return self.name


class JobCardWipStatus(models.Model):
    job_card = models.OneToOneField(
        JobCard,
        on_delete=models.CASCADE,
        related_name='production_wip_status',
    )
    status = models.ForeignKey(
        ProductionWipStatus,
        on_delete=models.PROTECT,
        related_name='job_card_wip_statuses',
    )
    is_manual = models.BooleanField(default=False, help_text="Set to True if manually overridden by a user")
    updated_by = models.ForeignKey(
        User,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='job_card_wip_status_updates',
        editable=False,
    )
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        verbose_name = 'Job Card WIP Status'
        verbose_name_plural = 'Job Card WIP Statuses'

    def __str__(self):
        return f"{self.job_card.job_card_no} => {self.status.name}"


# ========================= 
# DISPATCH 
# =========================


class Dispatch(models.Model):

    job_card = models.ForeignKey(JobCard, on_delete=models.CASCADE)

    dc_no = models.CharField(
        max_length=50,
        db_index=True,
        help_text="Dispatch Challan / DR number (required; can be shared across multiple Job Cards and SKUs)",
    )

    dispatch_date = models.DateField(db_index=True)

    dispatch_qty = models.IntegerField(default=0)

    created_by = models.ForeignKey(
        'auth.User',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='dispatches_created',
        editable=False,
    )

    created_at = models.DateTimeField(auto_now_add=True, null=True)

    is_active = models.BooleanField(default=True, db_index=True)


    # =========================
    # VALIDATION ONLY
    # =========================
    def clean(self):
        errors = {}

        if not str(self.dc_no or '').strip():
            errors['dc_no'] = 'DC / DR number is required.'

        dc_no = str(self.dc_no or '').strip()
        if dc_no and self.job_card_id:
            duplicate_qs = Dispatch.objects.filter(
                is_active=True,
                dc_no__iexact=dc_no,
                job_card_id=self.job_card_id,
            )
            if self.pk:
                duplicate_qs = duplicate_qs.exclude(pk=self.pk)
            if duplicate_qs.exists():
                errors['dc_no'] = (
                    f'DC No "{dc_no}" is already used for Job Card {self.job_card.job_card_no}. '
                    'Use a different DC number or edit the existing entry.'
                )

        # One DC covers one PO (department and destination follow that PO). Only checked when the line is new or is
        # being moved to another DC / job card, so older challans that already mix POs stay editable.
        if dc_no and self.job_card_id and 'dc_no' not in errors:
            stored = Dispatch.objects.filter(pk=self.pk).values('dc_no', 'job_card_id').first() if self.pk else None
            moved = stored is None or stored['job_card_id'] != self.job_card_id or (stored['dc_no'] or '').strip().lower() != dc_no.lower()
            if moved:
                own_po = str(self.job_card.PO_No or '').strip().lower()
                others = Dispatch.objects.filter(is_active=True, dc_no__iexact=dc_no).exclude(pk=self.pk).select_related('job_card')
                for other in others:
                    other_po = str(other.job_card.PO_No or '').strip()
                    if other_po.lower() != own_po:
                        errors['dc_no'] = (
                            f'DC No "{dc_no}" is for PO {other_po or "(none)"}. Job Card {self.job_card.job_card_no} '
                            f'is on PO {self.job_card.PO_No or "(none)"}: one DC can carry only one PO. Use a new DC number.'
                        )
                        break

        if self.job_card and self.job_card.workflow_status not in JOB_CARD_DISPATCHABLE_STATUSES:
            errors['job_card'] = (
                'Dispatch can only be created after the Job Card has entered production execution.'
            )

        if self.dispatch_qty <= 0:
            errors['dispatch_qty'] = "Dispatch must be greater than 0"

        # A ply/form job card (part of a multi-form book) is not itself the
        # deliverable — the finished, collated book is. Dispatch is recorded
        # once, against the group's base job card, in the book's own unit.
        if self.job_card and self.job_card.parent_job_card_id:
            root = self.job_card.parent_job_card
            errors['job_card'] = (
                f'{self.job_card.job_card_no} is one form of a multi-form job and is not '
                f'dispatched on its own. Record the dispatch against the base job card '
                f'({root.job_card_no if root else "the group root"}) instead.'
            )

        existing_dispatch = Dispatch.objects.filter(job_card=self.job_card, is_active=True)\
            .exclude(id=self.id)\
            .aggregate(total=Sum('dispatch_qty'))['total'] or 0

        total_after = existing_dispatch + (self.dispatch_qty or 0)

        # Dispatch is bound to order qty — an operator's under-logged
        # production entry must not block a dispatch that is otherwise valid.
        # Packed/produced qty is checked only as a soft warning (surfaced by
        # the entry form's UI), never a hard block. Both order_qty and
        # dispatch_qty are tracked in the SAME unit — the one stated on the
        # customer's WO/PO — so this is a direct comparison, no conversion.
        if self.job_card and total_after > self.job_card.order_qty:
            errors['dispatch_qty'] = (
                f"Dispatch ({total_after}) cannot exceed order qty ({self.job_card.order_qty})!"
            )

        if errors:
            raise ValidationError(errors)

    # =========================
    # SAVE LOGIC
    # =========================
    def save(self, *args, **kwargs):
        self.full_clean()   # runs clean() + field validation
        super().save(*args, **kwargs)
        from production.wip_service import evaluate_and_update_job_wip_status
        evaluate_and_update_job_wip_status(self.job_card, user=self.created_by)

    def __str__(self):
        return f"{self.job_card.job_card_no} - {self.dispatch_date}"


class JobCardVariance(models.Model):
    """A manager's acceptance of a dispatch-vs-production gap on one job card.

    The gap itself is always computed live (see core.variance); this row only
    records that it was reviewed. If more is dispatched later the gap grows past
    accepted_gap and the job shows as open again.
    """
    job_card = models.OneToOneField('JobCard', on_delete=models.CASCADE, related_name='variance_acceptance')
    accepted_gap = models.PositiveIntegerField(default=0, help_text='Gap (pcs) that was accepted.')
    reason = models.CharField(max_length=255)
    accepted_by = models.ForeignKey('auth.User', on_delete=models.SET_NULL, null=True, blank=True, related_name='accepted_variances')
    accepted_at = models.DateTimeField(auto_now=True)

    def __str__(self):
        return f'{self.job_card.job_card_no}: accepted {self.accepted_gap} pcs'


class DispatchChangeRequest(models.Model):
    """PM-approval-gated correction/void request for a Dispatch record.

    Mirrors planning.models.JobCardChangeRequest: a dispatch officer submits
    a proposed correction (or a void), and nothing on the Dispatch record
    changes until a Production Manager approves it.
    """

    REQUEST_TYPE_CHOICES = [
        ('correction', 'Correction'),
        ('void', 'Void'),
    ]

    STATUS_CHOICES = [
        ('pending', 'Pending PM Approval'),
        ('approved', 'Approved'),
        ('rejected', 'Rejected'),
    ]

    dispatch = models.ForeignKey(
        Dispatch,
        on_delete=models.CASCADE,
        related_name='change_requests',
    )

    request_type = models.CharField(max_length=20, choices=REQUEST_TYPE_CHOICES, default='correction')

    current_job_card = models.ForeignKey(
        JobCard,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='+',
    )
    proposed_job_card = models.ForeignKey(
        JobCard,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='+',
    )

    current_dc_no = models.CharField(max_length=50, blank=True, null=True)
    proposed_dc_no = models.CharField(max_length=50, blank=True, null=True)

    current_dispatch_date = models.DateField(null=True, blank=True)
    proposed_dispatch_date = models.DateField(null=True, blank=True)

    current_dispatch_qty = models.IntegerField(null=True, blank=True)
    proposed_dispatch_qty = models.IntegerField(null=True, blank=True)

    reason = models.TextField()
    status = models.CharField(max_length=20, choices=STATUS_CHOICES, default='pending')

    requested_by = models.ForeignKey(
        'auth.User',
        on_delete=models.SET_NULL,
        null=True,
        related_name='requested_dispatch_changes',
    )
    requested_at = models.DateTimeField(auto_now_add=True)

    approved_by = models.ForeignKey(
        'auth.User',
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='reviewed_dispatch_changes',
    )
    approved_at = models.DateTimeField(null=True, blank=True)
    rejection_reason = models.TextField(blank=True, null=True)

    class Meta:
        ordering = ['-requested_at']

    def __str__(self):
        return f"{self.get_request_type_display()} request for Dispatch #{self.dispatch_id} ({self.status})"

    @property
    def is_void(self):
        return self.request_type == 'void'


class ChangeLog(models.Model):
    ENTITY_CHOICES = [
        ('job_card', 'Job Card'),
        ('production', 'Production'),
        ('dispatch', 'Dispatch'),
        ('plate_request', 'Plate Request'),
    ]

    ACTION_CHOICES = [
        ('create', 'Created'),
        ('update', 'Updated'),
        ('delete', 'Deleted'),
        ('restore', 'Restored'),
        ('submit', 'Submitted'),
        ('approve', 'Approved'),
        ('reject', 'Rejected'),
        ('release', 'Released'),
        ('start_production', 'Start Production'),
        ('complete', 'Completed'),
        ('close', 'Closed'),
        ('send_plate', 'Sent to Vendor'),
        ('receive_plate', 'Received from Vendor'),
        ('mark_available', 'Available for Production'),
        ('archive', 'Archived'),
    ]

    entity_type = models.CharField(max_length=20, choices=ENTITY_CHOICES)
    record_id = models.PositiveIntegerField()
    record_label = models.CharField(max_length=200)
    action = models.CharField(max_length=20, choices=ACTION_CHOICES)
    changed_by = models.ForeignKey(User, on_delete=models.SET_NULL, null=True, blank=True, related_name='change_logs')
    change_reason = models.TextField(blank=True)
    field_changes = models.JSONField(default=dict, blank=True)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-created_at']
        indexes = [
            models.Index(fields=['entity_type', 'record_id']),
            models.Index(fields=['created_at']),
        ]

    def __str__(self):
        return f"{self.get_entity_type_display()} {self.record_label} - {self.get_action_display()}"


# =========================
# IN-APP NOTIFICATIONS
# =========================

class Notification(models.Model):
    """Per-user in-app notification (navbar bell + optional toast)."""

    user = models.ForeignKey(User, on_delete=models.CASCADE, related_name='notifications')
    event_type = models.CharField(max_length=80, db_index=True)
    title = models.CharField(max_length=200)
    message = models.TextField(blank=True)
    link = models.CharField(max_length=500, blank=True)
    entity_type = models.CharField(max_length=60, blank=True)
    entity_id = models.PositiveIntegerField(null=True, blank=True)
    is_read = models.BooleanField(default=False, db_index=True)
    created_at = models.DateTimeField(auto_now_add=True, db_index=True)
    created_by = models.ForeignKey(
        User,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='notifications_created',
    )

    class Meta:
        ordering = ['-created_at', '-id']
        indexes = [
            models.Index(fields=['user', 'is_read', '-created_at']),
        ]

    def __str__(self):
        return f'{self.user_id}: {self.title}'


# =========================
# USER ROLES & PERMISSIONS
# =========================

class UserProfile(models.Model):
    """Extended user model with role-based access control"""
    
    ROLE_CHOICES = [
        ('admin', 'Admin — Full system access & configuration'),
        ('manager', 'Manager — Overall oversight (jobs, production, dispatch, reports)'),
        ('planner', 'Planner — Create & manage job cards, view analytics'),
        ('production_manager', 'Production Manager — Final approval and release'),
        ('production', 'Production Supervisor — Manage production entries & team'),
        ('graphics_designer', 'Graphics Designer — Manage plate request workflow'),
        ('operator', 'Machine Operator — Production entry only'),
        ('dispatch', 'Dispatch Coordinator — Dispatch approval & tracking'),
        ('qc', 'QC Inspector — Quality checks & approvals'),
        ('storekeeper', 'Store Keeper — Material & inventory management'),
        ('finance', 'Finance Viewer — Read-only analytics & reports'),
        ('supply_chain', 'Supply Chain — Manage supply chain dashboard & stock'),
        ('maintenance_engineer', 'Maintenance Engineer — Log faults, raise spares/service demand, track downtime'),
        ('viewer', 'Viewer — Read-only access to every page, full chat access'),
    ]
    
    user = models.OneToOneField(User, on_delete=models.CASCADE, related_name='profile')
    role = models.CharField(max_length=20, choices=ROLE_CHOICES, default='operator')
    department = models.ForeignKey(Department, on_delete=models.SET_NULL, null=True, blank=True, related_name='user_profiles')
    manager = models.ForeignKey(User, on_delete=models.SET_NULL, null=True, blank=True, related_name='subordinates_as_manager')
    supervisor = models.ForeignKey(User, on_delete=models.SET_NULL, null=True, blank=True, related_name='subordinates_as_supervisor')
    
    # Custom permissions for granular access control
    can_view_sku_master_review = models.BooleanField(
        default=False,
        help_text="Allow this user to view and manage SKU master review queue"
    )
    can_approve_sku_master = models.BooleanField(
        default=False,
        help_text="Allow this user to approve/reject SKUs in master review"
    )

    official_email = models.EmailField(
        blank=True,
        help_text="Company/official email for automated notifications (task assignments, "
                   "reminders, etc.). Falls back to the account's login email if left blank — "
                   "set this when a user's login email is personal rather than official."
    )

    created_at = models.DateTimeField(auto_now_add=True)

    # {"row1": [nav-key,...], "row2": [nav-key,...], "overflow": [nav-key,...]}
    # — which top-nav modules this user keeps in each pinned row vs. tucked
    # into "More", and in what order. Empty dict means "never customized, use
    # server default order". Legacy layouts saved before the two-row nav used
    # "pinned" instead of "row1" — read paths alias it (see
    # core.navigation._nav_layout_from_request).
    nav_layout = models.JSONField(default=dict, blank=True)

    def _has_permission(self, code):
        from core.permissions import user_has_permission
        return user_has_permission(self.user, code)

    def can_view_plate_queue(self):
        return self._has_permission('action.view_plate_queue')

    def can_create_plate_request(self):
        return self._has_permission('action.create_plate_request')

    def can_send_plate(self):
        return self._has_permission('action.send_plate')

    def can_receive_plate(self):
        return self._has_permission('action.receive_plate')

    def can_archive_plate(self):
        return self._has_permission('action.archive_plate')
    updated_at = models.DateTimeField(auto_now=True)
    
    class Meta:
        verbose_name = "User Profile"
        verbose_name_plural = "User Profiles"
    
    def __str__(self):
        return f"{self.user.username} — {self.get_role_display()}"
    
    @property
    def normalized_role(self):
        return (self.role or '').strip().lower()
    
    # Permission helpers
    def can_edit_jobcard(self):
        """Can create/edit job cards"""
        return self._has_permission('action.edit_jobcard')

    def can_view_jobcard(self):
        """Can view job card / SKU recipe reference pages (read-only, no edit rights required)."""
        return self._has_permission('action.view_jobcard')

    def can_view_production_records(self):
        """Can view the production/packing records ledger (read-only)."""
        return self._has_permission('action.view_production_records')

    def can_view_dispatch_records(self):
        """Can view the dispatch records ledger (read-only)."""
        return self._has_permission('action.view_dispatch_records')

    def can_approve_planning(self):
        """Can approve the planning queue."""
        return self._has_permission('action.approve_planning')

    def can_cancel_planning_job(self):
        """Can cancel a planning job the customer no longer needs."""
        return self._has_permission('action.cancel_planning_job')

    def can_edit_production(self):
        """Can log production data"""
        return self._has_permission('action.edit_production')

    def can_start_production(self):
        """Can move a released JobCard into production execution."""
        return self._has_permission('action.start_production')

    def can_approve_dispatch(self):
        """Can approve/edit dispatch"""
        return self._has_permission('action.approve_dispatch')

    def can_view_analytics(self):
        """Can view dashboard and analytics"""
        return self._has_permission('action.view_analytics')

    def can_manage_masters(self):
        """Can manage machines, operators, materials, departments"""
        return self._has_permission('action.manage_masters')

    def can_approve_qc(self):
        """Can perform QC checks"""
        return self._has_permission('action.approve_qc')

    def can_approve_pm(self):
        """Can perform production manager approval."""
        return self._has_permission('action.approve_pm')

    def can_view_planning_queue(self):
        return self._has_permission('action.view_planning_queue')

    def can_view_qc_queue(self):
        return self._has_permission('action.view_qc_queue')

    def can_view_pm_queue(self):
        return self._has_permission('action.view_pm_queue')

    def can_plan(self):
        """Can create, edit, and manage planning jobs (planner role)."""
        return self._has_permission('action.plan')

    def can_view_approval_queue(self):
        """Can access the approval queue page (view-only or with actions)."""
        return self._has_permission('action.view_approval_queue')

    def can_view_sku_master_review_queue(self):
        """Can view SKU master review queue - legacy per-user flag or soft-coded permission."""
        if self.can_view_sku_master_review:
            return True
        return self._has_permission('action.view_sku_master_review_queue')

    def can_approve_sku_master_review(self):
        """Can approve/reject SKUs in master review - legacy per-user flag or soft-coded permission."""
        if self.can_approve_sku_master:
            return True
        return self._has_permission('action.approve_sku_master_review')

    def can_manage_operators(self):
        """Can assign operators to shifts/jobs"""
        return self._has_permission('action.manage_operators')

    def can_archive_records(self):
        """Can archive and restore operational records"""
        return self._has_permission('action.archive_records')

    def can_view_job_summary(self):
        """Can view the Jobs Summary dashboard."""
        return self._has_permission('action.view_job_summary')

    def can_view_reports(self):
        """Can view financial/operational reports"""
        return self._has_permission('action.view_reports')

    def can_view_production_wip(self):
        """Can view the production work-in-progress board."""
        return self._has_permission('action.view_production_wip')

    def can_manage_production_wip_statuses(self):
        """Can add new WIP status columns to the production board."""
        return self._has_permission('action.manage_production_wip_statuses')

    def can_finalize_job_card(self):
        """Can manually close/reopen job cards stuck near completion."""
        return self._has_permission('action.finalize_job_card')

    def can_set_pass_override(self):
        """Can override a job's planned print pass count."""
        return self._has_permission('action.set_pass_override')

    def can_view_released_jobs(self):
        """Can view released jobs and request plate replacement."""
        return self._has_permission('action.view_released_jobs')


def notification_email(user):
    """The address automated notifications (task assignments/reminders, etc.)
    should use for this user — their official email if set, else their
    account's login email. Use this instead of `user.email` directly anywhere
    an automated notification is sent."""
    profile = getattr(user, 'profile', None)
    if profile and profile.official_email:
        return profile.official_email
    return user.email


# =========================
# EDIT OVERRIDE REQUESTS
# =========================

class EditOverrideRequest(models.Model):
    ENTITY_CHOICES = [
        ('production', 'Production'),
        ('dispatch', 'Dispatch'),
    ]
    STATUS_CHOICES = [
        ('pending', 'Pending Review'),
        ('approved', 'Approved'),
        ('rejected', 'Rejected'),
    ]

    entity_type = models.CharField(max_length=20, choices=ENTITY_CHOICES)
    record_id = models.PositiveIntegerField()
    record_label = models.CharField(max_length=200)
    requested_by = models.ForeignKey(
        User, on_delete=models.CASCADE, related_name='override_requests'
    )
    reason = models.TextField()
    status = models.CharField(max_length=20, choices=STATUS_CHOICES, default='pending')
    reviewed_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True, related_name='reviewed_overrides'
    )
    review_note = models.TextField(blank=True)
    created_at = models.DateTimeField(auto_now_add=True)
    reviewed_at = models.DateTimeField(null=True, blank=True)
    expires_at = models.DateTimeField(null=True, blank=True)
    # Set once the requester has actually used the approval to edit the record,
    # so it drops out of the "action needed" lists.
    consumed_at = models.DateTimeField(null=True, blank=True)

    class Meta:
        ordering = ['-created_at']
        indexes = [
            models.Index(fields=['entity_type', 'record_id', 'requested_by']),
            models.Index(fields=['status', 'created_at']),
        ]

    def __str__(self):
        return (
            f"{self.get_entity_type_display()} #{self.record_id}"
            f" — {self.get_status_display()} — {self.requested_by}"
        )

    @property
    def is_valid_for_edit(self):
        from django.utils import timezone as _tz
        return (
            self.status == 'approved'
            and self.consumed_at is None
            and self.expires_at is not None
            and self.expires_at > _tz.now()
        )


class PrintingCompletionRequest(models.Model):
    """A supervisor marked a printing entry "completed" although the job's printing is not finished by
    the rules in production.printing_completion (order quantity reached, every planned sheet used, or
    completed within tolerance). The completion waits here for the Production Manager: approved, the
    entry becomes completed and the job counts as Printing Completed; rejected, printing stays open."""

    STATUS_CHOICES = [
        ('pending', 'Pending Review'),
        ('approved', 'Approved'),
        ('rejected', 'Rejected'),
        ('withdrawn', 'Not needed (completed by rule)'),
    ]

    job_card = models.ForeignKey('JobCard', on_delete=models.CASCADE, related_name='printing_completion_requests')
    production = models.ForeignKey(
        'Production', on_delete=models.SET_NULL, null=True, blank=True, related_name='completion_requests',
        help_text='The printing entry the supervisor tried to mark completed.',
    )
    requested_by = models.ForeignKey(User, on_delete=models.SET_NULL, null=True, related_name='printing_completion_requests')
    reason = models.TextField()
    order_pcs = models.PositiveIntegerField(default=0)
    printed_pcs = models.PositiveIntegerField(default=0)
    shortfall_pcs = models.PositiveIntegerField(default=0)
    shortfall_pct = models.FloatField(default=0)
    status = models.CharField(max_length=20, choices=STATUS_CHOICES, default='pending', db_index=True)
    reviewed_by = models.ForeignKey(User, on_delete=models.SET_NULL, null=True, blank=True, related_name='printing_completions_reviewed')
    review_note = models.TextField(blank=True)
    created_at = models.DateTimeField(auto_now_add=True)
    reviewed_at = models.DateTimeField(null=True, blank=True)

    class Meta:
        ordering = ['-created_at']
        indexes = [models.Index(fields=['status', 'created_at'])]

    def __str__(self):
        return f"{self.job_card.job_card_no} printing completion — {self.get_status_display()}"


# =========================
# SHIFT CONFIG
# =========================

class ShiftConfig(models.Model):
    """Net available hours per shift per day of week (week-wise config)."""

    DAY_CHOICES = [
        (0, 'Monday'),
        (1, 'Tuesday'),
        (2, 'Wednesday'),
        (3, 'Thursday'),
        (4, 'Friday'),
        (5, 'Saturday'),
        (6, 'Sunday'),
    ]

    SHIFT_CHOICES = [
        ('A', 'Shift A'),
        ('B', 'Shift B'),
    ]

    day_of_week = models.IntegerField(choices=DAY_CHOICES)
    shift = models.CharField(max_length=1, choices=SHIFT_CHOICES)
    effective_from = models.DateField(null=True, blank=True)
    effective_to = models.DateField(null=True, blank=True)
    net_hours = models.FloatField(
        default=11.0,
        help_text="Net available production hours after breaks (e.g. 11 for 12hr shift - 60min break)"
    )

    class Meta:
        unique_together = ('day_of_week', 'shift', 'effective_from', 'effective_to')
        ordering = ['day_of_week', 'shift']

    def __str__(self):
        return f"{self.get_day_of_week_display()} — Shift {self.shift}: {self.net_hours}h"


class MachineWorkSchedule(models.Model):
    """Defines which machines are OFF on which day+shift (default: all machines work every day)."""

    DAY_CHOICES = ShiftConfig.DAY_CHOICES
    SHIFT_CHOICES = ShiftConfig.SHIFT_CHOICES

    machine = models.ForeignKey('Machine', on_delete=models.CASCADE, related_name='work_schedule')
    day_of_week = models.IntegerField(choices=DAY_CHOICES)
    shift = models.CharField(max_length=1, choices=SHIFT_CHOICES)
    effective_from = models.DateField(null=True, blank=True)
    effective_to = models.DateField(null=True, blank=True)
    is_working = models.BooleanField(
        default=False,
        help_text="Uncheck = machine is OFF on this day+shift (e.g. GTO off Friday, on Sunday)"
    )

    class Meta:
        unique_together = ('machine', 'day_of_week', 'shift', 'effective_from', 'effective_to')
        ordering = ['machine', 'day_of_week', 'shift']

    def __str__(self):
        status = 'Working' if self.is_working else 'OFF'
        return f"{self.machine.name} — {self.get_day_of_week_display()} Shift {self.shift}: {status}"


# =========================
# RULE-BASED NOTIFICATIONS
# =========================

class NotificationEvent(models.Model):
    code = models.CharField(max_length=80, unique=True, db_index=True)
    name = models.CharField(max_length=200)
    description = models.TextField(blank=True)
    module = models.CharField(max_length=100, blank=True)
    is_active = models.BooleanField(default=True)
    title_template = models.CharField(max_length=200, blank=True)
    message_template = models.TextField(blank=True)
    link_template = models.CharField(max_length=500, blank=True)
    created_at = models.DateTimeField(auto_now_add=True)

    def __str__(self):
        return f"{self.name} ({self.code})"


class NotificationRule(models.Model):
    PRIORITY_CHOICES = [
        ('low', 'Low'),
        ('medium', 'Medium'),
        ('high', 'High'),
    ]
    RECIPIENT_TYPE_CHOICES = [
        ('role', 'Role'),
        ('user', 'Specific User'),
        ('department', 'Department'),
        ('creator', 'Creator'),
        ('manager', 'Manager'),
        ('supervisor', 'Supervisor'),
        ('next_stage', 'Next Workflow Stage'),
    ]

    event = models.ForeignKey(NotificationEvent, on_delete=models.CASCADE, related_name='rules')
    enabled = models.BooleanField(default=True)
    recipient_type = models.CharField(
        max_length=50,
        choices=RECIPIENT_TYPE_CHOICES,
        default='role'
    )
    role = models.CharField(
        max_length=50,
        blank=True,
        null=True,
        choices=UserProfile.ROLE_CHOICES
    )
    user = models.ForeignKey(
        User,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='notification_rules'
    )
    department = models.ForeignKey(
        Department,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='notification_rules'
    )
    send_to_creator = models.BooleanField(default=False)
    send_to_manager = models.BooleanField(default=False)
    send_to_supervisor = models.BooleanField(default=False)
    send_to_next_stage = models.BooleanField(default=False)
    exclude_actor = models.BooleanField(default=True)
    priority = models.CharField(
        max_length=20,
        choices=PRIORITY_CHOICES,
        default='medium'
    )
    email_enabled = models.BooleanField(default=False)
    sms_enabled = models.BooleanField(default=False)
    in_app_enabled = models.BooleanField(default=True)
    created_at = models.DateTimeField(auto_now_add=True)

    def __str__(self):
        return f"Rule for {self.event.code} ({self.get_recipient_type_display()})"


class WorkflowTransition(models.Model):
    module = models.CharField(max_length=100)
    current_stage = models.CharField(max_length=100)
    action = models.CharField(max_length=100)
    next_stage = models.CharField(max_length=100)
    notify_role = models.CharField(max_length=50, blank=True)

    class Meta:
        unique_together = ('module', 'current_stage', 'action', 'next_stage')

    def __str__(self):
        return f"{self.module}: {self.current_stage} -> {self.action} -> {self.next_stage} (Notify: {self.notify_role})"


class NotificationRuleAuditLog(models.Model):
    rule = models.ForeignKey(
        NotificationRule,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='audit_logs'
    )
    changed_by = models.ForeignKey(
        User,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='notification_rule_audits'
    )
    action = models.CharField(max_length=50)  # 'create', 'update', 'delete'
    old_values = models.JSONField(default=dict, blank=True)
    new_values = models.JSONField(default=dict, blank=True)
    timestamp = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-timestamp']

    def __str__(self):
        return f"Rule {self.rule_id or 'Deleted'} {self.action} by {self.changed_by} at {self.timestamp}"


# =========================
# SOFT-CODED ACCESS CONTROL
# =========================

class Role(models.Model):
    """A soft-coded role. Seeded with the legacy UserProfile.ROLE_CHOICES slugs;
    admins can create additional custom roles from Settings."""

    slug = models.SlugField(max_length=30, unique=True)
    display_name = models.CharField(max_length=100)
    description = models.CharField(max_length=255, blank=True)
    is_system = models.BooleanField(
        default=False,
        help_text="Built-in role tied to legacy code paths — cannot be deleted."
    )
    permissions = models.ManyToManyField('Permission', blank=True, related_name='roles')
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['display_name']

    def __str__(self):
        return self.display_name


class Permission(models.Model):
    """A single togglable access right (e.g. a nav module) shown in the
    Roles & Permissions checklist, grouped by category."""

    code = models.CharField(max_length=100, unique=True, db_index=True)
    name = models.CharField(max_length=150)
    description = models.CharField(max_length=255, blank=True)
    category = models.CharField(max_length=100, default='General')
    is_active = models.BooleanField(default=True)

    class Meta:
        ordering = ['category', 'name']

    def __str__(self):
        return f"{self.name} ({self.code})"


class UserPermissionOverride(models.Model):
    """Per-user exception on top of their role: grant an extra right, or
    revoke one the role would otherwise give them."""

    user = models.ForeignKey(User, on_delete=models.CASCADE, related_name='permission_overrides')
    permission = models.ForeignKey(Permission, on_delete=models.CASCADE, related_name='user_overrides')
    granted = models.BooleanField(default=True)
    created_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True, related_name='+'
    )
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        unique_together = ('user', 'permission')
        ordering = ['user__username']

    def __str__(self):
        verb = 'Grant' if self.granted else 'Revoke'
        return f"{verb} {self.permission.code} for {self.user.username}"


class AccessControlAuditLog(models.Model):
    TARGET_CHOICES = [
        ('role', 'Role'),
        ('user_override', 'User Override'),
    ]

    changed_by = models.ForeignKey(
        User, on_delete=models.SET_NULL, null=True, blank=True, related_name='access_control_audits'
    )
    action = models.CharField(max_length=50)  # 'create', 'update', 'delete'
    target_type = models.CharField(max_length=20, choices=TARGET_CHOICES)
    target_label = models.CharField(max_length=200)
    old_values = models.JSONField(default=dict, blank=True)
    new_values = models.JSONField(default=dict, blank=True)
    timestamp = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-timestamp']

    def __str__(self):
        return f"{self.target_label} {self.action} by {self.changed_by} at {self.timestamp}"


class PasswordResetRequest(models.Model):
    username_or_email = models.CharField(max_length=254)
    created_at = models.DateTimeField(auto_now_add=True)
    resolved = models.BooleanField(default=False)
    resolved_at = models.DateTimeField(null=True, blank=True)

    class Meta:
        ordering = ['-created_at']

    def __str__(self):
        return f"Reset request for {self.username_or_email} at {self.created_at}"


class EmailSettings(models.Model):
    """Singleton row holding the Gmail SMTP sender credentials, editable from
    Settings so a superuser never has to touch server environment variables.
    Read at send-time by core.email_backend.DynamicGmailEmailBackend."""

    gmail_address = models.EmailField(blank=True)
    gmail_app_password = models.CharField(max_length=32, blank=True)
    updated_at = models.DateTimeField(auto_now=True)
    updated_by = models.ForeignKey(User, on_delete=models.SET_NULL, null=True, blank=True)

    class Meta:
        verbose_name = 'Email Settings'
        verbose_name_plural = 'Email Settings'

    def __str__(self):
        return self.gmail_address or 'Email Settings (not configured)'

    @classmethod
    def get_solo(cls):
        obj, _ = cls.objects.get_or_create(pk=1)
        return obj


class AISettings(models.Model):
    """Singleton row controlling the local LLM AI features (bot report
    summaries, chat AI assistant), editable from Settings so a superuser
    never has to touch server environment variables or restart the server.
    Read at call-time by core.llm.client.call_chat() — this DB row wins over
    the LLM_ENABLED env var, matching the EmailSettings/DynamicGmailEmailBackend
    pattern (DB overrides env, env is the fallback for servers set up before
    this UI existed)."""

    ai_enabled = models.BooleanField(
        default=True,
        help_text="Master switch for every AI feature. Turning this off disables AI "
                  "everywhere immediately — bot summaries, chat assistant — no restart needed.",
    )
    bot_summaries_enabled = models.BooleanField(
        default=True,
        help_text="Allow bot report emails to include an AI-written summary paragraph, "
                  "for bots that also have their own 'Use AI Summary' option turned on.",
    )
    chat_assistant_enabled = models.BooleanField(
        default=True,
        help_text="Allow the AI Assistant chat bot to reply to messages at all. Turning "
                  "this off makes it stop responding entirely, rather than replying with "
                  "unphrased raw data.",
    )
    updated_at = models.DateTimeField(auto_now=True)
    updated_by = models.ForeignKey(User, on_delete=models.SET_NULL, null=True, blank=True, related_name='+')

    # Written by core.llm.client.call_chat() on every attempt — a dead LLM
    # endpoint (wrong host, server down) otherwise fails silently: every
    # caller treats it as best-effort and just omits the AI content, so
    # nothing ever surfaces the outage anywhere. This is what the Settings
    # page reads to show "last worked X ago" / "last failed X ago, <error>"
    # instead of an admin only noticing by accident.
    last_success_at = models.DateTimeField(null=True, blank=True)
    last_error_at = models.DateTimeField(null=True, blank=True)
    last_error_message = models.CharField(max_length=500, blank=True)

    class Meta:
        verbose_name = 'AI Settings'
        verbose_name_plural = 'AI Settings'

    def __str__(self):
        return 'AI Settings'

    @classmethod
    def get_solo(cls):
        obj, _ = cls.objects.get_or_create(pk=1)
        return obj