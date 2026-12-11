from datetime import timedelta

from django.conf import settings
from django.db import models
from django.utils import timezone

TRIAGE_OVERDUE_AFTER = timedelta(hours=24)
IN_PROGRESS_STALE_AFTER = timedelta(hours=24)


class FaultCategory(models.Model):
    name = models.CharField(max_length=50, unique=True)
    is_active = models.BooleanField(default=True, db_index=True)

    class Meta:
        ordering = ['name']

    def __str__(self):
        return self.name


class LiveManager(models.Manager):
    """Rows archived at go-live stay in the database but no screen, report or export sees them."""

    def get_queryset(self):
        return super().get_queryset().filter(archived_at__isnull=True)


class LiveLineManager(models.Manager):
    """Part and service lines of archived tickets are hidden with their ticket."""

    def get_queryset(self):
        return super().get_queryset().filter(record__archived_at__isnull=True)


class MaintenanceRecord(models.Model):
    objects = LiveManager()
    all_objects = models.Manager()

    MAINTENANCE_TYPE_CHOICES = [
        ('PREVENTIVE', 'Preventive'),
        ('CORRECTIVE', 'Corrective'),
        ('BREAKDOWN', 'Breakdown'),
        ('IMPROVEMENT', 'Improvement'),
    ]
    EXECUTION_TYPE_CHOICES = [
        ('IN_HOUSE', 'In-house'),
        ('OUTSOURCE', 'Outside'),
        ('BOTH', 'In-house and outside'),
    ]
    PRIORITY_CHOICES = [
        ('LOW', 'Low'),
        ('MEDIUM', 'Medium'),
        ('MAJOR', 'Major'),
        ('CRITICAL', 'Critical'),
    ]
    STATUS_CHOICES = [
        ('OPEN', 'Open'),
        ('IN_PROGRESS', 'In progress'),
        ('WAITING', 'Waiting'),
        ('DONE', 'Done - awaiting approval'),
        ('APPROVED', 'Approved'),
        ('CANCELLED', 'Cancelled'),
    ]
    # Work still to be done. A DONE job is finished as far as the machine is concerned:
    # approval never holds up downtime or planning.
    OPEN_STATUSES = {'OPEN', 'IN_PROGRESS', 'WAITING'}
    FINISHED_STATUSES = {'DONE', 'APPROVED'}
    WAITING_FOR_CHOICES = [('', ''), ('PARTS', 'Spare parts'), ('VENDOR', 'Outside work')]

    record_no = models.CharField(max_length=30, unique=True, blank=True, null=True, verbose_name='Record No.')
    machine = models.ForeignKey('core.Machine', on_delete=models.PROTECT, related_name='maintenance_records')
    reported_date = models.DateField()
    reported_by = models.ForeignKey(
        settings.AUTH_USER_MODEL, on_delete=models.PROTECT, related_name='maintenance_records_reported',
    )
    fault_types = models.ManyToManyField(FaultCategory, related_name='maintenance_records', blank=True)
    maintenance_type = models.CharField(max_length=20, choices=MAINTENANCE_TYPE_CHOICES, blank=True, default='')
    execution_type = models.CharField(max_length=20, choices=EXECUTION_TYPE_CHOICES, default='IN_HOUSE')
    priority = models.CharField(max_length=20, choices=PRIORITY_CHOICES, default='MEDIUM')
    fault_description = models.TextField()
    proposed_solution = models.TextField(blank=True)
    spare_parts_needed = models.BooleanField(default=False)
    repair_needed = models.BooleanField(default=False)
    repair_details = models.TextField(blank=True)
    status = models.CharField(max_length=20, choices=STATUS_CHOICES, default='OPEN', db_index=True)
    waiting_for = models.CharField(max_length=10, choices=WAITING_FOR_CHOICES, blank=True, default='')
    expected_back_at = models.DateTimeField(
        null=True, blank=True, help_text='When a stopped machine is expected to run again. Planning stays blocked until Done.',
    )
    blocks_planning = models.BooleanField(
        default=True, help_text='Switched off for tickets that existed before the new workflow, so old data never blocks planning.',
    )
    assigned_to = models.ForeignKey(
        settings.AUTH_USER_MODEL, on_delete=models.SET_NULL, null=True, blank=True,
        related_name='maintenance_records_assigned',
    )
    work_start_at = models.DateTimeField(null=True, blank=True)
    work_end_at = models.DateTimeField(null=True, blank=True)
    labour_hours = models.DecimalField(max_digits=8, decimal_places=2, default=0)
    remarks = models.TextField(blank=True)
    machine_stopped = models.BooleanField(
        default=False,
        help_text='The machine cannot run because of this fault. Drives downtime: it stays open until a '
                  'verified repair (or confirmed restoration) and is never closed while another stopped ticket remains.',
    )
    root_cause = models.TextField(blank=True, help_text='Diagnosis / root cause. Required before completing the repair.')
    repair_action = models.TextField(blank=True, help_text='What was actually done. Required before completing the repair.')
    TEST_RESULT_CHOICES = [('', 'Not tested'), ('PASS', 'Passed'), ('FAIL', 'Failed')]
    test_result = models.CharField(max_length=10, choices=TEST_RESULT_CHOICES, blank=True, default='')
    done_by = models.ForeignKey(
        settings.AUTH_USER_MODEL, on_delete=models.SET_NULL, null=True, blank=True,
        related_name='maintenance_records_done',
    )
    approved_by = models.ForeignKey(
        settings.AUTH_USER_MODEL, on_delete=models.SET_NULL, null=True, blank=True,
        related_name='maintenance_records_approved',
    )
    approved_at = models.DateTimeField(null=True, blank=True)
    archived_at = models.DateTimeField(null=True, blank=True, db_index=True)
    pm_plan = models.ForeignKey(
        'PreventiveMaintenancePlan', on_delete=models.SET_NULL, null=True, blank=True, related_name='generated_records',
        help_text='The preventive plan occurrence that generated this ticket.',
    )
    pm_due_key = models.CharField(
        max_length=40, blank=True,
        help_text='Which due occurrence of the plan this ticket covers (a date, or "imp:<count>"). '
                  'Unique per plan, so a plan can never raise two tickets for one occurrence.',
    )
    is_active = models.BooleanField(default=True, db_index=True)
    deleted_by = models.ForeignKey(
        settings.AUTH_USER_MODEL, on_delete=models.SET_NULL, null=True, blank=True,
        related_name='maintenance_records_deleted',
    )
    deleted_at = models.DateTimeField(null=True, blank=True)
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['-reported_date', '-id']
        constraints = [
            models.UniqueConstraint(
                fields=['pm_plan', 'pm_due_key'], condition=~models.Q(pm_due_key=''),
                name='maintenance_unique_pm_occurrence',
            ),
        ]

    def __str__(self):
        return self.record_no or f'Maintenance #{self.pk}'

    @property
    def spares_cost(self):
        total = 0
        for line in self.spare_parts.select_related('item_request__procurement').all():
            procurement = getattr(line.item_request, 'procurement', None) if line.item_request_id else None
            if procurement and procurement.unit_price and procurement.received_qty:
                total += procurement.unit_price * procurement.received_qty
        return total

    @property
    def service_cost(self):
        total = 0
        for job in self.service_jobs.select_related('item_request__procurement').all():
            procurement = getattr(job.item_request, 'procurement', None) if job.item_request_id else None
            if procurement and procurement.unit_price and procurement.received_qty:
                total += procurement.unit_price * procurement.received_qty
        return total

    @property
    def labour_cost(self):
        from django.conf import settings as django_settings

        rate = getattr(django_settings, 'MAINTENANCE_LABOUR_HOURLY_RATE', 500)
        return (self.labour_hours or 0) * rate

    @property
    def total_cost(self):
        return self.spares_cost + self.service_cost + self.labour_cost

    @property
    def is_triage_overdue(self):
        return self.status == 'OPEN' and timezone.now() - self.created_at > TRIAGE_OVERDUE_AFTER

    @property
    def is_stale_in_progress(self):
        return (
            self.status == 'IN_PROGRESS' and self.work_start_at is not None
            and timezone.now() - self.work_start_at > IN_PROGRESS_STALE_AFTER
        )


class MaintenanceSparePart(models.Model):
    objects = LiveLineManager()
    all_objects = models.Manager()
    record = models.ForeignKey(MaintenanceRecord, on_delete=models.CASCADE, related_name='spare_parts')
    description = models.CharField(max_length=255)
    quantity = models.DecimalField(max_digits=12, decimal_places=2)
    uom = models.CharField(max_length=30, blank=True)
    existing_sku = models.ForeignKey(
        'supply_chain.RawMaterialSku', on_delete=models.SET_NULL, null=True, blank=True,
        related_name='maintenance_spare_lines',
    )
    item_request = models.ForeignKey(
        'supply_chain.ItemRequest', on_delete=models.SET_NULL, null=True, blank=True,
        related_name='maintenance_spare_lines',
    )
    created_at = models.DateTimeField(auto_now_add=True)

    def __str__(self):
        return f'{self.description} x{self.quantity}'


class MaintenanceServiceJob(models.Model):
    objects = LiveLineManager()
    all_objects = models.Manager()
    record = models.ForeignKey(MaintenanceRecord, on_delete=models.CASCADE, related_name='service_jobs')
    vendor = models.CharField(max_length=150, blank=True)
    scope = models.TextField()
    item_request = models.ForeignKey(
        'supply_chain.ItemRequest', on_delete=models.SET_NULL, null=True, blank=True,
        related_name='maintenance_service_jobs',
    )
    sent_out_date = models.DateField(null=True, blank=True)
    returned_date = models.DateField(null=True, blank=True)
    created_at = models.DateTimeField(auto_now_add=True)

    def __str__(self):
        return f'Service job for {self.record}'


class MachineDowntime(models.Model):
    objects = LiveManager()
    all_objects = models.Manager()
    archived_at = models.DateTimeField(null=True, blank=True)

    REASON_CHOICES = [
        ('BREAKDOWN', 'Breakdown'),
        ('PLANNED_PM', 'Planned PM'),
        ('IMPROVEMENT', 'Improvement'),
        ('AWAITING_PART', 'Awaiting Part'),
        ('AWAITING_VENDOR', 'Awaiting Vendor'),
        ('OTHER', 'Other'),
    ]

    machine = models.ForeignKey('core.Machine', on_delete=models.PROTECT, related_name='downtime_intervals')
    record = models.ForeignKey(
        MaintenanceRecord, on_delete=models.SET_NULL, null=True, blank=True, related_name='downtime_intervals',
    )
    start_at = models.DateTimeField()
    end_at = models.DateTimeField(null=True, blank=True)
    reason = models.CharField(max_length=20, choices=REASON_CHOICES, default='BREAKDOWN')
    scheduled_minutes_lost = models.PositiveIntegerField(default=0)
    closed_by = models.ForeignKey(
        settings.AUTH_USER_MODEL, on_delete=models.SET_NULL, null=True, blank=True, related_name='+',
    )
    closed_reason = models.CharField(max_length=255, blank=True)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-start_at']

    def __str__(self):
        return f'{self.machine} down from {self.start_at}'


class DowntimePhase(models.Model):
    """One stretch of a downtime interval spent in a single process step.

    A stopped machine moves through steps - waiting for maintenance to respond,
    repair, waiting for spare parts, waiting for an outside vendor, testing - and
    each step has a different owner. Recording the steps lets the business ask
    "how many days did we lose waiting for procurement?" instead of just "how long
    was the machine down?". Phases are written by the workflow as the ticket moves
    and never edited by hand.
    """

    WAIT_RESPONSE = 'WAIT_RESPONSE'
    WAIT_START = 'WAIT_START'
    REPAIR = 'REPAIR'
    WAIT_PARTS = 'WAIT_PARTS'
    WAIT_VENDOR = 'WAIT_VENDOR'
    TESTING = 'TESTING'
    UNTRACKED = 'UNTRACKED'
    CATEGORY_CHOICES = [
        (WAIT_RESPONSE, 'Waiting for maintenance to respond'),
        (WAIT_START, 'Diagnosed - waiting to start repair'),
        (REPAIR, 'Repair in progress'),
        (WAIT_PARTS, 'Waiting for spare parts'),
        (WAIT_VENDOR, 'Waiting for outside vendor'),
        (TESTING, 'Testing & verification'),
        (UNTRACKED, 'Before step tracking'),
    ]

    downtime = models.ForeignKey(MachineDowntime, on_delete=models.CASCADE, related_name='phases')
    record = models.ForeignKey(
        'MaintenanceRecord', on_delete=models.SET_NULL, null=True, blank=True, related_name='downtime_phases',
        help_text='The ticket that owned the downtime during this phase.',
    )
    category = models.CharField(max_length=20, choices=CATEGORY_CHOICES)
    started_at = models.DateTimeField()
    ended_at = models.DateTimeField(null=True, blank=True)

    class Meta:
        ordering = ['started_at', 'id']
        indexes = [models.Index(fields=['category', 'started_at'])]

    def __str__(self):
        return f'{self.get_category_display()} ({self.started_at:%d %b %H:%M})'

    @property
    def is_open(self):
        return self.ended_at is None


class MaintenanceApproval(models.Model):
    ACTION_CHOICES = [
        ('SUBMIT', 'Submitted'),
        ('APPROVE', 'Approved'),
        ('REJECT', 'Rejected'),
        ('DELETE', 'Deleted'),
    ]

    record = models.ForeignKey(MaintenanceRecord, on_delete=models.CASCADE, related_name='approvals')
    actor = models.ForeignKey(settings.AUTH_USER_MODEL, on_delete=models.SET_NULL, null=True)
    action = models.CharField(max_length=20, choices=ACTION_CHOICES)
    comment = models.TextField(blank=True)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-created_at']

    def __str__(self):
        return f'{self.record} — {self.get_action_display()}'


class PreventiveMaintenancePlan(models.Model):
    objects = LiveManager()
    all_objects = models.Manager()

    INTERVAL_TYPE_CHOICES = [
        ('DAYS', 'Days'),
        ('IMPRESSIONS', 'Impressions'),
    ]

    machine = models.ForeignKey('core.Machine', on_delete=models.CASCADE, related_name='pm_plans')
    title = models.CharField(max_length=150)
    interval_type = models.CharField(max_length=20, choices=INTERVAL_TYPE_CHOICES, default='DAYS')
    interval_value = models.PositiveIntegerField(help_text='Days between services, or impressions between services.')
    last_done_at = models.DateField(null=True, blank=True)
    next_due_at = models.DateField(null=True, blank=True)
    duration_hours = models.DecimalField(
        max_digits=4, decimal_places=1, default=0,
        help_text='Hours the service takes. Planning loses only these hours on the due date. 0 = the whole shift.',
    )
    shift = models.CharField(
        max_length=1, blank=True, default='', choices=[('', 'As in plan settings'), ('D', 'Day shift'), ('N', 'Night shift')],
    )
    archived_at = models.DateTimeField(null=True, blank=True)
    next_due_impressions = models.PositiveIntegerField(
        null=True, blank=True,
        help_text='Cumulative impressions (from Production entries) at which the next service is due.',
    )
    instructions = models.TextField(blank=True, help_text='Shown on every ticket this plan raises.')
    checklist = models.TextField(
        blank=True,
        help_text='One check per line. Each ticket gets its own copy to tick off and record findings against. '
                  'Must be approved for the machine type by the responsible maintenance/HSE team.',
    )
    assigned_to = models.ForeignKey(
        settings.AUTH_USER_MODEL, on_delete=models.SET_NULL, null=True, blank=True, related_name='+',
        help_text='Technician or engineer responsible for this plan.',
    )
    is_active = models.BooleanField(default=True, db_index=True)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['machine', 'title']

    def __str__(self):
        return f'{self.title} ({self.machine})'


class MaintenanceAttachment(models.Model):
    record = models.ForeignKey(MaintenanceRecord, on_delete=models.CASCADE, related_name='attachments')
    file = models.FileField(upload_to='maintenance/attachments/%Y/%m/')
    caption = models.CharField(max_length=255, blank=True)
    uploaded_by = models.ForeignKey(settings.AUTH_USER_MODEL, on_delete=models.SET_NULL, null=True)
    uploaded_at = models.DateTimeField(auto_now_add=True)

    def __str__(self):
        return self.caption or self.file.name


class MaintenanceActivityLog(models.Model):
    record = models.ForeignKey(MaintenanceRecord, on_delete=models.CASCADE, related_name='activity_log')
    actor = models.ForeignKey(settings.AUTH_USER_MODEL, on_delete=models.SET_NULL, null=True)
    action = models.CharField(max_length=255)
    from_status = models.CharField(max_length=20, blank=True)
    to_status = models.CharField(max_length=20, blank=True)
    note = models.TextField(blank=True)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-created_at']

    def __str__(self):
        return f'{self.record} — {self.action}'


class MaintenanceChecklistItem(models.Model):
    """One check on a specific ticket, copied from the PM plan when the ticket is
    raised so the audit trail keeps what was actually checked and found."""

    record = models.ForeignKey(MaintenanceRecord, on_delete=models.CASCADE, related_name='checklist_items')
    position = models.PositiveIntegerField(default=0)
    text = models.CharField(max_length=255)
    is_done = models.BooleanField(default=False)
    finding = models.TextField(blank=True)
    done_by = models.ForeignKey(settings.AUTH_USER_MODEL, on_delete=models.SET_NULL, null=True, blank=True, related_name='+')
    done_at = models.DateTimeField(null=True, blank=True)

    class Meta:
        ordering = ['position', 'id']

    def __str__(self):
        return self.text
