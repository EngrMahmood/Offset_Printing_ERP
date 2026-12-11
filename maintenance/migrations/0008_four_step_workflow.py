"""The four-step workflow: Open, In progress, Waiting, Done, then Approved.

Existing tickets are mapped onto the new statuses and marked as never blocking
production planning, so old unfinished tickets cannot empty the plan.
"""
import django.db.models.deletion
from django.conf import settings
from django.db import migrations, models

STATUS_MAP = {
    'PENDING_APPROVAL': 'OPEN', 'REPORTED': 'OPEN', 'DIAGNOSED': 'OPEN',
    'AWAITING_PARTS': 'WAITING', 'AWAITING_VENDOR': 'WAITING',
    'COMPLETED': 'DONE', 'VERIFIED': 'APPROVED', 'CLOSED': 'APPROVED', 'REJECTED': 'CANCELLED',
}


def forwards(apps, schema_editor):
    Record = apps.get_model('maintenance', 'MaintenanceRecord')
    Record.objects.update(blocks_planning=False)
    Record.objects.filter(status='AWAITING_PARTS').update(waiting_for='PARTS')
    Record.objects.filter(status='AWAITING_VENDOR').update(waiting_for='VENDOR')
    for old, new in STATUS_MAP.items():
        Record.objects.filter(status=old).update(status=new)


USER = settings.AUTH_USER_MODEL


def user_fk(related_name):
    return models.ForeignKey(blank=True, null=True, on_delete=django.db.models.deletion.SET_NULL,
                             related_name=related_name, to=USER)


class Migration(migrations.Migration):

    dependencies = [
        migrations.swappable_dependency(USER),
        ('maintenance', '0007_downtime_phases'),
    ]

    operations = [
        migrations.RenameField('maintenancerecord', 'verified_by', 'approved_by'),
        migrations.RenameField('maintenancerecord', 'verified_at', 'approved_at'),
        migrations.AlterField('maintenancerecord', 'approved_by', user_fk('maintenance_records_approved')),
        migrations.AddField('maintenancerecord', 'done_by', user_fk('maintenance_records_done')),
        migrations.AddField('maintenancerecord', 'waiting_for', models.CharField(blank=True, default='', max_length=10)),
        migrations.AddField('maintenancerecord', 'expected_back_at', models.DateTimeField(blank=True, null=True)),
        migrations.AddField('maintenancerecord', 'blocks_planning', models.BooleanField(default=True)),
        migrations.AddField('maintenancerecord', 'archived_at', models.DateTimeField(blank=True, db_index=True, null=True)),
        migrations.AddField('preventivemaintenanceplan', 'duration_hours',
                            models.DecimalField(decimal_places=1, default=0, max_digits=4)),
        migrations.AddField('preventivemaintenanceplan', 'shift', models.CharField(blank=True, default='', max_length=1)),
        migrations.AddField('preventivemaintenanceplan', 'archived_at', models.DateTimeField(blank=True, null=True)),
        migrations.AddField('machinedowntime', 'archived_at', models.DateTimeField(blank=True, null=True)),
        migrations.RunPython(forwards, migrations.RunPython.noop),
    ]
