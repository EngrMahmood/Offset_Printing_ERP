"""Needed-by date on item requests, and separate maintenance / production services."""
from django.db import migrations, models


def split_service_types(apps, schema_editor):
    RequestType = apps.get_model('supply_chain', 'ItemRequestType')
    service = RequestType.objects.filter(code='SRV').first()
    if service is not None and service.name == 'Service' \
            and not RequestType.objects.filter(name='Maintenance Service').exists():
        service.name = 'Maintenance Service'
        service.save(update_fields=['name'])
    if not RequestType.objects.filter(code='PSRV').exists() \
            and not RequestType.objects.filter(name='Production Service').exists():
        RequestType.objects.create(code='PSRV', name='Production Service', is_active=True)


class Migration(migrations.Migration):

    dependencies = [('supply_chain', '0014_backfill_sku_type')]

    operations = [
        migrations.AddField('itemrequest', 'needed_by', models.DateField(blank=True, null=True, verbose_name='Needed By')),
        migrations.RunPython(split_service_types, migrations.RunPython.noop),
    ]
