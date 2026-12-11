from io import StringIO

from django.core.management import call_command
from django.core.management.base import CommandError
from django.urls import reverse
from django.utils import timezone

from maintenance.models import (
    MachineDowntime, MaintenanceRecord, MaintenanceSparePart, PreventiveMaintenancePlan,
)

from .base import MaintenanceTestCase, make_user


class GoLiveTests(MaintenanceTestCase):
    def setUp(self):
        super().setUp()
        self.old = self.make_record(stopped=True)
        MaintenanceSparePart.objects.create(record=self.old, description='Belt', quantity=1, uom='pcs')
        PreventiveMaintenancePlan.objects.create(
            machine=self.machine, title='Daily', interval_value=1, next_due_at=timezone.localdate())
        self.flexo = make_user('Flexo', 'storekeeper', with_module_access=False)

    def run_command(self, *args):
        out = StringIO()
        call_command('maintenance_golive', *args, stdout=out, stderr=StringIO())
        return out.getvalue()

    def test_dry_run_changes_nothing(self):
        output = self.run_command('--requests-user', 'flexo')
        self.assertIn('Tickets to hide: 1', output)
        self.assertEqual(MaintenanceRecord.objects.count(), 1)
        self.assertEqual(self.open_downtimes().count(), 1)

    def test_unknown_user_stops_before_any_change(self):
        with self.assertRaises(CommandError):
            self.run_command('--apply', '--requests-user', 'nobody')
        self.assertEqual(MaintenanceRecord.objects.count(), 1)

    def test_apply_hides_everything_but_keeps_it(self):
        self.run_command('--apply', '--requests-user', 'flexo')
        for model in (MaintenanceRecord, MachineDowntime, PreventiveMaintenancePlan, MaintenanceSparePart):
            self.assertEqual(model.objects.count(), 0, model.__name__)
            self.assertEqual(model.all_objects.count(), 1, model.__name__)
        self.assertFalse(MachineDowntime.all_objects.filter(end_at__isnull=True).exists())
        self.client.force_login(self.flexo)
        self.assertEqual(self.client.get(reverse('maintenance:requests')).status_code, 200)
        self.assertEqual(self.client.get(reverse('maintenance:dashboard')).status_code, 403)
        self.run_command('--apply')                      # safe to repeat
