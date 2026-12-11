from datetime import timedelta
from io import StringIO

from django.core.management import call_command
from django.urls import reverse
from django.utils import timezone

from core.models import Permission, Role
from maintenance.models import FaultCategory, MachineDowntime, MaintenanceActivityLog, MaintenanceSparePart
from maintenance.reporting import build_report
from maintenance import workflow
from supply_chain.models import ItemRequest, ItemRequestType

from .base import MaintenanceTestCase


class ReportTests(MaintenanceTestCase):
    def setUp(self):
        super().setUp()
        self.today = timezone.localdate()

    def breakdown(self, machine=None, hours=2, days_ago=3, status='APPROVED', category=None):
        record = self.make_record(machine=machine, status=status, maintenance_type='BREAKDOWN', stopped=True)
        MaintenanceRecord_update = type(record).objects.filter(pk=record.pk)
        MaintenanceRecord_update.update(reported_date=self.today - timedelta(days=days_ago))
        interval = MachineDowntime.objects.filter(record=record).get()
        start = timezone.now() - timedelta(days=days_ago)
        interval.start_at, interval.end_at = start, start + timedelta(hours=hours)
        interval.save()
        if category:
            record.fault_types.add(category)
        return record

    def test_downtime_hours_mttr_and_breakdown_counts(self):
        self.breakdown(hours=2)
        self.breakdown(machine=self.other_machine, hours=4)
        report = build_report(self.today - timedelta(days=30), self.today)
        self.assertEqual(report['breakdown_tickets'], 2)
        self.assertEqual(report['total_downtime_hours'], 6.0)
        self.assertAlmostEqual(report['overall_mttr_minutes'], 180.0, places=0)
        names = {row['machine']: row for row in report['by_machine']}
        self.assertEqual(names['SM74-A']['downtime_hours'], 2.0)

    def test_date_range_excludes_older_tickets(self):
        self.breakdown(days_ago=60)
        report = build_report(self.today - timedelta(days=30), self.today)
        self.assertEqual(report['total_tickets'], 0)

    def test_cancelled_tickets_are_excluded(self):
        self.make_record(status='CANCELLED')
        self.assertEqual(build_report(self.today - timedelta(days=1), self.today)['total_tickets'], 0)

    def test_ongoing_downtime_is_counted_and_flagged_but_not_in_mttr(self):
        record = self.make_record(status='IN_PROGRESS', maintenance_type='BREAKDOWN', stopped=True)
        MachineDowntime.objects.filter(record=record).update(start_at=timezone.now() - timedelta(hours=5))
        report = build_report(self.today - timedelta(days=1), self.today)
        row = report['by_machine'][0]
        self.assertTrue(row['ongoing'])
        self.assertGreaterEqual(row['downtime_hours'], 4.9)
        self.assertIsNone(report['overall_mttr_minutes'])

    def test_repeat_faults_need_two_tickets_with_the_same_category(self):
        category = FaultCategory.objects.create(name='Feeder-test')
        self.breakdown(category=category)
        self.breakdown(category=category, hours=1)
        self.breakdown(machine=self.other_machine, category=category)
        report = build_report(self.today - timedelta(days=30), self.today)
        self.assertEqual([(r['machine__name'], r['n']) for r in report['repeat_faults']], [('SM74-A', 2)])

    def test_repair_and_waiting_time_come_from_status_history(self):
        record = self.make_record()
        base = timezone.now() - timedelta(hours=10)
        for status, hours in (('IN_PROGRESS', 0), ('WAITING', 3), ('IN_PROGRESS', 7)):
            log = MaintenanceActivityLog.objects.create(record=record, action='Status changed', to_status=status)
            MaintenanceActivityLog.objects.filter(pk=log.pk).update(created_at=base + timedelta(hours=hours))
        report = build_report(self.today - timedelta(days=1), self.today)
        self.assertEqual(report['waiting_hours'], 4.0)
        self.assertEqual(report['repair_hours'], 6.0)       # 0-3h, then 7h-now (3h)

    def test_pm_compliance(self):
        from maintenance.models import PreventiveMaintenancePlan
        from maintenance.services import generate_due_pm_records

        for index in range(2):
            PreventiveMaintenancePlan.objects.create(
                machine=self.machine, title=f'Plan {index}', interval_type='DAYS', interval_value=7, next_due_at=self.today,
            )
        records = generate_due_pm_records(actor=self.manager)['created']
        type(records[0]).objects.filter(pk=records[0].pk).update(status='APPROVED')
        report = build_report(self.today - timedelta(days=1), self.today)
        self.assertEqual((report['pm_total'], report['pm_done'], report['pm_compliance_pct']), (2, 1, 50.0))

    def test_report_page_renders_for_staff_and_filters_by_date(self):
        self.breakdown(days_ago=2)
        self.client.force_login(self.engineer)
        url = reverse('maintenance:reports')
        self.assertContains(self.client.get(url), 'SM74-A')
        old = (self.today - timedelta(days=400)).isoformat()
        response = self.client.get(url, {'date_from': old, 'date_to': (self.today - timedelta(days=300)).isoformat()})
        self.assertEqual(response.context['by_machine'], [])      # the name stays in the machine filter


class ItemRequestAccessTests(MaintenanceTestCase):
    def test_every_role_including_custom_ones_can_access_item_requests(self):
        Role.objects.create(slug='custom-tester', display_name='Custom tester')
        call_command('seed_access_control', stdout=StringIO())
        permission = Permission.objects.get(code='nav.item_request')
        missing = [role.slug for role in Role.objects.all() if not role.permissions.filter(pk=permission.pk).exists()]
        self.assertEqual(missing, [])
        self.assertTrue(Role.objects.get(slug='maintenance_engineer').permissions.filter(pk=permission.pk).exists())
        self.assertTrue(Role.objects.get(slug='viewer').permissions.filter(pk=permission.pk).exists())


class SchedulerTests(MaintenanceTestCase):
    def test_run_once_generates_due_tickets_and_is_idempotent(self):
        from maintenance.models import PreventiveMaintenancePlan
        from maintenance.scheduler import run_once

        self.manager.is_superuser = True
        self.manager.save()
        PreventiveMaintenancePlan.objects.create(
            machine=self.machine, title='Sched', interval_type='DAYS', interval_value=7, next_due_at=timezone.localdate(),
        )
        self.assertEqual(len(run_once()['created']), 1)
        self.assertEqual(len(run_once()['created']), 0)
