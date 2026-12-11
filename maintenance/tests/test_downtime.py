"""One stoppage is counted once, ends at Done and is handed on when another ticket still holds the machine."""
from maintenance import workflow
from maintenance.models import MachineDowntime
from maintenance.services import open_downtime, soft_delete_record
from maintenance.workflow import TransitionError

from .base import MaintenanceTestCase


class DowntimeCorrectnessTests(MaintenanceTestCase):
    def done(self, record, running=True):
        return workflow.mark_done(record, self.engineer, 'fix', running, ['IN_HOUSE'])

    def working(self, **extra):
        extra.setdefault('stopped', True)
        return self.make_record(status='IN_PROGRESS', **extra)

    def test_stopped_report_opens_exactly_one_interval(self):
        record = self.make_record(stopped=True)
        self.assertIsNone(open_downtime(record))
        self.assertEqual(self.open_downtimes().count(), 1)

    def test_two_tickets_on_one_machine_share_one_interval(self):
        self.make_record(stopped=True)
        self.make_record(stopped=True, fault_description='Second fault')
        self.assertEqual(MachineDowntime.objects.filter(machine=self.machine).count(), 1)

    def test_done_closes_downtime_and_records_who_and_why(self):
        record = self.done(self.working())
        self.assertEqual(self.open_downtimes().count(), 0)
        interval = MachineDowntime.objects.get(machine=self.machine)
        self.assertEqual(interval.closed_by, self.engineer)
        self.assertIn('done', interval.closed_reason.lower())
        workflow.approve(record, self.manager)
        self.assertEqual(MachineDowntime.objects.count(), 1)

    def test_done_on_one_ticket_leaves_the_machine_down_for_the_other(self):
        first = self.working()
        second = self.working(fault_description='Gripper fault')
        self.done(first)
        self.assertEqual(self.open_downtimes().get().record_id, second.pk)
        self.done(second)
        self.assertEqual(self.open_downtimes().count(), 0)

    def test_running_machine_ticket_does_not_keep_downtime_open(self):
        stopped = self.working()
        self.working(stopped=False, fault_description='Cosmetic')
        self.done(stopped)
        self.assertEqual(self.open_downtimes().count(), 0)

    def test_other_machines_are_unaffected(self):
        first = self.working()
        self.working(machine=self.other_machine)
        self.done(first)
        self.assertEqual(self.open_downtimes(self.machine).count(), 0)
        self.assertEqual(self.open_downtimes(self.other_machine).count(), 1)

    def test_cancel_stopped_ticket_requires_machine_state(self):
        record = self.make_record(stopped=True)
        for state in ('', 'still_down'):       # nobody else covers the stoppage
            with self.assertRaises(TransitionError):
                workflow.cancel(record, self.engineer, 'duplicate', machine_state=state)
        self.assertEqual(self.open_downtimes().count(), 1)
        workflow.cancel(record, self.engineer, 'false alarm', machine_state='restored')
        self.assertEqual(self.open_downtimes().count(), 0)

    def test_cancel_with_still_down_hands_downtime_to_other_ticket(self):
        first = self.make_record(stopped=True)
        second = self.make_record(stopped=True, fault_description='Same fault again')
        workflow.cancel(first, self.engineer, 'duplicate', machine_state='still_down')
        self.assertEqual(self.open_downtimes().get().record_id, second.pk)

    def test_soft_delete_keeps_the_ticket_and_ends_its_downtime(self):
        record = self.make_record(stopped=True)
        soft_delete_record(record, self.manager, 'entered by mistake')
        record.refresh_from_db()
        self.assertFalse(record.is_active)
        self.assertEqual(self.open_downtimes().count(), 0)
        self.assertTrue(record.activity_log.filter(action='Record deleted').exists())
