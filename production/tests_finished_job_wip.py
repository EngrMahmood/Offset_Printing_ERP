from io import StringIO

from django.core.management import call_command
from django.test import TestCase

from core.jobcard_service import transition_job_card_status
from core.models import JobCardWipStatus, ProductionWipStatus
from planning.tests_merge import make_card, make_job
from production.wip_service import get_system_calculated_status_name, update_wip_status_for_job


class FinishedJobWipStatusTests(TestCase):
    def setUp(self):
        self.card = make_card(make_job('FW1', 1000, sku='SKU-FW'))
        self.card.status = 'in_production'
        self.card.save(update_fields=['status'])
        update_wip_status_for_job(self.card, 'UV Coating', is_manual=True)

    def wip(self):
        return JobCardWipStatus.objects.get(job_card=self.card)

    def test_completing_a_job_overrides_a_hand_set_stage(self):
        self.card.planning_job.stock_qty = 1000          # packing/printing blockers do not apply to stock-fulfilled jobs
        self.card.planning_job.save()
        transition_job_card_status(self.card, 'completed', reason='test')
        self.assertEqual((self.wip().status.name, self.wip().is_manual), ('Completed', False))

    def test_a_finished_job_is_calculated_as_completed_even_when_short_dispatched(self):
        self.card.status = 'closed'
        self.card.save(update_fields=['status'])
        self.assertEqual(get_system_calculated_status_name(self.card), 'Completed')

    def test_cleanup_command_counts_first_and_changes_only_with_apply(self):
        self.card.status = 'closed'
        self.card.save(update_fields=['status'])
        out = StringIO()
        call_command('fix_finished_job_wip_status', '--days', '0', stdout=out)
        self.assertIn('1 finished job card(s)', out.getvalue())
        self.assertEqual(self.wip().status.name, 'UV Coating')
        call_command('fix_finished_job_wip_status', '--days', '0', '--apply', stdout=StringIO())
        self.assertEqual(self.wip().status.name, 'Completed')
