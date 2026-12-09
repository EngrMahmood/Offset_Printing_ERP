from datetime import date
from unittest import mock

from django.contrib.auth import get_user_model
from django.test import Client, TestCase
from django.urls import reverse

from core import variance
from core.models import Dispatch, JobCard, JobCardVariance, Machine, Production, Sorter


class VarianceBase:
    def setUp(self):
        self.user = get_user_model().objects.create_superuser('boss', 'b@x.com', 'pw')
        self.machine = Machine.objects.create(name='Press 1')
        self.sorter = Sorter.objects.create(name='Sorter A')
        # Order 1000, 10 ups -> 100 sheets; only 90 sheets (900 pcs) logged as printed and packed
        self.job = JobCard.objects.create(
            job_card_no='JC-VAR-1', SKU='SKU-V', order_qty=1000, ups=10, is_print_job=True,
            status='in_production', po_date=date(2026, 1, 1), total_impressions_required=100,
            total_sheet_quantity=100, total_colors=4, plate_set_no='P1', machine_name=self.machine, PO_No='PO-1',
        )
        Production.objects.create(job_card=self.job, entry_type='printing', date=date(2026, 1, 2), shift='A',
                                  machine=self.machine, output_sheets=90, impressions=90, planned_time=60, run_time=60)
        Production.objects.create(job_card=self.job, entry_type='packing', date=date(2026, 1, 3), shift='A',
                                  packing_qty=900, sorter=self.sorter)

    def _dispatch(self, qty, when=date(2026, 12, 15)):
        return Dispatch.objects.create(job_card=self.job, dc_no=f'DC{qty}', dispatch_date=when,
                                       dispatch_qty=qty, created_by=self.user)


class VarianceTests(VarianceBase, TestCase):
    def test_dispatch_beyond_packed_is_allowed_and_flagged(self):
        self._dispatch(1000)
        rows = variance.variances()
        self.assertEqual(len(rows), 1)
        r = rows[0]
        self.assertEqual((r['gap'], r['missing_print_pcs'], r['missing_print_sheets']), (100, 100, 10))
        self.assertFalse(r['historic'])

    def test_no_variance_when_dispatch_within_packed(self):
        self._dispatch(900)
        self.assertEqual(variance.variances(), [])

    def test_historic_split(self):
        self._dispatch(1000, when=date(2026, 11, 20))
        self.assertEqual(len(variance.variances(historic=True)), 1)
        self.assertEqual(variance.variances(historic=False), [])

    def test_correction_clears_variance_even_above_sheet_tolerance(self):
        self._dispatch(1000)
        variance.record_correction(self.job, self.user, entry_date=date(2026, 12, 16), reason='unlogged night print',
                                   print_sheets=10, pack_qty=100, sorter=self.sorter)
        self.assertEqual(self.job.total_printed_pcs, 1000)
        self.assertEqual(self.job.total_packed_pcs, 1000)
        self.assertEqual(variance.variances(), [])

    def test_correction_works_on_closed_job(self):
        self._dispatch(1000)
        JobCard.objects.filter(pk=self.job.pk).update(status='closed')
        job = JobCard.objects.get(pk=self.job.pk)
        variance.record_correction(job, self.user, entry_date=date(2026, 12, 16), reason='late',
                                   print_sheets=10, pack_qty=100, sorter=self.sorter)
        self.assertEqual(variance.variances(), [])

    def test_accept_hides_until_gap_grows(self):
        self._dispatch(1000)
        variance.accept(self.job, self.user, 'shipped from stock', 100)
        self.assertEqual(variance.variances(), [])
        self.assertEqual(len(variance.variances(only_open=False)), 1)
        JobCardVariance.objects.filter(job_card=self.job).update(accepted_gap=50)
        self.assertEqual(len(variance.variances()), 1)

    def test_stock_covers_gap(self):
        from planning.models import PlanningJob  # noqa
        self._dispatch(1000)
        with mock.patch.object(variance, '_stock', return_value=100):
            self.assertEqual(variance.variances(), [])


class VarianceWasteReclassTests(VarianceBase, TestCase):
    """Printed 1000, packed 900, 100 logged as sorting waste, but 1000 were shipped."""
    def setUp(self):
        super().setUp()
        Production.objects.create(job_card=self.job, entry_type='printing', date=date(2026, 1, 4), shift='A',
                                  machine=self.machine, output_sheets=10, impressions=10, planned_time=60, run_time=60)
        self.waste_row = Production.objects.create(job_card=self.job, entry_type='packing', date=date(2026, 1, 5), shift='A',
                                                   sorting_waste_qty=100, sorter=self.sorter)
        self._dispatch(1000)

    def test_plain_packing_is_blocked_but_reclass_clears_gap(self):
        from django.core.exceptions import ValidationError
        row = variance.variances()[0]
        self.assertEqual((row['gap'], row['logged_waste'], row['missing_print_pcs']), (100, 100, 0))
        with self.assertRaises(ValidationError):
            variance.record_correction(self.job, self.user, entry_date=date(2026, 12, 16), reason='x',
                                       pack_qty=100, sorter=self.sorter)
        variance.record_correction(self.job, self.user, entry_date=date(2026, 12, 16), reason='was packed',
                                   waste_to_pack=100, sorter=self.sorter)
        self.assertEqual(variance.variances(), [])
        self.job.refresh_from_db()
        self.assertEqual(self.job.total_packed_pcs, 1000)
        self.assertEqual(self.job.total_sorting_waste_pcs, 0)
        self.assertEqual(self.job.total_printed_pcs, 1000)
        self.waste_row.refresh_from_db()
        self.assertFalse(self.waste_row.is_active)
        self.assertIn('reclassified', self.waste_row.remark_notes)

    def test_cannot_reclassify_more_than_logged(self):
        from django.core.exceptions import ValidationError
        with self.assertRaises(ValidationError):
            variance.record_correction(self.job, self.user, entry_date=date(2026, 12, 16), reason='x',
                                       waste_to_pack=500, sorter=self.sorter)

    def test_fix_form_prefills_reclass(self):
        c = Client()
        c.force_login(self.user)
        resp = c.get(reverse('dispatch_variance_fix', args=[self.job.id]))
        self.assertContains(resp, 'name="waste_to_pack"')
        self.assertEqual(resp.context['default_waste'], 100)
        self.assertEqual(resp.context['default_pack'], 0)
        resp = c.post(reverse('dispatch_variance_fix', args=[self.job.id]), {
            'entry_date': '2026-12-16', 'reason': 'was packed', 'pack_qty': '0', 'waste_to_pack': '100',
            'sorter': self.sorter.id, 'pack_shift': 'A'})
        self.assertEqual(resp.status_code, 302)
        self.assertEqual(variance.variances(), [])


class VarianceViewTests(VarianceBase, TestCase):
    def setUp(self):
        super().setUp()
        self.c = Client()
        self.c.force_login(self.user)
        self._dispatch(1000)

    def test_list_fix_and_accept_pages(self):
        self.assertContains(self.c.get(reverse('dispatch_variances')), 'JC-VAR-1')
        self.assertEqual(self.c.get(reverse('dispatch_variance_fix', args=[self.job.pk])).status_code, 200)
        resp = self.c.post(reverse('dispatch_variance_fix', args=[self.job.pk]), {
            'entry_date': '2026-12-16', 'print_sheets': '10', 'pack_qty': '100', 'sorter': self.sorter.pk,
            'print_shift': 'A', 'pack_shift': 'A', 'reason': 'unlogged'})
        self.assertEqual(resp.status_code, 302)
        self.assertEqual(variance.variances(), [])

    def test_fix_requires_reason_and_sorter(self):
        resp = self.c.post(reverse('dispatch_variance_fix', args=[self.job.pk]), {
            'entry_date': '2026-12-16', 'print_sheets': '10', 'pack_qty': '100', 'reason': ''})
        self.assertEqual(resp.status_code, 200)
        self.assertEqual(len(variance.variances()), 1)

    def test_accept_and_bulk_historic(self):
        self.c.post(reverse('dispatch_variance_accept', args=[self.job.pk]), {'reason': 'from stock'})
        self.assertEqual(variance.variances(), [])
        JobCardVariance.objects.all().delete()
        Dispatch.objects.update(dispatch_date=date(2026, 11, 20))
        url = reverse('dispatch_variance_accept_historic')
        # no phrase / bad reason: nothing is accepted
        self.c.post(url, {'reason': 'Backlog closed by management'})
        self.assertEqual(len(variance.variances()), 1)
        self.c.post(url, {'reason': '2548', 'confirm': 'ACCEPT ALL 1'})
        self.assertEqual(len(variance.variances()), 1)
        self.c.post(url, {'reason': 'Backlog closed by management', 'confirm': 'ACCEPT ALL 5'})
        self.assertEqual(len(variance.variances()), 1)
        self.assertEqual(JobCardVariance.objects.count(), 0)
        # correct reason + exact phrase: accepted
        self.c.post(url, {'reason': 'Backlog closed by management', 'confirm': 'accept all 1'})
        self.assertEqual(variance.variances(), [])
        self.assertEqual(JobCardVariance.objects.get().reason, 'Backlog closed by management')

    def test_single_accept_rejects_number_only_reason(self):
        self.c.post(reverse('dispatch_variance_accept', args=[self.job.pk]), {'reason': '2548'})
        self.assertEqual(len(variance.variances()), 1)


class VarianceTabsTests(VarianceBase, TestCase):
    def test_tabs_show_both_counts(self):
        self._dispatch(1000, when=date(2026, 12, 15))
        c = Client()
        c.force_login(self.user)
        page = c.get(reverse('dispatch_variances')).content.decode()
        self.assertIn('Current', page)
        self.assertIn('Historic backlog', page)
        self.assertIn('Current &mdash; 1 job', page.replace('—', '&mdash;'))
        hist = c.get(reverse('dispatch_variances') + '?historic=1').content.decode()
        self.assertIn('Historic backlog &mdash; 0 jobs', hist.replace('—', '&mdash;'))
