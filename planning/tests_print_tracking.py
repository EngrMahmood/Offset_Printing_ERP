import datetime
from unittest import mock

from django.contrib.auth import get_user_model
from django.test import TestCase
from django.urls import reverse
from django.utils import timezone

from core.models import UserProfile

from .models import JobCardPrint, SkuRecipe
from .tests_merge import make_card, make_job


class JobCardDuplicatePrintTests(TestCase):
    def setUp(self):
        User = get_user_model()
        self.a = User.objects.create_superuser('alice', password='x')
        self.b = User.objects.create_superuser('bob', password='x')
        self.job = make_job('JC-12-26-PP-8000', 1000, status='released')
        SkuRecipe.objects.create(sku=self.job.sku, material='Art Card 300gsm', master_data_status='approved')
        self.card = make_card(self.job)
        for patcher in (mock.patch.object(UserProfile, '_has_permission', return_value=True),
                        mock.patch('planning.models.PlanningJob.qc_missing_fields', return_value=[])):
            patcher.start()
            self.addCleanup(patcher.stop)
        self.url = reverse('planning:job_card_print', args=[self.job.id])

    def _login(self, user):
        self.client.force_login(user)

    def test_first_print_is_the_original_without_a_mark(self):
        self._login(self.a)
        response = self.client.get(self.url)
        self.assertEqual(response.status_code, 200)
        self.assertNotContains(response, 'DUPLICATE COPY')
        self.assertEqual(list(JobCardPrint.objects.values_list('copy_no', flat=True)), [1])

    def test_reload_by_the_same_user_is_the_same_print(self):
        self._login(self.a)
        self.client.get(self.url)
        response = self.client.get(self.url)
        self.assertEqual(response.status_code, 200)
        self.assertNotContains(response, 'DUPLICATE COPY')
        self.assertEqual(JobCardPrint.objects.count(), 1)

    def test_another_user_must_confirm_and_gets_a_duplicate_stamp(self):
        self._login(self.a)
        self.client.get(self.url)
        self._login(self.b)
        asked = self.client.get(self.url)
        self.assertContains(asked, 'already printed')
        self.assertContains(asked, 'alice')
        self.assertEqual(JobCardPrint.objects.count(), 1)               # nothing recorded until confirmed

        refused = self.client.post(self.url, {'reason': ''})
        self.assertContains(refused, 'Choose a reason')
        self.assertEqual(JobCardPrint.objects.count(), 1)

        confirmed = self.client.post(self.url, {'reason': 'Original lost or damaged'}, follow=True)
        self.assertEqual(confirmed.status_code, 200)
        self.assertContains(confirmed, 'DUPLICATE COPY 2')
        self.assertContains(confirmed, 'alice')
        self.assertContains(confirmed, 'Original lost or damaged')
        self.assertEqual(JobCardPrint.objects.count(), 2)

        self.client.get(confirmed.redirect_chain[-1][0])                # reloading the copy is not a third copy
        self.assertEqual(JobCardPrint.objects.count(), 2)

    def test_other_reason_text_is_required_and_saved(self):
        self._login(self.a)
        self.client.get(self.url)
        self._login(self.b)
        self.assertContains(self.client.post(self.url, {'reason': 'Other (write below)', 'reason_other': ''}), 'Choose a reason')
        self.client.post(self.url, {'reason': 'Other (write below)', 'reason_other': 'Coffee spilt'})
        self.assertEqual(JobCardPrint.objects.get(copy_no=2).reason, 'Coffee spilt')

    def test_a_print_long_ago_by_the_same_user_is_a_duplicate_too(self):
        self._login(self.a)
        self.client.get(self.url)
        JobCardPrint.objects.update(printed_at=timezone.now() - datetime.timedelta(hours=3))
        self.assertContains(self.client.get(self.url), 'already printed')

    def test_job_page_lists_the_prints(self):
        self._login(self.a)
        self.client.get(self.url)
        page = self.client.get(reverse('planning:job_detail', args=[self.job.id]))
        self.assertContains(page, 'printed 1 time')


class EveryPrintButtonUsesTheControlledPageTests(TestCase):
    """The print buttons (planning list, approval queue, job page, merge group page) must all point at the one view that
    records the print. A hard-coded /print/ link or another route would bypass the duplicate check."""

    def test_templates_link_only_through_the_controlled_url_name(self):
        import re
        from pathlib import Path

        root = Path(__file__).resolve().parent / 'templates' / 'planning'
        pages = ['planning_home.html', 'approval_queue.html', 'planning_job_detail.html', 'planning_merge_detail.html']
        for name in pages:
            html = (root / name).read_text(encoding='utf-8')
            self.assertIn("planning:job_card_print", html, name)
            self.assertNotRegex(html, r'href="[^"{]*/print/', name)          # no hard-coded print URL
            self.assertNotIn('job_card_print_pdf', html, name)               # the unguarded PDF route is not offered
