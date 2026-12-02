from django.contrib.auth import get_user_model
from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import TestCase

from core.models import JobCard

from .models import PlanningJob, PoDocument, SkuRecipe
from .services import _sync_repeat_jobs_from_po
from .tests_merge import make_card, make_job


class ReuploadDoesNotReopenReleasedJobsTests(TestCase):
    """Uploading the same WO again (by another user) must never pull a released job back to draft."""

    def setUp(self):
        self.user = get_user_model().objects.create_user('planner', password='x')
        SkuRecipe.objects.create(sku='SKU-A', material='Paper', master_data_status='approved',
                                 approved_by=self.user, created_by=self.user)

    def _doc(self, quantity=1000):
        payload = {'po_number': 'WO-1', 'po_date': '2026-12-01', 'delivery_location': 'SITE-2', 'department': 'KNITS',
                   'items': [{'line_no': 1, 'sku': 'SKU-A', 'job_name': 'SKU-A', 'quantity': quantity,
                              'unit_cost': '1.25', 'delivery_date': '2026-12-10', 'remarks': 'MATERIAL : TAFFETA'}]}
        return PoDocument.objects.create(po_file=SimpleUploadedFile('po.pdf', b'x'), extracted_payload=payload,
                                         uploaded_by=self.user)

    def _released_job(self, status='in_production', card_status='in_production'):
        job = make_job('JC-12-26-PP-9000', 1000, sku='SKU-A', po_number='WO-1', status=status, department='KNITS')
        card = make_card(job)
        card.status = card_status
        card.save(update_fields=['status'])
        return job, card

    def test_released_job_stays_released_when_the_same_wo_is_uploaded_again(self):
        job, card = self._released_job(status='released', card_status='released')
        result = _sync_repeat_jobs_from_po(self._doc(quantity=1200), actor=self.user)
        job.refresh_from_db()
        card.refresh_from_db()
        self.assertEqual(job.status, 'released')
        self.assertEqual(job.order_qty, 1000)                    # nothing on the released job is rewritten
        self.assertEqual(card.status, 'released')
        self.assertEqual(result['locked'], 1)
        self.assertEqual(PlanningJob.objects.filter(po_number='WO-1', sku='SKU-A').count(), 1)

    def test_in_production_job_is_untouched_too(self):
        job, card = self._released_job()
        _sync_repeat_jobs_from_po(self._doc(), actor=self.user)
        job.refresh_from_db()
        self.assertEqual(job.status, 'in_production')

    def test_a_draft_job_is_still_refreshed_by_a_reupload(self):
        job = make_job('JC-12-26-PP-9001', 1000, sku='SKU-A', po_number='WO-1', status='draft')
        _sync_repeat_jobs_from_po(self._doc(quantity=1500), actor=self.user)
        job.refresh_from_db()
        self.assertEqual(job.order_qty, 1500)


class UploadTwiceWarnsTests(TestCase):
    def test_second_upload_warns_and_leaves_the_released_job(self):
        from unittest import mock

        from django.urls import reverse

        from core.models import UserProfile

        first = get_user_model().objects.create_superuser('first', password='x')
        second = get_user_model().objects.create_superuser('second', password='x')
        SkuRecipe.objects.create(sku='SKU-A', material='Paper', master_data_status='approved',
                                 approved_by=first, created_by=first)
        payload = {'po_number': 'WO-77', 'po_date': '2026-12-01', 'delivery_location': 'SITE-2', 'department': 'KNITS',
                   'document_type': 'WO',
                   'items': [{'line_no': 1, 'sku': 'SKU-A', 'job_name': 'SKU-A', 'quantity': 1000, 'unit_cost': '1.25',
                              'delivery_date': '2026-12-10'}]}
        doc = PoDocument.objects.create(po_file=SimpleUploadedFile('po.pdf', b'x'), extracted_payload=payload, uploaded_by=first)
        job = make_job('JC-12-26-PP-9100', 1000, sku='SKU-A', po_number='WO-77', status='released')
        make_card(job)
        self.client.force_login(second)
        with mock.patch.object(UserProfile, '_has_permission', return_value=True),                 mock.patch('planning.views.extract_po_from_pdf', return_value=dict(payload, extraction_warning=None, expected_line_count=1)):
            response = self.client.post(reverse('planning:upload_po'),
                                        {'po_pdf': SimpleUploadedFile('WO-77.pdf', b'%PDF-1.4 x', content_type='application/pdf')},
                                        follow=True)
        job.refresh_from_db()
        self.assertEqual(job.status, 'released')
        texts = ' '.join(str(m) for m in response.context['messages'])
        self.assertIn('already uploaded by first', texts)
