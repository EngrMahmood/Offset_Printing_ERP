from django.core.files.uploadedfile import SimpleUploadedFile
from django.urls import reverse

from maintenance.models import MaintenanceAttachment, MaintenanceRecord

from .base import MaintenanceTestCase, make_user, User


class ComplaintReportingTests(MaintenanceTestCase):
    def post_complaint(self, **overrides):
        data = {'machine': self.machine.pk, 'fault_description': 'Delivery jam', 'machine_stopped': 'no'}
        data.update(overrides)
        return self.client.post(reverse('maintenance:complaint_create'), data, follow=True)

    def test_operator_can_report_a_running_fault(self):
        self.login(self.operator)
        self.post_complaint()
        record = MaintenanceRecord.objects.get()
        self.assertEqual((record.status, record.priority, record.machine_stopped), ('OPEN', 'MEDIUM', False))
        self.assertTrue(record.record_no.startswith('MNT-'))
        self.assertEqual(self.open_downtimes().count(), 0)

    def test_stopped_machine_is_critical_and_opens_one_downtime(self):
        self.login(self.operator)
        self.post_complaint(machine_stopped='yes')
        record = MaintenanceRecord.objects.get()
        self.assertEqual((record.priority, record.machine_stopped), ('CRITICAL', True))
        self.assertEqual(self.open_downtimes().count(), 1)

    def test_double_submit_creates_one_ticket(self):
        self.login(self.operator)
        self.post_complaint(machine_stopped='yes')
        self.post_complaint(machine_stopped='yes')
        self.assertEqual(MaintenanceRecord.objects.count(), 1)
        self.assertEqual(self.open_downtimes().count(), 1)

    def test_existing_open_ticket_warns_before_a_second_one(self):
        self.make_record()
        self.login(self.operator2)
        response = self.post_complaint(fault_description='Different problem')
        self.assertEqual(MaintenanceRecord.objects.count(), 1)
        self.assertContains(response, self.machine.name)
        self.post_complaint(fault_description='Different problem', confirm_duplicate='1')
        self.assertEqual(MaintenanceRecord.objects.count(), 2)

    def test_photo_is_stored_and_disallowed_types_are_refused(self):
        self.login(self.operator)
        good = SimpleUploadedFile('fault.jpg', b'\xff\xd8\xff', content_type='image/jpeg')
        self.post_complaint(photo=good)
        self.assertEqual(MaintenanceAttachment.objects.count(), 1)
        bad = SimpleUploadedFile('run.exe', b'MZ', content_type='application/octet-stream')
        self.post_complaint(fault_description='Another one', photo=bad)
        self.assertEqual(MaintenanceRecord.objects.count(), 1)

    def test_attachment_size_limit(self):
        record = self.make_record()
        self.login(self.operator)
        big = SimpleUploadedFile('big.pdf', b'0' * (10 * 1024 * 1024 + 1), content_type='application/pdf')
        self.client.post(reverse('maintenance:attachment_add', args=[record.pk]), {'file': big})
        self.assertEqual(MaintenanceAttachment.objects.count(), 0)


class AccessControlTests(MaintenanceTestCase):
    def act(self, user, record, **data):
        self.client.force_login(user)
        return self.client.post(reverse('maintenance:record_action', args=[record.pk]), data)

    def test_anonymous_is_redirected_to_login(self):
        record = self.make_record()
        for url in (reverse('maintenance:dashboard'), reverse('maintenance:requests'),
                    reverse('maintenance:record_detail', args=[record.pk])):
            response = self.client.get(url)
            self.assertEqual(response.status_code, 302)
            self.assertIn('login', response.url)

    def test_user_without_module_permission_is_denied(self):
        record = self.make_record()
        self.client.force_login(self.outsider)
        for name in ('dashboard', 'complaint_create', 'requests', 'reports'):
            self.assertEqual(self.client.get(reverse(f'maintenance:{name}')).status_code, 403)
        self.assertEqual(self.act(self.outsider, record, action='start').status_code, 403)

    def test_operator_cannot_work_or_delete_a_ticket(self):
        record = self.make_record()
        for action in ('start', 'cancel', 'approve', 'areas', 'assign', 'priority'):
            self.act(self.operator, record, action=action, note='x')
        record.refresh_from_db()
        self.assertEqual((record.status, record.assigned_to), ('OPEN', None))
        self.assertEqual(self.act(self.operator, record, action='delete').status_code, 403)

    def test_operator_cannot_act_on_someone_elses_ticket(self):
        theirs = self.make_record(reporter=self.operator2)
        self.assertEqual(self.act(self.operator, theirs, action='comment', note='hi').status_code, 403)
        self.assertEqual(self.client.post(
            reverse('maintenance:attachment_add', args=[theirs.pk]), {}).status_code, 403)

    def test_operator_cannot_export(self):
        self.client.force_login(self.operator)
        self.assertEqual(self.client.get(reverse('maintenance:dashboard') + '?export=xlsx').status_code, 403)

    def test_get_never_changes_state(self):
        record = self.make_record()
        self.client.force_login(self.engineer)
        self.assertEqual(self.client.get(reverse('maintenance:record_action', args=[record.pk])).status_code, 405)

    def test_only_a_manager_changes_priority(self):
        record = self.make_record()
        self.act(self.engineer, record, action='priority', priority='CRITICAL')
        record.refresh_from_db()
        self.assertEqual(record.priority, 'MEDIUM')
        self.act(self.manager, record, action='priority', priority='CRITICAL')
        record.refresh_from_db()
        self.assertEqual(record.priority, 'CRITICAL')

    def test_superuser_with_default_profile_role_can_work_a_ticket(self):
        boss = make_user('root', 'viewer', with_module_access=False)
        boss.is_superuser = True
        boss.save()
        record = self.make_record()
        self.act(boss, record, action='start')
        record.refresh_from_db()
        self.assertEqual(record.status, 'IN_PROGRESS')
