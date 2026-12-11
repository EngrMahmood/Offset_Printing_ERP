"""The four-step workflow, preventive jobs, the planning block, requests and who may do what."""
from datetime import timedelta

from django.core.files.uploadedfile import SimpleUploadedFile
from django.urls import reverse
from django.utils import timezone

from core.models import Permission, Role
from maintenance import workflow
from maintenance.models import (
    MachineDowntime, MaintenanceRecord, PreventiveMaintenancePlan,
)
from maintenance.planning_block import slot_losses
from maintenance.services import create_pm_record, generate_due_pm_records
from maintenance.workflow import TransitionError
from supply_chain.forms import ItemRequestForm
from supply_chain.models import ItemRequest, ItemRequestType

from .base import MaintenanceTestCase, make_user


class RevampCase(MaintenanceTestCase):
    def setUp(self):
        super().setUp()
        self.production = make_user('prod1', 'production')
        self.today = timezone.localdate()

    def act(self, user, record, **data):
        self.login(user)
        return self.client.post(reverse('maintenance:record_action', args=[record.pk]), data, follow=True)

    def finish(self, record, running=True):
        return workflow.mark_done(record, self.engineer, 'Replaced belt', running, ['IN_HOUSE'])

    def report(self, user=None, stopped='yes', **extra):
        self.login(user or self.operator)
        data = {'machine': self.machine.pk, 'fault_description': 'Gripper broken', 'machine_stopped': stopped, **extra}
        self.client.post(reverse('maintenance:complaint_create'), data)
        return MaintenanceRecord.objects.latest('pk')


class WorkflowTests(RevampCase):
    def test_report_start_done_approve(self):
        record = self.report()
        self.assertEqual((record.status, record.maintenance_type, record.priority), ('OPEN', 'BREAKDOWN', 'CRITICAL'))
        self.assertEqual(self.open_downtimes().count(), 1)
        workflow.start(record, self.engineer)
        record.refresh_from_db()
        self.assertEqual((record.status, record.assigned_to), ('IN_PROGRESS', self.engineer))
        self.finish(record)
        record.refresh_from_db()
        self.assertEqual((record.status, record.done_by, record.execution_type), ('DONE', self.engineer, 'IN_HOUSE'))
        self.assertEqual(self.open_downtimes().count(), 0)          # downtime ends at Done, not at approval
        workflow.approve(record, self.production)
        record.refresh_from_db()
        self.assertEqual((record.status, record.approved_by), ('APPROVED', self.production))

    def test_report_types(self):
        self.assertEqual(self.report(stopped='no').maintenance_type, 'CORRECTIVE')
        self.client.logout()
        MaintenanceRecord.objects.update(fault_description='old')
        self.assertEqual(self.report(stopped='no', improvement='on', confirm_duplicate='1').maintenance_type, 'IMPROVEMENT')

    def test_roles(self):
        record = self.report()
        for user in (self.operator, self.production):
            with self.assertRaises(TransitionError):
                workflow.start(record, user)
        workflow.start(record, self.manager)
        with self.assertRaises(TransitionError):
            workflow.mark_done(record, self.production, 'x', True, ['IN_HOUSE'])
        self.finish(record)
        for user in (self.operator, self.engineer):
            with self.assertRaises(TransitionError):
                workflow.approve(record, user)
        record.refresh_from_db()
        self.assertEqual(workflow.available_actions(record, self.production), {'approve', 'reopen'})
        self.assertEqual(workflow.available_actions(record, self.engineer), set())

    def test_done_while_still_stopped_stays_open(self):
        record = workflow.start(self.report(), self.engineer)
        record = self.finish(record, running=False)
        self.assertEqual(record.status, 'IN_PROGRESS')
        self.assertEqual(self.open_downtimes().count(), 1)

    def test_reopen_restarts_downtime(self):
        record = workflow.start(self.report(), self.engineer)
        self.finish(record)
        with self.assertRaises(TransitionError):
            workflow.reopen(record, self.production, '', True)
        record = workflow.reopen(record, self.production, 'Still jams', True)
        self.assertEqual((record.status, record.done_by), ('OPEN', None))
        self.assertEqual(self.open_downtimes().count(), 1)

    def test_auto_approve_after_three_days(self):
        record = workflow.start(self.report(), self.engineer)
        record = self.finish(record)
        self.assertEqual(workflow.auto_approve(timezone.now() + timedelta(days=2)), [])
        self.assertEqual(len(workflow.auto_approve(timezone.now() + timedelta(days=3, minutes=1))), 1)
        record.refresh_from_db()
        self.assertEqual((record.status, record.approved_by), ('APPROVED', None))

    def test_parts_raise_one_request_each_and_wait(self):
        record = workflow.start(self.report(), self.engineer)
        photo = SimpleUploadedFile('part.pdf', b'%PDF-1.4 test', content_type='application/pdf')
        response = self.act(
            self.engineer, record, action='parts', part_description=['Gripper', 'Spring'], part_quantity=['2', '4'],
            part_uom=['Pcs', 'Pcs'], part_number=['GR-1', ''], part_needed_by=['2030-01-01', ''], part_photo_0=photo,
        )
        self.assertEqual(response.status_code, 200)
        record.refresh_from_db()
        self.assertEqual((record.status, record.waiting_for), ('WAITING', 'PARTS'))
        requests = list(ItemRequest.objects.order_by('pk'))
        self.assertEqual([r.status for r in requests], ['MGR_REVIEW', 'MGR_REVIEW'])
        self.assertEqual((requests[0].part_number, str(requests[0].needed_by)), ('GR-1', '2030-01-01'))
        self.assertTrue(requests[0].attachment)
        self.assertIn('URGENT', requests[0].description)
        self.assertContains(response, requests[0].request_no)
        self.assertEqual(workflow.resume(record, self.engineer).status, 'IN_PROGRESS')

    def test_bad_quantity_creates_nothing(self):
        record = workflow.start(self.report(), self.engineer)
        for quantity in ('', '0', '-1', 'NaN', 'abc'):
            with self.assertRaises(TransitionError):
                workflow.request_parts(record, self.engineer, [
                    {'description': 'Good', 'quantity': '1'}, {'description': 'Bad', 'quantity': quantity}])
        self.assertEqual(ItemRequest.objects.count(), 0)

    def test_outside_work(self):
        record = workflow.start(self.report(), self.engineer)
        record = workflow.request_service(record, self.engineer, 'Rewind motor', 'ACME')
        self.assertEqual((record.status, record.waiting_for), ('WAITING', 'VENDOR'))
        self.assertEqual(ItemRequest.objects.get().request_type.code, 'SRV')


class PreventiveTests(RevampCase):
    def plan(self, **extra):
        extra.setdefault('next_due_at', self.today)
        return PreventiveMaintenancePlan.objects.create(
            machine=self.machine, title='Weekly cleaning', interval_value=7, checklist='Rollers\nBlanket', **extra)

    def test_one_open_job_per_plan_and_next_date_counts_from_done(self):
        plan = self.plan(next_due_at=self.today - timedelta(days=20))
        self.assertEqual(len(generate_due_pm_records(actor=self.manager)['created']), 1)
        self.assertEqual(len(generate_due_pm_records(actor=self.manager)['created']), 0)
        record = MaintenanceRecord.objects.get()
        self.assertEqual((record.status, record.checklist_items.count()), ('OPEN', 2))
        with self.assertRaises(TransitionError):
            workflow.start(record, self.engineer)                       # must say whether the machine stops
        with self.assertRaises(TransitionError):
            workflow.start(record, self.engineer, machine_stopped=True)  # and when it will be back
        record = workflow.start(record, self.engineer, machine_stopped=True,
                                expected_back=timezone.now() + timedelta(hours=3))
        self.assertEqual(MachineDowntime.objects.get().reason, 'PLANNED_PM')
        with self.assertRaises(TransitionError):
            self.finish(record)                                          # checklist not ticked
        record.checklist_items.update(is_done=True)
        self.finish(record)
        plan.refresh_from_db()
        self.assertEqual((plan.last_done_at, plan.next_due_at), (self.today, self.today + timedelta(days=7)))

    def test_give_for_service_now(self):
        plan = self.plan(next_due_at=self.today + timedelta(days=5))
        self.login(self.engineer)
        url = reverse('maintenance:pm_plan_service_now', args=[plan.pk])
        self.client.post(url)
        self.client.post(url)
        self.assertEqual(MaintenanceRecord.objects.count(), 1)

    def test_production_sees_plans_but_cannot_change_them(self):
        plan = self.plan()
        self.login(self.production)
        self.assertEqual(self.client.get(reverse('maintenance:pm_plan_list')).status_code, 200)
        self.assertEqual(self.client.get(reverse('maintenance:pm_plan_create')).status_code, 403)
        self.assertEqual(self.client.post(reverse('maintenance:pm_plan_service_now', args=[plan.pk])).status_code, 403)


class PlanningBlockTests(RevampCase):
    def losses(self, days=3):
        dates = [self.today + timedelta(days=i) for i in range(days)]
        return slot_losses([self.machine.pk], dates, shift_hours=12), dates

    def test_plan_takes_only_its_hours(self):
        PreventiveMaintenancePlan.objects.create(
            machine=self.machine, title='Clean', interval_value=7, next_due_at=self.today, duration_hours=3)
        losses, _ = self.losses()
        self.assertEqual({k: v[0] for k, v in losses.items()}, {(self.machine.pk, self.today, 'D'): 0.25})

    def test_breakdown_blocks_until_done(self):
        record = self.report()
        self.assertEqual(len(self.losses()[0]), 6)
        workflow.start(record, self.engineer)
        self.finish(record)
        self.assertEqual(self.losses()[0], {})

    def test_expected_return_limits_the_block(self):
        record = self.report()
        tomorrow = (timezone.localtime() + timedelta(days=1)).replace(hour=10, minute=0)
        record.expected_back_at = tomorrow
        record.save()
        losses, dates = self.losses()
        self.assertIn((self.machine.pk, dates[1], 'D'), losses)
        self.assertNotIn((self.machine.pk, dates[1], 'N'), losses)
        self.assertNotIn((self.machine.pk, dates[2], 'D'), losses)

    def test_old_tickets_never_block(self):
        self.make_record(stopped=True, blocks_planning=False)
        self.assertEqual(self.losses()[0], {})


class RequestTests(RevampCase):
    def test_supply_chain_form_offers_no_maintenance_types(self):
        ItemRequestType.objects.get_or_create(code='PSRV', defaults={'name': 'Production Service'})
        codes = set(ItemRequestForm().fields['request_type'].queryset.values_list('code', flat=True))
        self.assertIn('PSRV', codes)
        self.assertFalse(codes & {'MNT', 'SRV'})

    def test_direct_request_needs_a_purpose(self):
        self.login(self.engineer)
        url = reverse('maintenance:requests')
        data = {'kind': 'MNT', 'item': 'Bearing', 'quantity': '2', 'uom': 'Pcs'}
        self.assertContains(self.client.post(url, data), 'Say why it is needed.')
        self.assertEqual(ItemRequest.objects.count(), 0)
        self.client.post(url, {**data, 'purpose': 'Stock'})
        self.assertEqual(ItemRequest.objects.get().request_type.code, 'MNT')

    def test_requests_only_user(self):
        flexo = make_user('flexo1', 'storekeeper', with_module_access=False)
        permission, _ = Permission.objects.get_or_create(code='nav.maintenance_requests', defaults={'name': 'Requests'})
        Role.objects.get(slug='storekeeper').permissions.add(permission)
        self.login(flexo)
        url = reverse('maintenance:requests')
        self.assertEqual(self.client.get(url).status_code, 200)
        self.assertEqual(self.client.get(reverse('maintenance:dashboard')).status_code, 403)
        self.client.post(url, {'kind': 'SRV', 'item': 'Doctor blade holder', 'purpose': 'Worn'})
        self.assertEqual(ItemRequest.objects.get().raised_by, flexo)
        self.login(self.outsider)
        self.assertEqual(self.client.get(url).status_code, 403)

    def test_link_a_request_raised_directly(self):
        self.login(self.engineer)
        self.client.post(reverse('maintenance:requests'), {'kind': 'MNT', 'item': 'Belt', 'quantity': '1', 'purpose': 'x'})
        record = self.report()
        item_request = ItemRequest.objects.get()
        self.act(self.engineer, record, action='link', item_request=item_request.pk)
        self.assertEqual(record.spare_parts.get().item_request, item_request)


class ScreenTests(RevampCase):
    def test_every_screen_renders_for_each_role(self):
        record = workflow.start(self.report(), self.engineer)
        workflow.request_parts(record, self.engineer, [{'description': 'Belt', 'quantity': '1'}])
        names = ['dashboard', 'requests', 'pm_plan_list', 'reports']
        for user in (self.engineer, self.manager, self.production):
            self.login(user)
            for name in names:
                with self.subTest(f'{user} {name}'):
                    self.assertEqual(self.client.get(reverse(f'maintenance:{name}')).status_code, 200)
            self.assertContains(self.client.get(reverse('maintenance:record_detail', args=[record.pk])), record.record_no)
        self.login(self.engineer)
        self.assertEqual(self.client.get(reverse('maintenance:pm_plan_create')).status_code, 200)
        self.assertEqual(self.client.get(reverse('maintenance:dashboard') + '?show=all').status_code, 200)
        self.assertEqual(self.client.get(reverse('maintenance:dashboard') + '?export=xlsx').status_code, 200)
        self.login(self.operator)
        self.assertEqual(self.client.get(reverse('maintenance:complaint_create')).status_code, 200)

    def test_operator_sees_only_own_tickets(self):
        mine = self.report()
        theirs = self.make_record(reporter=self.operator2, fault_description='Someone else')
        self.login(self.operator)
        self.assertNotContains(self.client.get(reverse('maintenance:dashboard')), theirs.record_no)
        self.assertContains(self.client.get(reverse('maintenance:dashboard')), mine.record_no)
        self.assertEqual(self.client.get(reverse('maintenance:record_detail', args=[theirs.pk])).status_code, 403)

    def test_archived_tickets_disappear_everywhere(self):
        record = self.report()
        now = timezone.now()
        MaintenanceRecord.objects.filter(pk=record.pk).update(archived_at=now)
        MachineDowntime.objects.update(archived_at=now, end_at=now)
        self.login(self.manager)
        self.client.get(reverse('maintenance:dashboard'))          # shows the leftover "reported" message
        self.assertNotContains(self.client.get(reverse('maintenance:dashboard') + '?show=all'), record.record_no)
        self.assertEqual(self.client.get(reverse('maintenance:record_detail', args=[record.pk])).status_code, 404)
        self.assertEqual(MachineDowntime.objects.count(), 0)
        self.assertNotEqual(self.report(confirm_duplicate='1').record_no, record.record_no)
