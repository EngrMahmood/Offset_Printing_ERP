from django.contrib.auth import get_user_model
from django.test import TestCase
from django.urls import reverse

from core.models import UserProfile

from .merge_engine import MergeConfig, allocate_ups, build_suggestions
from .models import MergeGroup, PlanningJob, PlanningPrintRun, SkuRecipe


def set_awc(job, awc_no):
    """AWC lives on the SKU master; create a recipe so awc_no_display resolves."""
    SkuRecipe.objects.update_or_create(sku=job.sku, defaults={'awc_no': awc_no})


def make_job(jc_number, order_qty, **overrides):
    defaults = dict(
        jc_number=jc_number,
        sku=f'SKU-{jc_number}',
        material='Art Card 300gsm',
        size_w_mm=100,
        size_h_mm=200,
        front_colors=4,
        back_colors=0,
        total_colors=4,
        print_passes=1,
        ups=4,
        print_sheet_size='25x36',
        purchase_sheet_size='25x36',
        order_qty=order_qty,
        wastage_sheets=0,
        status='draft',
    )
    defaults.update(overrides)
    return PlanningJob.objects.create(**defaults)


def make_card(job, prefix='JCARD'):
    """A released job card for `job`, with the fields release validation needs."""
    from core.models import JobCard, Machine
    machine, _ = Machine.objects.get_or_create(name='Press-1')
    return JobCard.objects.create(
        job_card_no=f'{prefix}-{job.jc_number}',
        planning_job=job,
        SKU=job.sku,
        order_qty=job.order_qty,
        ups=job.ups,
        total_sheet_quantity=20000,
        total_impressions_required=40000,
        total_colors=job.total_colors,
        wastage=0,
        po_date='2026-07-01',
        machine_name=machine,
        status='released',
    )


class AllocateUpsTests(TestCase):
    def test_ratio_split_across_three_skus(self):
        jobs = [make_job('JC1', 10000), make_job('JC2', 5000), make_job('JC3', 5000)]
        result = allocate_ups(jobs, 4, MergeConfig())
        self.assertIsNotNone(result)
        self.assertEqual([item['allocated_ups'] for item in result['items']], [2, 1, 1])
        self.assertEqual(result['run_sheets'], 5000)
        self.assertEqual(result['worst_overage_pct'], 0.0)

    def test_within_tolerance_is_accepted(self):
        jobs = [make_job('JC1', 10000, ups=2), make_job('JC2', 9800, ups=2)]
        result = allocate_ups(jobs, 2, MergeConfig())
        self.assertIsNotNone(result)
        self.assertLessEqual(result['worst_overage_pct'], 5.0)

    def test_outside_tolerance_is_rejected(self):
        jobs = [make_job('JC1', 10000, ups=2), make_job('JC2', 6000, ups=2)]
        self.assertIsNone(allocate_ups(jobs, 2, MergeConfig()))

    def test_never_under_produces(self):
        jobs = [make_job('JC1', 10000), make_job('JC2', 5000), make_job('JC3', 5000)]
        result = allocate_ups(jobs, 4, MergeConfig())
        for item in result['items']:
            self.assertGreaterEqual(item['planned_produced_qty'], item['net_qty'])


class BuildSuggestionsTests(TestCase):
    def test_rotated_size_still_matches(self):
        make_job('JC1', 10000)
        make_job('JC2', 5000, size_w_mm=200, size_h_mm=100)
        make_job('JC3', 5000)
        suggestions = build_suggestions(list(PlanningJob.objects.all()))
        self.assertEqual(len(suggestions), 1)
        self.assertEqual(len(suggestions[0]['jobs']), 3)

    def test_different_colours_do_not_merge(self):
        make_job('JC1', 10000)
        make_job('JC2', 10000, front_colors=2, total_colors=2)
        self.assertEqual(build_suggestions(list(PlanningJob.objects.all())), [])

    def test_different_material_does_not_merge(self):
        make_job('JC1', 10000)
        make_job('JC2', 10000, material='Duplex Board 350gsm')
        self.assertEqual(build_suggestions(list(PlanningJob.objects.all())), [])

    def test_savings_reported(self):
        make_job('JC1', 10000)
        make_job('JC2', 5000)
        make_job('JC3', 5000)
        suggestion = build_suggestions(list(PlanningJob.objects.all()))[0]
        self.assertEqual(suggestion['savings']['makereadies_saved'], 2)
        self.assertEqual(suggestion['savings']['plates_saved'], 8)

    def test_setup_sheets_saved_uses_25_per_colour(self):
        # 3 jobs, 4 colours -> (3-1) make-readies * 4 colours * 25 sheets
        make_job('JC1', 10000)
        make_job('JC2', 5000)
        make_job('JC3', 5000)
        suggestion = build_suggestions(list(PlanningJob.objects.all()))[0]
        self.assertEqual(suggestion['savings']['setup_sheets_saved'], 200)

    def test_make_ready_minutes_saved(self):
        make_job('JC1', 10000, total_mr_time_minutes=30)
        make_job('JC2', 5000, total_mr_time_minutes=30)
        make_job('JC3', 5000, total_mr_time_minutes=30)
        suggestion = build_suggestions(list(PlanningJob.objects.all()))[0]
        self.assertEqual(suggestion['savings']['mr_minutes_saved'], 60)


class MergeBoardViewTests(TestCase):
    def setUp(self):
        user = get_user_model().objects.create_user('planner', password='pw12345678')
        profile, _ = UserProfile.objects.get_or_create(user=user)
        profile.role = 'planner'
        profile.save()
        self.client.force_login(user)

    def test_printed_and_issued_jobs_are_excluded(self):
        job = make_job('JC1', 10000)
        make_job('JC2', 5000)
        make_job('JC3', 5000)
        PlanningPrintRun.objects.create(planning_job=job, run_index=1, print_qty=100)
        response = self.client.get(reverse('planning:merge_board'), {'tab': 'suggestions'})
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.context['eligible_count'], 2)

    def test_accept_creates_group_and_removes_from_pool(self):
        jobs = [make_job('JC1', 10000), make_job('JC2', 5000), make_job('JC3', 5000)]
        response = self.client.post(
            reverse('planning:merge_accept'),
            {'job_ids': [job.id for job in jobs], 'notes': 'gang it'},
            follow=True,
        )
        self.assertEqual(response.status_code, 200)
        group = MergeGroup.objects.get()
        self.assertEqual(group.items.count(), 3)
        self.assertEqual(group.run_sheets, 5000)
        self.assertEqual(jobs[0].active_merge_group, group)

        board = self.client.get(reverse('planning:merge_board'), {'tab': 'suggestions'})
        self.assertEqual(board.context['eligible_count'], 0)
        self.assertEqual(board.context['suggestions'], [])

    def test_artwork_code_and_source_awc_snapshot(self):
        jobs = [make_job('JC1', 10000), make_job('JC2', 5000), make_job('JC3', 5000)]
        for job, awc in zip(jobs, ['A-111', 'A-222', 'A-333']):
            set_awc(job, awc)
        self.client.post(reverse('planning:merge_accept'), {'job_ids': [j.id for j in jobs]}, follow=True)
        group = MergeGroup.objects.get()
        self.assertEqual(group.artwork_code, f'AWC-{group.code}')
        source_codes = set(group.items.values_list('source_awc_no', flat=True))
        self.assertTrue({'A-111', 'A-222', 'A-333'}.issubset(source_codes))

    def test_board_shows_sheet_size_and_awc(self):
        set_awc(make_job('JC1', 10000), 'A-111')
        set_awc(make_job('JC2', 5000), 'A-222')
        set_awc(make_job('JC3', 5000), 'A-333')
        response = self.client.get(reverse('planning:merge_board'), {'tab': 'suggestions'})
        body = response.content.decode()
        self.assertIn('25x36', body)      # print sheet size
        self.assertIn('A-111', body)      # member source AWC

    def test_double_submit_does_not_create_second_group(self):
        jobs = [make_job('JC1', 10000), make_job('JC2', 5000), make_job('JC3', 5000)]
        payload = {'job_ids': [job.id for job in jobs]}
        self.client.post(reverse('planning:merge_accept'), payload, follow=True)
        self.client.post(reverse('planning:merge_accept'), payload, follow=True)
        self.assertEqual(MergeGroup.objects.count(), 1)

    def test_cancel_releases_jobs(self):
        jobs = [make_job('JC1', 10000), make_job('JC2', 5000), make_job('JC3', 5000)]
        self.client.post(reverse('planning:merge_accept'), {'job_ids': [j.id for j in jobs]}, follow=True)
        group = MergeGroup.objects.get()
        self.client.post(reverse('planning:merge_cancel', args=[group.id]), follow=True)
        group.refresh_from_db()
        self.assertEqual(group.status, 'cancelled')
        board = self.client.get(reverse('planning:merge_board'), {'tab': 'suggestions'})
        self.assertEqual(board.context['eligible_count'], 3)


class MergeEvaluateTests(TestCase):
    """The board's live tick/untick what-if endpoint."""

    def setUp(self):
        user = get_user_model().objects.create_superuser('planner_eval', password='pw12345678')
        profile, _ = UserProfile.objects.get_or_create(user=user)
        profile.role = 'admin'
        profile.save()
        from core.models import Permission
        for code in ('action.view_planning_queue', 'action.plan'):
            Permission.objects.get_or_create(code=code, defaults={'name': code})
        self.client.force_login(user)

    def _evaluate(self, jobs):
        return self.client.get(
            reverse('planning:merge_evaluate'), {'job_ids': [j.id for j in jobs]}
        ).json()

    def test_full_selection_is_ok_with_allocation_and_savings(self):
        jobs = [make_job('JC1', 10000), make_job('JC2', 5000), make_job('JC3', 5000)]
        data = self._evaluate(jobs)
        self.assertTrue(data['ok'])
        self.assertEqual(data['run_sheets'], 5000)
        self.assertEqual(data['savings']['makereadies_saved'], 2)
        self.assertEqual(data['items'][str(jobs[0].id)]['ups'], 2)

    def test_deselecting_down_to_one_job_is_not_mergeable(self):
        jobs = [make_job('JC1', 10000), make_job('JC2', 5000), make_job('JC3', 5000)]
        data = self._evaluate(jobs[:1])
        self.assertFalse(data['ok'])
        self.assertIn('at least two', data['error'])

    def test_deselecting_can_break_the_ups_split(self):
        jobs = [make_job('JC1', 10000, ups=2), make_job('JC2', 6000, ups=2)]
        data = self._evaluate(jobs)
        self.assertFalse(data['ok'])
        self.assertIn('over-production', data['error'])

    def test_deselecting_can_leave_a_smaller_valid_merge(self):
        jobs = [make_job('JC1', 10000), make_job('JC2', 5000), make_job('JC3', 5000)]
        data = self._evaluate(jobs[1:])
        self.assertTrue(data['ok'])
        self.assertEqual(data['savings']['makereadies_saved'], 1)
        self.assertEqual(set(data['items']), {str(jobs[1].id), str(jobs[2].id)})

    def test_dropping_a_job_that_cannot_refill_the_sheet_explains_why(self):
        # 16-up sheet: all six fill it at 5000 sheets. Without the 4-up job the
        # rest cannot take up all 16 ups with whole ups inside 5%.
        qtys = [20000, 10000, 15000, 10000, 5000, 20000]
        jobs = [make_job(f'JC{i}', q, ups=16) for i, q in enumerate(qtys)]
        data = self._evaluate(jobs[:-1])
        self.assertFalse(data['ok'])
        self.assertIn('16 ups', data['error'])

    def test_exact_search_raises_other_jobs_ups_to_fill_the_sheet(self):
        # Proportional rounding can miss splits that an exact search finds.
        jobs = [make_job('JA', 9000, ups=8), make_job('JB', 3000, ups=8)]
        result = allocate_ups(jobs, 8, MergeConfig(), exhaustive=True)
        self.assertIsNotNone(result)
        self.assertEqual(sum(i['allocated_ups'] for i in result['items']), 8)
        self.assertEqual(result['unused_ups'], 0)

    def test_failure_reports_the_minimum_limit_and_a_higher_limit_accepts_it(self):
        qtys = [20000, 10000, 15000, 10000, 5000]
        jobs = [make_job(f'JM{i}', q, ups=16) for i, q in enumerate(qtys)]
        strict = self._evaluate(jobs)
        self.assertFalse(strict['ok'])
        minimum = strict['min_tolerance']
        self.assertIsNotNone(minimum)
        self.assertGreater(minimum, 5)
        relaxed = self.client.get(
            reverse('planning:merge_evaluate'),
            {'job_ids': [j.id for j in jobs], 'tolerance': minimum},
        ).json()
        self.assertTrue(relaxed['ok'])
        self.assertLessEqual(relaxed['worst_overage_pct'], minimum)

    def test_accept_honours_the_chosen_limit(self):
        jobs = [make_job('JT1', 10000, ups=2), make_job('JT2', 7000, ups=2)]
        self.client.post(reverse('planning:merge_accept'), {'job_ids': [j.id for j in jobs]}, follow=True)
        self.assertEqual(MergeGroup.objects.count(), 0)
        self.client.post(
            reverse('planning:merge_accept'),
            {'job_ids': [j.id for j in jobs], 'tolerance': '50'},
            follow=True,
        )
        self.assertEqual(MergeGroup.objects.count(), 1)

    def test_mismatched_specs_are_rejected(self):
        jobs = [make_job('JC1', 10000), make_job('JC2', 10000, material='Duplex Board 350gsm')]
        self.assertFalse(self._evaluate(jobs)['ok'])

    def test_board_renders_a_checkbox_per_job(self):
        make_job('JC1', 10000)
        make_job('JC2', 5000)
        make_job('JC3', 5000)
        body = self.client.get(reverse('planning:merge_board'), {'tab': 'suggestions'}).content.decode()
        self.assertEqual(body.count('name="job_ids"'), 3)

    def test_accept_only_merges_the_ticked_jobs(self):
        jobs = [make_job('JC1', 10000), make_job('JC2', 5000), make_job('JC3', 5000)]
        self.client.post(
            reverse('planning:merge_accept'), {'job_ids': [j.id for j in jobs[1:]]}, follow=True
        )
        group = MergeGroup.objects.get()
        self.assertEqual(group.items.count(), 2)


class MergeDownstreamTests(TestCase):
    def setUp(self):
        user = get_user_model().objects.create_user('planner2', password='pw12345678')
        profile, _ = UserProfile.objects.get_or_create(user=user)
        profile.role = 'planner'
        profile.save()
        self.user = user
        self.client.force_login(user)
        # The soft-coded access-control system (core/permissions.py) has no
        # seed data in a fresh test DB (Role/Permission rows are created by
        # the seed_access_control management command, not by a migration),
        # so grant this test user the specific permission its views require.
        from core.models import Permission, UserPermissionOverride
        permission, _ = Permission.objects.get_or_create(
            code='action.plan', defaults={'name': 'Plan'},
        )
        UserPermissionOverride.objects.get_or_create(
            user=user, permission=permission, defaults={'granted': True},
        )

    def _accept_group(self):
        jobs = [make_job('JC1', 10000), make_job('JC2', 5000), make_job('JC3', 5000)]
        self.client.post(reverse('planning:merge_accept'), {'job_ids': [j.id for j in jobs]}, follow=True)
        return MergeGroup.objects.get(), jobs

    def test_lead_is_largest_ups(self):
        group, jobs = self._accept_group()
        self.assertIsNotNone(group.lead_job)
        lead_item = group.items.get(is_lead=True)
        self.assertEqual(lead_item.allocated_ups, 2)   # the 10000-pc job
        self.assertEqual(group.items.filter(is_lead=True).count(), 1)

    def test_follower_blocked_from_plates(self):
        from planning.services import get_plate_making_prerequisite_errors
        from printing_plates.services import planning_job_should_skip_plate_making
        group, jobs = self._accept_group()
        follower = group.items.filter(is_lead=False).first().planning_job
        self.assertTrue(follower.is_merge_member_follower)
        self.assertTrue(planning_job_should_skip_plate_making(follower))
        errors = get_plate_making_prerequisite_errors(follower)
        self.assertTrue(any('merged into layout' in e for e in errors))

    def test_lead_not_blocked_from_plates(self):
        from printing_plates.services import planning_job_should_skip_plate_making
        group, jobs = self._accept_group()
        self.assertFalse(planning_job_should_skip_plate_making(group.lead_job))

    def test_cancelling_member_dissolves_group(self):
        from planning.services import cancel_planning_job
        group, jobs = self._accept_group()
        follower = group.items.filter(is_lead=False).first().planning_job
        cancel_planning_job(follower, actor=self.user, reason='customer dropped', reason_code='customer_cancelled')
        group.refresh_from_db()
        self.assertEqual(group.status, 'cancelled')

    def test_variance_fix_counts_lead_sheets_at_layout_ups(self):
        """The Fix form must size the missing sheets at the lead's share of the sheet (2),
        not the job card's ups (4), so the packing limit grows enough for the correction."""
        from datetime import date
        from core import variance
        from core.models import Dispatch, JobCard, Production, Sorter
        group, jobs = self._accept_group()
        cards = {job.id: make_card(job) for job in jobs}
        card = cards[group.lead_job.id]
        sorter = Sorter.objects.create(name='S1')
        Production.objects.create(job_card=card, entry_type='printing', date='2026-07-21', shift='A', output_sheets=4900)
        Production.objects.create(job_card=card, entry_type='packing', date='2026-07-22', shift='A',
                                  packing_qty=9800, sorter=sorter)
        JobCard.objects.filter(pk=card.pk).update(status='in_production')
        card = JobCard.objects.get(pk=card.pk)
        Dispatch.objects.create(job_card=card, dc_no='DC-M', dispatch_date=date(2026, 7, 23),
                                dispatch_qty=card.order_qty, created_by=self.user)
        card = JobCard.objects.get(pk=card.pk)
        row = variance.variance_for_job(card)
        self.assertEqual((row['print_ups'], row['missing_print_sheets']), (2, 100))
        self.assertTrue(row['combined_layout'])
        variance.record_correction(card, self.user, entry_date=date(2026, 7, 23), reason='extra printed',
                                   print_sheets=row['missing_print_sheets'], pack_qty=row['gap'], sorter=sorter)
        self.assertIsNone(variance.variance_for_job(JobCard.objects.get(pk=card.pk)))

    def test_printing_split_to_member_cards(self):
        from core.models import JobCard, Production
        group, jobs = self._accept_group()
        cards = {job.id: make_card(job) for job in jobs}
        lead = group.lead_job
        entry = Production.objects.create(
            job_card=cards[lead.id],
            entry_type='printing',
            date='2026-07-21',
            shift='A',
            output_sheets=5000,
        )
        # Lead's own entry recounts at combined-sheet ups (2), not job-card ups (4).
        entry.refresh_from_db()
        self.assertEqual(entry.merge_allocated_ups, 2)
        self.assertEqual(entry.pcs_produced, 10000)

        # Each follower card received a derived entry at its allocated ups (1),
        # and was auto-started out of 'released' so it becomes dispatchable.
        for item in group.items.filter(is_lead=False):
            follower_entries = Production.objects.filter(
                job_card__planning_job=item.planning_job, entry_type='printing',
            )
            self.assertEqual(follower_entries.count(), 1)
            fe = follower_entries.first()
            self.assertEqual(fe.merge_parent_id, entry.id)
            # The member's entry is its share of the run: 1 of 4 ups -> 1,250 of its own sheets (x 4 ups
            # = the 5,000 pieces it got), and a quarter of the run's impressions.
            self.assertEqual(fe.output_sheets, 1250)
            self.assertEqual(fe.pcs_produced, 5000)
            self.assertIsNone(fe.created_by)

            follower_card = cards[item.planning_job_id]
            follower_card.refresh_from_db()
            self.assertEqual(follower_card.status, 'in_production')

        from core.models import JOB_CARD_DISPATCHABLE_STATUSES
        for item in group.items.filter(is_lead=False):
            follower_card = cards[item.planning_job_id]
            self.assertIn(follower_card.status, JOB_CARD_DISPATCHABLE_STATUSES)

    def test_manual_printing_entry_on_follower_is_rejected(self):
        """A follower is printed by the lead's run; hand-entering printing on it
        would double-count the same sheets (which is how operators corrupted
        JC-08-26-PP-1804's figures)."""
        from django.core.exceptions import ValidationError
        from core.models import Production
        group, jobs = self._accept_group()
        cards = {job.id: make_card(job) for job in jobs}
        follower_item = group.items.filter(is_lead=False).first()
        follower_card = cards[follower_item.planning_job_id]
        follower_card.status = 'in_production'
        follower_card.save(update_fields=['status'])

        entry = Production(
            job_card=follower_card,
            entry_type='printing',
            date='2026-07-21',
            shift='A',
            output_sheets=1000,
        )
        with self.assertRaises(ValidationError) as ctx:
            entry.full_clean(exclude=['created_by'])
        message = str(ctx.exception)
        self.assertIn('combined layout', message)
        self.assertIn(group.lead_job.jc_number, message)

    def test_lead_printing_entry_still_allowed(self):
        """The guard above must not catch the lead — it is the one card that
        legitimately carries the combined run."""
        from core.models import Production
        group, jobs = self._accept_group()
        cards = {job.id: make_card(job) for job in jobs}
        lead_card = cards[group.lead_job.id]
        lead_card.status = 'in_production'
        lead_card.save(update_fields=['status'])
        for item in group.items.filter(is_lead=False):
            card = cards[item.planning_job_id]
            card.status = 'in_production'
            card.save(update_fields=['status'])

        entry = Production(
            job_card=lead_card, entry_type='printing',
            date='2026-07-21', shift='A', output_sheets=1000,
        )
        entry.full_clean(exclude=['created_by'])  # must not raise

    def test_follower_packing_entry_not_blocked_by_merge_guard(self):
        """Only printing is shared across the combined sheet — packing stays
        per-job, so the merge guard must never fire for it. Packing has its own
        unrelated ceiling rule; this asserts only that whatever happens, it is
        not the combined-layout rejection."""
        from django.core.exceptions import ValidationError
        from core.models import Production, Sorter
        group, jobs = self._accept_group()
        cards = {job.id: make_card(job) for job in jobs}
        follower_item = group.items.filter(is_lead=False).first()
        follower_card = cards[follower_item.planning_job_id]
        follower_card.status = 'in_production'
        follower_card.save(update_fields=['status'])
        sorter = Sorter.objects.create(name='S1')

        entry = Production(
            job_card=follower_card, entry_type='packing',
            date='2026-07-21', shift='A', packing_qty=10, sorter=sorter,
        )
        try:
            entry.full_clean(exclude=['created_by'])
        except ValidationError as exc:
            self.assertNotIn('combined layout', str(exc))

    def test_split_does_not_recurse(self):
        from core.models import JobCard, Production
        group, jobs = self._accept_group()
        for job in jobs:
            make_card(job, prefix='JCARD2')
        Production.objects.create(
            job_card=group.lead_job.job_card, entry_type='printing',
            date='2026-07-21', shift='A', output_sheets=5000,
        )
        # 1 lead + 2 followers, no cascade beyond that.
        self.assertEqual(Production.objects.filter(entry_type='printing').count(), 3)


class JobCardMergeBannerTests(TestCase):
    """The printed job card must tell the production team what to do."""

    def setUp(self):
        user = get_user_model().objects.create_user('planner3', password='pw12345678')
        profile, _ = UserProfile.objects.get_or_create(user=user)
        profile.role = 'planner'
        profile.save()
        self.user = user
        self.client.force_login(user)
        self.jobs = [make_job('JC1', 10000), make_job('JC2', 5000), make_job('JC3', 5000)]
        for job, awc in zip(self.jobs, ['A-111', 'A-222', 'A-333']):
            set_awc(job, awc)
        self.client.post(
            reverse('planning:merge_accept'),
            {'job_ids': [j.id for j in self.jobs]},
            follow=True,
        )
        self.group = MergeGroup.objects.get()

    def _render_card(self, job):
        from django.template.loader import render_to_string
        from planning.services import build_job_card_merge_context
        return render_to_string('Job Card.html', {
            'job': job,
            'recipe': job.sku_recipe,
            'merge': build_job_card_merge_context(job),
        })

    def test_context_none_for_unmerged_job(self):
        from planning.services import build_job_card_merge_context
        loner = make_job('JC-SOLO', 1000)
        self.assertIsNone(build_job_card_merge_context(loner))

    def test_follower_card_watermarked_and_names_lead(self):
        follower_item = self.group.items.filter(is_lead=False).first()
        html = self._render_card(follower_item.planning_job)
        self.assertIn('DO NOT PRINT SEPARATELY', html)   # watermark
        self.assertIn(self.group.lead_job.jc_number, html)   # flag names the lead
        self.assertNotIn('<div class="merge-banner', html)

    def test_combined_sheet_lists_all_skus(self):
        from django.template.loader import render_to_string
        html = render_to_string(
            'planning/planning_merge_combined_sheet.html', {'group': self.group}
        )
        self.assertIn(self.group.code, html)
        self.assertIn(self.group.artwork_code, html)
        for item in self.group.items.all():
            self.assertIn(item.planning_job.jc_number, html)

    def test_unmerged_card_is_the_plain_card(self):
        loner = make_job('JC-SOLO2', 1000)
        set_awc(loner, 'A-SOLO')
        loner = PlanningJob.objects.get(pk=loner.pk)  # drop the cached (empty) recipe
        html = self._render_card(loner)
        # No merge markers at all on a normal card.
        self.assertNotIn('<div class="merge-watermark', html)
        self.assertNotIn('<div class="merge-flag', html)
        self.assertNotIn('DO NOT PRINT SEPARATELY', html)
        self.assertNotIn('printMerge(', html)          # no old style switcher
        self.assertEqual(html.count('window.print()'), 1)

    def test_merged_card_is_normal_plus_watermark(self):
        """Round 9: merged card stays the familiar single-SKU card + watermark."""
        lead = self.group.lead_job
        html = self._render_card(lead)
        # Watermark + small flag, but NOT the old banner / toolbar / combined table.
        self.assertIn('<div class="merge-watermark', html)
        self.assertIn('DO NOT PRINT SEPARATELY', html)
        self.assertIn('<div class="merge-flag', html)
        self.assertIn(self.group.code, html)
        self.assertNotIn('<div class="merge-banner', html)
        self.assertNotIn('printMerge(', html)
        self.assertNotIn('id="combined-sheet-page"', html)
        # Card body keeps the SKU's own numbers (no combined-run override).
        self.assertNotIn('(combined run)', html)
        self.assertNotIn('(merged:', html)
        # One plain Print button, same as a normal card.
        self.assertEqual(html.count('window.print()'), 1)


class MergePlateUiTests(TestCase):
    def setUp(self):
        user = get_user_model().objects.create_user('plateuser', password='pw12345678')
        profile, _ = UserProfile.objects.get_or_create(user=user)
        profile.role = 'admin'
        profile.save()
        self.user = user
        self.client.force_login(user)
        jobs = [make_job('JC1', 10000), make_job('JC2', 5000), make_job('JC3', 5000)]
        self.client.post(reverse('planning:merge_accept'), {'job_ids': [j.id for j in jobs]}, follow=True)
        self.group = MergeGroup.objects.get()

    def test_merge_info_on_plate_request(self):
        from printing_plates.models import PlateRequest
        req = PlateRequest.objects.create(planning_job=self.group.lead_job)
        self.assertIsNotNone(req.merge_info)
        self.assertEqual(req.merge_info['code'], self.group.code)
        self.assertEqual(req.merge_info['member_count'], 3)

    def test_merge_info_none_for_normal_request(self):
        from printing_plates.models import PlateRequest
        loner = make_job('JC-SOLO', 1000)
        req = PlateRequest.objects.create(planning_job=loner)
        self.assertIsNone(req.merge_info)

    def test_merged_layouts_tab_lists_group(self):
        response = self.client.get(reverse('printing_plates:merged_list'))
        self.assertEqual(response.status_code, 200)
        body = response.content.decode()
        self.assertIn(self.group.code, body)
        self.assertIn(self.group.artwork_code, body)
        for item in self.group.items.all():
            self.assertIn(item.planning_job.jc_number, body)

    def test_plate_request_detail_shows_merge_panel(self):
        from printing_plates.models import PlateRequest
        req = PlateRequest.objects.create(planning_job=self.group.lead_job)
        response = self.client.get(reverse('printing_plates:request_detail', args=[req.pk]))
        self.assertEqual(response.status_code, 200)
        self.assertIn('Combined layout', response.content.decode())


class MergeParallelPathwayTests(TestCase):
    """A job with no merge group must behave exactly as before the feature."""

    def setUp(self):
        user = get_user_model().objects.create_user('normaluser', password='pw12345678')
        profile, _ = UserProfile.objects.get_or_create(user=user)
        profile.role = 'planner'
        profile.save()
        self.user = user
        self.job = make_job('JC-NORMAL', 10000)
        set_awc(self.job, 'A-NORM')
        self.job = PlanningJob.objects.get(pk=self.job.pk)

    def test_merge_flags_are_false(self):
        self.assertIsNone(self.job.active_merge_group)
        self.assertIsNone(self.job.active_merge_item)
        self.assertFalse(self.job.is_merge_lead)
        self.assertFalse(self.job.is_merge_member_follower)

    def test_plate_making_not_blocked(self):
        from planning.services import get_plate_making_prerequisite_errors
        from printing_plates.services import planning_job_should_skip_plate_making
        self.assertFalse(planning_job_should_skip_plate_making(self.job))
        errors = get_plate_making_prerequisite_errors(self.job)
        self.assertFalse(any('merged into layout' in e for e in errors))

    def test_production_entry_is_validated_and_not_split(self):
        from core.models import Production
        card = make_card(self.job, prefix='NORM')
        entry = Production.objects.create(
            job_card=card, entry_type='printing', date='2026-07-21', shift='A', output_sheets=100,
        )
        entry.refresh_from_db()
        self.assertIsNone(entry.merge_allocated_ups)
        self.assertIsNone(entry.merge_parent_id)
        # pcs still counted off the job card's own ups, exactly as before
        self.assertEqual(entry.pcs_produced, 100 * card.ups)
        self.assertEqual(Production.objects.filter(entry_type='printing').count(), 1)

    def test_cancelling_normal_job_touches_no_group(self):
        from planning.services import cancel_planning_job
        cancel_planning_job(self.job, actor=self.user, reason='no longer needed',
                            reason_code='customer_cancelled')
        self.job.refresh_from_db()
        self.assertTrue(self.job.is_cancelled)
        self.assertEqual(MergeGroup.objects.count(), 0)


class MergeEligibilityPlateGuardTests(TestCase):
    """Merging after plates exist saves nothing — those jobs must not be offered."""

    def setUp(self):
        user = get_user_model().objects.create_user('planner4', password='pw12345678')
        profile, _ = UserProfile.objects.get_or_create(user=user)
        profile.role = 'planner'
        profile.save()
        self.client.force_login(user)

    def test_job_with_plate_request_is_still_offered(self):
        # Plates existing is no longer a blocker: the make-ready and setup saving
        # still applies, so the planner decides scrap/retain/exclude at accept.
        from printing_plates.models import PlateRequest
        job = make_job('JC1', 10000)
        make_job('JC2', 5000)
        make_job('JC3', 5000)
        plate = PlateRequest.objects.create(planning_job=job, status=PlateRequest.STATUS_SENT)
        response = self.client.get(reverse('planning:merge_board'), {'tab': 'suggestions'})
        self.assertEqual(response.context['eligible_count'], 3)
        offered = {
            item['job'].id: item['job']
            for suggestion in response.context['suggestions']
            for item in suggestion['allocation']['items']
        }
        self.assertEqual(offered[job.id].existing_plate_request, plate)

    def test_archived_plate_request_does_not_exclude(self):
        from printing_plates.models import PlateRequest
        job = make_job('JC1', 10000)
        make_job('JC2', 5000)
        make_job('JC3', 5000)
        PlateRequest.objects.create(planning_job=job, status=PlateRequest.STATUS_ARCHIVED)
        response = self.client.get(reverse('planning:merge_board'), {'tab': 'suggestions'})
        self.assertEqual(response.context['eligible_count'], 3)

    def test_detail_warns_about_preexisting_member_plates(self):
        from printing_plates.models import PlateRequest
        jobs = [make_job('JC1', 10000), make_job('JC2', 5000), make_job('JC3', 5000)]
        self.client.post(reverse('planning:merge_accept'), {'job_ids': [j.id for j in jobs]}, follow=True)
        group = MergeGroup.objects.get()
        follower = group.items.filter(is_lead=False).first().planning_job
        PlateRequest.objects.create(planning_job=follower, status=PlateRequest.STATUS_SENT)
        response = self.client.get(reverse('planning:merge_detail', args=[group.id]))
        self.assertContains(response, 'Plates still exist for members of this group')
        self.assertContains(response, follower.jc_number)


class MergePlateDispositionTests(TestCase):
    """Existing plates are a decision, not a blocker."""

    def setUp(self):
        user = get_user_model().objects.create_user('planner5', password='pw12345678')
        profile, _ = UserProfile.objects.get_or_create(user=user)
        profile.role = 'admin'
        profile.save()
        self.user = user
        self.client.force_login(user)

    def _jobs_with_plates(self):
        from printing_plates.models import PlateRequest
        jobs = [make_job('JC1', 10000), make_job('JC2', 5000), make_job('JC3', 5000)]
        plates = {}
        for job in jobs:
            plates[job.id] = PlateRequest.objects.create(
                planning_job=job, status=PlateRequest.STATUS_AVAILABLE,
            )
        return jobs, plates

    def test_plated_jobs_are_offered_again(self):
        jobs, _ = self._jobs_with_plates()
        response = self.client.get(reverse('planning:merge_board'), {'tab': 'suggestions'})
        self.assertEqual(response.context['eligible_count'], 3)
        self.assertTrue(response.context['suggestions'])

    def test_scrap_archives_follower_plates(self):
        from printing_plates.models import PlateRequest
        jobs, plates = self._jobs_with_plates()
        payload = {'job_ids': [j.id for j in jobs]}
        for job in jobs:
            payload[f'plate_action_{job.id}'] = 'scrap'
        self.client.post(reverse('planning:merge_accept'), payload, follow=True)
        group = MergeGroup.objects.get()
        for job in jobs:
            plate = PlateRequest.objects.get(pk=plates[job.id].pk)
            if job.id == group.lead_job_id:
                self.assertNotEqual(plate.status, PlateRequest.STATUS_ARCHIVED)
            else:
                self.assertEqual(plate.status, PlateRequest.STATUS_ARCHIVED)
                self.assertFalse(plate.retained_for_reuse)

    def test_retain_parks_plate_for_reuse(self):
        from printing_plates.models import PlateRequest
        from printing_plates.services import get_retained_plate_for_sku
        jobs, plates = self._jobs_with_plates()
        payload = {'job_ids': [j.id for j in jobs]}
        for job in jobs:
            payload[f'plate_action_{job.id}'] = 'retain'
        self.client.post(reverse('planning:merge_accept'), payload, follow=True)
        group = MergeGroup.objects.get()
        follower = group.items.filter(is_lead=False).first().planning_job
        plate = PlateRequest.objects.get(pk=plates[follower.id].pk)
        self.assertTrue(plate.retained_for_reuse)
        self.assertIsNotNone(plate.retained_at)
        self.assertEqual(plate.status, PlateRequest.STATUS_ARCHIVED)
        self.assertEqual(get_retained_plate_for_sku(follower.sku), plate)

    def test_exclude_drops_member_and_reallocates(self):
        jobs, _ = self._jobs_with_plates()
        payload = {'job_ids': [j.id for j in jobs]}
        payload[f'plate_action_{jobs[0].id}'] = 'exclude'   # the 10000-pc job
        payload[f'plate_action_{jobs[1].id}'] = 'scrap'
        payload[f'plate_action_{jobs[2].id}'] = 'scrap'
        self.client.post(reverse('planning:merge_accept'), payload, follow=True)
        group = MergeGroup.objects.get()
        self.assertEqual(group.items.count(), 2)
        self.assertNotIn(jobs[0].id, group.items.values_list('planning_job_id', flat=True))

    def test_excluding_too_many_is_rejected(self):
        jobs, _ = self._jobs_with_plates()
        payload = {'job_ids': [j.id for j in jobs]}
        for job in jobs[:2]:
            payload[f'plate_action_{job.id}'] = 'exclude'
        payload[f'plate_action_{jobs[2].id}'] = 'scrap'
        self.client.post(reverse('planning:merge_accept'), payload, follow=True)
        self.assertEqual(MergeGroup.objects.count(), 0)

    def test_retained_plate_shows_on_hold_tab_and_job_detail(self):
        jobs, _ = self._jobs_with_plates()
        payload = {'job_ids': [j.id for j in jobs]}
        for job in jobs:
            payload[f'plate_action_{job.id}'] = 'retain'
        self.client.post(reverse('planning:merge_accept'), payload, follow=True)
        group = MergeGroup.objects.get()
        follower = group.items.filter(is_lead=False).first().planning_job

        hold = self.client.get(reverse('printing_plates:on_hold_list'))
        self.assertEqual(hold.status_code, 200)
        self.assertIn(follower.sku, hold.content.decode())

        # A NEW job for the same SKU is told the plate set is waiting.
        later = make_job('JC-LATER', 4000, sku=follower.sku)
        detail = self.client.get(reverse('planning:job_detail', args=[later.id]))
        self.assertContains(detail, 'A plate set for this SKU is on hold')


class MergeBlockerTests(TestCase):
    def setUp(self):
        user = get_user_model().objects.create_user('planner6', password='pw12345678')
        profile, _ = UserProfile.objects.get_or_create(user=user)
        profile.role = 'planner'
        profile.save()
        self.client.force_login(user)

    def test_complete_job_has_no_blockers(self):
        from planning.merge_engine import merge_blockers
        self.assertEqual(merge_blockers(make_job('JC1', 10000)), [])

    def test_missing_ups_and_sheet_are_reported(self):
        from planning.merge_engine import merge_blockers
        job = make_job('JC1', 10000, ups=None, print_sheet_size='')
        reasons = merge_blockers(job)
        self.assertTrue(any('UPS missing' in r for r in reasons))
        self.assertTrue(any('Print sheet size missing' in r for r in reasons))

    def test_missing_awc_is_not_a_blocker(self):
        from planning.merge_engine import merge_blockers
        job = make_job('JC-NEWSKU', 10000)   # no SkuRecipe at all, so no AWC
        self.assertEqual(job.awc_no_display, '')
        self.assertEqual(merge_blockers(job), [])

    def test_board_lists_near_miss_job_with_reasons(self):
        make_job('JC1', 10000)
        make_job('JC2', 5000)
        make_job('JC3', 5000)
        make_job('JC-BAD', 5000, ups=None)   # same size/material, missing ups
        response = self.client.get(reverse('planning:merge_board'), {'tab': 'blocked'})
        rows = response.context['blocked_rows']
        self.assertEqual([row['job'].jc_number for row in rows], ['JC-BAD'])
        self.assertTrue(any('UPS missing' in r for r in rows[0]['reasons']))


class MergeLifecycleTests(TestCase):
    """Round 6: artwork -> combined plate -> release-all -> printing."""

    def setUp(self):
        user = get_user_model().objects.create_user('planner7', password='pw12345678')
        profile, _ = UserProfile.objects.get_or_create(user=user)
        profile.role = 'admin'
        profile.save()
        self.user = user
        self.client.force_login(user)

    def _accepted_group(self, n_jobs=3):
        qtys = [10000, 5000, 5000][:n_jobs]
        jobs = [make_job(f'JC{i+1}', q) for i, q in enumerate(qtys)]
        for job in jobs:
            job.application = 'Label'
            job.effective_machine_name and None
            job.save()
        payload = {'job_ids': [j.id for j in jobs]}
        self.client.post(reverse('planning:merge_accept'), payload, follow=True)
        group = MergeGroup.objects.get()
        return group, jobs

    def _make_machine(self):
        from core.models import Machine
        machine, _ = Machine.objects.get_or_create(name='Press-Merge')
        return machine

    def _release_card(self, card):
        card.status = 'production_approved'
        card.save(update_fields=['status'])
        from core.jobcard_service import release_to_production
        release_to_production(card, actor=self.user, reason='test')
        card.refresh_from_db()
        return card

    def test_cancel_allowed_before_combined_plate(self):
        group, jobs = self._accepted_group()
        response = self.client.post(reverse('planning:merge_cancel', args=[group.id]), follow=True)
        group.refresh_from_db()
        self.assertEqual(group.status, 'cancelled')

    def test_legacy_plate_set_no_does_not_block_cancel(self):
        # This is the exact bug the user hit: a repeat SKU's historical
        # plate_set_no text must not read as "plates issued" for the merge.
        group, jobs = self._accepted_group()
        group.lead_job.plate_set_no = '10576'
        group.lead_job.save(update_fields=['plate_set_no'])
        response = self.client.post(reverse('planning:merge_cancel', args=[group.id]), follow=True)
        group.refresh_from_db()
        self.assertEqual(group.status, 'cancelled')

    def test_raise_combined_plate_creates_one_request_on_lead_only(self):
        from printing_plates.models import PlateRequest
        group, jobs = self._accepted_group()
        for job in jobs:
            job.application = 'Label'
            job.machine_name = 'GTO'
            job.front_pass = 1
            job.save()
        # Raising the combined plate requires the layout to be approved first;
        # the approval path itself is covered by MergeLayoutApprovalTests.
        group.status = 'layout_approved'
        group.save(update_fields=['status'])
        response = self.client.post(reverse('planning:merge_raise_plate', args=[group.id]), follow=True)
        group.refresh_from_db()
        requests_on_group_jobs = PlateRequest.objects.filter(
            planning_job__in=[j.id for j in jobs]
        ).exclude(status=PlateRequest.STATUS_ARCHIVED)
        self.assertEqual(requests_on_group_jobs.count(), 1)
        self.assertEqual(requests_on_group_jobs.first().planning_job_id, group.lead_job_id)
        self.assertEqual(group.status, 'artwork_ready')

    def test_raise_combined_plate_is_idempotent(self):
        group, jobs = self._accepted_group()
        for job in jobs:
            job.application = 'Label'
            job.machine_name = 'GTO'
            job.front_pass = 1
            job.save()
        group.status = 'layout_approved'
        group.save(update_fields=['status'])
        self.client.post(reverse('planning:merge_raise_plate', args=[group.id]), follow=True)
        from printing_plates.models import PlateRequest
        count_after_first = PlateRequest.objects.filter(planning_job=group.lead_job_id).exclude(
            status=PlateRequest.STATUS_ARCHIVED
        ).count()
        self.client.post(reverse('planning:merge_raise_plate', args=[group.id]), follow=True)
        count_after_second = PlateRequest.objects.filter(planning_job=group.lead_job_id).exclude(
            status=PlateRequest.STATUS_ARCHIVED
        ).count()
        self.assertEqual(count_after_first, count_after_second)

    def test_cancel_blocked_once_combined_plate_sent(self):
        from printing_plates.models import PlateRequest
        group, jobs = self._accepted_group()
        PlateRequest.objects.create(
            planning_job=group.lead_job, status=PlateRequest.STATUS_SENT,
        )
        response = self.client.post(reverse('planning:merge_cancel', args=[group.id]), follow=True)
        group.refresh_from_db()
        self.assertNotEqual(group.status, 'cancelled')
        self.assertIn('already issued to production', response.content.decode())

    def test_plate_receipt_releases_all_members(self):
        from printing_plates.models import PlateRequest
        group, jobs = self._accepted_group()
        machine = self._make_machine()
        cards = {}
        for job in jobs:
            card = make_card(job)
            card.status = 'production_approved'
            card.save(update_fields=['status'])
            cards[job.id] = card

        plate = PlateRequest.objects.create(
            planning_job=group.lead_job, job_card=cards[group.lead_job_id],
            status=PlateRequest.STATUS_RECEIVED,
        )
        plate.status = PlateRequest.STATUS_AVAILABLE
        plate.save()

        for job in jobs:                                   # the plates landing does not release anything by itself
            cards[job.id].refresh_from_db()
            self.assertEqual(cards[job.id].workflow_status, 'production_approved')
        from printing_plates.services import release_merge_group_to_production

        release_merge_group_to_production(group)           # the planner's release
        for job in jobs:
            cards[job.id].refresh_from_db()
            self.assertEqual(cards[job.id].workflow_status, 'released')
        group.refresh_from_db()
        self.assertEqual(group.status, 'layout_done')

    def test_lead_printing_blocked_until_followers_released(self):
        from core.models import Production
        group, jobs = self._accepted_group()
        # make_card() defaults to status='released'; followers must NOT be
        # released for this test, so build them at qc_approved instead.
        cards = {}
        for job in jobs:
            card = make_card(job)
            if job.id != group.lead_job_id:
                card.status = 'qc_approved'
                card.save(update_fields=['status'])
            cards[job.id] = card
        self._release_card(cards[group.lead_job_id])          # releasing the lead releases the group; undo that for the followers
        from core.models import JobCard
        JobCard.objects.exclude(pk=cards[group.lead_job_id].pk).filter(planning_job__in=jobs).update(status='qc_approved')
        with self.assertRaises(Exception):
            Production.objects.create(
                job_card=cards[group.lead_job_id], entry_type='printing',
                date='2026-07-22', shift='A', output_sheets=1000,
            )

    def test_lead_printing_succeeds_once_all_released(self):
        from core.models import Production
        group, jobs = self._accepted_group()
        cards = {job.id: make_card(job) for job in jobs}
        for job in jobs:
            self._release_card(cards[job.id])
        entry = Production.objects.create(
            job_card=cards[group.lead_job_id], entry_type='printing',
            date='2026-07-22', shift='A', output_sheets=1000,
        )
        self.assertIsNotNone(entry.pk)
        self.assertEqual(Production.objects.filter(entry_type='printing').count(), len(jobs))


class MergeLayoutApprovalTests(TestCase):
    """Round 7: group-level production gate replaces per-SKU release."""

    def setUp(self):
        user = get_user_model().objects.create_user('planner8', password='pw12345678')
        profile, _ = UserProfile.objects.get_or_create(user=user)
        profile.role = 'admin'
        profile.save()
        self.user = user
        self.client.force_login(user)

    def _complete_master(self, job):
        SkuRecipe.objects.update_or_create(sku=job.sku, defaults={
            'awc_no': f'A-{job.jc_number}', 'material': job.material,
            'color_spec': '4', 'application': 'Label', 'product_type': 'Sticker',
            'size_w_mm': job.size_w_mm, 'size_h_mm': job.size_h_mm,
            'print_sheet_size': job.print_sheet_size, 'purchase_sheet_size': job.purchase_sheet_size,
            'ups': job.ups, 'purchase_sheet_ups': 4, 'die_cutting': 'Kiss', 'print_passes': 1,
            'job_name': job.sku,
        })

    def _accepted_group(self, complete_master=True):
        jobs = [make_job('JC1', 10000), make_job('JC2', 5000), make_job('JC3', 5000)]
        for job in jobs:
            job.application = 'Label'
            job.machine_name = 'GTO'
            job.front_pass = 1
            job.save()
            if complete_master:
                self._complete_master(job)
        self.client.post(reverse('planning:merge_accept'), {'job_ids': [j.id for j in jobs]}, follow=True)
        return MergeGroup.objects.get(), jobs

    def _approve_through_qc_and_pm(self, group):
        from core.jobcard_service import approve_pm, approve_qc

        lead = group.lead_job.job_card
        lead.refresh_from_db()
        approve_qc(lead)
        approve_pm(lead)

    def test_releasing_the_lead_before_approval_is_refused_and_a_rejection_moves_the_whole_group(self):
        from core.jobcard_service import reject_qc, release_to_production
        from django.core.exceptions import ValidationError

        group, jobs = self._accepted_group()
        self._approve(group)
        lead = group.lead_job.job_card
        lead.refresh_from_db()
        with self.assertRaises(ValidationError):
            release_to_production(lead)
        reject_qc(lead, reason='spec')
        for item in group.items.select_related('planning_job__job_card'):
            item.planning_job.job_card.refresh_from_db()
            self.assertEqual(item.planning_job.job_card.workflow_status, 'qc_rejected')

    def _approve(self, group):
        return self.client.post(
            reverse('planning:merge_approve_layout', args=[group.id]),
            {'combined_wastage': 200, 'material_origin': 'local'}, follow=True,
        )

    def test_approve_refuses_when_master_incomplete(self):
        from planning.services import approve_merge_layout
        from django.core.exceptions import ValidationError
        group, jobs = self._accepted_group(complete_master=False)
        with self.assertRaises(ValidationError):
            approve_merge_layout(group, actor=self.user, combined_wastage=200, material_origin='local')
        group.refresh_from_db()
        self.assertEqual(group.status, 'accepted')

    def test_approve_requires_wastage_and_material_origin(self):
        from planning.services import approve_merge_layout
        from django.core.exceptions import ValidationError
        group, jobs = self._accepted_group()
        with self.assertRaises(ValidationError):
            approve_merge_layout(group, actor=self.user)  # no wastage/origin
        group.refresh_from_db()
        self.assertEqual(group.status, 'accepted')

    def test_approve_divides_wastage_and_reflects_origin(self):
        group, jobs = self._accepted_group()
        self._approve(group)
        members = [i.planning_job for i in group.items.select_related('planning_job')]
        self.assertEqual(sum(m.wastage_sheets for m in members), 200)
        self.assertTrue(all(m.purchase_material_origin == 'local' for m in members))

    def test_approve_hands_off_to_designer(self):
        from printing_plates.models import PlateRequest
        group, jobs = self._accepted_group()
        self._approve(group)
        group.refresh_from_db()
        # Approval submits the combined layout to the approval queue (QC next, as one item: every card follows
        # the lead) AND auto-creates the combined plate into the designer's queue.
        self.assertEqual(group.status, 'artwork_requested')
        for item in group.items.select_related('planning_job__job_card'):
            self.assertEqual(item.planning_job.job_card.workflow_status, 'pending_qc')
        plate = PlateRequest.objects.filter(planning_job=group.lead_job_id).exclude(
            status=PlateRequest.STATUS_ARCHIVED
        ).first()
        self.assertIsNotNone(plate)
        self.assertEqual(plate.awc_no, group.artwork_code)

    def test_no_combined_plate_before_approval(self):
        from printing_plates.models import PlateRequest
        group, jobs = self._accepted_group()
        self.assertFalse(
            PlateRequest.objects.filter(planning_job=group.lead_job_id).exclude(
                status=PlateRequest.STATUS_ARCHIVED
            ).exists()
        )

    def test_plate_receipt_releases_all_after_approval(self):
        from printing_plates.models import PlateRequest
        group, jobs = self._accepted_group()
        self._approve(group)  # auto-creates the plate
        plate = PlateRequest.objects.filter(planning_job=group.lead_job_id).exclude(
            status=PlateRequest.STATUS_ARCHIVED
        ).first()
        plate.status = PlateRequest.STATUS_AVAILABLE
        plate.save()
        for item in group.items.select_related('planning_job__job_card'):          # plates received: still waiting for QC / PM / planner
            item.planning_job.job_card.refresh_from_db()
            self.assertEqual(item.planning_job.job_card.workflow_status, 'pending_qc')
        from printing_plates.services import release_merge_group_to_production

        released, blocked = release_merge_group_to_production(group)               # not approved yet: nothing is forced
        self.assertEqual(released, [])
        self.assertTrue(blocked)
        self._approve_through_qc_and_pm(group)
        for item in group.items.select_related('planning_job__job_card'):          # QC and PM approval of the lead moved every card
            item.planning_job.job_card.refresh_from_db()
            self.assertEqual(item.planning_job.job_card.workflow_status, 'production_approved')
        released, blocked = release_merge_group_to_production(group)               # the planner releases ONE item: all go at once
        self.assertEqual((len(released), blocked), (len(jobs), []))
        for item in group.items.select_related('planning_job__job_card'):
            item.planning_job.job_card.refresh_from_db()
            self.assertEqual(item.planning_job.job_card.workflow_status, 'released')

    def test_group_advances_to_artwork_ready_on_send(self):
        from printing_plates.models import PlateRequest
        group, jobs = self._accepted_group()
        self._approve(group)
        plate = PlateRequest.objects.filter(planning_job=group.lead_job_id).exclude(
            status=PlateRequest.STATUS_ARCHIVED
        ).first()
        plate.status = PlateRequest.STATUS_SENT
        plate.save()
        group.refresh_from_db()
        self.assertEqual(group.status, 'artwork_ready')

    def test_merge_context_carries_combined_run(self):
        from planning.services import build_job_card_merge_context
        group, jobs = self._accepted_group()
        ctx = build_job_card_merge_context(group.lead_job)
        self.assertEqual(ctx['run_sheets'], group.run_sheets)
        self.assertEqual(ctx['total_sheet_ups'], group.total_sheet_ups)
        self.assertEqual(ctx['combined_impressions'], group.run_sheets * 1)

    def test_lead_card_is_normal_with_watermark(self):
        """Round 9: the printed card is the familiar single-SKU card + watermark;
        combined-run figures live only on the separate Combined Layout Sheet."""
        from django.template.loader import render_to_string
        from planning.services import build_job_card_merge_context
        group, jobs = self._accepted_group()
        lead = group.lead_job
        html = render_to_string('Job Card.html', {
            'job': lead, 'recipe': lead.sku_recipe,
            'merge': build_job_card_merge_context(lead),
        })
        self.assertNotIn('(combined run)', html)          # card keeps standalone numbers
        self.assertIn('DO NOT PRINT SEPARATELY', html)    # watermark instead
        sheet = render_to_string('planning/planning_merge_combined_sheet.html', {'group': group})
        self.assertIn(str(group.run_sheets), sheet)       # combined run lives here

    def test_approved_lead_can_print_and_split_lands_on_all(self):
        from core.models import Production
        from printing_plates.models import PlateRequest
        group, jobs = self._accepted_group()
        self._approve(group)  # auto-creates the combined plate on the lead
        plate = PlateRequest.objects.filter(planning_job=group.lead_job_id).exclude(
            status=PlateRequest.STATUS_ARCHIVED
        ).first()
        plate.status = PlateRequest.STATUS_AVAILABLE
        plate.save()
        from printing_plates.services import release_merge_group_to_production

        self._approve_through_qc_and_pm(group)
        release_merge_group_to_production(group)  # the planner releases the combined run: all member cards

        lead_card = group.lead_job.job_card
        lead_card.refresh_from_db()
        entry = Production.objects.create(
            job_card=lead_card, entry_type='printing',
            date='2026-07-22', shift='A', output_sheets=group.run_sheets,
        )
        self.assertEqual(Production.objects.filter(entry_type='printing').count(), len(jobs))
        # Lead recounts at its combined-sheet ups (2), not standalone 14.
        entry.refresh_from_db()
        self.assertEqual(entry.merge_allocated_ups, 2)


class MergedJobsQueueVisibilityTests(TestCase):
    """Round 10: merged jobs stay hidden by default but are always findable."""

    def setUp(self):
        user = get_user_model().objects.create_user('planner10', password='pw12345678')
        profile, _ = UserProfile.objects.get_or_create(user=user)
        profile.role = 'admin'
        profile.save()
        self.user = user
        self.client.force_login(user)
        jobs = [make_job('JC1', 10000), make_job('JC2', 5000), make_job('JC3', 5000)]
        self.client.post(reverse('planning:merge_accept'), {'job_ids': [j.id for j in jobs]}, follow=True)
        self.group = MergeGroup.objects.get()
        self.member_jc = self.group.items.first().planning_job.jc_number

    def test_default_queue_hides_merged_jobs(self):
        response = self.client.get(reverse('planning:jobs'))
        self.assertNotContains(response, self.member_jc)
        self.assertContains(response, 'Merged (3)')
        self.assertContains(response, 'hidden here to keep the queue clean')

    def test_search_surfaces_a_merged_job(self):
        response = self.client.get(reverse('planning:jobs'), {'q': self.member_jc})
        self.assertContains(response, self.member_jc)
        self.assertContains(response, 'Merged \xb7')  # the row badge

    def test_merged_chip_lists_only_merged_jobs(self):
        response = self.client.get(reverse('planning:jobs'), {'merged': '1'})
        self.assertContains(response, self.member_jc)
        self.assertContains(response, 'Showing')
        self.assertContains(response, self.group.code)


class MergeEntryAccountingTests(TestCase):
    """Jobs printed on a combined layout: who added the entry, and sheets/pieces measured at the job's share."""

    setUp = MergeDownstreamTests.setUp
    _accept_group = MergeDownstreamTests._accept_group

    def _lead_run(self, **fields):
        from core.models import Production

        group, jobs = self._accept_group()
        cards = {job.id: make_card(job) for job in jobs}
        entry = Production.objects.create(
            job_card=cards[group.lead_job.id], entry_type='printing', date='2026-07-21', shift='A',
            output_sheets=5000, created_by=self.user, **fields,
        )
        return group, cards, entry

    def _follower_entry(self, group, cards):
        from core.models import Production

        item = group.items.filter(is_lead=False).first()
        return cards[item.planning_job_id], Production.objects.get(job_card=cards[item.planning_job_id], entry_type='printing')

    def test_split_entries_are_written_by_the_system_not_a_person(self):
        from core.models import Production

        group, cards, entry = self._lead_run()
        children = Production.objects.filter(merge_parent=entry)
        self.assertEqual(children.count(), 2)
        self.assertEqual({c.created_by_id for c in children}, {None})
        self.assertEqual(entry.created_by_id, self.user.id)

    def test_the_run_is_divided_across_members_by_share(self):
        from core.models import Production

        group, cards, entry = self._lead_run(waste_sheets=80, impressions=5000)
        entry.refresh_from_db()
        by_job = {p.job_card_id: p for p in Production.objects.filter(entry_type='printing')}
        # shares of the 4-up sheet: lead 2, followers 1 + 1.  Card ups 4.
        lead = by_job[cards[group.lead_job.id].id]
        followers = [by_job[c.id] for jid, c in cards.items() if jid != group.lead_job.id]
        self.assertEqual([f.impressions for f in followers], [1250, 1250])      # 5,000 x 1/4 each
        self.assertEqual([f.waste_sheets for f in followers], [20, 20])         # 80 x 1/4 each
        self.assertEqual([f.output_sheets for f in followers], [1250, 1250])    # 5,000 x 1/4 each
        # pieces add up to the run: lead 5,000 x 2 ups + followers 1,250 x 4 ups each
        pieces = lead.pcs_produced + sum(f.pcs_produced for f in followers)
        self.assertEqual(pieces, 5000 * 4)

    def test_editing_the_lead_entry_carries_to_members_and_archiving_removes_them(self):
        from core.models import Production

        group, cards, entry = self._lead_run(impressions=5000)
        entry.output_sheets = 4000
        entry.impressions = 4000
        entry.save()
        children = Production.objects.filter(merge_parent=entry)
        self.assertEqual({c.output_sheets for c in children}, {1000})
        self.assertEqual({c.impressions for c in children}, {1000})
        entry.is_active = False
        entry.save()
        self.assertEqual(Production.objects.filter(merge_parent=entry, is_active=True).count(), 0)

    def test_old_style_member_entries_are_converted_by_the_rebalance_command(self):
        from io import StringIO

        from django.core.management import call_command

        from core.models import Production

        group, cards, entry = self._lead_run(impressions=5000)
        # Put the members back to how they used to be written: full sheets, no impressions, merge ups marked.
        Production.objects.filter(merge_parent=entry).update(output_sheets=5000, impressions=0, merge_allocated_ups=1)
        out = StringIO()
        call_command('rebalance_merge_entries', stdout=out)
        self.assertIn('Would convert 2 of 2', out.getvalue())
        self.assertEqual({c.output_sheets for c in Production.objects.filter(merge_parent=entry)}, {5000})
        call_command('rebalance_merge_entries', '--apply', stdout=out)
        children = Production.objects.filter(merge_parent=entry)
        self.assertEqual({c.output_sheets for c in children}, {1250})
        self.assertEqual({c.impressions for c in children}, {1250})
        call_command('rebalance_merge_entries', '--apply', stdout=out)            # running again changes nothing
        self.assertEqual({c.output_sheets for c in Production.objects.filter(merge_parent=entry)}, {1250})

    def test_sheets_are_measured_at_the_jobs_own_ups_against_its_plan(self):
        group, cards, entry = self._lead_run()
        card, follower = self._follower_entry(group, cards)
        # 5,000 press sheets, but this job owns 1 of the 4 ups on its standalone sheet -> 1,250 of its own sheets.
        self.assertEqual(follower.standalone_total_sheets, 1250)
        self.assertEqual(card.sheets_consumed_standalone, 1250)
        card.total_sheet_quantity = 1500          # plan at its own ups
        card.save()
        self.assertEqual(card.extra_sheets_used, 0)   # raw sheets (5,000) would have read as 3,500 over
        card.total_sheet_quantity = 1000
        card.save()
        self.assertEqual(card.extra_sheets_used, 250)

    def test_ordinary_entries_are_unchanged(self):
        from core.models import JobCard, Machine, Production

        job = make_job('JCX', 1000)
        card = make_card(job)
        entry = Production.objects.create(
            job_card=card, entry_type='printing', date='2026-07-21', shift='A', output_sheets=300, waste_sheets=20,
        )
        self.assertEqual(entry.standalone_total_sheets, 320)

    def test_waste_pieces_use_the_merge_share_not_the_card_ups(self):
        from core.services import compute_job_card_wastage_metrics

        group, cards, entry = self._lead_run(waste_sheets=100)
        lead_card = cards[group.lead_job.id]
        lead_card.ups = 21                         # the standalone sheet is 21-up, the job owns 2 of the combined sheet
        lead_card.save()
        self.assertEqual(compute_job_card_wastage_metrics(lead_card)['printing_waste_pcs'], 200)   # 100 x 2, not 100 x 21

    def test_daily_production_counts_the_press_sheets_once_and_pieces_per_job(self):
        from django.test import RequestFactory

        from reports.services import build_daily_production_context

        group, cards, entry = self._lead_run(impressions=5000)
        request = RequestFactory().get('/reports/daily-production/?date_from=2026-07-21&date_to=2026-07-21')
        request.user = self.user
        totals = build_daily_production_context(request)['totals']
        self.assertEqual(totals['impressions'], 5000)                    # the run's impressions once, not plus the members' shares
        self.assertEqual(totals['output_sheets'], 5000)                  # the 5,000 sheets that ran, not 3 x 5,000
        self.assertEqual(totals['printed_pcs'], 5000 * (2 + 1 + 1))      # pieces: each job at its own share

    def test_daily_production_also_reports_each_day_shift_by_shift(self):
        from django.test import RequestFactory

        from core.models import Production
        from reports.services import build_daily_production_context

        group, cards, entry = self._lead_run(impressions=5000)                    # shift A
        Production.objects.create(
            job_card=cards[group.lead_job.id], entry_type='printing', date='2026-07-21', shift='B',
            output_sheets=1000, impressions=1000, created_by=self.user,
        )
        request = RequestFactory().get('/reports/daily-production/?date_from=2026-07-21&date_to=2026-07-21')
        request.user = self.user
        data = build_daily_production_context(request)
        by_shift = {r['shift']: r for r in data['printing_day_shift_rows']}
        self.assertEqual(set(by_shift), {'A', 'B'})
        self.assertEqual(by_shift['A']['output_sheets'], 5000)
        self.assertEqual(by_shift['B']['output_sheets'], 1000)
        self.assertEqual(by_shift['A']['shift_label'], 'Shift A')
        # the combined row is the sum of its shifts
        self.assertEqual(data['printing_rows'][0]['output_sheets'], 6000)
        overview = {r['shift']: r for r in data['overview_shift_rows']}
        self.assertEqual(overview['B']['printed_sheets'] if 'printed_sheets' in overview['B'] else overview['B']['output_sheets'], 1000)

    def test_daily_production_exports_include_the_shift_rows(self):
        from django.test import RequestFactory

        from core.models import Production
        from reports.services import build_daily_production_context

        group, cards, entry = self._lead_run(impressions=5000)
        Production.objects.create(
            job_card=cards[group.lead_job.id], entry_type='printing', date='2026-07-21', shift='B',
            output_sheets=1000, impressions=1000, created_by=self.user,
        )
        for tab in ('overview', 'printing'):
            request = RequestFactory().get(f'/reports/daily-production/?date_from=2026-07-21&date_to=2026-07-21&tab={tab}')
            request.user = self.user
            data = build_daily_production_context(request)
            self.assertIn('shift_label', data['headers'])
            self.assertEqual(data['header_labels']['shift_label'], 'Shift')
            shifts = [row['shift_label'] for row in data['export_rows']]
            self.assertEqual(shifts, ['All shifts', 'Shift A', 'Shift B'])
            sheets = [row['output_sheets'] for row in data['export_rows']]
            self.assertEqual(sheets, [6000, 5000, 1000])

    def test_records_header_totals_follow_the_rows_when_only_member_rows_match(self):
        from core.models import Production

        group, cards, entry = self._lead_run(impressions=5000)
        from core.models import Permission, UserPermissionOverride

        admin = get_user_model().objects.create_superuser('records_admin', password='pw12345678')
        permission, _ = Permission.objects.get_or_create(
            code='action.view_production_records', defaults={'name': 'View production records'},
        )
        UserPermissionOverride.objects.get_or_create(user=admin, permission=permission, defaults={'granted': True})
        UserProfile.objects.get_or_create(user=admin)
        self.client.force_login(admin)
        follower_card = next(c for jid, c in cards.items() if jid != group.lead_job.id)
        member = Production.objects.get(job_card=follower_card, entry_type='printing')

        only_member = self.client.get(reverse('production_records'), {'q': follower_card.job_card_no, 'date_from': '2026-07-21', 'date_to': '2026-07-21'})
        self.assertEqual(only_member.context['filtered_output_total'], member.output_sheets)
        self.assertEqual(only_member.context['filtered_impressions_total'], member.impressions)
        self.assertGreater(member.output_sheets, 0)

        everything = self.client.get(reverse('production_records'), {'date_from': '2026-07-21', 'date_to': '2026-07-21'})
        self.assertEqual(everything.context['filtered_output_total'], 5000)        # the run once, not plus the members
        self.assertEqual(everything.context['filtered_impressions_total'], 5000)
