"""Set the WIP status of finished (completed / closed) job cards to 'Completed'.

A WIP status chosen by hand (Cutting, UV Coating ...) is never replaced by the automatic updates, and closing a job did
not reset it, so finished jobs kept showing a stage they had long left. New completions and closings now set
'Completed' themselves (core.jobcard_service.transition_job_card_status); this cleans up the jobs that finished before.

Dry run by default: it only counts. Pass --apply to change them. --days limits it to job cards touched in that many days.
"""
from datetime import timedelta

from django.core.management.base import BaseCommand
from django.db.models import Count
from django.utils import timezone

from core.models import JobCardWipStatus
from production.wip_service import update_wip_status_for_job


class Command(BaseCommand):
    help = "Set the WIP status of completed/closed job cards to 'Completed' (dry run unless --apply)."

    def add_arguments(self, parser):
        parser.add_argument('--days', type=int, default=0, help='Only job cards updated in the last N days (0 = all, the default).')
        parser.add_argument('--apply', action='store_true', help='Make the change. Without it nothing is changed.')

    def handle(self, *args, **options):
        qs = (
            JobCardWipStatus.objects
            .filter(job_card__status__in=('completed', 'closed'), job_card__is_active=True)
            .exclude(status__name='Completed')
            .select_related('job_card', 'status')
        )
        if options['days']:
            qs = qs.filter(job_card__updated_at__gte=timezone.now() - timedelta(days=options['days']))
        rows = list(qs)
        by_name = dict(qs.values_list('status__name').annotate(n=Count('id')).order_by('-n'))
        scope = f"last {options['days']} days" if options['days'] else 'all time'
        self.stdout.write(f"{len(rows)} finished job card(s) not showing Completed ({scope}): {by_name}")
        if not options['apply']:
            self.stdout.write('Dry run - nothing changed. Re-run with --apply to set them to Completed.')
            return
        changed = 0
        for row in rows:
            if update_wip_status_for_job(row.job_card, 'Completed', user=None, is_manual=False, force=True):
                changed += 1
        self.stdout.write(self.style.SUCCESS(f'Set {changed} job card(s) to Completed.'))
