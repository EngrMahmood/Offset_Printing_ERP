"""Start the new maintenance workflow with an empty board.

Run without --apply first: it only reports what would change. Old tickets, downtime and
preventive plans are hidden (archived), never deleted. Item Requests are not touched.
Take a database backup before --apply.
"""
from django.contrib.auth import get_user_model
from django.core.management.base import BaseCommand, CommandError
from django.db import transaction
from django.utils import timezone

from core.models import Notification, Permission, Role, UserPermissionOverride
from maintenance.models import DowntimePhase, MachineDowntime, MaintenanceRecord, PreventiveMaintenancePlan

SHEET_TABS = (
    'maintenance.MaintenanceRecord', 'maintenance.MaintenanceSparePart',
    'maintenance.MaintenanceServiceJob', 'maintenance.MachineDowntime',
)
MODULE_ROLES = ('maintenance_engineer', 'manager', 'production', 'production_manager')


class Command(BaseCommand):
    help = 'Hide old maintenance data and set up access for the new workflow. Dry run unless --apply is given.'

    def add_arguments(self, parser):
        parser.add_argument('--apply', action='store_true', help='Make the changes.')
        parser.add_argument('--requests-user', action='append', default=[], metavar='USERNAME',
                            help='Give this user the Requests screen only. Repeat for more users.')

    def handle(self, *args, **options):
        users = []
        for name in options['requests_user']:
            user = get_user_model().objects.filter(username__iexact=name, is_active=True).first()
            if user is None:
                raise CommandError(f'No active user "{name}". Nothing was changed.')
            users.append(user)

        tickets = MaintenanceRecord.objects.all()
        downtimes = MachineDowntime.objects.all()
        plans = PreventiveMaintenancePlan.objects.all()
        without_access = [
            role for role in Role.objects.filter(slug__in=MODULE_ROLES)
            if not role.permissions.filter(code='nav.maintenance').exists()
        ]
        self.stdout.write(f'Tickets to hide: {tickets.count()}')
        self.stdout.write(f'Downtime entries to hide: {downtimes.count()} ({downtimes.filter(end_at__isnull=True).count()} still running)')
        self.stdout.write(f'Preventive plans to switch off and hide: {plans.count()}')
        self.stdout.write(f'Roles to give the Maintenance module: {", ".join(r.slug for r in without_access) or "none"}')
        self.stdout.write(f'Users to give the Requests screen: {", ".join(u.username for u in users) or "none"}')
        if not options['apply']:
            self.stdout.write(self.style.WARNING('Dry run: nothing changed. Run again with --apply.'))
            return

        now = timezone.now()
        with transaction.atomic():
            DowntimePhase.objects.filter(downtime__in=downtimes, ended_at__isnull=True).update(ended_at=now)
            MachineDowntime.objects.filter(end_at__isnull=True).update(end_at=now, closed_reason='Archived at go-live')
            MachineDowntime.objects.all().update(archived_at=now)
            Notification.objects.filter(event_type__startswith='maintenance.', is_read=False).update(is_read=True)
            plans.update(is_active=False, archived_at=now)
            hidden = MaintenanceRecord.objects.all().update(archived_at=now)

            module, _ = Permission.objects.get_or_create(code='nav.maintenance', defaults={'name': 'Maintenance'})
            for role in without_access:
                role.permissions.add(module)
            requests_only, _ = Permission.objects.get_or_create(
                code='nav.maintenance_requests',
                defaults={'name': 'Maintenance requests only', 'category': module.category},
            )
            for user in users:
                UserPermissionOverride.objects.update_or_create(
                    user=user, permission=requests_only, defaults={'granted': True})
        self.stdout.write(self.style.SUCCESS(f'Done: {hidden} ticket(s) hidden.'))
        self._clear_sheet_tabs()

    def _clear_sheet_tabs(self):
        from sheets_sync.models import SheetsRowIndex, SheetsSyncSetting

        if not SheetsSyncSetting.get_settings().enabled:
            self.stdout.write('Google Sheets sync is off: clear the four maintenance tabs by hand if they exist.')
            return
        from sheets_sync import client
        from sheets_sync.registry import get_registry_entry

        try:
            spreadsheet = client.open_spreadsheet()
            for path in SHEET_TABS:
                entry = get_registry_entry(path)
                worksheet = client.get_or_create_worksheet(spreadsheet, entry['tab_name'], entry['headers'])
                if worksheet.row_count > 1:
                    worksheet.batch_clear([f'2:{worksheet.row_count}'])
                SheetsRowIndex.objects.filter(tab_name=entry['tab_name']).delete()
                self.stdout.write(f'Cleared sheet tab: {entry["tab_name"]}')
        except Exception as exc:
            self.stderr.write(f'Google Sheet tabs were NOT cleared: {exc}')
