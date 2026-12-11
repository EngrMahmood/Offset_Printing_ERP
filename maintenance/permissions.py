"""Central role / object-level checks for the maintenance module.

Module access itself is the soft-coded ``nav.maintenance`` permission
(see ``decorators.maintenance_required``). These helpers decide who may do what:

* work (start, parts, done, plans): maintenance engineers and managers
* approve / "still not fixed": production and managers
"""
from django.core.exceptions import PermissionDenied

WORK_ROLES = ('admin', 'manager', 'maintenance_engineer')
APPROVE_ROLES = ('admin', 'manager', 'production', 'production_manager')
# Who sees every ticket, the downtime and the reports.
STAFF_ROLES = tuple(sorted(set(WORK_ROLES) | set(APPROVE_ROLES)))


def role_of(user):
    profile = getattr(user, 'profile', None)
    return (getattr(profile, 'role', '') or '').strip().lower()


def _has_role(user, roles):
    return bool(getattr(user, 'is_superuser', False) or role_of(user) in roles)


def can_work(user):
    return _has_role(user, WORK_ROLES)


def can_approve(user):
    return _has_role(user, APPROVE_ROLES)


def is_maintenance_staff(user):
    return _has_role(user, STAFF_ROLES)


def can_view_record(user, record):
    """Staff see every ticket; everyone else only the tickets they reported."""
    return is_maintenance_staff(user) or record.reported_by_id == user.id


def require_record_access(user, record):
    if not can_view_record(user, record):
        raise PermissionDenied
