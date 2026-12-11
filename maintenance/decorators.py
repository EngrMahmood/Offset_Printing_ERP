from functools import wraps

from django.contrib.auth.decorators import login_required
from django.core.exceptions import PermissionDenied

from core.navigation import get_nav_permissions

from .permissions import is_maintenance_staff


def maintenance_required(view_func):
    @login_required
    @wraps(view_func)
    def _wrapped(request, *args, **kwargs):
        if not get_nav_permissions(request).get('can_access_maintenance'):
            raise PermissionDenied
        return view_func(request, *args, **kwargs)

    # Gates on the soft-coded nav.maintenance Permission — configurable from
    # Settings -> Roles & Access Control.
    _wrapped._rbac_configurable = True
    return _wrapped


def maintenance_requests_required(view_func):
    """The Requests screen: the whole module, or the requests-only permission."""
    @login_required
    @wraps(view_func)
    def _wrapped(request, *args, **kwargs):
        if not get_nav_permissions(request).get('can_access_maintenance_requests'):
            raise PermissionDenied
        return view_func(request, *args, **kwargs)

    _wrapped._rbac_configurable = True
    return _wrapped


def maintenance_staff_required(view_func):
    """Screens for the people who run maintenance or approve it (see
    permissions.STAFF_ROLES), not for whoever merely reported a problem."""
    @login_required
    @wraps(view_func)
    def _wrapped(request, *args, **kwargs):
        nav = get_nav_permissions(request)
        if not (nav.get('can_access_maintenance') and is_maintenance_staff(request.user)):
            raise PermissionDenied
        return view_func(request, *args, **kwargs)

    _wrapped._rbac_hardcoded = True
    return _wrapped
