from django.urls import path
from django.views.generic import RedirectView

from . import views

app_name = 'maintenance'

urlpatterns = [
    path('', views.dashboard, name='dashboard'),
    # Old bookmarks and notifications keep working.
    path('records/', RedirectView.as_view(pattern_name='maintenance:dashboard', query_string=True), name='record_list'),
    path('records/report/', views.complaint_create, name='complaint_create'),
    path('records/<int:pk>/', views.record_detail, name='record_detail'),
    path('records/<int:pk>/action/', views.record_action, name='record_action'),
    path('records/<int:pk>/attachments/add/', views.attachment_add, name='attachment_add'),
    path('requests/', views.requests_view, name='requests'),
    path('downtime/', views.downtime_list, name='downtime_list'),
    path('pm-plans/', views.pm_plan_list, name='pm_plan_list'),
    path('pm-plans/new/', views.pm_plan_form, name='pm_plan_create'),
    path('pm-plans/<int:pk>/edit/', views.pm_plan_form, name='pm_plan_edit'),
    path('pm-plans/<int:pk>/toggle/', views.pm_plan_toggle, name='pm_plan_toggle'),
    path('pm-plans/<int:pk>/service-now/', views.pm_plan_service_now, name='pm_plan_service_now'),
    path('reports/', views.reports, name='reports'),
]
