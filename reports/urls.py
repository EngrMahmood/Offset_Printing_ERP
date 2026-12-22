from django.urls import path
from django.urls import include

from . import views

app_name = 'reports'

urlpatterns = [
    path('', views.reports_home, name='home'),
    path('api/', include(('reports.api.urls', 'reports_api'), namespace='reports_api')),
    path('kpi-scorecard/save-note/', views.kpi_scorecard_save_note, name='kpi_save_note'),
    path('hourly-report/', views.hourly_report_page, name='hourly_report'),
    path('hourly-report/image/', views.hourly_report_image, name='hourly_report_image'),
    path('hourly-report/share/', views.hourly_report_share, name='hourly_report_share'),
    path('daily-dispatch-report/', views.daily_dispatch_report_page, name='daily_dispatch_report'),
    path('plate-report/', views.plate_report_page, name='plate_report'),
    path('daily-dispatch-report/excel/', views.daily_dispatch_report_excel, name='daily_dispatch_report_excel'),
    path('operator-efficiency/board/', views.operator_board, name='operator_board'),
    path('sku-history/suggest/', views.sku_suggest, name='sku_suggest'),
    path('<slug:report_type>/', views.report_detail, name='detail'),
]
