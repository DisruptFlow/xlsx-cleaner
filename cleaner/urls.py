from django.urls import path
from . import views

urlpatterns = [
    path('', views.index, name='index'),
    path('analyze/', views.analyze, name='analyze'),
    path('clean/', views.clean, name='clean'),
    path('unlock-vba/', views.unlock_vba, name='unlock_vba'),
    path('inspect-links/', views.inspect_links, name='inspect_links'),
    path('analyze-macros/', views.analyze_macros_view, name='analyze_macros'),
    path('macros-fix-report/', views.macros_fix_report_view, name='macros_fix_report'),
]
