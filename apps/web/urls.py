from django.urls import path
from apps.web import views

urlpatterns = [
    # Public Landing Page & Health Check
    path('', views.landing, name='landing'),
    path('healthz/', views.health_check, name='health_check'),

    # Authentication Routes
    path('signup/', views.signup_view, name='signup'),
    path('login/', views.login_view, name='login'),
    path('logout/', views.logout_view, name='logout'),

    # REST APIs for Authentication
    path('api/auth/signup/', views.api_signup, name='api_signup'),
    path('api/auth/login/', views.api_login, name='api_login'),
    path('api/auth/logout/', views.api_logout, name='api_logout'),
    path('api/auth/me/', views.api_me, name='api_me'),

    # Protected Application Dashboard & Workflows
    path('dashboard/', views.dashboard, name='dashboard'),
    path('select-mode/', views.select_mode, name='select_mode'),
    path('custom-attainment/', views.custom_attainment_view, name='custom_attainment'),
    path('upload/<str:attainment_type>/', views.workflow_upload, name='workflow_upload'),
    path('process/<uuid:upload_id>/', views.workflow_process, name='workflow_process'),
    path('results/<uuid:report_id>/', views.workflow_results, name='workflow_results'),
    path('download/<uuid:report_id>/', views.download_report, name='download_report'),
    path('download/<uuid:report_id>/pdf/', views.download_report_pdf, name='download_report_pdf'),
    path('download/<uuid:report_id>/<path:filename>', views.download_report, name='download_report_named'),

    path('reports/', views.reports_list, name='reports_list'),
    path('reports/<uuid:report_id>/', views.report_detail, name='report_detail'),
    path('reports/<uuid:report_id>/delete/', views.delete_report, name='delete_report'),
    path('settings/update/', views.update_settings, name='update_settings'),

    # AI & Machine Learning Endpoints
    path('api/ai/chat/<uuid:report_id>/', views.api_ai_chat, name='api_ai_chat'),
    path('api/ai/cqi/<uuid:report_id>/', views.api_ai_cqi, name='api_ai_cqi'),
    path('api/ai/classify-question/', views.api_ai_classify_question, name='api_ai_classify_question'),
    path('api/ml/insights/<uuid:report_id>/', views.api_ml_insights, name='api_ml_insights'),
]

