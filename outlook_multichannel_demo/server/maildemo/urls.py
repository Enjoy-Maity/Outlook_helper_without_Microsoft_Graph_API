from django.urls import path

from . import views

urlpatterns = [
    path("", views.index, name="index"),
    path("health", views.health, name="health"),
    path("health/", views.health, name="health-slash"),
    path("addin/", views.addin, name="addin"),
    path("oauth/start/<str:flow>/", views.oauth_start, name="oauth-start"),
    path("oauth/callback/", views.oauth_callback, name="oauth-callback"),
    path("api/jobs/", views.create_job, name="create-job"),
    path("api/jobs/<int:pk>/payload/", views.job_payload, name="job-payload"),
    path("api/jobs/<int:pk>/result/", views.job_result, name="job-result"),
    path("api/jobs/<int:pk>/send-server/", views.send_server, name="send-server"),
    path("api/jobs/<int:pk>/attachments/<int:att_pk>/", views.download_attachment, name="attachment"),
    path(
        "api/jobs/<int:pk>/inline-images/<int:img_pk>/",
        views.download_inline_image,
        name="inline-image",
    ),
    path("api/addin-jobs/", views.addin_jobs, name="addin-jobs"),
]
