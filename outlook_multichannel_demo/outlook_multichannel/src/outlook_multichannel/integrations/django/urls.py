from django.urls import path

from . import views

app_name = "outlook_multichannel"

urlpatterns = [
    path("health/", views.health, name="health"),
    path("jobs/", views.jobs_collection, name="jobs"),
    path("jobs/<int:pk>/payload/", views.job_payload_view, name="job-payload"),
    path("jobs/<int:pk>/result/", views.job_result, name="job-result"),
    path("jobs/<int:pk>/send-server/", views.send_server, name="send-server"),
    path("jobs/<int:pk>/attachments/<int:att_pk>/", views.download_attachment, name="attachment"),
    path("jobs/<int:pk>/inline-images/<int:img_pk>/", views.download_inline_image, name="inline-image"),
    path("addin-jobs/", views.addin_jobs, name="addin-jobs"),
    path("oauth/start/<str:flow>/", views.oauth_start, name="oauth-start"),
    path("oauth/callback/", views.oauth_callback, name="oauth-callback"),
    path("oauth/tokens/", views.oauth_tokens, name="oauth-tokens"),
    path("ui/", views.ui_page, name="ui"),
    path("addin/", views.addin_page, name="addin"),
    path("assets/<path:asset_path>", views.asset_view, name="asset"),
]
