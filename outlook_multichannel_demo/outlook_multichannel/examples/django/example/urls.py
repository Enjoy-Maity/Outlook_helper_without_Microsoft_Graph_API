from django.urls import include, path


urlpatterns = [
    path("api/outlook/", include("outlook_multichannel.integrations.django.urls")),
]
