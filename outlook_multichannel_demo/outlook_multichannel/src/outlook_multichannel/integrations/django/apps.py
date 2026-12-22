from django.apps import AppConfig


class OutlookMultichannelConfig(AppConfig):
    default_auto_field = "django.db.models.BigAutoField"
    name = "outlook_multichannel.integrations.django"
    label = "outlook_multichannel"
    verbose_name = "Outlook Multichannel"
