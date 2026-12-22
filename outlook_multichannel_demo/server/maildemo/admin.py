from django.contrib import admin

from .models import MailAttachment, MailJob, MailOAuthToken


class MailAttachmentInline(admin.TabularInline):
    model = MailAttachment
    extra = 0


@admin.register(MailJob)
class MailJobAdmin(admin.ModelAdmin):
    list_display = ("id", "channel", "action", "subject", "status", "created_at")
    list_filter = ("channel", "action", "status")
    inlines = [MailAttachmentInline]


@admin.register(MailOAuthToken)
class MailOAuthTokenAdmin(admin.ModelAdmin):
    list_display = ("email", "flow", "updated_at")
    exclude = ("refresh_token_enc",)
