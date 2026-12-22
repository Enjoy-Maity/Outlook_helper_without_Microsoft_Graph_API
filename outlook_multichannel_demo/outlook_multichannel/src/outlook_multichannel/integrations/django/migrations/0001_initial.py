from django.db import migrations, models
import django.db.models.deletion


class Migration(migrations.Migration):
    initial = True

    dependencies = []

    operations = [
        migrations.CreateModel(
            name="OutlookJob",
            fields=[
                ("id", models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name="ID")),
                ("channel", models.CharField(max_length=16)),
                ("action", models.CharField(default="create", max_length=16)),
                ("to", models.TextField(blank=True)),
                ("cc", models.TextField(blank=True)),
                ("bcc", models.TextField(blank=True)),
                ("subject", models.CharField(blank=True, max_length=500)),
                ("body", models.TextField(blank=True)),
                ("body_is_html", models.BooleanField(default=False)),
                ("in_reply_to", models.CharField(blank=True, max_length=500)),
                ("reply_match", models.CharField(default="message_id", max_length=16)),
                ("reply_within_days", models.PositiveIntegerField(default=7)),
                ("reply_mode", models.CharField(default="reply", max_length=16)),
                ("recipient_mode", models.CharField(default="keep", max_length=16)),
                ("reply_target", models.CharField(default="current", max_length=16)),
                ("subject_match", models.CharField(default="endswith", max_length=16)),
                ("status", models.CharField(default="pending", max_length=16)),
                ("error", models.TextField(blank=True)),
                ("detail", models.TextField(blank=True)),
                ("created_at", models.DateTimeField(auto_now_add=True)),
                ("updated_at", models.DateTimeField(auto_now=True)),
            ],
            options={
                "db_table": "outlook_jobs",
                "ordering": ["-id"],
            },
        ),
        migrations.CreateModel(
            name="OutlookInlineImage",
            fields=[
                ("id", models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name="ID")),
                ("file", models.FileField(upload_to="outlook/inline_images/%Y/%m/%d/")),
                ("original_name", models.CharField(max_length=255)),
                ("content_id", models.CharField(max_length=255)),
                ("content_type", models.CharField(blank=True, max_length=100)),
                ("size", models.PositiveBigIntegerField(default=0)),
                (
                    "job",
                    models.ForeignKey(
                        on_delete=django.db.models.deletion.CASCADE,
                        related_name="inline_images",
                        to="outlook_multichannel.outlookjob",
                    ),
                ),
            ],
            options={"db_table": "outlook_inline_images"},
        ),
        migrations.CreateModel(
            name="OutlookAttachment",
            fields=[
                ("id", models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name="ID")),
                ("file", models.FileField(upload_to="outlook/attachments/%Y/%m/%d/")),
                ("original_name", models.CharField(max_length=255)),
                ("content_type", models.CharField(blank=True, max_length=100)),
                ("size", models.PositiveBigIntegerField(default=0)),
                (
                    "job",
                    models.ForeignKey(
                        on_delete=django.db.models.deletion.CASCADE,
                        related_name="attachments",
                        to="outlook_multichannel.outlookjob",
                    ),
                ),
            ],
            options={"db_table": "outlook_attachments"},
        ),
        migrations.CreateModel(
            name="OutlookOAuthToken",
            fields=[
                ("id", models.BigAutoField(auto_created=True, primary_key=True, serialize=False, verbose_name="ID")),
                ("email", models.EmailField(max_length=254)),
                ("flow", models.CharField(max_length=16)),
                ("refresh_token_enc", models.TextField()),
                ("updated_at", models.DateTimeField(auto_now=True)),
            ],
            options={
                "db_table": "outlook_oauth_tokens",
                "unique_together": {("email", "flow")},
            },
        ),
    ]
