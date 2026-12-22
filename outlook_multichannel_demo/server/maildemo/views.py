import base64
import binascii
import json
import mimetypes
import os
import re
import uuid

from django.core.files.base import ContentFile
from django.http import FileResponse, Http404, JsonResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.views.decorators.clickjacking import xframe_options_exempt
from django.views.decorators.csrf import csrf_exempt

from . import mailers, oauth
from .models import MailAttachment, MailInlineImage, MailJob

MAX_INLINE_IMAGE_BYTES = 8 * 1024 * 1024
MAX_INLINE_IMAGES = 20
_DATA_URI_RE = re.compile(
    r'src=(["\'])(?P<uri>data:image/(?P<subtype>[a-zA-Z0-9.+-]+);base64,(?P<data>[^"\']+))\1',
    re.IGNORECASE,
)
_EXT_BY_SUBTYPE = {
    "jpeg": ".jpg",
    "jpg": ".jpg",
    "png": ".png",
    "gif": ".gif",
    "webp": ".webp",
    "svg+xml": ".svg",
    "bmp": ".bmp",
}


def _truthy(value) -> bool:
    return str(value or "").strip().lower() in ("1", "true", "yes", "on")


def _clean_content_id(value) -> str:
    text = str(value or "").strip().strip("<>").strip()
    text = re.sub(r"\s+", "", text)
    return text[:255]


def _new_content_id() -> str:
    return f"img-{uuid.uuid4().hex}@outlook-demo.local"


def _extract_data_uri_images(body: str):
    """Turn base64 data-URI images embedded in HTML into cid: references.

    The web editor uploads local images as separate multipart files instead,
    but API callers may POST an HTML body containing data:image/...;base64,...
    Returning the rewritten HTML plus image records keeps every channel able to
    embed the picture as a real inline (CID) MIME part / Outlook attachment.
    """
    images: list[dict] = []

    def replace(match: re.Match) -> str:
        if len(images) >= MAX_INLINE_IMAGES:
            return match.group(0)
        raw = re.sub(r"\s+", "", match.group("data"))
        if len(raw) > MAX_INLINE_IMAGE_BYTES * 2:
            return match.group(0)
        try:
            data = base64.b64decode(raw, validate=False)
        except (binascii.Error, ValueError):
            return match.group(0)
        if not data or len(data) > MAX_INLINE_IMAGE_BYTES:
            return match.group(0)
        subtype = match.group("subtype").lower()
        ext = _EXT_BY_SUBTYPE.get(subtype) or mimetypes.guess_extension(f"image/{subtype}") or ".img"
        content_id = _new_content_id()
        images.append(
            {
                "filename": f"inline-{len(images) + 1}{ext}",
                "content_type": f"image/{subtype}",
                "content_id": content_id,
                "data": data,
            }
        )
        quote = match.group(1)
        return f"src={quote}cid:{content_id}{quote}"

    html = _DATA_URI_RE.sub(replace, body or "")
    return html, images


def health(request):
    """Lightweight reachability check used by the page to diagnose Failed to fetch."""
    return JsonResponse({"ok": True, "service": "outlook-multichannel-demo"})


def index(request):
    jobs = MailJob.objects.order_by("-id")[:10]
    try:
        tokens = oauth.connected_tokens()
    except Exception:  # noqa: BLE001 - db may not be migrated yet
        tokens = []
    return render(request, "maildemo/index.html", {"jobs": jobs, "tokens": tokens})


# --- OAuth for the server channel (authorization code flow) ---------------------


def oauth_start(request, flow):
    if flow not in oauth.SCOPES:
        raise Http404(flow)
    redirect_uri = request.build_absolute_uri("/oauth/callback/")
    try:
        url = oauth.build_auth_url(redirect_uri, flow, state=flow)
    except Exception as exc:  # noqa: BLE001 - msal not installed / not configured
        return JsonResponse(
            {"error": str(exc), "hint": "pip install msal; set OAUTH_CLIENT_ID and OAUTH_CLIENT_SECRET"},
            status=503,
        )
    return redirect(url)


def oauth_callback(request):
    if request.GET.get("error"):
        return JsonResponse(
            {"error": request.GET["error"], "description": request.GET.get("error_description", "")},
            status=400,
        )
    code = request.GET.get("code", "")
    flow = request.GET.get("state", "")
    if flow not in oauth.SCOPES or not code:
        return JsonResponse({"error": "Missing code/state"}, status=400)

    redirect_uri = request.build_absolute_uri("/oauth/callback/")
    result = oauth.exchange_code(code, redirect_uri, flow)
    if "access_token" not in result:
        return JsonResponse(result, status=400)

    claims = result.get("id_token_claims") or {}
    account = result.get("account") or {}
    email = claims.get("preferred_username") or (account.get("username") if isinstance(account, dict) else "")
    if not email:
        return JsonResponse({"error": "Could not determine the mailbox email", "result": result}, status=400)
    refresh_value = result.get("refresh_token", "")
    if not refresh_value:
        return JsonResponse(
            {"error": "No refresh token returned - make sure offline_access is consented", "result": result},
            status=400,
        )
    oauth.save_token(email, flow, refresh_value)
    return redirect("/")


@xframe_options_exempt  # Outlook hosts the task pane in an iframe/webview
def addin(request):
    return render(request, "maildemo/addin.html")


# --- JSON API -----------------------------------------------------------------
# csrf_exempt is used to keep the demo simple. In production, send X-CSRFToken
# (or use DRF with proper authentication).


@csrf_exempt
def create_job(request):
    if request.method != "POST":
        return JsonResponse({"error": "POST required"}, status=405)

    channel = request.POST.get("channel", MailJob.CHANNEL_CLIENT)
    if channel not in dict(MailJob.CHANNEL_CHOICES):
        return JsonResponse({"error": f"Unknown channel: {channel}"}, status=400)
    action = request.POST.get("action", MailJob.ACTION_CREATE)
    if action not in dict(MailJob.ACTION_CHOICES):
        return JsonResponse({"error": f"Unknown action: {action}"}, status=400)

    subject_match = request.POST.get("subject_match", MailJob.SUBJECT_MATCH_ENDSWITH)
    if subject_match not in dict(MailJob.SUBJECT_MATCH_CHOICES):
        subject_match = MailJob.SUBJECT_MATCH_ENDSWITH

    body = request.POST.get("body", "")
    body_is_html = _truthy(request.POST.get("body_is_html")) or _truthy(request.POST.get("html"))
    extracted_inline = []
    if body_is_html:
        body, extracted_inline = _extract_data_uri_images(body)

    uploaded_inline = request.FILES.getlist("inline_images")
    if uploaded_inline or extracted_inline:
        body_is_html = True

    job = MailJob.objects.create(
        channel=channel,
        action=action,
        to=request.POST.get("to", "").strip(),
        cc=request.POST.get("cc", "").strip(),
        bcc=request.POST.get("bcc", "").strip(),
        subject=request.POST.get("subject", "").strip(),
        body=body,
        body_is_html=body_is_html,
        in_reply_to=request.POST.get("in_reply_to", "").strip(),
        reply_match=request.POST.get("reply_match", MailJob.REPLY_MATCH_MESSAGE_ID),
        subject_match=subject_match,
        reply_within_days=max(1, int(request.POST.get("reply_within_days") or 7)),
        reply_mode=request.POST.get("reply_mode", MailJob.REPLY_MODE_REPLY),
        recipient_mode=request.POST.get("recipient_mode", MailJob.RECIPIENT_KEEP),
        reply_target=request.POST.get("reply_target", MailJob.REPLY_TARGET_CURRENT),
    )
    for uploaded in request.FILES.getlist("attachments"):
        MailAttachment.objects.create(job=job, file=uploaded, original_name=uploaded.name)

    inline_cids = request.POST.getlist("inline_image_cids")
    for index, uploaded in enumerate(uploaded_inline):
        content_id = _clean_content_id(inline_cids[index] if index < len(inline_cids) else "") or _new_content_id()
        name = os.path.basename(uploaded.name or f"inline-{index + 1}") or f"inline-{index + 1}"
        content_type = (
            getattr(uploaded, "content_type", "")
            or mimetypes.guess_type(name)[0]
            or "application/octet-stream"
        )
        MailInlineImage.objects.create(
            job=job,
            file=uploaded,
            original_name=name,
            content_id=content_id,
            content_type=content_type,
        )
    for item in extracted_inline:
        MailInlineImage.objects.create(
            job=job,
            file=ContentFile(item["data"], name=item["filename"]),
            original_name=item["filename"],
            content_id=item["content_id"],
            content_type=item["content_type"],
        )

    return JsonResponse({"job_id": job.pk, "payload": job.payload(request)})


def job_payload(request, pk):
    job = get_object_or_404(MailJob, pk=pk)
    return JsonResponse(job.payload(request))


@csrf_exempt
def job_result(request, pk):
    """The client-side channels report back here."""
    job = get_object_or_404(MailJob, pk=pk)
    if request.method != "POST":
        return JsonResponse({"error": "POST required"}, status=405)
    try:
        data = json.loads(request.body or b"{}")
    except json.JSONDecodeError:
        return JsonResponse({"error": "Invalid JSON"}, status=400)

    ok = bool(data.get("ok"))
    job.status = MailJob.STATUS_DONE if ok else MailJob.STATUS_FAILED
    job.detail = json.dumps(data.get("response") or {})[:2000] if ok else ""
    job.error = "" if ok else str(data.get("error") or "unknown error")[:2000]
    job.save(update_fields=["status", "detail", "error", "updated_at"])
    return JsonResponse({"job_id": job.pk, "status": job.status})


@csrf_exempt
def send_server(request, pk):
    """Execute the job through the server-side channel (SMTP/EWS/dry-run)."""
    job = get_object_or_404(MailJob, pk=pk)
    if request.method != "POST":
        return JsonResponse({"error": "POST required"}, status=405)
    try:
        info = mailers.send_server_side(job)
    except Exception as exc:  # noqa: BLE001 - report any transport failure to the UI
        job.status = MailJob.STATUS_FAILED
        job.error = str(exc)[:2000]
        job.save(update_fields=["status", "error", "updated_at"])
        return JsonResponse({"ok": False, "error": str(exc)}, status=500)

    job.status = MailJob.STATUS_DONE
    job.detail = info
    job.save(update_fields=["status", "detail", "updated_at"])
    return JsonResponse({"ok": True, "detail": info})


def download_attachment(request, pk, att_pk):
    att = get_object_or_404(MailAttachment, pk=att_pk, job_id=pk)
    return FileResponse(att.file.open("rb"), as_attachment=True, filename=att.original_name)


def download_inline_image(request, pk, img_pk):
    img = get_object_or_404(MailInlineImage, pk=img_pk, job_id=pk)
    kwargs = {}
    if img.content_type:
        kwargs["content_type"] = img.content_type
    return FileResponse(
        img.file.open("rb"),
        as_attachment=False,
        filename=img.original_name,
        **kwargs,
    )


def addin_jobs(request):
    """Recent add-in jobs, for the Office.js task pane."""
    jobs = MailJob.objects.filter(channel=MailJob.CHANNEL_ADDIN).order_by("-id")[:20]
    return JsonResponse(
        {
            "jobs": [
                {
                    "id": j.pk,
                    "subject": j.subject,
                    "to": j.to,
                    "action": j.action,
                    "status": j.status,
                    "html": j.body_is_html,
                }
                for j in jobs
            ]
        }
    )
