"""Django views exposing the Outlook Multichannel API, reference UI and add-in page."""
from __future__ import annotations

import io
import json

from django.conf import settings
from django.http import FileResponse, Http404, HttpResponse, JsonResponse
from django.shortcuts import redirect
from django.urls import reverse
from django.views.decorators.clickjacking import xframe_options_exempt
from django.views.decorators.csrf import csrf_exempt

from ...assets import content_type_for, is_servable, read_asset, render_asset_template
from ...mailers import MailerError
from ...oauth import SCOPES, OAuthError
from ...service import NotFoundError, ValidationError, job_input_from_mapping
from .._common import serialize_token
from .conf import get_service


def _method_not_allowed() -> JsonResponse:
    return JsonResponse({"error": "Method not allowed"}, status=405)


def _api_base() -> str:
    jobs_path = reverse("outlook_multichannel:jobs").rstrip("/")
    base = jobs_path[: -len("/jobs")] if jobs_path.endswith("/jobs") else jobs_path
    return base


def _url_builder(request):
    def build(job_id: int, kind: str, file_id: int) -> str:
        if kind == "attachment":
            path = reverse("outlook_multichannel:attachment", args=[job_id, file_id])
        else:
            path = reverse("outlook_multichannel:inline-image", args=[job_id, file_id])
        return request.build_absolute_uri(path)

    return build


def _uploaded(upload):
    from ...models import UploadedFile

    return UploadedFile(
        filename=upload.name or "",
        content_type=(getattr(upload, "content_type", "") or "").split(";", 1)[0].strip(),
        data=upload.read() or b"",
    )


def health(request):
    return JsonResponse({"ok": True, "service": "outlook-multichannel"})


@csrf_exempt
def jobs_collection(request):
    service = get_service()
    if request.method == "GET":
        try:
            limit = max(1, min(100, int(request.GET.get("limit", "10"))))
        except (TypeError, ValueError):
            limit = 10
        return JsonResponse({"jobs": service.jobs_summary(limit=limit)})
    if request.method != "POST":
        return _method_not_allowed()

    attachments = [_uploaded(f) for f in request.FILES.getlist("attachments") if f]
    inline_images = [_uploaded(f) for f in request.FILES.getlist("inline_images") if f]
    data = job_input_from_mapping(
        request.POST,
        attachments=attachments,
        inline_images=inline_images,
        inline_image_cids=request.POST.getlist("inline_image_cids"),
    )
    try:
        job = service.create_job(data)
    except ValidationError as exc:
        return JsonResponse({"error": str(exc)}, status=400)
    return JsonResponse({"job_id": job.id, "payload": service.job_payload(job.id, _url_builder(request))})


def job_payload_view(request, pk: int):
    if request.method != "GET":
        return _method_not_allowed()
    try:
        return JsonResponse(get_service().job_payload(pk, _url_builder(request)))
    except NotFoundError as exc:
        return JsonResponse({"error": str(exc)}, status=404)


@csrf_exempt
def job_result(request, pk: int):
    if request.method != "POST":
        return _method_not_allowed()
    try:
        data = json.loads(request.body or b"{}")
    except (json.JSONDecodeError, UnicodeDecodeError):
        return JsonResponse({"error": "Invalid JSON"}, status=400)
    if not isinstance(data, dict):
        return JsonResponse({"error": "Invalid JSON"}, status=400)
    try:
        job = get_service().record_result(
            pk,
            bool(data.get("ok")),
            response=data.get("response") or {},
            error=data.get("error"),
        )
    except NotFoundError as exc:
        return JsonResponse({"error": str(exc)}, status=404)
    return JsonResponse({"job_id": job.id, "status": job.status})


@csrf_exempt
def send_server(request, pk: int):
    if request.method != "POST":
        return _method_not_allowed()
    try:
        info = get_service().send_server_side(pk)
    except NotFoundError as exc:
        return JsonResponse({"error": str(exc)}, status=404)
    except MailerError as exc:
        return JsonResponse({"ok": False, "error": str(exc)}, status=500)
    return JsonResponse({"ok": True, "detail": info})


def download_attachment(request, pk: int, att_pk: int):
    if request.method != "GET":
        return _method_not_allowed()
    try:
        stored = get_service().get_attachment(pk, att_pk)
    except NotFoundError:
        return JsonResponse({"error": "Attachment not found"}, status=404)
    return FileResponse(
        io.BytesIO(stored.data),
        as_attachment=True,
        filename=stored.filename,
        content_type=stored.content_type or "application/octet-stream",
    )


def download_inline_image(request, pk: int, img_pk: int):
    if request.method != "GET":
        return _method_not_allowed()
    try:
        stored = get_service().get_inline_image(pk, img_pk)
    except NotFoundError:
        return JsonResponse({"error": "Inline image not found"}, status=404)
    return FileResponse(
        io.BytesIO(stored.data),
        as_attachment=False,
        filename=stored.filename,
        content_type=stored.content_type or "application/octet-stream",
    )


def addin_jobs(request):
    return JsonResponse({"jobs": get_service().addin_jobs()})


# --- OAuth --------------------------------------------------------------------


def oauth_start(request, flow: str):
    service = get_service()
    redirect_uri = request.build_absolute_uri(reverse("outlook_multichannel:oauth-callback"))
    try:
        url = service.build_oauth_url(flow, redirect_uri, state=flow)
    except NotFoundError as exc:
        return JsonResponse({"error": str(exc)}, status=404)
    except OAuthError as exc:
        return JsonResponse(
            {
                "error": str(exc),
                "hint": "Install msal + cryptography and set OAUTH_CLIENT_ID, OAUTH_CLIENT_SECRET, MAIL_TOKEN_KEY.",
            },
            status=503,
        )
    except Exception as exc:  # noqa: BLE001 - config/msal errors are reported to the caller
        return JsonResponse(
            {
                "error": str(exc),
                "hint": "Install msal + cryptography and set OAUTH_CLIENT_ID, OAUTH_CLIENT_SECRET, MAIL_TOKEN_KEY.",
            },
            status=503,
        )
    return redirect(url)


def oauth_callback(request):
    if request.GET.get("error"):
        return JsonResponse(
            {
                "error": request.GET.get("error"),
                "description": request.GET.get("error_description", ""),
            },
            status=400,
        )
    code = request.GET.get("code", "")
    flow = request.GET.get("state", "")
    if flow not in SCOPES or not code:
        return JsonResponse({"error": "Missing code/state"}, status=400)
    redirect_uri = request.build_absolute_uri(reverse("outlook_multichannel:oauth-callback"))
    try:
        email = get_service().complete_oauth(code, redirect_uri, flow)
    except NotFoundError as exc:
        return JsonResponse({"error": str(exc)}, status=404)
    except OAuthError as exc:
        return JsonResponse({"error": str(exc)}, status=400)
    cfg = getattr(settings, "OUTLOOK_MULTICHANNEL", {}) or {}
    target = cfg.get("oauth_success_redirect", "/")
    if callable(target):
        target = target(email)
    return redirect(target)


def oauth_tokens(request):
    return JsonResponse({"tokens": [serialize_token(t) for t in get_service().oauth_tokens()]})


# --- bundled pages/assets -------------------------------------------------------


def ui_page(request):
    api_base = _api_base()
    html = render_asset_template("web/ui.html", api_base=api_base, asset_base=api_base + "/assets")
    return HttpResponse(html, content_type="text/html; charset=utf-8")


@xframe_options_exempt
def addin_page(request):
    api_base = _api_base()
    html = render_asset_template("addin/taskpane.html", api_base=api_base, asset_base=api_base + "/assets")
    return HttpResponse(html, content_type="text/html; charset=utf-8")


def asset_view(request, asset_path: str):
    if not is_servable(asset_path):
        raise Http404("Asset not found")
    try:
        data = read_asset(asset_path)
    except FileNotFoundError as exc:
        raise Http404("Asset not found") from exc
    return HttpResponse(data, content_type=content_type_for(asset_path))
