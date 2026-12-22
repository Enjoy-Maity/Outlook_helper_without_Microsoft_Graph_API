"""FastAPI/Starlette router adapter for Outlook Multichannel.

Usage::

    from fastapi import FastAPI
    from outlook_multichannel import MailService, SqliteMailStore
    from outlook_multichannel.integrations.fastapi import create_router

    app = FastAPI()
    service = MailService(SqliteMailStore("outlook.sqlite3", "outlook_media"))
    app.include_router(create_router(service))

    # UI:     http://127.0.0.1:8000/api/outlook/ui/
    # Add-in: http://127.0.0.1:8000/api/outlook/addin/
    # API:    /api/outlook/jobs/, /api/outlook/health/, ...
"""
# FastAPI endpoints are defined inside ``create_router`` and FastAPI resolves
# their annotations at runtime against module globals, where locally imported
# classes like Request are not visible. Keep annotations eager in this module.

from urllib.parse import quote, urlsplit

from ..mailers import MailerError
from ..oauth import SCOPES, OAuthError
from ..service import (
    DEFAULT_URL_PREFIX,
    MailService,
    NotFoundError,
    ValidationError,
    job_input_from_mapping,
)
from ._common import render_page, serialize_token, serve_asset, to_uploaded


def _content_disposition(disposition: str, filename: str) -> str:
    fallback = "".join(ch for ch in (filename or "file") if 32 <= ord(ch) < 127 and ch not in '"\\') or "file"
    return f'{disposition}; filename="{fallback}"; filename*=UTF-8\'\'{quote(filename or "file")}'


def create_router(
    service: MailService,
    *,
    name: str = "outlook_multichannel",
    url_prefix: str = DEFAULT_URL_PREFIX,
    tags: list[str] | None = None,
    oauth_success_redirect="/",
):
    """Build a FastAPI ``APIRouter`` exposing the complete API, UI and add-in."""
    try:
        from fastapi import APIRouter, Request
        from fastapi.responses import HTMLResponse, JSONResponse, RedirectResponse, Response
    except ImportError as exc:  # pragma: no cover - optional dependency
        raise ImportError(
            "FastAPI is required for the FastAPI adapter. Install it with: "
            "pip install 'outlook-multichannel[fastapi]'"
        ) from exc

    router = APIRouter(prefix=url_prefix, tags=tags or ["outlook"])

    def route(prefix: str) -> str:
        return f"{name}_{prefix}"

    def file_url_builder(request: Request):
        def build(job_id: int, kind: str, file_id: int) -> str:
            route_name = route("attachment") if kind == "attachment" else route("inline_image")
            return str(request.url_for(route_name, job_id=job_id, file_id=file_id))

        return build

    def api_base(request: Request) -> str:
        jobs_path = urlsplit(str(request.url_for(route("jobs")))).path.rstrip("/")
        if jobs_path.endswith("/jobs"):
            jobs_path = jobs_path[: -len("/jobs")]
        return jobs_path

    def error(message: str, status_code: int) -> JSONResponse:
        return JSONResponse({"error": message}, status_code=status_code)

    # --- health ---------------------------------------------------------------
    @router.get("/health/", name=route("health"))
    async def health():
        return {"ok": True, "service": "outlook-multichannel"}

    # --- jobs -----------------------------------------------------------------
    @router.get("/jobs/", name=route("jobs"))
    async def list_jobs(limit: int = 10):
        bounded = max(1, min(100, int(limit)))
        return {"jobs": service.jobs_summary(limit=bounded)}

    @router.post("/jobs/", name=route("create_job"))
    async def create_job(request: Request):
        try:
            form = await request.form()
        except Exception as exc:  # noqa: BLE001 - malformed multipart
            return error(f"Could not parse form: {exc}", 400)

        async def read_uploads(field_name: str):
            items = []
            for item in form.getlist(field_name):
                if hasattr(item, "read") and hasattr(item, "filename"):
                    data = await item.read()
                    items.append(to_uploaded(item.filename, getattr(item, "content_type", ""), data))
            return items

        attachments = await read_uploads("attachments")
        inline_images = await read_uploads("inline_images")
        cids = [str(v) for v in form.getlist("inline_image_cids")]
        data = job_input_from_mapping(
            form,
            attachments=attachments,
            inline_images=inline_images,
            inline_image_cids=cids,
        )
        try:
            job = service.create_job(data)
        except ValidationError as exc:
            return error(str(exc), 400)
        return {"job_id": job.id, "payload": service.job_payload(job.id, file_url_builder(request))}

    @router.get("/jobs/{job_id}/payload/", name=route("job_payload"))
    async def job_payload(job_id: int, request: Request):
        try:
            return service.job_payload(job_id, file_url_builder(request))
        except NotFoundError as exc:
            return error(str(exc), 404)

    @router.post("/jobs/{job_id}/result/", name=route("job_result"))
    async def job_result(job_id: int, request: Request):
        try:
            data = await request.json()
        except Exception:  # noqa: BLE001 - invalid/empty body
            return error("Invalid JSON", 400)
        if not isinstance(data, dict):
            return error("Invalid JSON", 400)
        try:
            job = service.record_result(
                job_id,
                bool(data.get("ok")),
                response=data.get("response") or {},
                error=data.get("error"),
            )
        except NotFoundError as exc:
            return error(str(exc), 404)
        return {"job_id": job.id, "status": job.status}

    @router.post("/jobs/{job_id}/send-server/", name=route("send_server"))
    async def send_server(job_id: int):
        try:
            info = service.send_server_side(job_id)
        except NotFoundError as exc:
            return error(str(exc), 404)
        except MailerError as exc:
            return JSONResponse({"ok": False, "error": str(exc)}, status_code=500)
        return {"ok": True, "detail": info}

    @router.get("/jobs/{job_id}/attachments/{file_id}/", name=route("attachment"))
    async def attachment(job_id: int, file_id: int):
        try:
            stored = service.get_attachment(job_id, file_id)
        except NotFoundError:
            return error("Attachment not found", 404)
        return Response(
            content=stored.data,
            media_type=stored.content_type or "application/octet-stream",
            headers={"Content-Disposition": _content_disposition("attachment", stored.filename)},
        )

    @router.get("/jobs/{job_id}/inline-images/{file_id}/", name=route("inline_image"))
    async def inline_image(job_id: int, file_id: int):
        try:
            stored = service.get_inline_image(job_id, file_id)
        except NotFoundError:
            return error("Inline image not found", 404)
        return Response(
            content=stored.data,
            media_type=stored.content_type or "application/octet-stream",
            headers={"Content-Disposition": _content_disposition("inline", stored.filename)},
        )

    @router.get("/addin-jobs/", name=route("addin_jobs"))
    async def addin_jobs():
        return {"jobs": service.addin_jobs()}

    # --- OAuth ----------------------------------------------------------------
    @router.get("/oauth/start/{flow}/", name=route("oauth_start"))
    async def oauth_start(flow: str, request: Request):
        redirect_uri = str(request.url_for(route("oauth_callback")))
        try:
            url = service.build_oauth_url(flow, redirect_uri, state=flow)
        except NotFoundError as exc:
            return error(str(exc), 404)
        except OAuthError as exc:
            return JSONResponse(
                {
                    "error": str(exc),
                    "hint": "Install msal + cryptography and set OAUTH_CLIENT_ID, OAUTH_CLIENT_SECRET, MAIL_TOKEN_KEY.",
                },
                status_code=503,
            )
        return RedirectResponse(url, status_code=302)

    @router.get("/oauth/callback/", name=route("oauth_callback"))
    async def oauth_callback(request: Request):
        query = request.query_params
        if query.get("error"):
            return JSONResponse(
                {"error": query.get("error"), "description": query.get("error_description", "")},
                status_code=400,
            )
        code = query.get("code", "")
        flow = query.get("state", "")
        if flow not in SCOPES or not code:
            return error("Missing code/state", 400)
        redirect_uri = str(request.url_for(route("oauth_callback")))
        try:
            email = service.complete_oauth(code, redirect_uri, flow)
        except NotFoundError as exc:
            return error(str(exc), 404)
        except OAuthError as exc:
            return error(str(exc), 400)
        target = oauth_success_redirect(email) if callable(oauth_success_redirect) else oauth_success_redirect
        return RedirectResponse(str(target), status_code=302)

    @router.get("/oauth/tokens/", name=route("oauth_tokens"))
    async def oauth_tokens():
        return {"tokens": [serialize_token(t) for t in service.oauth_tokens()]}

    # --- bundled pages/assets -------------------------------------------------
    @router.get("/ui/", name=route("ui"))
    async def ui_page(request: Request):
        return HTMLResponse(render_page("web/ui.html", api_base=api_base(request)))

    @router.get("/addin/", name=route("addin"))
    async def addin_page(request: Request):
        return HTMLResponse(render_page("addin/taskpane.html", api_base=api_base(request)))

    @router.get("/assets/{asset_path:path}", name=route("asset"))
    async def asset(asset_path: str):
        result = serve_asset(asset_path)
        if result is None:
            return error("Asset not found", 404)
        data, content_type = result
        return Response(content=data, media_type=content_type)

    return router


__all__ = ["create_router"]
