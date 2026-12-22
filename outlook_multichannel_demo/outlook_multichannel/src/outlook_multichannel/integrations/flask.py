"""Flask blueprint adapter for Outlook Multichannel.

Usage::

    from flask import Flask
    from outlook_multichannel import MailService, SqliteMailStore
    from outlook_multichannel.integrations.flask import create_blueprint

    app = Flask(__name__)
    service = MailService(SqliteMailStore("outlook.sqlite3", "outlook_media"))
    app.register_blueprint(create_blueprint(service))

    # UI:     http://127.0.0.1:5000/api/outlook/ui/
    # Add-in: http://127.0.0.1:5000/api/outlook/addin/
    # API:    /api/outlook/jobs/, /api/outlook/health/, ...
"""
from __future__ import annotations

import io

from ..assets import SERVABLE_ROOTS  # noqa: F401 - documented constant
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


def create_blueprint(
    service: MailService,
    *,
    name: str = "outlook_multichannel",
    url_prefix: str = DEFAULT_URL_PREFIX,
    oauth_success_redirect="/",
):
    """Build a Flask ``Blueprint`` exposing the complete API, UI and add-in."""
    try:
        from flask import (
            Blueprint,
            Response,
            abort,
            jsonify,
            redirect,
            request,
            send_file,
            url_for,
        )
    except ImportError as exc:  # pragma: no cover - optional dependency
        raise ImportError(
            "Flask is required for the Flask adapter. Install it with: pip install 'outlook-multichannel[flask]'"
        ) from exc

    bp = Blueprint(name, __name__, url_prefix=url_prefix)

    def api_base() -> str:
        # Works even if the blueprint is registered again under a custom prefix.
        asset_url = url_for(f"{name}.asset", asset_path="web/app.js")
        return asset_url.rsplit("/assets/web/app.js", 1)[0].rstrip("/")

    def file_url_builder():
        def build(job_id: int, kind: str, file_id: int) -> str:
            endpoint = f"{name}.attachment" if kind == "attachment" else f"{name}.inline_image"
            return url_for(endpoint, job_id=job_id, file_id=file_id, _external=True)

        return build

    # --- health / meta --------------------------------------------------------
    @bp.route("/health", methods=["GET"], strict_slashes=False)
    def health():
        return jsonify({"ok": True, "service": "outlook-multichannel"})

    # --- jobs -----------------------------------------------------------------
    @bp.route("/jobs/", methods=["GET", "POST"], strict_slashes=False)
    def jobs():
        if request.method == "GET":
            try:
                limit = max(1, min(100, int(request.args.get("limit", "10"))))
            except ValueError:
                limit = 10
            return jsonify({"jobs": service.jobs_summary(limit=limit)})

        uploads = []
        for item in request.files.getlist("attachments"):
            if item:
                uploads.append(to_uploaded(item.filename, item.mimetype, item.read()))
        inline_uploads = []
        for item in request.files.getlist("inline_images"):
            if item:
                inline_uploads.append(to_uploaded(item.filename, item.mimetype, item.read()))
        data = job_input_from_mapping(
            request.form,
            attachments=uploads,
            inline_images=inline_uploads,
            inline_image_cids=request.form.getlist("inline_image_cids"),
        )
        try:
            job = service.create_job(data)
        except ValidationError as exc:
            return jsonify({"error": str(exc)}), 400
        return jsonify({"job_id": job.id, "payload": service.job_payload(job.id, file_url_builder())})

    @bp.route("/jobs/<int:job_id>/payload/", methods=["GET"], strict_slashes=False)
    def job_payload(job_id: int):
        try:
            return jsonify(service.job_payload(job_id, file_url_builder()))
        except NotFoundError as exc:
            return jsonify({"error": str(exc)}), 404

    @bp.route("/jobs/<int:job_id>/result/", methods=["POST"], strict_slashes=False)
    def job_result(job_id: int):
        data = request.get_json(silent=True)
        if data is None:
            return jsonify({"error": "Invalid JSON"}), 400
        if not isinstance(data, dict):
            return jsonify({"error": "Invalid JSON"}), 400
        try:
            job = service.record_result(
                job_id,
                bool(data.get("ok")),
                response=data.get("response") or {},
                error=data.get("error"),
            )
        except NotFoundError as exc:
            return jsonify({"error": str(exc)}), 404
        return jsonify({"job_id": job.id, "status": job.status})

    @bp.route("/jobs/<int:job_id>/send-server/", methods=["POST"], strict_slashes=False)
    def send_server(job_id: int):
        try:
            info = service.send_server_side(job_id)
        except NotFoundError as exc:
            return jsonify({"error": str(exc)}), 404
        except MailerError as exc:
            return jsonify({"ok": False, "error": str(exc)}), 500
        return jsonify({"ok": True, "detail": info})

    @bp.route("/jobs/<int:job_id>/attachments/<int:file_id>/", methods=["GET"], strict_slashes=False)
    def attachment(job_id: int, file_id: int):
        try:
            stored = service.get_attachment(job_id, file_id)
        except NotFoundError:
            abort(404)
        return send_file(
            io.BytesIO(stored.data),
            mimetype=stored.content_type or "application/octet-stream",
            as_attachment=True,
            download_name=stored.filename,
        )

    @bp.route("/jobs/<int:job_id>/inline-images/<int:file_id>/", methods=["GET"], strict_slashes=False)
    def inline_image(job_id: int, file_id: int):
        try:
            stored = service.get_inline_image(job_id, file_id)
        except NotFoundError:
            abort(404)
        return send_file(
            io.BytesIO(stored.data),
            mimetype=stored.content_type or "application/octet-stream",
            as_attachment=False,
            download_name=stored.filename,
        )

    @bp.route("/addin-jobs/", methods=["GET"], strict_slashes=False)
    def addin_jobs():
        return jsonify({"jobs": service.addin_jobs()})

    # --- OAuth ----------------------------------------------------------------
    @bp.route("/oauth/start/<flow>/", methods=["GET"], strict_slashes=False)
    def oauth_start(flow: str):
        redirect_uri = url_for(f"{name}.oauth_callback", _external=True)
        try:
            url = service.build_oauth_url(flow, redirect_uri, state=flow)
        except NotFoundError as exc:
            return jsonify({"error": str(exc)}), 404
        except OAuthError as exc:
            return (
                jsonify(
                    {
                        "error": str(exc),
                        "hint": "Install msal + cryptography and set OAUTH_CLIENT_ID, OAUTH_CLIENT_SECRET, MAIL_TOKEN_KEY.",
                    }
                ),
                503,
            )
        return redirect(url)

    @bp.route("/oauth/callback/", methods=["GET"], strict_slashes=False)
    def oauth_callback():
        if request.args.get("error"):
            return (
                jsonify(
                    {
                        "error": request.args.get("error"),
                        "description": request.args.get("error_description", ""),
                    }
                ),
                400,
            )
        code = request.args.get("code", "")
        flow = request.args.get("state", "")
        if flow not in SCOPES or not code:
            return jsonify({"error": "Missing code/state"}), 400
        redirect_uri = url_for(f"{name}.oauth_callback", _external=True)
        try:
            email = service.complete_oauth(code, redirect_uri, flow)
        except NotFoundError as exc:
            return jsonify({"error": str(exc)}), 404
        except OAuthError as exc:
            return jsonify({"error": str(exc)}), 400
        target = oauth_success_redirect(email) if callable(oauth_success_redirect) else oauth_success_redirect
        return redirect(target)

    @bp.route("/oauth/tokens/", methods=["GET"], strict_slashes=False)
    def oauth_tokens():
        return jsonify({"tokens": [serialize_token(t) for t in service.oauth_tokens()]})

    # --- bundled pages/assets -------------------------------------------------
    @bp.route("/ui/", methods=["GET"], strict_slashes=False)
    def ui_page():
        return Response(render_page("web/ui.html", api_base=api_base()), mimetype="text/html")

    @bp.route("/addin/", methods=["GET"], strict_slashes=False)
    def addin_page():
        return Response(render_page("addin/taskpane.html", api_base=api_base()), mimetype="text/html")

    @bp.route("/assets/<path:asset_path>", methods=["GET"])
    def asset(asset_path: str):
        result = serve_asset(asset_path)
        if result is None:
            abort(404)
        data, content_type = result
        return Response(data, mimetype=content_type)

    return bp


__all__ = ["create_blueprint"]
