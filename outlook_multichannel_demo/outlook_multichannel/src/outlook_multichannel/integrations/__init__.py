"""Optional web-framework adapters for the framework-neutral core.

Importing this package does not import Django, Flask or FastAPI; import the
specific adapter module you need, e.g.::

    from outlook_multichannel.integrations.flask import create_blueprint
    from outlook_multichannel.integrations.fastapi import create_router
    # Django: add "outlook_multichannel.integrations.django" to INSTALLED_APPS
    # and include "outlook_multichannel.integrations.django.urls".
"""
