#!/usr/bin/env python
"""Minimal Django project using Outlook Multichannel.

Run::

    python manage.py migrate
    python manage.py runserver 127.0.0.1:8000
    # open http://127.0.0.1:8000/api/outlook/ui/
"""
import os
import sys


def main() -> None:
    os.environ.setdefault("DJANGO_SETTINGS_MODULE", "example.settings")
    from django.core.management import execute_from_command_line

    execute_from_command_line(sys.argv)


if __name__ == "__main__":
    main()
