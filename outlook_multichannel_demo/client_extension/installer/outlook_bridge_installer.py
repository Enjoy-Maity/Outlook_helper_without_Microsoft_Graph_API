"""One-click installer for the CR Process Automation Outlook Bridge.

GUI (default): choose the Chromium-based browsers, then install. The app copies
the bridge files, registers the native messaging host, sets the loopback helper
to start at sign-in and starts it right away.

Headless/IT mode::

    python outlook_bridge_installer.py --silent
    python outlook_bridge_installer.py --silent --browsers chrome,edge --dry-run
    python outlook_bridge_installer.py --silent --uninstall
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

import installer_core as core


def resolve_browsers(keys: str) -> list:
    if keys:
        requested = [item.strip().lower() for item in keys.split(",") if item.strip()]
        unknown = [key for key in requested if key not in core.BROWSER_BY_KEY]
        if unknown:
            raise SystemExit(f"Unknown browser key(s): {', '.join(unknown)}")
        return [core.BROWSER_BY_KEY[key] for key in requested]
    return core.detect_browsers()


def run_silent(args) -> dict:
    browsers = resolve_browsers(args.browsers)
    install_dir = Path(args.install_dir) if args.install_dir else core.default_install_dir()
    if args.uninstall:
        return core.uninstall(browsers, install_dir=install_dir, dry_run=args.dry_run)

    report = core.install(
        browsers,
        install_dir=install_dir,
        python_path=args.python,
        source=Path(args.source) if args.source else core.source_root(),
        register_startup=not args.no_startup,
        dry_run=args.dry_run,
    )
    if not args.dry_run and not args.no_startup and not args.no_start_helper:
        health = core.start_helper(install_dir, args.python)
        report["helper"] = health
        if health is None:
            report["helper_error"] = "The helper did not answer on 127.0.0.1:8765 yet."
    return report


class InstallerApp:
    def __init__(self, root, args):
        import tkinter as tk
        from tkinter import ttk

        self.root = root
        self.args = args
        self.python_path = args.python
        self.source = Path(args.source) if args.source else core.source_root()
        self.install_dir = (
            Path(args.install_dir) if args.install_dir else core.default_install_dir()
        )

        root.title("CR Process Automation - Outlook Bridge Installer")
        root.geometry("780x620")
        main = ttk.Frame(root, padding=16)
        main.pack(fill="both", expand=True)

        heading = ttk.Label(
            main, text="Outlook Bridge installer", font=("Segoe UI", 15, "bold")
        )
        heading.pack(anchor="w")
        ttk.Label(
            main,
            text=(
                "Installs the browser extension support for your Chromium-based "
                "browsers and keeps the local Outlook helper running. "
                "Classic desktop Outlook must be installed."
            ),
            wraplength=720,
            justify="left",
        ).pack(anchor="w", pady=(4, 12))

        browsers_frame = ttk.LabelFrame(main, text="Browsers", padding=10)
        browsers_frame.pack(fill="x", pady=(0, 10))
        detected = {browser.key for browser in core.detect_browsers()}
        self.browser_vars = {}
        for browser in core.BROWSERS:
            var = tk.BooleanVar(value=browser.key in detected)
            suffix = "" if browser.key in detected else "  (not detected)"
            ttk.Checkbutton(
                browsers_frame,
                text=browser.label + suffix,
                variable=var,
            ).pack(anchor="w")
            self.browser_vars[browser.key] = var

        self.startup_var = tk.BooleanVar(value=not args.no_startup)
        ttk.Checkbutton(
            main,
            text="Start the Outlook helper automatically at Windows sign-in",
            variable=self.startup_var,
        ).pack(anchor="w", pady=(0, 10))

        actions = ttk.Frame(main)
        actions.pack(fill="x", pady=(0, 10))
        ttk.Button(actions, text="Install", command=self.on_install).pack(side="left")
        ttk.Button(actions, text="Uninstall", command=self.on_uninstall).pack(
            side="left", padx=6
        )
        ttk.Button(actions, text="Check helper", command=self.on_check).pack(
            side="left"
        )
        ttk.Button(
            actions, text="Open extension pages", command=self.on_open_extensions
        ).pack(side="left", padx=6)
        ttk.Button(
            actions, text="Open extension folder", command=self.on_open_folder
        ).pack(side="left")

        self.log_widget = tk.Text(main, height=14, wrap="word")
        self.log_widget.pack(fill="both", expand=True)
        self.log("Ready.")
        self.log(f"Install folder: {self.install_dir}")
        self.log(f"Python: {self.python_path}")

    def log(self, text: str) -> None:
        self.log_widget.insert("end", text + "\n")
        self.log_widget.see("end")
        self.root.update_idletasks()

    def selected_browsers(self) -> list:
        return [
            core.BROWSER_BY_KEY[key]
            for key, var in self.browser_vars.items()
            if var.get()
        ]

    def on_install(self) -> None:
        from tkinter import messagebox

        browsers = self.selected_browsers()
        if not browsers:
            messagebox.showwarning("No browser selected", "Select at least one browser.")
            return
        try:
            report = core.install(
                browsers,
                install_dir=self.install_dir,
                python_path=self.python_path,
                source=self.source,
                register_startup=self.startup_var.get(),
            )
            self.log(f"Installed for: {', '.join(report['browsers'])}")
            self.log(f"Files: {report['install_dir']}")
            if report["manifest"]:
                self.log(f"Native host manifest: {report['manifest']}")
            for path in report["registry_paths"]:
                self.log(f"Registered: HKCU\\{path}")
            if report["autostart"]:
                self.log(f"Sign-in startup: {report['autostart']}")
                health = core.start_helper(self.install_dir, self.python_path)
                self.log(
                    f"Helper running (pid {health.get('pid')})."
                    if health
                    else "Helper did not answer yet - check the log in "
                    f"{self.install_dir}."
                )
            self.log(
                "Next: in each browser open the extensions page, enable "
                "Developer mode, choose 'Load unpacked' and select "
                f"{self.install_dir / 'extension'}"
            )
        except Exception as exc:  # noqa: BLE001 - shown to the user
            self.log(f"Install failed: {exc}")
            messagebox.showerror("Install failed", str(exc))

    def on_uninstall(self) -> None:
        try:
            report = core.uninstall(
                self.selected_browsers(), install_dir=self.install_dir
            )
            self.log(f"Unregistered: {len(report['registry_paths'])} browser key(s)")
            self.log(f"Sign-in startup removed: {report['autostart_removed']}")
            self.log(f"Helper stopped: {report['helper_stopped']}")
        except Exception as exc:  # noqa: BLE001
            self.log(f"Uninstall failed: {exc}")

    def on_check(self) -> None:
        health = core.helper_health()
        self.log(f"Helper: {health}" if health else "Helper: not running on 127.0.0.1:8765")

    def on_open_extensions(self) -> None:
        for browser in self.selected_browsers():
            opened = core.open_extensions_page(browser)
            self.log(
                f"Opened {browser.label} extension page."
                if opened
                else f"{browser.label}: executable not found."
            )

    def on_open_folder(self) -> None:
        target = self.install_dir / "extension"
        if not target.is_dir():
            target = self.install_dir
        if target.is_dir():
            core.open_folder(target)
        else:
            self.log(f"Folder not found: {target}")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument(
        "--silent", action="store_true", help="No GUI: install and print a JSON report."
    )
    parser.add_argument(
        "--browsers",
        default="",
        help="Comma-separated browser keys (chrome,edge,brave,vivaldi,opera,chromium). "
        "Default: every detected browser.",
    )
    parser.add_argument(
        "--python", default=sys.executable, help="Python used for the helper/host launcher."
    )
    parser.add_argument(
        "--source", default="", help="outlook_bridge folder (default: next to this app)."
    )
    parser.add_argument(
        "--install-dir",
        default="",
        help="Target folder (default: this user's local app data folder).",
    )
    parser.add_argument(
        "--uninstall", action="store_true", help="Remove host registrations and startup."
    )
    parser.add_argument(
        "--no-startup", action="store_true", help="Do not register the helper at sign-in."
    )
    parser.add_argument(
        "--no-start-helper", action="store_true", help="Do not start the helper now."
    )
    parser.add_argument(
        "--dry-run", action="store_true", help="Report the planned actions only."
    )
    return parser


def main(argv=None) -> int:
    args = build_parser().parse_args(argv)
    if args.silent or args.dry_run:
        print(json.dumps(run_silent(args), indent=2))
        return 0

    import tkinter as tk
    from tkinter import ttk

    root = tk.Tk()
    ttk.Style().theme_use("vista" if "vista" in ttk.Style().theme_names() else "clam")
    InstallerApp(root, args)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
