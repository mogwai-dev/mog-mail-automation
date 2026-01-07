from __future__ import annotations

import argparse
import sys
import tomllib
from datetime import date
from pathlib import Path
from typing import Any

from jinja2 import Environment, StrictUndefined, TemplateError
import win32com.client  # type: ignore[import-untyped]


BATCH_TEMPLATE = """@echo off
setlocal

if "%~1"=="" (
    echo Drop a TOML file onto this .bat
    pause
    exit /b 1
)

set "CONFIG=%~1"

mog-mail-automation "%CONFIG%"
"""


class ConfigError(Exception):
    """Raised when the TOML configuration is invalid."""


def load_config(path: Path, *, encoding: str = "utf-8") -> dict[str, Any]:
    if not path.is_file():
        raise ConfigError(f"Config file not found: {path}")
    raw_text = path.read_text(encoding=encoding)

    env = build_env()

    try:
        base_data = tomllib.loads(raw_text)
    except tomllib.TOMLDecodeError as exc:
        raise ConfigError(f"TOML parse error before templating: {exc}") from exc

    vars_section = base_data.get("vars", {}) or {}
    if not isinstance(vars_section, dict):
        raise ConfigError("[vars] must be a table when present")

    try:
        rendered_vars = render_vars(vars_section, env)
        rendered_text = render_template(raw_text, rendered_vars, env)
    except TemplateError as exc:
        raise ConfigError(f"Template rendering failed: {exc}") from exc

    try:
        data = tomllib.loads(rendered_text)
    except tomllib.TOMLDecodeError as exc:
        raise ConfigError(f"TOML parse error after templating: {exc}") from exc

    if "mail" not in data or not isinstance(data["mail"], dict):
        raise ConfigError("[mail] table is required in the TOML file")
    return data["mail"]


def render_template(raw_text: str, context: dict[str, Any], env: Environment) -> str:
    template = env.from_string(raw_text)
    return template.render(**context)


def render_vars(raw_vars: dict[str, Any], env: Environment) -> dict[str, Any]:
    def _render(value: Any, context: dict[str, Any]) -> Any:
        if isinstance(value, str):
            return env.from_string(value).render(**context)
        if isinstance(value, list):
            return [_render(v, context) for v in value]
        if isinstance(value, dict):
            return {k: _render(v, context) for k, v in value.items()}
        return value

    # Render using raw_vars as the context to allow vars referencing vars
    rendered = _render(raw_vars, raw_vars)
    if not isinstance(rendered, dict):
        raise ConfigError("[vars] must remain a table after rendering")
    return rendered


def build_env() -> Environment:
    env = Environment(undefined=StrictUndefined, autoescape=False, keep_trailing_newline=True)
    env.filters["today"] = filter_today
    return env


def filter_today(_value: Any = "", fmt: str = "%Y-%m-%d") -> str:
    """Return today's date formatted with strftime."""
    return date.today().strftime(fmt)


def to_semicolon_list(values: list[str] | None) -> str:
    if not values:
        return ""
    return ";".join(v for v in values if v)


def add_attachments(mail_item: Any, attachments: list[str] | None) -> None:
    if not attachments:
        return
    for raw_path in attachments:
        path = Path(raw_path).expanduser()
        if not path.is_file():
            raise ConfigError(f"Attachment not found: {path}")
        mail_item.Attachments.Add(str(path))


def build_mail(mail_cfg: dict[str, Any]) -> None:
    outlook = win32com.client.Dispatch("Outlook.Application")
    mail_item = outlook.CreateItem(0)

    mail_item.To = to_semicolon_list(mail_cfg.get("to"))
    mail_item.CC = to_semicolon_list(mail_cfg.get("cc"))
    mail_item.BCC = to_semicolon_list(mail_cfg.get("bcc"))
    mail_item.Subject = mail_cfg.get("subject", "")
    mail_item.Body = mail_cfg.get("body", "")
    add_attachments(mail_item, mail_cfg.get("attachments"))

    mail_item.Display(True)


def extract_mail_from_msg(msg_path: Path) -> dict[str, Any]:
    """Extract mail information from an Outlook .msg file."""
    if not msg_path.is_file():
        raise ConfigError(f"MSG file not found: {msg_path}")

    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")
        msg_item = namespace.OpenSharedItem(str(msg_path.resolve()))
    except Exception as exc:
        raise ConfigError(f"Failed to open MSG file: {exc}") from exc

    mail_cfg: dict[str, Any] = {}

    # Extract recipients
    if msg_item.To:
        mail_cfg["to"] = [msg_item.To]
    if msg_item.CC:
        mail_cfg["cc"] = [msg_item.CC]
    if msg_item.BCC:
        mail_cfg["bcc"] = [msg_item.BCC]

    # Extract subject and body
    mail_cfg["subject"] = msg_item.Subject or ""
    mail_cfg["body"] = msg_item.Body or ""

    # Extract attachments
    attachments: list[str] = []
    if msg_item.Attachments.Count > 0:
        for attachment in msg_item.Attachments:
            # Get the file name, not the full path
            attachments.append(attachment.FileName)
    if attachments:
        mail_cfg["attachments"] = attachments

    return mail_cfg


def mail_cfg_to_toml(mail_cfg: dict[str, Any]) -> str:
    """Convert mail configuration to TOML format."""
    lines = ['[vars]', '']
    lines.append('[mail]')

    # Helper to format list values
    def format_value(key: str, value: Any) -> str:
        if isinstance(value, list):
            # Format as TOML array
            items = ', '.join(f'"{item}"' for item in value)
            return f'{key} = [{items}]'
        elif isinstance(value, str):
            # Escape double quotes in the string
            escaped = value.replace('\\', '\\\\').replace('"', '\\"')
            # If string is multiline, use triple quotes
            if '\n' in value:
                escaped = value.replace('\\', '\\\\').replace('"""', '\\"""')
                return f'{key} = """\n{escaped}\n"""'
            return f'{key} = "{escaped}"'
        return ""

    # Write mail config in a specific order
    for key in ["to", "cc", "bcc", "subject", "body", "attachments"]:
        if key in mail_cfg:
            lines.append(format_value(key, mail_cfg[key]))

    return '\n'.join(lines) + '\n'


def parse_args(argv: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Open Outlook mail pre-filled from TOML")
    parser.add_argument(
        "config",
        type=Path,
        nargs="?",
        default=Path("config.toml"),
        help="Path to the TOML file (default: ./config.toml)",
    )
    parser.add_argument(
        "--encoding",
        choices=["utf-8", "shift_jis"],
        default="utf-8",
        help="TOML file encoding (default: utf-8)",
    )
    parser.add_argument(
        "--print-batch",
        action="store_true",
        help="Print a drag-and-drop batch file template and exit",
    )
    parser.add_argument(
        "--extract-from-msg",
        type=Path,
        metavar="MSG_FILE",
        help="Extract mail configuration from an Outlook .msg file and print as TOML",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv or sys.argv[1:])
    if args.print_batch:
        print(BATCH_TEMPLATE.strip())
        return 0
    if args.extract_from_msg:
        try:
            mail_cfg = extract_mail_from_msg(args.extract_from_msg)
            toml_output = mail_cfg_to_toml(mail_cfg)
            print(toml_output, end="")
            return 0
        except ConfigError as exc:
            print(f"Configuration error: {exc}", file=sys.stderr)
            return 1
        except Exception as exc:  # pragma: no cover - surface COM errors
            print(f"Failed to extract from MSG file: {exc}", file=sys.stderr)
            return 2
    try:
        mail_cfg = load_config(args.config, encoding=args.encoding)
        build_mail(mail_cfg)
    except ConfigError as exc:
        print(f"Configuration error: {exc}", file=sys.stderr)
        return 1
    except Exception as exc:  # pragma: no cover - surface COM errors
        print(f"Failed to open mail: {exc}", file=sys.stderr)
        return 2
    return 0
