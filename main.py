"""Entry point shim kept for compatibility."""

from mail_automation.cli import main


if __name__ == "__main__":
    raise SystemExit(main())
