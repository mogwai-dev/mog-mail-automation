import sys
from datetime import date
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

from mail_automation.cli import BATCH_TEMPLATE, ConfigError, load_config, main


def write_config(tmp_path: Path, content: str) -> Path:
    path = tmp_path / "config.toml"
    path.write_text(content, encoding="utf-8")
    return path


def test_loads_mail_section_with_template_vars(tmp_path: Path) -> None:
    content = (
        "\n"
        "[vars]\n"
        "user = \"Alice\"\n"
        "receiver = \"alice@example.com\"\n"
        "\n"
        "[mail]\n"
        "to = [\"{{ receiver }}\"]\n"
        "subject = \"{{ user }} subject\"\n"
        "body = \"Hi {{ user }}\"\n"
    )
    path = write_config(tmp_path, content)
    mail = load_config(path)
    assert mail["to"] == ["alice@example.com"]
    assert mail["subject"] == "Alice subject"
    assert mail["body"] == "Hi Alice"


def test_undefined_template_variable_raises(tmp_path: Path) -> None:
    content = (
        "\n"
        "[vars]\n"
        "user = \"Alice\"\n"
        "\n"
        "[mail]\n"
        "subject = \"{{ missing }}\"\n"
    )
    path = write_config(tmp_path, content)
    with pytest.raises(ConfigError):
        load_config(path)


def test_vars_can_reference_other_vars(tmp_path: Path) -> None:
    content = (
        "\n"
        "[vars]\n"
        "user = \"Alice\"\n"
        "receiver = \"{{ user | lower }}@example.com\"\n"
        "cc_list = [\"{{ receiver }}\"]\n"
        "\n"
        "[mail]\n"
        "to = [\"{{ receiver }}\"]\n"
        "cc = [\"{{ receiver }}\"]\n"
        "subject = \"ok\"\n"
    )
    path = write_config(tmp_path, content)
    mail = load_config(path)
    assert mail["to"] == ["alice@example.com"]
    assert mail["cc"] == ["alice@example.com"]


def test_vars_must_be_table(tmp_path: Path) -> None:
    content = (
        "\n"
        "vars = \"not a table\"\n"
        "\n"
        "[mail]\n"
        "subject = \"ok\"\n"
    )
    path = write_config(tmp_path, content)
    with pytest.raises(ConfigError):
        load_config(path)


def test_mail_table_is_required(tmp_path: Path) -> None:
    content = (
        "\n"
        "[vars]\n"
        "user = \"Alice\"\n"
    )
    path = write_config(tmp_path, content)
    with pytest.raises(ConfigError):
        load_config(path)


def test_print_batch_option_outputs_template(capsys: pytest.CaptureFixture[str]) -> None:
    exit_code = main(["--print-batch"])
    captured = capsys.readouterr()
    assert exit_code == 0
    assert "mog-mail-automation" in captured.out
    assert BATCH_TEMPLATE.strip() == captured.out.strip()


def test_today_filter_renders_current_date(tmp_path: Path) -> None:
    today = date.today().strftime("%Y-%m-%d")
    content = (
        "\n"
        "[mail]\n"
        "subject = \"{{ '' | today }}\"\n"
    )
    path = write_config(tmp_path, content)
    mail = load_config(path)
    assert mail["subject"] == today
