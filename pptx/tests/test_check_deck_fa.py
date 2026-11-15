# -*- coding: utf-8 -*-
"""Tests for the consulting-pptx-skill port (mechanical gate + assembler)."""
import re
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS))

from check_deck_fa import (  # noqa: E402
    check_count_match,
    check_title,
    fails,
    fw_len,
    warns,
)


def _reset():
    fails.clear()
    warns.clear()


def test_fw_len_counts_latin_half():
    assert fw_len("ABC") == pytest.approx(1.5)
    assert fw_len("عنوان") == pytest.approx(5.0)


def test_title_rejects_placeholders_and_step_tags():
    _reset()
    check_title(2, "متن نمونه ۱")
    assert any("placeholder" in f for f in fails)
    _reset()
    check_title(3, "مرحله ۱ اجرا")
    assert any("Step tag" in f for f in fails)


def test_count_match_flags_mismatch():
    _reset()
    check_count_match(4, "اجرای ۳ مرحله‌ای", "مرحله ۱ مرحله ۲ مرحله ۳ مرحله ۴")
    assert any("mismatch" in f for f in fails)


def test_count_match_accepts_match():
    _reset()
    check_count_match(4, "اجرای ۳ مرحله‌ای", "مرحله ۱ مرحله ۲ مرحله ۳")
    assert not fails


def test_draft_assembler_then_checker_catches_placeholders(tmp_path):
    pytest.importorskip("pptx")
    out = tmp_path / "draft.pptx"
    r = subprocess.run(
        [sys.executable, str(SCRIPTS / "pptx_new_fa.py"),
         "--parts", "cover,axis,back", "--title", "سند آزمایشی", "-o", str(out)],
        capture_output=True, text=True, cwd=ROOT,
    )
    assert r.returncode == 0, r.stderr
    assert out.exists()
    r = subprocess.run(
        [sys.executable, str(SCRIPTS / "check_deck_fa.py"), str(out)],
        capture_output=True, text=True, cwd=ROOT,
    )
    # draft intentionally ships storyline placeholders -> must FAIL, not pass
    assert r.returncode == 1
    assert "FAIL" in r.stdout
    assert "Title list" in r.stdout


def test_layout_checker_runs_on_draft(tmp_path):
    pytest.importorskip("pptx")
    out = tmp_path / "draft2.pptx"
    subprocess.run(
        [sys.executable, str(SCRIPTS / "pptx_new_fa.py"),
         "--parts", "cover,axis,back", "--title", "سند آزمایشی", "-o", str(out)],
        check=True, capture_output=True, cwd=ROOT,
    )
    r = subprocess.run(
        [sys.executable, str(SCRIPTS / "check_layout_fa.py"), str(out)],
        capture_output=True, text=True, cwd=ROOT,
    )
    assert "layout" in r.stdout.lower()
