#!/usr/bin/env python3
"""测试共享进程内 CLI 调用器（纯标准库，消除 170+ 次 Python 子进程冷启动开销）。"""

from __future__ import annotations

import contextlib
import io
import os
import sys
from pathlib import Path
from types import SimpleNamespace
from typing import Any

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = ROOT / "skills" / "paper-os" / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))


def run_script_in_process(
    module: Any,
    args: tuple[str, ...] | list[str],
    *,
    env_overrides: dict[str, str | None] | None = None,
    strip_env_keys: tuple[str, ...] = (),
) -> SimpleNamespace:
    """在当前进程内运行脚本 main(argv)，完整捕获 stdout/stderr/退出码与环境变量隔离。"""
    saved_env: dict[str, str | None] = {}
    keys_to_touch = set(strip_env_keys) | (set(env_overrides.keys()) if env_overrides else set())
    for k in keys_to_touch:
        saved_env[k] = os.environ.get(k)
    try:
        for k in strip_env_keys:
            os.environ.pop(k, None)
        if env_overrides:
            for k, v in env_overrides.items():
                if v is None:
                    os.environ.pop(k, None)
                else:
                    os.environ[k] = v

        out_buf = io.StringIO()
        err_buf = io.StringIO()
        rc = 0
        with contextlib.redirect_stdout(out_buf), contextlib.redirect_stderr(err_buf):
            try:
                ret = module.main(list(args))
                rc = int(ret) if ret is not None else 0
            except SystemExit as exc:
                code = exc.code
                if code is None:
                    rc = 0
                elif isinstance(code, int):
                    rc = code
                else:
                    err_buf.write(str(code) + "\n")
                    rc = 1
        return SimpleNamespace(returncode=rc, stdout=out_buf.getvalue(), stderr=err_buf.getvalue())
    finally:
        for k, prev in saved_env.items():
            if prev is None:
                os.environ.pop(k, None)
            else:
                os.environ[k] = prev
