"""
dataless_safe.py
================
读取 iCloud Drive 同步桌面下的文件时，可能因 macOS "Optimize Storage" 把文件
挪到云端（dataless 占位状态），导致 read_text / read_bytes / pd.read_excel 等
触发 OSError(11) "Resource deadlock avoided" 或类似错误。

封装一个带 brctl download 强制下载 + 重试的读法，避免每个脚本都自己写 retry。

用法：
    from dataless_safe import safe_read

    text = safe_read(fpath, lambda p: p.read_text(encoding='utf-8', errors='ignore'))
    df   = safe_read(fpath, lambda p: pd.read_excel(p))
    raw  = safe_read(fpath, lambda p: p.read_bytes())

retries=3 + sleep=2s 默认值在 iCloud 重新拉回大文件时通常够用；如果是大 .duckdb /
大 Excel，调用方可以手动放大 sleep。
"""
from __future__ import annotations

import subprocess
import time
from pathlib import Path
from typing import Any, Callable

_BRCTL = '/usr/bin/brctl'


def _force_download(path: Path) -> None:
    if not Path(_BRCTL).exists():
        return
    try:
        subprocess.run([_BRCTL, 'download', str(path)],
                       check=False, timeout=30,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except Exception:
        pass


def safe_read(path: Path | str,
              reader: Callable[[Path], Any],
              retries: int = 3,
              sleep: float = 2.0) -> Any:
    """
    用 reader(path) 读文件；遇到 OSError / IOError 时调 brctl download 强制拉回再重试。
    全部失败时把最后一次异常 raise 出去（调用方决定 skip / 报错）。
    """
    p = Path(path)
    last_err: BaseException | None = None
    for attempt in range(retries):
        try:
            return reader(p)
        except (OSError, IOError) as e:
            last_err = e
            print(f'  ⚠ {p.name} 读取失败 (attempt {attempt + 1}/{retries}): {e}; '
                  f'触发 brctl download 后重试...', flush=True)
            _force_download(p)
            time.sleep(sleep)
    assert last_err is not None
    raise last_err
