"""静态版抓取模块：复用 /workspace/fetch_daily_lottery.py 的官方接口抓取逻辑。

仅转发 fetch_all()，不写入任何文件；由 lottery_static/build.py 调用。
"""
import importlib.util
import os
import sys

_ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", ".."))
_TARGET = os.path.join(_ROOT, "fetch_daily_lottery.py")


def _load():
    if _ROOT not in sys.path:
        sys.path.insert(0, _ROOT)
    spec = importlib.util.spec_from_file_location("_root_fetch_daily_lottery", _TARGET)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


_MOD = _load()


def fetch_all():
    return _MOD.fetch_all()
