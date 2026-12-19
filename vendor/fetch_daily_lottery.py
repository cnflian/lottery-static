"""静态版抓取模块：复用主抓取脚本的官方接口抓取逻辑（GitHub Actions 独立运行时使用）。

仅转发 fetch_all()，不写入任何文件；由 lottery_static/build.py 调用。
优先加载同目录/上级仓库内的 fetch_daily_lottery.py；GitHub 仓库中不存在该文件时，
从 GITHUB_RAW_URL 指定的原始地址下载最新主脚本到本地后再加载，避免依赖固定仓库地址。
环境变量：
  GITHUB_RAW_URL   主脚本 fetch_daily_lottery.py 的 raw 地址（如 https://raw.githubusercontent.com/<owner>/<repo>/<branch>/fetch_daily_lottery.py）
  FETCH_MAIN_URL   可选：主脚本自身的参考地址（默认取 GITHUB_RAW_URL）
不依赖第三方包，仅使用 Python 标准库。
"""
import importlib.util
import os
import sys
import urllib.request

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.abspath(os.path.join(HERE, ".."))
LOCAL_CACHE = os.path.join(HERE, "_main_fetch_daily_lottery.py")
_REMOTE_URL = os.environ.get("GITHUB_RAW_URL") or os.environ.get("FETCH_MAIN_URL") or ""


def _candidates():
    for d in (ROOT, os.path.abspath(os.path.join(ROOT, ".."))):
        p = os.path.join(d, "fetch_daily_lottery.py")
        if os.path.isfile(p):
            yield p
    yield LOCAL_CACHE


def _download(url, dest):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=60) as resp:
        data = resp.read()
    if not data or b"def fetch_all" not in data:
        raise RuntimeError("下载的主抓取脚本内容无效：" + url)
    os.makedirs(os.path.dirname(dest), exist_ok=True)
    tmp = dest + ".tmp"
    with open(tmp, "wb") as f:
        f.write(data)
    os.replace(tmp, dest)


def _load():
    last_err = None
    for path in _candidates():
        if not os.path.isfile(path):
            continue
        try:
            spec = importlib.util.spec_from_file_location("_main_fetch_daily_lottery", path)
            mod = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(mod)
            return mod
        except Exception as exc:  # 本地缺失 render_preview 等情况继续尝试远程
            last_err = exc
    if _REMOTE_URL:
        try:
            _download(_REMOTE_URL, LOCAL_CACHE)
            spec = importlib.util.spec_from_file_location("_main_fetch_daily_lottery", LOCAL_CACHE)
            mod = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(mod)
            return mod
        except Exception as exc:
            last_err = exc
    raise RuntimeError("无法加载主抓取脚本 fetch_daily_lottery.py：" + str(last_err or "文件不存在"))


try:
    _MOD = _load()
except Exception as _exc:  # 延迟到 fetch_all 调用时报错，便于 build.py 产出明确错误
    _MOD = None
    _LOAD_ERR = _exc


def fetch_all():
    if _MOD is None:
        raise RuntimeError("抓取模块不可用：" + str(_LOAD_ERR))
    return _MOD.fetch_all()
