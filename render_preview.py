"""把 Markdown 报告渲染为带样式的独立 HTML 文件。"""
import base64
import html
import json
import os
import re
import sys

DEFAULT_SRC = r"D:\Users\wzdns\Documents\开奖数据\每日汇总\2026-12-06.md"
DEFAULT_OUT = r"C:\Users\wzdns\WorkBuddy\automation-2026-12-05-21-46-51\report_preview.html"

CSS = """
*{box-sizing:border-box}
html,body{max-width:100%;overflow-x:hidden}
body{font-family:"Microsoft YaHei","Segoe UI",sans-serif;font-size:14px;color:#222;
     margin:0;padding:28px 32px;background:#fff;max-width:1280px}
h1{font-size:24px;border-bottom:2px solid #333;padding-bottom:8px;overflow-wrap:anywhere}
h2{font-size:18px;margin-top:26px;border-bottom:1px solid #ddd;padding-bottom:4px;overflow-wrap:anywhere}
blockquote{background:#f6f8fa;border-left:4px solid #2980b9;padding:8px 14px;margin:12px 0;overflow-wrap:anywhere}
code{background:#f2f2f2;padding:1px 4px;border-radius:3px;overflow-wrap:anywhere;word-break:break-all}
a{color:#06c;text-decoration:none;overflow-wrap:anywhere;word-break:break-all}
li{margin:4px 0;overflow-wrap:anywhere}
p{overflow-wrap:anywhere}
/* 表格响应式：宽度自适应容器；内容实在放不下时由 .table-wrap 出现横向滚动条，绝不撑破版面 */
.table-wrap{width:100%;max-width:100%;overflow-x:auto;-webkit-overflow-scrolling:touch;margin:10px 0 18px;
            border:1px solid #d0d7de;border-radius:4px}
.table-wrap table{border-collapse:collapse;font-size:14px;width:100%}
.table-wrap th,.table-wrap td{border:1px solid #d0d7de;padding:5px 10px;white-space:nowrap}
.lottery-name{font-weight:bold}
.lottery-freq{color:#888;font-size:12px;font-weight:normal}
.has-tip{cursor:pointer}
/* 彩种列只放 logo；名称与频次在悬停/点击提示里 */
.lottery-logo{display:inline-flex;align-items:center;justify-content:center;width:38px;height:38px;vertical-align:middle;outline:none}
.lottery-logo svg,.lottery-logo img{display:block;width:100%;height:100%;object-fit:contain}
/* 开奖号码字号稍微加大 */
.num{font-size:15px}
/* 期号悬停：官方开奖详情卡片（桌面 hover / 手机点击，面板内可滚动） */
.float-tip{display:none;position:fixed;z-index:9999;width:max-content;max-width:min(92vw,470px);
           max-height:76vh;overflow-y:auto;overscroll-behavior:contain;background:#fff;color:#222;
           font-size:12px;line-height:1.5;border:1px solid #d0d7de;border-radius:8px;
           box-shadow:0 8px 24px rgba(0,0,0,.18);padding:0;-webkit-overflow-scrolling:touch}
.dd{padding:12px 14px}
.dd-head{display:flex;align-items:baseline;justify-content:space-between;gap:12px;padding-bottom:6px;border-bottom:1px solid #eee}
.dd-head b{font-size:15px;color:#111}
.dd-head span{color:#666;font-size:12px}
.dd-date{color:#888;font-size:11px;margin:4px 0 8px}
.dd-row{display:flex;gap:10px;align-items:flex-start;margin:5px 0}
.dd-row label{flex:0 0 64px;color:#888}
.dd-row span,.dd-row b{flex:1;min-width:0}
.dd-pool{color:#c00}
.dd-nums{display:flex;flex-wrap:wrap;gap:2px 6px;font-weight:bold;font-size:14px}
.dd-red{color:#c00}
.dd-blue{color:#06c}
.dd-sub{margin:10px 0 4px;font-weight:bold;color:#333;border-left:3px solid #2980b9;padding-left:6px}
.dd-table{width:100%;border-collapse:collapse;font-size:11px;margin:4px 0 6px}
.dd-table th,.dd-table td{border:1px solid #e3e6ea;padding:3px 5px;text-align:right;white-space:nowrap}
.dd-table th:first-child,.dd-table td:first-child{text-align:left}
.dd-table th{background:#f6f8fa;color:#555;font-weight:normal}
.dd-note{background:#fff8e6;border-radius:4px;padding:6px 8px;margin:6px 0;color:#6b5900;white-space:normal;overflow-wrap:anywhere}
.dd-source{margin-top:8px;padding-top:6px;border-top:1px solid #eee;color:#999;font-size:11px}
.name-tip{font-size:13px;line-height:1.7}
/* 手机 / 窄屏适配 */
@media(max-width:640px){
  body{padding:16px 12px;font-size:13px}
  h1{font-size:19px}
  h2{font-size:16px;margin-top:20px}
  blockquote{padding:8px 10px;font-size:13px}
  .table-wrap{margin:10px 0 14px}
  .table-wrap table{font-size:12px}
  .table-wrap th,.table-wrap td{padding:4px 6px !important}
  .lottery-freq{font-size:11px}
  .num{font-size:14px}
  .lottery-logo{width:34px;height:34px}
  .float-tip{max-width:94vw;max-height:72vh}
  .dd{padding:10px 11px}
}
"""

# 双击开奖号码自动复制到剪贴板。单击仍只由 user-select:all 整段选中，不触碰剪贴板。
# 本地 file:// 下 navigator.clipboard 可能不可用，故保留 execCommand 降级路径。
COPY_JS = r"""
<script>
(function(){
  function hint(el, msg){
    var s = document.createElement('span');
    s.textContent = msg;
    s.style.cssText = 'margin-left:6px;color:#1a7f37;font-size:12px;font-weight:normal;user-select:none';
    el.parentNode.insertBefore(s, el.nextSibling);
    setTimeout(function(){ if(s.parentNode) s.parentNode.removeChild(s); }, 1200);
  }
  function legacyCopy(text){
    var sel = window.getSelection();
    var saved = sel.rangeCount ? sel.getRangeAt(0).cloneRange() : null;
    var ta = document.createElement('textarea');
    ta.value = text;
    ta.setAttribute('readonly', '');
    ta.style.cssText = 'position:fixed;left:-9999px;top:0;opacity:0';
    document.body.appendChild(ta);
    ta.select();
    var ok = false;
    try { ok = document.execCommand('copy'); } catch(e) { ok = false; }
    document.body.removeChild(ta);
    if(saved){ sel.removeAllRanges(); sel.addRange(saved); }
    return ok;
  }
  document.addEventListener('dblclick', function(ev){
    var node = ev.target;
    if(node && node.nodeType === 3) node = node.parentElement;
    var el = node && node.closest ? node.closest('.num') : null;
    if(!el) return;
    var text = el.textContent.trim();
    if(!text) return;
    var done = function(){ hint(el, '已复制'); };
    var fallback = function(){ if(legacyCopy(text)) done(); else hint(el, '复制失败'); };
    if(navigator.clipboard && navigator.clipboard.writeText){
      navigator.clipboard.writeText(text).then(done, fallback);
    } else {
      fallback();
    }
  });
})();
</script>
"""

# 期号 / 彩种提示：桌面 hover、手机点击均可弹出；富文本卡片内部可滚动。
TIP_JS = r"""
<script>
(function(){
  var tip = document.createElement('div');
  tip.className = 'float-tip';
  document.body.appendChild(tip);
  var current = null;
  var hideTimer = null;
  function cancelHide(){ if(hideTimer){ clearTimeout(hideTimer); hideTimer = null; } }
  function show(el){
    var raw = el.getAttribute('data-tip');
    if(!raw) return;
    cancelHide();
    tip.innerHTML = raw;
    tip.style.display = 'block';
    var r = el.getBoundingClientRect();
    var w = tip.offsetWidth, h = tip.offsetHeight;
    var left = r.left;
    if(left + w > window.innerWidth - 8) left = window.innerWidth - w - 8;
    if(left < 8) left = 8;
    var top = r.bottom + 6;
    if(top + h > window.innerHeight - 8) top = r.top - h - 6;
    if(top < 8) top = 8;
    tip.style.left = left + 'px';
    tip.style.top = top + 'px';
    current = el;
  }
  function hide(){ cancelHide(); tip.style.display = 'none'; current = null; }
  function scheduleHide(){ cancelHide(); hideTimer = setTimeout(hide, 180); }
  function findTipEl(node){
    if(!node) return null;
    if(node.nodeType === 3) node = node.parentElement;
    var direct = node.closest ? node.closest('.has-tip') : null;
    if(direct) return direct;
    var cell = node.closest ? node.closest('td') : null;
    return cell ? cell.querySelector('.has-tip') : null;
  }
  document.addEventListener('click', function(ev){
    if(tip.contains(ev.target)) return;
    var el = findTipEl(ev.target);
    if(el){ ev.stopPropagation(); if(current === el) hide(); else show(el); }
    else { hide(); }
  });
  var canHover = window.matchMedia && window.matchMedia('(hover: hover)').matches;
  if(canHover){
    document.addEventListener('mouseover', function(ev){
      var el = findTipEl(ev.target);
      if(el){ cancelHide(); if(el !== current) show(el); }
      else if(tip.contains(ev.target)){ cancelHide(); }
    });
    document.addEventListener('mouseout', function(ev){
      var el = findTipEl(ev.target);
      if(el && el === current) scheduleHide();
    });
    tip.addEventListener('mouseenter', cancelHide);
    tip.addEventListener('mouseleave', scheduleHide);
  }
  window.addEventListener('scroll', function(ev){
    if(current && !(ev.target && tip.contains(ev.target))) hide();
  }, true);
  document.addEventListener('keydown', function(ev){ if(ev.key === 'Escape') hide(); });
})();
</script>
"""


def inline(text):
    text = html.escape(text, quote=False)
    text = text.replace("&lt;br&gt;", "<br>")  # 保留标题里的主动换行标记
    text = re.sub(r"`([^`]+)`", r"<code>\1</code>", text)
    text = re.sub(r"&lt;(https?://.+?)&gt;", r'<a href="\1">\1</a>', text)
    text = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", text)
    return text


def attr_tip(tip):
    """把提示 HTML 安全编码进 data-tip 属性；浏览器读属性时还原，再由 JS 渲染富文本。"""
    return html.escape(str(tip or ""), quote=True)


# 彩种官方 logo：素材取自福彩/体彩官网并统一处理为 96x96 PNG，内嵌 data URI 保证离线可用。
LOGO_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "lottery_logos")
LOTTERY_LOGO_FILES = {
    "双色球": "ssq.png",
    "福彩3D": "fc3d.png",
    "快乐8": "kl8.png",
    "七乐彩": "qlc.png",
    "大乐透": "dlt.png",
    "体彩排列三": "pl3.png",
    "体彩排列五": "pl5.png",
    "七星彩": "qxc.png",
    "浙江6加1": "zj6j1.png",
    "浙江20选5": "zj205.png",
}
_logo_cache = {}


def lottery_logo(name):
    """返回彩种官方 logo（base64 内嵌 img）；素材缺失时降级为文字徽章。"""
    if name not in _logo_cache:
        filename = LOTTERY_LOGO_FILES.get(name)
        path = os.path.join(LOGO_DIR, filename) if filename else ""
        try:
            with open(path, "rb") as f:
                b64 = base64.b64encode(f.read()).decode("ascii")
            _logo_cache[name] = (f'<img class="logo-img" alt="{html.escape(name, quote=True)}" '
                                 f'src="data:image/png;base64,{b64}">')
        except OSError:
            label = html.escape(name[:2])
            _logo_cache[name] = (f'<svg viewBox="0 0 36 36" xmlns="http://www.w3.org/2000/svg" '
                                 f'aria-hidden="true"><circle cx="18" cy="18" r="17" fill="#607d8b"/>'
                                 f'<text x="18" y="23" text-anchor="middle" font-size="13" '
                                 f'font-weight="700" fill="#fff">{label}</text></svg>')
    return _logo_cache[name]


RED_NUM = '<span class="num" style="font-weight:bold;color:#c00;white-space:nowrap;user-select:all">{}</span>'
RED_WRAP = ('<span class="num" style="font-weight:bold;color:#c00;'
            'white-space:normal;overflow-wrap:anywhere;word-break:break-word;user-select:all">{}</span>')
BLUE_NUM = '<span class="num" style="font-weight:bold;color:#06c;white-space:nowrap;user-select:all">{}</span>'


def cell_style_for(col_name):
    """开奖号码列允许折行（快乐8 自动换行）；彩种、期号列保持单行不折行。"""
    if col_name == "开奖号码":
        return "white-space:normal;word-break:break-word;overflow-wrap:anywhere;user-select:none"
    return "white-space:nowrap;user-select:none"


def styled_cell(text, col_name, tip=""):
    """按列名给单元格注入样式：号码红蓝加大加粗、快乐8 软换行、其余禁止换行。
    tip 为期号列的悬停提示，由外部 .tips.json 按「彩种|期号」查表传入。"""
    raw = text.strip()
    text = re.sub(r"</?span[^>]*>", "", raw)  # 剥离 MD 自带的配色 span，避免嵌套
    # 彩种列：只显示徽章 logo；悬停 / 点击显示名称与开奖频次
    if col_name == "彩种":
        m = re.match(r"^(.+?)（(.+?)）$", text)
        name = m.group(1) if m else text
        freq = m.group(2) if m else ""
        name_tip = ('<div class="name-tip"><b>' + html.escape(name) + '</b><br>开奖频次：'
                    + html.escape(freq or "—") + '</div>')
        return (f'<span class="has-tip lottery-logo" tabindex="0" data-tip="{attr_tip(name_tip)}" '
                f'aria-label="{html.escape(name, quote=True)}">{lottery_logo(name)}</span>')
    # 期号列：期号一行、开奖日期小字一行；奖级明细支持桌面悬停 / 手机点击
    if col_name == "期号":
        attrs = f' class="has-tip" tabindex="0" data-tip="{attr_tip(tip)}"' if tip else ""
        m = re.match(r"^(.+?)（(.+?)）$", text)
        inner = ('<span class="lottery-name">' + html.escape(m.group(1)) +
                 '</span><br><span class="lottery-freq">' + html.escape(m.group(2)) + '</span>') if m \
            else html.escape(text)
        return f'<span{attrs}>{inner}</span>'
    # 开奖号码列：前区红、后区蓝同一行；奖池已移入期号详情，不在号码列重复显示
    if col_name == "开奖号码":
        red = re.search(r"color:#c00[^>]*>(.*?)</span>", raw)
        blue = re.search(r"color:#06c[^>]*>(.*?)</span>", raw)
        red = html.escape(red.group(1)) if red else ""
        blue = html.escape(blue.group(1)) if blue else ""
        cells = []
        if red:
            cells.append(RED_WRAP.format(red) if len(red.split()) == 20 else RED_NUM.format(red))
        if blue:
            cells.append(BLUE_NUM.format(blue))
        return " ".join(cells)
    if not text:
        return ""
    if text == "—":
        return '<nobr style="white-space:nowrap;user-select:all">—</nobr>' if col_name == "奖池金额（元）" else html.escape(text)
    return f'<nobr style="white-space:nowrap;user-select:all">{html.escape(text)}</nobr>'


def render(md_path, html_path):
    """把 Markdown 报告渲染为独立 HTML（含内联样式）。
    期号悬停提示从同名 .tips.json 读取（md 不含提示，保持干净）。"""
    with open(md_path, "r", encoding="utf-8") as f:
        lines = f.read().splitlines()

    # 提示数据：key = 「彩种文本|期号文本」，value = 提示文本
    tips = {}
    tips_path = os.path.splitext(md_path)[0] + ".tips.json"
    if os.path.isfile(tips_path):
        try:
            with open(tips_path, "r", encoding="utf-8") as f:
                tips = json.load(f)
        except (ValueError, OSError):
            tips = {}

    parts = []
    i = 0
    in_table = False
    list_mode = None
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()
        if stripped.startswith("<table"):
            in_table = True
        if in_table:
            parts.append(line)
            if stripped == "</table>":
                in_table = False
            i += 1
            continue
        if stripped.startswith("|") and i + 1 < len(lines) and re.match(r"^\|[\s:|-]+\|$", lines[i + 1].strip()):
            header = [c.strip() for c in stripped.strip("|").split("|")]
            parts.append('<div class="table-wrap"><table>')
            parts.append("<thead><tr>" + "".join(
                f'<th style="{cell_style_for(c)};background:#f0f3f6;text-align:left">{inline(c)}</th>' for c in header
            ) + "</tr></thead><tbody>")
            name_idx = header.index("彩种") if "彩种" in header else -1
            issue_idx = header.index("期号") if "期号" in header else -1
            j = i + 2
            while j < len(lines) and lines[j].strip().startswith("|"):
                cells = [c.strip() for c in lines[j].strip().strip("|").split("|")]
                row_tip = ""
                if name_idx >= 0 and issue_idx >= 0 and issue_idx < len(cells) and name_idx < len(cells):
                    key = cells[name_idx] + "|" + cells[issue_idx]
                    row_tip = tips.get(key, "")
                parts.append("<tr>" + "".join(
                    f'<td style="{cell_style_for(header[k] if k < len(header) else "")}">'
                    f'{styled_cell(c, header[k] if k < len(header) else "", row_tip if k == issue_idx else "")}</td>'
                    for k, c in enumerate(cells)
                ) + "</tr>")
                j += 1
            parts.append("</tbody></table></div>")
            i = j
            continue
        if not stripped:
            if list_mode:
                parts.append(f"</{list_mode}>")
                list_mode = None
            i += 1
            continue
        if stripped.startswith("### "):
            parts.append(f"<h3>{inline(stripped[4:])}</h3>")
        elif stripped.startswith("## "):
            parts.append(f"<h2>{inline(stripped[3:])}</h2>")
        elif stripped.startswith("# "):
            parts.append(f"<h1>{inline(stripped[2:])}</h1>")
        elif stripped.startswith("> "):
            parts.append(f"<blockquote>{inline(stripped[2:])}</blockquote>")
        elif re.match(r"^\d+\. ", stripped):
            if list_mode != "ol":
                if list_mode:
                    parts.append(f"</{list_mode}>")
                parts.append("<ol>")
                list_mode = "ol"
            item_text = re.sub(r"^\d+\. ", "", stripped)
            parts.append(f"<li>{inline(item_text)}</li>")
        elif stripped.startswith("- "):
            if list_mode != "ul":
                if list_mode:
                    parts.append(f"</{list_mode}>")
                parts.append("<ul>")
                list_mode = "ul"
            parts.append(f"<li>{inline(stripped[2:])}</li>")
        else:
            if list_mode:
                parts.append(f"</{list_mode}>")
                list_mode = None
            parts.append(f"<p>{inline(stripped)}</p>")
        i += 1
    if list_mode:
        parts.append(f"</{list_mode}>")

    doc = ("<!DOCTYPE html><html lang=\"zh-CN\"><head><meta charset=\"utf-8\">"
           "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">"
           "<title>开奖数据汇总</title><style>" + CSS + "</style></head><body>"
           + "\n".join(parts) + COPY_JS + TIP_JS + "</body></html>")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(doc)
    return html_path


if __name__ == "__main__":
    src = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_SRC
    out = sys.argv[2] if len(sys.argv) > 2 else DEFAULT_OUT
    print(render(src, out))
