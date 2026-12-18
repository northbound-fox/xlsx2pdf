# -*- coding: utf-8 -*-
"""
_wps_fonts.py —— WPS / Excel 字体兼容工具（纯标准库，可被主程序与导出器共用）

职责
----
1. 枚举系统已安装字体（Windows 走注册表，Linux/POSIX 走 fc-list）；
2. 把 WPS/Excel 里的中文字体名映射为系统确实安装的字体名：
   - 宋体 -> SimSun、黑体 -> SimHei、仿宋 -> FangSong、楷体 -> KaiTi；
   - 缺失的 仿宋_GB2312 / 楷体_GB2312 / 方正小标宋简体 等按优先级回退；
   - 去掉竖排字体的 `@` 前缀（`@宋体` -> 宋体）；
3. 重写导出器临时副本（xl/styles.xml、theme1.xml、sharedStrings.xml、
   worksheets/*.xml 里的 rFont），不动源文件；
4. 判断"符号字体单元格"是否被误用于中文/通用 Unicode 符号。

只依赖标准库，避免给项目引入额外依赖。
"""

import html
import os
import re
import shutil
import subprocess
import tempfile
import zipfile
from collections import Counter
from xml.sax.saxutils import escape as _xml_escape


# --------------------------------------------------------------------------- #
# 字体候选链（从左到右取第一个"系统已安装"的）
# --------------------------------------------------------------------------- #
DEFAULT_CJK_CHAIN = (
    "SimSun", "宋体",
    "Microsoft YaHei", "微软雅黑",
    "DengXian", "等线",
    "Noto Sans SC", "Noto Sans CJK SC",
    "WenQuanYi Micro Hei", "PingFang SC", "STHeiti",
)

FONT_CHAINS = {
    "宋体": ("SimSun", "NSimSun", "宋体", "新宋体") + DEFAULT_CJK_CHAIN,
    "SimSun": ("SimSun", "宋体", "NSimSun") + DEFAULT_CJK_CHAIN,
    "新宋体": ("NSimSun", "SimSun", "新宋体", "宋体") + DEFAULT_CJK_CHAIN,
    "NSimSun": ("NSimSun", "SimSun", "新宋体", "宋体") + DEFAULT_CJK_CHAIN,
    "黑体": ("SimHei", "黑体") + DEFAULT_CJK_CHAIN,
    "SimHei": ("SimHei", "黑体") + DEFAULT_CJK_CHAIN,
    "仿宋": ("FangSong", "仿宋", "FangSong_GB2312", "仿宋_GB2312") + DEFAULT_CJK_CHAIN,
    "FangSong": ("FangSong", "仿宋", "FangSong_GB2312", "仿宋_GB2312") + DEFAULT_CJK_CHAIN,
    "仿宋_GB2312": ("仿宋_GB2312", "FangSong_GB2312", "FangSong", "仿宋") + DEFAULT_CJK_CHAIN,
    "FangSong_GB2312": ("FangSong_GB2312", "仿宋_GB2312", "FangSong", "仿宋") + DEFAULT_CJK_CHAIN,
    "楷体": ("KaiTi", "楷体", "KaiTi_GB2312", "楷体_GB2312") + DEFAULT_CJK_CHAIN,
    "KaiTi": ("KaiTi", "楷体", "KaiTi_GB2312", "楷体_GB2312") + DEFAULT_CJK_CHAIN,
    "楷体_GB2312": ("楷体_GB2312", "KaiTi_GB2312", "KaiTi", "楷体") + DEFAULT_CJK_CHAIN,
    "KaiTi_GB2312": ("KaiTi_GB2312", "楷体_GB2312", "KaiTi", "楷体") + DEFAULT_CJK_CHAIN,
    "微软雅黑": ("Microsoft YaHei", "微软雅黑") + DEFAULT_CJK_CHAIN,
    "Microsoft YaHei": ("Microsoft YaHei", "微软雅黑") + DEFAULT_CJK_CHAIN,
    "等线": ("DengXian", "等线") + DEFAULT_CJK_CHAIN,
    "DengXian": ("DengXian", "等线") + DEFAULT_CJK_CHAIN,
    "方正小标宋简体": (
        "方正小标宋简体", "FZXiaoBiaoSong-B05S", "FZXBSJW--GB1-0",
        "方正小标宋_GBK", "宋体", "SimSun",
    ) + DEFAULT_CJK_CHAIN,
    "方正小标宋_GBK": (
        "方正小标宋_GBK", "方正小标宋简体", "FZXiaoBiaoSong-B05S",
        "FZXBSJW--GB1-0", "宋体", "SimSun",
    ) + DEFAULT_CJK_CHAIN,
    "方正仿宋简体": (
        "方正仿宋简体", "FZFangSong-Z02S", "仿宋_GB2312", "FangSong_GB2312",
        "FangSong", "仿宋",
    ) + DEFAULT_CJK_CHAIN,
    "方正黑体简体": (
        "方正黑体简体", "FZHei-B01S", "黑体", "SimHei",
    ) + DEFAULT_CJK_CHAIN,
    "方正楷体简体": (
        "方正楷体简体", "FZKai-Z03S", "楷体_GB2312", "KaiTi_GB2312",
        "KaiTi", "楷体",
    ) + DEFAULT_CJK_CHAIN,
    "华文中宋": ("STZhongsong", "华文中宋", "宋体", "SimSun") + DEFAULT_CJK_CHAIN,
    "华文仿宋": ("STFangsong", "华文仿宋", "仿宋", "FangSong") + DEFAULT_CJK_CHAIN,
    "华文楷体": ("STKaiti", "华文楷体", "楷体", "KaiTi") + DEFAULT_CJK_CHAIN,
}

# 字体名包含这些关键词时，按对应家族回退（覆盖 WPS 自定义/生僻中文字体名）
_CHAIN_HINTS = (
    ("小标宋", "方正小标宋简体"),
    ("仿宋", "仿宋_GB2312"),
    ("FangSong", "仿宋_GB2312"),
    ("楷", "楷体_GB2312"),
    ("Kai", "楷体_GB2312"),
    ("雅黑", "微软雅黑"),
    ("YaHei", "微软雅黑"),
    ("等线", "等线"),
    ("Deng", "等线"),
    ("黑体", "黑体"),
    ("Hei", "黑体"),
    ("宋", "宋体"),
    ("Song", "宋体"),
    ("SimSun", "宋体"),
)


def _casefold_map(installed):
    values = installed.values() if isinstance(installed, dict) else installed
    return {str(k).strip().casefold(): str(k).strip() for k in values}


def _chain_lookup(name):
    if name in FONT_CHAINS:
        return FONT_CHAINS[name]
    low = name.casefold()
    for key, chain in FONT_CHAINS.items():
        if key.casefold() == low:
            return chain
    for needle, key in _CHAIN_HINTS:
        if needle.casefold() in low:
            return FONT_CHAINS[key]
    return None


def default_cjk_name(installed=None):
    """返回系统里第一个可用的默认中文字体名；都没有时返回 None。"""
    if installed is None:
        installed = get_installed_fonts()
    cmap = _casefold_map(installed)
    for cand in DEFAULT_CJK_CHAIN:
        hit = cmap.get(cand.casefold())
        if hit:
            return hit
    return None


def is_symbol_font(name):
    """是否 WPS/Office 常见的符号/图标字体。"""
    if not name:
        return False
    low = str(name).strip().lstrip("@").casefold()
    if not low:
        return False
    if low.startswith("symbol") or low.startswith("wingdings") or low.startswith("webdings"):
        return True
    return low in {
        "marlett", "mt extra", "mtextra", "zapf dingbats",
        "bookshelf symbol 7", "ms outlook", "ms reference specialty",
    }


def needs_asian_override(text, font_name):
    """西文字体（Calibri/Arial/Times 等）承载中文时，需单独指定亚洲字体槽位。

    否则 LibreOffice 会退到系统通用字体（常见是 NotoSansSC-Thin 变量字体），
    导出为 Type3 字形，影响显示与复制。保留原西文字体，只改 CharFontNameAsian。
    """
    if not text or not font_name:
        return False
    stripped = str(font_name).strip().lstrip("@").strip()
    if not stripped or is_symbol_font(stripped):
        return False  # 符号字体由 needs_cjk_override 全槽位处理
    if _chain_lookup(stripped) is not None or _has_cjk(stripped):
        return False  # 本身就是中文字体
    for ch in str(text):
        if _has_cjk(ch):
            return True
    return False


def needs_cjk_override(text, font_name):
    """符号字体单元格里出现中文/通用 Unicode 符号时，判定需要改成中文字体。

    保留真正的符号用法：ASCII 字符、Latin-1 字母（如 Wingdings 的 ✓/✗
    常存成 ü/þ）、Unicode 私有区 PUA 字符；其余 CJK、全角标点、U+2000
    以上的通用符号（±×÷ 也单独列入）一律纠偏。
    """
    if not text or not is_symbol_font(font_name):
        return False
    for ch in str(text):
        o = ord(ch)
        if o < 128:
            continue
        if 0xE000 <= o <= 0xF8FF:      # PUA：Wingdings 专用字符
            continue
        if o >= 0x2000:                # CJK、全角、通用符号、箭头、①、㎡ 等
            return True
        if ch in "±×÷¬":
            return True
    return False


# --------------------------------------------------------------------------- #
# 系统字体枚举
# --------------------------------------------------------------------------- #
_SUFFIX_RE = re.compile(
    r"\s*\((?:TrueType|OpenType|All res|TrueType\/OpenType|Variable|VF)\)\s*$",
    re.I,
)


def _strip_font_reg_name(name):
    name = _SUFFIX_RE.sub("", name).strip()
    return name


def _fonts_windows():
    names = []
    try:
        import winreg
    except ImportError:
        return names
    key_path = r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"
    for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            with winreg.OpenKey(root, key_path) as key:
                i = 0
                while True:
                    try:
                        reg_name, _value, _typ = winreg.EnumValue(key, i)
                    except OSError:
                        break
                    i += 1
                    base = _strip_font_reg_name(reg_name)
                    for part in base.split("&"):
                        part = part.strip()
                        if part:
                            names.append(part)
        except OSError:
            continue
    return names


def _fonts_fc_list():
    names = []
    if not shutil.which("fc-list"):
        return names
    try:
        out = subprocess.run(
            ["fc-list", ":", "family"],
            stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, timeout=15,
        ).stdout
    except Exception:
        return names
    for line in out.decode("utf-8", "replace").splitlines():
        for part in line.split(","):
            part = part.strip()
            if part:
                names.append(part)
    return names


def get_installed_fonts():
    """返回 {大小写折叠后的字体名: 原名} 的字典。无法枚举时返回 {}。"""
    raw = []
    if os.name == "nt":
        raw = _fonts_windows()
    else:
        raw = _fonts_fc_list()
    result = {}
    for name in raw:
        clean = str(name).strip()
        if not clean:
            continue
        low = clean.casefold()
        if low not in result:
            result[low] = clean
    return result


def resolve_font(name, installed, extra_map=None):
    """把字体名解析为系统可用的字体名。

    返回 (target, status)：
      status: kept / aliased / fallback / latin_missing / empty
    """
    raw = (name or "").strip()
    if not raw:
        return None, "empty"

    # 用户显式映射优先（--font-map / 配置文件）
    if extra_map:
        emap = {str(k).strip().casefold(): str(v).strip() for k, v in extra_map.items()}
        hit = emap.get(raw.casefold())
        if hit:
            return hit, "aliased"
        if raw.startswith("@"):
            hit = emap.get(raw.lstrip("@").strip().casefold())
            if hit:
                return hit, "aliased"

    stripped = raw.lstrip("@").strip()
    chain = _chain_lookup(stripped)

    if installed:
        cmap = _casefold_map(installed)
        if chain:
            for cand in chain:
                hit = cmap.get(cand.casefold())
                if hit:
                    return hit, ("kept" if hit.casefold() == raw.casefold() else "aliased")
            # 链里一个都没装：最后退回默认中文链
            for cand in DEFAULT_CJK_CHAIN:
                hit = cmap.get(cand.casefold())
                if hit:
                    return hit, "fallback"
            return None, "fallback"

        # 未知字体：已安装则保留
        hit = cmap.get(raw.casefold())
        if hit:
            return hit, "kept"
        hit = cmap.get(stripped.casefold())
        if hit:
            return hit, "kept"

        # 中文字体但不在链里的（WPS 生僻字体）：回到默认中文链
        if _has_cjk(raw):
            for cand in DEFAULT_CJK_CHAIN:
                hit = cmap.get(cand.casefold())
                if hit:
                    return hit, "fallback"
            return None, "fallback"

        # 拉丁/符号字体缺失：不强行替换，交给 LibreOffice 兜底
        return raw, "latin_missing"

    # 没拿到安装列表：只做已知的中文映射（保守不替换未知字体）
    if chain:
        return chain[0], ("kept" if chain[0].casefold() == raw.casefold() else "aliased")
    return raw, "kept"


def _has_cjk(text):
    for ch in text:
        o = ord(ch)
        if 0x2E80 <= o <= 0x9FFF or 0xF900 <= o <= 0xFAFF or 0xFF00 <= o <= 0xFFEF:
            return True
    return False


# --------------------------------------------------------------------------- #
# 副本字体重写
# --------------------------------------------------------------------------- #
_NAME_RE = re.compile(r'(<name\b[^>]*\bval=")([^"]*)(")')
_RFONT_RE = re.compile(r'(<rFont\b[^>]*\bval=")([^"]*)(")')
_THEME_EA_RE = re.compile(r'(<a:ea\b[^>]*\btypeface=")([^"]*)(")')
_THEME_HANS_RE = re.compile(
    r'(<a:font\b[^>]*\bscript="Hans"[^>]*\btypeface=")([^"]*)(")'
)


class _Collector:
    def __init__(self, installed, extra_map):
        self.installed = installed
        self.extra_map = extra_map
        self.replacements = Counter()
        self.statuses = {}
        self.missing = set()
        self.default_cjk = default_cjk_name(installed) if installed else None

    def resolve(self, raw):
        # XML 里既可能是 &amp; 这类实体，也可能是 &#x5B8B; 这类数字字符引用
        xml_raw = html.unescape(raw)
        target, status = resolve_font(xml_raw, self.installed, self.extra_map)
        if target is None:
            self.missing.add(xml_raw)
            return raw
        if status == "latin_missing":
            self.missing.add(xml_raw)
            return raw
        if target != xml_raw:
            self.replacements[(xml_raw, target)] += 1
            self.statuses[xml_raw] = status
            return _xml_escape(target, {'"': "&quot;"})
        return raw


def _rewrite_attr(pattern, text, collector):
    def sub(match):
        return match.group(1) + collector.resolve(match.group(2)) + match.group(3)
    return pattern.sub(sub, text)


def _rewrite_theme(text, collector):
    cjk = collector.default_cjk
    if not cjk:
        return text

    def sub_ea(match):
        val = match.group(2).strip()
        if not val:
            return match.group(1) + _xml_escape(cjk) + match.group(3)
        return match.group(1) + collector.resolve(val) + match.group(3)

    new = _THEME_EA_RE.sub(sub_ea, text)
    new = _rewrite_attr(_THEME_HANS_RE, new, collector)
    return new


def _rewrite_styles(text, collector):
    default_cjk = collector.default_cjk

    def fix_font(match):
        block = match.group(0)
        if not re.search(r"<name\b", block):
            # WPS 常写 <font><b/><sz .../></font> 省略 name：LibreOffice 会退到
            # Noto Sans SC Thin 变量字体并导出 Type3 字形。这里显式补默认中文字体。
            if not default_cjk:
                return block
            escaped = _xml_escape(default_cjk)
            collector.replacements[("(未指定)", default_cjk)] += 1
            collector.statuses.setdefault("(未指定)", "fallback")
            if block.endswith("/>"):
                return block[:-2].rstrip() + '><name val="%s"/></font>' % escaped
            return block[:-len("</font>")] + '<name val="%s"/></font>' % escaped
        return _rewrite_attr(_NAME_RE, block, collector)
    return re.sub(r"<font\b[^>]*>.*?</font>|<font\b[^>]*/>", fix_font, text, flags=re.S)


def rewrite_xlsx_fonts(path, extra_map=None):
    """重写工作簿副本里的字体名；返回兼容报告字典（可 JSON 序列化）。"""
    if not zipfile.is_zipfile(path):
        return {
            "skipped": True,
            "reason": "非 .xlsx/.xlsm 压缩包（如 .xls 老格式），跳过字体规范化",
            "replaced": [], "missing": [], "theme_ea": None,
            "rewritten_entries": [],
        }
    installed = get_installed_fonts()
    if not installed:
        return {
            "skipped": True,
            "reason": "无法枚举系统字体（Windows 需 winreg，Linux 需 fc-list），已跳过字体规范化",
            "replaced": [],
            "missing": [],
            "theme_ea": None,
        }

    collector = _Collector(installed, extra_map)
    path = str(path)
    tmp_fd, tmp_path = tempfile.mkstemp(
        prefix="xlsx2pdf_font_", suffix=".xlsx", dir=os.path.dirname(path) or None
    )
    os.close(tmp_fd)
    rewritten = []
    try:
        with zipfile.ZipFile(path, "r") as zin, \
                zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                name = item.filename
                data = zin.read(name)
                low = name.lower()
                is_target = (
                    low == "xl/styles.xml"
                    or low == "xl/sharedstrings.xml"
                    or (low.startswith("xl/theme/") and low.endswith(".xml"))
                    or (low.startswith("xl/worksheets/") and low.endswith(".xml"))
                )
                if is_target and not name.endswith("/"):
                    try:
                        text = data.decode("utf-8")
                    except UnicodeDecodeError:
                        text = None
                    if text is not None:
                        new = text
                        if low == "xl/styles.xml":
                            new = _rewrite_styles(text, collector)
                        elif low.startswith("xl/theme/"):
                            new = _rewrite_theme(text, collector)
                        elif low == "xl/sharedstrings.xml" or low.startswith("xl/worksheets/"):
                            new = _rewrite_attr(_RFONT_RE, text, collector)
                        if new != text:
                            data = new.encode("utf-8")
                            rewritten.append(name)
                zout.writestr(item, data)
        os.replace(tmp_path, path)
    except Exception:
        try:
            os.remove(tmp_path)
        except OSError:
            pass
        raise

    replaced = [
        {"from": a, "to": b, "count": n, "status": collector.statuses.get(a, "aliased")}
        for (a, b), n in sorted(collector.replacements.items())
    ]
    return {
        "skipped": False,
        "replaced": replaced,
        "missing": sorted(collector.missing),
        "theme_ea": collector.default_cjk,
        "rewritten_entries": rewritten,
    }


def parse_font_map(items):
    """把 ["原字体=目标字体", ...] 解析为字典。"""
    result = {}
    for item in items or []:
        if not item or "=" not in item:
            continue
        src, dst = item.split("=", 1)
        src, dst = src.strip(), dst.strip()
        if src and dst:
            result[src] = dst
    return result


# --------------------------------------------------------------------------- #
# Sheet 选择器解析（放这里便于脱离 UNO 单测）
# --------------------------------------------------------------------------- #
def split_sheet_spec(spec):
    """按中英文逗号拆分工作表选择表达式。"""
    if not spec:
        return []
    if isinstance(spec, (list, tuple)):
        return [str(x).strip() for x in spec if str(x).strip()]
    return [x.strip() for x in re.split(r"[,，]", str(spec)) if x.strip()]


def resolve_sheet_selectors(all_names, wanted_spec="", exclude_spec=""):
    """把 名称 / 序号 / 序号区间 解析为名称集合与缺失项。

    返回 (selected_set, missing_names, excluded_set, invalid_tokens)。
    selected_set 为 None 表示未指定筛选（全部）。
    注意：selected_set 已剔除 excluded_set。
    """
    missing = []
    invalid = []

    def expand(spec):
        chosen = set()
        for tok in split_sheet_spec(spec):
            if tok.isdigit():
                idx = int(tok)
                if 1 <= idx <= len(all_names):
                    chosen.add(all_names[idx - 1])
                else:
                    invalid.append(tok)
                continue
            m = re.fullmatch(r"(\d+)\s*-\s*(\d+)", tok)
            if m:
                a, b = int(m.group(1)), int(m.group(2))
                if a > b:
                    a, b = b, a
                if a < 1 or b > len(all_names):
                    invalid.append(tok)
                    continue
                for idx in range(a, b + 1):
                    chosen.add(all_names[idx - 1])
                continue
            if tok in all_names:
                chosen.add(tok)
            else:
                missing.append(tok)
        return chosen

    selected = expand(wanted_spec) if split_sheet_spec(wanted_spec) else None
    excluded = expand(exclude_spec) if split_sheet_spec(exclude_spec) else set()
    if selected is not None:
        selected -= excluded
    return selected, missing, excluded, invalid
