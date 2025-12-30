# -*- coding: utf-8 -*-
"""
WandaERP_AllInOne.py  (Step1 ~ Step12)

【本版本重点能力（你要求的“可追溯/可排查”）】
1) ✅ 全流程中间状态快照（Excel）
   - 输出目录：<本次输出目录>/_debug_excels/
   - 典型输出：
     - Step6/7/8：df_add（追加前）落盘
     - Step4：形态.xlsx 读取结果/标准化后/匹配结果/0行诊断落盘
     - Step10：主表追加后(去重前)/被去重删除行/去重后/序号重排后
     - Step12：回填后(排重前)/按规则排重前/被删除行/按规则排重后/序号重排后
2) ✅ Step4（形态.xlsx）升级：自动识别表头行 + 列名标准化
3) ✅ Step8：类型/采购负责人 强制填“库存领料”，并提供预览 CSV + 快照
4) ✅ Step10：追加到主表（修复版）+ 仅对“新增范围”按类型去重（并落盘被删除行）
5) ✅ Step11/12：回填（非空不覆盖，红字）+ Step12 按规则排重（并落盘被删除行）

【目录约定】
- 原始文件放：<脚本目录>/原始文件/
- 本次输出到：<脚本目录>/加工结果/加工文件_YYYYMMDD_HHMMSS/

【主表】
- 默认主表文件名：变更物料跟进明细表.xlsx
- 可放在脚本目录，或放在 原始文件 目录
- Step10 会复制+修复成“修复版主表_时间戳.xlsx”，原主表不改

依赖：
- pandas
- openpyxl
- xlrd>=2.0.1  (读 .xls 项目总表)
"""

import sys
import atexit
import re
import zipfile
from pathlib import Path
from datetime import datetime, date

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font


# =============================================================================
# 配置
# =============================================================================
DEBUG = True              # True：每步询问继续；False：一口气跑完
ENCODING_CSV = "utf-8-sig"

RAW_DIRNAME = "原始文件"
OUT_ROOTNAME = "加工结果"

MASTER_FILENAME = "变更物料跟进明细表.xlsx"
PM_ALLOWED_PHASES = ["制造阶段", "验收阶段", "已验收", "发货任务"]

RED_FONT = Font(color="FFFF0000")

DATE_FMT = "yyyy/mm/dd"
DATE_COLS = ["发布日期", "需求日期", "预计交期", "实际到货日期", "领用日期"]

FOLLOWUP_COLUMNS = [
    "序号", "类型", "采购/加工负责人", "项目经理", "PO号", "PO行号",
    "PR号", "PR行号", "项目名称", "项目编码", "研发物料号", "图号/型号",
    "名称", "数量", "发布人", "发布日期", "需求日期", "预计交期", "实际到货日期",
    "领用日期", "领用给使用人", "变更类型", "跟踪状态", "状态", "是否延期到货", "备注"
]

# ✅ 内加工类类型（兼容“返修/翻修”）
INTERNAL_MFG_TYPES = {"内加工", "内加工返修", "内加工翻修"}

# ✅ 中间过程 Excel 快照开关（你要求的）
DUMP_INTERMEDIATE_EXCEL = True


# =============================================================================
# 日志/交互工具
# =============================================================================
def now_ts() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def log(msg: str):
    print(msg)


class TeeStream:
    """stdout/stderr 双写：控制台 + 文件"""
    def __init__(self, console_stream, file_stream):
        self.console = console_stream
        self.file = file_stream

    def write(self, s):
        self.console.write(s)
        self.console.flush()
        self.file.write(s)
        self.file.flush()

    def flush(self):
        self.console.flush()
        self.file.flush()


_LOG_FH = None
_ORIG_STDOUT = None
_ORIG_STDERR = None


def ensure_dir(p: Path):
    p.mkdir(parents=True, exist_ok=True)


def setup_log_to_file(run_dir: Path, run_ts: str) -> Path:
    """把所有 stdout/stderr 输出，同时写入 run_dir 下的 log 文件（带时间戳）。"""
    global _LOG_FH, _ORIG_STDOUT, _ORIG_STDERR

    ensure_dir(run_dir)
    log_path = run_dir / f"WandaERP_{run_ts}.log"

    _ORIG_STDOUT = sys.stdout
    _ORIG_STDERR = sys.stderr

    _LOG_FH = open(log_path, "w", encoding="utf-8", newline="\n")

    sys.stdout = TeeStream(_ORIG_STDOUT, _LOG_FH)
    sys.stderr = TeeStream(_ORIG_STDERR, _LOG_FH)

    def _cleanup():
        global _LOG_FH
        try:
            sys.stdout = _ORIG_STDOUT
            sys.stderr = _ORIG_STDERR
        except Exception:
            pass
        try:
            if _LOG_FH:
                _LOG_FH.flush()
                _LOG_FH.close()
        except Exception:
            pass
        _LOG_FH = None

    atexit.register(_cleanup)

    print("=" * 70)
    print(f"[日志] 已启用双写日志：控制台 + 文件")
    print(f"[日志] Log 文件：{log_path}")
    print("=" * 70)
    return log_path


def step_intro(step_name: str, title: str, adjustments=None, rules=None):
    """每一步开头输出：标题 + 调整点 + 规则。"""
    log("\n" + "-" * 78)
    log(f"开始执行 {step_name}：{title}")
    log("-" * 78)

    if adjustments:
        log("[本步调整点/变更点]")
        for i, a in enumerate(adjustments, 1):
            log(f"  {i}. {a}")

    if rules:
        log("[本步操作需求与规则]")
        for i, r in enumerate(rules, 1):
            log(f"  {i}. {r}")

    log("-" * 78)


def ask_continue(step_name: str):
    """DEBUG 交互：回车/y继续；n/q退出"""
    if not DEBUG:
        return

    while True:
        ans = input(f"\n[{step_name}] 执行完毕。回车或输入 y/yes 继续，输入 n/q 退出: ").strip().lower()
        if ans in ("", "y", "yes"):
            return
        if ans in ("n", "no", "q", "quit"):
            log("程序已停止（按用户选择）。")
            sys.exit(0)
        print("无效输入：请输入回车 / y / yes 继续，或 n / q 退出。")


def get_base_dir() -> Path:
    """python脚本=脚本目录；pyinstaller exe=exe目录"""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


# =============================================================================
# 强化归一化（解决“肉眼相同但key不同”的隐性问题）
# =============================================================================
def norm_str(x) -> str:
    """
    更强字符串归一化：
    - 去掉 NBSP/全角空格/零宽字符/BOM
    - 去首尾空格
    - None/NaN -> ''
    - '123.0' -> '123'
    """
    if x is None:
        return ""
    s = str(x)
    s = s.replace("\u00A0", " ")
    s = s.replace("\u3000", " ")
    s = s.replace("\ufeff", "")
    s = s.replace("\u200b", "")
    s = s.replace("\u200c", "")
    s = s.replace("\u200d", "")
    s = s.strip()
    if s.lower() == "nan":
        return ""
    if s.endswith(".0"):
        s = s[:-2]
    return s


def is_blank_value(v) -> bool:
    """None / NaN / '' / 只含空格"""
    if v is None:
        return True
    s = str(v)
    if s.lower().strip() == "nan":
        return True
    return s.strip() == ""


def norm_date_key(v) -> str:
    """日期归一化为 YYYY-MM-DD（用于去重 key）"""
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()

    s = norm_str(v)
    if not s:
        return ""
    m = re.search(r"(\d{4})[./-](\d{1,2})[./-](\d{1,2})", s)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        return f"{y:04d}-{mo:02d}-{d:02d}"
    return s


# =============================================================================
# ✅ 中间过程快照（Excel）
# =============================================================================
_DEBUG_EXCEL_DIR = None
_DEBUG_SEQ = 0


def _safe_filename(name: str) -> str:
    bad = r'\/:*?"<>|'
    out = "".join("_" if ch in bad else ch for ch in name)
    out = out.strip().strip(".")
    return out or "snapshot"


def set_debug_excel_dir(run_dir: Path):
    global _DEBUG_EXCEL_DIR
    if not DUMP_INTERMEDIATE_EXCEL:
        _DEBUG_EXCEL_DIR = None
        return
    _DEBUG_EXCEL_DIR = Path(run_dir) / "_debug_excels"
    _DEBUG_EXCEL_DIR.mkdir(parents=True, exist_ok=True)
    log("=" * 70)
    log("[调试快照] ✅ 已启用中间状态 Excel 输出")
    log(f"[调试快照] 目录：{_DEBUG_EXCEL_DIR}")
    log("=" * 70)


def dump_df_excel(df: pd.DataFrame, label: str, *, index: bool = False, head: int = None):
    """把 DataFrame 导出为 Excel，便于你回溯排查。"""
    global _DEBUG_SEQ
    if (not DUMP_INTERMEDIATE_EXCEL) or (_DEBUG_EXCEL_DIR is None):
        return

    _DEBUG_SEQ += 1
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    path = Path(_DEBUG_EXCEL_DIR) / f"{_DEBUG_SEQ:04d}_{_safe_filename(label)}_{ts}.xlsx"
    out = df.head(head) if head is not None else df
    try:
        out.to_excel(path, index=index, engine="openpyxl")
        log(f"[调试快照] 已导出：{path} (rows={len(out)})")
    except Exception as e:
        log(f"[调试快照][⚠️失败] 导出 {label} 失败：{e}")


def ws_header_map(ws):
    """第一行：列名->列号"""
    mp = {}
    for c in range(1, ws.max_column + 1):
        name = norm_str(ws.cell(1, c).value)
        if name:
            mp[name] = c
    return mp


def ws_last_data_row(ws):
    """最后一个有数据的行"""
    last = 1
    for r in range(2, ws.max_row + 1):
        row_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        if any(v is not None and str(v).strip() != "" for v in row_vals):
            last = r
    return last


def ws_to_dataframe(ws, *, row_start: int = 2, row_end: int = None) -> pd.DataFrame:
    """把 worksheet 当前数据（按第一行表头）转成 DataFrame，用于落盘快照。"""
    max_col = ws.max_column
    headers = [norm_str(ws.cell(1, c).value) or f"COL{c}" for c in range(1, max_col + 1)]

    if row_end is None:
        row_end = ws.max_row

    data = []
    for r in range(row_start, row_end + 1):
        row_vals = [ws.cell(r, c).value for c in range(1, max_col + 1)]
        if not any(v is not None and str(v).strip() != "" for v in row_vals):
            continue
        data.append(row_vals)

    return pd.DataFrame(data, columns=headers)


def dump_ws_excel(ws, label: str, *, row_start: int = 2, row_end: int = None, head: int = None):
    """把 worksheet（或指定行范围）落盘成 Excel。"""
    try:
        df = ws_to_dataframe(ws, row_start=row_start, row_end=row_end)
        dump_df_excel(df, label, index=False, head=head)
    except Exception as e:
        log(f"[调试快照][⚠️失败] dump_ws_excel({label}) 失败：{e}")


def dedup_with_snapshots(df: pd.DataFrame, subset, *, keep="first", label: str):
    """
    DataFrame 去重并落盘：
    - 去重前
    - 被去重的行
    - 去重后
    """
    dump_df_excel(df, f"{label}_去重前")
    dup_mask = df.duplicated(subset=subset, keep=keep)
    df_dup = df[dup_mask].copy()
    if len(df_dup) > 0:
        dump_df_excel(df_dup, f"{label}_被去重_重复行")
        log(f"[去重] {label}：发现重复行 {len(df_dup)}（将删除）")
    else:
        log(f"[去重] {label}：未发现重复行")
    df2 = df.drop_duplicates(subset=subset, keep=keep).copy()
    dump_df_excel(df2, f"{label}_去重后")
    return df2, df_dup


# =============================================================================
# 自动识别表头（用于“列名不固定/不在第1行”的情况）
# =============================================================================
def find_header_row_by_keywords(xlsx_path: Path, keywords, search_rows=15, sheet_name=None):
    """
    在前 search_rows 行里找“最像表头”的那行：命中 keywords 最多。
    返回：(header_index_0based, used_sheet)
    """
    wb = load_workbook(xlsx_path, data_only=True, read_only=True)
    if sheet_name is None:
        ws = wb.worksheets[0]
        used_sheet = ws.title
    else:
        ws = wb[sheet_name]
        used_sheet = sheet_name

    keywords = [k.strip() for k in keywords if k and k.strip()]
    best_row = 1
    best_hit = -1

    max_r = min(search_rows, ws.max_row)
    max_c = min(200, ws.max_column)  # 防止极宽表

    for r in range(1, max_r + 1):
        values = [norm_str(ws.cell(r, c).value) for c in range(1, max_c + 1)]
        hit = sum(1 for k in keywords if k in values)
        if hit > best_hit:
            best_hit = hit
            best_row = r

    wb.close()
    header = best_row - 1
    return max(header, 0), used_sheet


def read_excel_smart_header(xlsx_path: Path, must_have_cols, sheet_name=None, search_rows=15):
    """严格版：自动识别表头 + 校验 must_have_cols 必须存在"""
    header, used_sheet = find_header_row_by_keywords(
        xlsx_path, must_have_cols, search_rows=search_rows, sheet_name=sheet_name
    )

    df = pd.read_excel(
        xlsx_path,
        header=header,
        engine="openpyxl",
        sheet_name=used_sheet
    )

    if isinstance(df, dict):
        first_key = next(iter(df.keys()))
        df = df[first_key]
        used_sheet = first_key

    log(f"[读表] {xlsx_path.name} 使用工作表：{used_sheet}；表头行(1-based)：{header+1}")

    df.columns = [norm_str(c) for c in df.columns]
    miss = [c for c in must_have_cols if c not in df.columns]
    if miss:
        raise KeyError(
            f"在 {xlsx_path.name} 中找不到列：{miss}\n实际列名：{list(df.columns)}\n推断表头(header)={header} (1-based={header+1})\n使用sheet={used_sheet}"
        )
    return df


def read_excel_smart_header_fuzzy(xlsx_path: Path, keywords, sheet_name=None, search_rows=15):
    """
    宽松版：只用 keywords 帮助定位表头，但不强制校验列必然存在
    适合“形态.xlsx 列名不稳定”的场景
    """
    header, used_sheet = find_header_row_by_keywords(
        xlsx_path, keywords, search_rows=search_rows, sheet_name=sheet_name
    )

    df = pd.read_excel(
        xlsx_path,
        header=header,
        engine="openpyxl",
        sheet_name=used_sheet
    )

    if isinstance(df, dict):
        first_key = next(iter(df.keys()))
        df = df[first_key]
        used_sheet = first_key

    log(f"[读表] {xlsx_path.name} 使用工作表：{used_sheet}；表头行(1-based)：{header+1}（宽松模式）")
    df.columns = [norm_str(c) for c in df.columns]
    return df


def pick_first_existing_col(df: pd.DataFrame, candidates, purpose: str) -> str:
    """从 candidates 中按顺序挑第一个存在于 df.columns 的列名"""
    for c in candidates:
        if c in df.columns:
            return c
    raise KeyError(f"{purpose}：找不到候选列 {candidates}\n实际列名：{list(df.columns)}")


def ensure_std_col(df: pd.DataFrame, std_name: str, candidates) -> str:
    """
    把 df 中的“候选列”标准化复制成 std_name：
    - 若 df 已有 std_name：直接返回 std_name
    - 否则从 candidates 找到一个存在的列，复制为 std_name
    - 找不到：返回 ""（由上层决定是否报错）
    """
    if std_name in df.columns:
        return std_name
    src = None
    for c in candidates:
        if c in df.columns:
            src = c
            break
    if src is None:
        return ""
    df[std_name] = df[src]
    return std_name


# =============================================================================
# 日期显示格式统一（yyyy/mm/dd）
# =============================================================================
def apply_date_number_format(wb_path: Path, date_cols, fmt=DATE_FMT):
    """只改显示格式；字符串日期尽量转 datetime，确保显示 2025/10/22 这种格式"""
    wb = load_workbook(wb_path)
    ws = wb.worksheets[0]
    col = ws_header_map(ws)
    last_row = ws_last_data_row(ws)

    for name in date_cols:
        if name not in col:
            continue
        c = col[name]
        for r in range(2, last_row + 1):
            cell = ws.cell(r, c)
            if cell.value is None or str(cell.value).strip() == "":
                continue

            if isinstance(cell.value, str):
                s = cell.value.strip()
                m = re.search(r"(\d{4})[./-](\d{1,2})[./-](\d{1,2})", s)
                if m:
                    y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
                    try:
                        cell.value = datetime(y, mo, d)
                    except Exception:
                        pass

            cell.number_format = fmt

    wb.save(wb_path)
    wb.close()


# =============================================================================
# 主表强力修复：styles.xml + 删除 cols
# =============================================================================
def _xlsx_max_style_index(xlsx_path: Path) -> int:
    max_s = 0
    with zipfile.ZipFile(xlsx_path, "r") as z:
        for name in z.namelist():
            if name.startswith("xl/worksheets/sheet") and name.endswith(".xml"):
                data = z.read(name)
                for m in re.finditer(br's="(\d+)"', data):
                    try:
                        v = int(m.group(1))
                        if v > max_s:
                            max_s = v
                    except Exception:
                        pass
    return max_s


def _build_min_styles_xml(n_xf: int) -> bytes:
    n_xf = max(1, int(n_xf))
    cellxfs = "\n".join(
        ['    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'] * n_xf
    )
    xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="0"/>
  <fonts count="1">
    <font>
      <sz val="11"/>
      <color theme="1"/>
      <name val="Calibri"/>
      <family val="2"/>
      <scheme val="minor"/>
    </font>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <borders count="1">
    <border><left/><right/><top/><bottom/><diagonal/></border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="{n_xf}">
{cellxfs}
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
  <dxfs count="0"/>
  <tableStyles count="0" defaultTableStyle="TableStyleMedium9" defaultPivotStyle="PivotStyleLight16"/>
</styleSheet>
'''
    return xml.encode("utf-8")


def _strip_cols_block(sheet_xml_bytes: bytes) -> bytes:
    sheet_xml_bytes = re.sub(br"<cols[^>]*>.*?</cols>", b"", sheet_xml_bytes, flags=re.DOTALL)
    sheet_xml_bytes = re.sub(br"<cols[^>]*/>", b"", sheet_xml_bytes)
    return sheet_xml_bytes


def repair_xlsx_for_openpyxl_full(src_xlsx: Path, dst_xlsx: Path) -> Path:
    max_s = _xlsx_max_style_index(src_xlsx)
    n_xf = max_s + 1

    with zipfile.ZipFile(src_xlsx, "r") as zin, zipfile.ZipFile(dst_xlsx, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        has_styles = False
        for item in zin.infolist():
            data = zin.read(item.filename)

            if item.filename == "xl/styles.xml":
                data = _build_min_styles_xml(n_xf)
                has_styles = True

            if item.filename.startswith("xl/worksheets/sheet") and item.filename.endswith(".xml"):
                data = _strip_cols_block(data)

            zout.writestr(item, data)

        if not has_styles:
            zout.writestr("xl/styles.xml", _build_min_styles_xml(n_xf))

    return dst_xlsx


# =============================================================================
# Step12 查重（按你指定三规则）
# =============================================================================
def dedup_step12_by_rules_with_snapshots(ws, col_map: dict, step_name: str = "Step 12") -> int:
    """
    第12步专用查重（按用户规则）：
      规则一：类型=标准件/外协：key = PR号 + PR行号 + 研发物料号
      规则二：类型=内加工：key = 项目编码 + 研发物料号 + 图号/型号 + 发布日期
      规则三：类型=库存领料：key = 项目编码 + 研发物料号 + 图号/型号 + 发布日期

    ✅ 只在同类内对比（标准件/外协只和标准件/外协比；内加工只和内加工比；库存领料只和库存领料比）
    ✅ 只保留每个 key 的第一行，其余删除
    ✅ 删除内容：打印到控制台（写入 log）+ 导出 Excel 到 _debug_excels
    """

    dump_ws_excel(ws, f"{step_name}_按规则排重前", head=400)

    last_row = ws_last_data_row(ws)
    if last_row <= 2:
        log(f"[{step_name}-按规则查重] 数据行太少，无需查重。")
        return 0

    max_col = ws.max_column
    header_names = [norm_str(ws.cell(1, c).value) or f"COL{c}" for c in range(1, max_col + 1)]

    need = ["类型", "PR号", "PR行号", "研发物料号", "项目编码", "图号/型号", "发布日期"]
    miss = [x for x in need if x not in col_map]
    if miss:
        raise KeyError(f"{step_name} 查重缺少列：{miss}\n主表实际列：{list(col_map.keys())}")

    seen_std_out = {}   # 标准件/外协：key -> first_row
    seen_mfg = {}       # 内加工：key -> first_row
    seen_stock = {}     # 库存领料：key -> first_row

    to_delete = []  # (row_to_delete, keep_row, rule_name, key_tuple)

    for r in range(2, last_row + 1):
        row_vals = [ws.cell(r, c).value for c in range(1, max_col + 1)]
        if not any(v is not None and str(v).strip() != "" for v in row_vals):
            continue

        typ = norm_str(ws.cell(r, col_map["类型"]).value)

        pr = norm_str(ws.cell(r, col_map["PR号"]).value)
        pr_line = norm_str(ws.cell(r, col_map["PR行号"]).value)
        mat = norm_str(ws.cell(r, col_map["研发物料号"]).value)

        proj = norm_str(ws.cell(r, col_map["项目编码"]).value)
        drawing = norm_str(ws.cell(r, col_map["图号/型号"]).value)
        pub = norm_date_key(ws.cell(r, col_map["发布日期"]).value)

        # 规则一：标准件/外协（只跟标准件/外协比）
        if typ in ("标准件", "外协"):
            key = (pr, pr_line, mat)
            if key in seen_std_out:
                to_delete.append((r, seen_std_out[key], "规则一：标准件/外协(PR号+PR行号+研发物料号)", key))
            else:
                seen_std_out[key] = r
            continue

        # 规则二：内加工（只跟内加工比）
        #if typ == "内加工":
        if typ in INTERNAL_MFG_TYPES:  # 包含 "内加工", "内加工返修", "内加工翻修"
            key = (proj, mat, drawing, pub)
            if key in seen_mfg:
                to_delete.append((r, seen_mfg[key], "规则二：内加工(项目编码+研发物料号+图号/型号+发布日期)", key))
            else:
                seen_mfg[key] = r
            continue

        # 规则三：库存领料（只跟库存领料比）
        if typ == "库存领料":
            key = (proj, mat, drawing, pub)
            if key in seen_stock:
                to_delete.append((r, seen_stock[key], "规则三：库存领料(项目编码+研发物料号+图号/型号+发布日期)", key))
            else:
                seen_stock[key] = r
            continue

        # 其它类型：不参与 Step12 查重
        continue

    if not to_delete:
        log(f"[{step_name}-按规则查重] 未发现重复行。")
        dump_ws_excel(ws, f"{step_name}_按规则排重后", head=400)
        return 0

    # 删除前先抓取“将删除行”的内容（避免 delete 后行号变化）
    deleted_rows_info = []
    for (r_del, r_keep, rule_name, key) in to_delete:
        row_dict = {}
        for c in range(1, max_col + 1):
            row_dict[header_names[c - 1]] = ws.cell(r_del, c).value
        row_dict["_删除行(原行号)"] = r_del
        row_dict["_保留行(原行号)"] = r_keep
        row_dict["_删除原因"] = rule_name
        row_dict["_key"] = str(key)
        deleted_rows_info.append(row_dict)

    log(f"[{step_name}-按规则查重] 发现重复行 {len(to_delete)} 条，将保留每组第一行，删除其余行：")
    for info in deleted_rows_info:
        log(f"  [删除] 原行号={info.get('_删除行(原行号)')} 保留行={info.get('_保留行(原行号)')} "
            f"原因={info.get('_删除原因')} key={info.get('_key')}")
        # 你要求“把删除的内容打印出来”——这里打印整行字典（会进log）
        log(f"    行内容={info}")

    # 反向删除（避免行号变化影响）
    deleted = 0
    for (r_del, r_keep, rule_name, key) in sorted(to_delete, key=lambda x: x[0], reverse=True):
        ws.delete_rows(r_del, 1)
        deleted += 1

    dump_df_excel(pd.DataFrame(deleted_rows_info), f"{step_name}_按规则查重_被删除行明细")
    dump_ws_excel(ws, f"{step_name}_按规则排重后", head=400)

    log(f"[{step_name}-按规则查重] 完成：共删除重复行 {deleted} 行（仅保留每组第一行）。")
    return deleted


# =============================================================================
# Step 1~4：预处理 ongoing.csv
# =============================================================================
def step1_generate_pm_ongoing(raw_dir: Path, run_dir: Path) -> Path:
    step_intro(
        "Step 1",
        "生成 PM-ongoing.csv（按项目阶段筛选项目总表）",
        adjustments=["【快照】输出筛选结果 Excel（便于你核对项目号集合）"],
        rules=[
            "读取：中电鹏程项目管理部-项目总表.xls（第4行是列名 header=3）",
            f"筛选：项目阶段 ∈ {PM_ALLOWED_PHASES}",
            "输出：PM-ongoing.csv，并生成项目号_norm 便于匹配"
        ]
    )

    in_file = raw_dir / "中电鹏程项目管理部-项目总表.xls"
    if not in_file.exists():
        raise FileNotFoundError(f"找不到文件：{in_file}")

    df = pd.read_excel(in_file, header=3, engine="xlrd")
    df.columns = [norm_str(c) for c in df.columns]

    if "项目阶段" not in df.columns or "项目号" not in df.columns:
        raise KeyError(f"项目总表缺少列：项目阶段/项目号。实际列：{list(df.columns)}")

    df_out = df[df["项目阶段"].astype(str).str.strip().isin(PM_ALLOWED_PHASES)].copy()
    df_out["项目号_norm"] = df_out["项目号"].map(norm_str)

    dump_df_excel(df_out, "Step1_PM_筛选结果")

    out_file = run_dir / "PM-ongoing.csv"
    df_out.to_csv(out_file, index=False, encoding=ENCODING_CSV)

    log(f"[Step 1 完成] 筛选项目数量：{len(df_out)} 行")
    log(f"[Step 1 完成] 输出文件：{out_file}")
    ask_continue("Step 1")
    return out_file


def step2_generate_pr_ongoing(raw_dir: Path, run_dir: Path, pm_csv: Path) -> Path:
    step_intro(
        "Step 2",
        "生成 PR-ongoing.csv（按项目编码筛选 PR.xlsx）",
        adjustments=["【快照】输出匹配结果 Excel（便于排查某项目是否被筛掉）"],
        rules=[
            "匹配键：PR.xlsx[项目编码] ∈ PM-ongoing.csv[项目号_norm]",
            "输出：PR-ongoing.csv"
        ]
    )

    df_pm = pd.read_csv(pm_csv, encoding=ENCODING_CSV)
    pm_set = set(df_pm["项目号_norm"].map(norm_str))

    pr_file = raw_dir / "PR.xlsx"
    if not pr_file.exists():
        raise FileNotFoundError(f"找不到文件：{pr_file}")

    df_pr = pd.read_excel(pr_file, header=1, engine="openpyxl")
    df_pr.columns = [norm_str(c) for c in df_pr.columns]

    if "项目编码" not in df_pr.columns:
        raise KeyError(f"PR.xlsx 缺少列：项目编码。实际列：{list(df_pr.columns)}")

    df_pr["项目编码_norm"] = df_pr["项目编码"].map(norm_str)
    df_out = df_pr[df_pr["项目编码_norm"].isin(pm_set)].copy()

    dump_df_excel(df_out, "Step2_PR_匹配结果")

    out_file = run_dir / "PR-ongoing.csv"
    df_out.to_csv(out_file, index=False, encoding=ENCODING_CSV)

    log(f"[Step 2 完成] PR.xlsx 总行数：{len(df_pr)}；匹配后行数：{len(df_out)}")
    log(f"[Step 2 完成] 输出文件：{out_file}")
    ask_continue("Step 2")
    return out_file


def step3_generate_mo_ongoing(raw_dir: Path, run_dir: Path, pm_csv: Path) -> Path:
    step_intro(
        "Step 3",
        "生成 MO-ongoing.csv（按项目.编码筛选 MO.xlsx）",
        adjustments=["【快照】输出匹配结果 Excel"],
        rules=[
            "匹配键：MO.xlsx[项目.编码] ∈ PM-ongoing.csv[项目号_norm]",
            "输出：MO-ongoing.csv"
        ]
    )

    df_pm = pd.read_csv(pm_csv, encoding=ENCODING_CSV)
    pm_set = set(df_pm["项目号_norm"].map(norm_str))

    mo_file = raw_dir / "MO.xlsx"
    if not mo_file.exists():
        raise FileNotFoundError(f"找不到文件：{mo_file}")

    df_mo = pd.read_excel(mo_file, header=1, engine="openpyxl")
    df_mo.columns = [norm_str(c) for c in df_mo.columns]

    if "项目.编码" not in df_mo.columns:
        raise KeyError(f"MO.xlsx 缺少列：项目.编码。实际列：{list(df_mo.columns)}")

    df_mo["项目.编码_norm"] = df_mo["项目.编码"].map(norm_str)
    df_out = df_mo[df_mo["项目.编码_norm"].isin(pm_set)].copy()

    dump_df_excel(df_out, "Step3_MO_匹配结果")

    out_file = run_dir / "MO-ongoing.csv"
    df_out.to_csv(out_file, index=False, encoding=ENCODING_CSV)

    log(f"[Step 3 完成] MO.xlsx 总行数：{len(df_mo)}；匹配后行数：{len(df_out)}")
    log(f"[Step 3 完成] 输出文件：{out_file}")
    ask_continue("Step 3")
    return out_file


def step4_generate_xingtai_ongoing(raw_dir: Path, run_dir: Path, pm_csv: Path) -> Path:
    """
    ✅ Step4 升级：自动识别表头行 + 列名标准化
    输出稳定列供 Step8 使用：
      项目名称/项目编码/料号/料品规格/料品名称/成本数量/日期
    """
    step_intro(
        "Step 4",
        "生成 形态-ongoing.csv（自动识别表头行 + 列名标准化）",
        adjustments=[
            "✅ 自动识别表头行（前15行找命中关键词最多的一行作为表头）",
            "✅ 标准化列名，确保 Step8 必需列稳定",
            "✅ 若筛选后为0行：输出诊断日志并落盘快照"
        ],
        rules=[
            "读取：形态.xlsx（宽松智能表头）",
            "匹配键：形态表[项目编码类列] ∈ PM-ongoing.csv[项目号_norm]",
            "输出：形态-ongoing.csv（供 Step8 写入“库存领料”）"
        ]
    )

    df_pm = pd.read_csv(pm_csv, encoding=ENCODING_CSV)
    pm_codes = df_pm["项目号_norm"].map(norm_str).tolist()
    pm_set = set([c for c in pm_codes if c])

    x_file = raw_dir / "形态.xlsx"
    if not x_file.exists():
        raise FileNotFoundError(f"找不到文件：{x_file}")

    keywords = [
        "项目编码", "项目编号", "项目.编码", "PR项目.编码", "PO.项目.编码",
        "项目名称", "项目.名称", "PR项目.名称", "PO.项目.名称",
        "料号", "料品料号", "物料编码",
        "料品规格", "规格", "图号/型号",
        "料品名称", "品名", "名称",
        "成本数量", "数量", "领用数量",
        "日期", "业务日期", "创建时间", "领用日期"
    ]

    df_x = read_excel_smart_header_fuzzy(x_file, keywords=keywords, search_rows=15)
    dump_df_excel(df_x, "Step4_形态_原始读取结果", head=200)

    # 标准化
    ensure_std_col(df_x, "项目编码", ["项目编码", "项目编号", "项目.编码", "PR项目.编码", "PO.项目.编码"])
    ensure_std_col(df_x, "项目名称", ["项目名称", "项目.名称", "PR项目.名称", "PO.项目.名称"])
    ensure_std_col(df_x, "料号", ["料号", "料品料号", "物料编码"])
    ensure_std_col(df_x, "料品规格", ["料品规格", "规格", "图号/型号"])
    ensure_std_col(df_x, "料品名称", ["料品名称", "品名", "名称"])
    ensure_std_col(df_x, "成本数量", ["成本数量", "数量", "领用数量"])
    ensure_std_col(df_x, "日期", ["日期", "业务日期", "创建时间", "领用日期"])

    required = ["项目名称", "项目编码", "料号", "料品规格", "料品名称", "成本数量", "日期"]
    miss = [c for c in required if c not in df_x.columns]
    if miss:
        dump_df_excel(df_x, "Step4_形态_缺列时_df_x", head=300)
        raise KeyError(
            f"Step4：形态.xlsx 经过智能表头+标准化后仍缺少列：{miss}\n"
            f"实际列名：{list(df_x.columns)}\n"
            "建议：把形态.xlsx 的表头行截图给我，我可进一步增强候选列名映射。"
        )

    dump_df_excel(df_x[required].copy(), "Step4_形态_标准列视图", head=300)

    # 匹配筛选
    df_x["项目编码_norm"] = df_x["项目编码"].map(norm_str)
    df_out = df_x[df_x["项目编码_norm"].isin(pm_set)].copy()
    dump_df_excel(df_out[required + ["项目编码_norm"]].copy(), "Step4_形态_匹配后结果", head=300)

    if len(df_out) == 0:
        x_sample = [c for c in df_x["项目编码_norm"].dropna().map(norm_str).tolist() if c][:30]
        pm_sample = [c for c in pm_codes if c][:30]
        inter = set(x_sample).intersection(set(pm_sample))

        log("[Step 4][⚠️告警] 形态筛选结果为 0 行，后续 Step8 将无法追加“库存领料”。")
        log(f"[Step 4][诊断] PM 项目号样例（前30）：{pm_sample}")
        log(f"[Step 4][诊断] 形态项目号样例（前30）：{x_sample}")
        log(f"[Step 4][诊断] 样例交集数量：{len(inter)}；交集(最多20)：{list(inter)[:20]}")
        dump_df_excel(pd.DataFrame({"PM样例": pm_sample}), "Step4_诊断_PM样例")
        dump_df_excel(pd.DataFrame({"形态样例": x_sample}), "Step4_诊断_形态样例")

    out_file = run_dir / "形态-ongoing.csv"
    df_out.to_csv(out_file, index=False, encoding=ENCODING_CSV)

    log(f"[Step 4 完成] 形态.xlsx 匹配后行数：{len(df_out)}")
    log(f"[Step 4 完成] 输出文件：{out_file}")
    ask_continue("Step 4")
    return out_file


# =============================================================================
# Step 4-1 / Step 4-2：采购/入库 ongoing
# =============================================================================
def step4_1_generate_caigou_ongoing(raw_dir: Path, run_dir: Path, pm_csv: Path) -> Path:
    step_intro(
        "Step 4-1",
        "生成 采购-ongoing.csv（按项目编码筛选 采购.xlsx）",
        adjustments=[
            "【快照】落盘采购匹配结果 Excel",
            "【兼容】采购表项目列名优先使用 PR项目.编码（否则尝试 PO.项目.编码/项目编码/项目.编码）"
        ],
        rules=[
            "读取：采购.xlsx（自动识别表头行）",
            "匹配键：采购表[项目列] ∈ PM-ongoing.csv[项目号_norm]",
            "输出：采购-ongoing.csv（供 Step11 回填）"
        ]
    )

    df_pm = pd.read_csv(pm_csv, encoding=ENCODING_CSV)
    pm_set = set(df_pm["项目号_norm"].map(norm_str))

    caigou_xlsx = raw_dir / "采购.xlsx"
    if not caigou_xlsx.exists():
        raise FileNotFoundError(f"找不到文件：{caigou_xlsx}")

    must = ["PR单号", "PR行号", "料号", "创建人", "首次承诺日期", "PO单号", "PO行号"]
    df_cg = read_excel_smart_header(caigou_xlsx, must_have_cols=must)

    proj_col = pick_first_existing_col(
        df_cg,
        candidates=["PR项目.编码", "PO.项目.编码", "项目编码", "项目.编码"],
        purpose="Step4-1 采购表项目编码列"
    )
    log(f"[Step 4-1] 本次用于筛选的项目编码列：{proj_col}")

    df_cg["项目编码_norm"] = df_cg[proj_col].map(norm_str)
    df_out = df_cg[df_cg["项目编码_norm"].isin(pm_set)].copy()

    dump_df_excel(df_out, "Step4-1_采购_匹配后结果", head=300)

    out_file = run_dir / "采购-ongoing.csv"
    df_out.to_csv(out_file, index=False, encoding=ENCODING_CSV)

    log(f"[Step 4-1 完成] 匹配后行数：{len(df_out)} 行")
    log(f"[Step 4-1 完成] 输出文件：{out_file}")
    ask_continue("Step 4-1")
    return out_file


def step4_2_generate_ruku_ongoing(raw_dir: Path, run_dir: Path, pm_csv: Path) -> Path:
    step_intro(
        "Step 4-2",
        "生成 入库-ongoing.csv（按项目编码筛选 入库.xlsx）",
        adjustments=[
            "【快照】落盘入库匹配结果 Excel",
            "【兼容】入库表项目列名自动选择（项目编码/项目.编码/PR项目.编码/PO.项目.编码）"
        ],
        rules=[
            "读取：入库.xlsx（自动识别表头行）",
            "匹配键：入库表[项目列] ∈ PM-ongoing.csv[项目号_norm]",
            "输出：入库-ongoing.csv（供 Step12 回填）"
        ]
    )

    df_pm = pd.read_csv(pm_csv, encoding=ENCODING_CSV)
    pm_set = set(df_pm["项目号_norm"].map(norm_str))

    ruku_xlsx = raw_dir / "入库.xlsx"
    if not ruku_xlsx.exists():
        raise FileNotFoundError(f"找不到文件：{ruku_xlsx}")

    must = ["PO单号", "PO行号", "料号", "最终入库确认日期", "备注"]
    df_rk = read_excel_smart_header(ruku_xlsx, must_have_cols=must)

    proj_col = pick_first_existing_col(
        df_rk,
        candidates=["项目编码", "项目.编码", "PR项目.编码", "PO.项目.编码"],
        purpose="Step4-2 入库表项目编码列"
    )
    log(f"[Step 4-2] 本次用于筛选的项目编码列：{proj_col}")

    df_rk["项目编码_norm"] = df_rk[proj_col].map(norm_str)
    df_out = df_rk[df_rk["项目编码_norm"].isin(pm_set)].copy()

    dump_df_excel(df_out, "Step4-2_入库_匹配后结果", head=300)

    out_file = run_dir / "入库-ongoing.csv"
    df_out.to_csv(out_file, index=False, encoding=ENCODING_CSV)

    log(f"[Step 4-2 完成] 匹配后行数：{len(df_out)} 行")
    log(f"[Step 4-2 完成] 输出文件：{out_file}")
    ask_continue("Step 4-2")
    return out_file


# =============================================================================
# Step 5：创建本次明细表
# =============================================================================
def step5_create_followup(run_dir: Path, run_ts: str) -> Path:
    step_intro(
        "Step 5",
        "创建『变更物料跟进明细表_时间戳.xlsx』空表头",
        adjustments=["【快照】落盘空表头 Excel（用于核对列结构）"],
        rules=[
            "输出文件名：变更物料跟进明细表_YYYYMMDD_HHMMSS.xlsx",
            "列结构：FOLLOWUP_COLUMNS"
        ]
    )

    out_file = run_dir / f"变更物料跟进明细表_{run_ts}.xlsx"
    df = pd.DataFrame(columns=FOLLOWUP_COLUMNS)
    df.to_excel(out_file, index=False, engine="openpyxl")

    dump_df_excel(df, "Step5_空明细表表头")

    log(f"[Step 5 完成] 输出文件：{out_file}")
    ask_continue("Step 5")
    return out_file


# =============================================================================
# Step 6~8：写入 PR/MO/形态（你要求：追加前 df_add 落盘）
# =============================================================================
def step6_append_pr(pr_csv: Path, followup_xlsx: Path):
    step_intro(
        "Step 6",
        "写入 PR-ongoing.csv -> 本次明细表",
        adjustments=[
            "按料号前缀自动填【类型】：Y*=标准件；J*=外协",
            "✅【新增】追加前 df_add 落盘（中间状态可回溯）"
        ],
        rules=["写入明细表：PR号/PR行号/项目名称/项目编码/研发物料号/图号/型号/名称/数量/发布人/发布日期/需求日期"]
    )

    df_pr = pd.read_csv(pr_csv, encoding=ENCODING_CSV)
    df_pr.columns = [norm_str(c) for c in df_pr.columns]
    df_follow = pd.read_excel(followup_xlsx, engine="openpyxl")

    required = ["PR单号", "PR行号", "项目名称", "项目编码", "料号", "规格", "料品名称",
                "核准采购数量(采购单位)", "需求人员", "创建时间", "要求交货日期"]
    miss = [c for c in required if c not in df_pr.columns]
    if miss:
        raise KeyError(f"PR-ongoing.csv 缺少列：{miss}\n实际列名：{list(df_pr.columns)}")

    def pr_type(mat):
        m = norm_str(mat)
        if m.startswith("Y"):
            return "标准件"
        if m.startswith("J"):
            return "外协"
        return ""

    df_add = pd.DataFrame(columns=FOLLOWUP_COLUMNS)
    df_add["类型"] = df_pr["料号"].map(pr_type)

    df_add["PR号"] = df_pr["PR单号"]
    df_add["PR行号"] = df_pr["PR行号"]
    df_add["项目名称"] = df_pr["项目名称"]
    df_add["项目编码"] = df_pr["项目编码"]
    df_add["研发物料号"] = df_pr["料号"]
    df_add["图号/型号"] = df_pr["规格"]
    df_add["名称"] = df_pr["料品名称"]
    df_add["数量"] = df_pr["核准采购数量(采购单位)"]
    df_add["发布人"] = df_pr["需求人员"]
    df_add["发布日期"] = df_pr["创建时间"]
    df_add["需求日期"] = df_pr["要求交货日期"]

    dump_df_excel(df_add, "Step6_df_add_追加前", head=300)

    before = len(df_follow)
    df_follow = pd.concat([df_follow, df_add], ignore_index=True)
    df_follow.to_excel(followup_xlsx, index=False, engine="openpyxl")

    apply_date_number_format(followup_xlsx, DATE_COLS, fmt=DATE_FMT)
    log(f"[Step 6 完成] 追加 PR 行数：{len(df_add)}；明细表行数：{before} -> {len(df_follow)}")
    ask_continue("Step 6")


def step7_append_mo(mo_csv: Path, followup_xlsx: Path):
    step_intro(
        "Step 7",
        "写入 MO-ongoing.csv -> 本次明细表",
        adjustments=[
            "按料号前缀自动填【类型/负责人】：J*=内加工(刘芬)；X*=内加工返修(刘芬)",
            "✅【新增】追加前 df_add 落盘（中间状态可回溯）"
        ],
        rules=["写入明细表：项目名称/项目编码/研发物料号/图号/型号/名称/数量/发布日期"]
    )

    df_mo = pd.read_csv(mo_csv, encoding=ENCODING_CSV)
    df_mo.columns = [norm_str(c) for c in df_mo.columns]
    df_follow = pd.read_excel(followup_xlsx, engine="openpyxl")

    required = ["项目", "项目.编码", "料品料号", "规格", "料品品名", "生产数量", "业务日期"]
    miss = [c for c in required if c not in df_mo.columns]
    if miss:
        raise KeyError(f"MO-ongoing.csv 缺少列：{miss}\n实际列名：{list(df_mo.columns)}")

    def mo_type(mat):
        m = norm_str(mat)
        if m.startswith("J"):
            return "内加工"
        if m.startswith("X"):
            return "内加工返修"
        return ""

    df_add = pd.DataFrame(columns=FOLLOWUP_COLUMNS)
    df_add["类型"] = df_mo["料品料号"].map(mo_type)
    df_add.loc[df_add["类型"].isin(["内加工", "内加工返修"]), "采购/加工负责人"] = "刘芬"

    df_add["项目名称"] = df_mo["项目"]
    df_add["项目编码"] = df_mo["项目.编码"]
    df_add["研发物料号"] = df_mo["料品料号"]
    df_add["图号/型号"] = df_mo["规格"]
    df_add["名称"] = df_mo["料品品名"]
    df_add["数量"] = df_mo["生产数量"]
    df_add["发布日期"] = df_mo["业务日期"]

    dump_df_excel(df_add, "Step7_df_add_追加前", head=300)

    before = len(df_follow)
    df_follow = pd.concat([df_follow, df_add], ignore_index=True)
    df_follow.to_excel(followup_xlsx, index=False, engine="openpyxl")

    apply_date_number_format(followup_xlsx, DATE_COLS, fmt=DATE_FMT)
    log(f"[Step 7 完成] 追加 MO 行数：{len(df_add)}；明细表行数：{before} -> {len(df_follow)}")
    ask_continue("Step 7")


def step8_append_xingtai(x_csv: Path, followup_xlsx: Path, run_dir: Path = None, preview_rows: int = 50):
    """
    形态：写入明细表（库存领料）
    ✅ 关键：类型/负责人强制填“库存领料”，避免 NaN
    ✅ 新增：df_add 落盘 + 预览CSV + 控制台预览
    """
    step_intro(
        "Step 8",
        "写入 形态-ongoing.csv -> 本次明细表（库存领料）",
        adjustments=[
            "B列“类型”填：库存领料；C列“采购/加工负责人”填：库存领料",
            "✅【新增】追加前 df_add 落盘（中间状态可回溯）",
            f"✅【新增】打印将要追加的内容（前{preview_rows}行）并导出预览CSV"
        ],
        rules=[
            "类型=库存领料；采购/加工负责人=库存领料",
            "字段映射：项目名称/项目编码/料号/料品规格/料品名称/成本数量/日期"
        ]
    )

    df_x = pd.read_csv(x_csv, encoding=ENCODING_CSV)
    df_x.columns = [norm_str(c) for c in df_x.columns]
    df_follow = pd.read_excel(followup_xlsx, engine="openpyxl")

    required = ["项目名称", "项目编码", "料号", "料品规格", "料品名称", "成本数量", "日期"]
    miss = [c for c in required if c not in df_x.columns]
    if miss:
        raise KeyError(f"形态-ongoing.csv 缺少列：{miss}\n实际列名：{list(df_x.columns)}")

    if len(df_x) == 0:
        log("[Step 8][⚠️告警] 形态-ongoing.csv 为 0 行，本步不会追加任何库存领料。")
        dump_df_excel(df_x, "Step8_形态ongoing_为空")
        ask_continue("Step 8")
        return

    df_add = pd.DataFrame(index=df_x.index, columns=FOLLOWUP_COLUMNS)
    df_add.loc[:, "类型"] = "库存领料"
    df_add.loc[:, "采购/加工负责人"] = "库存领料"

    if df_add["类型"].isna().any() or df_add["采购/加工负责人"].isna().any():
        log("[Step 8][❌异常] 类型/负责人出现 NaN（不应发生），将落盘输入并强制重填。")
        dump_df_excel(df_x, "Step8_df_x_异常时输入", head=200)
        df_add["类型"] = "库存领料"
        df_add["采购/加工负责人"] = "库存领料"

    df_add["项目名称"] = df_x["项目名称"]
    df_add["项目编码"] = df_x["项目编码"]
    df_add["研发物料号"] = df_x["料号"]
    df_add["图号/型号"] = df_x["料品规格"]
    df_add["名称"] = df_x["料品名称"]
    df_add["数量"] = df_x["成本数量"]
    df_add["发布日期"] = df_x["日期"]

    dump_df_excel(df_add, "Step8_df_add_追加前", head=300)

    log("\n[Step 8 预览] 将要追加到明细表的“库存领料”记录（只展示关键列）：")
    preview_cols = ["类型", "采购/加工负责人", "项目编码", "项目名称", "研发物料号", "图号/型号", "名称", "数量", "发布日期"]
    show_df = df_add[preview_cols].copy()

    pd.set_option("display.max_rows", preview_rows)
    pd.set_option("display.max_columns", 30)
    pd.set_option("display.width", 200)

    log(show_df.head(preview_rows).to_string(index=False))
    dump_df_excel(show_df, "Step8_show_df_关键列_追加前", head=300)

    if run_dir is None:
        run_dir = followup_xlsx.parent
    preview_file = Path(run_dir) / "Step8_库存领料_预览.csv"
    show_df.to_csv(preview_file, index=False, encoding=ENCODING_CSV)
    log(f"[Step 8 预览] 已导出：{preview_file}")

    before = len(df_follow)
    df_follow = pd.concat([df_follow, df_add], ignore_index=True)
    df_follow.to_excel(followup_xlsx, index=False, engine="openpyxl")

    apply_date_number_format(followup_xlsx, DATE_COLS, fmt=DATE_FMT)

    log(f"[Step 8 完成] 形态-ongoing 行数：{len(df_x)}；追加到明细表行数：{len(df_add)}；明细表行数：{before} -> {len(df_follow)}")
    ask_continue("Step 8")


# =============================================================================
# Step 9：回填项目经理（非空不覆盖）
# =============================================================================
def write_if_empty(ws, rno: int, col_idx: int, new_value, *,
                   set_red: bool = False,
                   col_name: str = "",
                   key_desc: str = "",
                   source_desc: str = "",
                   log_write: bool = True,
                   log_skip: bool = True) -> bool:
    """仅当目标单元格为空才写入，否则跳过并打印计划写入值。"""
    cell = ws.cell(rno, col_idx)
    old_value = cell.value

    if not is_blank_value(old_value):
        if log_skip:
            log(f"[跳过写入] {key_desc} | 目标列『{col_name}』已有值：{repr(old_value)}，不覆盖；"
                f"原计划写入：{repr(new_value)}（来源：{source_desc}）")
        return False

    cell.value = new_value
    if set_red:
        cell.font = RED_FONT

    if log_write:
        log(f"[写入成功] {key_desc} | 写入列『{col_name}』：{repr(new_value)}（来源：{source_desc}）")
    return True


def step9_fill_pm_manager(raw_dir: Path, followup_xlsx: Path):
    step_intro(
        "Step 9",
        "根据项目编码回填『项目经理』（非空不覆盖）",
        adjustments=["目标单元格已有值则不覆盖，并打印原计划写入值"],
        rules=["匹配键：明细表[项目编码] == 项目总表[项目号]；写入列：项目经理"]
    )

    pm_file = raw_dir / "中电鹏程项目管理部-项目总表.xls"
    df_pm = pd.read_excel(pm_file, header=3, engine="xlrd")
    df_pm.columns = [norm_str(c) for c in df_pm.columns]

    if "项目号" not in df_pm.columns or "项目经理" not in df_pm.columns:
        raise KeyError(f"项目总表缺少 '项目号' 或 '项目经理' 列。实际列名：{list(df_pm.columns)}")

    df_pm["项目号_norm"] = df_pm["项目号"].map(norm_str)
    mgr_map = df_pm.set_index("项目号_norm")["项目经理"].to_dict()

    wb = load_workbook(followup_xlsx)
    ws = wb.worksheets[0]
    col = ws_header_map(ws)

    need = ["项目编码", "项目经理"]
    miss = [c for c in need if c not in col]
    if miss:
        wb.close()
        raise KeyError(f"本次明细表缺少列：{miss}\n实际列：{list(col.keys())}")

    last_row = ws_last_data_row(ws)

    matched = 0
    wrote = 0
    skipped = 0

    for r in range(2, last_row + 1):
        code = norm_str(ws.cell(r, col["项目编码"]).value)
        if not code:
            continue

        mgr = mgr_map.get(code, "")
        if is_blank_value(mgr):
            continue

        matched += 1
        key_desc = f"项目编码={code} (明细表行{r})"

        ok = write_if_empty(
            ws, r, col["项目经理"], mgr,
            set_red=False,
            col_name="项目经理",
            key_desc=key_desc,
            source_desc="项目总表[项目经理]",
            log_write=True,
            log_skip=True
        )
        wrote += 1 if ok else 0
        skipped += 0 if ok else 1

    wb.save(followup_xlsx)
    wb.close()

    apply_date_number_format(followup_xlsx, DATE_COLS, fmt=DATE_FMT)
    log(f"[Step 9 完成] 可匹配项目（有项目经理）行数：{matched}")
    log(f"[Step 9 完成] 实际写入『项目经理』：{wrote}")
    log(f"[Step 9 完成] 因目标已有值而跳过：{skipped}")
    ask_continue("Step 9")


# =============================================================================
# Step 10：合并到主表（修复版）+ 追加 + 类型去重删除 + 序号重排
# =============================================================================
def _row_key_for_type(ws, r, col, typ):
    """
    去重规则：
    - 标准件/外协：PR号 + PR行号 + 研发物料号
    - 内加工类：类型 + 项目编码 + 研发物料号 + 图号/型号 + 发布日期(归一化)
    - 库存领料/库房领料：项目编码 + 研发物料号 + 图号/型号 + 发布日期（兼容旧：不含项目编码）
    """
    typ_norm = norm_str(typ)

    pr = norm_str(ws.cell(r, col.get("PR号")).value) if col.get("PR号") else ""
    pr_line = norm_str(ws.cell(r, col.get("PR行号")).value) if col.get("PR行号") else ""
    code = norm_str(ws.cell(r, col.get("项目编码")).value) if col.get("项目编码") else ""
    mat = norm_str(ws.cell(r, col.get("研发物料号")).value) if col.get("研发物料号") else ""
    drawing = norm_str(ws.cell(r, col.get("图号/型号")).value) if col.get("图号/型号") else ""
    pub = norm_date_key(ws.cell(r, col.get("发布日期")).value) if col.get("发布日期") else ""

    if typ_norm in ("标准件", "外协"):
        return ("S", pr, pr_line, mat)

    if typ_norm in INTERNAL_MFG_TYPES:
        return ("M5", typ_norm, code, mat, drawing, pub)

    if typ_norm in ("库存领料", "库房领料"):
        return ("K4", code, mat, drawing, pub), ("K3", mat, drawing, pub)

    return ("?", typ_norm, pr, pr_line, code, mat, drawing, pub)


def step10_append_followup_to_master(
    followup_xlsx: Path,
    master_xlsx_original: Path,
    run_dir: Path,
    run_ts: str
) -> Path:
    step_intro(
        "Step 10",
        "追加本次明细表到主表（红字）+ 类型去重删除 + 仅给新增行分配序号",
        adjustments=[
            "主表强力修复（styles.xml + 删除 cols）得到修复版",
            "新增行整行红字",
            "✅【快照】追加后(去重前)/被去重删除行/去重后 全部落盘",
            "✅【序号策略】仅给新增行分配序号，已有行序号保持不变"
        ],
        rules=[
            "按列名对齐追加：本次明细表 -> 修复版主表最后空白行",
            "仅对本次新增的范围做去重删除（保留大表原有行）",
            "序号策略：找到主表最大序号，新增行从最大序号+1开始分配；已有行序号不变"
        ]
    )

    if not master_xlsx_original.exists():
        log(f"[Step 10] 原主表不存在，将创建新主表：{master_xlsx_original}")
        df_empty = pd.DataFrame(columns=FOLLOWUP_COLUMNS)
        df_empty.to_excel(master_xlsx_original, index=False, engine="openpyxl")

    repaired_master = run_dir / f"{master_xlsx_original.stem}_openpyxl修复版_{run_ts}.xlsx"
    log(f"[主表修复] 原主表：{master_xlsx_original}")
    log(f"[主表修复] 修复版：{repaired_master}")
    repair_xlsx_for_openpyxl_full(master_xlsx_original, repaired_master)

    wb_m = load_workbook(repaired_master)
    ws_m = wb_m.worksheets[0]
    col_m = ws_header_map(ws_m)

    wb_f = load_workbook(followup_xlsx)
    ws_f = wb_f.worksheets[0]
    col_f = ws_header_map(ws_f)

    last_before = ws_last_data_row(ws_m)
    start_append_row = last_before + 1

    appended = 0
    common_cols = [name for name in col_f.keys() if name in col_m]

    for r in range(2, ws_f.max_row + 1):
        row_vals = [ws_f.cell(r, c).value for c in range(1, ws_f.max_column + 1)]
        if not any(v is not None and str(v).strip() != "" for v in row_vals):
            continue

        dst_r = start_append_row + appended

        for name in common_cols:
            v = ws_f.cell(r, col_f[name]).value
            ws_m.cell(dst_r, col_m[name]).value = v

        for c in range(1, ws_m.max_column + 1):
            ws_m.cell(dst_r, c).font = RED_FONT

        appended += 1

    wb_f.close()
    log(f"[Step 10] 已追加新行：{appended} 行（整行红字）")

    if appended <= 0:
        wb_m.save(repaired_master)
        wb_m.close()
        log(f"[Step 10 完成] 没有新增行，修复版主表保存：{repaired_master}")
        ask_continue("Step 10")
        return repaired_master

    end_append_row = start_append_row + appended - 1

    # ✅ 仅给新增行分配序号：找到主表最大序号，新增行从最大序号+1开始
    # 序号在第一列（A列，列号1）
    seq_c = 1  # A列
    max_seq = 0
    # 查找已有行的最大序号
    for rr in range(2, last_before + 1):
        seq_val = ws_m.cell(rr, seq_c).value
        if seq_val is not None:
            try:
                seq_num = int(float(str(seq_val)))
                if seq_num > max_seq:
                    max_seq = seq_num
            except (ValueError, TypeError):
                pass
    
    # 给新增行分配序号（从最大序号+1开始）
    next_seq = max_seq + 1
    assigned_rows = []
    for rr in range(start_append_row, end_append_row + 1):
        # 先检查该行是否为空行
        row_vals = [ws_m.cell(rr, c).value for c in range(1, ws_m.max_column + 1)]
        if not any(v is not None and str(v).strip() != "" for v in row_vals):
            continue  # 跳过空行
        
        # 分配序号到第一列（A列）
        cell = ws_m.cell(rr, seq_c)
        cell.value = next_seq
        cell.font = RED_FONT
        assigned_rows.append((rr, next_seq))
        next_seq += 1
        
        # 强制刷新，确保序号被写入
        log(f"[Step 10] 已给 {len(assigned_rows)} 行新增行分配序号")
        
        # 立即验证序号是否成功写入（验证3次，确保稳定）
        for verify_round in range(3):
            verify_failed = []
            for rr, expected_seq in assigned_rows:
                actual_val = ws_m.cell(rr, seq_c).value
                if actual_val != expected_seq:
                    verify_failed.append((rr, expected_seq, actual_val))
            
            if verify_failed:
                log(f"[Step 10][验证轮次{verify_round+1}] 发现 {len(verify_failed)} 行序号丢失，重新分配")
                # 重新分配
                for rr, expected_seq, _ in verify_failed:
                    cell = ws_m.cell(rr, seq_c)
                    cell.value = expected_seq
                    cell.font = RED_FONT
            else:
                break  # 验证通过，退出循环
        
        if assigned_rows:
            log(f"[Step 10] 序号分配完成：从 {max_seq + 1} 到 {next_seq - 1}（共 {len(assigned_rows)} 行）")
            log(f"[Step 10] 序号分配详情：行 {assigned_rows[0][0]} 到 {assigned_rows[-1][0]}，序号 {assigned_rows[0][1]} 到 {assigned_rows[-1][1]}")
        log(f"[Step 10] 已有行序号保持不变（最大序号：{max_seq}）")

    dump_ws_excel(ws_m, "Step10_主表_追加后_去重前", head=400)
    dump_ws_excel(ws_m, "Step10_主表_新增范围_去重前", row_start=start_append_row, row_end=end_append_row, head=400)

    hist_std = set()
    hist_mfg = set()
    hist_k4 = set()
    hist_k3 = set()

    for rr in range(2, last_before + 1):
        typ = norm_str(ws_m.cell(rr, col_m.get("类型")).value)
        if typ in ("标准件", "外协"):
            hist_std.add(_row_key_for_type(ws_m, rr, col_m, typ))
        elif typ in INTERNAL_MFG_TYPES:
            hist_mfg.add(_row_key_for_type(ws_m, rr, col_m, typ))
        elif typ in ("库存领料", "库房领料"):
            k4, k3 = _row_key_for_type(ws_m, rr, col_m, typ)
            hist_k4.add(k4)
            hist_k3.add(k3)

    deleted = 0
    deleted_rows_info = []

    header_names = [norm_str(ws_m.cell(1, c).value) or f"COL{c}" for c in range(1, ws_m.max_column + 1)]

    for rr in range(end_append_row, start_append_row - 1, -1):
        typ = norm_str(ws_m.cell(rr, col_m.get("类型")).value)

        def capture_row(reason: str, extra: str = ""):
            row_dict = {}
            for c in range(1, ws_m.max_column + 1):
                row_dict[header_names[c - 1]] = ws_m.cell(rr, c).value
            row_dict["_主表行"] = rr
            row_dict["_删除原因"] = reason
            row_dict["_key信息"] = extra
            deleted_rows_info.append(row_dict)

        if typ in ("标准件", "外协"):
            k = _row_key_for_type(ws_m, rr, col_m, typ)
            if k in hist_std:
                capture_row("新增范围去重：标准件/外协 与历史重复", extra=str(k))
                log(f"[Step10-去重] 删除重复新增行(标准件/外协)：主表行={rr} | key={k}")
                ws_m.delete_rows(rr, 1)
                deleted += 1
            else:
                hist_std.add(k)

        elif typ in INTERNAL_MFG_TYPES:
            k = _row_key_for_type(ws_m, rr, col_m, typ)
            if k in hist_mfg:
                capture_row("新增范围去重：内加工类 与历史重复", extra=str(k))
                log(f"[Step10-去重] 删除重复新增行(内加工类)：主表行={rr} | key={k}")
                ws_m.delete_rows(rr, 1)
                deleted += 1
            else:
                hist_mfg.add(k)

        elif typ in ("库存领料", "库房领料"):
            k4, k3 = _row_key_for_type(ws_m, rr, col_m, typ)
            if (k4 in hist_k4) or (k3 in hist_k3):
                capture_row("新增范围去重：库存领料 与历史重复", extra=f"key4={k4} | key3={k3}")
                log(f"[Step10-去重] 删除重复新增行(库存领料)：主表行={rr} | key4={k4} | key3={k3}")
                ws_m.delete_rows(rr, 1)
                deleted += 1
            else:
                hist_k4.add(k4)
                hist_k3.add(k3)

        else:
            pass

    log(f"[Step 10] 去重删除新追加行：{deleted} 行（仅删除新增范围，保留大表原有行）")

    if deleted_rows_info:
        dump_df_excel(pd.DataFrame(deleted_rows_info), "Step10_被去重删除_新增范围行明细")

    dump_ws_excel(ws_m, "Step10_主表_去重后", head=400)

    # ✅ 去重删除后，立即重新确认剩余新增行的序号（确保所有剩余新增行都有序号）
    # 序号在第一列（A列，列号1）
    seq_c = 1  # A列
    last_row_after_dedup = ws_last_data_row(ws_m)
    
    log(f"[Step 10] 去重删除后，开始重新确认剩余新增行的序号...")
    log(f"[Step 10] 新增行起始行号：{start_append_row}，去重删除后最后数据行：{last_row_after_dedup}")
    
    # 第一步：查找已有行的最大序号（去重删除后，在新增行之前的行）
    max_seq = 0
    for rr in range(2, start_append_row):
        seq_val = ws_m.cell(rr, seq_c).value
        if seq_val is not None:
            try:
                seq_num = int(float(str(seq_val)))
                if seq_num > max_seq:
                    max_seq = seq_num
            except (ValueError, TypeError):
                pass
    
    log(f"[Step 10] 已有行最大序号：{max_seq}")
    
    # 第二步：扫描所有剩余新增行（从 start_append_row 开始，直到遇到空行或超出范围）
    remaining_new_rows = []
    for rr in range(start_append_row, last_row_after_dedup + 1):
        row_vals = [ws_m.cell(rr, c).value for c in range(1, ws_m.max_column + 1)]
        if not any(v is not None and str(v).strip() != "" for v in row_vals):
            # 如果遇到空行，可能新增行段结束了，但为了安全，继续检查后面几行
            # 如果连续3行都是空行，则认为新增行段结束
            empty_count = 0
            for check_rr in range(rr, min(rr + 3, last_row_after_dedup + 1)):
                check_vals = [ws_m.cell(check_rr, c).value for c in range(1, ws_m.max_column + 1)]
                if not any(v is not None and str(v).strip() != "" for v in check_vals):
                    empty_count += 1
            if empty_count >= 3:
                break  # 连续3行空行，新增行段结束
            continue  # 跳过当前空行，继续检查
    
        remaining_new_rows.append(rr)
        # 检查该行的序号，更新最大序号
        seq_val = ws_m.cell(rr, seq_c).value
        if seq_val is not None:
            try:
                seq_num = int(float(str(seq_val)))
                if seq_num > max_seq:
                    max_seq = seq_num
            except (ValueError, TypeError):
                pass
    
    log(f"[Step 10] 找到 {len(remaining_new_rows)} 行剩余新增行：行号 {remaining_new_rows[:5] if len(remaining_new_rows) > 5 else remaining_new_rows}...")
    
    # 第三步：给缺失序号的新增行分配序号
    next_seq = max_seq + 1
    assigned_count = 0
    missing_rows = []
    for rr in remaining_new_rows:
        seq_val = ws_m.cell(rr, seq_c).value
        if seq_val is None or is_blank_value(seq_val):
            missing_rows.append(rr)
            cell = ws_m.cell(rr, seq_c)
            cell.value = next_seq
            cell.font = RED_FONT
            next_seq += 1
            assigned_count += 1
    
    if assigned_count > 0:
        log(f"[Step 10] 去重删除后，发现 {assigned_count} 行缺失序号的新增行：{missing_rows}")
        log(f"[Step 10] 已给这些行分配序号：从 {max_seq + 1} 到 {next_seq - 1}")
    else:
        log(f"[Step 10] 去重删除后，所有剩余新增行均已有序号")
    
    # 再次验证所有剩余新增行都有序号
    still_missing = []
    for rr in remaining_new_rows:
        seq_val = ws_m.cell(rr, seq_c).value
        if seq_val is None or is_blank_value(seq_val):
            still_missing.append(rr)
    
    if still_missing:
        log(f"[Step 10][严重错误] 验证失败：仍有 {len(still_missing)} 行缺失序号：{still_missing}")
        # 最后一次尝试分配
        next_seq_final = max_seq + 1
        for rr in still_missing:
            # 先找出该行之前所有行的最大序号
            max_before = 0
            for check_rr in range(2, rr):
                check_seq = ws_m.cell(check_rr, seq_c).value
                if check_seq is not None:
                    try:
                        check_num = int(float(str(check_seq)))
                        if check_num > max_before:
                            max_before = check_num
                    except (ValueError, TypeError):
                        pass
            cell = ws_m.cell(rr, seq_c)
            cell.value = max_before + 1
            cell.font = RED_FONT
            log(f"[Step 10][紧急修复] 行 {rr} 分配序号：{max_before + 1}")
    else:
        log(f"[Step 10] 验证通过：所有剩余新增行均已有序号")
    
    log(f"[Step 10] 剩余新增行：{len(remaining_new_rows)} 行（从行号 {start_append_row} 开始），均已确认有序号")

    # ✅ 序号策略：不重排已有行序号，仅新增行已分配序号（去重删除后剩余的新增行保持原序号）
    # 注意：删除是从后往前删除的，所以剩余新增行的序号不会错乱
    log(f"[Step 10] 序号策略：已有行序号保持不变，新增行已分配序号（去重删除后剩余行保持原序号）")

    # ✅ 保存前最终检查：确保所有新增行都有序号
    # 序号在第一列（A列，列号1）
    seq_c = 1  # A列
    last_row_final = ws_last_data_row(ws_m)
    
    # 先找出所有行的最大序号
    max_seq_final = 0
    for check_rr in range(2, last_row_final + 1):
        check_seq = ws_m.cell(check_rr, seq_c).value
        if check_seq is not None:
            try:
                check_num = int(float(str(check_seq)))
                if check_num > max_seq_final:
                    max_seq_final = check_num
            except (ValueError, TypeError):
                pass
    
    # 检查新增行，给缺失序号的行分配序号
    missing_seq_count = 0
    next_seq_final = max_seq_final + 1
    for rr in range(start_append_row, last_row_final + 1):
        row_vals = [ws_m.cell(rr, c).value for c in range(1, ws_m.max_column + 1)]
        if not any(v is not None and str(v).strip() != "" for v in row_vals):
            continue  # 跳过空行
        seq_val = ws_m.cell(rr, seq_c).value
        if seq_val is None or is_blank_value(seq_val):
            missing_seq_count += 1
            # 紧急分配序号
            cell = ws_m.cell(rr, seq_c)
            cell.value = next_seq_final
            cell.font = RED_FONT
            log(f"[Step 10][紧急修复] 行 {rr} 缺失序号，已分配序号：{next_seq_final}")
            next_seq_final += 1
    if missing_seq_count > 0:
        log(f"[Step 10][警告] 保存前发现 {missing_seq_count} 行新增行缺失序号，已紧急分配序号")
    else:
        log(f"[Step 10] 保存前最终检查：所有新增行均已有序号")

    wb_m.save(repaired_master)
    wb_m.close()

    apply_date_number_format(repaired_master, DATE_COLS, fmt=DATE_FMT)
    log(f"[Step 10] 已重新设置日期列显示格式：{DATE_FMT}")

    log(f"[Step 10 完成] 修复版主表已更新并保存：{repaired_master}")
    ask_continue("Step 10")
    return repaired_master


# =============================================================================
# Step 11：采购回填（非空不覆盖）
# =============================================================================
def step11_fill_caigou_to_master(caigou_csv: Path, master_xlsx: Path):
    step_intro(
        "Step 11",
        "采购-ongoing.csv 回填到主表（红字 + 非空不覆盖）",
        adjustments=[
            "目标已有值不覆盖，并打印提示",
            "✅【快照】回填前/回填后 主表快照落盘"
        ],
        rules=[
            "匹配键：PR单号+PR行号+料号 == 主表(PR号+PR行号+研发物料号)",
            "创建人 -> 采购/加工负责人（红字）",
            "首次承诺日期 -> 预计交期（红字）",
            "PO单号 -> PO号（红字），PO行号 -> PO行号（红字）"
        ]
    )

    if not caigou_csv.exists():
        raise FileNotFoundError(f"找不到文件：{caigou_csv}")

    df_cg = pd.read_csv(caigou_csv, encoding=ENCODING_CSV)
    df_cg.columns = [norm_str(c) for c in df_cg.columns]

    must = ["PR单号", "PR行号", "料号", "创建人", "首次承诺日期", "PO单号", "PO行号"]
    miss = [c for c in must if c not in df_cg.columns]
    if miss:
        raise KeyError(f"采购-ongoing.csv 缺少列：{miss}\n实际列名：{list(df_cg.columns)}")

    for k in ["PR单号", "PR行号", "料号"]:
        df_cg[k] = df_cg[k].map(norm_str)

    wb = load_workbook(master_xlsx)
    ws = wb.worksheets[0]
    col = ws_header_map(ws)

    need_cols = ["PR号", "PR行号", "研发物料号", "采购/加工负责人", "预计交期", "PO号", "PO行号"]
    miss2 = [c for c in need_cols if c not in col]
    if miss2:
        wb.close()
        raise KeyError(f"主表缺少列：{miss2}\n主表实际列：{list(col.keys())}")

    dump_ws_excel(ws, "Step11_主表_回填前", head=400)

    idx = {}
    last_row = ws_last_data_row(ws)
    for r in range(2, last_row + 1):
        key = (
            norm_str(ws.cell(r, col["PR号"]).value),
            norm_str(ws.cell(r, col["PR行号"]).value),
            norm_str(ws.cell(r, col["研发物料号"]).value),
        )
        if any(key):
            idx[key] = r

    matched = 0
    wrote_cells = 0
    skipped_cells = 0

    for _, row in df_cg.iterrows():
        key = (row["PR单号"], row["PR行号"], row["料号"])
        rno = idx.get(key)
        if not rno:
            continue

        matched += 1
        key_desc = f"PR={key[0]} 行={key[1]} 料号={key[2]} (主表行{rno})"

        v = row.get("创建人", "")
        if not is_blank_value(v):
            ok = write_if_empty(ws, rno, col["采购/加工负责人"], v,
                                set_red=True, col_name="采购/加工负责人",
                                key_desc=key_desc, source_desc="采购-ongoing.csv[创建人]")
            wrote_cells += 1 if ok else 0
            skipped_cells += 0 if ok else 1

        v = row.get("首次承诺日期", "")
        if not is_blank_value(v):
            ok = write_if_empty(ws, rno, col["预计交期"], v,
                                set_red=True, col_name="预计交期",
                                key_desc=key_desc, source_desc="采购-ongoing.csv[首次承诺日期]")
            wrote_cells += 1 if ok else 0
            skipped_cells += 0 if ok else 1

        v = row.get("PO单号", "")
        if not is_blank_value(v):
            ok = write_if_empty(ws, rno, col["PO号"], v,
                                set_red=True, col_name="PO号",
                                key_desc=key_desc, source_desc="采购-ongoing.csv[PO单号]")
            wrote_cells += 1 if ok else 0
            skipped_cells += 0 if ok else 1

        v = row.get("PO行号", "")
        if not is_blank_value(v):
            ok = write_if_empty(ws, rno, col["PO行号"], v,
                                set_red=True, col_name="PO行号",
                                key_desc=key_desc, source_desc="采购-ongoing.csv[PO行号]")
            wrote_cells += 1 if ok else 0
            skipped_cells += 0 if ok else 1

    dump_ws_excel(ws, "Step11_主表_回填后_保存前", head=400)

    wb.save(master_xlsx)
    wb.close()

    apply_date_number_format(master_xlsx, DATE_COLS, fmt=DATE_FMT)
    log(f"[Step 11] 已重新设置日期列显示格式：{DATE_FMT}")

    log(f"[Step 11 完成] 匹配到的记录数：{matched} 行")
    log(f"[Step 11 完成] 实际写入并设红字的单元格数：{wrote_cells}")
    log(f"[Step 11 完成] 因目标已有值而跳过的单元格数：{skipped_cells}")
    ask_continue("Step 11")


# =============================================================================
# Step 12：入库回填（非空不覆盖） + 最终按规则排重
# =============================================================================
def step12_fill_ruku_to_master(ruku_csv: Path, master_xlsx: Path):
    step_intro(
        "Step 12",
        "入库-ongoing.csv 回填到主表（红字 + 非空不覆盖） + 最终按规则排重",
        adjustments=[
            "目标已有值不覆盖，并打印提示",
            "✅【快照】回填前/回填后/按规则排重前/被删除行/按规则排重后 全部落盘",
            "排重后：日期格式统一，序号保持不变（不重排）",
            "✅【排重升级】按三规则、按类型分组查重：只保留每组第一行",
            "✅【序号策略】删除重复行后，其他行序号保持不变"
        ],
        rules=[ 
            "匹配键：PO单号+PO行号+料号 == 主表(PO号+PO行号+研发物料号)",
            "最终入库确认日期 -> 实际到货日期（红字）",
            "备注 -> 备注（红字）",
            "最终排重：按三规则、按类型分组查重：只保留每组第一行",
            "排重规则一：类型=标准件/外协：PR号+PR行号+研发物料号",
            "排重规则二：类型=内加工：项目编码+研发物料号+图号/型号+发布日期",
            "排重规则三：类型=库存领料：项目编码+研发物料号+图号/型号+发布日期",
            "序号策略：删除重复行后，其他行序号保持不变（不进行全局重排）"
        ]
    )

    if not ruku_csv.exists():
        raise FileNotFoundError(f"找不到文件：{ruku_csv}")

    # 读取入库数据
    df_rk = pd.read_csv(ruku_csv, encoding=ENCODING_CSV)
    df_rk.columns = [norm_str(c) for c in df_rk.columns]

    # 确保必要列存在
    must = ["PO单号", "PO行号", "料号", "最终入库确认日期", "备注"]
    miss = [c for c in must if c not in df_rk.columns]
    if miss:
        raise KeyError(f"入库-ongoing.csv 缺少列：{miss}\n实际列名：{list(df_rk.columns)}")

    # 对必要的列进行归一化处理
    for k in ["PO单号", "PO行号", "料号"]:
        df_rk[k] = df_rk[k].map(norm_str)

    # 打开主表进行回填操作
    wb = load_workbook(master_xlsx)
    ws = wb.worksheets[0]
    col = ws_header_map(ws)

    # 确保主表有正确的列
    need_cols = ["PO号", "PO行号", "研发物料号", "实际到货日期", "备注"]
    miss2 = [c for c in need_cols if c not in col]
    if miss2:
        wb.close()
        raise KeyError(f"主表缺少列：{miss2}\n主表实际列：{list(col.keys())}")

    # 快照：回填前
    dump_ws_excel(ws, "Step12_主表_回填前", head=400)

    # 为每个主表的行建立索引（PO号, PO行号, 研发物料号）
    idx = {}
    last_row = ws_last_data_row(ws)
    for r in range(2, last_row + 1):
        key = (
            norm_str(ws.cell(r, col["PO号"]).value),
            norm_str(ws.cell(r, col["PO行号"]).value),
            norm_str(ws.cell(r, col["研发物料号"]).value),
        )
        if any(key):
            idx[key] = r

    matched = 0
    wrote_cells = 0
    skipped_cells = 0

    # 回填操作
    for _, row in df_rk.iterrows():
        key = (row["PO单号"], row["PO行号"], row["料号"])
        rno = idx.get(key)
        if not rno:
            continue

        matched += 1
        key_desc = f"PO={key[0]} 行={key[1]} 料号={key[2]} (主表行{rno})"

        # 回填最终入库确认日期 -> 实际到货日期
        v = row.get("最终入库确认日期", "")
        if not is_blank_value(v):
            ok = write_if_empty(
                ws, rno, col["实际到货日期"], v,
                set_red=True, col_name="实际到货日期",
                key_desc=key_desc, source_desc="入库-ongoing.csv[最终入库确认日期]"
            )
            wrote_cells += 1 if ok else 0
            skipped_cells += 0 if ok else 1

        # 回填备注
        v = row.get("备注", "")
        if not is_blank_value(v):
            ok = write_if_empty(
                ws, rno, col["备注"], v,
                set_red=True, col_name="备注",
                key_desc=key_desc, source_desc="入库-ongoing.csv[备注]"
            )
            wrote_cells += 1 if ok else 0
            skipped_cells += 0 if ok else 1

    # 快照：回填后
    dump_ws_excel(ws, "Step12_主表_回填后_排重前", head=400)

    # 按三种规则进行去重操作，保留每个组的第一行
    deleted_rows = dedup_step12_by_rules_with_snapshots(ws, col, step_name="Step 12")

    # ✅ 序号策略：不重排序号，删除重复行后其他行序号保持不变
    # 注意：删除是从后往前删除的，所以剩余行的序号不会错乱
    log(f"[Step 12] 序号策略：删除重复行后，其他行序号保持不变（不进行全局重排）")

    # 保存并关闭工作簿
    wb.save(master_xlsx)
    wb.close()

    # 应用日期格式
    apply_date_number_format(master_xlsx, DATE_COLS, fmt=DATE_FMT)
    log(f"[Step 12] 已重新设置日期列显示格式：{DATE_FMT}")

    # 记录日志
    log(f"[Step 12 完成] 匹配到的记录数：{matched} 行")
    log(f"[Step 12 完成] 实际写入并设红字的单元格数：{wrote_cells}")
    log(f"[Step 12 完成] 因目标已有值而跳过的单元格数：{skipped_cells}")
    log(f"[Step 12 完成] 按规则排重删除重复行：{deleted_rows} 行")
    ask_continue("Step 12")



# =============================================================================
# main
# =============================================================================
def main():
    base_dir = get_base_dir()
    raw_dir = base_dir / RAW_DIRNAME
    out_root = base_dir / OUT_ROOTNAME

    if not raw_dir.exists():
        raise FileNotFoundError(f"找不到原始文件目录：{raw_dir}\n请创建目录并把原始Excel放入：{RAW_DIRNAME}\\")

    ensure_dir(out_root)

    run_ts = now_ts()
    run_dir = out_root / f"加工文件_{run_ts}"
    ensure_dir(run_dir)

    log_path = setup_log_to_file(run_dir, run_ts)
    set_debug_excel_dir(run_dir)

    # 主表位置：优先脚本目录，其次原始文件目录
    master_xlsx_original = base_dir / MASTER_FILENAME
    if not master_xlsx_original.exists():
        alt = raw_dir / MASTER_FILENAME
        if alt.exists():
            master_xlsx_original = alt

    log("=" * 70)
    log("WandaERP 自动处理开始")
    log(f"工作目录：{base_dir}")
    log(f"原始文件目录：{raw_dir}")
    log(f"本次输出目录：{run_dir}")
    log(f"原主表路径（不会被修改）：{master_xlsx_original}")
    log(f"日期显示格式（统一）：{DATE_FMT}")
    if DUMP_INTERMEDIATE_EXCEL:
        log(f"调试快照目录：{run_dir / '_debug_excels'}")
    log("=" * 70)

    # Step1~4
    pm_csv = step1_generate_pm_ongoing(raw_dir, run_dir)
    pr_csv = step2_generate_pr_ongoing(raw_dir, run_dir, pm_csv)
    mo_csv = step3_generate_mo_ongoing(raw_dir, run_dir, pm_csv)
    x_csv = step4_generate_xingtai_ongoing(raw_dir, run_dir, pm_csv)

    # Step4-1/4-2
    caigou_csv = step4_1_generate_caigou_ongoing(raw_dir, run_dir, pm_csv)
    ruku_csv = step4_2_generate_ruku_ongoing(raw_dir, run_dir, pm_csv)

    # Step5~9
    followup_xlsx = step5_create_followup(run_dir, run_ts)
    step6_append_pr(pr_csv, followup_xlsx)
    step7_append_mo(mo_csv, followup_xlsx)
    step8_append_xingtai(x_csv, followup_xlsx, run_dir=run_dir, preview_rows=50)
    step9_fill_pm_manager(raw_dir, followup_xlsx)

    log("\n" + "=" * 70)
    log("已完成 Step 1 ~ Step 9（本次明细表生成完毕）")
    log(f"本次明细表：{followup_xlsx}")
    log(f"采购-ongoing：{caigou_csv}")
    log(f"入库-ongoing：{ruku_csv}")
    log(f"形态-ongoing：{x_csv}")
    log("=" * 70)
    ask_continue("Step 1~9 汇总")

    # Step10：合并到主表（含类型去重删除）
    repaired_master = step10_append_followup_to_master(
        followup_xlsx=followup_xlsx,
        master_xlsx_original=master_xlsx_original,
        run_dir=run_dir,
        run_ts=run_ts
    )

    # Step11：采购回填
    step11_fill_caigou_to_master(caigou_csv, repaired_master)

    # Step12：入库回填 + 按规则排重
    step12_fill_ruku_to_master(ruku_csv, repaired_master)

    log("\n" + "=" * 70)
    log("全部执行完成（Step1~Step12）！")
    log(f"本次输出目录：{run_dir}")
    log(f"本次明细表：{followup_xlsx}")
    log(f"修复版主表（已更新）：{repaired_master}")
    log("说明：原主表未被修改；如确认无误，可手动用修复版替换原主表。")
    if DUMP_INTERMEDIATE_EXCEL:
        log(f"调试快照目录：{run_dir / '_debug_excels'}（强烈建议你出问题时优先翻这里）")
    log("=" * 70)

    log(f"日志文件：{log_path}")

    if DEBUG:
        input("\n按回车键退出程序...")


if __name__ == "__main__":
    main()
