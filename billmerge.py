# -*- coding: utf-8 -*-
"""账单合并工具（离线版）

把同一目录（含子目录）下的微信、支付宝、银行账单合并成统一表格，并按月拆分。
全程在本机运行，不联网、不上传，原始文件只读不改写。

支持格式
  微信支付    导出 xlsx（"微信支付账单明细"）
  支付宝      导出 csv（GBK，含"支付宝"与"交易时间"）
  建设银行    数字人民币钱包 xls / pdf
  建设银行    活期账户 xls / pdf
  建设银行    信用卡交易明细 pdf
  中国银行    借记卡交易流水 pdf（加密/未加密）
  招商银行    交易流水 pdf

用法
  python billmerge.py --src "D:\\账单"
  python billmerge.py --src ... --out ...            # 指定输出目录
  python billmerge.py --src ... --password 123456    # 追加 PDF 密码候选

作者  Elio_317、大肥鱼flash
主页  https://github.com/Elio_317
"""

from __future__ import annotations

import argparse
import csv
import glob
import os
import re
import sys
import time
import traceback
from datetime import datetime
from typing import Callable, Iterable, Optional

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

try:
    import xlrd
except ImportError:  # pragma: no cover
    xlrd = None
try:
    import fitz  # PyMuPDF
except ImportError:  # pragma: no cover
    fitz = None

# ----------------------------------------------------------------------------
# 元信息
# ----------------------------------------------------------------------------
__author__ = "Elio_317、大肥鱼flash"
__github__ = "https://github.com/Elio_317"
VERSION = "1.0.0"

WX_HEADER = ("交易时间", "交易类型", "交易对方", "商品", "收/支", "金额(元)",
             "支付方式", "当前状态", "交易单号", "商户单号", "备注")
BIG_HEADER = ["交易时间", "交易类型", "交易对方", "对方账号", "商品", "收/支",
              "金额(元)", "支付方式", "当前状态", "交易单号", "商户单号", "备注", "来源"]

TIME_FMT = "yyyy-mm-dd hh:mm:ss"
MAX_COL_W = 60

FILL_WX = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
FILL_ZFB = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
FILL_BANK = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

OUT_WX = "微信支付账单流水文件(全部时间合并).xlsx"
OUT_ZFB = "支付宝交易明细(全部时间合并).csv"
OUT_BIG = "微信支付宝合并账单(全部时间).xlsx"
OUT_ALL = "微信支付宝银行合并账单(全部时间).xlsx"
OUT_MONTH_DIR = "按月账单"
OUT_REPORT = "合并报告.txt"

# PDF 密码：优先文件名里的“密码XXXXXX”，其次账单目录下的 密码.txt（每行一个），
# 最后是界面/命令行传入的密码。仓库里不保存任何真实密码。
BOC_PASSWORDS: list[str] = []
EXTRA_PASSWORDS: list[str] = []
PASSWORD_FILES = ("密码.txt", "passwords.txt")

_BOC_COLS = [("date", 77), ("time", 141), ("curr", 203), ("amount", 264), ("balance", 322),
             ("name", 379), ("channel", 436), ("branch", 504), ("memo", 576),
             ("cpname", 639), ("cpacct", 714), ("cpbank", 9999)]
_CMB_COLS = [("date", 68), ("curr", 128), ("amount", 196), ("balance", 272), ("desc", 363), ("cp", 9999)]
_ECNY_COLS = [("summary", 110), ("date", 150), ("time", 230), ("amt", 270), ("bal", 330),
              ("cat", 340), ("cp", 450), ("memo", 9999)]
_HQMX_COLS = [("summary", 100), ("date", 130), ("amt", 190), ("bal", 280), ("memo", 400), ("cp", 9999)]

_DATER = re.compile(r"\d{4}-\d{2}-\d{2}")
_XYK_HEAD = {"序号", "交易日", "银行记账日", "卡号后四位", "交易描述", "交易币/金额", "结算币/金额",
             "No.", "T-Date", "P-Date", "Card Number", "Description", "Trans.Curr/Amt", "Sett.Curr/Amt"}


# ----------------------------------------------------------------------------
# 运行上下文 / 结果
# ----------------------------------------------------------------------------
class Ctx:
    """收集日志、警告与错误，GUI 和 CLI 共用。"""

    def __init__(self, log: Optional[Callable[[str, str], None]] = None):
        self._log = log or (lambda msg, level="info": print(msg))
        self.warnings: list[str] = []
        self.errors: list[str] = []
        self.unrecognized: list[str] = []
        self.checks: list[str] = []

    def info(self, msg: str) -> None:
        self._log(msg, "info")

    def ok(self, msg: str) -> None:
        self._log(msg, "ok")

    def check(self, msg: str) -> None:
        """通过的对账结果：既上日志，也写进报告。"""
        self.checks.append(msg.strip())
        self._log(msg, "ok")

    def head(self, msg: str) -> None:
        self._log(msg, "head")

    def warn(self, msg: str) -> None:
        self.warnings.append(msg)
        self._log("警告：" + msg, "warn")

    def err(self, msg: str) -> None:
        self.errors.append(msg)
        self._log("错误：" + msg, "err")


class RunResult:
    def __init__(self) -> None:
        self.counts: dict[str, int] = {}
        self.dups: dict[str, int] = {}
        self.months: dict[str, int] = {}
        self.outputs: list[str] = []
        self.warnings: list[str] = []
        self.errors: list[str] = []
        self.unrecognized: list[str] = []
        self.checks: list[str] = []
        self.bank_accounts: list[dict] = []
        self.elapsed = 0.0
        self.out_dir = ""
        self.report_path = ""


# ----------------------------------------------------------------------------
# 基础工具
# ----------------------------------------------------------------------------
def to_dt(x) -> Optional[datetime]:
    if isinstance(x, datetime):
        return x
    if isinstance(x, str):
        for fmt in ("%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y/%m/%d %H:%M"):
            try:
                return datetime.strptime(x.strip(), fmt)
            except ValueError:
                pass
    return None


def to_f(x) -> float:
    try:
        return float(x)
    except (TypeError, ValueError):
        return 0.0


def dedup_key(order_no, row_dt, other, amount, direction) -> str:
    key = str(order_no).strip() if order_no is not None else ""
    if key and key != "/":
        return key
    return f"C|{row_dt}|{str(other).strip()}|{amount:.2f}|{str(direction).strip()}"


def disp_width(v) -> int:
    """单元格显示宽度：中文全角按 2，半角按 1；datetime 按 19 字符。"""
    if v is None:
        return 0
    if isinstance(v, datetime):
        return 19
    return sum(2 if ord(ch) > 127 else 1 for ch in str(v))


def _fill_for(src) -> Optional[PatternFill]:
    if src == "微信":
        return FILL_WX
    if src == "支付宝":
        return FILL_ZFB
    if src:
        return FILL_BANK
    return None


# ----------------------------------------------------------------------------
# 写表 + 样式（宽度用数据直接算，避免逐格扫描）
# ----------------------------------------------------------------------------
def _write_table(path: str, header: Iterable, rows: list, title: str,
                 preamble: Optional[list] = None) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = title

    start = 1
    if preamble:
        for r in preamble:
            ws.append([c if c is not None else "" for c in r])
        start = len(preamble) + 1

    ws.append(list(header))
    for c in range(1, len(header) + 1):
        ws.cell(row=start, column=c).font = Font(bold=True)
    for r in rows:
        ws.append(list(r))

    data_start = start + 1

    widths: dict[int, int] = {}
    for j, h in enumerate(header, 1):
        widths[j] = max(widths.get(j, 0), disp_width(h))
    for r in rows:
        for j, v in enumerate(r, 1):
            w = disp_width(v)
            if w > widths.get(j, 0):
                widths[j] = w
    for j, w in widths.items():
        ws.column_dimensions[get_column_letter(j)].width = min(w + 2, MAX_COL_W)

    for j, w in widths.items():
        if w + 2 > MAX_COL_W:
            for i in range(data_start, data_start + len(rows)):
                ws.cell(row=i, column=j).alignment = Alignment(wrap_text=True, vertical="top")

    for i in range(data_start, data_start + len(rows)):
        ws.cell(row=i, column=1).number_format = TIME_FMT

    for i, r in enumerate(rows, start=data_start):
        fill = _fill_for(r[12] if len(r) > 12 else "")
        if fill:
            for j in range(1, len(header) + 1):
                ws.cell(row=i, column=j).fill = fill

    wb.save(path)


# ----------------------------------------------------------------------------
# 文件识别（按内容，不看文件名）
# ----------------------------------------------------------------------------
def _read_csv_text(path: str) -> str:
    raw = open(path, "rb").read()
    for enc in ("gb18030", "utf-8-sig"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def _xlsx_head_text(path: str, n: int = 40) -> str:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    parts: list[str] = []
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i >= n:
            break
        for c in row:
            if c is not None:
                parts.append(str(c))
    wb.close()
    return " | ".join(parts)


def _xls_head_text(path: str, n: int = 8) -> str:
    wb = xlrd.open_workbook(path)
    sh = wb.sheet_by_index(0)
    parts: list[str] = []
    for r in range(min(n, sh.nrows)):
        for c in range(sh.ncols):
            v = sh.cell_value(r, c)
            if v not in (None, ""):
                parts.append(str(v))
    return " | ".join(parts)


def _load_password_file(src: str) -> list[str]:
    """读取账单目录下可选的 密码.txt / passwords.txt（每行一个，支持 # 注释）。"""
    out: list[str] = []
    for name in PASSWORD_FILES:
        p = os.path.join(src, name)
        if not os.path.isfile(p):
            continue
        try:
            with open(p, "r", encoding="utf-8-sig") as fp:
                for line in fp:
                    t = line.strip()
                    if t and not t.startswith("#") and t not in out:
                        out.append(t)
        except OSError:
            pass
    return out


def _auth_pdf(doc, path: str) -> bool:
    """加密 PDF 依次尝试：文件名里的密码 -> 密码文件/内置候选 -> 用户追加。"""
    if not doc.needs_pass:
        return True
    cands: list[str] = []
    m = re.search(r"密码\s*(\d+)", os.path.basename(path))
    if m:
        cands.append(m.group(1))
    for pw in BOC_PASSWORDS + EXTRA_PASSWORDS:
        if pw not in cands:
            cands.append(pw)
    for pw in cands:
        try:
            if doc.authenticate(pw):
                return True
        except Exception:
            pass
    return False


def _pdf_head_text(path: str, pages: int = 2) -> str:
    doc = fitz.open(path)
    try:
        if not _auth_pdf(doc, path):
            raise RuntimeError("加密 PDF，密码不正确或未提供")
        parts = []
        for i, page in enumerate(doc):
            if i >= pages:
                break
            parts.append(page.get_text())
        return "\n".join(parts)
    finally:
        doc.close()


def detect_kind(path: str) -> str:
    """返回 wx / zfb / bank:ecny_xls / bank:hqmx_xls / bank:ecny_pdf /
    bank:hqmx_pdf / bank:boc / bank:cmb / bank:xyk / unknown"""
    ext = os.path.splitext(path)[1].lower()
    try:
        if ext == ".xlsx":
            if "微信支付账单明细" in _xlsx_head_text(path):
                return "wx"
            return "unknown"
        if ext == ".csv":
            text = _read_csv_text(path)[:20000]
            if "支付宝" in text and "交易时间" in text:
                return "zfb"
            return "unknown"
        if ext == ".xls":
            if xlrd is None:
                return "unknown"
            text = _xls_head_text(path)
            if "中国建设银行个人钱包账户" in text:
                return "bank:ecny_xls"
            if "中国建设银行个人活期账户" in text:
                return "bank:hqmx_xls"
            return "unknown"
        if ext == ".pdf":
            if fitz is None:
                return "unknown"
            text = _pdf_head_text(path)
            if "中国建设银行信用卡交易明细" in text:
                return "bank:xyk"
            if "中国建设银行个人钱包账户" in text:
                return "bank:ecny_pdf"
            if "中国建设银行个人活期账户" in text:
                return "bank:hqmx_pdf"
            if "中国银行交易流水明细清单" in text or ("借记卡号" in text and "中国银行" in text):
                return "bank:boc"
            if "招商银行交易流水" in text:
                return "bank:cmb"
            return "unknown"
    except Exception as exc:
        raise RuntimeError(str(exc))
    return "unknown"


_SKIP_DIRS = {"合并结果", OUT_MONTH_DIR, "__pycache__", ".git"}


def discover(src: str, out_dir: str) -> list[str]:
    """递归收集账单文件；跳过输出目录与已知结果目录。"""
    out_abs = os.path.abspath(out_dir)
    found: list[str] = []
    for root, dirs, names in os.walk(src):
        dirs[:] = [d for d in dirs
                   if d not in _SKIP_DIRS and os.path.abspath(os.path.join(root, d)) != out_abs]
        for name in names:
            if name.startswith("~$"):
                continue
            if os.path.splitext(name)[1].lower() in (".xlsx", ".xls", ".csv", ".pdf"):
                found.append(os.path.join(root, name))
    return sorted(found)


# ----------------------------------------------------------------------------
# 微信 / 支付宝
# ----------------------------------------------------------------------------
def _find_row(rows, pred) -> Optional[int]:
    for i, r in enumerate(rows):
        try:
            if pred(r):
                return i
        except Exception:
            continue
    return None


def parse_wechat(paths: list[str], ctx: Ctx) -> tuple[list, Optional[list], int]:
    rows: list = []
    head: Optional[list] = None
    raw_total = 0
    for p in paths:
        try:
            wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
            ws = wb.active
            raw = [list(r) for r in ws.iter_rows(values_only=True)]
            wb.close()
        except Exception as exc:
            ctx.err(f"微信文件打不开 {os.path.basename(p)}：{exc}")
            continue
        hdr = _find_row(raw, lambda r: r and r[0] is not None and "交易时间" in str(r[0]))
        if hdr is None:
            ctx.warn(f"微信文件里找不到“交易时间”表头，已跳过：{os.path.basename(p)}")
            continue
        if head is None:
            head = [list(r) for r in raw[:hdr]]
        n = 0
        for r in raw[hdr + 1:]:
            if not r or r[0] in (None, ""):
                continue
            rr = list(r[:11]) + [None] * (11 - len(r))
            dt = to_dt(rr[0])
            if dt is None:
                continue
            rr[0] = dt
            rows.append(rr)
            n += 1
        raw_total += n
        ctx.info(f"  微信 {os.path.basename(p)}：{n} 行")
    return rows, head, raw_total


def parse_alipay(paths: list[str], ctx: Ctx) -> tuple[list, Optional[list], int]:
    rows: list = []
    head: Optional[list] = None
    raw_total = 0
    for p in paths:
        try:
            text = _read_csv_text(p)
        except Exception as exc:
            ctx.err(f"支付宝文件读不了 {os.path.basename(p)}：{exc}")
            continue
        lines = text.splitlines()
        hdr = _find_row(lines, lambda l: l.startswith("交易时间"))
        if hdr is None:
            ctx.warn(f"支付宝文件里找不到表头行，已跳过：{os.path.basename(p)}")
            continue
        if head is None:
            head = lines[:hdr] + [lines[hdr]]
        n = 0
        for row in csv.reader(lines[hdr + 1:]):
            if not row or not row[0].strip():
                continue
            row = [c.strip() for c in row]
            if len(row) < 12:
                row += [""] * (12 - len(row))
            row = row[:12]
            dt = to_dt(row[0])
            if dt is None:
                continue
            row[0] = dt
            rows.append(row)
            n += 1
        raw_total += n
        ctx.info(f"  支付宝 {os.path.basename(p)}：{n} 行")
    return rows, head, raw_total


def _patch_head(head: list, rules: list[tuple[str, str]]) -> None:
    """按行首关键字替换微信/支付宝的统计信息行，避免新版导出格式变化导致索引错位。
    兼容两种头部：xlsx 的行列表 与 csv 的字符串行。"""
    for i, row in enumerate(head):
        if isinstance(row, str):
            for prefix, value in rules:
                if row.startswith(prefix):
                    head[i] = value
                    break
        elif row:
            s = str(row[0] or "")
            for prefix, value in rules:
                if s.startswith(prefix):
                    row[0] = value
                    break


# ----------------------------------------------------------------------------
# 银行通用
# ----------------------------------------------------------------------------
def _pm(v) -> float:
    if v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace("\xa0", "").replace(",", "").strip()
    if s in ("", "-", "—") or re.fullmatch(r"-+", s):
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def _clean(v) -> str:
    if v is None:
        return ""
    s = str(v).replace("\xa0", "").strip()
    return "" if re.fullmatch(r"-+", s) else s


def _cjk(ch: str) -> bool:
    return "\u4e00" <= ch <= "\u9fff"


def _join_cp(texts: Iterable[str]) -> str:
    """拼接折行文本：中文词断裂处直接相连，否则空格分隔。"""
    out = ""
    for t in texts:
        if not t:
            continue
        if out and _cjk(out[-1]) and _cjk(t[0]):
            out += t
        elif out:
            out += " " + t
        else:
            out = t
    return out.strip()


def _cp_parts(cp: str) -> tuple[str, str]:
    """拆分“对方账号与户名”，兼容 账号/户名、户名 账号、纯户名 三种写法。

    返回 (账号, 户名)，尽量都不丢。
    """
    cp = _clean(cp).replace("　", " ").strip()
    if not cp:
        return "", ""
    if "/" in cp:
        a, b = (x.strip() for x in cp.split("/", 1))
        if re.search(r"\d{4,}", a):
            return a, b
        if re.search(r"\d{4,}", b):
            return b, a
        return a, b
    m = re.search(r"[0-9][0-9*\-\s]{5,}", cp)
    if m:
        acct = re.sub(r"\s+", "", m.group(0))
        name = (cp[:m.start()] + " " + cp[m.end():]).strip(" -")
        return acct, name
    return "", cp


def _to_dt(date_s, time_s="") -> Optional[datetime]:
    d = str(date_s).strip()
    if re.fullmatch(r"\d{8}", d):
        d = f"{d[:4]}-{d[4:6]}-{d[6:8]}"
    t = str(time_s).strip()
    if re.fullmatch(r"\d{6}", t):
        t = f"{t[:2]}:{t[2:4]}:{t[4:6]}"
    if not re.fullmatch(r"\d{2}:\d{2}:\d{2}", t):
        t = "00:00:00"
    try:
        return datetime.strptime(f"{d} {t}", "%Y-%m-%d %H:%M:%S")
    except ValueError:
        return None


def _is_footer(t: str) -> bool:
    t = t.strip()
    return (re.fullmatch(r"\d+\s*/\s*\d+", t) or re.fullmatch(r"第\s*\d+", t)
            or re.fullmatch(r"第\s*\d+\s*页\s*/\s*共\s*\d+\s*页", t)
            or t == "页" or "生成时间" in t or t.startswith("温馨提示") or "END" in t.upper())


def _spans(page) -> list[tuple[float, float, str]]:
    spans = []
    d = page.get_text("dict")
    for block in d["blocks"]:
        for line in block.get("lines", []):
            for span in line["spans"]:
                t = span["text"].strip()
                if not t or _is_footer(t):
                    continue
                spans.append((span["bbox"][0], span["bbox"][1], t))
    spans.sort(key=lambda s: (s[1], s[0]))
    return spans


def _mk_bank(src, acct, dt, direction, amount, typ, cp_name, cp_acct, goods, channel, balance):
    """映射为 13 列：时间|类型|对方|对方账号|商品|收/支|金额|支付方式|状态|单号|商户单号|备注|来源"""
    remark = f"余额{balance}" if balance and not balance.startswith("记账日") else (balance or "")
    return [dt, typ, cp_name, cp_acct, goods, direction, round(abs(amount), 2),
            channel, "", "", "", remark, src]


def _declared_totals(text: str):
    m1 = re.search(r"总支出[：:]\s*([\d,\.]+)", text)
    m2 = re.search(r"总收入[：:]\s*([\d,\.]+)", text)
    if m1 and m2:
        return _pm(m1.group(1)), _pm(m2.group(1))
    return None


def _check_totals(name: str, rows: list, declared, ctx: Ctx) -> None:
    """用账单表头声明的总支出/总收入反查解析是否漏行。"""
    if not declared:
        return
    out_sum = round(sum(r[6] for r in rows if r[5] == "支出"), 2)
    in_sum = round(sum(r[6] for r in rows if r[5] == "收入"), 2)
    d_out, d_in = declared
    if abs(out_sum - d_out) > 0.02 or abs(in_sum - d_in) > 0.02:
        ctx.warn(f"{name} 解析合计与账单表头不一致：支出 {out_sum:.2f}/{d_out:.2f}，收入 {in_sum:.2f}/{d_in:.2f}")
    else:
        ctx.check(f"{name} 合计核对通过：支出 {out_sum:.2f}，收入 {in_sum:.2f}")


# ----------------------------------------------------------------------------
# 银行解析器
# ----------------------------------------------------------------------------
def parse_bank_ecny_xls(f: str) -> tuple[str, list]:
    wb = xlrd.open_workbook(f)
    sh = wb.sheet_by_index(0)
    rows = [[sh.cell_value(r, c) for c in range(sh.ncols)] for r in range(sh.nrows)]
    hdr = next(i for i, row in enumerate(rows) if any("交易日期" in _clean(c) for c in row))
    key = "建设银行-数字人民币"
    head = " ".join(_clean(c) for c in (rows[1] if len(rows) > 1 else []) if _clean(c))
    m = re.search(r"钱包号[::：:]\s*(\d+)", head)
    wallet = m.group(1) if m else ""
    account_src = f"钱包 {wallet}" if wallet else "数字人民币钱包"
    out = []
    for row in rows[hdr + 1:]:
        if not re.fullmatch(r"\d{8}", _clean(row[2])):
            continue
        amt = _pm(row[4])
        if amt == 0:
            continue
        cp_acct, cp_name = _cp_parts(row[7])
        dt = _to_dt(row[2], row[3])
        if dt is None:
            continue
        out.append(_mk_bank(key, account_src, dt,
                            "支出" if amt < 0 else "收入", amt, _clean(row[1]), cp_name, cp_acct,
                            _clean(row[8]), _clean(row[6]), _clean(row[5])))
    return key, out


def parse_bank_hqmx_xls(f: str) -> tuple[str, list]:
    wb = xlrd.open_workbook(f)
    sh = wb.sheet_by_index(0)
    acct = ""
    m = re.search(r"卡号/账号[::：:]\s*(\d+)", str(sh.cell_value(1, 1)))
    if m:
        acct = m.group(1)
    key = f"建设银行-{acct[-4:] if acct else '?'}"
    rows = [[sh.cell_value(r, c) for c in range(sh.ncols)] for r in range(sh.nrows)]
    hdr = next(i for i, row in enumerate(rows) if any("交易日期" in _clean(c) for c in row))
    out = []
    for row in rows[hdr + 1:]:
        if not re.fullmatch(r"\d{8}", _clean(row[4])):
            continue
        amt = _pm(row[5])
        if amt == 0:
            continue
        cp_acct, cp_name = _cp_parts(row[8])
        dt = _to_dt(row[4])
        if dt is None:
            continue
        out.append(_mk_bank(key, f"活期 {acct}".strip() or "活期账户", dt,
                            "支出" if amt < 0 else "收入", amt, _clean(row[1]), cp_name, cp_acct,
                            _clean(row[7]), "", _clean(row[6])))
    return key, out


def _parse_pdf_cols(f: str, cols, account_src: str, acct: str, key: str,
                    direction_neg: str = "支出", time_key: Optional[str] = None,
                    cat_key: Optional[str] = None) -> tuple[str, list]:
    """建行 PDF：按“序号锚点 + 每个 span 归属 y 最近的锚点”解析。

    建行 PDF 表格单元格垂直居中于序号，多行单元格会跨到相邻锚点之间，
    用区间法会串行，故按最近锚点归属。
    """
    doc = fitz.open(f)
    out = []
    try:
        for page in doc:
            spans = _spans(page)
            anchors = [s for s in spans if s[0] < 45 and re.fullmatch(r"\d{1,3}", s[2])]
            if not anchors:
                continue
            first_y = anchors[0][1] - 15
            last_y = anchors[-1][1] + 15
            cells = {i: {k: [] for k, _ in cols} for i in range(len(anchors))}
            for x, y, t in spans:
                if x < 45 or y < first_y or y > last_y:
                    continue
                ni = min(range(len(anchors)), key=lambda i: abs(anchors[i][1] - y))
                for kk, xmax in cols:
                    if x < xmax:
                        cells[ni][kk].append((y, t))
                        break
            for i, a in enumerate(anchors):
                def get(kk):
                    if kk in ("summary", "memo", "cp", "cat"):
                        return _clean(_join_cp([t for _, t in sorted(cells[i][kk])]))
                    return _clean(" ".join(t for _, t in sorted(cells[i][kk])).strip())

                date = get("date")
                if not re.fullmatch(r"\d{8}", date):
                    continue
                amt = _pm(get("amt"))
                if amt == 0:
                    continue
                direction = direction_neg if amt < 0 else ("收入" if direction_neg == "支出" else "支出")
                t = ""
                if time_key:
                    t = get(time_key)
                    if not re.fullmatch(r"\d{6}", t):
                        t = ""
                channel = get(cat_key) if cat_key else ""
                summary = get("summary")
                memo = get("memo")
                cp = get("cp")
                cp_acct, cp_name = _cp_parts(cp)
                dt = _to_dt(date, t)
                if dt is None:
                    continue
                out.append(_mk_bank(key, account_src, dt, direction, amt,
                                    summary, cp_name, cp_acct, memo, channel, get("bal")))
    finally:
        doc.close()
    return key, out


def parse_bank_ecny_pdf(f: str) -> tuple[str, list]:
    doc = fitz.open(f)
    try:
        text = doc[0].get_text()
    finally:
        doc.close()
    m = re.search(r"钱包号[::：:]\s*(\d+)", text)
    wallet = m.group(1) if m else ""
    account_src = f"钱包 {wallet}" if wallet else "数字人民币钱包"
    return _parse_pdf_cols(f, _ECNY_COLS, account_src, wallet, "建设银行-数字人民币",
                           time_key="time", cat_key="cat")


def parse_bank_hqmx_pdf(f: str) -> tuple[str, list]:
    doc = fitz.open(f)
    try:
        text = doc[0].get_text()
    finally:
        doc.close()
    m = re.search(r"卡号/账号[::：:]\s*(\d+)", text)
    acct = m.group(1) if m else ""
    key = f"建设银行-{acct[-4:] if acct else '?'}"
    return _parse_pdf_cols(f, _HQMX_COLS, (f"活期 {acct}" if acct else "活期账户"), acct, key)


def parse_bank_boc(f: str, ctx: Ctx) -> tuple[Optional[str], list]:
    """中行借记卡 PDF：按日期锚点分区间 + 页级借/贷核对。"""
    doc = fitz.open(f)
    if not _auth_pdf(doc, f):
        doc.close()
        ctx.err(f"中行 PDF 需要密码但尝试失败：{os.path.basename(f)}（可把文件重命名为 密码XXXXXX.pdf，或用 --password 指定）")
        return None, []
    acct = ""
    m = re.search(r"借记卡号[：:]\s*(\d+)", doc[0].get_text())
    if m:
        acct = m.group(1)
    key = f"中国银行-{acct[-4:] if acct else '?'}"
    n = bad = 0
    out = []
    for page in doc:
        page_in = page_out = 0.0
        spans = _spans(page)
        anchors = [s for s in spans if s[0] < 77 and _DATER.fullmatch(s[2])]
        for idx, a in enumerate(anchors):
            y0 = a[1]
            y1 = anchors[idx + 1][1] if idx + 1 < len(anchors) else 99999
            cells = {k: [] for k, _ in _BOC_COLS}
            for x, y, t in spans:
                if y0 <= y < y1:
                    for kk, xmax in _BOC_COLS:
                        if x < xmax:
                            cells[kk].append((y, t))
                            break

            def get(kk):
                if kk == "cpname":
                    return _clean(_join_cp([t for _, t in sorted(cells[kk])]))
                if kk == "cpacct":
                    return re.sub(r"\s+", "", "".join(t for _, t in sorted(cells[kk])))
                return _clean(" ".join(t for _, t in sorted(cells[kk])).strip())

            amt = _pm(get("amount"))
            if amt == 0:
                continue
            if amt < 0:
                page_out += abs(amt)
            else:
                page_in += abs(amt)
            dt = _to_dt(a[2], get("time"))
            if dt is None:
                continue
            out.append(_mk_bank(key, f"借记卡 {acct}", dt,
                                "支出" if amt < 0 else "收入", amt, get("name"), get("cpname"),
                                get("cpacct"), get("memo"), get("channel"), get("balance")))
            n += 1
        text = page.get_text()
        m1 = re.search(r"借方发生数：?\s*([\d,\.]+)", text)
        m2 = re.search(r"贷方发生数：?\s*([\d,\.]+)", text)
        if m1 and m2:
            jie, dai = _pm(m1.group(1)), _pm(m2.group(1))
            if not (abs(page_out - jie) < 0.02 and abs(page_in - dai) < 0.02):
                bad += 1
    total_pages = doc.page_count
    doc.close()
    ok = total_pages - bad
    msg = f"中行 {os.path.basename(f)[:22]}：{n} 笔（{key}）| 页级借/贷核对 {ok}/{total_pages} 页通过"
    if bad == 0:
        ctx.check(msg)
    else:
        ctx.warn(msg)
    return key, out


def parse_bank_cmb(f: str) -> tuple[str, list]:
    doc = fitz.open(f)
    acct = ""
    try:
        for page in doc:
            m = re.search(r"账号：\s*(\d{6,})", page.get_text())
            if m and not acct:
                acct = m.group(1)
        key = f"招商银行-{acct[-4:] if acct else '?'}"
        n = 0
        out = []
        for page in doc:
            spans = _spans(page)
            anchors = [s for s in spans if s[0] < 68 and _DATER.fullmatch(s[2])]
            if not anchors:
                continue
            data_spans = [s for s in spans if s[1] >= anchors[0][1] - 5]
            cp_spans = [s for s in data_spans if s[0] >= 363]
            other_spans = [s for s in data_spans if s[0] < 363]
            cp_by = {i: [] for i in range(len(anchors))}
            for cp in cp_spans:
                ni = min(range(len(anchors)), key=lambda i: abs(anchors[i][1] - cp[1]))
                cp_by[ni].append(cp)
            for idx, a in enumerate(anchors):
                y0 = a[1]
                y1 = anchors[idx + 1][1] if idx + 1 < len(anchors) else 99999
                cells = {k: [] for k, _ in _CMB_COLS if k != "cp"}
                for x, y, t in other_spans:
                    if y0 <= y < y1:
                        for kk, xmax in _CMB_COLS:
                            if kk == "cp":
                                continue
                            if x < xmax:
                                cells[kk].append((y, t))
                                break

                def get(kk):
                    return _clean(" ".join(t for _, t in sorted(cells[kk])).strip())

                cp_text = _join_cp([s[2] for s in sorted(cp_by[idx])])
                amt = _pm(get("amount"))
                if amt == 0:
                    continue
                parts = cp_text.split(" ", 1)
                cp_name = parts[0]
                cp_acct = parts[1] if len(parts) > 1 and re.search(r"\d", parts[1]) else ""
                dt = _to_dt(a[2])
                if dt is None:
                    continue
                out.append(_mk_bank(key, f"账号 {acct}", dt,
                                    "支出" if amt < 0 else "收入", amt,
                                    get("desc"), cp_name, cp_acct, "", "", get("balance")))
                n += 1
    finally:
        doc.close()
    return key, out


def parse_bank_xyk(f: str) -> tuple[str, list]:
    """建行信用卡 PDF：文本流状态机，每笔 7 行。"""
    doc = fitz.open(f)
    card = ""
    out = []
    try:
        for page in doc:
            cur: dict[str, str] = {}
            for line in page.get_text().split("\n"):
                t = line.strip()
                if not t or t in _XYK_HEAD:
                    continue
                if t.startswith("人民币元/"):
                    if "amt" in cur or not cur:
                        continue
                    cur["amt"] = t
                elif any(k in t for k in ("生成时间", "当前页", "总页数", "客户姓名", "起始日期",
                                          "结束日期", "中国建设银行", "Credit Card")):
                    continue
                elif re.fullmatch(r"\d{1,3}", t):
                    if "no" not in cur:
                        cur["no"] = t
                    continue
                elif re.fullmatch(r"\d{8}", t):
                    if "date" not in cur:
                        cur["date"] = t
                    else:
                        cur["post"] = t
                    continue
                elif re.fullmatch(r"\d{4}", t):
                    if "card" not in cur:
                        cur["card"] = t
                        card = card or t
                    continue
                else:
                    cur["desc"] = (cur.get("desc", "") + t).strip()
                if all(k in cur for k in ("no", "date", "post", "card", "desc", "amt")):
                    amt = _pm(cur["amt"].split("/", 1)[1])
                    desc = cur["desc"]
                    if "还款" in desc or "现金转出" in desc:
                        direction = "/"
                    elif "退款" in desc:
                        direction = "收入"
                    else:
                        direction = "支出" if amt > 0 else "收入"
                    if "-" in desc:
                        cp = desc.rsplit("-", 1)[1].strip()
                    elif " " in desc:
                        cp = desc.split(" ", 1)[1].strip()
                    else:
                        cp = ""
                    key = f"建设银行-信用卡{cur['card']}"
                    dt = _to_dt(cur["date"])
                    if dt is not None:
                        out.append(_mk_bank(key, f"信用卡 尾号{cur['card']}", dt, direction, amt,
                                            desc, cp, "", "", "信用卡",
                                            f"记账日{cur['post'][:4]}-{cur['post'][4:6]}-{cur['post'][6:8]}"))
                    cur = {}
    finally:
        doc.close()
    key = f"建设银行-信用卡{card}" if card else "建设银行-信用卡"
    return key, out


# ----------------------------------------------------------------------------
# 主流程
# ----------------------------------------------------------------------------
def build(src: str, out_dir: Optional[str] = None,
          log: Optional[Callable[[str, str], None]] = None,
          strict: bool = False) -> RunResult:
    t0 = time.time()
    ctx = Ctx(log)
    res = RunResult()

    src = os.path.abspath(src)
    if not os.path.isdir(src):
        raise RuntimeError(f"输入目录不存在：{src}")
    out_dir = os.path.abspath(out_dir or os.path.join(src, "合并结果"))
    month_dir = os.path.join(out_dir, OUT_MONTH_DIR)
    os.makedirs(month_dir, exist_ok=True)
    res.out_dir = out_dir

    ctx.head(f"账单合并工具 v{VERSION}")
    ctx.info(f"输入目录：{src}")
    ctx.info(f"输出目录：{out_dir}")

    files = discover(src, out_dir)
    ctx.info(f"共发现 {len(files)} 个待识别文件")

    # 账单目录下可选的 密码.txt / passwords.txt
    for pw in _load_password_file(src):
        if pw not in EXTRA_PASSWORDS:
            EXTRA_PASSWORDS.append(pw)

    wx_files: list[str] = []
    zfb_files: list[str] = []
    bank_files: list[tuple[str, str]] = []
    for p in files:
        try:
            kind = detect_kind(p)
        except RuntimeError as exc:
            ctx.warn(f"{os.path.basename(p)} 打不开：{exc}")
            continue
        if kind == "wx":
            wx_files.append(p)
        elif kind == "zfb":
            zfb_files.append(p)
        elif kind.startswith("bank:"):
            bank_files.append((kind[5:], p))
        else:
            ctx.unrecognized.append(p)
            ctx.warn(f"无法识别的文件，已跳过：{p}")

    # ---------- 微信 ----------
    wx_rows, wx_head, wx_raw_total = [], None, 0
    if wx_files:
        ctx.head("一、微信账单")
        wx_rows, wx_head, wx_raw_total = parse_wechat(wx_files, ctx)
        seen: set[str] = set()
        wx_dedup = []
        for r in wx_rows:
            k = dedup_key(r[8], r[0], r[2], to_f(r[5]), r[4])
            if k in seen:
                continue
            seen.add(k)
            wx_dedup.append(r)
        wx_dedup.sort(key=lambda r: r[0], reverse=True)
        wx_rows = wx_dedup
        res.dups["微信"] = wx_raw_total - len(wx_rows)
        ctx.ok(f"微信合计 {wx_raw_total} 行，去重后 {len(wx_rows)} 行（重复 {res.dups['微信']}）")
        if not wx_rows:
            ctx.warn("微信账单解析结果为 0 行，不生成微信相关文件")
    else:
        ctx.warn("没有找到微信账单（.xlsx）")

    # ---------- 支付宝 ----------
    zfb_rows, zfb_head, zfb_raw_total = [], None, 0
    if zfb_files:
        ctx.head("二、支付宝账单")
        zfb_rows, zfb_head, zfb_raw_total = parse_alipay(zfb_files, ctx)
        seen = set()
        zfb_dedup = []
        for r in zfb_rows:
            k = dedup_key(r[9], r[0], r[2], to_f(r[6]), r[5])
            if k in seen:
                continue
            seen.add(k)
            zfb_dedup.append(r)
        zfb_dedup.sort(key=lambda r: r[0], reverse=True)
        zfb_rows = zfb_dedup
        res.dups["支付宝"] = zfb_raw_total - len(zfb_rows)
        ctx.ok(f"支付宝合计 {zfb_raw_total} 行，去重后 {len(zfb_rows)} 行（重复 {res.dups['支付宝']}）")
        if not zfb_rows:
            ctx.warn("支付宝账单解析结果为 0 行，不生成支付宝相关文件")
    else:
        ctx.warn("没有找到支付宝账单（.csv）")

    wx_in = [r for r in wx_rows if r[4] == "收入"]
    wx_out = [r for r in wx_rows if r[4] == "支出"]
    wx_neu = [r for r in wx_rows if r[4] not in ("收入", "支出")]
    zfb_in = [r for r in zfb_rows if r[5] == "收入"]
    zfb_out = [r for r in zfb_rows if r[5] == "支出"]
    zfb_neu = [r for r in zfb_rows if r[5] not in ("收入", "支出")]

    # ---------- 微信合并文件 ----------
    if wx_rows:
        ctx.head("三、输出微信合并文件")
        wx_min = min(r[0] for r in wx_rows)
        wx_max = max(r[0] for r in wx_rows)
        head = [list(r) for r in (wx_head or [])]
        _patch_head(head, [
            ("起始时间", f"起始时间：[{wx_min:%Y-%m-%d %H:%M:%S}] 终止时间：[{wx_max:%Y-%m-%d %H:%M:%S}]"),
            ("共", f"共{len(wx_rows)}笔记录"),
            ("收入", f"收入：{len(wx_in)}笔 {sum(to_f(r[5]) for r in wx_in):.2f}元"),
            ("支出", f"支出：{len(wx_out)}笔 {sum(to_f(r[5]) for r in wx_out):.2f}元"),
            ("中性交易", f"中性交易：{len(wx_neu)}笔 {sum(to_f(r[5]) for r in wx_neu):.2f}元"),
        ])
        path = os.path.join(out_dir, OUT_WX)
        _write_table(path, WX_HEADER, wx_rows, "Sheet1", preamble=head)
        res.outputs.append(path)
        ctx.ok(f"已写出：{os.path.basename(path)}")

    # ---------- 支付宝合并文件 ----------
    if zfb_rows:
        ctx.head("四、输出支付宝合并文件")
        zfb_min = min(r[0] for r in zfb_rows)
        zfb_max = max(r[0] for r in zfb_rows)
        lines = list(zfb_head or [])
        if lines:
            _patch_head(lines, [
                ("起始时间", f"起始时间：[{zfb_min:%Y-%m-%d %H:%M:%S}]    终止时间：[{zfb_max:%Y-%m-%d %H:%M:%S}]"),
                ("共", f"共{len(zfb_rows)}笔记录"),
                ("收入", f"收入：{len(zfb_in)}笔 {sum(to_f(r[6]) for r in zfb_in):.2f}元"),
                ("支出", f"支出：{len(zfb_out)}笔 {sum(to_f(r[6]) for r in zfb_out):.2f}元"),
                ("不计收支", f"不计收支：{len(zfb_neu)}笔 {sum(to_f(r[6]) for r in zfb_neu):.2f}元"),
            ])
        path = os.path.join(out_dir, OUT_ZFB)
        _write_alipay_csv(path, lines, zfb_rows, ctx)
        res.outputs.append(path)
        ctx.ok(f"已写出：{os.path.basename(path)}")

    # ---------- 微信 + 支付宝 ----------
    big_rows = []
    for r in wx_rows:
        big_rows.append([r[0], r[1], r[2], "", r[3], r[4], to_f(r[5]), r[6], r[7], r[8], r[9], r[10], "微信"])
    for r in zfb_rows:
        big_rows.append([r[0], r[1], r[2], r[3], r[4], r[5], to_f(r[6]), r[7], r[8], r[9], r[10], r[11], "支付宝"])
    big_rows.sort(key=lambda r: r[0], reverse=True)
    if big_rows:
        ctx.head("五、输出微信+支付宝合并账单")
        path = os.path.join(out_dir, OUT_BIG)
        _write_table(path, BIG_HEADER, big_rows, "合并账单")
        res.outputs.append(path)
        ctx.ok(f"已写出：{os.path.basename(path)}（{len(big_rows)} 行）")

    # ---------- 银行 ----------
    bank_rows: list = []
    if bank_files:
        ctx.head("六、银行账单")
        groups: dict[str, list[tuple[datetime, list]]] = {}
        for kind, f in bank_files:
            name = os.path.basename(f)
            try:
                key, rows = _parse_one_bank(kind, f, ctx)
            except Exception as exc:
                ctx.err(f"银行文件解析失败 {name}：{exc}")
                traceback.print_exc()
                continue
            if not key or not rows:
                if not rows:
                    ctx.warn(f"{name} 没有解析出交易记录（可能是不支持的排版或空账单）")
                continue
            groups.setdefault(key, []).append((min(r[0] for r in rows), name, rows))
            ctx.info(f"  {name}：{len(rows)} 笔 -> {key}")
        for key, flist in groups.items():
            flist.sort(key=lambda x: (x[0], max(r[0] for r in x[2])))
            kept: list = []
            for i, (min_d, fname, rows) in enumerate(flist):
                cutoff = flist[i + 1][0] if i + 1 < len(flist) else None
                for r in rows:
                    if cutoff is None or r[0] < cutoff:
                        kept.append(r)
            bank_rows.extend(kept)
            res.bank_accounts.append({
                "key": key,
                "files": [(fname, len(rows), min(r[0] for r in rows), max(r[0] for r in rows))
                          for _, fname, rows in flist],
                "raw": sum(len(rows) for _, _, rows in flist),
                "kept": len(kept),
                "dmin": min((r[0] for r in kept), default=None),
                "dmax": max((r[0] for r in kept), default=None),
            })
        bank_rows.sort(key=lambda r: r[0], reverse=True)
        ctx.ok(f"银行合计（跨文件去重后）{len(bank_rows)} 笔")
    else:
        ctx.warn("没有找到银行账单（.xls/.pdf）")

    # ---------- 三合一 ----------
    all3 = big_rows + bank_rows
    all3.sort(key=lambda r: r[0], reverse=True)
    if all3:
        ctx.head("七、输出三平台合并账单")
        path = os.path.join(out_dir, OUT_ALL)
        _write_table(path, BIG_HEADER, all3, "三合一账单")
        res.outputs.append(path)
        n_wx = sum(1 for r in all3 if r[12] == "微信")
        n_zfb = sum(1 for r in all3 if r[12] == "支付宝")
        n_bank = len(all3) - n_wx - n_zfb
        ctx.ok(f"已写出：{os.path.basename(path)}（微信 {n_wx} + 支付宝 {n_zfb} + 银行 {n_bank} = {len(all3)} 行）")

    # ---------- 按月 ----------
    if all3:
        ctx.head("八、按月拆分")
        months: dict[str, list] = {}
        for r in all3:
            months.setdefault(r[0].strftime("%Y-%m"), []).append(r)
        for m in sorted(months):
            mp = os.path.join(month_dir, f"{m}.xlsx")
            _write_table(mp, BIG_HEADER, months[m], m)
            res.outputs.append(mp)
            res.months[m] = len(months[m])
        ctx.ok(f"已生成 {len(months)} 个月的账单：{min(months)} ~ {max(months)}")
        total_month_rows = sum(len(v) for v in months.values())
        if total_month_rows != len(all3):
            ctx.warn(f"按月合计 {total_month_rows} 行 != 合并账单 {len(all3)} 行")
        else:
            ctx.check(f"按月合计一致：{total_month_rows} 行 = {len(months)} 个月之和")

    # ---------- 校验 ----------
    ctx.head("九、校验")
    if wx_rows:
        if len(wx_in) + len(wx_out) + len(wx_neu) != len(wx_rows):
            ctx.warn("微信 收入+支出+中性 与总行数不一致")
        else:
            ctx.check(f"微信收支分类合计一致：{len(wx_rows)} 行")
    if zfb_rows:
        if len(zfb_in) + len(zfb_out) + len(zfb_neu) != len(zfb_rows):
            ctx.warn("支付宝 收入+支出+不计收支 与总行数不一致")
        else:
            ctx.check(f"支付宝收支分类合计一致：{len(zfb_rows)} 行")
    if all3:
        if bank_rows and big_rows and len(big_rows) + len(bank_rows) != len(all3):
            ctx.warn("三合一合计行数不等于微信+支付宝+银行")
        else:
            ctx.check(f"三合一合计一致：{len(all3)} 行")
        bad_rows = [r for r in all3 if len(r) != 13 or r[0] is None]
        if bad_rows:
            ctx.warn(f"有 {len(bad_rows)} 行字段不完整")
        else:
            ctx.check("所有记录字段完整（13 列、时间有效）")

    # ---------- 结果 ----------
    res.counts = {
        "微信": len(wx_rows),
        "支付宝": len(zfb_rows),
        "银行": len(bank_rows),
        "合计": len(all3),
        "按月": len(res.months),
    }
    res.warnings = list(ctx.warnings)
    res.errors = list(ctx.errors)
    res.unrecognized = list(ctx.unrecognized)
    res.checks = list(ctx.checks)
    res.elapsed = time.time() - t0
    res.outputs = [p for p in res.outputs if os.path.exists(p)]
    res.report_path = _write_report(out_dir, res, src, ctx)

    ctx.head(f"完成：耗时 {res.elapsed:.1f} 秒")
    if res.errors:
        ctx.err(f"有 {len(res.errors)} 个错误，请查看日志")
    elif res.warnings:
        ctx.warn(f"完成但有 {len(res.warnings)} 条警告")
    else:
        ctx.ok("全部完成，未发现问题")
    if strict and (res.errors or res.warnings):
        raise RuntimeError("strict 模式：存在警告或错误")
    return res


def _parse_one_bank(kind: str, f: str, ctx: Ctx) -> tuple[str, list]:
    if kind == "ecny_xls":
        return parse_bank_ecny_xls(f)
    if kind == "hqmx_xls":
        return parse_bank_hqmx_xls(f)
    if kind == "ecny_pdf":
        key, rows = parse_bank_ecny_pdf(f)
        doc = fitz.open(f)
        try:
            text = "".join(p.get_text() for p in doc)
        finally:
            doc.close()
        _check_totals(os.path.basename(f), rows, _declared_totals(text), ctx)
        return key, rows
    if kind == "hqmx_pdf":
        key, rows = parse_bank_hqmx_pdf(f)
        doc = fitz.open(f)
        try:
            text = "".join(p.get_text() for p in doc)
        finally:
            doc.close()
        _check_totals(os.path.basename(f), rows, _declared_totals(text), ctx)
        return key, rows
    if kind == "boc":
        return parse_bank_boc(f, ctx)
    if kind == "cmb":
        return parse_bank_cmb(f)
    if kind == "xyk":
        return parse_bank_xyk(f)
    raise RuntimeError(f"未知银行类型 {kind}")


def _write_alipay_csv(path: str, lines: list, rows: list, ctx: Ctx) -> None:
    try:
        fp = open(path, "w", encoding="gbk", newline="")
        enc = "gbk"
    except Exception:
        fp = open(path, "w", encoding="gb18030", newline="")
        enc = "gb18030"
    try:
        with fp:
            fp.write("\n".join(str(x) for x in lines) + "\n")
            w = csv.writer(fp, lineterminator="\n")
            for r in rows:
                w.writerow(r)
    except UnicodeEncodeError:
        ctx.warn("支付宝账单里有个别字符 GBK 编码不了，已改用 GB18030 重新保存")
        with open(path, "w", encoding="gb18030", newline="") as fp:
            fp.write("\n".join(str(x) for x in lines) + "\n")
            w = csv.writer(fp, lineterminator="\n")
            for r in rows:
                w.writerow(r)


def _write_report(out_dir: str, res: RunResult, src: str, ctx: Ctx) -> str:
    lines = [
        "账单合并报告",
        "=" * 60,
        f"生成时间：{datetime.now():%Y-%m-%d %H:%M:%S}",
        f"工具版本：{VERSION}",
        f"输入目录：{src}",
        f"输出目录：{out_dir}",
        "",
        "一、统计",
        f"  微信：{res.counts.get('微信', 0)} 笔",
        f"  支付宝：{res.counts.get('支付宝', 0)} 笔",
        f"  银行：{res.counts.get('银行', 0)} 笔",
        f"  合计：{res.counts.get('合计', 0)} 笔",
        f"  按月：{res.counts.get('按月', 0)} 个月",
        f"  耗时：{res.elapsed:.1f} 秒",
    ]
    if res.dups:
        lines.append("  重复去除：" + "，".join(f"{k} {v} 笔" for k, v in res.dups.items()))
    if res.months:
        lines += ["", "二、每月笔数"]
        lines += [f"  {m}：{n} 笔" for m, n in sorted(res.months.items())]
    lines += ["", "三、输出文件"]
    lines += [f"  {os.path.basename(p)}" for p in res.outputs] or ["  无"]

    lines += ["", "四、银行账户"]
    if res.bank_accounts:
        for acc in res.bank_accounts:
            span = ""
            if acc["dmin"] and acc["dmax"]:
                span = f"，{acc['dmin']:%Y-%m-%d} ~ {acc['dmax']:%Y-%m-%d}"
            lines.append(f"  {acc['key']}：{len(acc['files'])} 个文件，原始 {acc['raw']} 笔，"
                         f"去重后 {acc['kept']} 笔{span}")
            for name, n, d0, d1 in acc["files"]:
                lines.append(f"      {name}：{n} 笔（{d0:%Y-%m-%d} ~ {d1:%Y-%m-%d}）")
    else:
        lines.append("  无（没有找到银行账单）")

    lines += ["", "五、核对结果"]
    lines += [f"  - {c}" for c in res.checks] or ["  无（没有可自动核对的项目）"]

    lines += ["", "六、未识别（已跳过）"]
    lines += [f"  {p}" for p in res.unrecognized] or ["  无"]

    lines += ["", "七、警告"]
    lines += [f"  - {w}" for w in res.warnings] or ["  无"]

    lines += ["", "八、错误"]
    lines += [f"  - {e}" for e in res.errors] or ["  无"]
    path = os.path.join(out_dir, OUT_REPORT)
    with open(path, "w", encoding="utf-8-sig") as fp:
        fp.write("\n".join(lines) + "\n")
    return path


# ----------------------------------------------------------------------------
# 命令行入口
# ----------------------------------------------------------------------------
def main(argv: Optional[list[str]] = None) -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

    ap = argparse.ArgumentParser(description="离线合并微信/支付宝/银行账单并按月拆分")
    ap.add_argument("--src", required=True, help="账单所在文件夹（可含子目录）")
    ap.add_argument("--out", default=None, help="输出文件夹（默认 <src>\\合并结果）")
    ap.add_argument("--password", action="append", default=[], help="追加 PDF 密码候选，可多次指定")
    ap.add_argument("--strict", action="store_true", help="有警告也视为失败（返回码 2）")
    args = ap.parse_args(argv)

    global EXTRA_PASSWORDS
    EXTRA_PASSWORDS = args.password

    try:
        res = build(args.src, args.out, strict=args.strict)
    except Exception as exc:
        print(f"运行失败：{exc}")
        return 1
    print(f"\n输出目录：{res.out_dir}")
    print(f"报告：{res.report_path}")
    if res.errors:
        return 2
    if res.warnings and args.strict:
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
