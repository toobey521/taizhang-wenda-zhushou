# -*- coding: utf-8 -*-
"""把 桌面\\主要台账 里其余所有 sheet 也读进 sqlite（通用表头识别 + 合计行过滤）。"""
import os, re, datetime
import openpyxl

BASE = r"C:\Users\Administrator\Desktop\【主要台账】"

CURATED = {
    ("【财务销售数据分析-2026.12.21】.xlsx", "合同信息"),
    ("【财务销售数据分析-2026.12.21】.xlsx", "销售日报表"),
    ("【财务销售数据分析-2026.12.21】.xlsx", "房票"),
    ("【财务销售数据分析-2026.12.21】.xlsx", "去化率统计表"),
    ("【国耀公园半岛项目合同成本台账2026.12.21】.xlsx", "合同付款明细表"),
    ("【税金缴纳明细2026.11】.xlsx", "税金统计"),
    ("【税金缴纳明细2026.11】.xlsx", "简易分析"),
    ("【完税证明清单_2026.11】.xlsx", "逐税种明细"),
}
CASH_FILE = "【资金明细表】2026.12.23.xlsx"
ROW_FILTERS = {
    ("【财务销售数据分析-2026.12.21】.xlsx", "房款"): lambda r: not is_blank(r.get("房号")),
    ("【财务销售数据分析-2026.12.21】.xlsx", "各月收款汇总"): lambda r: not is_blank(r.get("房号")),
    ("【财务销售数据分析-2026.12.21】.xlsx", "交房"): lambda r: not is_blank(r.get("姓名")) and str(r.get("楼号") or "") not in ("0", "0.0"),
    ("【国耀公园半岛项目合同成本台账2026.12.21】.xlsx", "成本汇总"): lambda r: not is_blank(r.get("科目编码")),
    ("【完税证明清单_2026.11】.xlsx", "月度缴纳"): lambda r: not is_blank(r.get("入库月份")) and str(r.get("入库月份")) != "合计",
}

EXTRA_NOTE = {
    ("【财务销售数据分析-2026.12.21】.xlsx", "填表说明"): "销售台账的填表说明（文字）",
    ("【国耀公园半岛项目合同成本台账2026.12.21】.xlsx", "填表说明"): "合同成本台账填表说明（文字）",
    ("【国耀公园半岛项目合同成本台账2026.12.21】.xlsx", "付款合同汇总表"): "空模板：合同额全为 0、对方单位为“-”，只作表样参考，不要用于统计",
    ("【财务销售数据分析-2026.12.21】.xlsx", "部分账务截屏"): "截图占位，无数据",
    ("【税金缴纳明细2026.11】.xlsx", "印花税问题月份"): "印花税问题月份备注（文字）",
}


def fkey(fn):
    """文件名去掉书名号、日期与后缀后的关键字，用于台账文件改名后仍能识别。"""
    s = os.path.splitext(os.path.basename(fn))[0]
    s = re.sub(r"[【】]", "", s)
    s = re.sub(r"[-_ ]?20\d{2}[.\-]?\d{0,2}[.\-]?\d{0,2}.*$", "", s)
    s = re.sub(r"\d+.*$", "", s)
    return s.strip()


# 统一用“文件关键字”做键，台账文件改名（如日期 12.21→12.23）也能对上
CURATED = {(fkey(f), s) for (f, s) in CURATED}
ROW_FILTERS = {(fkey(f), s): v for (f, s), v in ROW_FILTERS.items()}
EXTRA_NOTE = {(fkey(f), s): v for (f, s), v in EXTRA_NOTE.items()}


def is_blank(v):
    return v is None or (isinstance(v, str) and v.strip() == "")


# Excel 公式错误值（#REF! / #DIV/0! 等）：读入时统一清成 NULL，避免模型拿它做比较/COUNT
ERR_RE = re.compile(r"^#(REF!|DIV/0!|VALUE!|N/A|NAME\?|NUM!|NULL!)", re.I)


def clean_cell(v):
    """把一个单元格值里夹带的公式错误值清成 None（只处理字符串）。"""
    if isinstance(v, str) and ERR_RE.match(v.strip()):
        return None
    return v


def clean_row(r):
    return [clean_cell(v) for v in r]


# 说明/提示文字行（源表末尾的填表说明，不应进数据）
NOTE_RE = re.compile(r"^(注[:：]?\s*\d|注[:：]|说明[:：]|备注[:：]|提示[:：]|★|※|【说明】|\d+[、.．]\s*\S.*|第[一二三四五六七八九十]+[、.]\s*\S.*)")
NOTE_ANY_RE = re.compile(r"本表为|不需要修改|请规范填写|须规范填写|已链接公式|作为结账附件")


def is_note_row(vals):
    """整行是填表说明/提示文字时返回 True。"""
    ne = [v for v in vals if not is_blank(v)]
    if not ne:
        return False
    first = str(ne[0]).strip()
    # "5、如果签约后有更名…" 这类带序号的长句说明
    if re.match(r"^\d+[、.．]\s*\S", first) and len(first) >= 6 and isinstance(ne[0], str):
        return True
    if "回车以上插入" in first or "以上插入" in first or "请勿删除" in first:
        return True
    if NOTE_RE.match(first):
        return True
    if len(ne) <= 2 and any(k in first for k in ("不需要修改", "须规范填写", "请规范填写", "本表为", "已链接公式", "结账附件")):
        return True
    if len(ne) == 1 and isinstance(ne[0], str) and NOTE_ANY_RE.search(first):
        return True
    return False


def is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def norm(v):
    if isinstance(v, datetime.datetime):
        return v.strftime("%Y-%m-%d") if (v.hour == 0 and v.minute == 0 and v.second == 0) else v.strftime("%Y-%m-%d %H:%M")
    if isinstance(v, datetime.date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, datetime.time):
        return v.strftime("%H:%M")
    if isinstance(v, str):
        return v.strip()
    return v


def san(t):
    s = re.sub(r"[^0-9A-Za-z\u4e00-\u9fff]+", "_", str(t)).strip("_")
    return s[:40] or "sheet"


def detect_header(rows):
    """返回 (header_row_index, two_row_header)；找不到返回 (None, False)"""
    lim = min(len(rows), 15)
    for i in range(lim):
        vals = [v for v in rows[i] if not is_blank(v)]
        if len(vals) < 2:
            continue
        n_text = sum(1 for v in vals if isinstance(v, str) and not re.match(r"^-?[\d.,%]+$", v.strip()))
        n_num = sum(1 for v in vals if is_num(v))
        if n_text < 2 or n_text < n_num:
            continue
        nxt = rows[i + 1] if i + 1 < len(rows) else ()
        nn = sum(1 for v in nxt if is_num(v))
        ne = len([v for v in nxt if not is_blank(v)])
        if nn >= 1 and nn >= 0.3 * max(1, ne):
            return i, False
        if i + 2 < len(rows):
            nxt2 = rows[i + 2]
            nt1 = sum(1 for v in nxt if isinstance(v, str) and not is_blank(v))
            nn2 = sum(1 for v in nxt2 if is_num(v))
            if nt1 >= 2 and nn2 >= 1:
                return i, True
    return None, False


def keep_row(vals, header_names):
    if is_note_row(vals):
        return False
    ne = [v for v in vals if not is_blank(v)]
    if not ne:
        return False
    first = str(ne[0]).strip()
    if first in ("合计", "小计", "总计", "合计：", "合计:", "注", "注：", "注:", "备注", "备注：", "说明"):
        return False
    if isinstance(ne[0], str) and any(k in first for k in ("合计", "小计", "总计", "累计")) and len(first) <= 8:
        return False
    # 小计/合计/总计行也可能出现在中间列（如"许可证 xxx 小计"），只要任一文本单元格带小计/合计/总计字样，整行视为汇总行过滤
    # （避免附表求和翻倍）。注意只匹配含中文的文本，纯数字/百分号不算。
    for x in ne:
        if isinstance(x, str) and any(k in x for k in ("小计", "合计", "总计")):
            return False
    if len(ne) == 1 and isinstance(ne[0], str) and len(first) > 25:
        return False
    # 整行就是重复表头
    if sum(1 for v in ne if isinstance(v, str) and v in header_names) >= max(2, int(0.6 * len(ne))):
        return False
    return True


def table_exists(conn, name):
    return conn.execute("SELECT 1 FROM sqlite_master WHERE type IN ('table','view') AND name=?", (name,)).fetchone() is not None


NOTES_EXTRA = {
    "x_物业费": {"物业费": "该户本期应收物业费，元（=各月列之和）", "是否欠缴": "是/否",
                "缴费日期起": "服务期起（Excel 日期序列）", "缴费日期止": "服务期止",
                "2026-10-01": "该月物业费金额，元", "2026-11-01": "该月物业费金额，元", "2026-12-01": "该月物业费金额，元"},
    "x_收费流水明细": {"款项合计": "本笔收款金额，元", "收款事由": "物业费/装修保证金/装修垃圾清运费/地下车位管理费/生活垃圾处置费/其他",
                  "房号/车位号": "房号或车位号", "日期": "收款日期", "pos机/二维码": "收款渠道金额"},
    "x_分户信息": {"房号": "房号", "客户姓名": "业主/客户姓名", "物业费": "应收物业费，元"},
    "x_车位费": {"车位费": "车位管理费，元", "是否欠缴": "是/否"},
    "x_装修保证金": {"装修保证金": "装修保证金，元"},
    "x_生活垃圾": {"生活垃圾处置费": "生活垃圾处置费，元"},
    "x_装修垃圾": {"装修垃圾清运费": "装修垃圾清运费，元"},
    "x_预存水费": {"预存水费": "预存水费，元"},
    "x_预存电费": {"预存电费": "预存电费，元"},
    "x_收费日报汇总": {"日期": "日期", "收款金额": "当日收款，元"},
    "x_物业收费情况": {"内容": "费用项目（物业费/装修保证金/生活垃圾处置费/装修垃圾清运费/地下车位管理费/其他）",
                  "项目累计": "该项目累计收款金额，元（项目级汇总，可用于和收费流水明细的合计互相核对）"},
    "x_各月收款汇总": {
        "房号": "房号（住宅行如 1-1-302）；车位行的房号存的是车位号（如 B081）",
        "客户姓名": "客户/业主姓名；同一房号可能有多行（正常行 + 内部调整/退款行，合同总价为空、累计为负的是调整行）",
        "合同总价": "合同总价，元（与 contracts.总合同价款一致）",
        "累计": "该户累计已收房款，元（= 各月收款列之和）",
        "到款率": "0-1 小数，= 累计 / 合同总价；1=全额到款",
        "回款率": "0-1 小数，同到款率",
        "房票": "房票抵款金额，元",
        "亿力账面房款": "财务账面房款，元",
        "亿力账面意向金": "财务账面意向金，元",
        "亿力账面车位款": "财务账面的车位款（元）",
        "账面房款合计": "财务账面房款合计，元",
        "财务账房款内部调整": "财务内部调整金额，元（可为负）",
        "车位情况": "该户车位情况说明", "已签车位个数": "该户已签车位数",
        "能顶车位款": "可用于顶车位款的金额，元", "已选车位价格": "已选车位价格，元",
        "需要补价格": "还需补的车位价格，元",
        "销售台账中收房款": "销售台账口径已收房款，元", "销售台账中车位款": "销售台账口径车位款，元",
    },
}

# 通用读入的表也允许覆盖表说明（desc）：需要让模型知道口径/用途时写在这里
DESC_EXTRA = {
    "x_各月收款汇总": "各户收款明细（财务口径，【财务销售数据分析】的「各月收款汇总」页）：一户一行，含 房号/客户姓名/合同总价/累计已收/到款率/回款率、2024-01 起每月收款列、房票、账面房款合计、车位情况等。问“某户收款情况/某户欠款/还欠多少”优先用这张表",
}


def add_table(conn, meta, name, cols, rows, desc, notes=None, warn=None):
    if not rows or not cols:
        print("%-34s 跳过（无数据）" % name)
        return
    conn.execute('DROP TABLE IF EXISTS "%s"' % name)
    conn.execute('CREATE TABLE "%s" (%s)' % (name, ",".join('"%s"' % c for c in cols)))
    conn.executemany('INSERT INTO "%s" VALUES (%s)' % (name, ",".join("?" * len(cols))),
                     [[r.get(c) for c in cols] for r in rows])
    conn.commit()
    samples = {}
    if len(cols) <= 30:
        for c in cols:
            try:
                cur = conn.execute('SELECT DISTINCT "%s" FROM "%s" WHERE "%s" IS NOT NULL LIMIT 10' % (c, name, c))
                vals = [x[0] for x in cur.fetchall()]
            except Exception:
                vals = []
            if 1 < len(vals) <= 10 and all(isinstance(v, str) and len(v) <= 28 for v in vals):
                samples[c] = vals[:8]
    all_notes = dict(NOTES_EXTRA.get(name, {}))
    all_notes.update(notes or {})
    # 形如 2024-01-01 的月份列：统一补口径说明
    for c in cols:
        if re.match(r"^\d{4}-\d{2}-\d{2}$", str(c)) and c not in all_notes:
            all_notes[c] = "该月收款金额，元（空=当月无收款）"
    meta.append(dict(table=name, sheet=desc.split(" · ")[-1] if " · " in desc else desc,
                     file=desc.split(" · ")[0] if " · " in desc else "自动读取",
                     desc=(desc + ("　⚠ " + warn if warn else "")), n=len(rows), cols=cols,
                     notes=all_notes, samples=samples))
    print("%-34s rows=%5d cols=%3d" % (name, len(rows), len(cols)))


def read_sheets(path):
    """返回文件的 sheet 名列表（xlsx / xls / csv）。"""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        return ["CSV"]
    if ext == ".xlsx":
        wb = openpyxl.load_workbook(path, read_only=True)
        names = list(wb.sheetnames)
        wb.close()
        return names
    if ext == ".xls":
        import xlrd
        wb = xlrd.open_workbook(path)
        names = list(wb.sheet_names())
        wb.release_resources()
        return names
    return []


def read_grid(path, sheet, maxcol=200):
    """把任意 sheet 读成二维列表，返回 (grid, 原始列数)。支持 xlsx / xls / csv。"""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        raw = open(path, "rb").read()
        text = None
        for enc in ("utf-8-sig", "gb18030", "utf-16"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            text = raw.decode("utf-8", errors="replace")
        import csv as _csv

        def cv(x):
            x = norm(x)
            if isinstance(x, str) and re.match(r"^-?\d+(\.\d+)?$", x.replace(",", "")):
                try:
                    return float(x.replace(",", "")) if "." in x else int(x.replace(",", ""))
                except ValueError:
                    return x
            return x

        grid = [[cv(c) for c in row[:maxcol]] for row in _csv.reader(text.splitlines())]
        raw_max = max((len(r) for r in _csv.reader(text.splitlines())), default=0)
        return [r for r in grid if any(not is_blank(v) for v in r)], raw_max
    if ext == ".xls":
        import xlrd
        wb = xlrd.open_workbook(path)
        sh = wb.sheet_by_name(sheet)
        raw_max = sh.ncols
        grid = []
        for ri in range(sh.nrows):
            row = []
            for ci in range(min(sh.ncols, maxcol)):
                cell = sh.cell(ri, ci)
                v = cell.value
                if cell.ctype == xlrd.XL_CELL_DATE:
                    try:
                        v = xlrd.xldate_as_datetime(v, wb.datemode)
                    except Exception:
                        pass
                elif cell.ctype == xlrd.XL_CELL_EMPTY:
                    v = None
                row.append(norm(v))
            grid.append(row)
        wb.release_resources()
        return grid, raw_max
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet]
    raw_max = ws.max_column or 1
    grid = [[norm(v) for v in r] for r in ws.iter_rows(values_only=True, max_col=min(raw_max, maxcol))]
    wb.close()
    return grid, raw_max


# 特殊 sheet 的读入参数：表头行固定、表头清洗、行过滤等（表头识别失败的兜底 + 去样本值）
_PROP_FILES = {
    "物业收费台账模板国耀公园半岛初始2026.12.10.xlsx",
    "物业收费台账模板国耀公园半岛初始2026.12.16.xlsx",
}


def sheet_override(fn, sheet):
    """按 (文件名, sheet) 取读入参数；物业收费台账的日期版本会变，按"文件名前缀+sheet"兜底匹配。"""
    if (fn, sheet) in SHEET_OVERRIDES:
        return SHEET_OVERRIDES[(fn, sheet)]
    if sheet == "分户信息" and (fn in _PROP_FILES or "物业收费" in fn):
        return dict(header_row=3, max_col=40)
    if sheet == "收费流水明细" and (fn in _PROP_FILES or "物业收费" in fn):
        return dict(row_filter=lambda r: not is_blank(r.get("收款事由")) and not is_blank(r.get("款项合计")))
    if sheet == "交付汇总" and (fn in _PROP_FILES or "物业收费" in fn):
        return dict(skip=True)
    return {}


SHEET_OVERRIDES = {
    # 物业收费台账（文件名带日期，会随版本变；见 sheet_override 兜底）
    ("物业收费台账模板国耀公园半岛初始2026.12.10.xlsx", "分户信息"): dict(header_row=3, max_col=40),
    ("物业收费台账模板国耀公园半岛初始2026.12.16.xlsx", "分户信息"): dict(header_row=3, max_col=40),
    ("【财务销售数据分析-2026.12.21】.xlsx", "看板数据"): dict(max_col=11),
    ("物业收费台账模板国耀公园半岛初始2026.12.10.xlsx", "收费流水明细"):
        dict(row_filter=lambda r: not is_blank(r.get("收款事由")) and not is_blank(r.get("款项合计"))),
    ("物业收费台账模板国耀公园半岛初始2026.12.16.xlsx", "收费流水明细"):
        dict(row_filter=lambda r: not is_blank(r.get("收款事由")) and not is_blank(r.get("款项合计"))),
    # 这份"交付汇总"是竖排跨表，整张读成单列文本意义不大，跳过
    ("物业收费台账模板国耀公园半岛初始2026.12.10.xlsx", "交付汇总"): dict(skip=True),
    ("物业收费台账模板国耀公园半岛初始2026.12.16.xlsx", "交付汇总"): dict(skip=True),
    # 交付总计：表头第 1 行是日期序列（被 Excel 存成数字），用固定表头并限定列
    ("【财务销售数据分析-2026.12.21】.xlsx", "交付总计"): dict(header_row=1, max_col=93),
}
SAME_SHEET_FILES = {"填表说明", "交付汇总"}


def _strip_header_value(cell):
    """两行表头里第二行其实混入了样本值（如 许可证编号_371522...），把"_样本值"剥掉。"""
    s = str(cell).strip()
    if "_" in s:
        head, tail = s.split("_", 1)
        if tail and any(ch.isdigit() for ch in tail):  # 后半段是数字/日期/编号，判为样本值
            return head
    return s


def detect_seg_header(seg):
    """对一个分段找表头行；返回 (hi, 是否两行表头) 或 (None, False)。"""
    lim = min(len(seg), 8)
    for i in range(lim):
        vals = [v for v in seg[i] if not is_blank(v)]
        if len(vals) < 2:
            continue
        n_text = sum(1 for v in vals if isinstance(v, str) and not re.match(r"^-?[\d.,%]+$", v.strip()))
        n_num = sum(1 for v in vals if is_num(v))
        if n_text < 2 or n_text < n_num:
            continue
        nxt = seg[i + 1] if i + 1 < len(seg) else ()
        nn = sum(1 for v in nxt if is_num(v))
        ne = len([v for v in nxt if not is_blank(v)])
        if nn >= 1 and nn >= 0.3 * max(1, ne):
            return i, False
        return i, True
    return None, False


def split_segments(grid):
    """按空行把整张表切成分段（一张 sheet 里可能有多张互不相干的小表）。"""
    segs, cur = [], []
    for r in grid:
        if any(not is_blank(v) for v in r):
            cur.append(r)
        elif cur:
            segs.append(cur)
            cur = []
    if cur:
        segs.append(cur)
    return segs


def parse_region(seg, forced_header_row=1, max_col=None):
    """把一个分段解析成 (cols, rows)（列表字典），解析失败返回 (None, None)。"""
    seg = [r[:max_col] if max_col else r for r in seg]
    if forced_header_row:
        if len(seg) < forced_header_row + 1:
            return None, None
        hi, two = forced_header_row - 1, False
    else:
        hi, two = detect_seg_header(seg)
    if hi is None:
        return None, None
    hdr_rows = [seg[hi]] + ([seg[hi + 1]] if two else [])
    if two:
        g = list(hdr_rows[0])
        last = None
        for j in range(len(g)):
            if is_blank(g[j]):
                g[j] = last
            else:
                last = g[j]
        hdr_rows[0] = g
        hdr_rows[1] = [_strip_header_value(x) if not is_blank(x) else x for x in hdr_rows[1]]
    width = max(len(r) for r in hdr_rows)
    header_names, seen = [], {}
    for j in range(width):
        parts = []
        for kh in range(len(hdr_rows)):
            v = hdr_rows[kh][j] if j < len(hdr_rows[kh]) else None
            if not is_blank(v):
                pv = _strip_header_value(v) if kh == 1 else str(v).strip()
                pv = re.sub(r"\s+", "", pv)
                if pv not in parts:
                    parts.append(pv)
        n = "_".join(parts) if parts else "列%d" % (j + 1)
        if n in seen:
            seen[n] += 1
            n = "%s_%d" % (n, seen[n])
        else:
            seen[n] = 1
        header_names.append(n)
    start = hi + (2 if two else 1)
    rows = []
    hset = set(header_names)
    for r in seg[start:]:
        if is_note_row(r):
            continue
        rr = list(r) + [None] * (width - len(r))
        vals = clean_row(rr[:width])
        if not keep_row(vals, hset):
            continue
        rows.append({header_names[j]: vals[j] for j in range(width)})
    if not rows:
        return None, None
    # 所有列名都被判为 列N（表头失败）时，退化为把首行当表头再读一次
    if all(re.match(r"^列\d+$", c) for c in header_names):
        return None, None
    cols = [c for c in header_names if any(not is_blank(x.get(c)) for x in rows)]
    if not cols:
        return None, None
    return cols, rows


def sanitize_title(t):
    s = re.sub(r"[^0-9A-Za-z\u4e00-\u9fff]+", "_", str(t)).strip("_")
    return s[:12] or "段"


def _seg_title(cols):
    """从分段表头里拼一个短标题，作表名后缀（用前 2 个列名区分，便于区分同楼号的不同表）。"""
    parts = [sanitize_title(c) for c in cols[:2] if c]
    return "_".join(parts)[:14] or "段"


def load_sheet_generic(conn, meta, path, fn, sheet, name):
    try:
        grid, raw_max = read_grid(path, sheet)
    except Exception as e:
        print("  !! 读取失败", fn, sheet, e)
        return
    if not grid:
        return
    ov = sheet_override(fn, sheet)
    if ov.get("skip"):
        return
    max_col = ov.get("max_col")
    if max_col:
        grid = [r[:max_col] for r in grid]
    # 若整张表是"分段小表"（一个 sheet 里拼了多张互不相关的小表），按空行切开分别读
    segs = split_segments(grid)
    multi = len(segs) >= 4 and all(len(s) <= 60 for s in segs[:3])
    if multi and not ov.get("header_row"):
        for si, seg in enumerate(segs, 1):
            cols, rows = parse_region(seg, forced_header_row=0, max_col=max_col)
            if not cols or not rows:
                continue
            tname = "%s_%s" % (name, _seg_title(cols)) if si > 1 else name
            k = 2
            while table_exists(conn, tname):  # 同表头分段撞名时加序号
                tname = "%s_%s_%d" % (name, _seg_title(cols), k)
                k += 1
            add_table(conn, meta, tname, cols, rows,
                      "%s · %s（第 %d 段）" % (os.path.splitext(fn)[0], sheet, si))
            print("    ↑ 分段 %d：%d 行，表名 %s" % (si, len(rows), tname))
        return
    # 单段：常规读入（支持覆盖表头行）
    forced = ov.get("header_row")
    cols, rows = parse_region(grid, forced_header_row=forced or 0, max_col=max_col)
    if cols is None:
        # 没有可识别表头：按单列文本表读入
        rows = [{"内容": r[0]} for r in grid if r and not is_blank(r[0])]
        cols = ["内容"]
    hset = set(cols)
    # 自定义过滤条件
    fr = ov.get("row_filter") or ROW_FILTERS.get((fn, sheet))
    if fr:
        rows = [r for r in rows if fr(r)]
    if not rows:
        print("%-34s 跳过（无数据）" % name)
        return
    # 列名兜底：把连续的 列N 换成"列N"（已有），保证至少能读
    cols = [c for c in cols if any(not is_blank(r.get(c)) for r in rows)]
    if not cols:
        return
    warn = None
    if raw_max > 200:
        warn = "原表宽 %d 列，这里只读前 200 列" % raw_max
    add_table(conn, meta, name, cols, rows,
              DESC_EXTRA.get(name) or ("%s · %s" % (os.path.splitext(fn)[0], sheet)), warn=warn)


def load_cash(conn, meta, fn=None):
    path = os.path.join(BASE, fn or CASH_FILE)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    cols = ["来源表", "日报日期", "公司", "账户种类", "银行账户", "上日资金余额(万元)", "收入(万元)", "支出(万元)", "本日资金余额(万元)", "备注（主要事项描述）"]
    rows = []
    # 同日多版本（如 资金日报明细10.29 与 资金日报明细10.29 (2)）→ 只保留最新版本（带 (2) 的优先）
    ver = {}
    for ws in wb.worksheets:
        m = re.search(r"(\d{1,2})\.(\d{1,2})", ws.title)
        day = "2026-%02d-%02d" % (int(m.group(1)), int(m.group(2))) if m else ws.title
        has2 = "(2)" in ws.title
        ver.setdefault(day, []).append((has2, ws.title, ws))
    sheets_pick = []
    dup_days = []
    for day, lst in ver.items():
        lst.sort(key=lambda x: x[0], reverse=True)  # (2) 排前面
        if len(lst) > 1:
            dup_days.append((day, [x[1] for x in lst]))
        sheets_pick.append((day, lst[0][2]))
    for day, ws in sorted(sheets_pick, key=lambda x: x[0]):
        grid = []
        for r in ws.iter_rows(values_only=True, max_col=10):
            grid.append([norm(v) for v in r])
        # 找表头行（含“公司”的那行）
        hi = None
        for i, r in enumerate(grid[:8]):
            if any(isinstance(v, str) and v.strip() == "公司" for v in r):
                hi = i
                break
        if hi is None:
            continue
        hdr = [str(v).strip() if not is_blank(v) else "" for v in grid[hi]]
        idx = {}
        for j, h in enumerate(hdr):
            if h and h not in idx:
                idx[h] = j
        need = ["公司", "账户种类", "银行账户", "上日资金余额", "收入", "支出", "本日资金余额", "备注（主要事项描述）"]
        last_comp = None
        for r in grid[hi + 1:]:
            comp = r[idx["公司"]] if "公司" in idx and idx["公司"] < len(r) else None
            kind = r[idx["账户种类"]] if "账户种类" in idx and idx["账户种类"] < len(r) else None
            if is_blank(comp):
                comp = last_comp  # 合并单元格：向下沿用上一个公司
            else:
                last_comp = comp
            if is_blank(comp) or str(comp).strip() in ("公司", "合计", "小计", "总计") or any(k in str(comp) for k in ("小计", "合计", "总计")):
                continue
            if not is_blank(kind) and any(k in str(kind) for k in ("小计", "合计", "总计")):
                continue
            rec = {"来源表": ws.title, "日报日期": day, "公司": comp}
            ren = {"上日资金余额": "上日资金余额(万元)", "收入": "收入(万元)", "支出": "支出(万元)", "本日资金余额": "本日资金余额(万元)"}
            for k in need[1:]:
                j = idx.get(k)
                rec[ren.get(k, k)] = clean_cell(r[j]) if (j is not None and j < len(r)) else None
            if all(is_blank(v) for k, v in rec.items() if k not in ("来源表", "日报日期", "公司")):
                continue
            rows.append(rec)
    wb.close()
    if dup_days:
        print("  资金日报同日多版本已去重:", dup_days)
    add_table(conn, meta, "cash_daily", cols, rows,
              "【资金明细表】2026.12.23 · 全部资金日报合并（单位：万元）。注意：每个日报日期是当天快照，问某期资金余额应取该期最后一天的 本日资金余额 按公司/账户汇总，切勿跨日相加。⚠ 同日多版本 sheet（如 10.29 与 10.29 (2)）已去重，只保留最新一版",
              notes={"日报日期": "日报所属日期（由 sheet 名推出，2026 年）",
                     "上日资金余额(万元)": "万元", "收入(万元)": "当日收入，万元", "支出(万元)": "当日支出，万元",
                     "本日资金余额(万元)": "万元", "公司": "佰信管理/佰信生活/亿力市政/中博/现金 等",
                     "来源表": "原 sheet 名（同日多版本已去重，只留最新一版）"})
    if dup_days:
        for t in meta:
            if t["table"] == "cash_daily":
                t["desc"] += "　｜ 已去重的同日多版本：" + "、".join("%s(%d版)" % (d, len(n)) for d, n in dup_days)


def load_all(conn, meta):
    files = []
    for fn in sorted(os.listdir(BASE)):
        low = fn.lower()
        if not (low.endswith(".xlsx") or low.endswith(".xls") or low.endswith(".csv")) or fn.startswith("~$") or fn.startswith("."):
            continue
        files.append(fn)
    # 同一关键字有多个文件（旧版本没删）时只读最新的一份，避免重复入库
    newest = {}
    for fn in files:
        k = fkey(fn)
        prev = newest.get(k)
        if prev is None or os.path.getmtime(os.path.join(BASE, fn)) > os.path.getmtime(os.path.join(BASE, prev)):
            newest[k] = fn
    for k, fn in newest.items():
        skipped = [f for f in files if fkey(f) == k and f != fn]
        if skipped:
            print("  .. 关键字「%s」有多个文件，通用读入只取最新：%s（忽略：%s）" % (k, fn, "、".join(skipped)))

    for fn in files:
        if newest.get(fkey(fn)) != fn:
            continue
        low = fn.lower()
        if fkey(fn) == fkey(CASH_FILE):
            load_cash(conn, meta, fn)
            continue
        if fn.startswith("~$"):
            continue
        path = os.path.join(BASE, fn)
        for sheet in read_sheets(path):
            if (fkey(fn), sheet) in CURATED:
                continue
            generic_sheet = re.match(r"^Sheet\d*$", str(sheet), re.I) is not None
            base = "x_" + san(os.path.splitext(fn)[0] if (low.endswith(".csv") or generic_sheet) else sheet)
            name, k = base, 2
            while table_exists(conn, name):
                name = "%s_v%d" % (base, k)
                k += 1
            if (fkey(fn), sheet) in EXTRA_NOTE:
                grid, _ = read_grid(path, sheet)
                cols = ["内容"]
                if sheet == "付款合同汇总表":
                    rows = [{"内容": "本表为空模板：合同编号有占位，但合同额全为 0、对方单位均为“-”。成本合同/付款请用 pay_detail（逐笔付款）或 v_pay_by_party（按收款方汇总）。"}]
                else:
                    rows = [{"内容": r[0]} for r in grid if r and not is_blank(r[0])]
                add_table(conn, meta, name, cols, rows, "%s · %s" % (os.path.splitext(fn)[0], sheet),
                          warn=EXTRA_NOTE[(fkey(fn), sheet)])
            else:
                try:
                    load_sheet_generic(conn, meta, path, fn, sheet, name)
                except Exception as e:
                    print("  !! 读取失败", fn, sheet, e)
