# -*- coding: utf-8 -*-
"""台账问答助手：本地网页 + 只读 SQLite + 大模型生成查询。
只监听 127.0.0.1；只执行 SELECT；原 xlsx 不动。
"""
import contextlib, glob, io, json, os, re, sqlite3, subprocess, sys, threading, time, urllib.request, urllib.error
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

DIR = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(DIR, "data", "ledger.db")
SCHEMA_PATH = os.path.join(DIR, "schema.json")
SCHEMA = json.load(open(SCHEMA_PATH, encoding="utf-8"))
SRC_DIR = r"C:\Users\Administrator\Desktop\【主要台账】"
LOCK = threading.RLock()          # 查库与重建互斥
STATE = {"version": 0, "updated": time.time(), "building": False, "pushing": False, "last_error": None, "model": ""}
ENV_FILE = r"C:\Users\Administrator\AppData\Local\hermes\.env"
PORT = 8765

def load_env():
    env = {}
    # 先读 Hermes 的 .env，再用项目目录的 .env 覆盖（本机版自己的 key 放这里，不动 Hermes）
    for path in (ENV_FILE, os.path.join(DIR, ".env")):
        try:
            for line in open(path, encoding="utf-8"):
                if "=" in line and not line.strip().startswith("#"):
                    k, v = line.split("=", 1)
                    env[k.strip()] = v.strip().strip('"').strip("'")
        except OSError:
            pass
    return env

ENV = load_env()
LLMS = [
    dict(name="deepseek", url="https://api.deepseek.com/chat/completions", model="deepseek-flash", key=ENV.get("DEEPSEEK_API_KEY", "")),   # 固定用 flash，勿改成 pro
    dict(name="agnes", url="https://api.agnes-ai.cn/v1/chat/completions", model="agnes-3.0-flash", key=ENV.get("AGNES_API_KEY", "")),
]

def build_schema_text():
    out = []
    for t in SCHEMA:
        out.append("### 表 %s —— %s（%d 行）" % (t["table"], t["desc"], t["n"]))
        if t["table"].startswith(("x_", "cash_")) and len(t["cols"]) > 18:
            out.append("  cols: " + " | ".join(t["cols"]))
            notes = t.get("notes") or {}
            if notes:
                out.append("  notes: " + " ; ".join("%s=%s" % (k, v) for k, v in notes.items()))
            continue
        for c in t["cols"]:
            note = t.get("notes", {}).get(c, "")
            sm = t.get("samples", {}).get(c)
            extra = ""
            if sm:
                extra += " 例:" + "/".join(str(x) for x in sm[:6])
            if note:
                extra += " ;" + note
            out.append("  - %s%s" % (c, extra))
    return "\n".join(out)

SCHEMA_TEXT = build_schema_text()

SYS_GEN_HEAD = """你是"国耀·公园半岛"项目台账的数据分析助手。把用户的中文问题翻译成一条 SQLite 查询语句（SQLite 语法）。

规则：
1. 只能生成一条 SELECT（或 WITH ... SELECT）语句，禁止任何写操作、PRAGMA、ATTACH。
2. 表名、列名必须严格使用下面给出的原名，用双引号包起来，例如 SELECT SUM("总合同价款") FROM "contracts"。
3. 金额单位都是元；百分比列（去化率、回款率、整体税负率）是 0-1 的小数。
4. 拿不准口径时，选最贴近字面的口径，并在 note 里说明你的假设。
5. 明细类问题加 ORDER BY 与 LIMIT 50；汇总类问题用 GROUP BY，不要 LIMIT。
6. 如果问题与这些台账无关，或无法用这些表回答，sql 返回 null，并在 note 说明原因。
6.1 问“总共/一共多少个（套）/总量/总数”时，要区分“总量”和“已发生”：先用 kpi（指标/数值/单位/口径说明）或 sell_through（去化率统计表，含 车位 行总套数），不要拿只含已签约/已发生的明细表当总数（如 parking 只有已签约车位合同 234 行，车位总数是 439 个；contracts 只有已签住宅合同）。回答里写清 “总数/已签约/未售” 三个口径的数字。
6.2 口径钉死（不要再混用）：
  - 住宅总套数 = 398（sell_through 各住宅楼栋总套数合计，不含车位/商业/储藏室），已签约 = 321，未售 = 77。
  - contracts 只有已签约住宅（总合同价款>0 的行数=321）；统计住宅合同/已签约用 WHERE "总合同价款">0 或 COUNT 全表（已剔除占位行，共 398 行）。不要再拿 contracts 行数当“总套数”。
  - 车位总数 = 439（sell_through 车位行总套数），已签约 = 234（parking / sell_through 已签约套数），未售 = 205。
  - 两个口径不确定时先查 v_kpi_check（口径自检表），它把同一指标的多条路径并排列出。
6.3 关联口径（最容易错）：
  - 车位回款/全款：parking 与 sales_daily 关联必须用 parking.车位号 = sales_daily.房号（车位款行的房号存的是"车位号"如 B081，不是对应房号）。禁止 parking.对应房号 = sales_daily.房号。
  - 车位对账/全款户数 → 直接用视图 v_parking_recon（车位号、对应房号、姓名、签约价、已收车位款、差额、是否全款），不要自己手写关联。
  - 住宅房款对账 → v_house_recon（合同价、已收房款、未收、回款率）。
  - 【车位欠款】口径 = 车位签约金额 − 能顶车位款（不是减已交车位款！）。逐楼栋直接查 "x_看板数据_楼号_车位欠款_万元"（车位欠款(万元)、签约金额(万元)、能顶车位款(万元)）；逐户查 "x_看板数据_楼号_房号"（"欠款(万元)" = 已选车位价格 − 能顶车位款，另有 能顶车位款(万元)、已交车位款(万元)）。车位欠款合计约 50 万元（10 户欠款、4 户为负冲抵）；逐户一个车位一个车位地看，就是 x_看板数据_楼号_房号 欠款(万元)>0 的那 10 户。x_房款 里 楼号='车位' 的"未收金额"是签约−已收，不是车位欠款口径，别混用。
  - 【⚠ 别用 v_parking_recon 查"车位欠款"】：v_parking_recon 的 差额/是否全款 是"已收车位款 vs 签约价"（签约−已收，未全款 27 个），那是【回款/全款】口径，不是【车位欠款】口径。问"车位欠款/欠车位款的有谁/多少钱"一律用 x_看板数据_楼号_房号（欠款(万元)）或 x_看板数据_楼号_车位欠款_万元，不要用 v_parking_recon 的 差额<0。
  - 【车位欠款只认这三处】：①楼栋汇总 "x_看板数据_楼号_车位欠款_万元" 的 "车位欠款(万元)"；②逐户 "x_看板数据_楼号_房号" 的 "欠款(万元)"（=已选车位价格−能顶车位款）；③kpi 里的"车位欠款合计(万元)"/"车位欠款户数"。其它表（x_欠款分析_*、x_房款 的车位未收金额）都不要拿来算车位欠款。
  - 【x_欠款分析_序号_楼号】是车位欠款明细的旧副本（14 行：10 户欠款 + 4 户负数），但列名"车位欠款/已选车位价格/能顶车位款"的单位是【万元】——不要 SUM("车位欠款") 当元（50 是 50 万元），也别把它当"签约金额"。要车位欠款金额：SUM("车位欠款(万元)") FROM x_看板数据_楼号_车位欠款_万元 或 SUM("欠款(万元)") FROM x_看板数据_楼号_房号 WHERE 欠款(万元)>0（10 户 68 万元；净额 50 万元）。
6.4 日期口径注意：
  - sales_daily 的 2026-09-30 集中登记历史累计收款（批量导入日），不等于实际收款日。
  - parking 的签订日期集中在 2026-12-12（224/234 条是占位/批量登记日），"某月签约多少车位"不可把签订日期当实际签约日；要回答时须说明此口径。
  - 2026-12 当月收款、当月入库税金是新数据，正常按日期筛。
7. 只输出 JSON：{"sql": "...", "note": "..."}，不要输出其它文字。追问（"那 3 号楼呢""那车位呢"）务必沿用上一轮 note 里的口径。

选表提示（重要）：
- "某月缴了什么税/缴了多少税/税负" → 优先用 tax_monthly（月份=202611 这类，已剔除合计行）；要逐笔完税凭证或按税种看所属期才用 tax_cert_detail（它按入库日期）。
- 季度收入与税负 → tax_quarter（时间="2025年1季度"）。
- 房号/客户/楼栋的签约面积、单价、合同额、房差 → contracts；车位合同 → parking；收款流水（谁交了多少钱、凭证号）→ sales_daily；车位对账 → v_parking_recon；住宅对账 → v_house_recon。
- 成本付款/哪家单位收款最多 → v_pay_by_party（按收款方汇总视图）或 pay_detail（逐笔付款、成本科目、凭证号）；原"付款合同汇总表"是空模板，已不导入。
- 房票结算 → fangpiao；分楼栋去化率/未售货值 → sell_through（含 “车位” 行：总套数 439、已签约 234、未售 205）。
- 总量速查 → kpi（住宅总套数/已签约/未售/金额、车位总数/已签约/未售/金额、房款已收/未收等，每行都有单位与口径说明）；口径自检 → v_kpi_check。
- 收入、成本、税金、日期都存的是文本或数值，聚合时注意 SUM("金额") 会忽略空值。
- 以 x_ 开头的是原表里其余 sheet 自动读入的表（列名可能两段式，如 "契税_不含滞纳金"、"主房预售合同_预售总价"；"列8" 这类是原表空列）；cash_daily 是资金日报合并（单位：万元，含 公司/账户/余额/收支；同日多版本已去重）。
- 【按户收款 / 按户欠款】问“某户收款情况 / 某某交了多少 / 还欠多少 / 欠不欠款” → 首选用 "x_各月收款汇总"（【财务销售数据分析】的「各月收款汇总」页，财务口径、一户一行）：WHERE "客户姓名" LIKE '%姓名%' 或 "房号"='1-1-302'，取 "合同总价"、"累计"（已收）、"到款率"/"回款率"（0-1）、"账面房款合计"、"房票"，需要看逐月就选 2024-01-01 起的月份列（每月收款，元）；欠款 = "合同总价" − "累计"。注意同房号可能有两行（合同总价为空、累计为负的是内部调整行，要说明或排除）。不要用 sales_daily 逐笔相加当主口径（可作佐证）。
- 常用补充：每户房款与未收金额 → x_房款（未收金额、累计收款、到款比率）；按月签约 → x_看板数据（月份/签约套数/金额万元）；按入库月份的税种金额 → x_月度缴纳；按户按月的账面收款 → x_各月收款汇总；物业分户 → x_分户信息（房号、客户姓名、物业费等）；收费流水 → x_收费流水明细（收款事由非空才是有效行）。
- 原表被拆成多段的小表已分表命名（如 x_看板数据_楼号_总套数、x_看板数据_类型_楼号_车位号），按表名找对应的那张。
- 施工许可证面积 → x_五_施工（x_五_施工 有两张证；x_五_施工证附表 是按楼栋的明细，已剔除小计行）。

可用表结构：
"""
SYS_GEN = SYS_GEN_HEAD + SCHEMA_TEXT

SYS_ANS = """你是"国耀·公园半岛"项目台账的分析助手。根据已经执行成功的查询结果回答用户问题。

要求：
- 数字必须来自查询结果，不要自己推算/编造；金额写成带千分位的元（大额可同时换算万元）。
- 先给结论，再给依据（用了哪张表、什么条件、多少条记录）；如结果为空，明确说明"没有查到"，并提示可能的条件问题。
- 如果查询只返回了部分行（提示"仅显示前 N 行"），请说明汇总依据的是全部行还是部分行。
- 用中文，简洁，不超过 6 行。
- 只输出 JSON：{"answer": "回答正文", "followups": ["可能的追问1", "追问2"]}"""

def llm(messages, json_mode=True):
    last = None
    for cfg in LLMS:
        if not cfg["key"]:
            continue
        body = {"model": cfg["model"], "messages": messages, "temperature": 0.1}
        if json_mode:
            body["response_format"] = {"type": "json_object"}
        req = urllib.request.Request(cfg["url"], data=json.dumps(body).encode("utf-8"),
                                     headers={"Content-Type": "application/json",
                                              "Authorization": "Bearer " + cfg["key"]})
        try:
            r = urllib.request.urlopen(req, timeout=120)
            d = json.loads(r.read().decode("utf-8"))
            STATE["model"] = cfg["model"]   # 记住实际成功调用的模型（deepseek 挂了回退 agnes 时页面能显示对）
            return d["choices"][0]["message"]["content"], cfg["name"]
        except Exception as e:
            last = "%s: %s" % (cfg["name"], e)
            continue
    raise RuntimeError("模型调用失败：" + str(last))

def parse_json(txt):
    txt = txt.strip()
    txt = re.sub(r"^```(?:json)?|```$", "", txt, flags=re.M).strip()
    try:
        d = json.loads(txt)
    except Exception:
        m = re.search(r"\{.*\}", txt, re.S)
        if m:
            d = json.loads(m.group(0))
        else:
            raise
    # 模型偶尔把整个 {"answer": ...} 又包进 "answer" 字符串里，展开一层
    if isinstance(d, dict):
        a = d.get("answer")
        if isinstance(a, str) and a.lstrip().startswith("{"):
            try:
                inner = json.loads(a)
                if isinstance(inner, dict) and "answer" in inner:
                    if not d.get("followups") and inner.get("followups"):
                        d["followups"] = inner["followups"]
                    d["answer"] = inner["answer"]
            except Exception:
                pass
    return d

# 只列真正的写/管理关键字（replace 是合法字符串函数，不在此列：它是只读的）
BAD = re.compile(r"\b(insert|update|delete|drop|alter|create|attach|detach|pragma|vacuum|reindex|trigger)\b", re.I)
# 只检查"真实 SQL 语句"里的关键字：先把字符串字面量和引用标识符("...")、标识符(反引号/方括号)
# 剥掉，避免把 收款事由='房款'、列名 "更新日期" 之类的正常内容误判成写操作。
_STR_RE = re.compile(r"'(?:[^']|'')*'")
_DQ_RE = re.compile(r'"(?:[^"]|"")*"')
_BQ_RE = re.compile(r"`[^`]*`|\[[^\]]*\]")
_SQL_COMMENT_RE = re.compile(r"--[^\n]*|/\*.*?\*/", re.S)


def safe_sql(sql):
    s = (sql or "").strip().rstrip(";").strip()
    if not s:
        return None, "空语句"
    if ";" in s:
        return None, "包含多个语句"
    if not re.match(r"^(select|with)\b", s, re.I):
        return None, "只允许 SELECT 查询"
    # 用于关键字扫描的"骨架"：去掉注释、字符串、双引号标识符
    core = _SQL_COMMENT_RE.sub(" ", s)
    core = _STR_RE.sub("'' ", core)
    core = _DQ_RE.sub('"" ', core)
    core = _BQ_RE.sub("``", core)
    if BAD.search(core):
        return None, "包含被禁止的关键字"
    # 只允许白名单函数（防止 load_extension、readfile、writefile 等）
    for fn in re.findall(r"\b([A-Za-z_][A-Za-z0-9_]*)\s*\(", core):
        if fn.lower() not in ALLOWED_FUNCS:
            return None, "使用了不允许的函数：%s" % fn
    return s, None


ALLOWED_FUNCS = {
    # 聚合/窗口
    "count", "sum", "avg", "min", "max", "total", "group_concat", "row_number", "rank",
    "dense_rank", "ntile", "lag", "lead", "first_value", "last_value", "percent_rank",
    "cume_dist", "json_group_array", "json_group_object",
    # 字符串
    "length", "lower", "upper", "substr", "substring", "trim", "ltrim", "rtrim", "replace",
    "instr", "printf", "format", "char", "unicode", "hex", "quote", "concat", "concat_ws",
    "left", "right", "reverse", "lpad", "rpad", "soundex",
    # 数值
    "abs", "round", "ceil", "ceiling", "floor", "trunc", "pow", "power", "sqrt", "mod",
    "sign", "log", "log10", "exp", "random", "zeroblob",
    # 日期
    "date", "time", "datetime", "julianday", "strftime", "unixepoch", "timediff",
    # 条件/空值/类型
    "ifnull", "coalesce", "nullif", "typeof", "iif", "if", "glob", "like", "instr",
    "cast", "changes", "last_insert_rowid", "total_changes",
    # 正则（若有加载）
    "regexp",
    # 其他
    "json", "json_extract", "json_array", "json_object", "json_valid", "json_type",
    "json_length", "json_each", "json_tree", "json_set", "json_remove", "json_quote",
    "json_patch", "json_insert", "json_replace", "json_group_array", "json_group_object",
    "rowid", "true", "false", "null", "not", "and", "or", "exists", "in", "case", "when",
    "values", "select", "from", "where", "with", "recursive", "as", "over", "partition",
    "order", "by", "group", "having", "limit", "offset", "union", "all", "distinct", "join",
    "left", "inner", "cross", "on", "using", "asc", "desc", "is", "like", "glob", "between",
}

def run_sql(sql, maxrows=200):
    with LOCK:
        conn = sqlite3.connect("file:%s?mode=ro" % DB.replace("\\", "/"), uri=True)
        try:
            cur = conn.execute(sql)
            cols = [d[0] for d in (cur.description or [])]
            rows = cur.fetchmany(maxrows + 1)
            truncated = len(rows) > maxrows
            rows = rows[:maxrows]
            return dict(columns=cols, rows=[list(r) for r in rows], truncated=truncated)
        finally:
            conn.close()


def current_model():
    """当前真正可用的模型名（优先看过最近一次成功调用的模型，否则按 LLMS 顺序取第一个有 key 的）。"""
    if STATE.get("model"):
        return STATE["model"]
    for cfg in LLMS:
        if cfg["key"]:
            return cfg["model"]
    return LLMS[0]["model"]


def file_sig():
    items = []
    for ext in ("*.xlsx", "*.xls", "*.csv"):
        items += glob.glob(os.path.join(SRC_DIR, ext))
    items = sorted(p for p in items if not os.path.basename(p).startswith(("~$", ".")))
    return tuple((os.path.basename(p), int(os.path.getmtime(p)), os.path.getsize(p)) for p in items)


def rebuild():
    """把 xlsx 重新读成新版本库（ledger_vN.db）；成功后切换指针并刷新内存中的表结构说明。
    不覆盖正在读的库文件，避免 Windows 下文件被占用导致替换失败。"""
    global SCHEMA_TEXT, SYS_GEN, DB, SCHEMA_PATH
    if STATE.get("building"):
        return
    STATE["building"] = True
    nxt = STATE["version"] + 1
    stamp = time.strftime("%H%M%S")
    tmp = os.path.join(DIR, "data", "ledger_v%d_%s.db" % (nxt, stamp))
    sch = os.path.join(DIR, "schema_v%d_%s.json" % (nxt, stamp))
    old = (DB, SCHEMA_PATH)
    buf = io.StringIO()
    try:
        import importlib
        import build_db, build_generic
        importlib.reload(build_generic)
        importlib.reload(build_db)
        with contextlib.redirect_stdout(buf):
            build_db.main(tmp, sch)
        with LOCK:
            DB, SCHEMA_PATH = tmp, sch
            SCHEMA.clear()
            SCHEMA.extend(json.load(open(sch, encoding="utf-8")))
            SCHEMA_TEXT = build_schema_text()
            SYS_GEN = SYS_GEN_HEAD + SCHEMA_TEXT
        STATE["version"] += 1
        STATE["updated"] = time.time()
        STATE["last_error"] = None
        with open(os.path.join(DIR, "logs", "rebuild.log"), "a", encoding="utf-8") as f:
            f.write("[%s] 重建成功 v%s\n" % (time.strftime("%Y-%m-%d %H:%M:%S"), STATE["version"]))
    except Exception as e:
        STATE["last_error"] = str(e)
        DB, SCHEMA_PATH = old
        with open(os.path.join(DIR, "logs", "rebuild.log"), "a", encoding="utf-8") as f:
            f.write("[%s] 重建失败：%r\n" % (time.strftime("%Y-%m-%d %H:%M:%S"), e))
        for p in (tmp, sch):
            try:
                if os.path.exists(p):
                    os.remove(p)
            except OSError:
                pass
    else:
        # 清理历史版本文件（正在被读的可留着，下次再删）
        for p in old:
            if p and os.path.basename(p) not in ("ledger.db", "schema.json"):
                try:
                    os.remove(p)
                except OSError:
                    pass
        for pat in ("data/ledger_v*.db", "schema_v*.json"):
            for p in glob.glob(os.path.join(DIR, pat)):
                if p not in (DB, SCHEMA_PATH):
                    try:
                        os.remove(p)
                    except OSError:
                        pass
        # 本机库更新后，后台把同一份快照同步到 docs/ 并推 GitHub（在线版「刷新数据」才拿得到新数据）
        threading.Thread(target=push_online, daemon=True).start()
    finally:
        STATE["building"] = False


def push_online():
    """本机重建成功后，把最新库同步进 docs/ 并推到 GitHub——在线版「刷新数据」才拿得到新快照。
    失败只写 logs/auto_sync.log，不影响本机使用；docs/ 无变化时跳过提交。"""
    if STATE.get("pushing"):
        return
    STATE["pushing"] = True
    logp = os.path.join(DIR, "logs", "auto_sync.log")

    def log(msg):
        try:
            with open(logp, "a", encoding="utf-8") as f:
                f.write("[%s] %s\n" % (time.strftime("%Y-%m-%d %H:%M:%S"), msg))
        except OSError:
            pass

    env = dict(os.environ, GIT_TERMINAL_PROMPT="0")
    kw = dict(cwd=DIR, capture_output=True, text=True, encoding="utf-8", errors="replace",
              stdin=subprocess.DEVNULL, env=env)
    try:
        r = subprocess.run([sys.executable, os.path.join(DIR, "sync_docs.py")], timeout=900, **kw)
        log("sync_docs rc=%s %s" % (r.returncode, ((r.stdout or "") + (r.stderr or "")).strip().replace("\n", " | ")[:400]))
        if r.returncode != 0:
            return
        st = subprocess.run(["git", "status", "--porcelain", "docs"], **kw)
        if not (st.stdout or "").strip():
            log("docs 无变化，跳过提交")
            return
        for args in (["git", "add", "docs"],
                     ["git", "commit", "-m", "自动同步在线版数据 %s" % time.strftime("%Y-%m-%d %H:%M")]):
            p = subprocess.run(args, **kw)
            if p.returncode != 0:
                log("%s 失败：%s" % (" ".join(args[:2]), ((p.stderr or "") + (p.stdout or ""))[:300]))
                return
        for i in range(3):
            p = subprocess.run(["git", "push", "origin", "main"], **kw)
            if p.returncode == 0:
                log("已推送 GitHub（在线版可刷新到最新）")
                return
            log("push 第 %d 次失败：%s" % (i + 1, ((p.stderr or "") + (p.stdout or ""))[:200]))
            time.sleep(15)
    except Exception as e:
        log("异常：%r" % (e,))
    finally:
        STATE["pushing"] = False


def watcher(interval=8):
    """每 8 秒看一次 桌面\\主要台账 下所有 xlsx/xls/csv 的修改时间；有变化就重建（编辑保存中可能失败，下次再试）。"""
    last = file_sig()
    while True:
        time.sleep(interval)
        try:
            cur = file_sig()
            if cur != last and not STATE.get("building"):
                rebuild()
                if STATE.get("last_error") is None:
                    last = cur
        except Exception:
            pass

def ask(question, history):
    t0 = time.time()
    msgs = [{"role": "system", "content": SYS_GEN}]
    for h in (history or [])[-3:]:
        msgs.append({"role": "user", "content": "上一轮问题：" + h.get("q", "")})
        if h.get("sql"):
            # 追问要沿用上一轮口径：把上一轮的 note（口径说明）和 SQL 一起带上，不要只写"已执行"
            msgs.append({"role": "assistant", "content": json.dumps(
                {"sql": h["sql"], "note": h.get("note") or ""}, ensure_ascii=False)})
    msgs.append({"role": "user", "content": question})
    gen_txt, model = llm(msgs)
    gen = parse_json(gen_txt)
    sql = gen.get("sql")
    if not sql:
        return dict(answer=gen.get("note") or "这个问题我没法用现有台账回答。", sql=None, columns=[], rows=[],
                    truncated=False, note=gen.get("note"), model=model, elapsed=round(time.time() - t0, 1), followups=[])
    clean, err = safe_sql(sql)
    if err:
        return dict(answer="生成的查询被安全规则拦截：%s" % err, sql=sql, columns=[], rows=[], truncated=False,
                    model=model, elapsed=round(time.time() - t0, 1), followups=[])
    # 执行；失败时把错误回给模型重写一次
    res = err = None
    try:
        res = run_sql(clean)
        if " LIMIT " not in clean.upper():
            pass
    except Exception as e:
        err = str(e)
    if err:
        msgs2 = msgs + [{"role": "assistant", "content": gen_txt},
                        {"role": "user", "content": "上面 SQL 执行报错：%s。请修正后重新输出 JSON。" % err}]
        try:
            gen2 = parse_json(llm(msgs2)[0])
            clean2, e2 = safe_sql(gen2.get("sql"))
            if clean2:
                res = run_sql(clean2)
                clean, sql = clean2, clean2
                gen = gen2
        except Exception:
            pass
    if res is None:
        return dict(answer="查询执行失败：%s" % (err or "未知错误"), sql=sql, columns=[], rows=[], truncated=False,
                    model=model, elapsed=round(time.time() - t0, 1), followups=[])

    # 让模型基于结果作答
    preview = res["rows"][:60]
    payload = json.dumps({"问题": question, "sql": clean, "列": res["columns"],
                          "行数(显示)": len(res["rows"]), "是否截断": res["truncated"], "数据": preview},
                         ensure_ascii=False, default=str)
    ans_txt, _ = llm([{"role": "system", "content": SYS_ANS},
                      {"role": "user", "content": payload}])
    try:
        ans = parse_json(ans_txt)
    except Exception:
        ans = {"answer": ans_txt.strip()[:1200], "followups": []}
    return dict(answer=ans.get("answer", ""), followups=ans.get("followups", []) or [], sql=clean,
                columns=res["columns"], rows=res["rows"], truncated=res["truncated"],
                note=gen.get("note"), model=model, elapsed=round(time.time() - t0, 1),
                checkup=checkup_for(clean))


# 口径自检：当 SQL 命中了容易口径混用的指标时，把 v_kpi_check 的"多路径对照"一并返回，
# 让用户在页面上直接看到 398/321、439/234 等并列数字，确认模型没选错口径。
CHECK_TRIGGERS = [
    (r"住宅总套数|住宅已签约|住宅合同|contracts|kpi", ("住宅总套数", "住宅已签约套数", "住宅合同行数", "住宅合同全部行")),
    (r"车位|parking|v_parking", ("车位总数", "车位已签约", "车位合同行数", "车位全款个数", "车位未全款个数", "车位欠款")),
    (r"未收|欠款|v_house_recon|x_房款", ("未收房款合计", "住宅未收房款", "车位未收款项")),
    (r"v_parking_recon", ("车位全款个数", "车位未全款个数")),
]


def checkup_for(sql):
    s = sql or ""
    want = []
    for pat, keys in CHECK_TRIGGERS:
        if re.search(pat, s):
            for k in keys:
                if k not in want:
                    want.append(k)
    if not want:
        return []
    try:
        r = run_sql('SELECT "指标","数值","单位","口径" FROM v_kpi_check', maxrows=200)
        rows = [row for row in r["rows"] if any(k in str(row[0]) for k in want)]
        return rows
    except Exception:
        return []

class Server(ThreadingHTTPServer):
    allow_reuse_address = False   # 端口被占时直接报错，避免两个实例同时监听


class H(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _send(self, code, body, ctype="application/json; charset=utf-8"):
        b = body.encode("utf-8") if isinstance(body, str) else body
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(b)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(b)

    def do_GET(self):
        if self.path in ("/", "/index.html"):
            p = os.path.join(DIR, "static", "index.html")
            return self._send(200, open(p, encoding="utf-8").read(), "text/html; charset=utf-8")
        if self.path.startswith("/api/meta"):
            meta = dict(tables=[dict(table=t["table"], desc=t["desc"], n=t["n"], cols=t["cols"],
                                     sheet=t["sheet"], file=t["file"]) for t in SCHEMA],
                        model=current_model(), updated=STATE["updated"], version=STATE["version"])
            return self._send(200, json.dumps(meta, ensure_ascii=False))
        if self.path.startswith("/api/status"):
            return self._send(200, json.dumps(dict(updated=STATE["updated"], version=STATE["version"],
                                                   building=STATE["building"], last_error=STATE["last_error"],
                                                   tables=len(SCHEMA), model=current_model()),
                                             ensure_ascii=False))
        if self.path.startswith("/api/checkup"):
            # 口径自检：直接读 v_kpi_check（多路径对照），不依赖模型
            try:
                rows = run_sql('SELECT "指标","数值","单位","口径" FROM v_kpi_check', maxrows=200)
                return self._send(200, json.dumps(dict(version=STATE["version"], check=rows), ensure_ascii=False))
            except Exception as e:
                return self._send(200, json.dumps(dict(version=STATE["version"], check=None, error=str(e)), ensure_ascii=False))
        return self._send(404, json.dumps({"error": "not found"}))

    def do_POST(self):
        if self.path.startswith("/api/refresh"):
            threading.Thread(target=rebuild, daemon=True).start()
            return self._send(200, json.dumps({"started": True}, ensure_ascii=False))
        if not self.path.startswith("/api/ask"):
            return self._send(404, json.dumps({"error": "not found"}))
        try:
            n = int(self.headers.get("Content-Length", 0))
            data = json.loads(self.rfile.read(n).decode("utf-8") or "{}")
            q = (data.get("question") or "").strip()
            if not q:
                return self._send(400, json.dumps({"error": "问题为空"}))
            r = ask(q, data.get("history") or [])
            with open(os.path.join(DIR, "logs", "qa.jsonl"), "a", encoding="utf-8") as f:
                f.write(json.dumps({"t": time.strftime("%Y-%m-%d %H:%M:%S"), "q": q, "r": r}, ensure_ascii=False, default=str) + "\n")
            return self._send(200, json.dumps(r, ensure_ascii=False, default=str))
        except Exception as e:
            return self._send(500, json.dumps({"error": str(e)}, ensure_ascii=False))

if __name__ == "__main__":
    os.makedirs(os.path.join(DIR, "logs"), exist_ok=True)
    try:
        STATE["updated"] = os.path.getmtime(DB)
    except OSError:
        pass
    # 本机版改为手动更新：不再后台自动监听重建，需要更新时点页面「刷新数据」或跑 daily_sync.py
    # threading.Thread(target=watcher, daemon=True).start()
    print("台账问答助手 http://127.0.0.1:%d  (Ctrl+C 停止；本机数据手动更新：页面「刷新数据」按钮 / daily_sync.py)" % PORT)
    Server(("127.0.0.1", PORT), H).serve_forever()
