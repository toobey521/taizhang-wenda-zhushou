# -*- coding: utf-8 -*-
"""台账问答助手：本地网页 + 只读 SQLite + 大模型生成查询。
只监听 127.0.0.1；只执行 SELECT；原 xlsx 不动。
"""
import contextlib, glob, io, json, os, re, sqlite3, threading, time, urllib.request, urllib.error
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

DIR = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(DIR, "data", "ledger.db")
SCHEMA_PATH = os.path.join(DIR, "schema.json")
SCHEMA = json.load(open(SCHEMA_PATH, encoding="utf-8"))
SRC_DIR = r"C:\Users\Administrator\Desktop\主要台账"
LOCK = threading.RLock()          # 查库与重建互斥
STATE = {"version": 0, "updated": time.time(), "building": False, "last_error": None}
ENV_FILE = r"C:\Users\Administrator\AppData\Local\hermes\.env"
PORT = 8765

def load_env():
    env = {}
    try:
        for line in open(ENV_FILE, encoding="utf-8"):
            if "=" in line and not line.strip().startswith("#"):
                k, v = line.split("=", 1)
                env[k.strip()] = v.strip().strip('"').strip("'")
    except OSError:
        pass
    return env

ENV = load_env()
LLMS = [
    dict(name="deepseek", url="https://api.deepseek.com/chat/completions", model="deepseek-chat", key=ENV.get("DEEPSEEK_API_KEY", "")),
    dict(name="agnes", url="https://api.agnes-ai.cn/v1/chat/completions", model="agnes-3.0-flash", key=ENV.get("AGNES_API_KEY", "")),
]

def build_schema_text():
    out = []
    for t in SCHEMA:
        out.append("### 表 %s —— %s（%d 行）" % (t["table"], t["desc"], t["n"]))
        if t["table"].startswith(("x_", "cash_")) and len(t["cols"]) > 18:
            out.append("  cols: " + " | ".join(t["cols"]))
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
7. 只输出 JSON：{"sql": "...", "note": "..."}，不要输出其它文字。

选表提示（重要）：
- "某月缴了什么税/缴了多少税/税负" → 优先用 tax_monthly（月份=202611 这类，已剔除合计行）；要逐笔完税凭证或按税种看所属期才用 tax_cert_detail（它按入库日期）。
- 季度收入与税负 → tax_quarter（时间="2025年1季度"）。
- 房号/客户/楼栋的签约面积、单价、合同额、房差 → contracts；车位合同 → parking；收款流水（谁交了多少钱、凭证号）→ sales_daily。
- 成本付款/哪家单位收款最多 → v_pay_by_party（按收款方汇总视图）或 pay_detail（逐笔付款、成本科目、凭证号）；原"付款合同汇总表"是空模板，已不导入。
- 房票结算 → fangpiao；分楼栋去化率/未售货值 → sell_through（含 “车位” 行：总套数 439、已签约 235、未售 204）。
- 总量速查 → kpi（住宅总套数/已签约/未售/金额、车位总数/已签约/未售/金额、房款已收/未收等，每行都有单位与口径说明）。
- 收入、成本、税金、日期都存的是文本或数值，聚合时注意 SUM("金额") 会忽略空值。
- 以 x_ 开头的是原表里其余 sheet 自动读入的表（列名可能两段式，如 "契税_不含滞纳金"、"主房预售合同_预售总价"；"列8" 这类是原表空列）；cash_daily 是 43 天资金日报合并（单位：万元，含 公司/账户/余额/收支）。
- 常用补充：每户房款与未收金额 → x_房款（未收金额、累计收款、到款比率）；按月签约 → x_看板数据（月份/签约套数/金额万元）；按入库月份的税种金额 → x_月度缴纳；按户按月的账面收款 → x_各月收款汇总。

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
            return d["choices"][0]["message"]["content"], cfg["name"]
        except Exception as e:
            last = "%s: %s" % (cfg["name"], e)
            continue
    raise RuntimeError("模型调用失败：" + str(last))

def parse_json(txt):
    txt = txt.strip()
    txt = re.sub(r"^```(?:json)?|```$", "", txt, flags=re.M).strip()
    try:
        return json.loads(txt)
    except Exception:
        m = re.search(r"\{.*\}", txt, re.S)
        if m:
            return json.loads(m.group(0))
        raise

BAD = re.compile(r"\b(insert|update|delete|drop|alter|create|replace|attach|detach|pragma|vacuum|reindex|trigger)\b", re.I)

def safe_sql(sql):
    s = (sql or "").strip().rstrip(";").strip()
    if not s:
        return None, "空语句"
    if ";" in s:
        return None, "包含多个语句"
    if not re.match(r"^(select|with)\b", s, re.I):
        return None, "只允许 SELECT 查询"
    if BAD.search(s):
        return None, "包含被禁止的关键字"
    return s, None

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
    finally:
        STATE["building"] = False


def watcher(interval=8):
    """每 8 秒看一次 5 个 xlsx 的修改时间；有变化就重建（编辑保存中可能失败，下次再试）。"""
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
            msgs.append({"role": "assistant", "content": json.dumps({"sql": h["sql"], "note": "已执行"}, ensure_ascii=False)})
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
                note=gen.get("note"), model=model, elapsed=round(time.time() - t0, 1))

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
                        model=LLMS[0]["model"], updated=STATE["updated"], version=STATE["version"])
            return self._send(200, json.dumps(meta, ensure_ascii=False))
        if self.path.startswith("/api/status"):
            return self._send(200, json.dumps(dict(updated=STATE["updated"], version=STATE["version"],
                                                   building=STATE["building"], last_error=STATE["last_error"],
                                                   tables=len(SCHEMA)), ensure_ascii=False))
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
    threading.Thread(target=watcher, daemon=True).start()
    print("台账问答助手 http://127.0.0.1:%d  (Ctrl+C 停止，台账改动会自动重新入库)" % PORT)
    Server(("127.0.0.1", PORT), H).serve_forever()
