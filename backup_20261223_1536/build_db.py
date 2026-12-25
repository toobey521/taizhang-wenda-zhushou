# -*- coding: utf-8 -*-
"""把 桌面\\主要台账 的关键 sheet 读成只读 sqlite（不改动原 xlsx）。"""
import json, os, re, sqlite3, datetime
import openpyxl
from build_generic import load_all as load_all_sheets

BASE = r"C:\Users\Administrator\Desktop\主要台账"
OUT_DIR = r"C:\Users\Administrator\Desktop\台账问答助手"
DB = os.path.join(OUT_DIR, "data", "ledger.db")
os.makedirs(os.path.dirname(DB), exist_ok=True)

def norm(v):
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, str):
        return v.strip()
    return v

def is_blank(v):
    return v is None or (isinstance(v, str) and v.strip() == "")

SPECS = [
    dict(t="contracts", file="【财务销售数据分析-2026.12.21】.xlsx", sheet="合同信息", hr=2,
         desc="销售合同台账，一户一行（签署合同/网签），数量、单价、金额、面积差、代收费用等",
         keep=lambda r: not is_blank(r.get("房号")) or not is_blank(r.get("客户姓名")),
         rows_to=577,
         notes={
             "总合同价款": "合同总价（主房+储藏室），元。注意：为 0 的行多为未签约/占位，统计签约金额时加 WHERE \"总合同价款\">0",
             "主房总价": "主房合同价，元",
             "销售单价": "主房单价，元/㎡",
             "主房预测面积": "预测建筑面积，㎡",
             "主房实测面积": "实测建筑面积，㎡",
             "实测总价": "按实测面积结算的总价，元",
             "面积差金额（正为需补款）": "实测与预测面积差补/退金额，正数为客户需补，元",
             "回款率": "已收/应收比例，1=全额到款，0=未收，空=无法判断；部分占位行合同价款为 0",
             "业态类型": "住宅/商业/车位/储藏室等",
             "签订日期": "合同签订日期",
             "交付日期": "交房日期",
             "客户姓名": "买受人姓名（可能多人，用、分隔）",
         }),
    dict(t="sales_daily", file="【财务销售数据分析-2026.12.21】.xlsx", sheet="销售日报表", hr=2,
         desc="销售收款流水（每行一笔收款）：日期、房号、客户、收款事由、金额、渠道、按揭、凭证号",
         keep=lambda r: (not is_blank(r.get("收款事由"))) or (not is_blank(r.get("房号"))) or (not is_blank(r.get("日期")))
                        or (isinstance(r.get("款项合计"), (int, float)) and r.get("款项合计") != 0),
         notes={
             "款项合计": "本笔收款金额，元（正数为收款，负数为退款/冲错）",
             "收款事由": "房款/定金/补房差/退房差/车位款/物业费/装修保证金/储藏室款 等",
             "转账": "银行转账金额", "pos机": "POS 刷卡金额", "现金": "现金金额",
             "按揭贷款金额": "按揭放款金额，元", "发放贷款日期": "按揭放款日期", "贷款银行": "按揭银行",
             "凭证号": "记账凭证号", "房号": "房号，如 1-1-1802",
             "日期": "收款日期。注意：表中 2026-09-30 集中登记了历史累计收款（批量导入日期），不等于实际收款日",
         }),
    dict(t="fangpiao", file="【财务销售数据分析-2026.12.21】.xlsx", sheet="房票", hr=2,
         desc="房票（政府房票结算）台账：主房合同价、缴纳房款、房票金额、需补金额",
         keep=lambda r: not is_blank(r.get("房号")) or not is_blank(r.get("客户姓名")),
         notes={"房票金额": "房票结算金额，元", "缴纳房款": "客户自付房款，元", "需补金额": "房票不足需补金额，元", "主房合同价": "元", "签约日期": "房票签约日期"}),
    dict(t="sell_through", file="【财务销售数据分析-2026.12.21】.xlsx", sheet="去化率统计表", hr=2,
         desc="分楼栋去化统计（签约口径+认购口径）：总套数、已签约、未售、货值预估",
         keep=lambda r: (not is_blank(r.get("楼号"))) and str(r.get("楼号")).strip() not in ("合计", "备注："),
         cols_rename={5: "去化率(套数)", 7: "去化率(面积)", 14: "总货值预估_签约口径",
                      18: "未售面积_认购口径", 19: "未售套数_认购口径", 20: "未售货值预估_认购口径",
                      21: "总货值预估_认购口径"},
         notes={"去化率(套数)": "已签约套数/总套数", "去化率(面积)": "已签约面积/总面积", "楼号": "楼栋，如 1#-1；含 商业、车位 行"}),
    dict(t="pay_detail", file="【国耀公园半岛项目合同成本台账2026.12.21】.xlsx", sheet="合同付款明细表", hr=2,
         skip_rows=[3],
         desc="成本付款明细（每行一笔付款）：成本科目、收款方、事由、付款金额、发票金额、不含税、进项税、时间、凭证号",
         keep=lambda r: (not is_blank(r.get("收款方"))) or (not is_blank(r.get("付款金额"))) or (not is_blank(r.get("事由"))),
         notes={"付款金额": "本笔付款，元", "发票金额": "对应发票金额，元", "不含税金额": "发票不含税金额，元",
                "进项税额": "可抵扣进项税，元", "时间": "付款日期", "凭证号": "记账凭证号", "成本科目": "成本科目名称",
                "差额": "发票与付款差额，元", "发票减去付款": "发票金额-付款金额"}),
    dict(t="tax_monthly", file="【税金缴纳明细2026.11】.xlsx", sheet="税金统计", hr=2,
         desc="按月税金缴纳统计：收款/收入、增值税、土地增值税、印花税、附加税、土地使用税、契税、企业所得税等，及税金合计、累计税负率",
         keep=lambda r: (not is_blank(r.get("月份"))) and str(r.get("月份")).strip() != "合计"
                        and (not is_blank(r.get("税金合计")) or not is_blank(r.get("合计（实缴）"))),
         drop_cols=[4, 5, 6, 7, 8, 9, 10], text_cols=["月份"],
         notes={"月份": "如 2023 表示年度合计、202412 表示2024年12月", "税金合计": "该月/年合计缴纳税金，元",
                "合计（实缴）": "实缴合计，元", "合计（实缴、不含二期）": "不含二期的实缴合计，元",
                "增值税3%": "预缴增值税（简易计税3%），元", "土增合计": "土地增值税合计，元",
                "印花税1": "印花税主项，元", "印花税2": "印花税另一项，元", "城建税": "城建税，元",
                "教育附加": "教育费附加，元", "地方教育附加": "地方教育费附加，元",
                "土地使用税1": "城镇土地使用税，元", "土地使用税2": "城镇土地使用税（另一宗地），元",
                "契税": "契税，元", "企业所得税": "企业所得税，元", "环保税": "环境保护税，元",
                "房产税": "房产税，元", "滞纳金1": "滞纳金，元", "累计税负率": "累计税金/累计收入比例"}),
    dict(t="tax_cert_detail", file="【完税证明清单_2026.11】.xlsx", sheet="逐税种明细", hr=2,
         desc="完税证明逐笔明细：完税证明号、税种、品目、所属期、入库日期、金额、PDF 文件名",
         keep=lambda r: not is_blank(r.get("税种")),
         notes={"金额": "该笔完税金额，元", "税种": "印花税/契税/增值税/房产税/环境保护税 等",
                "品目": "如 产权转移书据/土地使用权出让/滞纳金/从价计征/大气污染物",
                "入库日期": "税款入库日期", "税款所属期起": "所属期起", "税款所属期止": "所属期止",
                "完税证明编号": "完税证明号（同一凭证可能多行）"}),
    dict(t="tax_quarter", file="【税金缴纳明细2026.11】.xlsx", sheet="简易分析", hr=1,
         desc="按季度的收入与税负分析：累计收入、季度收入、报税收入、季度税金、累计税金、整体税负率",
         keep=lambda r: bool(re.match(r"^\d{4}年[1-4]季度$", str(r.get("时间") or "").strip())),
         notes={"时间": "如 2024年4季度", "全部累计收入": "累计全部收款，元", "季度收入": "当季收入，元",
                "报税收入": "当季申报收入，元", "累计报税收入": "累计申报收入，元",
                "本次季度税金": "当季缴纳税金，元", "累计缴纳税金": "累计缴纳税金，元",
                "整体税负率": "累计税金/累计收入", "累计报税收入比例": "累计报税收入/累计收入"}),
]

def load_sheet(fn, sheet, hr, skip_rows, drop_cols, cols_rename, rows_to=None):
    wb = openpyxl.load_workbook(os.path.join(BASE, fn), read_only=True, data_only=True)
    ws = wb[sheet]
    it = ws.iter_rows(min_row=hr, values_only=True)
    hdr_raw = [norm(h) for h in next(it)]
    # 去重命名
    names, seen = [], {}
    for j, h in enumerate(hdr_raw, 1):
        if j in (drop_cols or []):
            names.append(None); continue
        n = "" if h is None else str(h)
        if n == "":
            n = "列%d" % j
        if n in seen:
            seen[n] += 1
            n = "%s_%d" % (n, seen[n])
        else:
            seen[n] = 1
        if cols_rename and j in cols_rename:
            n = cols_rename[j]
        names.append(n)
    rows = []
    for ridx, r in enumerate(it, hr + 1):
        if ridx in (skip_rows or []):
            continue
        if rows_to and ridx > rows_to:
            break
        vals = {}
        for j, n in enumerate(names):
            if n is None: continue
            v = norm(r[j] if j < len(r) else None)
            if isinstance(v, str) and v == "": v = None
            vals[n] = v
        rows.append(vals)
    wb.close()
    cols = [n for n in names if n]
    return cols, rows

def load_parking():
    wb = openpyxl.load_workbook(os.path.join(BASE, "【财务销售数据分析-2026.12.21】.xlsx"), read_only=True, data_only=True)
    ws = wb["合同信息"]
    cols = ["区域", "类型", "车位号", "对应房号", "姓名", "签订日期", "车位价格", "签订价格"]
    rows = []
    for r in ws.iter_rows(min_row=579, values_only=True):
        v = [norm(r[i]) if i < len(r) else None for i in range(1, 9)]
        if is_blank(v[2]) or is_blank(v[4]):
            continue
        if "合计" in str(v[2]):
            continue
        rows.append({c: (None if isinstance(x, str) and x == "" else x) for c, x in zip(cols, v)})
    wb.close()
    return cols, rows


def build_kpi(conn, meta):
    """把常用“总量”指标算好放进 kpi 表，避免模型拿只含已发生的明细表当总数。"""
    rows = []

    def add(name, val, unit, note):
        rows.append({"指标": name, "数值": val, "单位": unit, "口径说明": note})

    try:
        r = conn.execute("""SELECT SUM("总套数"), SUM("已签约套数"), SUM("未售套数"), SUM("已签约金额"),
                            SUM("总货值预估_签约口径") FROM sell_through
                            WHERE "楼号" <> '车位' AND "总套数" IS NOT NULL""").fetchone()
        add("住宅总套数", r[0], "套", "去化率统计表各楼栋合计（不含车位/商业/储藏室）")
        add("住宅已签约套数", r[1], "套", "去化率统计表各楼栋已签约套数合计")
        add("住宅未售套数", r[2], "套", "住宅总套数 - 已签约套数")
        add("住宅已签约金额", round(r[3] or 0, 2), "元", "去化率统计表已签约金额合计")
        add("住宅总货值预估", round(r[4] or 0, 2), "元", "按签约均价估算的货值（已售+未售）")
        pk = conn.execute("""SELECT SUM("总套数"), SUM("已签约套数"), SUM("未售套数"), SUM("已签约金额"),
                             SUM("总货值预估_签约口径") FROM sell_through WHERE "楼号" = '车位'""").fetchone()
        add("车位总数", pk[0], "个", "去化率统计表“车位”行：总套数（人防区162+非人防区277）")
        add("车位已签约个数", pk[1], "个", "去化率统计表“车位”行：已签约套数")
        add("车位未售个数", pk[2], "个", "车位总数 - 已签约个数")
        add("车位已签约金额", round(pk[3] or 0, 2), "元", "去化率统计表“车位”行已签约金额")
        add("车位总货值预估", round(pk[4] or 0, 2), "元", "去化率统计表“车位”行总货值预估")
        n = conn.execute("SELECT COUNT(*) FROM parking").fetchone()[0]
        add("车位已签合同行数", n, "个", "parking 表明细行数，仅含已签约车位，不等于车位总数")
        c = conn.execute("""SELECT COUNT(*), ROUND(SUM("总合同价款"),2) FROM contracts
                            WHERE "总合同价款" > 0""").fetchone()
        add("住宅合同数", c[0], "套", "contracts 表 总合同价款>0 的行数")
        add("住宅合同总金额", c[1], "元", "contracts 表 总合同价款 合计（含储藏室）")
    except Exception as e:
        print("KPI 计算失败:", e)
    try:
        v = conn.execute("""SELECT ROUND(SUM("未收金额"),2) FROM x_房款 WHERE "未收金额" > 0""").fetchone()[0]
        add("未收房款合计", v, "元", "x_房款 未收金额>0 的合计（不含未收车位款）")
        s = conn.execute("""SELECT ROUND(SUM("款项合计"),2) FROM sales_daily WHERE "收款事由" = '房款'""").fetchone()[0]
        add("已收房款合计", s, "元", "sales_daily 收款事由=房款 的累计收款")
    except Exception as e:
        print("KPI 补充失败:", e)

    cols = ["指标", "数值", "单位", "口径说明"]
    conn.execute("DROP TABLE IF EXISTS kpi")
    conn.execute('CREATE TABLE kpi ("指标","数值","单位","口径说明")')
    conn.executemany("INSERT INTO kpi VALUES (?,?,?,?)",
                     [[r["指标"], r["数值"], r["单位"], r["口径说明"]] for r in rows])
    conn.commit()
    meta.append(dict(table="kpi", sheet="指标汇总", file="自动计算", n=len(rows), cols=cols,
                     desc="项目常用总量指标（住宅/车位 总数、已签约、未售、金额；房款已收/未收），问“总共/一共多少”先查这张表",
                     notes={"指标": "指标名称", "数值": "数值", "单位": "套/个/元", "口径说明": "该指标口径"},
                     samples={}))
    print("%-18s %-12s rows=%5d cols=%2d" % ("kpi", "指标汇总", len(rows), len(cols)))


def main(db_path=None, schema_path=None):
    global DB
    if db_path:
        DB = db_path
    schema_path = schema_path or os.path.join(OUT_DIR, "schema.json")
    if os.path.exists(DB):
        os.remove(DB)
    conn = sqlite3.connect(DB)
    meta = []
    for sp in SPECS:
        try:
            cols, rows = load_sheet(sp["file"], sp["sheet"], sp["hr"], sp.get("skip_rows"), sp.get("drop_cols"), sp.get("cols_rename"), sp.get("rows_to"))
        except Exception as e:
            print("  !! 跳过 %s：%s" % (sp["sheet"], e))
            continue
        kept = [r for r in rows if sp["keep"](r)]
        for c in sp.get("text_cols", []):
            for r in kept:
                if r.get(c) is not None:
                    r[c] = str(r[c])
        # 只保留至少有一个非空值的列
        cols = [c for c in cols if any(not is_blank(r.get(c)) for r in kept)]
        conn.execute('CREATE TABLE "%s" (%s)' % (sp["t"], ",".join('"%s"' % c for c in cols)))
        ph = ",".join("?" * len(cols))
        conn.executemany('INSERT INTO "%s" VALUES (%s)' % (sp["t"], ph),
                         [[r.get(c) for c in cols] for r in kept])
        conn.commit()
        # 样本值（分类列）
        samples = {}
        for c in cols:
            cur = conn.execute('SELECT DISTINCT "%s" FROM "%s" WHERE "%s" IS NOT NULL LIMIT 12' % (c, sp["t"], c))
            vals = [x[0] for x in cur.fetchall()]
            if 1 < len(vals) <= 12 and all(isinstance(v, str) and len(v) <= 30 for v in vals):
                samples[c] = vals[:10]
        meta.append(dict(table=sp["t"], sheet=sp["sheet"], file=sp["file"], desc=sp["desc"],
                         n=len(kept), cols=cols, notes=sp["notes"], samples=samples))
        print("%-18s %-12s rows=%5d cols=%2d  (%s)" % (sp["t"], sp["sheet"], len(kept), len(cols), sp["file"][:14]))
    # 车位合同（合同信息表下方第二块：车位号/对应房号/姓名/签订日期/车位价格）
    try:
        pcols, prows = load_parking()
    except Exception as e:
        print("  !! 车位块跳过：", e)
        pcols, prows = [], []
    pcols = [c for c in pcols if any(not is_blank(r.get(c)) for r in prows)]
    if not pcols:
        pcols, prows = ["占位"], []
    conn.execute('CREATE TABLE "parking" (%s)' % ",".join('"%s"' % c for c in pcols))
    conn.executemany('INSERT INTO "parking" VALUES (%s)' % ",".join("?" * len(pcols)),
                     [[r.get(c) for c in pcols] for r in prows])
    conn.commit()
    psamples = {}
    for c in pcols:
        vals = [x[0] for x in conn.execute('SELECT DISTINCT "%s" FROM "parking" WHERE "%s" IS NOT NULL LIMIT 12' % (c, c)).fetchall()]
        if 1 < len(vals) <= 12 and all(isinstance(v, str) and len(v) <= 30 for v in vals):
            psamples[c] = vals[:10]
    meta.append(dict(table="parking", sheet="合同信息（车位块）", file="【财务销售数据分析-2026.12.21】.xlsx",
                     desc="车位销售合同（合同信息表下半块）：区域、车位号、对应房号、姓名、签订日期、车位价格、签订价格。注意：只含已签约车位（≈234 个），不是车位总数（总数 439 个见 kpi / sell_through）",
                     n=len(prows), cols=pcols,
                     notes={"车位价格": "车位标价，元", "签订价格": "实际成交价，元", "区域": "人防区/非人防区",
                            "对应房号": "购买人住宅房号", "签订日期": "车位合同签订日期"},
                     samples=psamples))
    print("%-18s %-12s rows=%5d cols=%2d" % ("parking", "车位块", len(prows), len(pcols)))

    # 按收款方汇总的付款视图
    conn.execute('DROP VIEW IF EXISTS v_pay_by_party')
    conn.execute('CREATE VIEW v_pay_by_party AS SELECT "收款方", COUNT(*) AS "付款笔数", '
                 'ROUND(SUM("付款金额"),2) AS "付款合计", ROUND(SUM("发票金额"),2) AS "发票合计" '
                 'FROM pay_detail GROUP BY "收款方" ORDER BY 3 DESC')
    vcols = ["收款方", "付款笔数", "付款合计", "发票合计"]
    vn = conn.execute('SELECT COUNT(*) FROM v_pay_by_party').fetchone()[0]
    meta.append(dict(table="v_pay_by_party", sheet="视图", file="由 pay_detail 汇总",
                     desc="按收款方汇总的成本付款视图（付款笔数、付款合计、发票合计）", n=vn, cols=vcols,
                     notes={"付款合计": "该收款方累计付款，元", "发票合计": "该收款方累计发票金额，元"},
                     samples={}))
    print("%-18s %-12s rows=%5d cols=%2d" % ("v_pay_by_party", "视图", vn, len(vcols)))

    # 其余所有 sheet 通用读入（含资金明细表 43 个日报合并为 cash_daily）
    print("--- 自动读入其余 sheet ---")
    load_all_sheets(conn, meta)
    build_kpi(conn, meta)

    conn.close()
    with open(schema_path, "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False, indent=1)
    print("DB ->", DB)

if __name__ == "__main__":
    main()
