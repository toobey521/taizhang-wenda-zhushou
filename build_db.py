# -*- coding: utf-8 -*-
"""把 桌面\\主要台账 的关键 sheet 读成只读 sqlite（不改动原 xlsx）。"""
import json, os, re, sqlite3, datetime
import openpyxl
from build_generic import load_all as load_all_sheets, fkey, clean_cell

BASE = r"C:\Users\Administrator\Desktop\【主要台账】"
OUT_DIR = r"C:\Users\Administrator\Desktop\台账问答助手"
DB = os.path.join(OUT_DIR, "data", "ledger.db")
os.makedirs(os.path.dirname(DB), exist_ok=True)

def resolve(fn):
    """按文件关键字找实际文件（台账改名/换日期后仍能对上）；找不到返回原文件名。
    同一关键字有多个文件（旧版本没删）时：按修改时间取最新的那个，并在日志里写出被忽略的文件。"""
    if os.path.exists(os.path.join(BASE, fn)):
        return fn
    k = fkey(fn)
    cands = []
    for f in sorted(os.listdir(BASE)):
        if f.startswith(("~$", ".")):
            continue
        if f.lower().endswith((".xlsx", ".xls")) and fkey(f) == k:
            cands.append(f)
    if not cands:
        return fn
    cands.sort(key=lambda f: os.path.getmtime(os.path.join(BASE, f)), reverse=True)
    if len(cands) > 1:
        print("  .. 关键字「%s」有 %d 个文件，取最新：%s（忽略：%s）" % (k, len(cands), cands[0], "、".join(cands[1:])))
    return cands[0]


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
         desc="住宅销售合同台账，一户一行（签署合同/网签），数量、单价、金额、面积差、代收费用等。⚠ 已剔除楼号为空/为 0 的 2 行占位行",
         keep=lambda r: (not is_blank(r.get("房号")) or not is_blank(r.get("客户姓名")))
                        and str(r.get("楼号") or "").strip() not in ("", "0", "0.0", "None"),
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
         desc="分楼栋去化统计（签约口径+认购口径）：总套数、已签约、未售、货值预估。⚠ 住宅总套数=398（各住宅楼栋合计，不含商业/车位/储藏室）；已签约=321；车位总套数=439、已签约=234",
         keep=lambda r: (not is_blank(r.get("楼号"))) and str(r.get("楼号")).strip() not in ("合计", "备注："),
         cols_rename={5: "去化率(套数)", 7: "去化率(面积)", 14: "总货值预估_签约口径",
                      18: "未售面积_认购口径", 19: "未售套数_认购口径", 20: "未售货值预估_认购口径",
                      21: "总货值预估_认购口径"},
         notes={"去化率(套数)": "已签约套数/总套数", "去化率(面积)": "已签约面积/总面积", "楼号": "楼栋，如 1#-1；含 商业、车位 行",
                "总套数": "该楼栋规划总套数（含未开工楼栋 7#/11#/12# 为 0）；车位行=439 个",
                "已签约套数": "已签约套数（签约口径）；车位行=234 个",
                "未售套数": "总套数-已签约套数；车位行=205 个"}),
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
    wb = openpyxl.load_workbook(os.path.join(BASE, resolve("【财务销售数据分析-2026.12.21】.xlsx")), read_only=True, data_only=True)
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
        add("住宅总套数", r[0], "套", "去化率统计表各楼栋合计（不含车位/商业/储藏室）。口径：总套数")
        add("住宅已签约套数", r[1], "套", "去化率统计表各楼栋已签约套数合计。口径：签约")
        add("住宅未售套数", r[2], "套", "住宅总套数 - 已签约套数。口径：未售")
        add("住宅已签约金额", round(r[3] or 0, 2), "元", "去化率统计表已签约金额合计。口径：签约")
        add("住宅总货值预估", round(r[4] or 0, 2), "元", "按签约均价估算的货值（已售+未售）")
        pk = conn.execute("""SELECT SUM("总套数"), SUM("已签约套数"), SUM("未售套数"), SUM("已签约金额"),
                             SUM("总货值预估_签约口径") FROM sell_through WHERE "楼号" = '车位'""").fetchone()
        add("车位总数", pk[0], "个", "去化率统计表“车位”行：总套数（人防区162+非人防区277）。口径：总套数")
        add("车位已签约个数", pk[1], "个", "去化率统计表“车位”行：已签约套数。口径：签约")
        add("车位未售个数", pk[2], "个", "车位总数 - 已签约个数。口径：未售")
        add("车位已签约金额", round(pk[3] or 0, 2), "元", "去化率统计表“车位”行已签约金额。口径：签约")
        add("车位总货值预估", round(pk[4] or 0, 2), "元", "去化率统计表“车位”行总货值预估")
        n = conn.execute("SELECT COUNT(*) FROM parking").fetchone()[0]
        add("车位已签合同行数", n, "个", "parking 表明细行数，仅含已签约车位，不等于车位总数。口径：签约")
        c = conn.execute("""SELECT COUNT(*), ROUND(SUM("总合同价款"),2) FROM contracts
                            WHERE "总合同价款" > 0""").fetchone()
        add("住宅合同数", c[0], "套", "contracts 表 总合同价款>0 的行数（已签约住宅套数）。口径：签约")
        add("住宅合同总金额", c[1], "元", "contracts 表 总合同价款 合计（含储藏室）。口径：签约")
        add("住宅合同总套行数", conn.execute("SELECT COUNT(*) FROM contracts").fetchone()[0], "套",
            "contracts 全部行（含未签约占位，已剔除楼号=0 的 2 行）。不等于总套数，仅作核对")
    except Exception as e:
        print("KPI 计算失败:", e)
    try:
        v = conn.execute("""SELECT ROUND(SUM("未收金额"),2) FROM x_房款 WHERE "未收金额" > 0""").fetchone()[0]
        add("未收房款合计", v, "元", "x_房款 未收金额>0 合计（含未收车位款，全部楼号）")
        vr = conn.execute("""SELECT ROUND(SUM("未收金额"),2), COUNT(*) FROM x_房款
                             WHERE "未收金额" > 0 AND "楼号" <> '车位'""").fetchone()
        add("住宅未收房款", vr[0], "元", "x_房款 未收金额>0 且楼号<>'车位' 的合计（%d 户）" % (vr[1] or 0))
        vp = conn.execute("""SELECT ROUND(SUM("未收金额"),2), COUNT(*) FROM x_房款
                             WHERE "未收金额" > 0 AND "楼号" = '车位'""").fetchone()
        add("车位未收款项", vp[0], "元", "x_房款 未收金额>0 且楼号='车位' 的合计（%d 个）——⚠ 那是【已收车位款】口径（签约-已交），不是车位欠款口径；车位欠款请看 车位欠款合计 / 车位欠款户数" % (vp[1] or 0))
        s = conn.execute("""SELECT ROUND(SUM("款项合计"),2) FROM sales_daily WHERE "收款事由" = '房款'""").fetchone()[0]
        add("已收房款合计", s, "元", "sales_daily 收款事由=房款 的累计收款（含退款负数冲减）")
        sc = conn.execute("""SELECT ROUND(SUM("款项合计"),2) FROM sales_daily WHERE "收款事由" LIKE '%车位%'""").fetchone()[0]
        add("已收车位款合计", sc, "元", "sales_daily 收款事由含'车位' 的累计收款")
    except Exception as e:
        print("KPI 补充失败:", e)
    # 车位欠款（新口径，与看板一致）：车位欠款 = 车位签约金额 - 能顶车位款（不是减已交车位款）
    # 来源：x_看板数据_楼号_房号（逐户：已选车位价格 - 能顶车位款 = 欠款(万元)）
    #       x_看板数据_楼号_车位欠款_万元（逐楼栋汇总：签约金额 - 能顶车位款 = 车位欠款(万元)）
    try:
        k = conn.execute("""SELECT ROUND(SUM("欠款(万元)"),2), COUNT(*) FROM "x_看板数据_楼号_房号"
                            WHERE "欠款(万元)" > 0""").fetchone()
        kz = conn.execute("""SELECT ROUND(SUM("欠款(万元)"),2) FROM "x_看板数据_楼号_房号"
                             WHERE "欠款(万元)" <> 0""").fetchone()[0]
        kb = conn.execute("""SELECT ROUND(SUM("车位欠款(万元)"),2) FROM "x_看板数据_楼号_车位欠款_万元" """).fetchone()[0]
        add("车位欠款合计(万元)", kb, "万元", "车位欠款 = 车位签约金额 - 能顶车位款（与看板一致，口径：x_看板数据_楼号_车位欠款_万元 车位欠款(万元) 合计；不是减已交车位款）")
        add("车位欠款户数", k[1], "户", "逐户：已选车位价格 - 能顶车位款 > 0 的户数（x_看板数据_楼号_房号 欠款(万元)>0）")
        add("车位欠款合计(户级-万元)", k[0], "万元", "逐户 欠款(万元) 正数合计（10 户，含多车位合并户；净额 %.2f 万元，4 户为负）" % (kz or 0))
    except Exception as e:
        print("KPI 车位欠款失败:", e)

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


def build_views(conn, meta):
    """只读对账视图：把容易踩坑的关联/口径固化下来，模型直接查视图就不会错。"""
    views = [
        dict(name="v_parking_recon", sheet="对账视图",
             desc="车位对账（每车一位）：签约价 vs 已收车位款、回款率、是否全款。关联口径：parking.车位号 = sales_daily.房号 且 收款事由含'车位'（⚠ 不是用对应房号关联）",
             sql='''CREATE VIEW v_parking_recon AS
                    SELECT p."车位号", p."对应房号", p."姓名", p."区域", p."签订价格" AS "签约价",
                           COALESCE((SELECT ROUND(SUM(s."款项合计"),2) FROM sales_daily s
                                     WHERE s."房号" = p."车位号" AND s."收款事由" LIKE '%车位%'), 0) AS "已收车位款",
                           ROUND(COALESCE((SELECT SUM(s."款项合计") FROM sales_daily s
                                     WHERE s."房号" = p."车位号" AND s."收款事由" LIKE '%车位%'), 0) - p."签订价格", 2) AS "差额",
                           CASE WHEN COALESCE((SELECT SUM(s."款项合计") FROM sales_daily s
                                     WHERE s."房号" = p."车位号" AND s."收款事由" LIKE '%车位%'), 0) >= p."签订价格"
                                THEN '是' ELSE '否' END AS "是否全款"
                    FROM parking p''',
             cols=["车位号", "对应房号", "姓名", "区域", "签约价", "已收车位款", "差额", "是否全款"],
             notes={"签约价": "parking.签订价格，元", "已收车位款": "sales_daily 中该车位号的收款合计，元",
                    "差额": "已收 - 签约价，元（≥0 即已全款）", "是否全款": "是/否"}),
        dict(name="v_house_recon", sheet="对账视图",
             desc="住宅房款对账（每户一行）：合同价 vs 已收房款 vs 未收，口径为 contracts 总合同价款>0（已签约 321 套）；已收含定金/房款等所有房款类收款",
             sql='''CREATE VIEW v_house_recon AS
                    SELECT c."房号", c."楼号", c."客户姓名",
                           c."总合同价款" AS "合同价",
                           COALESCE((SELECT ROUND(SUM(s."款项合计"),2) FROM sales_daily s
                                     WHERE s."房号" = c."房号" AND s."收款事由" = '房款'), 0) AS "已收房款",
                           ROUND(c."总合同价款" - COALESCE((SELECT SUM(s."款项合计") FROM sales_daily s
                                     WHERE s."房号" = c."房号" AND s."收款事由" = '房款'), 0), 2) AS "未收",
                           c."回款率"
                    FROM contracts c WHERE c."总合同价款" > 0''',
             cols=["房号", "楼号", "客户姓名", "合同价", "已收房款", "未收", "回款率"],
             notes={"合同价": "contracts.总合同价款，元", "已收房款": "sales_daily 该房号 收款事由=房款 合计，元",
                    "未收": "合同价 - 已收房款，元（>0 为未收齐）", "回款率": "contracts 回款率，0-1 小数"}),
        dict(name="v_kpi_check", sheet="对账视图",
             desc="口径自检表：同一指标的多条路径对照（住宅套数 398/400/321、车位 439/234、回款率等），回答“多少套/多少个”前先看这里，避免口径混用",
             sql='''CREATE VIEW v_kpi_check AS
                    SELECT '住宅总套数（去化表，口径=总量）' AS "指标", (SELECT SUM("总套数") FROM sell_through WHERE "楼号"<>'车位' AND "总套数" IS NOT NULL) AS "数值", '套' AS "单位", 'sell_through 各住宅楼栋总套数合计；问“总共有多少套”用这个' AS "口径" 
                    UNION ALL SELECT '住宅已签约套数（去化表，口径=签约）', (SELECT SUM("已签约套数") FROM sell_through WHERE "楼号"<>'车位' AND "总套数" IS NOT NULL), '套', 'sell_through 已签约套数合计（=321）'
                    UNION ALL SELECT '住宅合同行数（contracts，口径=签约）', (SELECT COUNT(*) FROM contracts WHERE "总合同价款">0), '套', '已签约合同行数（=321），与去化表已签约一致'
                    UNION ALL SELECT '住宅合同全部行（contracts，含占位）', (SELECT COUNT(*) FROM contracts), '套', '含未签约占位行，仅作核对，不可当总套数'
                    UNION ALL SELECT '车位总数（去化表，口径=总量）', (SELECT SUM("总套数") FROM sell_through WHERE "楼号"='车位'), '个', 'sell_through 车位行总套数=439（人防162+非人防277）'
                    UNION ALL SELECT '车位已签约（去化表，口径=签约）', (SELECT SUM("已签约套数") FROM sell_through WHERE "楼号"='车位'), '个', '已签约 234'
                    UNION ALL SELECT '车位合同行数（parking，口径=签约）', (SELECT COUNT(*) FROM parking), '个', 'parking 明细行数，仅含已签约车位'
                    UNION ALL SELECT '车位全款个数', (SELECT COUNT(*) FROM v_parking_recon WHERE "是否全款"='是'), '个', '已收车位款≥签约价的个数（v_parking_recon）'
                    UNION ALL SELECT '车位未全款个数', (SELECT COUNT(*) FROM v_parking_recon WHERE "是否全款"='否'), '个', '已收车位款<签约价的个数（v_parking_recon）'
                    UNION ALL SELECT '未收房款合计（住宅+车位）', (SELECT ROUND(SUM("未收金额"),2) FROM x_房款 WHERE "未收金额">0), '元', 'x_房款 未收金额>0 全部'
                    UNION ALL SELECT '住宅未收房款', (SELECT ROUND(SUM("未收金额"),2) FROM x_房款 WHERE "未收金额">0 AND "楼号"<>'车位'), '元', 'x_房款 未收金额>0 且楼号<>车位'
                    UNION ALL SELECT '车位未收款项', (SELECT ROUND(SUM("未收金额"),2) FROM x_房款 WHERE "未收金额">0 AND "楼号"='车位'), '元', 'x_房款 未收金额>0 且楼号=车位（=签约-已交，不是欠款口径）'
                    UNION ALL SELECT '车位欠款合计（按能顶口径，万元）', (SELECT ROUND(SUM("车位欠款(万元)"),2) FROM "x_看板数据_楼号_车位欠款_万元"), '万元', '车位欠款 = 车位签约金额 - 能顶车位款（与看板一致；不是减已交车位款）'
                    UNION ALL SELECT '车位欠款户数', (SELECT COUNT(*) FROM "x_看板数据_楼号_房号" WHERE "欠款(万元)">0), '户', '逐户：已选车位价格-能顶车位款>0 的户数（x_看板数据_楼号_房号 欠款(万元)>0）'
                    UNION ALL SELECT '车位欠款合计（户级，万元）', (SELECT ROUND(SUM("欠款(万元)"),2) FROM "x_看板数据_楼号_房号" WHERE "欠款(万元)">0), '万元', '逐户 欠款(万元) 正数合计（10 户，含多车位合并户）'
                    UNION ALL SELECT '住宅已收房款合计', (SELECT ROUND(SUM("款项合计"),2) FROM sales_daily WHERE "收款事由"='房款'), '元', 'sales_daily 收款事由=房款'
                    UNION ALL SELECT '车位已收车位款合计', (SELECT ROUND(SUM("款项合计"),2) FROM sales_daily WHERE "收款事由" LIKE '%车位%'), '元', 'sales_daily 收款事由含车位'
                    UNION ALL SELECT '物业费已收', (SELECT ROUND(SUM("款项合计"),2) FROM "x_收费流水明细" WHERE "收款事由"='物业费'), '元', 'x_收费流水明细 收款事由=物业费'
                    UNION ALL SELECT '物业费应收', (SELECT ROUND(SUM("物业费"),2) FROM "x_物业费"), '元', 'x_物业费 物业费列合计'
                    UNION ALL SELECT '资金余额最新日报合计', (SELECT ROUND(SUM("本日资金余额(万元)"),2) FROM cash_daily WHERE "日报日期"=(SELECT MAX("日报日期") FROM cash_daily)), '万元', 'cash_daily 最新日报日期各账户本日资金余额合计（万元）'
             ''',
             cols=["指标", "数值", "单位", "口径"], notes={}),
    ]
    for v in views:
        conn.execute('DROP VIEW IF EXISTS "%s"' % v["name"])
        conn.execute(v["sql"])
        conn.commit()
        n = conn.execute('SELECT COUNT(*) FROM "%s"' % v["name"]).fetchone()[0]
        # 样本（自检视图无样本）
        samples = {}
        meta.append(dict(table=v["name"], sheet=v["sheet"], file="自动计算（只读视图）", desc=v["desc"],
                         n=n, cols=v["cols"], notes=v["notes"], samples=samples))
        print("%-20s %-8s rows=%5d cols=%2d" % (v["name"], "对账视图", n, len(v["cols"])))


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
        sp_file = resolve(sp["file"])
        try:
            cols, rows = load_sheet(sp_file, sp["sheet"], sp["hr"], sp.get("skip_rows"), sp.get("drop_cols"), sp.get("cols_rename"), sp.get("rows_to"))
        except Exception as e:
            print("  !! 跳过 %s：%s" % (sp["sheet"], e))
            continue
        kept = [r for r in rows if sp["keep"](r)]
        # 清洗公式错误值（#REF! / #DIV/0! 等）→ None
        kept = [{k: clean_cell(v) for k, v in r.items()} for r in kept]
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
    pday = {}
    for r in prows:
        d = str(r.get("签订日期") or "")
        if d:
            pday[d] = pday.get(d, 0) + 1
    top_day = max(pday.items(), key=lambda kv: kv[1]) if pday else ("", 0)
    pdate_note = "车位合同签订日期。注意：%s 集中填了 %d 条（占 %d/%d，批量登记/导入日，多为占位日期），不等于实际签约日；问“某月签约多少车位/本月签约车位”时需说明此口径，不可直接按签订日期当实际签约" % (
        top_day[0], top_day[1], top_day[1], len(prows)) if (pday and top_day[1] > 0.3 * max(1, len(prows))) else "车位合同签订日期"
    meta.append(dict(table="parking", sheet="合同信息（车位块）", file="【财务销售数据分析-2026.12.21】.xlsx",
                     desc="车位销售合同（合同信息表下半块）：区域、车位号、对应房号、姓名、签订日期、车位价格、签订价格。注意：只含已签约车位（234 个），不是车位总数（总套数 439 个见 kpi / sell_through）；⚠ 与 sales_daily 关联时用 parking.车位号 = sales_daily.房号",
                     n=len(prows), cols=pcols,
                     notes={"车位号": "车位编号（如 A001、B081），已签约车位唯一；关联 sales_daily 时用 parking.车位号 = sales_daily.房号（车位款行的房号存的是车位号）",
                            "车位价格": "车位标价，元", "签订价格": "实际成交价，元（营收口径，合计应等于 19,280,000）", "区域": "人防区/非人防区",
                            "对应房号": "购买人住宅房号（如 1-1-1802）。已签约车位的这个字段非空；sales_daily 车位款行的房号不是这个字段（是车位号），切勿用 对应房号=房号 关联",
                            "签订日期": pdate_note},
                     samples=psamples))
    print("%-18s %-12s rows=%5d cols=%2d" % ("parking", "车位块", len(prows), len(pcols)))
    print("  parking 签订日期最集中: %s x%d" % (top_day[0], top_day[1]))
    print("%-18s %-12s rows=%5d cols=%2d" % ("parking", "车位块", len(prows), len(pcols)))

    # 按收款方汇总的付款视图（pay_detail 不存在时跳过）
    has_pd = conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='pay_detail'").fetchone()
    conn.execute('DROP VIEW IF EXISTS v_pay_by_party')
    if not has_pd:
        print("  !! pay_detail 缺失，跳过 v_pay_by_party")
        conn.close()
        with open(schema_path, "w", encoding="utf-8") as f:
            json.dump(meta, f, ensure_ascii=False, indent=1)
        print("DB ->", DB)
        return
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
    build_views(conn, meta)

    conn.close()
    with open(schema_path, "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False, indent=1)
    print("DB ->", DB)

if __name__ == "__main__":
    main()
