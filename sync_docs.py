# -*- coding: utf-8 -*-
"""把最新的台账库同步到 docs/（GitHub Pages 在线版用）。
用法：python sync_docs.py
读取 data/ 下最新的 ledger_v*.db 与其同名 schema_v*.json，覆盖 docs/ 的 ledger.db、schema.json，
并用 app.py 的口径重生成 prompt_gen.txt（含 schema 说明）/ prompt_ans.txt。
之后 git add docs && git commit && git push 即可让线上更新。
"""
import os, sys, glob, json, shutil, time

DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, DIR)
os.chdir(DIR)

# 找最新的库
cands = glob.glob(os.path.join(DIR, "data", "ledger*.db"))
db_path = max(cands, key=os.path.getmtime)

base = os.path.basename(db_path)
if base.startswith("ledger_v"):
    stamp = base[len("ledger_"):-len(".db")]          # v1_103217
    sch_path = os.path.join(DIR, "schema_%s.json" % stamp)
else:
    sch_path = os.path.join(DIR, "schema.json")
if not os.path.exists(sch_path):
    sch_path = os.path.join(DIR, "schema.json")

import app as A

sc = json.load(open(sch_path, encoding="utf-8"))
A.SCHEMA.clear()
A.SCHEMA.extend(sc)
gen_txt = A.SYS_GEN_HEAD + A.build_schema_text()

docs = os.path.join(DIR, "docs")
open(os.path.join(docs, "prompt_gen.txt"), "w", encoding="utf-8").write(gen_txt)
open(os.path.join(docs, "prompt_ans.txt"), "w", encoding="utf-8").write(A.SYS_ANS)
shutil.copy2(sch_path, os.path.join(docs, "schema.json"))
shutil.copy2(db_path, os.path.join(docs, "ledger.db"))
# 在线版页头显示「数据时间」用：这份快照的生成时间（取库文件修改时间）
open(os.path.join(docs, "data_time.txt"), "w", encoding="utf-8").write(
    time.strftime("%Y-%m-%d %H:%M", time.localtime(os.path.getmtime(db_path))))

print("已同步：")
print("  库   :", base, "->", os.path.join("docs", "ledger.db"), "(%.2f MB)" % (os.path.getsize(db_path) / 1048576))
print("  结构 :", os.path.basename(sch_path), "->", os.path.join("docs", "schema.json"), "表数", len(sc))
print("  提示词: prompt_gen.txt %d 字" % len(gen_txt))
print("  数据时间:", time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(os.path.getmtime(db_path))))

# 顺带把源 xlsx 副本同步到 docs/files/（在线版「台账下载」）
try:
    import publish_sources
    publish_sources.main()
except Exception as e:
    print("  源 xlsx 发布失败（不影响数据同步）：%r" % (e,))
