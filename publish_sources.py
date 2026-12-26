# -*- coding: utf-8 -*-
"""把 桌面\【主要台账】 的源 xlsx 复制到 docs/files/，供在线版「台账下载」直接下原件。
用法：python publish_sources.py
- 只拷 xlsx/xls/csv，跳过 ~$ 锁文件
- 每次重建 docs/files/files.json 清单（文件名、大小、修改时间、说明）
- docs/files 里已不存在的旧版本文件会被清掉，避免仓库越滚越大
之后 git add docs && commit && push 即可让线上更新。
"""
import os
import sys
import json
import time
import shutil

DIR = os.path.dirname(os.path.abspath(__file__))
SRC_DIR = r"C:\Users\Administrator\Desktop\【主要台账】"
OUT_DIR = os.path.join(DIR, "docs", "files")
MANIFEST = os.path.join(OUT_DIR, "files.json")

# 关键字 -> 说明（按顺序匹配）
DESCS = [
    ("财务销售数据分析", "销售签约、收款、房票等财务销售数据"),
    ("合同成本台账", "项目合同与成本台账"),
    ("税金缴纳明细", "各税种缴纳明细"),
    ("完税证明清单", "完税证明 / 税收缴款书清单"),
    ("证照汇总表", "公司证照汇总"),
    ("资金明细表", "资金收支明细"),
    ("物业收费台账", "物业收费台账"),
]


def desc_for(fn):
    for k, d in DESCS:
        if k in fn:
            return d
    return ""


def human(sz):
    if sz >= 1048576:
        return "%.1f MB" % (sz / 1048576)
    if sz >= 1024:
        return "%.0f KB" % (sz / 1024)
    return "%d B" % sz


def main():
    if not os.path.isdir(SRC_DIR):
        print("源目录不存在：", SRC_DIR)
        return 2
    os.makedirs(OUT_DIR, exist_ok=True)

    items = []
    for fn in sorted(os.listdir(SRC_DIR)):
        if fn.startswith("~$") or fn.startswith("."):
            continue
        if not fn.lower().endswith((".xlsx", ".xls", ".csv")):
            continue
        src = os.path.join(SRC_DIR, fn)
        if not os.path.isfile(src):
            continue
        shutil.copy2(src, os.path.join(OUT_DIR, fn))
        st = os.stat(src)
        items.append({
            "name": fn,
            "size": st.st_size,
            "size_text": human(st.st_size),
            "mtime": time.strftime("%Y-%m-%d %H:%M", time.localtime(st.st_mtime)),
            "desc": desc_for(fn),
        })

    keep = {i["name"] for i in items}
    removed = []
    for fn in os.listdir(OUT_DIR):
        if fn == "files.json":
            continue
        if fn not in keep:
            try:
                os.remove(os.path.join(OUT_DIR, fn))
                removed.append(fn)
            except OSError:
                pass

    data = {"updated": time.strftime("%Y-%m-%d %H:%M:%S"), "files": items}
    with open(MANIFEST, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    print("已发布 %d 个台账原表到 docs/files/：" % len(items))
    for i in items:
        print("  - %s  (%s, %s)" % (i["name"], i["size_text"], i["mtime"]))
    if removed:
        print("清理旧文件：", "、".join(removed))
    return 0


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    sys.exit(main())
