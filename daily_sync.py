# -*- coding: utf-8 -*-
"""定时同步（计划任务：每周四 12:00）：用 桌面\【主要台账】 的最新 xlsx 重建库 → 覆盖 docs/ 在线版 → git 提交推送。
用法：python daily_sync.py      （由 Windows 任务计划每周四 12:00 调用；也可手动双击 每日同步在线版.bat）
日志：logs/daily_sync.log
失败策略：重建失败或校验不过就不推送，保留线上旧数据；第二天再试。
"""
import os, sys, io, json, time, shutil, sqlite3, subprocess, contextlib

DIR = os.path.dirname(os.path.abspath(__file__))
os.chdir(DIR)
sys.path.insert(0, DIR)
LOGDIR = os.path.join(DIR, "logs")
os.makedirs(LOGDIR, exist_ok=True)
LOG = os.path.join(LOGDIR, "daily_sync.log")


def log(msg):
    line = "[%s] %s" % (time.strftime("%Y-%m-%d %H:%M:%S"), msg)
    try:
        with open(LOG, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except OSError:
        pass
    try:
        print(line)
    except Exception:
        try:
            sys.stdout.write(line.encode("utf-8", "replace").decode("utf-8") + "\n")
        except Exception:
            pass


def git(*args, env=None):
    """调用 git；用临时文件接输出（任务计划环境里 stdout 管道可能拿不到内容）。"""
    import tempfile
    e = dict(os.environ, GIT_TERMINAL_PROMPT="0")
    if env:
        e.update(env)
    with tempfile.TemporaryFile() as fo, tempfile.TemporaryFile() as fe:
        r = subprocess.run(["git"] + list(args), cwd=DIR, stdout=fo, stderr=fe,
                           stdin=subprocess.DEVNULL, env=e)
        fo.seek(0)
        fe.seek(0)
        out = fo.read().decode("utf-8", "replace") + fe.read().decode("utf-8", "replace")
    return r.returncode, out.strip()


def main():
    tmpdb = os.path.join(DIR, "data", "_daily_tmp.db")
    tmpsch = os.path.join(DIR, "schema_daily_tmp.json")
    for p in (tmpdb, tmpsch):
        if os.path.exists(p):
            os.remove(p)

    import build_db, build_generic  # noqa: F401
    buf = io.StringIO()
    try:
        with contextlib.redirect_stdout(buf):
            build_db.main(tmpdb, tmpsch)
    except Exception as e:
        log("重建失败：%r" % (e,))
        return 2

    # ---- 校验：表数量、住宅签约套数/金额、关键视图 ----
    try:
        conn = sqlite3.connect(tmpdb)
        tables = conn.execute("SELECT COUNT(*) FROM sqlite_master WHERE type='table'").fetchone()[0]
        n_contract = conn.execute('SELECT COUNT(*) FROM contracts WHERE "总合同价款">0').fetchone()[0]
        amt_contract = conn.execute('SELECT ROUND(SUM("总合同价款"),2) FROM contracts WHERE "总合同价款">0').fetchone()[0]
        has_check = conn.execute("SELECT COUNT(*) FROM sqlite_master WHERE name='v_kpi_check'").fetchone()[0]
        conn.close()
    except Exception as e:
        log("校验查询失败：%r" % (e,))
        return 3

    if tables < 60 or not n_contract or not amt_contract or not has_check:
        log("校验不通过（表 %d，签约 %s 套，金额 %s）——本次不推送" % (tables, n_contract, amt_contract))
        return 3

    # ---- 同步到 docs/（在线版）----
    import app as A
    sc = json.load(open(tmpsch, encoding="utf-8"))
    A.SCHEMA.clear()
    A.SCHEMA.extend(sc)
    gen_txt = A.SYS_GEN_HEAD + A.build_schema_text()
    docs = os.path.join(DIR, "docs")
    open(os.path.join(docs, "prompt_gen.txt"), "w", encoding="utf-8").write(gen_txt)
    open(os.path.join(docs, "prompt_ans.txt"), "w", encoding="utf-8").write(A.SYS_ANS)
    shutil.copy2(tmpsch, os.path.join(docs, "schema.json"))
    shutil.copy2(tmpdb, os.path.join(docs, "ledger.db"))
    # 在线版页头显示「数据时间」用：这份快照的生成时间（取库文件修改时间）
    open(os.path.join(docs, "data_time.txt"), "w", encoding="utf-8").write(
        time.strftime("%Y-%m-%d %H:%M", time.localtime(os.path.getmtime(tmpdb))))

    # 本机版也换成新库（app.py 读 data/ledger.db + schema.json），避免本机和线上不一致
    os.makedirs(os.path.join(DIR, "data"), exist_ok=True)
    shutil.copy2(tmpsch, os.path.join(DIR, "schema.json"))
    shutil.copy2(tmpdb, os.path.join(DIR, "data", "ledger.db"))
    for p in (tmpdb, tmpsch):
        if os.path.exists(p):
            os.remove(p)

    # 同步源 xlsx 副本（在线版「台账下载」用）
    try:
        import publish_sources
        publish_sources.main()
    except Exception as e:
        log("发布源 xlsx 失败（不影响数据同步）：%r" % (e,))

    rc, out = git("status", "--porcelain", "docs")
    if not out.strip():
        log("数据没有变化，跳过提交（表 %d 张，住宅已签约 %s 套）" % (tables, n_contract))
        return 0

    rc, out = git("add", "docs")
    if rc != 0:
        log("git add 失败：%s" % out)
        return 4
    msg = "同步台账数据 %s（%d 张表，住宅已签约 %s 套）" % (time.strftime("%Y-%m-%d %H:%M"), tables, n_contract)
    rc, out = git("commit", "-m", msg)
    if rc != 0:
        log("git commit 失败：%s" % out)
        return 4

    env = dict(os.environ, GIT_TERMINAL_PROMPT="0")
    last = ""
    for attempt in range(3):
        rc, out = git("push", "origin", "main", env=env)
        if rc == 0:
            log("已推送 GitHub：%s（表 %d 张，住宅已签约 %s 套，金额 %s）" % (msg, tables, n_contract, amt_contract))
            return 0
        last = out
        time.sleep(15)
    log("git push 失败（3 次）：%s" % last)
    return 5


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    try:
        code = main()
    except Exception:
        import traceback
        log("未捕获异常：\n" + traceback.format_exc())
        code = 9
    sys.exit(code)
