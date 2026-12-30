# -*- coding: utf-8 -*-
"""母版版本归档：把通过体检的母版复制进母版库的 _history 目录，并登记 / 更新 INDEX.md（永不覆盖旧版本）。

用法：
    python archive_master.py <母版.pptx> --slug standard-master --version 2 \
        --source "<源项目 / 来源>" --summary "<改动摘要>" \
        [--note "MASTER_RESULT: PASS（...）"] [--date YYYY-MM-DD] \
        [--library <母版库根目录>] [--no-verify]

规则（与 kernel/masters.md §1 一致）：
  * 唯一母版库默认 ~/DesignAssets/masters（当前用户主目录下；Windows 即
    C:\\Users\\<用户名>\\DesignAssets\\masters）；只有用户明确同意改用映射路径时
    才允许用环境变量 PPT_MASTER_LIBRARY 或 --library 覆盖。库目录不存在 → 直接退出，不静默写到别处。
  * 归档前默认在临时目录用 verify_master_inheritance.py 体检待归档文件；打印
    「MASTER_RESULT: PASS」才继续，否则退出且不写入任何文件。
  * 归档文件名 YYYY-MM-DD_<slug>_vN.pptx（日期 = 该版本定稿日期，默认今天）。
    目标已存在且哈希不同 → 拒绝覆盖并退出（退出码 3）。
  * INDEX.md 只追加；同一 slug 旧的「当前版本」行由脚本改成「历史版本」。
"""
import argparse
import datetime
import hashlib
import os
import shutil
import subprocess
import sys
import tempfile

# 默认母版库 = 当前用户主目录下的 DesignAssets/masters（Windows 即 C:\Users\<用户名>\DesignAssets\masters）。
# 换机器 / 换用户不需要改脚本；确需改道时用环境变量 PPT_MASTER_LIBRARY 或 --library。
DEFAULT_LIBRARY = os.path.join(os.path.expanduser("~"), "DesignAssets", "masters")
HERE = os.path.dirname(os.path.abspath(__file__))
VERIFY = os.path.join(HERE, "verify_master_inheritance.py")
INDEX_NAME = "INDEX.md"
STATUS_CUR = "当前版本"
STATUS_OLD = "历史版本"

INDEX_HEAD = """# 母版历次版本归档索引

> 母版唯一库：`~/DesignAssets/masters`（当前用户主目录）；本目录 `_history` 保存每一版母版的不可变副本，**永不覆盖、永不改写旧文件**。
> 追加方式：`python scripts/archive_master.py <母版.pptx> --slug ... --version N --source ... --summary ...`（流程与规则见技能 `kernel/masters.md` §1）。
> 「状态」列只标当前可用版本；要复用旧版或回滚，把对应文件复制出来用，不要直接在 `_history` 里改。

| 归档日期 | 母版名 | 版本 | 源项目 / 来源 | 改动摘要 | 验收入口 | 状态 | 文件（`_history`） | SHA256 |
|---|---|---|---|---|---|---|---|---|
"""


def sha256(p):
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for c in iter(lambda: f.read(1 << 20), b""):
            h.update(c)
    return h.hexdigest().upper()


def run_verify(src):
    tmp = tempfile.mkdtemp(prefix="master-archive-")
    try:
        shutil.copyfile(src, os.path.join(tmp, "master_only.pptx"))
        env = dict(os.environ)
        env.setdefault("PYTHONIOENCODING", "utf-8")
        r = subprocess.run([sys.executable, VERIFY, tmp], capture_output=True, text=True,
                           encoding="utf-8", errors="replace", env=env)
        out = (r.stdout or "") + (r.stderr or "")
        ok = (r.returncode == 0) and ("MASTER_RESULT: PASS" in out)
        return ok, out
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def clean_cell(s):
    return str(s).replace("|", "／").replace("\r", " ").replace("\n", " ").strip()


def cells_of(line):
    return [c.strip() for c in line.strip().strip("|").split("|")]


def row_of(cells):
    return "| " + " | ".join(cells) + " |"


def main():
    ap = argparse.ArgumentParser(description="归档一版母版到唯一母版库 _history 并登记 INDEX.md")
    ap.add_argument("master", help="待归档的母版 .pptx 路径")
    ap.add_argument("--slug", required=True, help="母版名（不含扩展名），如 standard-master")
    ap.add_argument("--version", required=True, type=int, help="该 slug 的版本号 N（从 1 递增）")
    ap.add_argument("--source", required=True, help="源项目 / 来源")
    ap.add_argument("--summary", required=True, help="改动摘要")
    ap.add_argument("--note", default="", help="验收入口说明（默认：archive_master.py 体检 PASS）")
    ap.add_argument("--date", default="", help="该版本定稿日期 YYYY-MM-DD（默认今天）")
    ap.add_argument("--library", default="", help="母版库根目录（默认取 PPT_MASTER_LIBRARY 或本机固定路径）")
    ap.add_argument("--no-verify", action="store_true", help="跳过现场体检（仅用于已记录 PASS 的基线/补录，必须配 --note）")
    a = ap.parse_args()

    src = os.path.abspath(a.master)
    if not os.path.isfile(src):
        sys.exit("待归档母版不存在：%s" % src)
    if a.slug.lower().endswith(".pptx"):
        a.slug = a.slug[:-5]
    date = a.date or datetime.date.today().strftime("%Y-%m-%d")
    try:
        datetime.datetime.strptime(date, "%Y-%m-%d")
    except ValueError:
        sys.exit("--date 须为 YYYY-MM-DD：%s" % date)
    if a.version < 1:
        sys.exit("--version 须 >= 1")

    lib_raw = a.library or os.environ.get("PPT_MASTER_LIBRARY") or DEFAULT_LIBRARY
    lib = os.path.abspath(lib_raw)
    if not os.path.isdir(lib):
        sys.exit("母版库不存在：%s\n没有母版库路径时不能归档：请先向用户确认母版库在本机的映射/设置，不要写到别处。" % lib)
    hist = os.path.join(lib, "_history")
    os.makedirs(hist, exist_ok=True)
    index_path = os.path.join(hist, INDEX_NAME)
    if not os.path.exists(index_path):
        with open(index_path, "w", encoding="utf-8", newline="\n") as f:
            f.write(INDEX_HEAD)

    if not a.no_verify:
        print("体检中（verify_master_inheritance.py，WPS 渲染对照）...")
        ok, out = run_verify(src)
        if not ok:
            print(out[-2500:])
            sys.exit("体检未打印 MASTER_RESULT: PASS，拒绝归档。先修母版，再归档。")
        note = a.note.strip() or ("MASTER_RESULT: PASS（archive_master.py 体检，%s）" % datetime.date.today().strftime("%Y-%m-%d"))
        print("体检通过：MASTER_RESULT: PASS")
    else:
        note = a.note.strip()
        if not note:
            sys.exit("--no-verify 时必须用 --note 写明已有的验收依据（如 MASTER_RESULT: PASS 的日期与方式）")

    digest = sha256(src)
    name = "%s_%s_v%d.pptx" % (date, a.slug, a.version)
    target = os.path.join(hist, name)

    # 幂等：同一文件已归档则只确保索引行存在
    if os.path.exists(target):
        if sha256(target) == digest:
            print("已存在同哈希归档：%s（不重复复制）" % name)
        else:
            sys.exit("拒绝覆盖：%s 已存在且内容不同。请递增 --version 或换日期，_history 旧版本永不覆盖。" % name)

    # 先读 INDEX，检查是否已有同 slug+版本行
    with open(index_path, "r", encoding="utf-8") as f:
        lines = f.read().splitlines()
    header_seen = False
    existing = False
    new_lines = []
    for ln in lines:
        if ln.startswith("|") and not ln.startswith("|---") and "母版名" not in ln:
            c = cells_of(ln)
            if len(c) >= 9 and c[1] == a.slug:
                if c[2] == "v%d" % a.version or c[2] == str(a.version):
                    existing = True
                if c[6] == STATUS_CUR:
                    c[6] = STATUS_OLD
                    ln = row_of(c)
        new_lines.append(ln)
    if not os.path.exists(target):
        with open(target, "xb") as out_f, open(src, "rb") as in_f:
            shutil.copyfileobj(in_f, out_f)
        print("已归档：%s" % target)
        copied = True
    else:
        copied = False
    if not existing:
        row = [clean_cell(x) for x in (date, a.slug, "v%d" % a.version, a.source, a.summary, note, STATUS_CUR, name, digest)]
        new_lines.append(row_of(row))
        with open(index_path, "w", encoding="utf-8", newline="\n") as f:
            f.write("\n".join(new_lines) + "\n")
        print("已登记 INDEX.md：%s v%d（%s）" % (a.slug, a.version, STATUS_CUR))
    else:
        # 版本行已存在：仍写回旧行状态变更（若有）
        with open(index_path, "w", encoding="utf-8", newline="\n") as f:
            f.write("\n".join(new_lines) + "\n")
        print("INDEX.md 已有该版本行，未重复追加")

    # 回验：归档文件哈希 == 源文件哈希
    ok_hash = sha256(target) == digest
    if not ok_hash:
        sys.exit("归档文件哈希与源不一致")

    # v2.6.5：把该版本同步到母版库根可用文件 <lib>/<slug>.pptx，并由脚本自己复验库根哈希
    # （旧版只写 _history 与 INDEX，库根靠人工复制；输出 copied:true 容易被误读为库根已同步）
    root = os.path.join(lib, a.slug + ".pptx")
    shutil.copyfile(target, root)
    root_hash = sha256(root)
    root_ok = (root_hash == digest)
    print("RESULT_JSON:" + __import__("json").dumps({
        "archived": name, "copied": copied, "sha256": digest,
        "hash_matches_source": ok_hash, "index": index_path,
        "library": lib, "root": root, "root_sha256": root_hash,
        "root_synced": root_ok,
    }, ensure_ascii=False))
    if not root_ok:
        sys.exit("库根同步失败：%s 的 SHA256（%s）与归档副本（%s）不一致" % (root, root_hash, digest))
    print("已同步母版库根：%s（哈希与归档副本一致）" % root)


if __name__ == "__main__":
    main()
