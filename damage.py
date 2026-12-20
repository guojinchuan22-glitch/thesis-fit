import sys
from pathlib import Path as P
from unittest.mock import patch
from zipfile import ZIP_DEFLATED, ZipFile

from test_fit import S, T, fit, inject

if len(sys.argv) != 2:
    raise SystemExit('用法：python damage.py "新的演练结果目录"')
base = P(sys.argv[1])
base.mkdir(parents=True, exist_ok=False)
original = fit.dump


def bad(parts, root, path):
    original(parts, root, path)
    changed = inject(fit.read_doc(path), "number")
    with ZipFile(path, "w", ZIP_DEFLATED) as z:
        for name, value in changed.items():
            z.writestr(name, value)


try:
    with patch.object(fit, "dump", bad):
        fit.run(S, T, base / "拦截演练", clear="D52D21")
except ValueError as e:
    if "第 2 行第 2 列" not in str(e) or (base / "拦截演练").exists():
        raise RuntimeError("拦截位置或输出状态不符合预期") from e
    print(e)
    (base / "改数拦截.txt").write_text(
        "仅用于自制样稿的故障测试。保存时人为将表 1 的 8 改为 9。\n"
        + str(e)
        + "\n未交付异常副本。",
        "utf8",
    )
else:
    raise RuntimeError("错误副本未拦截")
