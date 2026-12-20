import tempfile
from copy import deepcopy
from pathlib import Path as P
from time import perf_counter

from test_fit import S, T, W, fit

with tempfile.TemporaryDirectory() as tmp:
    p = P(tmp)
    src = fit.read_doc(S)
    doc = fit.Document(src)
    anchor = doc.paras[-2]
    for i in range(1000):
        item = deepcopy(doc.paras[4])
        item.find(".//" + W + "t").text = f"第 {i + 1} 轮观察。" + fit.text(item)
        anchor.addprevious(item)
    fit.dump(src, doc.root, p / "长样稿.docx")
    start = perf_counter()
    report = fit.run(p / "长样稿.docx", T, p / "输出", clear="D52D21")
    elapsed = perf_counter() - start
    assert report["changed"] == 1010 and len(report["rows"]) == 1012
    print(
        "顶层非空段落",
        len(report["rows"]),
        "调整",
        report["changed"],
        "核对字符",
        report["checked"]["characters"],
        "耗时",
        round(elapsed, 2),
    )
    print("文件大小", [(f.name, f.stat().st_size) for f in (p / "输出").iterdir()])
