"""公共部分（公司名/地址/抬头）不参与匹配的验收。"""
import os
import sys
import tempfile
import time
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

import pandas as pd

from merge_core import Condition, aligned_run, merge_tables, norm_text

OPT = {"lower": True, "space": True, "nfkc": True, "numeric": True}
ok = True


def check(tag, cond, extra=""):
    global ok
    print(f"  {'PASS' if cond else 'FAIL'}  {tag}  {extra}")
    if not cond:
        ok = False


def title(s):
    print("\n" + "=" * 70)
    print(s)


def run_of(a, b):
    return aligned_run(norm_text(a), norm_text(b))


LONG = "华信通信华南省分公司业务数字化平台系统"
OTHER = "华信通信华南省分公司归档文件系统"
SHORT = "业务数字化平台"

title("1. 公司名：只剥开头")
check("同前缀异业务 → 0（不再靠公司名判同一条）", run_of(LONG, OTHER) == 0, str(run_of(LONG, OTHER)))
check("同前缀 + 短业务名 → 7", run_of(LONG, SHORT) == 7, str(run_of(LONG, SHORT)))
check("完全相同 → 全长", run_of(LONG, LONG) == 19, str(run_of(LONG, LONG)))
check("一方是另一方的前缀 → 10（含关系照算）",
      run_of("华信通信华南省分公司", LONG) == 10, str(run_of("华信通信华南省分公司", LONG)))

title("2. 地址：开头 / 结尾 / 中间 都要当噪声")
check("地址在开头",
      run_of("云岭省临江市青松区建设路200号业务数字化平台系统",
             "云岭省临江市青松区建设路200号归档文件系统") == 0)
check("地址在结尾（带括号注释）",
      run_of("业务数字化平台系统（云岭省临江市青松区）",
             "归档文件系统（云岭省临江市青松区）") == 0)
check("地址夹在中间（两侧都被差异包住）",
      run_of("项目甲-临江市青松区-业务平台", "项目乙-临江市青松区-归档系统") == 0)
check("地址写法不同但业务名一致 → 仍命中",
      run_of("云岭省临江市青松区建设路200号业务数字化平台系统",
             "临江市青松区建设路200号业务数字化平台系统") >= 7,
      str(run_of("云岭省临江市青松区建设路200号业务数字化平台系统",
                 "临江市青松区建设路200号业务数字化平台系统")))

title("3. 信件 / 单据抬头")
check("抬头 + 甲方乙方只差一个字 → 0",
      run_of("尊敬的云岭省临江市甲有限公司：请审阅",
             "尊敬的云岭省临江市乙有限公司：请审阅") == 0)
check("同模板不同单据类型 → 0",
      run_of("甲科技有限公司购销合同", "乙科技有限公司购销合同") == 0)

title("4. 剥完只剩一两个字：差异就是关键字")
for a, b, tag in (("甲科技公司第一分公司", "甲科技公司第二分公司", "第一/第二分公司"),
                  ("XX公司客户管理系统v1", "XX公司客户管理系统v2", "版本号"),
                  ("客户编号A001", "客户编号A002", "编号")):
    check(f"{tag} 达不到 5 级（连续 6 字）", run_of(a, b) < 6, str(run_of(a, b)))

title("5. 该配的仍然配")
check("不同公司名、同业务名", run_of("远通通信东江分公司计费系统",
                                "联达网络南岭分公司计费系统") >= 7,
      str(run_of("远通通信东江分公司计费系统", "联达网络南岭分公司计费系统")))
check("中间插字仍按连续片段算", run_of("业务数字化平台系统", "业务数字平台") == 2)

title("6. 完整合并：3 条右行只有正确的配上（5 级 / 连续 6 字）")
A = pd.DataFrame({"系统名称": [LONG]})
B = pd.DataFrame({"业务系统名称": [OTHER, SHORT], "值": ["不该配", "该配"]})
res = merge_tables([{"name": "A", "df": A}, {"name": "B", "df": B}],
                   [Condition(0, ["系统名称"], 1, ["业务系统名称"], "fuzzy", "all", 0.85, 6)],
                   opts=OPT)
check("结果仍是 1 行", len(res.df) == 1, f"{len(res.df)}")
check("取到「业务数字化平台」", res.df["值"].iloc[0] == "该配", res.df["值"].iloc[0])

title("7. 档位：连 1 级都不会再误配")
for need in range(2, 12):
    r = merge_tables([{"name": "A", "df": A}, {"name": "B", "df": B}],
                     [Condition(0, ["系统名称"], 1, ["业务系统名称"], "fuzzy", "all", 0.85, need)],
                     opts=OPT)
    picked = r.df["值"].iloc[0]
    if need <= 7:            # 「业务数字化平台」只有 7 连
        check(f"连续 {need} 字 → 取到「该配」", picked == "该配", str(picked))
    else:
        check(f"连续 {need} 字 → 不命中（7 连不够）", pd.isna(picked), str(picked))

title("8. 忽略词：地址写法不一致时手动剔除")
AA = pd.DataFrame({"系统名称": ["业务数字化平台系统云岭省临江市青松区",
                            "归档文件系统云岭省临江市青松区"]})
BB = pd.DataFrame({"业务系统名称": ["业务数字化平台系统云岭省临江市青松区",
                              "云岭省临江市青松区归档文件系统"],
                   "值": ["正确1", "正确2"]})
c = [Condition(0, ["系统名称"], 1, ["业务系统名称"], "fuzzy", "all", 0.85, 6)]
raw = merge_tables([{"name": "A", "df": AA}, {"name": "B", "df": BB}], c, opts=OPT)
check("不填忽略词时，尾部地址会造成误配", raw.df["值"].tolist() == ["正确1", "正确1"],
      str(raw.df["值"].tolist()))
o2 = dict(OPT)
o2["ignores"] = ["云岭省临江市青松区"]
fix = merge_tables([{"name": "A", "df": AA}, {"name": "B", "df": BB}], c, opts=o2)
check("填了忽略词后各行对上自己的", fix.df["值"].tolist() == ["正确1", "正确2"],
      str(fix.df["值"].tolist()))
check("忽略词不清洗导出值（原值保留）",
      fix.df["业务系统名称"].iloc[1] == "云岭省临江市青松区归档文件系统",
      fix.df["业务系统名称"].iloc[1])

title("9. 性能不退化（5000 × 5000）")
lk = [f"甲科技有限公司第{i}分公司".lower() for i in range(5000)]
rk = [f"乙科技有限公司第{i}分公司".lower() for i in range(5000)]
for need in (2, 6, 11):
    t = time.perf_counter()
    merge_tables([{"name": "L", "df": pd.DataFrame({"k": lk})},
                  {"name": "R", "df": pd.DataFrame({"k": rk, "v": range(5000)})}],
                 [Condition(0, ["k"], 1, ["k"], "fuzzy", "all", 0.85, need)],
                 opts=OPT)
    d = time.perf_counter() - t
    print(f"  连续 {need} 字：{d:.2f}s")
    check(f"连续 {need} 字耗时 < 40s", d < 40, f"{d:.2f}s")

title("10. 界面：忽略词输入框")
from PyQt5.QtWidgets import QApplication

import ui_main

app = QApplication.instance() or QApplication(sys.argv)
w = ui_main.MainWindow()
check("有忽略词输入框", hasattr(w, "ed_ignore"))
w.ed_ignore.setText("华信通信华南省分公司，云岭省临江市青松区 ; 尊敬的")
opts = w.norm_opts()
check("逗号/分号混用都能切分", opts["ignores"] ==
      ["华信通信华南省分公司", "云岭省临江市青松区", "尊敬的"], str(opts["ignores"]))
w._reset_state()
check("清空全部会重置忽略词", w.ed_ignore.text() == "", w.ed_ignore.text())

print("\n" + "=" * 70)
print("结论:", "全部通过" if ok else "存在失败")
sys.exit(0 if ok else 1)
