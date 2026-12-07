import sys, time
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
import pandas as pd, numpy as np
import exporter
from merge_core import Condition, merge_tables, fuzzy_map
from merge_core import norm_series

rng = np.random.default_rng(0)
n = 100000
df = pd.DataFrame({"编号":[f"C{i}" for i in range(n)],
                   "姓名":rng.choice(["张三","李四","王五"],n),
                   "金额":rng.random(n)*10000,
                   "备注":rng.choice(["正常","待核对"],n)})
t=time.perf_counter(); exporter.export_xlsx(df,"bench_out.xlsx"); d=time.perf_counter()-t
print(f"导出 {n} 行 x4 列: {d:.2f}s   (v3.1: 25.70s)")

# 模糊 5000x5000 同前缀（v3.1 的最坏场景）
m = 5000
left = [f"甲科技有限公司第{i}分公司".lower() for i in range(m)]
right = [f"甲科技有限公司第{i}分部".lower() for i in range(m)]
t=time.perf_counter(); mp = fuzzy_map(left, right, 0.8); d=time.perf_counter()-t
print(f"模糊 {m}x{m}: {d:.2f}s  命中 {len(mp)}/{m}   (v3.1: 876s)")

# 100 表精确合并
tables=[{"name":f"表{i:03d}","df":pd.DataFrame({"id":[f"K{j}" for j in range(5000)], f"v{i}":range(5000)})} for i in range(100)]
conds=[Condition(i,["id"],i+1,["id"]) for i in range(99)]
t=time.perf_counter(); r=merge_tables(tables,conds,opts={"lower":True,"space":True,"nfkc":True,"numeric":True}); d=time.perf_counter()-t
print(f"100 表 x 5000 行 精确合并: {d:.2f}s  结果 {r.df.shape}")
