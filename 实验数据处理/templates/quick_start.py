"""
快速数据处理模板 —— 改三处就能用：
  1. DATA_PATH —— 你的数据文件路径
  2. load_data() —— 按你的文件格式调整读取方式
  3. process() —— 换成你自己的分析逻辑
"""
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib
matplotlib.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei']
matplotlib.rcParams['axes.unicode_minus'] = False
from pathlib import Path

# ============================================================
# 1. 配置区 —— 改这里
# ============================================================
DATA_PATH = Path(__file__).parent.parent / "data" / "你的数据文件.csv"
OUTPUT_DIR = Path(__file__).parent.parent / "output"

# ============================================================
# 2. 数据加载 —— 按文件格式调整
# ============================================================
def load_data(path: Path) -> pd.DataFrame:
    if path.suffix == ".csv":
        return pd.read_csv(path)
    elif path.suffix in (".xlsx", ".xls"):
        return pd.read_excel(path)
    else:
        raise ValueError(f"不支持的文件格式: {path.suffix}")

# ============================================================
# 3. 数据处理 —— 换成你的分析逻辑
# ============================================================
def process(df: pd.DataFrame) -> pd.DataFrame:
    # 示例：基础统计
    print("数据概览：")
    print(df.describe())
    print(f"\n缺失值：\n{df.isnull().sum()}")
    return df

# ============================================================
# 4. 可视化 —— 按需修改
# ============================================================
def plot(df: pd.DataFrame, output_dir: Path):
    output_dir.mkdir(parents=True, exist_ok=True)

    # 示例：数值列的直方图
    num_cols = df.select_dtypes(include="number").columns
    if len(num_cols) == 0:
        print("没有数值列，跳过绘图")
        return

    df[num_cols].hist(figsize=(12, 8), bins=20)
    plt.suptitle("数据分布概览")
    plt.tight_layout()
    plt.savefig(output_dir / "histograms.png", dpi=150)
    plt.close()
    print(f"图表已保存到 {output_dir}")

# ============================================================
# 5. 主流程
# ============================================================
if __name__ == "__main__":
    print(f"加载数据: {DATA_PATH}")
    df = load_data(DATA_PATH)
    df = process(df)
    plot(df, OUTPUT_DIR)
    print("完成。")
