import io, re
D = r"D:\Python\10_year_bond_show-main\10_year_bond_show-main"
files = [
    r"model_new\42_主要因子与LLM解读.py",
    r"model_new\40_最新时点预测.py",
    r"model_new\43_导出PDF.py",
    r"model_new\44_信号对账.py",
]
for f in files:
    p = D + "\\" + f
    lines = io.open(p, encoding="utf-8", errors="replace").read().splitlines()
    print("=" * 20, f, len(lines))
    for i, l in enumerate(lines):
        if re.search(r"key|get_key|requests.post|def main|SystemExit|subprocess|17_|BiGRU|NN_", l):
            print(f"{i+1:4d}: {l.strip()[:170]}")
