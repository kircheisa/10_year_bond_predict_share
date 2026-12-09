import io, os, re
D = r"D:\Python\10_year_bond_show-main\10_year_bond_show-main"
pats = ["torch", "xgboost", "llm_key", "API", "key", "soffice", "msedge", "chrome", "export_ori", "models"]
for sub in ["model_new", "model_nn", "bond_show"]:
    for f in sorted(os.listdir(os.path.join(D, sub))):
        if not f.endswith(".py"):
            continue
        p = os.path.join(D, sub, f)
        lines = io.open(p, encoding="utf-8", errors="replace").read().splitlines()
        hits = [(i + 1, l.strip()[:160]) for i, l in enumerate(lines)
                if any(k.lower() in l.lower() for k in ["torch", "llm_key", "soffice", "msedge", "chrome.exe", "OpenAI", "zhipu", "bigmodel"])]
        print("=====", sub, f, len(lines), "lines")
        for i, l in hits[:15]:
            print("   ", i, l)
