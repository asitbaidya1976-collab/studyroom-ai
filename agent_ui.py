with open("agent_ui.py", "r", encoding="utf-8") as f:
    src = f.read()

idx = src.find("def run_agent_turn(")
print(src[idx:idx+4200])