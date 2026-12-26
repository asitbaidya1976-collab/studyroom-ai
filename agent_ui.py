import os

print("Files:", os.listdir("."))
target = "agent_ui_merged.py"
if not os.path.exists(target):
    # Reconstruct from agent_ui_v32.py or agent_ui.py if needed
    base = "agent_ui_v32.py" if os.path.exists("agent_ui_v32.py") else "agent_ui.py"
    with open(base, "r", encoding="utf-8") as f:
        data = f.read()
    with open(target, "w", encoding="utf-8") as f:
        f.write(data)
    print("Reconstructed", target)
else:
    with open(target, "r", encoding="utf-8") as f:
        data = f.read()
    print("Found", target, "lines:", len(data.splitlines()), "bytes:", len(data.encode("utf-8")))