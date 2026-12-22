import subprocess, sys, os

STEPS = [
    ("charlotte_agendas.py", ["60"], "results.txt"),
    ("analyze.py", [], None),
    ("money.py", [], None),
    ("report.py", [], None),
    ("patterns.py", [], None),
    ("visualize.py", [], None),
]

def run(script, args):
    print(f"\n=== {script} ===")
    r = subprocess.run([sys.executable, script] + args)
    if r.returncode != 0:
        print(f"FAILED: {script} (exit {r.returncode})")
        sys.exit(r.returncode)

for script, args, redirect in STEPS:
    if not os.path.exists(script):
        print(f"SKIP: {script} not found")
        continue
    if redirect:
        print(f"\n=== {script} ===")
        with open(redirect, "w", encoding="utf-8") as f:
            r = subprocess.run([sys.executable, script] + args, stdout=f)
        if r.returncode != 0:
            print(f"FAILED: {script} (exit {r.returncode})")
            sys.exit(r.returncode)
    else:
        run(script, args)

print("\nPipeline complete.")
