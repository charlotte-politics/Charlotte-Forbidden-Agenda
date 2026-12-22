import sys
import os
import shutil

print("Python version:", sys.version.split()[0])
print("Interpreter:   ", sys.executable)

on_path = shutil.which("python")
print("On PATH:       ", on_path if on_path else "NO - python not found on PATH")

packages = ["openpyxl", "pypdf", "plotly", "bs4", "curl_cffi"]
for name in packages:
    try:
        __import__(name)
        print(f"Package {name:10s} OK")
    except ImportError:
        print(f"Package {name:10s} MISSING")
