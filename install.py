import sys
import subprocess

# This forces the current Python environment to install the missing packages
print("Installing required packages...")
subprocess.check_call([sys.executable, "-m", "pip", "install", "pywin32", "plyer"])
print("Installation complete!")