import subprocess
import sys
import os

# Get the directory where run_all.py is located
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

def run_script(script_name):
    script_path = os.path.join(SCRIPT_DIR, script_name)
    print(f"\n{'='*60}")
    print(f"Running: {script_name}")
    print('='*60)
    result = subprocess.run([sys.executable, script_path])
    if result.returncode != 0:
        print(f"Error: {script_name} failed with exit code {result.returncode}")
        sys.exit(result.returncode)
    return result.returncode

if __name__ == "__main__":
    run_script("init_database.py")
    run_script("import_to_mysql.py")
    run_script("material_summary.py")
    print(f"\n{'='*60}")
    print("All tasks completed successfully!")
    print('='*60)
