import sys
import subprocess
import importlib.metadata
import os
import importlib.util

# Define required packages with specific versions
required_packages = {
    "pdfplumber": "0.11.5",
    "pandas": "2.2.3",
    "xlsxwriter": "3.2.2",
    "PyPDF2": "3.0.1",
    "openpyxl": "3.1.5",
    "pywin32": "308"
}

def upgrade_pip():
    """Upgrades pip only if a newer version is available (with output)."""
    try:
        print("Checking for pip updates...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "--upgrade", "pip"])
    except Exception as e:
        print(f"WARNING: Failed to upgrade pip. Continuing... ({e})")

def check_and_install():
    """Checks for missing or outdated packages and installs them with full output."""
    missing_packages = []
    pywin32_installed = False
    
    for package, required_version in required_packages.items():
        try:
            installed_version = importlib.metadata.version(package)
            if installed_version != required_version:
                missing_packages.append(f"{package}=={required_version}")
        except importlib.metadata.PackageNotFoundError:
            missing_packages.append(f"{package}=={required_version}")

    if missing_packages:
        print(f"\nInstalling/updating packages: {', '.join(missing_packages)}\n")
        subprocess.check_call([sys.executable, "-m", "pip", "install", *missing_packages])

        # Check if pywin32 was installed/updated
        if any("pywin32" in pkg for pkg in missing_packages):
            pywin32_installed = True
    else:
        print("\nAll dependencies are already installed and up to date.\n")

    # If pywin32 was installed or updated, run pywin32_postinstall
    # if pywin32_installed:
        # run_pywin32_postinstall()

def run_pywin32_postinstall():
    """Runs the pywin32 post-installation script to ensure proper registration."""
    print("\nRunning pywin32_postinstall...\n")
    try:
        subprocess.check_call([sys.executable, "-m", "pywin32_postinstall"])
        print("\npywin32_postinstall completed successfully.\n")
    except subprocess.CalledProcessError as e:
        print(f"\nERROR: pywin32_postinstall failed with exit code {e.returncode}\n")
    except Exception as e:
        print(f"\nERROR: An unexpected error occurred while running pywin32_postinstall: {e}\n")

def get_sanitized_python_executable():
    python_exec = os.path.normpath(sys.executable)  # Normalize backslashes
    python_exec = python_exec.strip().strip('"')  # Remove leading/trailing spaces or quotes

    if " " in python_exec:
        python_exec = f'"{python_exec}"'  # Ensure it's wrapped in quotes if it contains spaces

    return python_exec

def run_script(name, args=None):
    script_path = os.path.normpath(os.path.join(os.path.dirname(os.path.abspath(__file__)), name))
    python_exec = get_sanitized_python_executable()

    if not os.path.exists(script_path):
        print(f"\nERROR: {name} not found at path: {script_path}\n")
        return

    if args is None:
        args = sys.argv[1:]
    elif isinstance(args, str):
        args = [args]

    args = [arg.strip().strip('"') for arg in args]  
    args = [os.path.normpath(arg) for arg in args]  

    try:
        subprocess.run([python_exec, script_path, *args], check=True)
    except FileNotFoundError:
        print(f"\nERROR: File not found - {script_path}\n")
    except subprocess.CalledProcessError as e:
        print(f"\nERROR: Subprocess returned non-zero exit status {e.returncode}\n")
    except Exception as e:
        print(f"\nERROR: An unexpected error occurred: {e}\n")

if __name__ == "__main__":
    upgrade_pip()
    check_and_install()
    run_script("PDF_READER.py",sys.argv[1:])