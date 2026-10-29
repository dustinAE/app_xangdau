"""Run on the target OS to create an independent desktop app."""
from pathlib import Path
import os
import shutil
import subprocess
import sys
import sysconfig

if sys.stdout is not None:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

BASE = Path(__file__).resolve().parent
platform_name = {"win32": "Windows", "darwin": "macOS"}.get(sys.platform, "Linux")
destination = BASE / "release" / platform_name
folder = destination / "XangDau_by_Dustin"
single_file = sys.platform == "win32"
work = BASE / "build" / platform_name
command = [sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean",
           "--onefile" if single_file else "--onedir", "--windowed",
           "--name", "XangDau_by_Dustin", "--collect-all", "customtkinter",
           "--add-data", str(BASE / "templates") + os.pathsep + "templates",
           "--distpath", str(folder if single_file else destination), "--workpath", str(work),
           "--specpath", str(work), str(BASE / "app.py")]
# uv's standalone Python may keep Tcl/Tk shared libraries outside ldconfig's paths.
# Include them explicitly so the desktop binary works without the source Python.
if sys.platform.startswith("linux"):
    libdir = Path(sysconfig.get_config_var("LIBDIR"))
    for library in sorted(set(libdir.glob("libtcl*.so*")) | set(libdir.glob("libtk*.so*"))):
        command.extend(["--add-binary", str(library) + os.pathsep + "."])
subprocess.run(command, cwd=BASE, check=True)
# Editable copies are placed beside the executable, outside the bundled resources.
def copy_asset(source, target):
    # Explicit byte copies also support Wine versions without the CopyFile2 API.
    target = Path(target)
    target.write_bytes(Path(source).read_bytes())
    return str(target)


shutil.copytree(BASE / "templates", folder / "templates", dirs_exist_ok=True, copy_function=copy_asset)
copy_asset(BASE / "HUONG_DAN.md", folder / "HUONG_DAN.md")
(folder / "output").mkdir(exist_ok=True)
print(f"\nĐã đóng gói: {folder}")
