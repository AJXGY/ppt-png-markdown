import subprocess
import sys
from pathlib import Path


def main() -> None:
    project_root = Path(__file__).resolve().parent
    icon_arg = []
    if sys.platform == "darwin":
        icon_path = project_root / "icon.icns"
        if icon_path.exists():
            icon_arg = ["--icon", str(icon_path)]
    else:
        icon_path = project_root / "icon.ico"
        if icon_path.exists():
            icon_arg = ["--icon", str(icon_path)]

    is_macos = sys.platform == "darwin"
    mode_arg = "--onedir" if is_macos else "--onefile"

    command = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--windowed",
        mode_arg,
        "--name",
        "ppt_to_markdown",
        *icon_arg,
        str(project_root / "main.py"),
    ]
    subprocess.run(command, check=True)


if __name__ == "__main__":
    main()
