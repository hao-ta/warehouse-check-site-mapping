"""Build the standalone Windows executable from the project directory."""
from pathlib import Path
import subprocess
import sys


def main() -> None:
    project = Path(__file__).resolve().parent
    build = project / 'build'
    build.mkdir(exist_ok=True)

    subprocess.run(
        [sys.executable, '-m', 'PyInstaller', '--noconfirm', '--onefile', '--windowed',
         '--name', 'HuaweiWarehouseChecker',
         '--specpath', str(build), '--workpath', str(build / 'pyinstaller'), 'main.py'],
        cwd=project,
        check=True,
    )


if __name__ == '__main__':
    main()
