"""Build and smoke-test the extracted native package on the target OS."""
from pathlib import Path
import hashlib
import urllib.request
import os
import platform
import shutil
import subprocess
import sys
import tempfile


def main():
    os_name = platform.system()
    machine = platform.machine().lower()
    target = {
        ("Linux", "x86_64"): "Linux-x64",
        ("Windows", "amd64"): "Windows-x64",
        ("Darwin", "arm64"): "macOS-Apple-Silicon",
        ("Darwin", "x86_64"): "macOS-Intel",
    }[os_name, machine]
    if len(sys.argv) > 1 and sys.argv[1] != target:
        raise RuntimeError(f"Unexpected architecture: {machine}, {target}")
    print(target, platform.platform(), sys.version, flush=True)
    # Run GUI checks before packaging. The archive is also launched below.
    gui = [sys.executable, "-u", str(Path(__file__).with_name("perf_gui.py"))]
    if os_name == "Linux" and not os.environ.get("DISPLAY"):
        gui = ["xvfb-run", "-a"] + gui
    subprocess.run(gui, check=True, timeout=300)
    print("PASS:", target, "GUI, rendering and batch", flush=True)
    command = [sys.executable, "-m", "PyInstaller", "--clean", "--noconfirm",
               "--windowed", "--name", "MiniAcro", "--collect-data", "docx",
               "--collect-all", "pymupdf", "--exclude-module", "tkinter"]
    if os_name != "Linux":
        command.extend(["--collect-data", "docx2pdf", "--copy-metadata", "docx2pdf"])
    if os_name == "Darwin":
        command.extend(["--osx-bundle-identifier", "com.github.jackminfunny.miniacro"])
    hashes = {'rus.traineddata': 'e16e5e036cce1d9ec2b00063cf8b54472625b9e14d893a169e2b0dedeb4df225', 'eng.traineddata': '7d4322bd2a7749724879683fc3912cb542f19906c83bcc1a52132556427170b2', 'LICENSE': 'cfc7749b96f63bd31c3c42b5c471bf756814053e847c10f3eb003417bc523d30'}
    directory = Path("build/ocr/tessdata").resolve()
    directory.mkdir(parents=True, exist_ok=True)
    for filename, digest in hashes.items():
        dest = directory / filename
        if dest.exists() and hashlib.sha256(dest.read_bytes()).hexdigest() == digest:
            continue
        url = "https://raw.githubusercontent.com/tesseract-ocr/tessdata_fast/4.1.0/" + filename
        with urllib.request.urlopen(url, timeout=60) as response:  # nosec B310
            data = response.read()
        if hashlib.sha256(data).hexdigest() != digest:
            raise RuntimeError(f"Bad OCR data: {filename}")
        dest.write_bytes(data)
    command.extend(["--add-data", f"{directory}{os.pathsep}tessdata"])
    subprocess.run(command + ["Miniacro.py"], check=True)
    out = Path("release").resolve()
    out.mkdir(exist_ok=True)
    name = str(out / ("MiniAcro-" + target))
    with tempfile.TemporaryDirectory() as td:
        folder = Path(td) / "Проверка MiniAcro"
        folder.mkdir()
        if os_name == "Darwin":
            archive = name + ".zip"
            subprocess.run(["ditto", "-c", "-k", "--sequesterRsrc", "--keepParent",
                            "dist/MiniAcro.app", archive], check=True)
            subprocess.run(["ditto", "-x", "-k", archive, str(folder)], check=True)
            executable = folder / "MiniAcro.app/Contents/MacOS/MiniAcro"
        else:
            fmt = "zip" if os_name == "Windows" else "gztar"
            archive = shutil.make_archive(name, fmt, root_dir="dist", base_dir="MiniAcro")
            if os_name == "Linux":
                subprocess.run(["tar", "-xzf", archive, "-C", str(folder)], check=True)
            else:
                shutil.unpack_archive(archive, folder)
            executable = folder / "MiniAcro" / ("MiniAcro.exe" if os_name == "Windows" else "MiniAcro")
        env = os.environ.copy()
        for key in ("PYTHONHOME", "PYTHONPATH", "QT_QPA_PLATFORM", "QT_PLUGIN_PATH"):
            env.pop(key, None)
        for flag in ("--selftest", "--desktop-check"):
            cmd = [str(executable), flag]
            if os_name == "Linux" and not env.get("DISPLAY"):
                cmd = ["xvfb-run", "-a"] + cmd
            subprocess.run(cmd, check=True, timeout=120, cwd=folder, env=env)
            print("PASS:", target, flag, flush=True)
    print("Verified", archive, Path(archive).stat().st_size, "bytes")


if __name__ == "__main__":
    main()
