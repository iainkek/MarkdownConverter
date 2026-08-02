"""
One-time setup script for Markdown Converter.
Installs Calibre Portable + DeDRM plugin, then places the converter alongside it.
"""

import os
import sys
import shutil
import subprocess
import tempfile
import tkinter as tk
from tkinter import messagebox, filedialog
from pathlib import Path
import zipfile


def get_bundle_dir():
    """Get the directory where this exe/script lives (works for both PyInstaller and script)."""
    if getattr(sys, 'frozen', False):
        return Path(sys._MEIPASS)
    return Path(__file__).parent


def get_exe_dir():
    """Get the directory of the running executable."""
    if getattr(sys, 'frozen', False):
        return Path(sys.executable).parent
    return Path(__file__).parent


def find_calibre_in_dir(directory):
    """Check if a directory contains a Calibre Portable installation."""
    d = Path(directory)
    # Calibre Portable structure: Calibre Portable/Calibre/ebook-convert.exe
    for pattern in [
        d / "Calibre" / "ebook-convert.exe",
        d / "ebook-convert.exe",
        d / "Calibre Portable" / "Calibre" / "ebook-convert.exe",
    ]:
        if pattern.exists():
            return pattern.parent
    return None


def install_dedrm(calibre_dir, dedrm_zip_path):
    """Install DeDRM plugin into Calibre using calibre-customize."""
    customize_exe = calibre_dir / "calibre-customize.exe"
    if not customize_exe.exists():
        return False, "calibre-customize.exe not found"

    try:
        result = subprocess.run(
            [str(customize_exe), "-a", str(dedrm_zip_path)],
            capture_output=True, text=True, timeout=60
        )
        if result.returncode == 0:
            return True, "DeDRM plugin installed successfully"
        return False, f"calibre-customize failed: {result.stderr}"
    except Exception as e:
        return False, str(e)


def run_setup():
    root = tk.Tk()
    root.withdraw()

    bundle_dir = get_bundle_dir()
    exe_dir = get_exe_dir()

    # Check for the Calibre portable installer and DeDRM plugin
    calibre_installer = exe_dir / "calibre-portable-installer.exe"
    dedrm_zip = exe_dir / "DeDRM_plugin.zip"
    converter_exe = exe_dir / "MarkdownConverter.exe"

    if not calibre_installer.exists():
        messagebox.showerror("Setup Error",
            f"calibre-portable-installer.exe not found in:\n{exe_dir}\n\n"
            "Make sure all setup files are in the same folder.")
        sys.exit(1)

    if not dedrm_zip.exists():
        messagebox.showerror("Setup Error",
            f"DeDRM_plugin.zip not found in:\n{exe_dir}\n\n"
            "Make sure all setup files are in the same folder.")
        sys.exit(1)

    # Step 1: Ask where to install
    messagebox.showinfo("Markdown Converter Setup",
        "This will set up Markdown Converter with Calibre for EPUB support.\n\n"
        "Step 1: Choose where to install everything.\n"
        "Step 2: The Calibre Portable installer will open — just click the extract button.\n"
        "Step 3: DeDRM plugin will be installed automatically.\n\n"
        "Click OK to begin.")

    install_dir = filedialog.askdirectory(
        title="Choose installation folder (e.g. C:\\MarkdownConverter)")
    if not install_dir:
        sys.exit(0)

    install_path = Path(install_dir)
    install_path.mkdir(parents=True, exist_ok=True)

    # Step 2: Copy the Calibre installer to the install directory and run it
    target_installer = install_path / "calibre-portable-installer.exe"
    if not target_installer.exists():
        shutil.copy2(calibre_installer, target_installer)

    messagebox.showinfo("Install Calibre Portable",
        f"The Calibre Portable installer will now open.\n\n"
        f"IMPORTANT: When it asks where to extract, choose:\n"
        f"{install_path}\n\n"
        f"Then click the Extract button and wait for it to finish.\n"
        f"Click OK when you're ready.")

    # Run the Calibre portable installer
    subprocess.Popen([str(target_installer)], cwd=str(install_path))

    # Wait for user to finish the Calibre install
    while True:
        calibre_dir = find_calibre_in_dir(install_path)
        if calibre_dir:
            break
        result = messagebox.askretrycancel("Waiting for Calibre",
            "Calibre Portable hasn't been detected yet.\n\n"
            f"Looking in: {install_path}\n\n"
            "If the Calibre installer is still running, click Retry.\n"
            "If you've finished installing, click Retry to scan again.")
        if not result:
            sys.exit(0)

    # Step 3: Install DeDRM plugin
    success, msg = install_dedrm(calibre_dir, dedrm_zip)
    if success:
        status_dedrm = "DeDRM plugin installed successfully!"
    else:
        status_dedrm = f"DeDRM plugin installation failed: {msg}\n(You can install it manually later via Calibre > Preferences > Plugins)"

    # Step 4: Copy MarkdownConverter.exe to install directory
    if converter_exe.exists():
        dest = install_path / "MarkdownConverter.exe"
        shutil.copy2(converter_exe, dest)
        status_converter = f"MarkdownConverter.exe copied to {dest}"
    else:
        status_converter = "MarkdownConverter.exe not found in setup folder — copy it manually."

    # Step 5: Create desktop shortcut
    desktop = Path.home() / "Desktop"
    shortcut_target = install_path / "MarkdownConverter.exe"
    try:
        # Use PowerShell to create shortcut
        ps_script = f'''
$ws = New-Object -ComObject WScript.Shell
$sc = $ws.CreateShortcut("{desktop}\\Markdown Converter.lnk")
$sc.TargetPath = "{shortcut_target}"
$sc.WorkingDirectory = "{install_path}"
$sc.Description = "Convert files to Markdown"
$sc.Save()
'''
        subprocess.run(["powershell", "-Command", ps_script],
                       capture_output=True, timeout=10)
        status_shortcut = "Desktop shortcut created!"
    except Exception:
        status_shortcut = "Could not create desktop shortcut (create one manually)."

    # Step 6: Save Calibre path for the converter to find
    config_path = install_path / "calibre_path.txt"
    config_path.write_text(str(calibre_dir), encoding="utf-8")

    # Clean up the installer exe from install dir
    try:
        target_installer.unlink(missing_ok=True)
    except Exception:
        pass

    messagebox.showinfo("Setup Complete!",
        f"Installation finished!\n\n"
        f"Calibre: {calibre_dir}\n"
        f"{status_dedrm}\n\n"
        f"{status_converter}\n"
        f"{status_shortcut}\n\n"
        f"You can now launch Markdown Converter from your desktop!")

    root.destroy()


if __name__ == "__main__":
    run_setup()
