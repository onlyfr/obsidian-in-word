"""Registration and lifetime of Word instances owned exclusively by the test."""
from contextlib import contextmanager
from pathlib import Path
import os
import shutil
import subprocess
import winreg

import win32api
import win32com.client
import win32event
import win32process


@contextmanager
def owned_word(hidden=False):
    word = win32com.client.DispatchEx("Word.Application")
    handle = None
    try:
        if hidden:
            word.DisplayAlerts = 0
        else:
            word.Visible = True
        doc = word.Documents.Add(Visible=not hidden)
        _, pid = win32process.GetWindowThreadProcessId(doc.ActiveWindow.Hwnd)
        handle = win32api.OpenProcess(0x00100000,False,pid)
        yield word,doc,pid
    finally:
        try:
            word.Quit(0)
            if handle and win32event.WaitForSingleObject(handle,45000) != win32event.WAIT_OBJECT_0:
                raise RuntimeError("Owned Word process did not finish closing")
        finally:
            if handle:
                handle.Close()


def register_fixture(cleanup,dll):
    package = dll.parent
    upgrade_file = None
    register = ["powershell.exe","-NoProfile","-ExecutionPolicy","Bypass","-File",str(dll.parent / "register.ps1")]
    # The fixture may only register a fresh copy, never uninstall an existing user's add-in.
    for key_name in (r"Software\Classes\ObsidianInWord.NativePane",r"Software\Classes\ObsidianInWord.NativeEditorControl",
                     r"Software\Microsoft\Office\Word\Addins\ObsidianInWord.NativePane"):
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER,key_name):
                raise RuntimeError("Native add-in is already registered")
        except FileNotFoundError:
            pass
    # Optional previous release directory, built or extracted from a published native ZIP.
    # Both versions occupy the same disposable install path, as in a real update.
    previous = os.environ.get("OIW_PREVIOUS_NATIVE_PACKAGE")
    if previous:
        current = package.with_name("current-release")
        shutil.copytree(package,current)
        shutil.copytree(previous,package,dirs_exist_ok=True)
        subprocess.run(register,check=True)
        cleanup.callback(subprocess.run,register+["-Remove"],check=True)
        with owned_word() as (_,old_doc,_pid):
            hwnd = old_doc.ActiveWindow.Hwnd
            old_doc.Content.Text = "Upgrade fixture"
            old_doc.Content.Select()
            subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                            str(hwnd),"Upgrade fixture","-Open"],check=True,timeout=45)
            upgrade_file = package.parent/"upgrade.docx"
            old_doc.SaveAs2(str(upgrade_file),FileFormat=16)
        shutil.copytree(current,package,dirs_exist_ok=True)
        subprocess.run(register,check=True)
    else:
        subprocess.run(register,check=True)
        cleanup.callback(subprocess.run,register+["-Remove"],check=True)
    subprocess.run(register,check=True)
    return upgrade_file


def check_unregistered():
    for key_name in (r"Software\Classes\ObsidianInWord.NativePane",r"Software\Classes\ObsidianInWord.NativeEditorControl",
                     r"Software\Microsoft\Office\Word\Addins\ObsidianInWord.NativePane",
                     r"Software\Classes\CLSID\{EA0FD484-E7CD-4CBE-BA43-C3379B613B9C}",
                     r"Software\Classes\CLSID\{76BB8C3A-746A-4C5D-A9EC-6066B73F4C8A}"):
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER,key_name):
                raise RuntimeError("Test registration remained after removal")
        except FileNotFoundError:
            pass
