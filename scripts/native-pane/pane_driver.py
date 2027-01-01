"""Shared controls for the desktop ribbon and the invisible Word fixture."""
import subprocess
from pathlib import Path

from word_session import hidden_session


def pane_actions(doc):
    if hidden_session.get():
        from hidden_pane import actions
        return actions(doc.Application,doc)

    def click(*args,timeout=60):
        subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                        str(doc.ActiveWindow.Hwnd),*args],check=True,timeout=timeout)
    return click


def open_document(word,*args,**kwargs):
    return word.Documents.Open(*args,Visible=not hidden_session.get(),**kwargs)
