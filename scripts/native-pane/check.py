"""Temporarily register the native prototype in HKCU for an owned, blank desktop Word instance."""
from contextlib import ExitStack
from pathlib import Path
import json
from urllib.parse import quote
import subprocess
import winreg

import win32com.client
import win32api
import win32event
import win32process

repo = Path(__file__).resolve().parents[2]
dll = repo / "native/word-addin/bin/Release/net48/ObsidianInWord.NativePane.dll"
assert dll.exists() and (dll.parent / "editor/index.html").exists()
for process in ("WINWORD.EXE", "ObsidianInWord.exe"):
    if process.lower().encode() in subprocess.check_output(["tasklist", "/fi", "imagename eq " + process]).lower():
        raise SystemExit("Close Word and the companion before this owned-fixture test.")

with ExitStack() as cleanup:
    def create(path, values):
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path):
                raise RuntimeError("Test registration already exists: " + path)
        except FileNotFoundError:
            pass
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, path) as key:
            cleanup.callback(winreg.DeleteKey, winreg.HKEY_CURRENT_USER, path)
            for name, value in values.items():
                kind = winreg.REG_DWORD if isinstance(value, int) else winreg.REG_SZ
                winreg.SetValueEx(key, name, 0, kind, value)

    for name, cls, guid in (
        ("NativePane", "Addin", "{EA0FD484-E7CD-4CBE-BA43-C3379B613B9C}"),
        ("NativeEditorControl", "EditorControl", "{76BB8C3A-746A-4C5D-A9EC-6066B73F4C8A}"),
    ):
        prog = "ObsidianInWord." + name
        base = "Software\\Classes\\CLSID\\" + guid
        create(base, {"": prog})
        create(base + "\\InprocServer32", {"": "mscoree.dll", "CodeBase": dll.as_uri(),
               "Class": "ObsidianInWord.NativePane." + cls, "ThreadingModel": "Both",
               "Assembly": "ObsidianInWord.NativePane, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null",
               "RuntimeVersion": "v4.0.30319"})
        create(base + "\\ProgId", {"": prog})
        if name == "NativeEditorControl":
            create(base + "\\Control", {})
        create("Software\\Classes\\" + prog, {"": prog})
        create("Software\\Classes\\" + prog + "\\CLSID", {"": guid})
    create(r"Software\Microsoft\Office\Word\Addins\ObsidianInWord.NativePane",
           {"LoadBehavior": 3, "FriendlyName": "Obsidian native pane prototype"})
    word = win32com.client.DispatchEx("Word.Application")
    process_handle = None
    try:
        word.Visible = True
        doc = word.Documents.Add()
        _, pid = win32process.GetWindowThreadProcessId(doc.ActiveWindow.Hwnd)
        process_handle = win32api.OpenProcess(0x00100000,False,pid)  # SYNCHRONIZE
        cleanup.callback(process_handle.Close)
        doc.Content.Text = "Before normal bold end\r\rsecond line after"
        doc.Range(14,18).Font.Bold = True
        doc.Range(7,35).Select()
        before = (doc.Content.Text, doc.Range(14,18).Font.Bold, word.Selection.Start, word.Selection.End, doc.Saved)
        subprocess.run(["powershell.exe", "-NoProfile", "-File", str(Path(__file__).with_name("open.ps1")),
                        str(doc.ActiveWindow.Hwnd)], check=True, timeout=45)
        assert before == (doc.Content.Text, doc.Range(14,18).Font.Bold, word.Selection.Start, word.Selection.End, doc.Saved)
        table = doc.Tables.Add(doc.Range(doc.Content.End-1,doc.Content.End-1),2,2)
        table.Cell(1,1).Range.InsertBefore("Alpha")
        for row,col,text in [(1,2,"Bold"),(2,1,"Italic"),(2,2,"Plain")]:
            table.Cell(row,col).Range.InsertBefore(text)
        table.Cell(1,2).Range.Font.Bold = True
        table.Cell(2,1).Range.Font.Italic = True
        table.Cell(2,2).Shading.BackgroundPatternColor = 65535
        def neighbors():
            return [(cell.Range.Text,cell.Range.Font.Bold,cell.Range.Font.Italic,cell.Range.Font.Name,
                     cell.Range.Font.Size,cell.Shading.BackgroundPatternColor,cell.Width)
                    for cell in (table.Cell(1,2),table.Cell(2,2))]
        untouched = neighbors()
        for expected in ("| Alpha", "Word 표 1 · 텍스트로 복사"):
            if expected.startswith("Word"):
                table.Cell(1,1).Merge(table.Cell(1,2))
            table.Range.Select()
            original = (doc.Content.Text,word.Selection.Start,word.Selection.End,doc.Saved)
            subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                            str(doc.ActiveWindow.Hwnd),expected],check=True,timeout=30)
            if expected.startswith("|"):
                assert table.Cell(1,1).Range.Text == "Bold Italic Strike Code Link\r\x07", repr(table.Cell(1,1).Range.Text)
                assert doc.Content.Text == original[0].replace("Alpha","Bold Italic Strike Code Link").replace("Italic\r\x07","Updated\r\x07")
                start = table.Cell(1,1).Range.Start
                assert doc.Range(start,start+4).Font.Bold
                assert doc.Range(start+5,start+11).Font.Italic
                assert doc.Range(start+12,start+18).Font.StrikeThrough
                assert doc.Range(start+19,start+23).Font.Name == "Consolas"
                assert table.Cell(1,1).Range.Hyperlinks.Count == 1
                table.Range.Select()
                subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                                str(doc.ActiveWindow.Hwnd),"**Bold** _Italic_ ~~Strike~~ `Code` [Link](https://example.com"],check=True,timeout=30)
                assert neighbors() == untouched
                assert doc.Undo()
                assert doc.Content.Text == original[0] and neighbors() == untouched
                assert doc.Redo()
                assert table.Cell(1,1).Range.Hyperlinks.Count == 1 and neighbors() == untouched
                first = doc.ActiveWindow
                second = word.Documents.Add()
                second.Content.Text = "Second window draft"
                second.Range(7,13).Font.Bold = True
                second.Content.Select()
                subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                                str(second.ActiveWindow.Hwnd),"Second **window** draft","-Open"],check=True,timeout=45)
                first.Activate()
                subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                                str(first.Hwnd),"**Bold** _Italic_ ~~Strike~~ `Code` [Link](https://example.com","-Existing"],check=True,timeout=30)
                assert second.Content.Text == "Second window draft\r"
                second.Close(0)
                # Alternate accepted reads with refusals so stale status cannot pass a case.
                for case,selection,message in (
                    ("caret",doc.Range(0,0),"본문에서 일반 문단의 텍스트를 선택하세요."),
                    ("partial cell",doc.Range(start,start+2),"표 안을 읽으려면 표 전체를 선택하세요."),
                    ("whole cell",table.Cell(2,1).Range,"표 안을 읽으려면 표 전체를 선택하세요."),
                    ("body and table",doc.Range(0,table.Range.End),"표 안을 읽으려면 표 전체를 선택하세요."),
                ):
                    doc.Range(0,6).Select()
                    def read_expected(status):
                        subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                                        str(first.Hwnd),status],check=True,timeout=30)
                    read_expected("불러오기 완료")
                    selection.Select()
                    state = (doc.Content.Text,word.Selection.Start,word.Selection.End,doc.Saved,neighbors())
                    read_expected(message)
                    assert state == (doc.Content.Text,word.Selection.Start,word.Selection.End,doc.Saved,neighbors()), case
                    print("PASS: selection boundary",case)
                print("PASS: multi-cell apply preserved untouched cells and formatting")
            else:
                assert original == (doc.Content.Text,word.Selection.Start,word.Selection.End,doc.Saved)
        doc.Content.Text = "Picture fixture"
        picture = doc.InlineShapes.AddPicture(str(repo / "native/windows-host/ribbon/icon16.png"),False,True,doc.Range(0,0))
        pane = ["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
        for alt,expected in [("photo","일반 그림은 Word 원본으로 유지합니다."),
                             ("owb:math:01234567 x^2","$x^2$"),
                             ("owb:math:01234567:d x^2","$$"),
                             ("owb:math:01234567 x…","그림 설명에 전체 수식이 없어 원본을 유지합니다.")]:
            picture.AlternativeText = alt
            picture.Range.Select()
            state = doc.Content.Text,doc.Saved,word.Selection.Start,word.Selection.End
            subprocess.run([*pane,expected],check=True,timeout=30)
            assert doc.InlineShapes.Count == 1 and picture.AlternativeText == alt
            assert state == (doc.Content.Text,doc.Saved,word.Selection.Start,word.Selection.End)
        latex = "+".join(["x"]*100)
        payload = quote(json.dumps({"01234567":{"kind":"mathimg","html":"","latex":latex}}),safe="")
        part = doc.CustomXMLParts.Add('<sidecar xmlns="urn:obsidian-in-word:sidecar:v1">'+payload+'</sidecar>')
        picture.Range.Select()
        subprocess.run([*pane,"$"+latex+"$"],check=True,timeout=30)
        picture.AlternativeText = "owb:math:abcdef12 t"
        doc.Range(0,0).InsertBefore("Before ")
        doc.Content.Select()
        subprocess.run([*pane,"Before $t$Picture fixture"],check=True,timeout=30)
        picture.AlternativeText = "ordinary photo"
        doc.Content.Select()
        subprocess.run([*pane,"Before [그림 · Word 원본 유지]Picture fixture"],check=True,timeout=30)
        assert doc.InlineShapes.Count == 1 and part.XML.find(payload) >= 0
        doc.Content.Text = "Before y after"
        doc.OMaths.Add(doc.Range(7,8))
        doc.Content.Select()
        before = doc.Content.Text,word.Selection.Start,word.Selection.End,doc.Saved
        subprocess.run([*pane,"Before $y$ after"],check=True,timeout=30)
        assert doc.OMaths.Count == 1 and before == (doc.Content.Text,word.Selection.Start,word.Selection.End,doc.Saved)
        print("PASS: sidecar equation, mixed picture paragraph and native Word equation")
        # Read the same editable table, then change Word after the editor draft is prepared.
        doc.Content.Text = "Conflict fixture"
        table = doc.Tables.Add(doc.Range(doc.Content.End-1,doc.Content.End-1),2,2)
        table.Cell(1,1).Range.InsertBefore("Alpha")
        table.Cell(2,1).Range.InsertBefore("Original")
        table.Range.Select()
        pane = ["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
        subprocess.run([*pane,"| Alpha","-DraftOnly"],check=True,timeout=30)
        table.Cell(2,2).Range.InsertBefore("External ")
        table.Range.Select()
        external = doc.Content.Text,neighbors()
        subprocess.run([*pane,"표의 내용이나 서식이 바뀌었습니다.","-ApplyOnly"],check=True,timeout=30)
        assert (doc.Content.Text,neighbors()) == external
        print("PASS: stale multi-cell draft refused before first write")
        assert b"obsidianinword.exe" not in subprocess.check_output(["tasklist","/fi","imagename eq ObsidianInWord.exe"]).lower()
    finally:
        word.Quit(0)
        del word
        if process_handle and win32event.WaitForSingleObject(process_handle,15000) != win32event.WAIT_OBJECT_0:
            raise RuntimeError("Owned Word process did not finish closing")
