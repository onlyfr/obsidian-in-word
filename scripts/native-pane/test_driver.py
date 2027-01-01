"""Fast checks of the Word runner. No external windows or registration changes."""
import os
import unittest
from contextlib import redirect_stderr
from io import StringIO
from unittest.mock import Mock, patch

from check import parse_options
from pane_driver import open_document, pane_actions
from word_session import hidden_session


class PaneDriverTests(unittest.TestCase):
    @patch.dict(os.environ, {}, clear=True)
    def test_visibility_is_explicit(self):
        self.assertTrue(parse_options([]).hidden)
        self.assertTrue(parse_options(["--plugins"]).hidden)
        self.assertFalse(parse_options(["--visible", "--actions"]).hidden)
        with redirect_stderr(StringIO()):
            for args in (["--actions"], ["--hidden", "--visible"], ["--typo"]):
                with self.assertRaises(SystemExit):
                    parse_options(args)
            for variable in ("OIW_NATIVE_PACKAGE", "OIW_PREVIOUS_NATIVE_PACKAGE"):
                with patch.dict(os.environ, {variable: "test"}), self.assertRaises(SystemExit):
                    parse_options([])

    def test_hidden_reopen_and_dispatch(self):
        word = Mock()
        token = hidden_session.set(True)
        self.addCleanup(hidden_session.reset, token)
        doc = open_document(word, "note.docx", ReadOnly=True)
        word.Documents.Open.assert_called_once_with("note.docx", ReadOnly=True, Visible=False)
        doc.Application.Visible = doc.ActiveWindow.Visible = False
        handler = doc.Application.COMAddIns.Item.return_value.Object.Fixture
        handler.side_effect = ['["불러오기 완료","sample"]', '["edited",""]',
                               '["선택한 본문을 적용했습니다.",""]']
        pane_actions(doc)("sample", "-EditText")
        self.assertEqual([call.args[0] for call in handler.call_args_list],
                         ["read", "edit:본문 수정", "apply"])
        doc.ActiveWindow.Visible = True
        with self.assertRaisesRegex(RuntimeError, "visible"):
            pane_actions(doc)("sample")

    @patch("pane_driver.subprocess.run")
    def test_visible_ribbon_arguments(self, run):
        doc = Mock()
        doc.ActiveWindow.Hwnd = 1234
        pane_actions(doc)("sample", "-Open", "-Blocks", timeout=90)
        self.assertEqual(run.call_args.args[0][-4:], ["1234", "sample", "-Open", "-Blocks"])
        self.assertEqual(run.call_args.kwargs, {"check": True, "timeout": 90})
