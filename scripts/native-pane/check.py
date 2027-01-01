"""Temporarily register the native add-in in HKCU for an owned, blank desktop Word instance."""
import argparse
import os
import subprocess
import tempfile
from contextlib import ExitStack
from pathlib import Path

from editor_fixture import prepare_editor
from word_session import check_unregistered, owned_word, register_fixture

# A splatted PowerShell string becomes individual characters. Never silently
# run the default suite when a scenario name was split or misspelled.
scenarios = {
    "--deep-public", "--edit-session", "--actions", "--advanced", "--alignment", "--boundaries", "--bullets",
    "--complex-scopes", "--compound", "--conversion-edges", "--dense", "--drafts",
    "--embeds", "--hybrid-edit", "--lists", "--long", "--many-math", "--md-stress",
    "--mixed-math-font", "--note-formats", "--notes", "--omml-syntax", "--plugins",
    "--preflight", "--reapply", "--protected", "--public", "--quantum", "--repeat-style",
    "--restore-rollback", "--restore-sections", "--restore", "--stress", "--styles",
    "--upgrade", "--vault",
}
repo = Path(__file__).resolve().parents[2]


def parse_options(argv=None):
    parser=argparse.ArgumentParser(description=__doc__,allow_abbrev=False)
    group=parser.add_mutually_exclusive_group()
    for scenario in sorted(scenarios):
        if scenario=="--deep-public":
            group.add_argument(scenario,nargs=3,metavar=("REPORT","GUESS","GAME"))
        elif scenario in ("--vault","--public"):
            group.add_argument(scenario,metavar="PATH")
        else:
            group.add_argument(scenario,action="store_true")
    parser.add_argument("--images",action="store_true")
    visibility=parser.add_mutually_exclusive_group()
    visibility.add_argument("--hidden",action="store_true",default=True,help="Run Word in the background (default)")
    visibility.add_argument("--visible",dest="hidden",action="store_false",help="Exercise the desktop ribbon and layout")
    options=parser.parse_args(argv)
    if options.hidden and os.environ.get("OIW_NATIVE_PACKAGE"):
        parser.error("Packaged DLL checks require --visible. Hidden mode builds a test DLL from source.")
    if options.hidden and (options.actions or os.environ.get("OIW_PREVIOUS_NATIVE_PACKAGE")):
        parser.error("Overwrite dialogs and in-place upgrade checks require --visible")
    if options.images and not (options.quantum or options.bullets or options.alignment):
        parser.error("--images requires --quantum, --bullets or --alignment")
    return options


def run_scenario(word,doc,pid,data,options):
    fixture=data.folder
    if options.edit_session:
        from edit_session import exercise
        exercise(word,doc,fixture)
        return
    if options.conversion_edges:
        from conversion_edges import exercise
        exercise(word,doc,fixture)
        return
    if options.quantum:
        from quantum import exercise
        exercise(word,doc,fixture,options.images)
        return
    if options.vault:
        from vault_notes import run_note
        run_note(word, doc, data.note, fixture)
        return
    if options.deep_public:
        from deep_public import exercise
        exercise(word,fixture,options.hidden)
        return
    if options.public:
        from public_docs import exercise
        exercise(word, data.sample)
        return
    if options.stress or options.md_stress:
        from stress import run_stress
        run_stress(word,doc,fixture,repo,edit_md=options.md_stress)
        return
    if options.restore or options.restore_sections or options.restore_rollback:
        from restore import run_restore
        run_restore(word,doc,fixture,options.restore_sections,options.restore_rollback)
        return
    if options.complex_scopes:
        from scope_checks import run_complex_scopes
        run_complex_scopes(word,doc,fixture)
        return
    if options.advanced or options.upgrade or options.compound:
        from advanced import exercise
        exercise(word,doc,fixture,options.upgrade,options.compound)
        return
    if options.lists:
        from scope_checks import run_lists
        run_lists(word,doc,fixture)
        return
    if options.dense:
        from scope_checks import run_dense
        run_dense(word,doc,fixture)
        return
    if options.embeds:
        from scope_checks import run_embeds
        run_embeds(word,doc,fixture)
        return
    if options.boundaries:
        from scope_checks import run_boundaries
        run_boundaries(word,doc,fixture)
        return
    if options.protected:
        from scope_checks import run_protected
        run_protected(word,doc,fixture)
        return
    if options.preflight:
        from format_checks import run_preflight
        run_preflight(word,doc,fixture)
        return
    if options.repeat_style:
        from format_checks import run_repeat_style
        run_repeat_style(word,doc,fixture)
        return
    if options.note_formats:
        from format_checks import run_note_formats
        run_note_formats(word,doc,fixture)
        return
    if options.bullets:
        from format_checks import run_bullets
        run_bullets(word,doc,fixture,data.mode)
        return
    if options.omml_syntax:
        from equation_checks import run_omml_syntax
        run_omml_syntax(word,doc,fixture)
        return
    if options.hybrid_edit:
        from equation_checks import run_hybrid_edit
        run_hybrid_edit(word,doc,fixture)
        return
    if options.mixed_math_font:
        from equation_checks import run_mixed_math_font
        run_mixed_math_font(word,doc,fixture)
        return
    if options.alignment:
        from equation_checks import run_alignment
        run_alignment(word,doc,fixture,data.mode)
        return
    if options.styles:
        from style_checks import run_styles
        run_styles(word,doc,fixture)
        return
    if options.actions or options.reapply:
        from style_checks import run_actions
        run_actions(word,doc,fixture,pid,options.actions)
        return
    if options.notes:
        from style_checks import run_notes
        run_notes(word,doc,fixture,data.images)
        return
    if options.many_math:
        from large_checks import run_many_math
        run_many_math(word,doc,fixture,data.mode,data.count,data.interval)
        return
    if options.long:
        from large_checks import run_long
        run_long(word,doc,fixture)
        return
    if options.plugins or options.drafts:
        from pane_driver import pane_actions
        # Hidden WebView2 can throttle per-character snippet timers to one second.
        pane_actions(doc)("-PluginTest",timeout=240 if options.plugins and options.hidden else 150)
        return
    raise AssertionError("Missing scenario handler")


def main():
    options=parse_options()
    dll = Path(os.environ.get("OIW_NATIVE_PACKAGE",repo / "native/word-addin/bin/Release/net48")) / "ObsidianInWord.NativePane.dll"
    assert dll.exists() and (dll.parent / "editor/index.html").exists()
    for process in ("WINWORD.EXE", "ObsidianInWord.exe"):
        if process.lower().encode() in subprocess.check_output(["tasklist", "/fi", "imagename eq " + process]).lower():
            raise SystemExit("Close Word and the companion before this owned-fixture test.")

    with ExitStack() as cleanup:
        profile = Path(cleanup.enter_context(tempfile.TemporaryDirectory()))
        os.environ["WEBVIEW2_USER_DATA_FOLDER"]=str(profile)
        data=prepare_editor(cleanup,repo,dll,options)
        if options.hidden:
            # Avoid throttling every simulated keystroke to a one-second timer
            # in the dedicated WebView2 test profile.
            key="WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS"
            os.environ[key]=(os.getenv(key,"")+" --disable-background-timer-throttling").strip()
            from hidden_pane import build
            build(repo, data.folder, data.dll, options.restore_rollback)
        upgrade_file=register_fixture(cleanup,data.dll)
        default=not any(v for k,v in vars(options).items() if k!="hidden")
        with owned_word(options.hidden) as (word,doc,pid):
            if default:
                import default_checks
                default_checks.exercise(word,doc,data.folder,repo,upgrade_file)
            else:
                run_scenario(word,doc,pid,data,options)
        if default:
            import reopen_checks
            reopen_checks.exercise(repo,data.folder,options.hidden)

    check_unregistered()


if __name__ == "__main__":
    main()
