# Obsidian in Word

[한국어](README.md) · **English**

Edit a Word selection as Markdown in a task pane, or paste an Obsidian note into a blank document. The add-in runs inside **64-bit Microsoft Word for Windows**.

## Install or update

1. Open the latest successful `main` run under [Windows builds](https://github.com/onlyfr/obsidian-in-word/actions/workflows/windows-build.yml). Download **Artifacts → windows-native**. After a verified upload, only the latest Windows package is retained for up to 90 days.
2. Extract the download and the inner `obsidian-in-word-native.zip`. Keep the extracted package in a permanent folder.
3. Close all Word windows. Open 64-bit PowerShell in the folder containing `register.ps1` and register the add-in for your Windows account.

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\register.ps1
```

To update, close Word, extract the new package into the same folder and run the command again. To unregister, close Word and append `-Remove` to the command.

## Open the editor and switch to English

Open **Home → Markdown → 네이티브 편집기** in Word. The ribbon button has a Korean label. In the pane, go to **설정 → 옵션 → 화면 설정 → 언어** and select **English**. The default interface is Korean with a light theme. Some Word object markers and messages remain in Korean.

## Edit a document

**Starting with a blank document?** Paste your Markdown into the pane and click **Apply**. To add content to an existing document, click **Insert**. Word inserts at the cursor or at the end of the selection.

**Editing existing text?** Select the range in Word, click **Load**, edit in the pane, then choose the action below. Check the result in Word and press **Ctrl+Z** there to undo.

| Word selection | What to do in the pane |
| --- | --- |
| A paragraph or part of one | Edit text, emphasis, lists or equations, then click **Apply**. |
| Text mixed with tables, shapes, footnotes or fields | Leave the Word markers and previews intact. Edit the surrounding plain paragraphs. Use **Apply one paragraph** for a single text change. |
| A whole simple table | Edit the cells in the Markdown table and click **Apply**. |
| A table with merged cells, nested tables or pictures | Select the entire outer table. Edit only the text after cell addresses such as `[2행 3열]` (row 2, column 3). You can update several cells together. |

Each load or apply supports up to **200,000 UTF-16 code units**, including markup and line breaks. Pictures and equations can hit a data size limit sooner. Split large notes at headings and keep tables, equations and code blocks intact.

For 24 or more equations, the pane shows preparation and insertion separately. Repeated equations share one transfer. Word inserts equations individually when Track Changes is on or the add-in cannot match every placeholder, which can take longer.

Word asks for confirmation before replacing an ordinary selection you haven't loaded. If the selection or source changes, Word may ask again or stop the operation. Copy your draft before reloading.

### How Word objects are preserved

If an object cannot make a safe round trip, the default is to **keep the entire object in Word**. This also applies when only part of it can be converted. When a table appears alongside ordinary paragraphs, the pane represents it with a single marker. Select just the table to use the cell editor.

You can edit ordinary paragraphs inside long Word-generated `_Toc` and `_Hlk` bookmarks. Their endpoints stay protected. With Track Changes on, you can also reload and edit plain paragraphs that contain only tracked insertions. Other revision types remain protected.

A protected paragraph might appear as `[Word 원본 각주 2] Example sentence`. The marker identifies a footnote in the second block of the selection. Keep the entire line unchanged, including its preview. In this mode, edits to neighboring paragraphs change plain text only. Edit the protected paragraph itself in Word. See [Word object handling](docs/object-model.md) (Korean).

Paragraphs containing charts, SmartArt or embedded OLE objects stay in Word. A bookmark, comment or content control spanning several paragraphs appears as one marker, even if you select only the middle paragraph. Edit tables that overlap these ranges in Word.

## Fonts and callouts

Choose **Settings → Options → Word fonts → Formatting** for new insertions and full Markdown conversions.

| Mode | Behavior |
| --- | --- |
| Dedicated styles (default) | Creates or reuses `OIW Body`, `OIW Heading 1` through `6`, `OIW Quote`, `OIW Callout`, `OIW Code` and `OIW Code Block`. Edit `OIW Body` in Word to update body text and lists together. Existing styles keep your edits. |
| Direct formatting | Applies your chosen font and size to the converted range on each conversion. |
| Document styles | Uses the current document’s Normal and heading styles, including their fonts and sizes. |

When creating dedicated styles or applying direct formatting, **Body size** offers Large (13pt), Medium (11pt, default), Small (9pt), and Custom (6–36pt in half-point steps). Heading levels 1–6 initially add 9, 6, 4, 2, 1, and 0 points. Body text defaults to the document font. Inline and fenced code default to Consolas. Table cells skip dedicated styles to keep simple cells editable.

Character spacing follows the document’s **Normal** style. Word’s **Condensed** value specifies how much space to subtract. Reducing it from 1 pt to 0.25 pt makes the text wider.

```markdown
> [!check] Review
> Check the calculation before submitting.
```

The add-in recognizes [Obsidian's 13 built-in callout types](https://help.obsidian.md/callouts) and their aliases. For example, `check` and `done` use the symbol and color for `success`. Custom types use the note style. Loading from Word may not recover the original callout syntax.

## Attachments and text styles

Choose one folder under **Settings → Options → Attachments → Choose folder**. The path is saved for your Windows account. Use `![[image.png]]` for a file directly in that folder or `![[figures/image.png|caption|300]]` for an explicit relative path. The add-in never searches recursively or follows parent paths.

- `![[sample.png]]` uses the original size. `![[sample.png|center|550]]` requests a width of 550 pixels. Aliases may start with digits, as in `![[sample.png|2024 circuit|center|550]]`. Standalone images support `left`, `center` and `right`. Oversized images shrink to fit the page or a fixed-width cell.
- In tables, escape the separator as in `![[sample.png\|40]]`. Word embeds the picture so the document can be opened without the source file.
- For `![[sketch.excalidraw|350]]` or `![[sketch.excalidraw.md|350]]`, export `sketch.excalidraw.png` to the attachment folder. If the PNG is missing, the add-in warns before applying and keeps the original link.
- PNG, JPEG, GIF, BMP and TIFF are supported. Missing or unsupported attachments keep their original notation.
- Use `<u>underline</u>`, `<font color="#336699">text</font>`, `<mark style="background:#FFF088">highlight</mark>` and `<br>` in ordinary text. Colors use six-digit RGB values. Examples inside code stay literal.

## Restoring a deleted document body

Select the entire main story in Word with **Ctrl+A** and choose **Load**. If you then delete the entire body, leave the editor text unchanged and choose **Apply** in the same pane and document. Word restores the loaded body, including tables and equations. One Undo reverses the restoration.

The original is held in memory until another read, a successful edit or the end of the pane session. Copying Markdown alone does not transfer protected objects to another document. If you edited a draft containing protected objects, undo the deletion in Word before applying it.

## Drafts and selections

Before the first load, drafts last only for the current pane session. Canceling a load keeps your previous editing target and text. Loading a range clears the editor’s undo history.

After you load text from Word, changes and the editor selection are saved locally. To restore a draft, open the saved document at the same path and load **the same source text at the same starting position**. Applying successfully or discarding the draft clears it. Drafts for unsaved documents last only for the current pane session.

Use **Settings → Options → Saved drafts** to compare, copy or delete drafts. If you renamed a file or moved a paragraph, load the new range and copy the changes from the old draft. Autosave stops if another window updates the same draft first.

For a plain paragraph, you can place the cursor in Word and click **Load**. The editor accounts for emphasis markers when positioning the cursor. Select an explicit range for paragraphs with objects.

Word normally adjusts the selection to the new text length. You can keep editing ordinary text and apply again, including after undoing the previous change in Word. Reload tables and protected objects before further edits.

## Before applying

The pane stops if a table row has more cells than the header or an object cannot be located after conversion. Select the warning to review the source. A wiki link such as `[[Note|Alias]]` stays in one table cell.

If an equation cannot be rendered, the review dialog points to its source. Continuing keeps that equation as highlighted LaTeX text. MathJax renders an explicit `\tag{1}` together with its equation in one image.

A review dialog appears only when the converter detects a potential issue. It checks for missing or unsupported `![[...]]` attachments and options, possibly unmatched `$` or `$$`, undefined footnote references, and Mermaid, Dataview or Excalidraw blocks that will appear as code.

- When several warning types occur, use **All warnings** to see counts and filter the review or report. Filtering does not change what gets applied.
- Click a warning to cancel the operation and select the source location.
- Choose **Cancel** or press **Esc** to leave Word unchanged.
- Choose **Apply anyway** to proceed with supported content. Overwrite prompts and document change checks still apply.

After applying a Markdown note, open **Report** for elapsed time, source paragraphs, tables, pictures and the counts of Word equations, math images and literal TeX. Select a warning to jump to the source. Editing clears the report.

Select a math image or ordinary text containing math images and click **Load**. If **Convert … pictures to Word equations** appears, use it to replace supported images that still carry their original TeX. Word keeps unsupported pictures. Reload before editing again.

Equations in Markdown image descriptions stay as TeX. Continuing after the warning also places the highlighted TeX beside the picture. Equations in the body are converted separately.

Counts refer to the source. The check cannot detect every TeX error or damaged image. Partial edits to protected objects and table cells use separate preservation checks.

## Line breaks and equations

When loading a Word paragraph, the editor may show leading, trailing or repeated spaces as `&#32;`. Each occurrence represents one space. Literal text such as `&copy;` or `<https://example.com>` may include a backslash to prevent automatic conversion.

In ordinary text, one Enter produces a manual line break in Word (Shift+Enter). Two start a new paragraph. Additional blank lines between paragraphs are preserved. You can also use `<br>`. In a list, Enter continues the list.

Use `$x^2$` for inline math and `$$…$$` for display math. Display equations get their own paragraph even without surrounding blank lines. Place the cursor in an equation to preview it below the editor. Choose Word equations or image output under **Settings → Options → Equations**. See [Equation output and fonts](docs/equations.md) (Korean).

## Obsidian note syntax

| Input | Result in Word |
| --- | --- |
| `---` between blank lines | Horizontal rule |
| `#topic` or `#course/probability` | Blue tag on a light background. Numeric tags such as `#123` stay plain. |
| `Text^[More information]` | Automatically numbered Word footnote |
| `[[Lecture#Overview\|Review]]` | A link labeled “Review” pointing to the heading in Obsidian |
| `> [!note]- Title` followed by `> Body` | Initially collapsed outline heading. Use `+` to start expanded. |
| `%%comment%%` or YAML front matter | Omitted from Word output |

**Keep a separate copy of the source note.** Omitted content remains in the pane immediately after applying, but cannot be recovered by loading from Word. Front matter must start with `---` on the first line, contain a property key and end with `---` or `...`. An unclosed comment or a note with no printable text stops the operation.

Folding applies to top-level callouts with a separate title and body. Applying a collapsed callout moves the Word cursor to the start of the applied range. Level 9 outline headings and an empty boundary heading may appear in Word's Navigation pane or a table of contents that includes all levels. Nested callouts and callouts in lists retain their colors and titles.

## Links, footnotes and lists

- `[[Lecture notes|Review]]` opens the note in Obsidian. Use **••• → Internal link** to wrap a selection. Opening the link requires Obsidian and a matching note in the current vault. Dollar signs and `%%` in note paths and aliases stay literal.
- Choose **••• → Insert numbered footnote** to add a reference at the cursor or after selected text. The editor skips numbers already in use and moves the cursor to the new definition at the end of the document.
- Reuse the same label to insert Word cross-references to the first footnote. If you reorder notes in Word, select the references and press **F9** to update their numbers. Inline notes such as `^[Details]` each create a separate footnote.
- Footnotes use plain text. Indent continuation lines with four spaces or a tab. Leave a blank line before a new indented paragraph. Equations inside footnotes stop conversion.

```markdown
First citation[^a] and another reference to the same source[^a].

[^a]: First line
    Next line

    Second paragraph
```

- **••• → Numbered list** and **Bullet list** replace existing markers. Indent child items to nest them. Parent numbering resumes afterward. Choosing the same list type again removes its markers.

**Load a Word list** by selecting complete items and clicking **Load**. Bullets appear as `- Item` and decimal labels as `3. Item` or `3) Item`. Edit the text and click **Apply** to keep Word's numbering and bullet style. Add paragraphs next to existing plain paragraphs around a list, or delete plain paragraphs. Change numbering, nesting and item count in Word. Nested entries keep their numbering and use four spaces per level. Inserting an indented list on its own removes the common indent. Compound numbers remain text. Use a fenced code block to show literal list syntax. Partially selected and object-bearing items remain protected, as do paragraphs containing footnotes or links.

## Highlights and tasks

- `==Important **text**==` adds yellow shading. Toggle it with **••• → Highlight**. For a custom color, use `<mark style="background:#b1ffff">text</mark>`.
- `- [ ] Prepare` and `- [x] Done` become printable ☐ and ☑ symbols. Load complete items to edit the text or toggle [ ] and [x] in Markdown. Select lines and use **••• → Task list** to create tasks, then toggle their completion together.
- On load, the selected code font helps identify inline code. If the body and code fonts match, the font alone cannot distinguish them.

## Shortcuts and plugins

| Action | Shortcut or menu |
| --- | --- |
| Toggle bold, italic or underline | **Ctrl+B**, **Ctrl+I**, **Ctrl+U** |
| Strikethrough or inline math | Toolbar above the editor |
| Headings, lists, quotes, code, highlights, display math, callouts, inline footnotes and comments | **•••** |
| Find or replace in the draft | **Ctrl+F** or **Ctrl+H**. Supports regular expressions, case, whole words and replace all. Press **Esc** to close. |
| Search commands, including undo, redo, settings, equation preview and enabled plugin commands | **Ctrl+P** or **Commands**. Use the arrow keys, **Enter** or **Esc**. |
| Change language or light/dark theme | **Settings → Options → Appearance** |

You can turn off **Show editing toolbar** and still use **Ctrl+P**.

Install and enable LaTeX Suite under **Settings → Community plugins**. Use **Add snippets** to keep the default `mk` and `dm` triggers. **Check updates** compares installed versions with official releases. After updating a plugin, enable it again. Its settings are retained.

Choose an enabled plugin under **Settings → Plugin settings**. Only plugins that provide a settings page can be selected. See [Snippets and backups](docs/plugin-compat.md) (Korean).

**Enable only plugins you trust.** They run in the editor window and can read or change your draft and the content sent to Word. Downloads expose the public repository, release tag and file name to `gh-proxy.com`. GitHub’s SHA-256 digest verifies file integrity only. If downloads fail, install locally by selecting `manifest.json` and `main.js` from the official release together.

## Development

The following guides are in Korean. See [Build and test in Word](docs/testing.md), [Code structure](docs/architecture.md) and the [Roadmap](docs/roadmap.md).

This unofficial project is independent of Microsoft and Obsidian.
