import {isolateHistory} from "@codemirror/commands";
import {appendSnippets,snippetSettings} from "../plugins/snippets";
import type { Compartment } from "@codemirror/state";
import { keymap, type EditorView } from "@codemirror/view";
import { ObsidianEditor } from "../plugins/editor";
import { MarkdownView, PluginHost, type CompatReport, type PluginManifest, type SettingTabLike } from "../plugins/host";
import { askConfirm } from "./confirm";
import { LocalDataStore, PluginLibrary, type StoredPlugin } from "../plugins/storage";
import {initCommunityBrowser} from './community-browser';
import {initTransferUi,type TransferUiOptions} from './transfer-ui';
import {recoverTransfer,hasPendingTransfer} from './transfer';

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;

function el<K extends keyof HTMLElementTagNameMap>(tag: K, text = "", cls = ""): HTMLElementTagNameMap[K] {
  const e = document.createElement(tag);
  e.textContent = text; // never innerHTML: manifest/plugin text is untrusted
  if (cls) e.className = cls;
  return e;
}

/** Wire the Obsidian plugin host to the task pane: file loading, list, commands, hotkeys. */
export async function initPlugins(view: EditorView, compartment: Compartment, setStatus: (m: string) => void,openPanel:()=>void=()=>{},transferOptions?:TransferUiOptions): Promise<PluginHost> {
  const library = new PluginLibrary();
  const dataStore=new LocalDataStore(undefined,id=>setStatus(document.documentElement.lang==="en"
    ? `${id}: Could not save settings. Changes are available only in this pane.`
    : `${id}: 설정을 저장하지 못했습니다. 변경 내용은 현재 작업창에만 유지됩니다.`));
  if(transferOptions && hasPendingTransfer())await transferOptions.exclusive(async()=>{if(await recoverTransfer(library))transferOptions.preferencesChanged();});
  const host = new PluginHost(dataStore, (m) => setStatus(m));
  host.activeView = new MarkdownView(new ObsidianEditor(view));

  const list = $("plugin-list");
  const select = $<HTMLSelectElement>("plugin-commands");
  let plugins: StoredPlugin[] = [];
  let changing=false;
  let initializing=true;
  let needsConfiguration=false;
  let previousSnippets:string|undefined;
  let browser:ReturnType<typeof initCommunityBrowser>|undefined;
  const runOperation=async(action:()=>Promise<void>)=>{
    if(changing)return;
    changing=true;render();browser?.setBusy(true);
    try{await action();}catch(error){setStatus(`플러그인 작업 실패: ${(error as Error).message}`);}
    finally {
      changing=false;
      if (needsConfiguration) reconfigure();
      browser?.setBusy(false);
      render();
    }
  };

  // --- settings panel (PluginSettingTab) -------------------------------------------------------------------------
  const panel = $("plugin-settings");
  const main = $("plugin-main");
  const picker = $("plugin-picker");
  const choice = $<HTMLSelectElement>("plugin-choice");
  const dialog = $<HTMLDialogElement>("settings-dialog");
  const content = dialog.querySelector<HTMLElement>(".settings-content")!;
  let open: { id: string; tab: SettingTabLike } | null = null;

  const closeSettings = (focusId?: string) => {
    if (!open) return;
    const { id, tab } = open;
    open = null;
    choice.value = "";
    content.scrollTop = 0;
    try {
      tab.hide();
    } catch (e) {
      const r = host.reports.get(id);
      if (r) host.reportError(r, e, "hide()");
    }
    tab.containerEl.remove();
    panel.replaceChildren();
    panel.hidden = true;
    main.hidden = false;
    if (focusId) document.getElementById(focusId)?.focus();
  };

  const openSettings = (id: string, index = 0) => {
    const tabs = host.settingTabs(id);
    const tab = tabs[index];
    if (!tab) return;
    if (open) closeSettings();
    open = { id, tab };
    choice.value = id;
    content.scrollTop = 0;
    const en = document.documentElement.lang === "en";
    const manifest = plugins.find((p) => p.manifest.id === id)?.manifest;
    const bar = el("div", "", "settings-bar");
    const back = el("button", en ? "← Plugins" : "← 목록");
    back.id = "settings-back";
    back.onclick = () => closeSettings(`plugin-settings-btn-${id}`);
    const title = el("strong", `${manifest?.name ?? id} ${en ? "settings" : "설정"}`);
    title.setAttribute("role", "heading");
    bar.append(back, title);
    if (tabs.length > 1) {
      const sel = el("select");
      sel.setAttribute("aria-label", en ? "Settings tab" : "설정 탭");
      tabs.forEach((t, i) => sel.append(Object.assign(document.createElement("option"), { value: String(i), textContent: t.name || `탭 ${i + 1}` })));
      sel.value = String(index);
      sel.onchange = () => openSettings(id, Number(sel.value));
      bar.append(sel);
    }
    const body = el("div", "", "settings-body");
    body.append(tab.containerEl);
    panel.replaceChildren(bar, body);
    main.hidden = true;
    panel.hidden = false;
    try {
      tab.display();
    } catch (e) {
      body.append(el("div", `설정 화면을 그릴 수 없습니다: ${(e as Error)?.message ?? e}`, "setting-error"));
      const r = host.reports.get(id);
      if (r) host.reportError(r, e, "display()");
    }
    back.focus();
  };
  dialog.addEventListener("close",()=>closeSettings());
  dialog.addEventListener("settings-section-change",()=>closeSettings());
  choice.onchange = () => {
    const id = choice.value;
    openPanel();
    if (id) openSettings(id);
  };
  host.onOpenSettings = (id) => {
    const i = plugins.findIndex((p) => p.manifest.id === id && p.enabled);
    if (i >= 0) {
      openPanel();
      openSettings(id);
    }
  };

  const reconfigure = () => {
    needsConfiguration=false;
    const bindings = host.hotkeys().map((h) => ({ key: h.key, run: () => host.runCommand(h.commandId) }));
    view.dispatch({ effects: compartment.reconfigure([...host.stateFields(), ...host.extensions(), keymap.of(bindings)]) });
  };

  const renderReport = (r: CompatReport | undefined, enabled: boolean): HTMLElement => {
    const box = el("div", "", "plugin-report");
    if (!enabled) {
      box.append(el("div", "꺼짐"));
      return box;
    }
    if (!r) return box;
    box.append(el("div", r.loaded ? `✓ 로드됨 (확장 ${r.editorExtensions}, 명령 ${r.commands})` : `✗ 실패: ${r.error ?? "알 수 없음"}`));
    if (r.unsupportedModules.length) box.append(el("div", `미지원 모듈: ${r.unsupportedModules.join(", ")}`));
    for (const w of r.warnings ?? []) box.append(el("div", `⚠ ${w}`));
    if (r.unsupportedApis.length) box.append(el("div", `미지원 API: ${r.unsupportedApis.slice(0, 12).join(", ")}${r.unsupportedApis.length > 12 ? " …" : ""}`));
    return box;
  };

  const warning = $("snippet-warning");
  const suiteId = "obsidian-latex-suite";
  const refreshSnippetWarning = () => {
    const active = plugins.some(p => p.enabled && p.manifest.id === suiteId);
    const settings = active ? dataStore.get(suiteId) as {snippetsEnabled?:boolean} | undefined : undefined;
    warning.hidden = !active || settings?.snippetsEnabled !== false;
  };
  warning.onclick = () => host.onOpenSettings?.(suiteId);
  dialog.addEventListener("close",refreshSnippetWarning);
  const renderPicker = () => {
    const active = plugins.filter(p => p.enabled).sort((a,b) => a.manifest.name.localeCompare(b.manifest.name));
    picker.hidden = !active.length;
    choice.disabled = changing;
    choice.replaceChildren(new Option("플러그인 선택", ""));
    for (const {manifest} of active) {
      const option = new Option(manifest.name, manifest.id);
      option.disabled = !host.settingTabs(manifest.id).length;
      if (option.disabled) option.text += document.documentElement.lang === "en" ? " · No settings page" : " · 자체 설정 없음";
      choice.add(option);
    }
    choice.value = open?.id ?? "";
  };
  $("ui-language").addEventListener("change",renderPicker);
  const render = () => {
    refreshSnippetWarning();
    renderPicker();
    list.replaceChildren(
      ...plugins.map((p) => {
        const row = el("div", "", "plugin-row");
        row.dataset.pluginId=p.manifest.id;
        const head = el("div", `${p.manifest.name} ${p.manifest.version ?? ""}`, "plugin-name");
        const toggle = el("button", p.enabled ? "끄기" : "켜기");
        toggle.disabled=changing;
        toggle.onclick = () => runOperation(async () => {
          const next={...p,enabled:!p.enabled};
          await library.save(next);
          plugins=plugins.map(item=>item===p?next:item);
          if (open?.id === p.manifest.id) closeSettings();
          next.enabled ? await host.load(next.manifest, next.mainJs, next.stylesCss) : host.unload(p.manifest.id);
        });
        const del = el("button", "삭제");
        del.disabled=changing;
        del.onclick = () => runOperation(async () => {
          await library.remove(p.manifest.id);
          if (p.manifest.id==="obsidian-latex-suite") previousSnippets=undefined;
          if (open?.id === p.manifest.id) closeSettings();
          host.unload(p.manifest.id);
          plugins = plugins.filter((x) => x !== p);
        });
        head.append(toggle, del);
        if (p.enabled && host.settingTabs(p.manifest.id).length) {
          const set = el("button", "설정");
          set.disabled=changing;
          set.id = `plugin-settings-btn-${p.manifest.id}`;
          set.onclick = () => openSettings(p.manifest.id);
          head.prepend(set);
        }
        if (p.manifest.id==="obsidian-latex-suite") {
          const id=p.manifest.id;
          const saved=dataStore.get(id) as {snippets?:string;loadSnippetsFromFile?:boolean}|undefined;
          const current=host.latexSnippetSource() ?? saved?.snippets;
          const applySnippets=async(snippets:string)=>{
            const key="oiw:data:"+id;
            const original=localStorage.getItem(key);
            const previous=original===null ? {} : JSON.parse(original);
            localStorage.setItem(key,JSON.stringify({...previous,snippets,loadSnippetsFromFile:false}));
            dataStore.refresh(id);
            if (p.enabled) {
              const report=await host.load(p.manifest,p.mainJs,p.stylesCss);
              if (!report.loaded) {
                if (original===null) localStorage.removeItem(key);
                else localStorage.setItem(key,original);
                dataStore.refresh(id);
                await host.load(p.manifest,p.mainJs,p.stylesCss);
                throw new Error("스니펫을 적용하지 못해 이전 설정을 복원했습니다.");
              }
            }
            previousSnippets=current;
            setStatus("스니펫 목록을 변경했습니다.");
          };
          const input=el("input");
          input.type="file";
          input.accept=".json,application/json";
          input.hidden=true;
          let merge=false;
          const load=el("button","스니펫 JSON 가져오기");
          load.disabled=changing;
          load.onclick=()=>{merge=false;input.click();};
          input.onchange=()=>{
            const file=input.files?.[0];
            if (!file) return;
            void runOperation(async()=>{
              if (file.size>2_000_000) throw new Error("2MB 이하의 스니펫 파일을 선택하세요.");
              const {snippets,items}=snippetSettings(await file.text());
              if (merge && (!items || !current)) throw new Error("추가하려면 JSON 배열을 선택하세요.");
              const next=merge ? appendSnippets(current!,items!) : snippets;
              const preview=items ? `${items.length}개 · ${items.slice(0,5).map(item=>item.trigger.slice(0,32)).join(", ")}` : "LaTeX Suite 설정 코드";
              const mode=merge ? "추가" : "전체 교체";
              if (await askConfirm($("plugins"),`${file.name} (${preview}) · ${mode}. 실행 코드가 포함될 수 있습니다. 신뢰하는 파일인가요?`,mode,"취소"))
                await applySnippets(next);
            });
          };
          row.append(input,load);
          if (current && !saved?.loadSnippetsFromFile) {
            const add=el("button","스니펫 추가");
            add.disabled=changing;
            add.onclick=()=>{merge=true;input.click();};
            row.append(add);
          }
          if (previousSnippets) {
            const restore=el("button","직전 목록 복원");
            restore.disabled=changing;
            restore.onclick=()=>runOperation(async()=>{
              if (previousSnippets && await askConfirm($("plugins"),"직전 스니펫 목록으로 돌아갈까요?","복원","취소"))
                await applySnippets(previousSnippets);
            });
            row.append(restore);
          }
          if (current) {
            const backup=el("button","스니펫 JSON 저장");
            backup.disabled=changing;
            backup.onclick=()=>{
              const link=el("a");
              link.href=URL.createObjectURL(new Blob([JSON.stringify({snippets:current},null,2)],{type:"application/json"}));
              link.download="latex-suite-snippets.json";
              link.click();
              setTimeout(()=>URL.revokeObjectURL(link.href),1000);
            };
            row.append(backup);
          }
        }
        row.prepend(head);
        row.append(renderReport(host.reports.get(p.manifest.id), p.enabled));
        if(p.source)row.append(el('p',`출처: ${p.source.repo} · ${p.source.tag}`,'option-help'));
        return row;
      }),
    );
    if(!plugins.length)list.append(el("p","불러온 플러그인이 없습니다.","option-help"));
    const commands=host.commands();
    select.replaceChildren(...commands.map((c) => Object.assign(document.createElement("option"), { value: c.id, textContent: c.name })));
    select.disabled=changing || commands.length===0;$<HTMLButtonElement>("plugin-run").disabled=changing || commands.length===0;
    $<HTMLInputElement>('plugin-files').disabled=changing;

    document.getElementById('transfer-export')?.toggleAttribute('disabled',changing);
    document.getElementById('transfer-file')?.toggleAttribute('disabled',changing);
    document.getElementById('transfer-preferences')?.toggleAttribute('disabled',changing);
  };

  host.onChange = () => {
    if (open && !host.settingTabs(open.id).includes(open.tab)) closeSettings();
    if (changing || initializing) { needsConfiguration=true; return; }
    reconfigure();
    render();
  };

  $("plugin-run").onclick = () => {
    const id = select.value;
    if (!id) return;
    const command = host.commands().find(item => item.id === id);
    const run = () => {
      view.dispatch({annotations:isolateHistory.of("before")});
      if (!host.runCommand(id)) setStatus("명령을 실행할 수 없습니다 (조건 불충족 또는 오류).");
    };
    const dialog = $<HTMLDialogElement>("settings-dialog");
    if (dialog.open && (command?.editorCallback || command?.editorCheckCallback)) {
      dialog.addEventListener("close", () => { view.focus(); run(); }, {once:true});
      dialog.close();
    } else run();
  };

  $<HTMLInputElement>("plugin-files").onchange = async (ev) => {
    if(changing)return;
    const files = Array.from((ev.target as HTMLInputElement).files ?? []);
    const text = (name: string) => files.find((f) => f.name === name)?.text();
    await runOperation(async()=>{
    try {
      const manifestText = await text("manifest.json");
      const mainJs = await text("main.js");
      if (!manifestText || !mainJs) throw new Error("manifest.json 과 main.js 를 함께 선택하세요 (styles.css 는 선택).");
      const manifest = JSON.parse(manifestText) as PluginManifest;
      if (!manifest.id) throw new Error("manifest.json 에 id 가 없습니다.");
      if (!(await askConfirm($("plugins"), `"${manifest.name}" 플러그인의 코드를 이 작업창에서 그대로 실행합니다. 신뢰하는 플러그인만 불러오세요. 계속할까요?`))) return;
      const stored: StoredPlugin = { manifest, mainJs, stylesCss: await text("styles.css"), enabled: true };
      await library.save(stored);
      plugins = [...plugins.filter((p) => p.manifest.id !== manifest.id), stored];
      await host.load(manifest, mainJs, stored.stylesCss);
    } catch (e) {
      setStatus(`플러그인 불러오기 실패: ${(e as Error).message}`);
    } finally {
      (ev.target as HTMLInputElement).value = "";
    }
    });
  };

  plugins = await library.list();
  for (const p of plugins.filter((x) => x.enabled)) await host.load(p.manifest, p.mainJs, p.stylesCss);
  initializing=false;
  if (needsConfiguration) reconfigure();
  browser=initCommunityBrowser({installed:()=>plugins,runOperation,install:async stored=>{
    const old=plugins.find(p=>p.manifest.id===stored.manifest.id);
    if(old && !(await askConfirm($("plugins"),`${stored.manifest.name}: 설치된 ${old.manifest.version??'버전 미상'}을 ${stored.manifest.version} (${stored.source?.tag})로 교체할까요? 교체 후에는 꺼짐 상태입니다.`, '교체','취소')))return false;
    const durability=await library.save(stored);
    if(durability==='session')setStatus('플러그인은 현재 작업창 세션에만 저장됐습니다. 저장소를 사용할 수 없어 다시 열면 재설치가 필요합니다.');
    if(open?.id===stored.manifest.id)closeSettings();
    host.unload(stored.manifest.id);
    plugins=[...plugins.filter(p=>p.manifest.id!==stored.manifest.id),stored];
    return true;
  }});
  if(transferOptions)initTransferUi({library,dataStore,installed:()=>plugins,runOperation,
    changed:async()=>{plugins=await library.list();},...transferOptions});
  render();
  $("plugin-loading").hidden=true;
  return host;
}
