import { Events, EventRef } from "./events";
import { mathRenderer } from "./math";
import { createSettingsApi, iconGlyph, sanitizeHTMLToDom } from "./settings";
import { installObsidianDom } from "./dom";
import { createI18nextShim, installPrototypeExtensions, requireApiVersion } from "./compat";
import * as autocomplete from "@codemirror/autocomplete";
import * as commands from "@codemirror/commands";
import * as language from "@codemirror/language";
import * as lint from "@codemirror/lint";
import * as search from "@codemirror/search";
import * as state from "@codemirror/state";
import * as view from "@codemirror/view";
import * as lezerCommon from "@lezer/common";
import * as lezerHighlight from "@lezer/highlight";
import * as lezerLr from "@lezer/lr";
import { StateField, type Extension } from "@codemirror/state";

export interface PluginManifest {
  id: string;
  name: string;
  version?: string;
  [key: string]: unknown;
}

/** What a loaded plugin used that we do not support (so you can see why a plugin misbehaves). */
export interface CompatReport {
  id: string;
  loaded: boolean;
  error?: string;
  unsupportedApis: string[];
  unsupportedModules: string[];
  editorExtensions: number;
  commands: number;
  /** Number of settings tabs the plugin registered. */
  settingsTabs: number;
  /** Non-fatal degradations (e.g. math rendering fell back to plain text). */
  warnings: string[];
}

/** What the host needs from a `PluginSettingTab`. */
export interface SettingTabLike {
  containerEl: HTMLElement;
  name?: string;
  display(): void;
  hide(): void;
}

export interface PluginCommand {
  id: string;
  name: string;
  callback?: () => void;
  editorCallback?: (editor: unknown, view: unknown) => void;
  editorCheckCallback?: (checking: boolean, editor: unknown, view: unknown) => boolean | void;
  hotkeys?: { modifiers: string[]; key: string }[];
}

/** Persistence for plugin data.json (settings). */
export interface DataStore {
  get(pluginId: string): unknown;
  set(pluginId: string, data: unknown): void;
}

/** Stand-in for Obsidian's MarkdownView: the single editor of the task pane. */
export class MarkdownView {
  file = null;
  constructor(public editor: unknown) {}
  getViewType() {
    return "markdown";
  }
  getMode() {
    return "source";
  }
}

export class MemoryDataStore implements DataStore {
  private m = new Map<string, unknown>();
  get(id: string) {
    return this.m.get(id);
  }
  set(id: string, data: unknown) {
    this.m.set(id, data);
  }
}

/** Any property we do not implement returns a callable no-op and is recorded. */
function noop(onUse: (name: string) => void, name: string): any {
  const fn = function () {};
  return new Proxy(fn, {
    get: (_t, key) => {
      if (key === "then" || typeof key === "symbol") return key === Symbol.toPrimitive ? () => "" : undefined;
      onUse(`${name}.${String(key)}`);
      return noop(onUse, `${name}.${String(key)}`);
    },
    apply: () => undefined,
    construct: () => noop(onUse, name),
  });
}

/**
 * Obsidian's `debounce(cb, timeout = 0, resetTimer = false)`: returns a Debouncer with `cancel()` and `run()`.
 * With `resetTimer` every call restarts the wait; otherwise the first call in a window schedules it.
 */
export function debounce<A extends any[]>(cb: (...args: A) => unknown, timeout = 0, resetTimer = false) {
  let handle: ReturnType<typeof setTimeout> | undefined;
  let last: A | undefined;
  const fire = () => {
    handle = undefined;
    const args = last!;
    last = undefined;
    return cb(...args);
  };
  const debouncer = ((...args: A) => {
    last = args;
    if (handle !== undefined && resetTimer) {
      clearTimeout(handle);
      handle = undefined;
    }
    handle ??= setTimeout(fire, timeout);
    return debouncer;
  }) as ((...args: A) => unknown) & { cancel(): unknown; run(): unknown };
  debouncer.cancel = () => {
    if (handle !== undefined) clearTimeout(handle);
    handle = undefined;
    last = undefined;
    return debouncer;
  };
  debouncer.run = () => {
    if (handle === undefined) return;
    clearTimeout(handle);
    return fire();
  };
  return debouncer;
}

export const MATH_FALLBACK_WARNING = "수식 렌더러(Temml)를 불러오지 못해 LaTeX 소스를 텍스트로 표시합니다";

const EXTERNALS: Record<string, unknown> = {
  "@codemirror/autocomplete": autocomplete,
  "@codemirror/commands": commands,
  "@codemirror/language": language,
  "@codemirror/lint": lint,
  "@codemirror/search": search,
  "@codemirror/state": state,
  "@codemirror/view": view,
  "@lezer/common": lezerCommon,
  "@lezer/highlight": lezerHighlight,
  "@lezer/lr": lezerLr,
};

export class PluginHost {
  private readonly workspace = new Events();
  private readonly subscriptions = new Map<string, Set<EventRef>>();
  // CM disallows dispatch during an update. Hand off after the update so plugins can edit.
  private readonly changes = view.EditorView.updateListener.of(update => {
    if (update.docChanged && this.activeView)
      this.workspace.defer("editor-change", this.activeView.editor, this.activeView);
  });
  readonly reports = new Map<string, CompatReport>();
  private readonly extensionsById = new Map<string, Extension[]>();
  private readonly commandsById = new Map<string, PluginCommand[]>();
  private readonly settingTabsById = new Map<string, SettingTabLike[]>();
  /** Set by the task pane: open this plugin's settings panel (`app.setting.openTabById`). */
  onOpenSettings: (pluginId: string) => void = () => {};
  private readonly instances = new Map<string, { unload(): void }>();
  onChange: () => void = () => {};
  /** The view that `workspace.getActiveViewOfType(MarkdownView)` returns (set by the task pane). */
  activeView: MarkdownView | null = null;

  constructor(
    private readonly store: DataStore = new MemoryDataStore(),
    private readonly notify: (message: string) => void = () => {},
  ) {}

  /** All editor extensions registered by loaded plugins, to feed a CM6 Compartment. */
  /**
   * Obsidian-provided state fields plugins read through `obsidian.editorLivePreviewField` / `editorInfoField`.
   * Source mode (no live preview); the info object points at the task pane editor and has no file.
   */
  readonly livePreviewField = StateField.define<boolean>({ create: () => false, update: (v) => v });
  readonly infoField = StateField.define<unknown>({
    create: () => ({ app: undefined, file: null, editor: this.activeView?.editor ?? null, view: this.activeView, hoverPopover: null }),
    update: (v) => v,
  });

  /** The two Obsidian state fields; must be part of the same editor state as the plugins' extensions. */
  stateFields(): Extension[] {
    return this.extensionsById.size ? [this.livePreviewField, this.infoField, this.changes] : [];
  }

  extensions(): Extension[] {
    return [...this.extensionsById.values()].flat();
  }

  commands(): PluginCommand[] {
    return [...this.commandsById.values()].flat();
  }

  /** Run a command by id. Returns false if it does not exist or its check callback declines. */
  runCommand(id: string): boolean {
    const cmd = this.commands().find((c) => c.id === id);
    if (!cmd) return false;
    const editor = this.activeView?.editor;
    try {
      if (cmd.editorCheckCallback) {
        if (!editor || cmd.editorCheckCallback(true, editor, this.activeView) === false) return false;
        cmd.editorCheckCallback(false, editor, this.activeView);
        return true;
      }
      if (cmd.editorCallback) {
        if (!editor) return false;
        cmd.editorCallback(editor, this.activeView);
        return true;
      }
      if (cmd.callback) {
        cmd.callback();
        return true;
      }
    } catch (e) {
      this.notify(`${cmd.name}: ${(e as Error).message}`);
    }
    return false;
  }

  /** Settings tabs registered by a plugin (empty if none). */
  settingTabs(id: string): SettingTabLike[] {
    return this.settingTabsById.get(id) ?? [];
  }

  /** A plugin handler/display failed: tell the user and record it in the compat report (bounded). */
  reportError(report: CompatReport, e: unknown, where: string) {
    const msg = `${where}: ${(e as Error)?.message ?? String(e)}`;
    this.notify(msg);
    if (report.warnings.length < 8 && !report.warnings.includes(msg)) report.warnings.push(msg);
    this.onChange();
  }

  /** Hotkeys declared by commands, as CodeMirror key strings (Mod = Ctrl/Cmd). */
  hotkeys(): { key: string; commandId: string }[] {
    const norm: Record<string, string> = { Mod: "Mod", Ctrl: "Ctrl", Meta: "Meta", Shift: "Shift", Alt: "Alt" };
    return this.commands().flatMap((c) =>
      (c.hotkeys ?? []).map((h) => ({
        key: [...h.modifiers.map((m) => norm[m] ?? m), h.key.length === 1 ? h.key.toLowerCase() : h.key].join("-"),
        commandId: c.id,
      })),
    );
  }

  private makeObsidian(report: CompatReport, manifest: PluginManifest) {
    const use = (n: string) => {
      if (!report.unsupportedApis.includes(n)) report.unsupportedApis.push(n);
    };
    const host = this;
    // A disabled plugin can still resume after await. It no longer owns this ID.
    const current=()=>host.reports.get(manifest.id)===report && host.extensionsById.has(manifest.id);

    class Component {
      private cleanups: (() => void)[] = [];
      private children: { unload(): void; load?(): void }[] = [];
      private loaded = false;
      private starting?: Promise<void>[];
      private startChild(child:{load?():void|Promise<void>}) {
        const result=child.load?.();
        if (!result) return;
        if (this.starting) {
          // Observe early rejections while the parent is still awaiting its own setup.
          void result.catch(()=>{});
          this.starting.push(result);
        } else void result.catch(error=>host.reportError(report,error,"Component.load"));
      }
      async load() {
        if (this.loaded) return;
        this.loaded = true;
        const pending:Promise<void>[]=[];
        this.starting=pending;
        try {
          for (const child of [...this.children]) this.startChild(child);
          await this.onload();
          for (const ready of pending) await ready;
        } finally {
          this.starting=undefined;
        }
      }
      onload(): void | Promise<void> {}
      onunload(): void {}
      addChild<T extends { unload(): void; load?(): void }>(child: T): T {
        if(!current()) return child;
        this.children.push(child);
        if (this.loaded) this.startChild(child);
        return child;
      }
      removeChild<T extends { unload(): void }>(child: T): T {
        this.children = this.children.filter((c) => c !== child);
        child.unload();
        return child;
      }
      register(cb: () => void) {
        if(current()) this.cleanups.push(cb);
        else cb();
      }
      registerEvent(ref: unknown) {
        if (ref instanceof EventRef) this.register(() => ref.owner.offref(ref));
      }
      registerDomEvent(el: EventTarget, type: string, cb: any, opts?: any) {
        el.addEventListener(type, cb, opts);
        this.register(() => el.removeEventListener(type, cb, opts));
      }
      registerInterval(id: number) {
        this.register(() => clearInterval(id));
        return id;
      }
      unload() {
        const errors:unknown[] = [];
        for (const c of this.children.splice(0)) { try { c.unload(); } catch (err) { errors.push(err); } }
        this.loaded = false;
        for (const c of this.cleanups.splice(0).reverse()) { try { c(); } catch (err) { errors.push(err); } }
        this.onunload();
        if(errors.length) throw errors[0];
      }
    }

    class Plugin extends Component {
      app: unknown;
      manifest: PluginManifest;
      constructor(app: unknown, m: PluginManifest) {
        super();
        this.app = app;
        this.manifest = m;
      }
      async loadData() {
        return host.store.get(manifest.id) ?? null;
      }
      async saveData(data: unknown) {
        if(!current()) return;
        host.store.set(manifest.id, data);
      }
      registerEditorExtension(ext: Extension) {
        if(!current()) return;
        host.extensionsById.get(manifest.id)!.push(ext);
        report.editorExtensions++;
        host.onChange();
      }
      addCommand(cmd: PluginCommand) {
        if(!current()) return cmd;
        host.commandsById.get(manifest.id)!.push({ ...cmd, id: `${manifest.id}:${cmd.id}` });
        report.commands++;
        return cmd;
      }
      addSettingTab(tab: SettingTabLike) {
        if (!current() || !tab || typeof tab.display !== "function") return;
        const list = host.settingTabsById.get(manifest.id) ?? [];
        if (!list.includes(tab)) list.push(tab);
        host.settingTabsById.set(manifest.id, list);
        report.settingsTabs = list.length;
        host.onChange();
      }
      removeSettingTab(tab: SettingTabLike) {
        if(!current()) return;
        const list = host.settingTabsById.get(manifest.id) ?? [];
        if(!list.includes(tab)) return;
        const remaining=list.filter(t=>t!==tab);
        host.settingTabsById.set(manifest.id,remaining);
        report.settingsTabs=remaining.length;
        host.onChange();
      }
      addRibbonIcon() {
        return document.createElement("div");
      }
      addStatusBarItem() {
        return document.createElement("div");
      }
      registerMarkdownPostProcessor() {
        use("Plugin.registerMarkdownPostProcessor");
      }
      registerMarkdownCodeBlockProcessor() {
        use("Plugin.registerMarkdownCodeBlockProcessor");
      }
      registerView() {
        use("Plugin.registerView");
      }
      registerObsidianProtocolHandler() {
        use("Plugin.registerObsidianProtocolHandler");
      }
    }

    class Notice {
      constructor(message: string) {
        host.notify(String(message));
      }
      setMessage() {}
      hide() {}
    }

    // Minimal, single-document stand-in for Obsidian's App.
    const app = noop(use, "app");
    const appShim = new Proxy(
      {
        workspace: new Proxy(
          {
            on: (name: string, callback: EventRef["callback"], context?: unknown) =>
              current() ? host.workspace.on(name, callback, context, host.subscriptions.get(manifest.id)) : undefined,
            off: host.workspace.off.bind(host.workspace),
            offref: host.workspace.offref.bind(host.workspace),
            onLayoutReady: (cb: () => void) => cb(),
            getActiveViewOfType: (type: unknown) =>
              host.activeView && typeof type === "function" && host.activeView instanceof (type as any) ? host.activeView : null,
            get activeEditor() {
              return host.activeView ? { editor: host.activeView.editor, file: null } : null;
            },
            getActiveFile: () => null,
            trigger: (...args: Parameters<Events["trigger"]>) => current() && host.workspace.trigger(...args),
            // Plugins call this after changing their editor extensions; re-read them from the host.
            updateOptions: () => host.onChange(),
          } as Record<string, unknown>,
          { get: (t, k) => (k in t ? t[k as string] : (use(`app.workspace.${String(k)}`), undefined)) },
        ),
        vault: new Proxy(
          { on: () => ({}), getAbstractFileByPath: () => null, getMarkdownFiles: () => [], config: {}, adapter: noop(use, "app.vault.adapter") } as Record<string, unknown>,
          { get: (t, k) => (k in t ? t[k as string] : (use(`app.vault.${String(k)}`), undefined)) },
        ),
        setting: { open: () => {}, close: () => {}, openTabById: (id: string) => host.onOpenSettings(id), activeTab: null },
        metadataCache: { on: () => ({}), getFileCache: () => null },
      } as Record<string, unknown>,
      { get: (t, k) => (k in t ? t[k as string] : (typeof k === "string" ? use(`app.${k}`) : 0, (app as any)[k])) },
    );

    const settingsApi = createSettingsApi({
      unsupported: use,
      onError: (e, where) => host.reportError(report, e, where),
    });

    const mod: Record<string, unknown> = {
      __esModule: true,
      Component,
      Events,
      Plugin,
      Notice,
      MarkdownView,
      // A browser-hosted add-in is neither the desktop app nor mobile. isDesktop must be false so plugins
      // do not take their Node `fs`/`path` code paths (Latex Suite does this for snippet files).
      Platform: {
        isDesktop: false,
        isDesktopApp: false,
        isMobile: false,
        isMobileApp: false,
        isMacOS: /Mac/.test(navigator.platform),
        isWin: /Win/.test(navigator.platform),
      },
      TAbstractFile: class {},
      TFile: class {},
      TFolder: class {},
      ...settingsApi,
      AbstractInputSuggest: class {},
      Modal: class {},
      debounce,
      sanitizeHTMLToDom,
      requireApiVersion,
      // Math: Temml (lazy chunk) renders LaTeX to MathML; falls back to the source text if it cannot be loaded.
      loadMathJax: async () => {
        if (!(await mathRenderer.load()) && !report.warnings.includes(MATH_FALLBACK_WARNING)) {
          report.warnings.push(MATH_FALLBACK_WARNING);
          host.onChange();
        }
      },
      renderMath: (source: string, display: boolean) => mathRenderer.render(String(source), !!display),
      finishRenderMath: async () => {},
      addIcon: () => {},
      setIcon: (el: HTMLElement, name: string) => {
        if (el) el.textContent = iconGlyph(name);
      },
      editorLivePreviewField: host.livePreviewField,
      editorInfoField: host.infoField,
      apiVersion: "1.8.0",
      normalizePath: (p: string) => p.replace(/\\/g, "/").replace(/\/+/g, "/"),
    };
    const obsidian = new Proxy(mod, {
      get: (t, k) => {
        if (k in t) return t[k as string];
        if (typeof k !== "string" || k === "default" || k === "then") return undefined;
        use(`obsidian.${k}`);
        return noop(use, `obsidian.${k}`);
      },
    });
    return { obsidian, appShim };
  }

  /** Load a plugin from its manifest.json and main.js source. Never throws; see the returned report. */
  async load(manifest: PluginManifest, mainJs: string, stylesCss?: string): Promise<CompatReport> {
    const report: CompatReport = {
      id: manifest.id,
      loaded: false,
      unsupportedApis: [],
      unsupportedModules: [],
      warnings: [],
      settingsTabs: 0,
      editorExtensions: 0,
      commands: 0,
    };
    this.unload(manifest.id);
    this.reports.set(manifest.id, report);
    this.extensionsById.set(manifest.id, []);
    this.subscriptions.set(manifest.id, new Set());
    this.commandsById.set(manifest.id, []);
    this.settingTabsById.set(manifest.id, []);
    try {
      // Obsidian provides window.i18next to plugins.
      installPrototypeExtensions();
      installObsidianDom();
      // Obsidian's multi-window globals.
      if (!(window as any).activeDocument) (window as any).activeDocument = document;
      if (!(window as any).activeWindow) (window as any).activeWindow = window;
      if (!(window as any).i18next) (window as any).i18next = createI18nextShim();
      const { obsidian, appShim } = this.makeObsidian(report, manifest);
      const req = (name: string) => {
        if (name === "obsidian") return obsidian;
        if (name in EXTERNALS) return EXTERNALS[name];
        if (!report.unsupportedModules.includes(name)) report.unsupportedModules.push(name);
        return noop((n) => report.unsupportedApis.push(n), name);
      };
      const module = { exports: {} as any };
      new Function("module", "exports", "require", mainJs)(module, module.exports, req);
      const Ctor = typeof module.exports === "function" ? module.exports : module.exports.default;
      if (typeof Ctor !== "function") throw new Error("main.js does not export a Plugin class");
      const plugin = new Ctor(appShim, manifest);
      this.instances.set(manifest.id, plugin);
      if (typeof plugin.load === "function") await plugin.load();
      else await plugin.onload();
      if(this.instances.get(manifest.id)!==plugin) return report;
      if (stylesCss) {
        const el = document.createElement("style");
        el.dataset.plugin = manifest.id;
        el.textContent = stylesCss;
        document.head.append(el);
      }
      report.loaded = true;
    } catch (e) {
      report.error = (e as Error).message;
      if(this.reports.get(manifest.id)===report) this.unload(manifest.id);
    }
    this.onChange();
    return report;
  }

  latexSnippetSource(): string | undefined {
    const plugin=this.instances.get("obsidian-latex-suite") as {settings?:{snippets?:unknown}} | undefined;
    const source=plugin?.settings?.snippets;
    return typeof source==="string" ? source : undefined;
  }

  unload(id: string): void {
    try { this.instances.get(id)?.unload(); }
    catch (error) { console.warn("Plugin cleanup failed",id,error); }
    this.instances.delete(id);
    for (const ref of this.subscriptions.get(id) ?? []) this.workspace.offref(ref);
    this.subscriptions.delete(id);
    this.extensionsById.delete(id);
    this.commandsById.delete(id);
    this.settingTabsById.delete(id);
    document.querySelectorAll(`style[data-plugin="${CSS.escape(id)}"]`).forEach((n) => n.remove());
    this.onChange();
  }
}
