type Listener = (...args: unknown[]) => unknown;

export class EventRef {
  constructor(readonly owner: Events, readonly name: string, readonly callback: Listener,
              readonly context: unknown, readonly group?: Set<EventRef>) {}
}

export class Events {
  private readonly listeners = new Map<string, Set<EventRef>>();

  on(name: string, callback: Listener, context?: unknown, group?: Set<EventRef>) {
    const ref = new EventRef(this, name, callback, context, group);
    group?.add(ref);
    let set = this.listeners.get(name);
    if (!set) this.listeners.set(name, set = new Set());
    set.add(ref);
    return ref;
  }
  off(name: string, callback: Listener) {
    for (const ref of this.listeners.get(name) ?? []) {
      if (ref.callback === callback) this.offref(ref);
    }
  }
  offref(ref: EventRef) {
    const set = this.listeners.get(ref.name);
    if (set?.delete(ref)) {
      ref.group?.delete(ref);
      if (!set.size) this.listeners.delete(ref.name);
    }
  }
  trigger(name: string, ...args: unknown[]) {
    this.notify(name, args, false);
  }
  defer(name: string, ...args: unknown[]) {
    this.notify(name, args, true);
  }
  private notify(name: string, args: unknown[], deferred: boolean) {
    const set = this.listeners.get(name);
    if (!set) return;
    // A callback may unload its plugin or subscribe again while handling this event.
    const pending = [...set];
    const send = () => {
      for (const ref of pending) {
        if (!set.has(ref)) continue;
        const failed = (error: unknown) => console.warn("Plugin event failed", name, error);
        try {
          const result = ref.callback.apply(ref.context, args);
          if (result) Promise.resolve(result).catch(failed);
        } catch (error) { failed(error); }
      }
    };
    if (deferred) queueMicrotask(send);
    else send();
  }
}
