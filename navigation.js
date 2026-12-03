(function () {
  'use strict';
  const marker = 'ismvPanels';
  const instance = Date.now().toString(36) + Math.random().toString(36).slice(2);
  const views = new Map();
  let stack = [], pending = false, queued = null, resetting = false;
  let enabled = !document.body.classList.contains('auth-pending');
  let available = !!window.history;
  const copy = value => JSON.parse(JSON.stringify(value));
  const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
  function read(state) {
    const saved = state?.[marker];
    if (saved?.instance !== instance || !Array.isArray(saved.stack)) return null;
    const names = new Set();
    for (const entry of saved.stack) {
      const view = views.get(entry?.name);
      if (!view || names.has(entry.name) || !view.valid(entry.data)) return null;
      names.add(entry.name);
    }
    return copy(saved.stack);
  }
  function write(next, push) {
    if (!available) return;
    const previous = history.state;
    const state = previous && typeof previous === 'object' && !Array.isArray(previous) ? {...previous} : {};
    state[marker] = {instance, stack: copy(next)};
    try { history[push ? 'pushState' : 'replaceState'](state, ''); }
    catch { available = false; }
  }
  function render(next) {
    const previous = stack;
    stack = copy(next); // Update first: native close events are asynchronous.
    for (const entry of previous.slice().reverse()) {
      if (!next.some(value => value.name === entry.name)) views.get(entry.name)?.hide();
    }
    for (const entry of next) {
      const view = views.get(entry.name);
      const before = previous.find(value => value.name === entry.name);
      if (!before || !same(before.data, entry.data) || !view.isOpen()) view.show(copy(entry.data));
    }
  }
  function consume(previous, next) {
    render(next);
    if (available && read(history.state)?.length === previous.length && previous.length > next.length) {
      pending = true;
      try { history.go(next.length - previous.length); return; }
      catch { pending = false; available = false; }
    }
    write(next, false);
  }
  function open(name, data = {}) {
    const view = views.get(name);
    if (!enabled || !view || !view.valid(data)) return false;
    const entry = {name, data: copy(data)};
    if (pending) { queued = entry; return true; }
    // A close button can be followed by another action before its close event.
    const alreadyClosed = stack.find(value => !views.get(value.name).isOpen());
    if (alreadyClosed) {
      closed(alreadyClosed.name);
      if (pending) { queued = entry; return true; }
    }
    const index = stack.findIndex(value => value.name === name);
    if (index >= 0 && index < stack.length - 1) {
      // Remove overlaid entries before changing a lower layer, so logical
      // depth continues to match the browser's physical history entries.
      queued = entry;
      consume(stack, stack.slice(0, index + 1));
      if (pending) return true;
      queued = null;
      return open(name, data);
    }
    const next = index < 0 ? stack.concat(entry) : stack.slice(0, index).concat(entry);
    write(next, index < 0);
    render(next);
    return true;
  }
  function closed(name) {
    const view = views.get(name);
    if (!view || view.isOpen()) return; // Ignore an old close event after reopening.
    const index = stack.findIndex(value => value.name === name);
    if (index < 0 || pending) return;
    consume(stack, stack.slice(0, index));
  }
  function reset() {
    queued = null;
    if (pending) { resetting = true; render([]); return; }
    const saved = available ? read(history.state) : null;
    if (saved?.length) consume(saved, []);
    else { render([]); write([], false); }
  }
  window.addEventListener('popstate', event => {
    pending = false;
    const next = read(event.state);
    if ((!enabled || resetting) && next?.length) {
      resetting = false; queued = null; consume(next, []); return;
    }
    resetting = false;
    render(enabled && next ? next : []);
    const action = queued; queued = null;
    if (enabled && next && action) open(action.name, action.data);
  });
  // Only entries created by this document are consumed. Back from the home
  // screen remains ordinary browser navigation, without a history trap.
  write([], false);
  window.schoolNavigation = {
    register(name, view) { if (!views.has(name)) views.set(name, view); },
    open, closed, reset,
    setEnabled(value) { enabled = !!value; if (!enabled) reset(); }
  };
})();
