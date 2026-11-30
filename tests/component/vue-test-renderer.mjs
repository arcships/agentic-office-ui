import { createRequire } from "node:module";
import { pathToFileURL } from "node:url";

// Reka's forwarded refs test `instanceof Element`; the DOM-free renderer has
// no browser globals, so feature checks need the same empty constructor the
// other component suites install.
if (globalThis.Element === undefined) globalThis.Element = class Element {};
if (globalThis.DocumentFragment === undefined) globalThis.DocumentFragment = class DocumentFragment {};

const requireFromDemo = createRequire(
  new URL("../../apps/demo/package.json", import.meta.url),
);

export async function importFromDemo(specifier) {
  return import(pathToFileURL(requireFromDemo.resolve(specifier)).href);
}

export const vue = await importFromDemo("vue");

function createHostNode(type, text = "") {
  const listeners = new Map();
  return {
    type,
    text,
    props: {},
    /** Mirrors `HTMLElement.style` so `v-show` (display toggling) works. */
    style: {},
    children: [],
    parent: null,
    get options() {
      return type === "select" ? this.children.filter((child) => child.type === "option") : undefined;
    },
    getRootNode() {
      let current = this;
      while (current.parent) current = current.parent;
      return current;
    },
    addEventListener(event, listener) {
      listeners.set(event, listener);
    },
    removeEventListener(event, listener) {
      if (listeners.get(event) === listener) listeners.delete(event);
    },
    dispatchEvent(event) {
      listeners.get(event.type)?.(event);
    },
    // Focus APIs used by components that move focus after keyboard commits.
    focus() {},
    blur() {},
    select() {},
    // Reka UI's form-control bridge asks for the nearest form/field ancestor;
    // the host tree has no real DOM, so "no ancestor" is the faithful answer.
    closest() {
      return null;
    },
    getBoundingClientRect() {
      return { bottom: 0, height: 0, left: 0, right: 0, top: 0, width: 0, x: 0, y: 0 };
    },
    // Scroll APIs used by components that keep the active tab in view. Tests
    // can inspect the recorded calls or replace the method with their own spy.
    scrollIntoViewCalls: [],
    scrollIntoView(options) {
      this.scrollIntoViewCalls.push(options);
    },
  };
}

function insertHostNode(node, parent, anchor = null) {
  if (node.parent) {
    const oldIndex = node.parent.children.indexOf(node);
    if (oldIndex >= 0) node.parent.children.splice(oldIndex, 1);
  }
  node.parent = parent;
  if (!anchor) parent.children.push(node);
  else parent.children.splice(parent.children.indexOf(anchor), 0, node);
}

const teleportTargets = new Map();

function resolveTeleportTarget(selector) {
  let target = teleportTargets.get(selector);
  if (!target) {
    target = createHostNode(selector);
    teleportTargets.set(selector, target);
  }
  return target;
}

/** Returns the host node a component teleports into (defaults to `body`). */
export function teleportTarget(selector = "body") {
  return resolveTeleportTarget(selector);
}

const renderer = vue.createRenderer({
  patchProp(node, key, _previous, next) {
    if (next == null) {
      delete node.props[key];
      if (key === "value" || key === "multiple" || key === "selected") delete node[key];
    } else {
      node.props[key] = next;
      if (key === "value" || key === "multiple" || key === "selected") node[key] = next;
    }
  },
  insert(node, parent, anchor = null) {
    insertHostNode(node, parent, anchor);
  },
  remove(node) {
    if (!node.parent) return;
    const index = node.parent.children.indexOf(node);
    if (index >= 0) node.parent.children.splice(index, 1);
    node.parent = null;
  },
  createElement(type) {
    return createHostNode(type);
  },
  createText(text) {
    return createHostNode("#text", text);
  },
  createComment(text) {
    return createHostNode("#comment", text);
  },
  setText(node, text) {
    node.text = text;
  },
  setElementText(node, text) {
    const child = createHostNode("#text", text);
    child.parent = node;
    node.children = [child];
  },
  parentNode(node) {
    return node.parent;
  },
  nextSibling(node) {
    if (!node.parent) return null;
    const index = node.parent.children.indexOf(node);
    return node.parent.children[index + 1] || null;
  },
  querySelector(selector) {
    return resolveTeleportTarget(selector);
  },
  setScopeId() {},
  cloneNode(node) {
    return { ...node, props: { ...node.props }, children: [...node.children] };
  },
  insertStaticContent(content, parent, anchor) {
    const node = createHostNode("#static", content);
    insertHostNode(node, parent, anchor);
    return [node, node];
  },
});

/**
 * Build a real cancelable `Event` shaped like a KeyboardEvent.
 *
 * Node has no global `KeyboardEvent`, but `Event` is real: the viewer handler
 * sees a genuine event object whose `defaultPrevented` flips when the viewer
 * calls `preventDefault()`. The returned counter tracks those calls.
 */
export function keydownEvent(key, init = {}) {
  const event = new Event("keydown", { cancelable: true });
  for (const [name, value] of Object.entries({
    key,
    ctrlKey: false,
    metaKey: false,
    altKey: false,
    shiftKey: false,
    target: null,
    ...init,
  })) {
    if (name === "preventDefault") continue;
    Object.defineProperty(event, name, { configurable: true, value });
  }
  let prevented = 0;
  const nativePreventDefault = event.preventDefault.bind(event);
  Object.defineProperty(event, "preventDefault", {
    configurable: true,
    value() {
      prevented += 1;
      nativePreventDefault();
    },
  });
  return { event, preventedCount: () => prevented };
}

export function walk(node, result = []) {
  result.push(node);
  for (const child of node.children || []) walk(child, result);
  return result;
}

export function textContent(node) {
  return walk(node)
    .filter((item) => item.type === "#text" || item.type === "#static")
    .map((item) => item.text)
    .join("");
}

export function findByTestId(root, testId) {
  return walk(root).find((node) => node.props?.["data-testid"] === testId);
}

export async function mount(component, props = {}) {
  const root = createHostNode("#root");
  const warnings = [];
  const app = renderer.createApp({
    render: () => vue.h(component, props),
  });
  app.config.warnHandler = (message) => warnings.push(message);
  app.mount(root);
  await vue.nextTick();
  return { app, root, warnings };
}

export async function waitFor(predicate, message, timeoutMs = 2_000) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    await vue.nextTick();
    if (predicate()) return;
    await new Promise((resolve) => setTimeout(resolve, 5));
  }
  throw new Error(`Timed out waiting for ${message}`);
}
