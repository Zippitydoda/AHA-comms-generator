/**
 * Shared Node VM test harness for KHC Communication Merge Studio.
 * Parses the canonical <script src="js/..."> order directly from index.html
 * so every test suite executes the exact same module DAG as the browser app.
 */

"use strict";

const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const { DOMParser, XMLSerializer } = require("./xml-dom-shim.js");

const ROOT_DIR = path.resolve(__dirname, "..");

function getCanonicalAppScripts() {
  const html = fs.readFileSync(path.join(ROOT_DIR, "index.html"), "utf8");
  return [...html.matchAll(/<script\s+src="(js\/[^"]+)"/gi)].map((m) => m[1]);
}

function createMockElement() {
  const classes = new Set();
  return {
    addEventListener: () => {},
    classList: {
      add: (...names) => names.forEach((n) => classes.add(n)),
      remove: (...names) => names.forEach((n) => classes.delete(n)),
      toggle: (name, force) => {
        if (force === undefined) {
          if (classes.has(name)) classes.delete(name);
          else classes.add(name);
        } else if (force) {
          classes.add(name);
        } else {
          classes.delete(name);
        }
      },
      contains: (name) => classes.has(name),
    },
    querySelectorAll: () => [],
    querySelector: () => null,
    replaceChildren: () => {},
    appendChild: () => {},
    childNodes: [],
    setAttribute: () => {},
    getAttribute: () => "",
    hasAttribute: () => false,
    closest: () => null,
    contains: () => false,
    focus: () => {},
    scrollIntoView: () => {},
    style: {},
    innerHTML: "",
    textContent: "",
    value: "",
    checked: false,
    disabled: false,
    options: [],
  };
}

function loadStudioContext({
  protocol = "file:",
  loadDefaultBundle = false,
  loadDocxPreview = false,
  fetchImpl = null,
} = {}) {
  const XLSX = require(path.join(ROOT_DIR, "vendor/xlsx.full.min.js"));
  const JSZip = require(path.join(ROOT_DIR, "vendor/jszip.min.js"));

  let docxApi = { renderAsync: async () => {} };
  if (loadDocxPreview) {
    const docxCtx = {
      JSZip,
      DOMParser,
      XMLSerializer,
      Node: { ELEMENT_NODE: 1, TEXT_NODE: 3, DOCUMENT_NODE: 9 },
      window: {},
    };
    docxCtx.globalThis = docxCtx;
    vm.runInNewContext(
      fs.readFileSync(path.join(ROOT_DIR, "vendor/docx-preview.min.js"), "utf8"),
      docxCtx
    );
    docxApi = docxCtx.docx;
  }

  const elementsById = new Map();
  const appendedHeadNodes = [];
  let existingCspMeta = null;

  function getEl(id) {
    if (!elementsById.has(id)) {
      elementsById.set(id, createMockElement());
    }
    return elementsById.get(id);
  }

  const windowObj = {
    XLSX,
    JSZip,
    docx: docxApi,
    location: { protocol },
  };

  const sandbox = {
    XLSX,
    JSZip,
    Buffer,
    DOMParser,
    XMLSerializer,
    URL: { createObjectURL: () => "blob:test", revokeObjectURL: () => {} },
    Blob,
    Uint8Array,
    Set,
    Map,
    Date,
    Math,
    Number,
    String,
    Object,
    Array,
    RegExp,
    Promise,
    console,
    Intl,
    TextEncoder,
    encodeURIComponent,
    setTimeout,
    clearTimeout,
    fetch: fetchImpl,
    window: windowObj,
    document: {
      addEventListener: () => {},
      getElementById: (id) => getEl(id),
      querySelector: (sel) => {
        if (sel === 'meta[http-equiv="Content-Security-Policy"]') return existingCspMeta;
        return createMockElement();
      },
      querySelectorAll: () => [],
      createElement: (tag) => ({
        ...createMockElement(),
        tagName: String(tag || "DIV").toUpperCase(),
        httpEquiv: "",
        content: "",
        src: "",
      }),
      head: {
        appendChild: (node) => {
          appendedHeadNodes.push(node);
          if (node && node.httpEquiv === "Content-Security-Policy") {
            existingCspMeta = node;
          }
        },
      },
    },
  };

  const scripts = getCanonicalAppScripts();
  const loadList = [];
  for (const relPath of scripts) {
    loadList.push(relPath);
    if (loadDefaultBundle && relPath === "js/default-manifest.js") {
      loadList.push("js/default-bundle.js");
    }
  }

  const combined = loadList
    .map((relPath) => fs.readFileSync(path.join(ROOT_DIR, relPath), "utf8"))
    .join("\n;\n");

  vm.runInNewContext(
    `${combined}\n;this.state = state;this.windowObj = window;this.EXPECTED_SCHOOL_TEMPLATES = EXPECTED_SCHOOL_TEMPLATES;this.EXPECTED_SECRETARY_TEMPLATES = EXPECTED_SECRETARY_TEMPLATES;`,
    sandbox
  );

  return {
    app: sandbox,
    XLSX,
    JSZip,
    docxPreview: docxApi,
    windowObj: sandbox.windowObj,
    appendedHeadNodes,
    getEl,
    scripts,
  };
}

module.exports = {
  ROOT_DIR,
  DOMParser,
  XMLSerializer,
  getCanonicalAppScripts,
  createMockElement,
  loadStudioContext,
};
