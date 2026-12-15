/**
 * Minimal, zero-dependency W3C DOMParser & XMLSerializer implementation
 * tailored for OpenXML (.docx / .rels) testing of app.js in Node.js.
 */

function decodeXmlEntities(str) {
  if (!str || !str.includes("&")) return str;
  return str.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|amp|lt|gt|quot|apos);/g, (m, code) => {
    switch (code) {
      case "amp": return "&";
      case "lt": return "<";
      case "gt": return ">";
      case "quot": return '"';
      case "apos": return "'";
      default:
        if (code.startsWith("#x") || code.startsWith("#X")) {
          return String.fromCodePoint(parseInt(code.slice(2), 16));
        }
        if (code.startsWith("#")) {
          return String.fromCodePoint(parseInt(code.slice(1), 10));
        }
        return m;
    }
  });
}

function escapeXmlText(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function escapeXmlAttr(str) {
  return escapeXmlText(str).replace(/"/g, "&quot;");
}

function makeNodeList() {
  const arr = [];
  arr.item = function (i) {
    return this[i] || null;
  };
  return arr;
}

class XmlNode {
  constructor(nodeType) {
    this.nodeType = nodeType;
    this.parentNode = null;
    this.childNodes = makeNodeList();
  }

  get firstChild() {
    return this.childNodes.length > 0 ? this.childNodes[0] : null;
  }

  get firstElementChild() {
    return this.childNodes.find((n) => n.nodeType === 1) || null;
  }

  get nextSibling() {
    if (!this.parentNode) return null;
    const siblings = this.parentNode.childNodes;
    const idx = siblings.indexOf(this);
    return idx >= 0 && idx + 1 < siblings.length ? siblings[idx + 1] : null;
  }

  appendChild(child) {
    if (child.parentNode) {
      child.parentNode.removeChild(child);
    }
    child.parentNode = this;
    this.childNodes.push(child);
    return child;
  }

  insertBefore(newChild, refChild) {
    if (!refChild) {
      return this.appendChild(newChild);
    }
    const idx = this.childNodes.indexOf(refChild);
    if (idx === -1) throw new Error("Reference node is not a child");
    if (newChild.parentNode) {
      newChild.parentNode.removeChild(newChild);
    }
    newChild.parentNode = this;
    const insertIdx = this.childNodes.indexOf(refChild);
    this.childNodes.splice(insertIdx, 0, newChild);
    return newChild;
  }

  removeChild(child) {
    const idx = this.childNodes.indexOf(child);
    if (idx === -1) throw new Error("Node to remove is not a child");
    this.childNodes.splice(idx, 1);
    child.parentNode = null;
    return child;
  }
}

class XmlTextNode extends XmlNode {
  constructor(text) {
    super(3);
    this._data = String(text || "");
  }

  get textContent() {
    return this._data;
  }

  set textContent(val) {
    this._data = String(val ?? "");
  }
}

class XmlRawNode extends XmlNode {
  constructor(raw) {
    super(7);
    this.raw = raw;
  }

  get textContent() {
    return "";
  }
}

class XmlElement extends XmlNode {
  constructor(tagName, namespaceURI = null) {
    super(1);
    this.tagName = tagName;
    const colonIdx = tagName.indexOf(":");
    this.prefix = colonIdx >= 0 ? tagName.slice(0, colonIdx) : null;
    this.localName = colonIdx >= 0 ? tagName.slice(colonIdx + 1) : tagName;
    this.namespaceURI = namespaceURI;
    this._nsMap = {};
    this._attrs = makeNodeList(); // [{ name, localName, namespaceURI, value }]
  }

  lookupNamespaceURI(prefix) {
    return this._nsMap[prefix || ""] || null;
  }

  get attributes() {
    return this._attrs;
  }

  get textContent() {
    let out = "";
    for (const child of this.childNodes) {
      if (child.nodeType === 3 || child.nodeType === 1) {
        out += child.textContent;
      }
    }
    return out;
  }

  set textContent(val) {
    for (const c of this.childNodes) c.parentNode = null;
    this.childNodes = makeNodeList();
    const s = String(val ?? "");
    if (s.length > 0) {
      this.appendChild(new XmlTextNode(s));
    }
  }

  getAttribute(name) {
    const found = this._attrs.find((a) => a.name === name);
    return found ? found.value : null;
  }

  getAttributeNS(ns, localName) {
    const found = this._attrs.find(
      (a) => a.namespaceURI === ns && a.localName === localName
    );
    return found ? found.value : null;
  }

  setAttribute(name, value) {
    const strVal = String(value);
    const existing = this._attrs.find((a) => a.name === name);
    if (existing) {
      existing.value = strVal;
      return;
    }
    const colonIdx = name.indexOf(":");
    const localName = colonIdx >= 0 ? name.slice(colonIdx + 1) : name;
    this._attrs.push({ name, localName, namespaceURI: null, value: strVal });
  }

  setAttributeNS(ns, qualifiedName, value) {
    const strVal = String(value);
    const colonIdx = qualifiedName.indexOf(":");
    const localName = colonIdx >= 0 ? qualifiedName.slice(colonIdx + 1) : qualifiedName;
    const existing = this._attrs.find(
      (a) => (a.namespaceURI === ns && a.localName === localName) || a.name === qualifiedName
    );
    if (existing) {
      existing.name = qualifiedName;
      existing.namespaceURI = ns;
      existing.localName = localName;
      existing.value = strVal;
      return;
    }
    this._attrs.push({ name: qualifiedName, localName, namespaceURI: ns, value: strVal });
  }

  removeAttribute(name) {
    const idx = this._attrs.findIndex((a) => a.name === name);
    if (idx !== -1) this._attrs.splice(idx, 1);
  }

  removeAttributeNS(ns, localName) {
    const idx = this._attrs.findIndex((a) => a.namespaceURI === ns && a.localName === localName);
    if (idx !== -1) this._attrs.splice(idx, 1);
  }

  getElementsByTagName(tagName) {
    const results = [];
    const matchAll = tagName === "*";
    function visit(node) {
      for (const child of node.childNodes) {
        if (child.nodeType === 1) {
          if (matchAll || child.tagName === tagName || child.localName === tagName) {
            results.push(child);
          }
          visit(child);
        }
      }
    }
    visit(this);
    return results;
  }

  getElementsByTagNameNS(ns, localName) {
    const results = [];
    const matchAllNs = ns === "*";
    const matchAllLocal = localName === "*";
    function visit(node) {
      for (const child of node.childNodes) {
        if (child.nodeType === 1) {
          const nsOk = matchAllNs || child.namespaceURI === ns;
          const localOk = matchAllLocal || child.localName === localName;
          if (nsOk && localOk) {
            results.push(child);
          }
          visit(child);
        }
      }
    }
    visit(this);
    return results;
  }
}

class XmlDocument extends XmlNode {
  constructor() {
    super(9);
  }

  get documentElement() {
    return this.childNodes.find((n) => n.nodeType === 1) || null;
  }

  createElementNS(ns, qualifiedName) {
    return new XmlElement(qualifiedName, ns);
  }

  getElementsByTagName(tagName) {
    const results = [];
    for (const child of this.childNodes) {
      if (child.nodeType === 1) {
        if (tagName === "*" || child.tagName === tagName || child.localName === tagName) {
          results.push(child);
        }
        results.push(...child.getElementsByTagName(tagName));
      }
    }
    return results;
  }

  getElementsByTagNameNS(ns, localName) {
    const results = [];
    for (const child of this.childNodes) {
      if (child.nodeType === 1) {
        if ((ns === "*" || child.namespaceURI === ns) && (localName === "*" || child.localName === localName)) {
          results.push(child);
        }
        results.push(...child.getElementsByTagNameNS(ns, localName));
      }
    }
    return results;
  }
}

function parseAttributes(attrText) {
  const attrs = [];
  const re = /([^\s=/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let m;
  while ((m = re.exec(attrText)) !== null) {
    const name = m[1];
    const rawVal = m[2] !== undefined ? m[2] : m[3];
    attrs.push({ name, value: decodeXmlEntities(rawVal) });
  }
  return attrs;
}

class DOMParser {
  parseFromString(xmlString) {
    const doc = new XmlDocument();
    const nsStack = [{ xml: "http://www.w3.org/XML/1998/namespace" }];
    let currentParent = doc;

    const tokenRe = /<\?[\s\S]*?\?>|<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\/([^>\s]+)\s*>|<([^\s>/!?)][^>]*?)(\/?)>|([^<]+)/g;
    let match;

    while ((match = tokenRe.exec(xmlString)) !== null) {
      const full = match[0];

      if (full.startsWith("<?") || full.startsWith("<!--")) {
        currentParent.appendChild(new XmlRawNode(full));
        continue;
      }

      if (full.startsWith("<![CDATA[")) {
        currentParent.appendChild(new XmlTextNode(full.slice(9, -3)));
        continue;
      }

      // Closing tag
      if (match[1] !== undefined) {
        if (currentParent.parentNode) {
          currentParent = currentParent.parentNode;
          nsStack.pop();
        }
        continue;
      }

      // Opening or self-closing tag
      if (match[2] !== undefined) {
        const inner = match[2];
        const selfClosing = match[3] === "/";
        const spaceIdx = inner.search(/\s/);
        const tagName = spaceIdx === -1 ? inner : inner.slice(0, spaceIdx);
        const attrChunk = spaceIdx === -1 ? "" : inner.slice(spaceIdx);
        const rawAttrs = parseAttributes(attrChunk);

        const inheritedNs = { ...nsStack[nsStack.length - 1] };
        for (const a of rawAttrs) {
          if (a.name === "xmlns") {
            inheritedNs[""] = a.value;
          } else if (a.name.startsWith("xmlns:")) {
            inheritedNs[a.name.slice(6)] = a.value;
          }
        }

        const colonIdx = tagName.indexOf(":");
        const prefix = colonIdx >= 0 ? tagName.slice(0, colonIdx) : "";
        const elemNs = inheritedNs[prefix] || null;

        const el = new XmlElement(tagName, elemNs);
        el._nsMap = inheritedNs;
        for (const a of rawAttrs) {
          const aColon = a.name.indexOf(":");
          const aPrefix = aColon >= 0 ? a.name.slice(0, aColon) : null;
          const aLocal = aColon >= 0 ? a.name.slice(aColon + 1) : a.name;
          const aNs = aPrefix ? inheritedNs[aPrefix] || null : null;
          el._attrs.push({
            name: a.name,
            localName: aLocal,
            namespaceURI: aNs,
            value: a.value,
          });
        }

        currentParent.appendChild(el);
        if (!selfClosing) {
          currentParent = el;
          nsStack.push(inheritedNs);
        }
        continue;
      }

      // Text node
      if (match[4] !== undefined) {
        currentParent.appendChild(new XmlTextNode(decodeXmlEntities(match[4])));
      }
    }

    return doc;
  }
}

function serializeNode(node) {
  if (node.nodeType === 9) {
    return node.childNodes.map(serializeNode).join("");
  }
  if (node.nodeType === 7) {
    return node.raw;
  }
  if (node.nodeType === 3) {
    return escapeXmlText(node.textContent);
  }
  if (node.nodeType === 1) {
    const attrStr = node._attrs
      .map((a) => ` ${a.name}="${escapeXmlAttr(a.value)}"`)
      .join("");
    if (node.childNodes.length === 0) {
      return `<${node.tagName}${attrStr}/>`;
    }
    const inner = node.childNodes.map(serializeNode).join("");
    return `<${node.tagName}${attrStr}>${inner}</${node.tagName}>`;
  }
  return "";
}

class XMLSerializer {
  serializeToString(doc) {
    return serializeNode(doc);
  }
}

module.exports = { DOMParser, XMLSerializer };
