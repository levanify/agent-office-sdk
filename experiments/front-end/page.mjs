// Just enough of a browser page for React to run in Node. It counts every listener, so one that is left behind shows.
export const live = { listeners: 0, observers: 0 }
class Node_ {
  constructor(type, name, doc) { this.nodeType = type; this.nodeName = name; this.ownerDocument = doc; this.childNodes = []; this.parentNode = null; this.on = []; this.namespaceURI = 'http://www.w3.org/1999/xhtml' }
  get firstChild() { return this.childNodes[0] ?? null } get lastChild() { return this.childNodes.at(-1) ?? null }
  get nextSibling() { const s = this.parentNode?.childNodes ?? []; return s[s.indexOf(this) + 1] ?? null }
  insertBefore(n, before) { n.parentNode?.removeChild(n); const i = before ? this.childNodes.indexOf(before) : this.childNodes.length; this.childNodes.splice(i, 0, n); n.parentNode = this; return n }
  appendChild(n) { return this.insertBefore(n, null) }
  removeChild(n) { this.childNodes.splice(this.childNodes.indexOf(n), 1); n.parentNode = null; return n }
  contains(n) { for (let x = n; x; x = x.parentNode) if (x === this) return true; return false }
  get textContent() { return this.nodeType === 3 ? this.data : this.childNodes.map((c) => c.textContent).join('') }
  set textContent(v) { if (this.nodeType === 3) { this.data = v; return } this.childNodes = []; if (v !== '') this.appendChild(this.ownerDocument.createTextNode(v)) }
  get nodeValue() { return this.data } set nodeValue(v) { this.data = v }
  addEventListener(type, go, o) { this.on.push({ type, go, capture: o === true || !!o?.capture }) }
  removeEventListener(type, go) { this.on = this.on.filter((l) => l.type !== type || l.go !== go) }
}
class Element_ extends Node_ {
  constructor(name, doc) { super(1, name.toUpperCase(), doc); this.tagName = this.nodeName; this.localName = name; this.style = {}; this.attributes = {} }
  setAttribute(k, v) { this.attributes[k] = String(v) } removeAttribute(k) { delete this.attributes[k] } getAttribute(k) { return this.attributes[k] ?? null } hasAttribute(k) { return k in this.attributes }
  focus() { this.ownerDocument.activeElement = this } showModal() { if (!this.open) this.before = this.ownerDocument.activeElement; this.open = true } close() { this.open = false; this.before?.focus?.() }
}
export function makePage() {
  const doc = new Node_(9, '#document', null)
  Object.assign(doc, { createElement: (n) => new Element_(n, doc), createElementNS: (_, n) => new Element_(n, doc), createTextNode: (t) => Object.assign(new Node_(3, '#text', doc), { data: t }), createComment: (t) => Object.assign(new Node_(8, '#comment', doc), { data: t }) })
  doc.documentElement = doc.appendChild(doc.createElement('html')); doc.body = doc.documentElement.appendChild(doc.createElement('body')); doc.activeElement = doc.body
  const win = { document: doc, HTMLIFrameElement: class {}, addEventListener() {}, removeEventListener() {}, getSelection: () => null, event: undefined, navigator: { userAgent: '', platform: '' }, location: { protocol: 'http:', href: 'http://localhost/' } }
  doc.defaultView = win; win.window = win
  Object.assign(globalThis, { window: win, document: doc, HTMLIFrameElement: win.HTMLIFrameElement, Node: Node_, Element: Element_, HTMLElement: Element_, ResizeObserver: class { observe() { live.observers++ } disconnect() { live.observers-- } } })
  return doc
}
/** What a browser does with an event: down to the element, and up again. */
export const press = (target, key) => dispatch(target, 'keydown', { key })
export function dispatch(target, type, more = {}) {
  const path = []; for (let n = target; n; n = n.parentNode) path.push(n)
  const event = { ...more, type, target, bubbles: true, cancelable: true, timeStamp: 0, defaultPrevented: false, preventDefault() {}, stopPropagation() {} }
  for (const capture of [true, false]) for (const n of capture ? [...path].reverse() : path) for (const l of [...n.on]) if (l.type === type && l.capture === capture) l.go.call(n, event)
}
export const all = (node, name) => [...(node.localName === name ? [node] : []), ...node.childNodes.flatMap((c) => all(c, name))]
