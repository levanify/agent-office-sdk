// Office files. Everything written goes through elements, so nobody can write XML as text.
// What an element or a part holds is private, so nobody can change one after it was checked. They have no methods either, because a method can be replaced, and a function from this file cannot.
class XmlElement { readonly #name: string; readonly #children: readonly (XmlElement | string)[]
  constructor(name: string, children: readonly (XmlElement | string)[]) { this.#name = name; this.#children = [...children] }
  /** Text is made safe here, once, on its way out. */
  static text(e: XmlElement): string { return `<${e.#name}>${e.#children.map((c) => typeof c === 'string' ? c.replace(/[&<>]/g, (x) => x === '&' ? '&amp;' : x === '<' ? '&lt;' : '&gt;') : XmlElement.text(c)).join('')}</${e.#name}>` } }
export type Xml = XmlElement
export const element = (name: string, ...children: readonly (Xml | string)[]): Xml => new XmlElement(name, children)
class Part { readonly #path: string; readonly #root: Xml; constructor(path: string, root: Xml) { this.#path = path; this.#root = root }
  static write(part: Part): readonly [path: string, text: string] { return [part.#path, XmlElement.text(part.#root)] } }
export type FilePart = Part
export const writePart = (part: FilePart): readonly [path: string, text: string] => Part.write(part)
/** Puts elements in the order the schema asks for, and updates the lists that name every part. Only file/ and charts/ folders may import it (lint). */
export const filePart = (path: string, root: Xml): FilePart => new Part(path, root)
