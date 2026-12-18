import { writeXml } from '@office/ooxml'
import type { RichText } from '../model/cell.ts'
import type { Theme } from '../model/workbook.ts'
import { joined, slicesOf, treeOf, type Slice, type Sliced } from './xml-slices.ts'
import { readText, writeText, type FileText } from './rich-text.ts'
import { readEscaped } from './escaped-text.ts'

const simple = /^<si><t(?: xml:space="preserve")?>([^<&]*)<\/t><\/si>$/
export function readSharedTexts(text: string | undefined, theme: Theme): readonly FileText[] {
  if (text === undefined) return []
  return slicesOf(text).children.filter((c) => c.name === 'si').map((c) => {
    const plain = simple.exec(c.text)
    return plain === null ? readText(treeOf(c), theme) : { text: readEscaped(plain[1] ?? ''), rich: undefined }
  })
}

const keyOf = (text: string, rich: RichText | undefined): string => (rich === undefined ? text : `${text}\u0000${JSON.stringify(rich)}`)
const empty = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>'
export class SharedTexts {
  readonly #file: Sliced
  readonly #known: Map<string, number>
  readonly #added: Slice[] = []
  #count: number
  constructor(text: string | undefined, read: readonly FileText[]) {
    this.#file = slicesOf(text ?? empty)
    this.#known = new Map(read.map((t, i): readonly [string, number] => [keyOf(t.text, t.rich), i]).reverse())
    this.#count = read.length
  }
  get added(): boolean { return this.#added.length > 0 }
  numberOf(text: string, rich: RichText | undefined): number {
    const key = keyOf(text, rich), known = this.#known.get(key)
    if (known !== undefined) return known
    this.#known.set(key, this.#count)
    this.#added.push({ name: 'si', text: writeXml(writeText('si', { text, rich }), false) })
    return this.#count++
  }
  written(): string {
    const items = this.#file.children, last = items.findLastIndex((c) => c.name === 'si') + 1
    const open = this.#file.open.replace(/\s(count|uniqueCount)="[^"]*"/g, '')
    return joined({ ...this.#file, open: `${open.slice(0, -1)} uniqueCount="${this.#count}">`, children: [...items.slice(0, last), ...this.#added, ...items.slice(last)] })
  }
}
