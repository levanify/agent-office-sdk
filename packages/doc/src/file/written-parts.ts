import { bytesOfText, readIfWhole, textOfBytes, writeXml, type Element } from '@office/ooxml'
import type { Part } from '../model/parts.ts'

export class WrittenParts {
  readonly #parts: Map<string, Part>
  constructor(parts: ReadonlyMap<string, Part>) {
    this.#parts = new Map(parts)
  }
  get all(): ReadonlyMap<string, Part> {
    return this.#parts
  }
  set(path: string, part: Part): void {
    this.#parts.set(path, part)
  }
  free(pattern: string): string {
    let n = 1
    while (this.#parts.has(pattern.replace('#', String(n)))) n++
    return pattern.replace('#', String(n))
  }
  attach(owner: string, path: string, type: string, part: Part): void {
    const from = this.#parts.get(owner)
    if (from === undefined) return
    let n = from.relations.length + 1
    while (from.relations.some((r) => r.id === `rId${n}`)) n++
    this.#parts.set(path, part)
    this.#parts.set(owner, {
      ...from,
      relations: [...from.relations, { id: `rId${n}`, type, target: path, external: false }],
    })
  }
  remove(owner: string, path: string): void {
    const from = this.#parts.get(owner)
    this.#parts.delete(path)
    if (from !== undefined)
      this.#parts.set(owner, { ...from, relations: from.relations.filter((r) => r.target !== path) })
  }
  rewrite(path: string, change: (root: Element | undefined) => Element): void {
    const part = this.#parts.get(path)
    if (part?.content.kind === 'bytes')
      this.#parts.set(path, {
        ...part,
        content: { kind: 'bytes', bytes: bytesOfText(writeXml(change(readIfWhole(textOfBytes(part.content.bytes))))) },
      })
  }
}
