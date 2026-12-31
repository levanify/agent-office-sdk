import { Result } from 'effect'
import { readAs } from '@office/core'
import type { RawEdit } from '@office/core'
import { BlockId, type DocReader } from '@office/doc'
import { everyElement } from '@office/ooxml'
import { RandomEdits } from './random-edits.ts'

export interface EditSource {
  readonly step: (doc: DocReader) => RawEdit
}
const styles = ['Own one', 'Own two', 'Own three', 'Quote'],
  texts = ['Rate 10', 'see there', '48.2 of debt', 'A', 'two words\nand more', '']
export class EditsAcrossParts implements EditSource {
  readonly #next: () => number
  readonly #usual: RandomEdits
  constructor(next: () => number) {
    this.#next = next
    this.#usual = new RandomEdits(next)
  }
  #of<T>(all: readonly [T, ...(readonly T[])]): T {
    return all[Math.floor(this.#next() * all.length)] ?? all[0]
  }
  #anywhere(doc: DocReader): string {
    const [body = [], ...others] = [...doc.stories]
      .sort((a, b) => Number(b.path === doc.main) - Number(a.path === doc.main))
      .map((s) =>
        s.blocks
          .filter((b) => b.attributes['w:type'] === undefined)
          .flatMap((b) => [...everyElement(b)])
          .flatMap((e) => {
            const id = readAs(BlockId, e.attributes['k'])
            return e.name === 'w:p' && Result.isSuccess(id) ? [id.success] : []
          }),
      )
    const from = others.length > 0 && this.#next() < 0.5 ? others.flat() : body
    return from[Math.floor(this.#next() * from.length)] ?? 'paragraph 1'
  }
  #beside(doc: DocReader): unknown {
    const at = this.#anywhere(doc)
    return this.#next() < 0.6 ? { after: at } : { before: at }
  }
  step(doc: DocReader): RawEdit {
    if (this.#next() < 0.35) return this.#usual.step(doc)
    const at = this.#anywhere(doc),
      text = this.#of(['Rate 10', ...texts]),
      style = (): string => this.#of(['Own one', ...styles]),
      line = text.replaceAll('\n', ' ')
    return this.#of<() => RawEdit>([
      () => ({ edit: 'moveBlocks', blocks: [at], where: this.#beside(doc) }),
      () => ({ edit: 'moveBlocks', blocks: [...new Set([at, this.#anywhere(doc)])], where: this.#beside(doc) }),
      () => ({ edit: 'moveBlocks', blocks: [at], where: this.#of<unknown>(['start', 'end']) }),
      () => ({
        edit: 'addReference',
        at,
        to: this.#anywhere(doc),
        show: this.#of([undefined, 'text', 'number', 'page']),
      }),
      () => ({
        edit: 'addReference',
        at: `paragraph ${this.#of([1, 2, 3, 4])}`,
        to: `paragraph ${this.#of([1, 2, 3, 4])}`,
      }),
      () => ({
        edit: 'insertBlocks',
        where: this.#beside(doc),
        blocks: [{ paragraph: text }, { paragraph: line }].slice(0, this.#of([1, 2])),
      }),
      () => ({ edit: 'deleteBlocks', blocks: [at], linksMayGo: true }),
      () => ({
        edit: 'setText',
        at,
        text: line,
        part: this.#of([undefined, { from: 0, to: 0 }, { from: 0, to: 1 }]),
        linksMayGo: true,
      }),
      () => ({ edit: 'splitParagraph', at, offset: this.#of([0, 1, 4]) }),
      () => ({ edit: 'joinParagraphs', first: at }),
      () => ({
        edit: 'setHyperlink',
        at,
        to: this.#of(['https://example.com/a', 'https://example.com/b', this.#anywhere(doc)]),
      }),
      () => ({ edit: 'addPicture', where: { in: at }, upload: 'u_logo', description: 'Logo' }),
      () => ({ edit: 'addFootnote', at, offset: 0, text: 'A note' }),
      () => ({ edit: 'addComment', at, text: 'Is this right?' }),
      () => ({
        edit: 'setHeaderFooter',
        kind: this.#of(['header', 'footer']),
        content: this.#of<unknown>([null, [{ paragraph: 'Top' }, { paragraph: 'Second' }]]),
      }),
      () => ({ edit: 'setFootnote', footnote: 'footnote 1', text: this.#of([null, 'Other']) }),
      () => ({ edit: 'setNamedStyle', name: style(), basedOn: style(), text: { bold: this.#next() < 0.5 } }),
      () => ({ edit: 'setNamedStyle', name: style(), basedOn: style(), next: style() }),
      () => ({ edit: 'setParagraphStyle', at, named: style() }),
    ])()
  }
}
