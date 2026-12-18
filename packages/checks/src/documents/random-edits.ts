import type { RawEdit } from '@office/core'
import type { Block, DocReader } from '@office/doc'

const words = ['Revenue', 'grew 12%', 'a < b & "c"', '日本語の段落', 'Ünïcode é', '😀 smile', 'tab\there', 'line\vbreak', '', ' ', '(1,204.5)', 'a  b', 'ﬁnal – dash', 'עברית'] as const
const names = ['Normal', 'Heading 1', 'Heading 2', 'Heading 3', 'Quote', 'Title', 'List Paragraph'] as const, colours = ['#1F4E79', { theme: 'accent2' }, { theme: 'accent1', lighter: 0.4 }] as const
const bullets = ['bullet', 'none', { numbers: '1.' }, { numbers: 'a)', from: 3 }, { numbers: '1.1.1' }, { sign: '–' }] as const

export class RandomEdits {
  readonly #next: () => number
  constructor(next: () => number) { this.#next = next }
  #whole(most: number): number { return Math.floor(this.#next() * most) }
  #maybe(chance = 0.5): boolean { return this.#next() < chance }
  #of<const All extends readonly [unknown, ...(readonly unknown[])]>(all: All): All[number] { return all[this.#whole(all.length)] ?? all[0] }
  #text(): string { return Array.from({ length: 1 + this.#whole(4) }, () => this.#of(words)).join(this.#maybe(0.2) ? '\n' : ' ') }
  #block(doc: DocReader, kind?: Block['kind']): Block | undefined { const all = doc.blocks.filter((b) => kind === undefined || b.kind === kind); return all[this.#whole(all.length)] }
  #paragraph(doc: DocReader): string {
    const table = this.#maybe(0.25) ? this.#block(doc, 'table') : undefined
    return table === undefined ? `paragraph ${this.#block(doc, 'paragraph')?.number ?? 1}` : this.#cell(table)
  }
  #cell(table: Block): string { return `table ${table.number} ${'ABCD'[this.#whole(4)] ?? 'A'}${1 + this.#whole(4)}` }
  #where(doc: DocReader): unknown { const b = this.#block(doc), at = `${b?.kind ?? 'paragraph'} ${b?.number ?? 1}`; return this.#of(['start', 'end', { after: at }, { before: at }, { after: this.#paragraph(doc) }]) }
  #part(length: number): unknown { const from = this.#whole(length + 1), to = from + this.#whole(length - from + 1); return this.#maybe(0.3) ? undefined : { from, to } }
  #length(doc: DocReader, at: string): number { const b = doc.blocks.find((x) => `paragraph ${x.number}` === at && x.kind === 'paragraph'); return b === undefined ? 3 : doc.inline(b.element).text.length }
  #style(): unknown { return this.#of([{ bold: true }, { italic: false, size: 14 }, { colour: this.#of(colours) }, { raised: 'super' }, { font: 'Georgia', underline: true }, { bold: null, size: null }, { highlight: '#FFFF00', capitals: 'small' }]) }
  #look(): unknown { return this.#of([{ align: 'justified' }, { spaceBefore: 12, spaceAfter: 0 }, { bullet: this.#of(bullets) }, { lineSpacing: 1.5, indent: 20 }, { keepWithNext: true, startOnNewPage: true }, { fill: { theme: 'light2' }, lineBelow: { width: 1 } }, { align: null, indent: null }]) }
  #grid(): readonly (readonly string[])[] { const wide = 1 + this.#whole(4); return Array.from({ length: 1 + this.#whole(4) }, () => Array.from({ length: wide }, () => this.#of(words))) }

  step(doc: DocReader): RawEdit {
    const p = this.#paragraph(doc), table = `table ${this.#block(doc, 'table')?.number ?? 1}`, area = this.#of(['A1', 'B2', 'A1:B1', 'A1:A2', 'A1:B2', 'B1:C2', 'all'])
    const all: readonly [() => RawEdit, ...(readonly (() => RawEdit)[])] = [
      () => ({ edit: 'setText', at: p, text: this.#text(), part: this.#part(this.#length(doc, p)), linkMayGo: true }), () => ({ edit: 'setText', at: p, text: this.#text().replaceAll('\n', ' '), part: this.#part(this.#length(doc, p)), linkMayGo: this.#maybe() }),
      () => ({ edit: 'setText', at: p, text: [{ text: 'one ' }, { text: 'two', style: this.#style() }, { linked: { artifact: 'a_1', address: 'Model!C12' } }, { text: ' web', link: 'https://example.com/?a=1&b=2' }], linkMayGo: true }),
      () => ({ edit: 'setTextStyle', at: this.#maybe(0.2) ? table : p, part: this.#part(this.#length(doc, p)), style: this.#style() }), () => ({ edit: 'setParagraphStyle', at: p, style: this.#look(), ...(this.#maybe() ? { named: this.#of(names) } : {}), ...(this.#maybe(0.2) ? { clear: true } : {}) }),
      () => ({ edit: 'replaceText', find: this.#of(['e', 'Revenue', '12', ' ']), replacement: this.#of(['', 'E&E', 'x\ty']), matchCase: this.#maybe(), wholeWords: this.#maybe(), linkMayGo: true }), () => ({ edit: 'setHyperlink', at: p, part: this.#part(this.#length(doc, p)), to: this.#of([null, 'https://example.com', 'mailto:a@example.com', 'paragraph 1', 'paragraph 2']) }),
      () => ({ edit: 'splitParagraph', at: p, offset: this.#whole(this.#length(doc, p) + 1) }), () => ({ edit: 'joinParagraphs', first: p }),
      () => ({ edit: 'insertBlocks', where: this.#where(doc), blocks: [{ paragraph: this.#text(), named: this.#of(names) }, { paragraph: this.#text(), style: this.#look() }, { table: { rows: this.#grid(), headerRows: 0 } }, { picture: { upload: 'u_logo', description: 'Logo' } }].slice(0, 1 + this.#whole(4)) }),
      () => ({ edit: 'deleteBlocks', blocks: [this.#maybe(0.3) ? table : p], linkMayGo: true }), () => ({ edit: 'moveBlocks', blocks: [...new Set([this.#maybe(0.3) ? table : p, p])], where: this.#where(doc) }),
      () => ({ edit: 'setList', paragraphs: [...new Set([p, this.#paragraph(doc)])], ...this.#of([{ list: this.#of(bullets) }, { level: 1 + this.#whole(4) }, { restartAt: 1 + this.#whole(9) }, { continues: this.#paragraph(doc) }, { list: 'bullet', level: 3 }]) }),
      () => ({ edit: 'setNamedStyle', name: this.#of([...names, 'Own style']), text: this.#style(), style: this.#look(), ...this.#of([{}, { basedOn: 'Heading 2' }, { headingLevel: 2 }, { next: 'Normal' }]) }),
      () => ({ edit: 'addTable', where: this.#where(doc), rows: this.#grid(), totalRow: this.#maybe() }), () => ({ edit: 'setTableCells', table, cells: area, ...(this.#maybe(0.7) ? { content: [[this.#text()]] } : {}), style: this.#of([undefined, { fill: this.#of(colours) }, { borders: { top: { width: 2 }, left: 'none' }, vertical: 'middle' }]), linkMayGo: true }),
      () => ({ edit: 'insertTableRows', table, before: 1 + this.#whole(5), ...(this.#maybe() ? { content: [[this.#text(), '5']] } : { count: 2 }) }), () => ({ edit: 'deleteTableRows', table, rows: [1 + this.#whole(4)], linkMayGo: true }),
      () => ({ edit: 'insertTableColumns', table, before: 1 + this.#whole(5), count: 1 + this.#whole(2) }), () => ({ edit: 'deleteTableColumns', table, columns: [1 + this.#whole(4)], linkMayGo: true }), () => ({ edit: 'mergeTableCells', table, cells: area, merge: this.#maybe(0.7) }),
      () => ({ edit: 'setTableLayout', table, ...this.#of([{ columnWidths: [80, null, 60] }, { rowHeights: [30] }, { headerRows: 1, rowsMayBreak: false }, { align: 'centre', bandedRows: false, totalRow: true }, { style: 'Table Grid' }]) }),
      () => ({ edit: 'addPicture', where: this.#maybe() ? this.#where(doc) : { in: p }, upload: 'u_logo', description: 'A logo & more', ...(this.#maybe() ? { width: 90 } : {}) }), () => ({ edit: 'setPosition', shapes: ['picture 1'], ...this.#of([{ width: 60 }, { height: 90, width: 40 }, { rotation: 30, flipH: true }, { description: 'Other words' }]) }), () => ({ edit: 'replacePicture', picture: 'picture 1', with: 'u_logo' }), () => ({ edit: 'cropPicture', picture: 'picture 1', left: this.#whole(5) / 10, top: this.#whole(5) / 10 }),
      () => ({ edit: 'insertBreak', where: this.#where(doc), kind: this.#of(['page', 'column', 'section', 'section']), starts: this.#of([undefined, 'same page', 'odd page']) }),
      () => ({ edit: 'setSection', section: this.#of(['all', 'section 1', 'section 2']), ...this.#of([{ paper: 'Letter' }, { direction: 'landscape' }, { margins: { left: 50, top: 60 } }, { columns: 2, between: 20, line: true }, { columns: 1 }, { starts: 'even page' }]) }),
      () => ({ edit: 'setHeaderFooter', section: this.#of(['all', 'section 1', 'section 2']), kind: this.#of(['header', 'footer']), pages: this.#of(['all', 'first', 'even', 'others']), content: this.#maybe(0.2) ? null : [{ paragraph: [{ text: `${this.#of(words)}\t` }, { field: 'page' }] }, { picture: { upload: 'u_logo', description: 'Logo' } }].slice(0, 1 + this.#whole(2)) }),
      () => ({ edit: 'setPageNumbers', ...this.#of([{ look: 'i' }, { start: 5 }, { section: 'section 2', look: 'A', start: null }, { look: '1', start: null }]) }), () => ({ edit: 'addFootnote', at: p, offset: this.#whole(this.#length(doc, p) + 1), text: this.#text() }),
      () => ({ edit: 'setFootnote', footnote: `footnote ${1 + this.#whole(2)}`, text: this.#maybe() ? null : 'Other text' }), () => ({ edit: 'addCaption', at: this.#maybe() ? table : 'picture 1', text: this.#text().replaceAll('\n', ' ') }),
      () => ({ edit: 'addReference', at: p, to: this.#of([this.#paragraph(doc), table, 'picture 1', 'footnote 1']), show: this.#of([undefined, 'text', 'number', 'page', 'whole']) }), () => ({ edit: 'insertContents', where: this.#where(doc), from: 1, to: 1 + this.#whole(4) }), () => ({ edit: 'updateContents', ...(this.#maybe() ? { to: 2 } : {}) }),
      () => ({ edit: 'reviewChanges', changes: this.#of(['all', ['change 1'], ['change 2', 'change 3'], [p]]), accept: this.#maybe() }), () => ({ edit: 'rename', title: `Title ${this.#whole(9)}` }), () => ({ edit: 'addComment', at: p, text: 'A remark & a question' }), () => ({ edit: 'updateLinks', links: 'all' }), () => ({ edit: 'removeLink', at: p }),
    ]
    return this.#of(all)()
  }
}
