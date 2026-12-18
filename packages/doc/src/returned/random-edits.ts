import type { RawEdit } from '@office/core'
import type { DocReader } from '../model/doc.ts'

const words = ['alpha', 'beta', 'gamma', 'delta', 'epsilon', 'zeta', 'eta', 'theta', 'iota', 'kappa'] as const
export function numbersFrom(seed: number): () => number {
  let state = seed
  return () => { state = (state * 1_103_515_245 + 12_345) & 0x7f_ff_ff_ff; return state / 0x7f_ff_ff_ff }
}
const pick = <T>(next: () => number, from: readonly T[], otherwise: T): T => from[Math.floor(next() * from.length)] ?? otherwise
export function randomEdit(next: () => number, reader: DocReader): RawEdit {
  const upTo = (n: number): number => 1 + Math.floor(next() * n), count = Math.max(1, reader.blocks.filter((b) => b.kind === 'paragraph').length)
  const at = (): string => `paragraph ${upTo(count)}`, say = (): string => Array.from({ length: upTo(6) }, () => pick(next, words, 'alpha')).join(' '), table = 'table 1'
  const kinds: readonly (() => RawEdit)[] = [
    () => ({ edit: 'setText', at: at(), text: say() }),
    () => ({ edit: 'insertBlocks', where: { after: at() }, blocks: [{ paragraph: say(), ...(next() < 0.3 ? { named: 'Heading 2' } : {}) }] }),
    () => ({ edit: 'deleteBlocks', blocks: [at()], linksMayGo: true }),
    () => ({ edit: 'moveBlocks', blocks: [at()], where: { after: at() } }),
    () => ({ edit: 'setTextStyle', at: at(), style: next() < 0.5 ? { bold: true } : { colour: '#00AA00', size: 14 } }),
    () => ({ edit: 'setParagraphStyle', at: at(), style: { align: 'right', spaceAfter: 3 } }),
    () => ({ edit: 'setParagraphStyle', at: at(), named: 'Quote' }),
    () => ({ edit: 'joinParagraphs', first: at() }),
    () => ({ edit: 'splitParagraph', at: at(), offset: upTo(9) - 1 }),
    () => ({ edit: 'setTableCells', table, cells: `${pick(next, ['A', 'B', 'C'], 'A')}${upTo(4)}`, content: [[say()]], linksMayGo: true }),
    () => ({ edit: 'insertTableRows', table, before: upTo(5), content: [[say(), say(), say()]] }),
    () => ({ edit: 'deleteTableRows', table, rows: [upTo(4)], linksMayGo: true }),
    () => ({ edit: 'insertTableColumns', table, before: upTo(3), count: 1 }),
    () => ({ edit: 'deleteTableColumns', table, columns: [upTo(3)], linksMayGo: true }),
    () => ({ edit: 'mergeTableCells', table, cells: pick(next, ['A1:B1', 'B2:C2', 'A2:A3', 'B2:B4'], 'A1:B1'), merge: true }),
    () => ({ edit: 'setList', paragraphs: [at()], list: { sign: '•' } }),
    () => ({ edit: 'insertBreak', where: { after: at() }, kind: next() < 0.5 ? 'page' : 'section' }),
    () => ({ edit: 'addFootnote', at: at(), text: say() }),
    () => ({ edit: 'insertBlocks', where: { after: at() }, blocks: [{ table: { content: [[say(), say()], [say(), say()]] } }] }),
    () => ({ edit: 'addComment', at: at(), text: say() }),
    () => ({ edit: 'setHeaderFooter', kind: next() < 0.5 ? 'header' : 'footer', content: [{ paragraph: say() }] }),
    () => ({ edit: 'setSection', section: 'all', margins: { left: 29 + upTo(50) } }),
    () => ({ edit: 'insertBlocks', where: { after: at() }, blocks: [{ picture: { upload: 'u_other', description: 'Dot' } }] }),
  ]
  return pick(next, kinds, () => ({ edit: 'setText', at: at(), text: say() }))()
}
