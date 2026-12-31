import type { Files } from './changed-in-office.ts'
import { idIn } from './test-office.ts'
import type { Edit } from './linked-number-steps.ts'

export interface LinkedFiles {
  readonly model: string
  readonly deck: string
  readonly memo: string
  readonly second: string
}
const items = ['a', 'b', 'c', 'd', 'e', 'f', 'g', 'h', 'i', 'j'],
  columns = ['First', 'Second'] as const
const labelsOf = (its: readonly string[]): readonly string[] =>
  its.flatMap((item) => columns.map((c) => `Item ${item} ${c}`))
export const shows = {
  deck: labelsOf(items.slice(0, 4)),
  memo: labelsOf(items.slice(4, 7)),
  second: labelsOf(items.slice(7)),
}
const keyOf = (label: string): string => `K${label.replaceAll(' ', '').slice(4)}`,
  sourceAt = (label: string): string => {
    const [, item = '', column] = label.split(' ')
    return `Sheet1!${column === 'First' ? 'B' : 'C'}${items.indexOf(item) + 2}`
  }
export async function linkedFiles(files: Files): Promise<LinkedFiles> {
  const { boss, acme } = files,
    made = async (type: string, edits: readonly Edit[]): Promise<string> => {
      const id = idIn(await boss.do('create', { type, title: type, in: acme.shared }))
      await boss.edit(id, edits)
      return id
    }
  const model = await made('spreadsheet', [
    {
      edit: 'setCells',
      at: 'Sheet1!A1',
      values: [['Item', ...columns], ...items.map((item, i) => [`Item ${item}`, 1000 - i, `=B${i + 2}+0.5`])],
    },
    { edit: 'addSheet', name: 'Other' },
  ])
  const links = (labels: readonly string[], place: (i: number) => string): readonly Edit[] =>
    labels.map((label, i) => ({
      edit: 'linkTo',
      at: place(i),
      part: { find: keyOf(label) },
      artifact: model,
      address: sourceAt(label),
    }))
  const deck = await made('deck', [
    {
      edit: 'addSlide',
      layout: 'Title Only',
      where: 'end',
      title: shows.deck.map((l) => `${l}: ${keyOf(l)};`).join(' '),
    },
    ...links(shows.deck, () => 'Slide 1/Title 1'),
  ])
  const memo = await made('document', [
    { edit: 'insertBlocks', where: 'end', blocks: shows.memo.map((l) => ({ paragraph: `${l}: ${keyOf(l)};` })) },
    ...links(shows.memo, (i) => `paragraph ${i + 1}`),
  ])
  const second = await made('spreadsheet', [
    { edit: 'setCells', at: 'Sheet1!A1', values: shows.second.map((l) => [l]) },
    ...shows.second.map((l, i) => ({
      edit: 'linkTo',
      at: `Sheet1!B${i + 1}`,
      artifact: model,
      address: sourceAt(l),
    })),
  ])
  return { model, deck, memo, second }
}
