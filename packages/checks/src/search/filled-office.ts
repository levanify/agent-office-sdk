import type { Company } from '../server/test-office.ts'
import { idIn } from '../server/test-office.ts'
import { invented, type Invented } from './invented-companies.ts'

export const titles = { model: 'model', deck: 'investment committee deck', report: 'due diligence report' } as const
const numbers = [1, 2, 3, 4]
async function model({ boss, shared }: Company, its: Invented): Promise<void> {
  const id = idIn(await boss.do('create', { type: 'spreadsheet', title: `${its.name} ${titles.model}`, in: shared }))
  await boss.edit(id, [
    { edit: 'renameSheet', sheet: 'Sheet1', name: 'Income statement' },
    { edit: 'setCells', at: "'Income statement'!A1", values: [['USD millions', ...its.years], ...its.lines.map((line, row) => [line, ...numbers.map((n) => 100 + row * 10 + n)])] },
    ...Object.entries(its.sheets).flatMap(([name, lines]) => [{ edit: 'addSheet', name }, { edit: 'setCells', at: `'${name}'!A1`, values: [[name, ...its.years], ...lines.map((line, row) => [line, ...numbers.map((n) => row + n / 10)])] }]),
  ])
}
async function deck({ boss, shared }: Company, its: Invented): Promise<void> {
  const id = idIn(await boss.do('create', { type: 'deck', title: `${its.name} ${titles.deck}`, in: shared }))
  await boss.edit(id, its.slides.map(({ title, text }) => ({ edit: 'addSlide', layout: 'Title and Content', where: 'end', title, texts: [text] })))
}
async function report({ boss, shared }: Company, its: Invented): Promise<void> {
  const id = idIn(await boss.do('create', { type: 'document', title: `${its.name} ${titles.report}`, in: shared }))
  await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: its.report.flatMap(({ title, text }) => [{ paragraph: title, named: 'Heading 1' }, { paragraph: text }]) }])
}
export async function fill(office: Company): Promise<void> {
  for (const its of invented) { await model(office, its); await deck(office, its); await report(office, its) }
}
