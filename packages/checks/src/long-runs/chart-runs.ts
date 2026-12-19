import { readFile } from 'node:fs/promises'
import { loadFonts } from '@office/draw'
import type { hosts } from '../charts/chart-hosts.ts'
import { prove } from '../charts/chart-proofs.ts'
import { runOfficeChain } from '../charts/office-chains.ts'
import { officeCharts, reference } from '../charts/office-charts.ts'
import { runChain } from '../charts/run-chain.ts'
import { runUploadedChain } from '../charts/uploaded-chains.ts'
import type { LongRun, Opened } from './frame.ts'

const on = (where: keyof typeof hosts) => (): Opened => ({ play: (turns, { length }) => { const { wrong, steps, refused } = runChain(turns, length, undefined, where); return { wrong, counts: { done: steps, refused: refused.length } } } })
const uploaded = (where: 'deck' | 'text' | 'sheet') => (): Opened => ({ play: (turns, { length }) => { const { wrong, steps, both, clashed, refused } = runUploadedChain(turns, length, where); return { wrong, counts: { done: steps, both, clashed, refused: refused.length } } } })
const drawn = async (): Promise<Opened> => { const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url))); return { play: (turns, { seed }) => {
  for (const _ of turns.steps(1)) { const { wrong, measured, refused, said } = prove(seed, fonts); return { wrong: wrong.length === 0 ? undefined : `${wrong.slice(0, 3).join('\n  ')}\n${said}`, counts: { measured: measured ? 1 : 0, refused: refused === undefined ? 0 : 1 } } }
  return { wrong: undefined }
} } }
const office = async (): Promise<Opened> => {
  const { charts } = await officeCharts()
  if (charts.length === 0) throw new Error(`There are no charts that Office made in ${reference}`)
  return { play: (turns, { seed, length }) => {
    const chart = charts[seed % charts.length]
    if (chart === undefined) throw new Error('There is no such chart')
    turns.say(`${chart.path} ${chart.name}`)
    const { wrong, steps, refused } = runOfficeChain(turns, length, chart)
    return { wrong, counts: { done: steps, refused: refused.length } }
  } }
}
export const chartRuns = {
  'chart-shelf': { proves: 'H04', says: 'Chains of chart edits on a chart alone', length: 12, opens: on('shelf') },
  'chart-deck': { proves: 'H12', says: 'Chains of chart edits on a slide, saved and opened at every step', length: 12, opens: on('deck') },
  'chart-sheet': { proves: 'H12', says: 'The same on a sheet, with rows, columns and cells changing in between', length: 12, opens: on('workbook') },
  'chart-doc': { proves: 'H12', says: 'The same in a document, with text and tables changing in between', length: 12, opens: on('document') },
  'chart-uploaded-deck': { proves: 'H13', says: 'Charts on slides with foreign parts, and two authors at once', length: 8, opens: uploaded('deck') },
  'chart-uploaded-doc': { proves: 'H13', says: 'The same in documents', length: 8, opens: uploaded('text') },
  'chart-uploaded-sheet': { proves: 'H13', says: 'The same on sheets', length: 8, opens: uploaded('sheet') },
  'chart-office': { proves: 'H13', says: 'Chains of edits on charts that Office made, in public files of all three types, saved and opened at every step', length: 30, opens: office },
  'chart-drawn': { proves: 'H14', says: 'Random charts, each measured against its own axes', length: 1, opens: drawn },
} as const satisfies Readonly<Record<string, LongRun>>
