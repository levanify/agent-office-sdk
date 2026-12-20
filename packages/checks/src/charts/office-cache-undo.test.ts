import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { reference } from './office-charts.ts'
import { chartInFile } from './uploaded-chart.ts'

const fixture = (): Promise<Uint8Array> => readFile(join(reference, 'apache-poi/test-data/spreadsheet/47813.xlsx'))
const part = (pack: OfficePackage): string => pack.text('xl/charts/chart1.xml') ?? ''
const sine = (pack: OfficePackage): string | undefined => part(pack).split('Numbers!$B$2:$B$721')[1]?.match(/<c:pt idx="1"><c:v>([^<]+)<\/c:v>/)?.[1]

it('H11 restores the original native chart part on undo with calculated sources [cap:OFFICE-1]', async () => {
  const bytes = await fixture(), original = OfficePackage.open(bytes), work = chartInFile.sheet(bytes, 'g_2a0')
  expect(sine(original)).toBe('1.7452406437283512E-2')
  expect(part(work.pack()) === part(original)).toBe(true)
  const edit = work.run('setChartStyle', { font: 'Georgia' })
  expect(part(work.again().pack())).toContain('Georgia')
  expect(edit.undo()).toBeUndefined()
  expect(sine(work.pack())).toBe(sine(original))
  expect(part(work.pack()) === part(original)).toBe(true)
  expect(part(work.again().pack()) === part(original)).toBe(true)
})

it('H11 refreshes a dependent source through chart undo and restores its Office cache on data undo [cap:OFFICE-1]', async () => {
  const bytes = await fixture(), original = OfficePackage.open(bytes), work = chartInFile.sheet(bytes, 'g_2a0'), peer = work.twin()
  const style = work.run('setChartStyle', { font: 'Georgia' }), data = work.run('setCells', { at: 'Numbers!A3', values: [[30]] })
  expect(Number(sine(work.pack()))).toBeCloseTo(0.5, 14)
  expect(style.undo()).toBeUndefined()
  expect(Number(sine(work.again().pack()))).toBeCloseTo(0.5, 14)
  expect(part(peer.pack()) === part(original)).toBe(true)
  expect(data.undo()).toBeUndefined()
  expect(sine(work.pack())).toBe(sine(original))
  expect(part(work.pack()) === part(original)).toBe(true)
})

it('H11 retains a small genuine source edit when undoing chart formatting [cap:OFFICE-1]', async () => {
  const work = chartInFile.sheet(await fixture(), 'g_2a0'), input = 0.01745240643728352
  const style = work.run('setChartStyle', { font: 'Georgia' })
  work.run('setCells', { at: 'Numbers!B3', values: [[input]] })
  expect(style.undo()).toBeUndefined()
  expect(Number(sine(work.again().pack()))).toBe(input)
})

it('H11 distinguishes a changed angle from opening recalculation after a snapshot [cap:OFFICE-1]', async () => {
  const bytes = await fixture(), original = OfficePackage.open(bytes), work = chartInFile.sheet(bytes, 'g_2a0')
  expect(work.run('setChartStyle', { font: 'Georgia' }).undo()).toBeUndefined()
  const copy = work.twin(), angle = copy.run('setCells', { at: 'Numbers!A182', values: [[90]] })
  const at180 = part(copy.again().pack()).split('Numbers!$B$2:$B$721')[1]?.match(/<c:pt idx="180"><c:v>([^<]+)<\/c:v>/)?.[1]
  expect(Number(at180)).toBe(1)
  expect(angle.undo()).toBeUndefined()
  expect(part(copy.twin().pack()) === part(original)).toBe(true)
})

it('H11 preserves shared source formulas and row metadata on undo but exports changed angles [cap:OFFICE-1]', async () => {
  const bytes = await fixture(), original = OfficePackage.open(bytes), work = chartInFile.sheet(bytes, 'g_2a0')
  const numbers = (pack: OfficePackage): string => pack.text('xl/worksheets/sheet1.xml') ?? ''
  const cosine = (pack: OfficePackage): string | undefined => part(pack).split('Numbers!$C$2:$C$721')[1]?.match(/<c:pt idx="90"><c:v>([^<]+)<\/c:v>/)?.[1]
  const angle = work.run('setCells', { at: 'Numbers!A92', values: [[0]] })
  const edited = work.again().pack()
  expect(Number(cosine(edited))).toBe(1)
  expect(numbers(edited)).toContain('<f>COS(RADIANS(A92))</f><v>1</v>')
  expect(angle.undo()).toBeUndefined()
  const back = work.twin().pack()
  expect(cosine(back)).toBe(cosine(original))
  expect(numbers(back).includes('<c r="C92" s="3"><f t="shared" si="3"/><v>6.1257422745431001E-17</v>')).toBe(true)
  expect(numbers(back) === numbers(original)).toBe(true)
})
