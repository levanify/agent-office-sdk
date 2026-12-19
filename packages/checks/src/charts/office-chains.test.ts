import { describe, expect, it } from 'vitest'
import { runHalfFromOffice } from './office-chains.ts'
import { officeCharts } from './office-charts.ts'

describe('chains of edits on charts that Office made', () => {
  it('H11 survives chains of up to 30 edits, half of them from charts that Office made, each step saved and opened again', async () => {
    const { charts } = await officeCharts(), wrong: string[] = [], lengths: number[] = []
    expect(new Set(charts.map((c) => c.where))).toEqual(new Set(['deck', 'text', 'sheet']))
    expect(charts.length).toBeGreaterThan(80)
    for (let seed = 1; seed <= 80; seed++) { const { start, ran } = runHalfFromOffice(seed, charts); lengths.push(ran.steps); if (ran.wrong !== undefined) wrong.push(`chain ${seed} from ${start}: ${ran.wrong}`) }
    expect(wrong).toEqual([])
    expect(Math.max(...lengths)).toBeGreaterThan(15)
  }, 900_000)
})
