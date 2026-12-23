import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { Desk } from '../../factory/native/drive.ts'
import { byOffice } from '../../factory/native/judge.ts'
import { captureAll } from '../../factory/native/session.ts'
import { convertedWorkbook, type Specimen } from '../../factory/native/specimen.ts'
import { Store } from '../../factory/native/store.ts'
import { expect, it } from 'vitest'

const holding = (length: number): Uint8Array =>
  convertedWorkbook('ods', [{ edit: 'setCells', at: 'Sheet1!A1', values: [[length], ['=A1*2']] }])
const specimen: Specimen = {
  name: 'kept-as-ods',
  program: 'Excel',
  ending: 'ods',
  savesInPlace: true,
  make: () => holding(20),
  claims: [{ line: 'F01', did: 'Excel saves the ODS itself', file: { 'Sheet1!A2 value': 40 } }],
}
async function savedBy(writes: Uint8Array | undefined) {
  const folder = mkdtempSync(join(tmpdir(), 'in-place-'))
  try {
    const store = new Store(folder),
      desk: Desk = {
        windows: () => [],
        openNames: () => [],
        start: (_program, papers, asked) => {
          expect(asked.savesInPlace).toBe(true)
          expect(papers.saved).toBe(papers.source)
          if (writes !== undefined) writeFileSync(papers.saved, writes)
          return { ended: () => ({ code: 0, out: 'opened as\u001Fit', says: '' }), stop: () => undefined }
        },
        close: () => undefined,
        now: () => 0,
        pause: () => Promise.resolve(),
      },
      { captures } = await captureAll(desk, store, [specimen], { each: 1000, patience: 1000 }, { say: () => undefined })
    const capture = captures.get('Excel/kept-as-ods')
    if (capture === undefined) throw new Error('The file was not opened')
    return {
      outcome: capture.outcome.kind,
      rows:
        capture.outcome.kind === 'saved'
          ? byOffice(specimen, { saved: store.saved(specimen, capture), live: {}, pages: [] })
          : [],
    }
  } finally {
    rmSync(folder, { recursive: true, force: true })
  }
}

it('M04 reads an older format from what Office wrote over our file, and shows a wrong number in it', async () => {
  const { outcome, rows } = await savedBy(holding(21))
  expect(outcome).toBe('saved')
  expect(rows.map(({ at, expected, actual }) => [at, expected, actual])).toEqual([
    ['Sheet1!A2 value · reopened by us', 40, 42],
  ])
})
it('M04 counts an older file that Office left unchanged as not saved', async () => {
  expect(await savedBy(undefined)).toEqual({ outcome: 'refused', rows: [] })
})
