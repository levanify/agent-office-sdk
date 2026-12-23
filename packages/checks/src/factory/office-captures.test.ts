import { copyFileSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { basename, join } from 'node:path'
import { expect, it } from 'vitest'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { references } from '../../factory/expanded/native.ts'
import type { Desk, Ended, Papers, Window } from '../../factory/native/drive.ts'
import { beforeOffice, byOffice, same } from '../../factory/native/judge.ts'
import { receiptsFor } from '../../factory/native/receipts.ts'
import { askForAccess, captureAll } from '../../factory/native/session.ts'
import { type Specimen, workbook } from '../../factory/native/specimen.ts'
import { Store } from '../../factory/native/store.ts'

const limits = { each: 60_000, patience: 5_000 },
  quiet = { say: (): void => undefined },
  build = 'a'.repeat(40)
const totals = (length: number): Uint8Array =>
  workbook([{ edit: 'setCells', at: 'Sheet1!A1', values: [['North', length], ['South', 95], ['Total', '=SUM(B1:B2)']] }])
const specimen = (name: string, broken?: true): Specimen => ({
  name,
  program: 'Excel',
  make: () => totals(120),
  claims: [{ line: 'S01', did: 'numbers and a total', file: { 'Sheet1!B3 value': 215 }, live: { 'Sheet1!B3 shown': 215 } }],
  ...(broken === undefined ? {} : { broken }),
})
interface Behaviour {
  readonly window?: string
  readonly hangs?: boolean
  readonly answer?: Ended
  readonly saves?: Uint8Array
}
class PretendOffice {
  #now = 0
  #next = 10
  #windows: readonly Window[] = [{ id: 1, title: 'Private plans' }]
  #open: readonly string[] = ['Private plans.xlsx']
  readonly started: string[] = []
  readonly closed: string[] = []
  readonly #does: (papers: Papers) => Behaviour
  constructor(does: (papers: Papers) => Behaviour = () => ({})) {
    this.#does = does
  }
  answerDialog(): void {
    this.#windows = this.#windows.filter(({ id }) => id === 1)
  }
  readonly desk: Desk = {
    windows: () => this.#windows,
    openNames: () => this.#open,
    start: (_program, papers) => {
      const { window, hangs, answer, saves } = this.#does(papers)
      this.started.push(basename(papers.source))
      this.#open = [...this.#open, basename(papers.source)]
      if (window !== undefined) this.#windows = [...this.#windows, { id: ++this.#next, title: window }]
      if (saves === undefined) copyFileSync(papers.source, papers.saved)
      else writeFileSync(papers.saved, saves)
      const good: Ended = {
        code: 0,
        out: ['program version\u001F16.118', 'opened as\u001Fit', 'Sheet1!B3 shown\u001F215'].join('\u001E'),
        says: '',
      }
      return { ended: () => (hangs === true ? undefined : (answer ?? good)), stop: () => undefined }
    },
    close: (_program, name) => {
      this.closed.push(name)
      this.#open = this.#open.filter((one) => one !== name)
    },
    now: () => this.#now,
    pause: (milliseconds) => {
      this.#now += milliseconds
      return Promise.resolve()
    },
  }
}
async function inFolder(work: (store: Store) => Promise<void>): Promise<void> {
  const folder = mkdtempSync(join(tmpdir(), 'captures-'))
  try {
    await work(new Store(folder, 'own names'))
  } finally {
    rmSync(folder, { recursive: true, force: true })
  }
}

it('M04 writes a receipt only when Office and our reader both show the expected result', async () => {
  await inFolder(async (store) => {
    const one = specimen('totals'),
      office = new PretendOffice()
    expect(beforeOffice(one, one.make()).every(same)).toBe(true)
    const { captures } = await captureAll(office.desk, store, [one], limits, quiet)
    const capture = captures.get('Excel/totals')
    if (capture?.outcome.kind !== 'saved') throw new Error('The specimen was not saved')
    const { live } = capture.outcome
    const rows = byOffice(one, { saved: store.saved(one, capture), live, pages: [] })
    expect(rows.map(({ at, actual }) => [at, actual])).toEqual([
      ['Sheet1!B3 value · saved by Office', 215],
      ['Sheet1!B3 value · reopened by us', 215],
      ['Sheet1!B3 shown · on screen in Office', 215],
    ])
    const files = receiptsFor(build, [{ capture: { ...capture, saved: fingerprint('another file') }, rows }])
    const path = 'docs/coverage/evidence/native/s01-excel-aaaaaaaa'
    expect([...files.keys()]).toEqual([path + '-cases.json', path + '.json'])
    expect(references({ id: 'S01', build, expected: '3 matched' }, files.get(path + '-cases.json') ?? '')).toHaveLength(3)

    const wrong = byOffice(one, { saved: totals(121), live, pages: [] })
    expect(wrong.filter((row) => !same(row)).map(({ at, expected, actual }) => [at, expected, actual])).toEqual([
      ['Sheet1!B3 value · saved by Office', 215, 216],
      ['Sheet1!B3 value · reopened by us', 215, 216],
    ])
    expect(receiptsFor(build, [{ capture, rows: wrong }]).size).toBe(0)
  })
})

it('M04 stops at a file access request and continues there after a person has answered', async () => {
  await inFolder(async (store) => {
    const all = [specimen('first'), specimen('second'), specimen('third')]
    const office = new PretendOffice(({ source }) => (source.includes('second') ? { window: 'Grant File Access', hangs: true } : {}))
    const first = await captureAll(office.desk, store, all, limits, quiet)
    expect(first.stopped).toHaveLength(1)
    expect(office.started.map((one) => one.split('-')[1])).toEqual(['first', 'second'])
    const again = await captureAll(office.desk, store, all, limits, quiet)
    expect(again.stopped[0]?.why).toContain('already shows a window')
    expect(office.started).toHaveLength(2)

    const answered = new PretendOffice()
    expect((await captureAll(answered.desk, store, all, limits, quiet)).stopped).toEqual([])
    expect(answered.started.map((one) => one.split('-')[1])).toEqual(['second', 'third'])
  })
})

it('M04 recognises a repair question, a refusal and a program that never answers', async () => {
  const refusal = { code: 1, out: '', says: 'The file is corrupt' }
  for (const [behaviour, kind] of [
    [{ window: 'Alert', hangs: true }, 'dialog'],
    [{ window: 'Alert' }, 'dialog'],
    [{ answer: refusal }, 'refused'],
    [{ answer: { ...refusal, code: 0, says: '' } }, 'refused'],
    [{ hangs: true }, 'too slow'],
  ] as const)
    await inFolder(async (store) => {
      const office = new PretendOffice(() => behaviour)
      const { captures, stopped } = await captureAll(office.desk, store, [specimen('broken', true)], limits, quiet)
      expect(captures.get('Excel/broken')?.outcome.kind).toBe(kind)
      expect(stopped).toHaveLength(kind === 'refused' ? 0 : 1)
    })
})

it('M04 leaves every document that it did not open alone', async () => {
  await inFolder(async (store) => {
    const office = new PretendOffice()
    await captureAll(office.desk, store, [specimen('one'), specimen('two')], limits, quiet)
    expect(office.closed.every((name) => /^excel-(one|two)-[a-f0-9]{8}\.xlsx$/.test(name))).toBe(true)
    expect(office.desk.openNames('Excel')).toEqual(['Private plans.xlsx'])
  })
})

it('M04 finds out whether access covers the folder or one file only', async () => {
  await inFolder(async (store) => {
    const given = (name: string): Papers => {
      const papers = store.papers(specimen(name), fingerprint(name))
      store.lay(papers, totals(120))
      return papers
    }
    const files = { first: given('first'), second: given('second') },
      asked = { ...limits, person: 10_000 }
    expect(await askForAccess(new PretendOffice().desk, 'Excel', files, asked, quiet)).toBe('the folder')
    const only = new PretendOffice(({ source }) => (source.includes('second') ? { window: 'Open', hangs: true } : {}))
    expect(await askForAccess(only.desk, 'Excel', files, asked, quiet)).toBe('one file')
    const nobody = new PretendOffice(() => ({ window: 'Open', hangs: true }))
    expect(await askForAccess(nobody.desk, 'Excel', files, asked, quiet)).toBe('nothing')
  })
})

it('M04 refuses a saved copy that was changed after Office wrote it', async () => {
  await inFolder(async (store) => {
    const one = specimen('kept'),
      { captures } = await captureAll(new PretendOffice().desk, store, [one], limits, quiet),
      capture = captures.get('Excel/kept')
    if (capture === undefined) throw new Error('Nothing was kept')
    expect(readFileSync(store.papers(one, capture.input).source)).toHaveLength(one.make().length)
    expect(() => store.saved(one, { ...capture, saved: fingerprint('other') })).toThrow('changed after Office saved it')
  })
})
