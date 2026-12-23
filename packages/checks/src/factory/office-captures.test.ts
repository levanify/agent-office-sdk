import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { basename, join } from 'node:path'
import { packFiles, unpackFiles } from '@office/ooxml'
import { expect, it } from 'vitest'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { references } from '../../factory/expanded/native.ts'
import { sha } from '../../factory/native/digest.ts'
import type { Desk, Ended, Papers, Window } from '../../factory/native/drive.ts'
import { beforeOffice, byOffice, caught, same } from '../../factory/native/judge.ts'
import { receiptsFor } from '../../factory/native/receipts.ts'
import { captureFile, closeNamed, openNames } from '../../factory/native/scripts.ts'
import { askForAccess, captureAll } from '../../factory/native/session.ts'
import { shownIn, type Specimen, workbook } from '../../factory/native/specimen.ts'
import { Altered, Store } from '../../factory/native/store.ts'

const limits = { each: 60_000, patience: 5_000 },
  quiet = { say: (): void => undefined },
  build = 'a'.repeat(40)
const lengths: Readonly<Record<string, number>> = { second: 121, third: 122 }
const totals = (length: number): Uint8Array =>
  workbook([
    {
      edit: 'setCells',
      at: 'Sheet1!A1',
      values: [
        ['North', length],
        ['South', 95],
        ['Total', '=SUM(B1:B2)'],
      ],
    },
  ])
const specimen = (name: string, trap?: 'damaged file'): Specimen => ({
  name,
  program: 'Excel',
  make: () => totals(lengths[name] ?? 120),
  claims: [
    { line: 'S01', did: 'numbers and a total', file: { 'Sheet1!B3 value': 215 }, live: { 'Sheet1!B3 shown': 215 } },
  ],
  ...(trap === undefined ? {} : { trap }),
})
interface Behaviour {
  readonly window?: string
  readonly hangs?: boolean
  readonly answer?: Ended
  readonly saves?: Uint8Array
  readonly savesNothing?: boolean
}
class PretendOffice {
  #now = 0
  #next = 10
  #windows: readonly Window[] = [{ id: 1, title: 'Private plans', layer: 0 }]
  #open: readonly string[] = ['Private plans.xlsx']
  #started: readonly string[] = []
  #closed: readonly string[] = []
  readonly #does: (papers: Papers) => Behaviour
  constructor(does: (papers: Papers) => Behaviour = () => ({})) {
    this.#does = does
  }
  get started(): readonly string[] {
    return this.#started
  }
  get closed(): readonly string[] {
    return this.#closed
  }
  answerDialog(): void {
    this.#windows = this.#windows.filter(({ id }) => id === 1)
  }
  readonly desk: Desk = {
    windows: () => this.#windows,
    openNames: () => this.#open,
    start: (_program, papers) => {
      const { window, hangs, answer, saves, savesNothing = false } = this.#does(papers)
      this.#started = [...this.#started, sha(readFileSync(papers.source))]
      this.#open = [...this.#open, basename(papers.source)]
      if (window !== undefined) this.#windows = [...this.#windows, { id: ++this.#next, title: window, layer: 0 }]
      if (!savesNothing) writeFileSync(papers.saved, saves ?? readFileSync(papers.source))
      const good: Ended = {
        code: 0,
        out: ['program version\u001F16.118', 'opened as\u001Fit', 'Sheet1!B3 shown\u001F215'].join('\u001E'),
        says: '',
      }
      return { ended: () => (hangs === true ? undefined : (answer ?? good)), stop: () => undefined }
    },
    close: (_program, name) => {
      this.#closed = [...this.#closed, name]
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
    await work(new Store(folder))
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
    const { files } = receiptsFor(build, [one], [{ capture: { ...capture, saved: fingerprint('another file') }, rows }])
    const path = 'docs/coverage/evidence/native/s01-excel-aaaaaaaa'
    expect([...files.keys()]).toEqual([path + '-cases.json', path + '.json'])
    expect(references({ id: 'S01', build, expected: '3 matched' }, files.get(path + '-cases.json') ?? '')).toHaveLength(
      3,
    )

    const wrong = byOffice(one, { saved: totals(121), live, pages: [] })
    expect(wrong.filter((row) => !same(row)).map(({ at, expected, actual }) => [at, expected, actual])).toEqual([
      ['Sheet1!B3 value · saved by Office', 215, 216],
      ['Sheet1!B3 value · reopened by us', 215, 216],
    ])
    expect(receiptsFor(build, [one], [{ capture, rows: wrong }]).files.size).toBe(0)
  })
})
it('M04 writes no receipt for a feature while Office refused or never opened one of its files, and names that file', async () => {
  await inFolder(async (store) => {
    const names = ['totals', 'second', 'third'],
      [first, second, third] = names.map((name) => specimen(name))
    if (first === undefined || second === undefined || third === undefined) throw new Error('Three files are needed')
    const other: Specimen = { ...third, claims: third.claims.map((claim) => ({ ...claim, line: 'S02' })) },
      desk = new PretendOffice().desk,
      { captures } = await captureAll(desk, store, [first, second, other], limits, quiet)
    const judged = (one: Specimen) => {
      const capture = captures.get('Excel/' + one.name)
      if (capture?.outcome.kind !== 'saved') throw new Error(one.name + ' was not saved')
      const rows = byOffice(one, { saved: store.saved(one, capture), live: capture.outcome.live, pages: [] })
      return {
        capture: { ...capture, saved: fingerprint('saved ' + one.name) },
        rows: rows.map((row) => ({ ...row, actual: row.expected })),
      }
    }
    const refused = { ...judged(second).capture, outcome: { kind: 'refused', says: 'No' } } as const,
      all = [first, second, other]
    const receipts = (proven: Parameters<typeof receiptsFor>[2]) => {
      const { files, withheld } = receiptsFor(build, all, proven)
      return { files: [...files.keys()].map((path) => basename(path)), withheld }
    }
    const s02 = ['s02-excel-aaaaaaaa-cases.json', 's02-excel-aaaaaaaa.json']
    expect(receipts([judged(first), judged(other)])).toEqual({
      files: s02,
      withheld: ['S01 Excel/second was not opened or not saved'],
    })
    expect(receipts([judged(first), { capture: refused, rows: [] }, judged(other)])).toEqual({
      files: s02,
      withheld: ['S01 Excel/second was not opened or not saved'],
    })
    expect(receipts([judged(first), { ...judged(second), rows: [] }, judged(other)])).toEqual({
      files: s02,
      withheld: ['S01 Excel/second was not compared'],
    })
    expect(receipts(all.map(judged)).files).toEqual([
      's01-excel-aaaaaaaa-cases.json',
      's01-excel-aaaaaaaa.json',
      ...s02,
    ])
    expect(receipts(all.map(judged)).withheld).toEqual([])
  })
})

it('M04 stops at a file access request and continues there after a person has answered', async () => {
  await inFolder(async (store) => {
    const all = [specimen('first'), specimen('second'), specimen('third')],
      [one, two, three] = all.map((each) => sha(each.make()))
    const office = new PretendOffice(({ source }) =>
      sha(readFileSync(source)) === two ? { window: 'Grant File Access', hangs: true } : {},
    )
    const first = await captureAll(office.desk, store, all, limits, quiet)
    expect(first.stopped).toHaveLength(1)
    expect(office.started).toEqual([one, two])
    const again = await captureAll(office.desk, store, all, limits, quiet)
    expect(again.stopped).toHaveLength(1)
    expect(office.started).toHaveLength(2)

    const answered = new PretendOffice()
    expect((await captureAll(answered.desk, store, all, limits, quiet)).stopped).toEqual([])
    expect(answered.started).toEqual([two, three])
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
      const { captures, stopped } = await captureAll(
        office.desk,
        store,
        [specimen('broken', 'damaged file')],
        limits,
        quiet,
      )
      expect(captures.get('Excel/broken')?.outcome.kind).toBe(kind)
      expect(caught('damaged file', kind, [])).toBe(kind === 'dialog' || kind === 'refused')
      expect(stopped).toHaveLength(kind === 'refused' ? 0 : 1)
    })
})

it('M04 opens a damaged file only once, and after the files of every program', async () => {
  await inFolder(async (store) => {
    const all = [specimen('broken', 'damaged file'), specimen('second')],
      office = new PretendOffice(({ source }) =>
        sha(readFileSync(source)) === sha(totals(120)) ? { window: '', hangs: true } : {},
      )
    await captureAll(office.desk, store, all, limits, quiet)
    expect(office.started).toEqual([sha(totals(121)), sha(totals(120))])
    const later = new PretendOffice()
    expect((await captureAll(later.desk, store, all, limits, quiet)).stopped).toEqual([])
    expect(later.started).toEqual([])
  })
})

it('M04 never gives Office a file with a structure fault, names the part and goes on', async () => {
  await inFolder(async (store) => {
    const files = new Map(unpackFiles(totals(120))),
      sheet = 'xl/worksheets/sheet1.xml',
      text = new TextDecoder().decode(files.get(sheet))
    const empty = '<scenarios><scenario name="Rates" count="2"/></scenarios><pageMargins '
    expect(text).toContain('<pageMargins ')
    files.set(sheet, new TextEncoder().encode(text.replace('<pageMargins ', empty)))
    const faulty = {
        ...specimen('faulty'),
        make: () => packFiles([...files].map(([path, bytes]) => ({ path, bytes, squeeze: true }))),
      },
      office = new PretendOffice()
    const { captures, stopped } = await captureAll(office.desk, store, [faulty, specimen('second')], limits, quiet)
    expect(stopped).toEqual([
      { program: 'Excel', why: 'Excel/faulty was not opened: 1 x "missing element" in ' + sheet },
    ])
    expect([...captures.keys()]).toEqual(['Excel/second'])
    expect(office.started).toEqual([sha(totals(121))])
  })
})

it('M04 does not open a file again by itself after Office has asked about it', async () => {
  await inFolder(async (store) => {
    const asking = new PretendOffice(() => ({ window: '', hangs: true }))
    expect((await captureAll(asking.desk, store, [specimen('first')], limits, quiet)).stopped).toHaveLength(1)
    const later = new PretendOffice(),
      { captures } = await captureAll(later.desk, store, [specimen('first'), specimen('second')], limits, quiet)
    expect(captures.get('Excel/first')?.outcome.kind).toBe('dialog')
    expect(later.started).toEqual([sha(totals(121))])
  })
})

it('M04 refuses a second run in the same folder and works again when the first has ended', async () => {
  await inFolder(async (store) => {
    const office = new PretendOffice(),
      run = () => captureAll(office.desk, store, [specimen('first'), specimen('second')], limits, quiet)
    const [first, second] = await Promise.allSettled([run(), run()])
    expect(first.status).toBe('fulfilled')
    expect(second).toMatchObject({
      status: 'rejected',
      reason: { message: 'Another run is using the Excel files of this folder' },
    })
    expect(office.started).toEqual([sha(totals(120)), sha(totals(121))])
    expect((await run()).stopped).toEqual([])
  })
})

it('M04 leaves every document that it did not open alone', async () => {
  await inFolder(async (store) => {
    const office = new PretendOffice()
    await captureAll(office.desk, store, [specimen('one'), specimen('two')], limits, quiet)
    expect(new Set(office.closed)).toEqual(new Set(['folder-check-1.xlsx']))
    expect(office.desk.openNames('Excel')).toEqual(['Private plans.xlsx'])
  })
})

it('M04 does not take the copy of an earlier file for a new one', async () => {
  await inFolder(async (store) => {
    const first = await captureAll(new PretendOffice().desk, store, [specimen('first')], limits, quiet)
    expect(first.captures.get('Excel/first')?.outcome.kind).toBe('saved')
    const lazy = new PretendOffice(() => ({ savesNothing: true })),
      { captures } = await captureAll(lazy.desk, store, [specimen('second')], limits, quiet)
    expect(captures.get('Excel/second')?.outcome.kind).toBe('refused')
  })
})

it('M04 is ready only when a second file needs no person any more', async () => {
  await inFolder(async (store) => {
    const asked = { ...limits, person: 10_000 },
      ask = (office: PretendOffice) => askForAccess(office.desk, store, specimen('first'), asked, quiet)
    expect(await ask(new PretendOffice())).toBe('ready')
    let times = 0
    expect(await ask(new PretendOffice(() => (++times === 2 ? { window: 'Open', hangs: true } : {})))).toEqual({
      kind: 'access',
      title: 'Open',
    })
    expect(await ask(new PretendOffice(() => ({ window: 'Open', hangs: true })))).toBe('nobody answered')
  })
})

it('M04 refuses a saved copy that was changed after Office wrote it', async () => {
  await inFolder(async (store) => {
    const one = specimen('kept'),
      { captures } = await captureAll(new PretendOffice().desk, store, [one], limits, quiet),
      capture = captures.get('Excel/kept')
    if (capture === undefined) throw new Error('Nothing was kept')
    expect(sha(store.saved(one, capture))).toBe(capture.saved)
    expect(() => store.saved(one, { ...capture, saved: fingerprint('other') })).toThrow(Altered)
  })
})

it('M04 counts a trap as caught only when every wrong expectation differs in the saved file', async () => {
  await inFolder(async (store) => {
    const one: Specimen = {
      ...specimen('wrong'),
      claims: [{ line: 'M04', did: 'wrong on purpose', file: { 'Sheet1!B3 value': 1 } }],
      trap: 'wrong expectation',
    }
    const kept = (await captureAll(new PretendOffice().desk, store, [one], limits, quiet)).captures.get('Excel/wrong')
    if (kept?.outcome.kind !== 'saved') throw new Error('The pretend Office saved nothing')
    const seen = { saved: store.saved(one, kept), live: kept.outcome.live, pages: [] },
      right: Specimen = { ...one, claims: specimen('right').claims }
    expect(caught('wrong expectation', 'saved', byOffice(one, seen))).toBe(true)
    expect(caught('wrong expectation', 'saved', byOffice(right, seen))).toBe(false)
    expect(caught('wrong expectation', 'refused', [])).toBe(false)
  })
})

it('M04 asks Excel for the cells and Word for the fields that a claim names', () => {
  const live = { 'Sheet1!B3 shown': 1, pages: 1, 'field 2 result': 'x', 'field 2 recalculated': 'x' }
  expect(shownIn({ ...specimen('asked'), claims: [{ line: 'S01', did: 'asked', live }] })).toEqual([
    'Sheet1!B3',
    'field 2',
  ])
})
it('M04 names every script variable in two parts, so that no Office dictionary can take it over', () => {
  const scripts = [...Object.values(captureFile), ...Object.values(openNames), ...Object.values(closeNamed)]
  for (const script of scripts) {
    const names = [...script.matchAll(/^\s*(?:set|repeat with) (\{[^}]+\}|\w+)(?= to | from | in )/gm)].flatMap(
      (found) => (found[1] ?? '').replace(/[{}]/g, '').split(/,\s*/),
    )
    expect(names.filter((name) => !/^[a-z]+[A-Z]\w*$/.test(name))).toEqual([])
  }
})
