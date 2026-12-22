import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function host() {
  let next = 0
  return {
    context: () => ({
      now: '2026-12-20T09:00:00.000Z',
      author: 'local',
      ids: { next: () => 'local' + ++next },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Book = ReturnType<typeof workbooks.create>
const read = (book: Book, place: string) => done(done(book.range(place)).read()).cells
const values = (book: Book, place: string) => read(book, place).map((row) => row.map((c) => c.error ?? c.value ?? null))
const globalValues = [
    [15, 40, 15],
    [25, null, 40],
  ],
  localValues = [
    [17, 44, 17],
    [27, null, 44],
  ]
const first = 'Sheet1!D3:F4',
  second = 'East!D3:F4'

function check(book: Book) {
  done(book.recalculate(true))
  expect(values(book, first)).toEqual(globalValues)
  expect(values(book, second)).toEqual(localValues)
  done(book.edit([{ edit: 'moveCells', from: 'Sheet1!B2', to: 'East!H1' }]))
  expect(values(book, first)).toEqual(globalValues)
  expect(values(book, 'Sheet1!B2')).toEqual([[null]])
  expect(values(book, 'East!H1')).toEqual([[5]])
  const revision = book.revision
  const write = (amount: number) => book.editAt(revision, [{ edit: 'setCells', at: 'East!H1', values: [[amount]] }])
  done(write(1))
  expect(write(3)).toHaveProperty('refused', 'changed_since')
  const moved = [
    [11, 32, 11],
    [21, null, 32],
  ]
  expect(values(book, first)).toEqual(moved)
  expect(values(book, second)).toEqual(localValues)
  done(book.edit([{ edit: 'deleteName', name: 'quotebasis', sheet: 'East' }]))
  expect(values(book, second)).toEqual(moved)
  done(book.undo())
  expect(values(book, second)).toEqual(localValues)
  done(book.redo())
  expect(values(book, second)).toEqual(moved)
}

it('N05 S10 follows a captured name through a cross-sheet cut without changing the local shadow [cap:SH-36] [cap:SH-37]', () => {
  const book = workbooks.create('Costs', host())
  try {
    for (const name of ['LET', 'LAMBDA', 'MAP', 'REDUCE', 'SCAN'])
      expect(workbooks.formulas().map((f) => f.name)).toContain(name)
    done(
      book.edit([
        { edit: 'addSheet', name: 'East' },
        { edit: 'setCells', at: 'Sheet1!B2', values: [[5]] },
        { edit: 'setCells', at: 'East!C2', values: [[7]] },
        { edit: 'setName', name: 'QuoteBasis', means: 'East!$C$2', sheet: 'East' },
        { edit: 'setName', name: 'QuoteBasis', means: 'Sheet1!$B$2' },
        { edit: 'setName', name: 'AddFee', means: '=LAMBDA(n,fee,n+fee)' },
      ]),
    )
    const calculations = [
      [
        '=LET(fee,QuoteBasis,MAP(A3:A4,LAMBDA(n,AddFee(n,fee))))',
        '=REDUCE(0,D3#,LAMBDA(a,b,a+b))',
        '=SCAN(0,D3#,LAMBDA(a,b,a+b))',
      ],
    ]
    for (const sheet of ['Sheet1', 'East']) {
      done(
        book.edit([
          { edit: 'setCells', at: sheet + '!A3', values: [[10], [20]] },
          { edit: 'setCells', at: sheet + '!D3', values: calculations },
        ]),
      )
    }
    const snapshot = done(book.save())
    const bytes = done(book.exportOffice()).bytes
    check(book)
    const saved = workbooks.open(snapshot, host())
    try {
      check(saved)
    } finally {
      saved.dispose()
    }
    const imported = done(workbooks.importOffice(bytes, 'Costs.xlsx', host()))
    try {
      check(imported)
    } finally {
      imported.dispose()
    }
  } finally {
    book.dispose()
  }
})

it('N05 S10 distinguishes a value cycle from a missing name and restores an existing dependent when fixed [cap:SH-37]', () => {
  const book = workbooks.create('Loops', host())
  try {
    done(book.edit([{ edit: 'setName', name: 'LastValue', means: '=0' }]))
    done(book.edit([{ edit: 'setName', name: 'NextValue', means: '=LastValue' }]))
    done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['=NextValue+1']] }]))
    expect(values(book, 'Sheet1!A1')).toEqual([[1]])
    done(book.edit([{ edit: 'setName', name: 'LastValue', means: '=NextValue' }]))
    const a1 = () => read(book, 'Sheet1!A1')[0]?.[0]
    expect(a1()).not.toHaveProperty('value')
    const revision = book.revision
    const refused = book.edit([{ edit: 'setCells', at: 'Sheet1!A2', values: [['=NextValue+2']] }])
    expect(refused).toHaveProperty('refused', 'unsupported')
    expect(isRefusal(refused) ? refused.message : '').toMatch(/circular/i)
    expect(book.revision).toBe(revision)
    done(book.edit([{ edit: 'setName', name: 'LastValue', means: '=7' }]))
    expect(a1()).toMatchObject({ state: 'calculated', value: 8 })
    done(book.undo())
    expect(a1()).not.toHaveProperty('value')
    done(book.redo())
    expect(a1()).toMatchObject({ state: 'calculated', value: 8 })
  } finally {
    book.dispose()
  }
})

it('N05 S10 accepts a terminating recursive function at creation and after XLSX import without hiding unknown calls [cap:SH-36] [cap:SH-44] [cap:CMD-SPREADSHEET-SET-NAME]', () => {
  const book = workbooks.create('Steps', host())
  try {
    const make = { edit: 'setName' as const, name: 'Steps', means: '=LAMBDA(n,IF(n=0,0,n+Steps(n-1)))' }
    const first = book.edit([make])
    expect(first).not.toHaveProperty('refused')
    const calculate = (current: Book) => {
      const result = current.edit([{ edit: 'setCells', at: 'Sheet1!B2', values: [['=Steps(5)', '=Steps(0)']] }])
      expect(result).not.toHaveProperty('refused')
      expect(values(current, 'Sheet1!B2:C2')).toEqual([[15, 0]])
      const revision = current.revision
      expect(current.edit([{ ...make, means: '=LAMBDA(n,IF(n=0,OtherFunction(n),Steps(n-1)))' }])).toHaveProperty(
        'refused',
        'unsupported',
      )
      expect(current.edit([{ ...make, means: '=LAMBDA(n,UnknownCost+Steps(n-1))' }])).toHaveProperty(
        'refused',
        'unsupported',
      )
      expect(current.revision).toBe(revision)
      expect(values(current, 'Sheet1!B2:C2')).toEqual([[15, 0]])
    }
    calculate(book)
    const imported = done(workbooks.importOffice(done(book.exportOffice()).bytes, 'Steps.xlsx', host()))
    try {
      calculate(imported)
    } finally {
      imported.dispose()
    }
  } finally {
    book.dispose()
  }
})
