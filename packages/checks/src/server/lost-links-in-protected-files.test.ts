import { afterAll, beforeAll, expect, it } from 'vitest'
import { given, openFiles, sheetWith, textsOf, type Files } from './changed-in-office.ts'
import { good, idIn } from './test-office.ts'

let files: Files, source: string
beforeAll(async () => {
  files = await openFiles()
  source = await sheetWith(files.boss, 'Source', [['Net debt', 8431]], files.acme.shared)
}, 200_000)
afterAll(() => files.close())

it('L02 W09 opens a protected Word form for its owner, an editor and a download after the source of a linked number is gone', async () => {
  const { boss, mia, acme } = files
  const id = idIn(await boss.do('create', { type: 'document', title: 'Request', in: acme.shared }))
  await boss.edit(id, [
    { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Net debt DEBT' }, { paragraph: 'Review: ' }] },
    { edit: 'linkTo', at: 'paragraph 1', part: { find: 'DEBT' }, artifact: source, address: 'Sheet1!B1' },
    {
      edit: 'control',
      at: 'paragraph 2',
      options: [
        { value: 'new', label: 'New' },
        { value: 'ok', label: 'Approved' },
      ],
      selected: 'new',
    },
    { edit: 'form', lockMode: 'forms', fields: [{ at: 'paragraph 2', binding: 'review' }] },
  ])
  const removed = await boss.edit(source, [{ edit: 'deleteRows', rows: 'Sheet1!1:1' }])
  for (const who of [boss, mia]) expect((await textsOf(who, id)).join(' ')).toContain('Net debt [number missing]')
  expect((await given(boss, id)).length).toBeGreaterThan(0)
  await boss.do('undo', { of: [idIn(removed, 'change')] })
  expect((await textsOf(mia, id)).join(' ')).toContain('Net debt 8431')
}, 200_000)

it('L02 P05 opens a workbook with a protected range for its owner and an editor after the source of a linked cell is gone', async () => {
  const { boss, mia, office, acme } = files
  const id = await sheetWith(boss, 'Second', [['Debt', null, 'Kept']], acme.shared)
  const { person } = good(await office.settings.me(mia.key))
  await boss.edit(id, [
    { edit: 'linkTo', at: 'Sheet1!B1', artifact: source, address: 'Sheet1!B1' },
    { edit: 'rangePolicy', range: 'Sheet1!B1:C1', grants: [person.id] },
  ])
  const removed = await boss.edit(source, [{ edit: 'deleteRows', rows: 'Sheet1!1:1' }])
  const cells = async (who: typeof boss) => JSON.stringify((await who.read(id, { place: 'Sheet1!A1:C1' }))['cells'])
  for (const who of [boss, mia]) expect(await cells(who)).toContain('#REF!')
  await boss.do('undo', { of: [idIn(removed, 'change')] })
  expect(await cells(mia)).toContain('8431')
}, 200_000)
