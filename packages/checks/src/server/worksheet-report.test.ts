import {
  actionClient,
  isRefusal,
  type OfficeActionClient,
  type PreparedAction,
  type Refusal,
  type actions,
} from '@office/core'
import type { z } from 'zod'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { agentOf, good, idIn } from './test-office.ts'

it('T12 previews a named worksheet report privately and applies repeated submissions just once [cap:SH-83]', async () => {
  const files = await openFiles()
  try {
    const { mia, boss, acme } = files
    const who = await agentOf(mia),
      client = actionClient((name, body) => who.send(name, body))
    const id = await sheetWith(boss, 'Report', [[10, 4, '=A1-B1']], acme.shared)
    const read = async (draft?: string) =>
      good(
        await client.act('fetch', {
          id,
          what: 'content',
          place: 'Sheet1!A1:C1',
          ...(draft === undefined ? {} : { draft }),
        }),
      )
    const origin = await read()
    const recipe = [
      { input: 'revenue', at: 'Sheet1!A1' },
      { input: 'cost', at: 'Sheet1!B1' },
    ]
    const report = { id, revision: origin.revision, recipe, inputs: { revenue: 17, cost: 5 } }
    const sdk: {
      readonly formulas: typeof workbooks.formulas
      readonly prepareReport?: (
        caller: OfficeActionClient,
        input: typeof report & { readonly mode: 'preview' | 'apply'; readonly changeId: string },
      ) => Promise<PreparedAction<z.output<typeof actions.edit.reply> | Refusal> | Refusal>
    } = workbooks
    const prepare = sdk.prepareReport
    expect(prepare).toBeDefined()
    if (prepare === undefined) throw new Error('The workbook SDK cannot prepare an authorized report')

    const preview = good(await prepare(client, { ...report, mode: 'preview', changeId: who.changeId() }))
    const draft = idIn(good(await preview.send()), 'draft')
    expect((await read(draft)).cells?.[0]?.map((cell) => cell.value)).toEqual([17, 5, 12])
    expect((await read()).cells).toEqual(origin.cells)
    expect((await read()).revision).toBe(origin.revision)
    const apply = good(await prepare(client, { ...report, mode: 'apply', changeId: who.changeId() }))
    const saved = good(await apply.send())
    const repeat = good(await apply.send())
    expect(repeat.change).toBe(idIn(saved, 'change'))
    expect(repeat.revision).toBe(origin.revision + 1)
    expect((await read()).cells?.[0]?.map((cell) => cell.value)).toEqual([17, 5, 12])
    const undo = await client.act('undo', { of: [idIn(saved, 'change')], changeId: who.changeId() })
    expect(isRefusal(undo)).toBe(false)
    expect((await read()).cells).toEqual(origin.cells)
  } finally {
    await files.close()
  }
}, 120000)
