import type { WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, joins, numberIn } from './test-office.ts'

it('P10 S15 checks batch roles before grid conflicts over direct calls, HTTP and MCP [cap:ACTION-EDIT] [cap:SH-62] [cap:CMD-SPREADSHEET-SET-SENSITIVITY-TABLE]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, office, acme, origin } = files
    const id = await sheetWith(
      boss,
      'Prices',
      [
        [12, null, '=A3', 1, 2],
        [3, null, 100],
        ['=A1*A2+1', null, 200],
      ],
      acme.shared,
    )
    const grid = {
      edit: 'setSensitivityTable',
      range: 'Sheet1!C1:E3',
      rowInput: 'Sheet1!A2',
      columnInput: 'Sheet1!A1',
    } satisfies WorkbookEdit
    const comment = { edit: 'addComment', at: 'Sheet1!A1', text: 'Is this right?' } satisfies WorkbookEdit
    await mia.edit(id, [grid])
    const reviewer = await agentOf(await joins(office, acme, 'reviewer', 'commenter')),
      writer = await agentOf(mia)
    for (const [commenter, editor] of [
      [reviewer, writer],
      [overHttp(reviewer, origin).caller, overHttp(writer, origin).caller],
      [overMcp(reviewer, origin), overMcp(writer, origin)],
    ] as const) {
      expect(await editor.tryEdit(id, [grid])).toHaveProperty('refused', 'would_cover')
      expect(await commenter.tryEdit(id, [grid])).toHaveProperty('refused', 'not_allowed')
      expect(await commenter.tryEdit(id, [comment, grid])).toHaveProperty('refused', 'not_allowed')
      expect(numberIn(await boss.read(id, { what: 'outline' }))).toBe(2)
    }
    await reviewer.edit(id, [comment])
    expect(numberIn(await boss.read(id, { what: 'outline' }))).toBe(3)
  } finally {
    await files.close()
  }
}, 120000)
