import { expect, it } from 'vitest'
import { inOffice, sent } from './changed-in-office.ts'
import { good, idIn } from './test-office.ts'
import { agentsOffice } from './working-agent.ts'

it('F11 T14 withholds stale results in a tab-separated file until the owner approves that revision [cap:SH-76]', async () => {
  const office = await agentsOffice()
  try {
    const boss = office.acme.boss
    const agent = await office.agentFor(boss)
    const made = await agent.makes('spreadsheet', 'Values', [
      { edit: 'setCells', at: 'Sheet1!A1', values: [[10, '=A1*2']] },
    ])
    const bytes = inOffice(await agent.bytesOf(await agent.does('download', { id: made, format: 'office' })), (text) =>
      text.replace('<f>A1*2</f>', '<f>FDS("price",A1)</f>'),
    )
    const id = await agent.makes('spreadsheet', 'Sales', [], {
      from: await sent(boss, 'Sales.xlsx', bytes),
      asNew: true,
      in: office.acme.shared,
    })
    await agent.reads(id)
    await agent.edits(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[11]] }])
    const request = { id, format: 'tsv' } as const
    const pending = await agent.does('download', request)
    expect(pending).toMatchObject({ status: 'waiting_for_approval' })
    expect(pending).not.toHaveProperty('url')
    expect(pending).not.toHaveProperty('listUrl')
    good(await boss.approve(pending))
    const ready = await agent.does('download', request)
    expect(ready).toMatchObject({ status: 'ready' })
    expect(await (await fetch(idIn(ready, 'listUrl'))).text()).toContain('Sheet1!B1')
    expect(new TextDecoder().decode(await agent.bytesOf(ready))).toContain('(out of date)')
    await agent.edits(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[12]] }])
    expect(await agent.does('download', request)).toMatchObject({ status: 'waiting_for_approval' })
  } finally {
    await office.close()
  }
}, 170000)
