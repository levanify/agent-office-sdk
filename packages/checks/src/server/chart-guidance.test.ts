import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { listIn } from './test-office.ts'
import { agentsOffice } from './working-agent.ts'

it('T20 T18 keeps the chart workflow compact with consent, Office caveats and reset guidance [cap:ROUTE-FETCH]', async () => {
  const office = await agentsOffice()
  try {
    const agent = await office.agentFor(office.acme.boss)
    const names = ['setChartStyle', 'setAxis', 'setSeries', 'addChart', 'updateLinks']
    for (const type of ['deck', 'document', 'spreadsheet'] as const) {
      const id = await agent.makes(type, 'Charts', [])
      const reply = await agent.does('fetch', { id, what: 'edits', place: names.join(' ') })
      const edits = listIn(reply, 'edits', Schema.Struct({ name: Schema.String, takes: Schema.String }))
      expect(edits.map((e) => e.name).sort()).toEqual(names.toSorted())
      const shared = Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.String))(reply['shared'])
      const grammar = [...edits.map((e) => e.takes), ...Object.values(shared)].join(' ')
      expect(grammar).toMatch(/oldIsFine/)
      expect(grammar).toMatch(/approval|person agreed/i)
      expect(grammar).toContain('unitShown=false')
      expect(grammar).toMatch(/Office (may show|may display) zero/)
      expect(grammar).toMatch(/null (releases|unlocks)/)
      expect(grammar).toMatch(/Office shows a?\s*1%/)
      expect(grammar).toMatch(/source units/)
      expect(grammar).toContain('sourceRevision')
      expect(JSON.stringify({ edits: reply['edits'], shared }).length).toBeLessThan(7600)
    }
  } finally {
    await office.close()
  }
}, 100000)
