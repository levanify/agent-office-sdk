import { bytesOfText } from '@office/ooxml'
import { expect, it } from 'vitest'
import { fileWorkers } from './start-server.ts'

it('V11 keeps scalar imports out of contact-only workers despite request flags [cap:RT-02] [cap:RT-03] [cap:RT-04]', async () => {
  const errors: unknown[] = []
  const fonts = new URL('../../../draw/fonts/', import.meta.url)
  const type = 'records',
    title = 'Ledger'
  const table = { id: 't_1', label: 'Due', fields: [{ id: 'f_1', label: 'Date', required: true, kind: 'date' }] }
  const snapshot = bytesOfText(JSON.stringify({ version: 1, title, tables: [{ definition: table, rows: [] }] }))
  const input = {
    type,
    now: '2026-01-01T00:00:00Z',
    from: { kind: 'office', name: 'Ledger.records', bytes: snapshot },
    scalarFields: true,
  } as const
  for (const enabled of [false, true]) {
    const pool = fileWorkers(fonts, (error) => errors.push(error), {
      workers: 1,
      contactTables: true,
      scalarFields: enabled,
    })
    try {
      const result = await pool.run('begin', input, ['one'])
      if (enabled) expect(result).toMatchObject({ snapshot })
      else expect(result).toHaveProperty('refused', 'invalid')
      expect(errors).toEqual([])
    } finally {
      await pool.close()
    }
  }
})
