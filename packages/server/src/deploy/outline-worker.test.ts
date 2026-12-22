import { contactTables } from './contact-tables.ts'
import { bytesOfText } from '@office/ooxml'
import { expect, it } from 'vitest'
import { fileWorkers, startServer } from './start-server.ts'

it('V11 keeps nested records out of flat workers despite submitted flags [cap:RT-14] [cap:RT-23] [cap:CMD-RECORDS-MOVE-RECORD] [cap:CMD-RECORDS-COLLAPSE-RECORD]', async () => {
  const errors: unknown[] = []
  const fonts = new URL('../../../draw/fonts/', import.meta.url)
  const type = 'records',
    title = 'Ledger'
  const table = { id: 't_1', label: 'Due', fields: [{ id: 'f_1', label: 'Date', required: true, kind: 'date' }] }
  const snapshot = bytesOfText(
    JSON.stringify({
      version: 1,
      title,
      tables: [
        {
          definition: table,
          rows: [
            {
              id: 'r_1',
              values: [{ field: 'f_1', display: '2025-01-02' }],
              placement: { parent: null, position: 0, collapsed: true },
            },
          ],
        },
      ],
    }),
  )
  const input = {
    type,
    now: '2026-01-01T00:00:00Z',
    from: { kind: 'office', name: 'Ledger.records', bytes: snapshot },
    scalarFields: true,
    recordOutlines: true,
  } as const
  for (const enabled of [false, true]) {
    const pool = fileWorkers(fonts, (error) => errors.push(error), {
      workers: 1,
      contactTables: true,
      scalarFields: true,
      recordOutlines: enabled,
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

it('V11 requires scalar support before accepting a record outline server [cap:RT-14] [cap:RT-23] [cap:CMD-RECORDS-MOVE-RECORD] [cap:CMD-RECORDS-COLLAPSE-RECORD]', async () => {
  expect(() => contactTables({ recordOutlines: true })).toThrow('scalarFields')
  for (const enabled of [true, false]) {
    const options = {
      contactTables: enabled,
      recordOutlines: true,
      files: '',
      port: 0,
      address: 'http://127.0.0.1',
      database: { owner: '', password: '' },
    }
    await expect(startServer(options)).rejects.toThrow('scalarFields')
  }
})
