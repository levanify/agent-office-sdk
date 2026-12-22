import { join } from 'node:path'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { startServer } from '@office/server'
import { makePlace, openOffice } from './test-office.ts'

it('V02 rejects non-boolean Board and Records provider switches before startup [cap:RT-01] [cap:BO-01]', async () => {
  const place = await makePlace()
  try {
    const temporary = openOffice(place)
    const { port } = await temporary.listen({ port: 0 })
    await temporary.close()
    const options = {
      address: 'http://127.0.0.1:' + port,
      port,
      host: '127.0.0.1',
      database: { owner: place.database.owner, password: place.database.password },
      files: join(place.folder, 'files'),
      record: join(place.folder, 'record'),
    }
    for (const option of ['boardFrames', 'contactTables']) {
      for (const value of ['false', 'true', 1, null]) {
        const input = z.record(z.string(), z.unknown()).parse({ [option]: value })
        const outcome = await startServer({ ...options, ...input }).then(
          async (started) => {
            await started.office.close()
            return 'started'
          },
          (error: unknown) => {
            if (error instanceof TypeError) return error.message
            throw error
          },
        )
        expect(outcome).toBe(option + ' must be a boolean')
      }
    }
  } finally {
    await place.drop()
  }
}, 60000)
