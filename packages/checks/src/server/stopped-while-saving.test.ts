import { MissingInterruption, startupPositions, throughInterruptions } from './interruptions.ts'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { isRefusal, refuse } from '@office/core'
import type { Office } from '@office/server'
import { stopsAfter } from './breaking-wire.ts'
import { company, idIn, makePlace, numberIn, openOffice, type Company, type Place } from './test-office.ts'

const quiet = { report: () => undefined }
describe('a server that stops while it saves one edit', () => {
  let place: Place, office: Office, acme: Company
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place, quiet)
    acme = await company(office, 'acme')
  }, 600_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const letGo = (id: string) => place.database.ask('update artifact set server_until = null where id = $1', [id])
  const revisions = async (id: string): Promise<readonly number[]> =>
    (
      await place.database.ask(
        "select revision::int as r from change where artifact_id = $1 and branch = 'main' order by revision",
        [id],
      )
    ).map((r) => Number(r['r']))

  it.concurrent.each(['is cut', 'goes, and nothing comes back'] as const)(
    'E06 E13 loses nothing confirmed and saves nothing twice, whichever message to the database was the last one and %s',
    async (last) => {
      const stood = new Set<string>()
      const steps = await throughInterruptions(async (steps) => {
        const id = await acme.boss.note(`Stopped ${steps}`, ['before'], acme.shared),
          look = await acme.boss.read(id),
          input = {
            id,
            changeId: acme.boss.changeId(),
            request: idIn(look, 'request'),
            seen: [idIn(look, 'seen')],
            baseRevision: numberIn(look),
            edits: [{ edit: 'insertLine', after: 'start', line: { text: 'saved' } }],
          }
        return async () => {
          const wire = await stopsAfter(place.database.owner, steps, last)
          const stops = openOffice(
            { ...place, database: { ...place.database, owner: wire.owner } },
            { ...quiet, server: `stops ${last} ${steps}` },
          )
          await letGo(id)
          const first = await acme.boss
            .on(stops)
            .send('edit', input)
            .catch((error: unknown) => refuse('again', String(error)))
          const whole = wire.breaks() === 0
          wire.mend()
          await stops.close()
          await wire.close()
          await letGo(id)
          const next = openOffice(place, { ...quiet, server: `next ${last} ${steps}` }),
            boss = acme.boss.on(next),
            left = await boss.lines(id),
            says = `${last} after ${steps} messages`
          try {
            stood.add(left.join(' '))
            if (!isRefusal(first)) expect(left, says).toEqual(['saved', 'before'])
            const again = await boss.send('edit', input)
            expect(again, says).toMatchObject({
              status: 'done',
              revision: 2,
              ...(isRefusal(first) ? {} : { change: first['change'] }),
            })
            expect([await boss.lines(id), await revisions(id)], says).toEqual([
              ['saved', 'before'],
              [1, 2],
            ])
          } finally {
            await next.close()
          }
          return whole
        }
      })
      expect([...stood].sort()).toEqual(['before', 'saved before'])
      process.stdout.write('E06 ' + last + ' checked ' + String(steps) + ' consecutive wire positions\n')
      expect(steps).toBeGreaterThan(8)
    },
    600_000,
  )
})

it('E06 rejects a missing cut and never starts a transaction before all startup interruptions have drained [cap:WORK-H4]', async () => {
  const visited: number[] = []
  await expect(
    throughInterruptions(async (step) => async () => {
      visited.push(step)
      return step === 4
    }),
  ).rejects.toMatchObject({ constructor: MissingInterruption, step: 4 })
  expect(visited).toEqual(Array.from({ length: startupPositions }, (_, i) => i))
})
