import { joinedTypes, picturePainter, type Office, type ServerOptions } from '@office/server'
import { makePlace, openOffice, somePeople, type Place } from '../server/test-office.ts'

export const fontFolder = new URL('../../../draw/fonts/', import.meta.url)
export interface RealOffice {
  readonly place: Place
  readonly office: Office
  readonly origin: string
  readonly noted: readonly unknown[]
  readonly clock: { readonly ahead: number; readonly passes: (milliseconds: number) => void }
  readonly close: () => Promise<void>
}
export async function realOffice(wishes: Partial<ServerOptions> = {}): Promise<RealOffice> {
  const found = await makePlace(),
    first = openOffice(found),
    { port } = await first.listen({ port: 0 }),
    noted: unknown[] = [],
    time = { ahead: 0 },
    clock = {
      get ahead() {
        return time.ahead
      },
      passes: (milliseconds: number) => {
        time.ahead += milliseconds
      },
    }
  await first.close()
  const origin = `http://127.0.0.1:${port}`,
    place = { ...found, people: somePeople(origin) }
  const office = openOffice(place, {
    types: await joinedTypes(fontFolder),
    painter: await picturePainter(fontFolder),
    origin,
    report: (error) => {
      noted.push(error)
    },
    now: () => new Date(Date.now() + time.ahead),
    ...wishes,
  })
  await office.listen({ port })
  return {
    place,
    office,
    origin,
    noted,
    clock,
    close: async () => {
      await office.close()
      await place.drop()
    },
  }
}
