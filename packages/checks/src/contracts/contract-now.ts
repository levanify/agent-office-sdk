import { fileURLToPath } from 'node:url'
import { contractVersion, FromBrowser, FromServer } from '@office/core'
import { deck } from '@office/deck'
import { doc } from '@office/doc'
import {
  addressesIn,
  Contract,
  createServer,
  describeAll,
  joinedTypes,
  namesIn,
  oldVersions,
  registryOf,
} from '@office/server'
import { sheet } from '@office/sheet'
import { z } from 'zod'
import { componentsNow } from './components.ts'
import { Saved, type SavedContract } from './saved-contract.ts'
import { somePeople } from '../server/test-office.ts'

const fonts = new URL('../../../draw/fonts/', import.meta.url)
const shape = (schema: z.ZodType): unknown => z.toJSONSchema(schema, { io: 'input', unrepresentable: 'any' })
interface Kept {
  readonly name: string
  readonly version: number
  readonly stored: z.ZodType
  readonly older: readonly Omit<Kept, 'name' | 'older'>[]
}
const recorded = (...steps: readonly Kept[]): unknown =>
  Object.fromEntries(
    steps.map((s) => [
      s.name,
      {
        version: s.version,
        stored: shape(s.stored),
        ...(s.older.length > 0
          ? { older: Object.fromEntries(s.older.map((o) => [String(o.version), shape(o.stored)])) }
          : {}),
      },
    ]),
  )

async function addresses(): Promise<readonly string[]> {
  const office = createServer({
    database: { owner: 'postgres://nobody@127.0.0.1:1/nothing', password: 'none' },
    files: fileURLToPath(fonts),
    origin: 'http://127.0.0.1',
    people: somePeople(),
    types: [],
    report: () => undefined,
  })
  const all = addressesIn(office.http)
  await office.close()
  return all
}
export async function contractNow(): Promise<SavedContract> {
  const described = z
    .looseObject({})
    .parse(
      describeAll(new Contract(), 'now', registryOf(await joinedTypes(fonts)), [
        ...oldVersions.map((o) => o.version),
        contractVersion,
      ]),
    )
  return Saved.parse(
    JSON.parse(
      JSON.stringify({
        ...described,
        browser: { sends: shape(FromBrowser), hears: shape(FromServer) },
        addresses: await addresses(),
        components: componentsNow(),
        recorded: {
          spreadsheet: recorded(...sheet.edits, ...sheet.inverses),
          deck: recorded(...deck.edits, ...deck.inverses),
          document: recorded(...doc.edits, ...doc.inverses),
        },
      }),
    ),
  )
}
export const namesNow = (now: SavedContract): readonly string[] =>
  namesIn(now, {
    addresses: now.addresses,
    records: new Map(
      Object.entries(now.recorded).map(([type, steps]) => [
        type,
        Object.entries(steps).flatMap(([name, { version, older = {} }]) =>
          [...Object.keys(older), String(version)].map((v) => `${name} ${v}`),
        ),
      ]),
    ),
  })
