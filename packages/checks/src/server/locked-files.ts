import { readdir, readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { inspect } from 'node:util'
import { fileWorkers, joinedTypes } from '@office/server'
import { Schema } from 'effect'
import { OfficePackage } from '@office/ooxml'
import { compoundParts, flatCompound } from '../engines/compound-bytes.ts'
import { lockedParts, unlockedFile } from '../engines/office-lock.ts'
import { Browser } from './browser.ts'
import { company, makePlace, openOffice, type Caller } from './test-office.ts'

export const password = 'Zürich 東京 7!'
export const locked = (file: Uint8Array): Uint8Array => flatCompound(lockedParts(file, password))
export function textInLocked(bytes: ArrayBuffer | Uint8Array): string {
  const parts = new Map(compoundParts(new Uint8Array(bytes)).map((part) => [part.path, part.bytes])),
    pack = OfficePackage.open(unlockedFile(parts, password))
  return pack.paths
    .filter((path) => path.endsWith('.xml'))
    .map((path) => pack.text(path) ?? '')
    .join('\n')
}
const fontFolder = new URL('../../../draw/fonts/', import.meta.url)
const Refused = Schema.Struct({ error: Schema.Struct({ refused: Schema.String, message: Schema.String }) })
export const refusedIn = (json: unknown) => Schema.decodeUnknownSync(Refused)(json).error

export async function lockedOffice() {
  const noted: unknown[] = [],
    report = (error: unknown): void => {
      noted.push(error)
    },
    place = await makePlace(),
    types = await joinedTypes(fontFolder),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const origin = `http://127.0.0.1:${port}`,
    workshop = fileWorkers(fontFolder, report, { seconds: 300, secondsToStart: 300 }),
    office = openOffice(place, { types, origin, workshop, report })
  await office.listen({ port })
  const acme = await company(office, 'acme')
  const tables = async (): Promise<string> => {
    const names = await place.database.ask(
        "select table_schema || '.' || quote_ident(table_name) as name from information_schema.tables where table_type = 'BASE TABLE' and table_schema not in ('pg_catalog', 'information_schema')",
        [],
      ),
      rows: string[] = []
    for (const { name } of Schema.decodeUnknownSync(Schema.Array(Schema.Struct({ name: Schema.String })))(names))
      rows.push(JSON.stringify(await place.database.ask(`select row_to_json(t)::text as row from ${name} t`, [])))
    return rows.join('\n')
  }
  const stored = async (): Promise<readonly Buffer[]> => {
    const entries = await readdir(place.folder, { recursive: true, withFileTypes: true })
    return Promise.all(entries.filter((one) => one.isFile()).map((one) => readFile(join(one.parentPath, one.name))))
  }
  return {
    office,
    origin,
    acme,
    boss: acme.boss,
    noted,
    tables,
    stored,
    told: () => noted.map((error) => inspect(error, { depth: 8, maxStringLength: 100_000 })).join('\n'),
    web: (who: Pick<Caller, 'shows'>) => {
      const browser = new Browser(origin)
      return {
        get: (path: string) => browser.get(path, who.shows),
        post: (path: string, body: unknown) => browser.post(path, body, who.shows),
      }
    },
    close: async () => {
      await office.close()
      await place.drop()
    },
  }
}
export type LockedOffice = Awaited<ReturnType<typeof lockedOffice>>
export async function opens(origin: string, who: Pick<Caller, 'shows'>, upload: string, body: unknown) {
  return new Browser(origin).post(`/v1/uploads/${upload}/password`, body, who.shows)
}
export async function takesLocked(address: string, body: unknown) {
  const { origin, pathname, search } = new URL(address)
  return fetch(`${origin}${pathname}/password${search}`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify(body),
  })
}
