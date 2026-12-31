import { mkdir, open, readFile, rename, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { giving, isRefusal } from '@office/core'
import { Schema } from 'effect'
import { keyInCode } from '../access/move-code.ts'
import { freshKey, printOf } from '../store/db/fresh.ts'
import {
  beginCopying,
  CannotMove,
  closeForGood,
  keepSecrets,
  openAgain,
  readingOut,
  type MovingRow,
  type Source,
} from '../store/db/moving-out.ts'
import { outsideListIn, type OutsidePlace } from '../store/db/outside-list.ts'
import { travels, type Travels } from '../store/db/travelling.data.ts'
import {
  archiveFile,
  keysFile,
  Paths,
  withPaths,
  type Begin,
  type End,
  type KeysInside,
  type KeysOutside,
  type Rows,
  type StoredFile,
} from './move-files.ts'
import { ArchiveWriter, freshLock, piecesIn, sealedFor, type Kind } from './sealed-archive.ts'

export interface MoveOutOptions {
  readonly owner: string
  readonly files: string
  readonly organisation: string
  readonly to: string
}
export interface MovedOut {
  readonly archive: string
  readonly name: string
  readonly rows: number
  readonly files: number
  readonly restricted: number
  readonly leftOut: number
}
const partSize = 4 * 1024 * 1024,
  rowsAtOnce = 200,
  charactersAtOnce = 4 * 1024 * 1024
const idsIn = (row: string): readonly string[] => row.match(/a_[0-9A-Za-z]{22}/g) ?? []
const Items = giving({
  before: Schema.Array(giving({ id: Schema.String })),
  after: Schema.Array(giving({ id: Schema.String })),
})
const text = (value: unknown): Uint8Array => Buffer.from(JSON.stringify(value))

function withoutItems(row: string, leftOut: ReadonlySet<string>): string {
  if (!idsIn(row).some((id) => leftOut.has(id))) return row
  const its = Schema.decodeUnknownSync(Items)(JSON.parse(row)),
    stays = ({ id }: { readonly id: string }): boolean => !leftOut.has(id)
  return JSON.stringify({ ...its, before: its.before.filter(stays), after: its.after.filter(stays) })
}
class Packing {
  readonly #source: Source
  readonly #files: string
  readonly #writer: ArchiveWriter
  readonly #lockOf: ReadonlyMap<string, number>
  readonly #leftOut: ReadonlySet<string>
  readonly #written = new Set<string>()
  readonly #rows = new Map<string, number>()
  constructor(source: Source, files: string, writer: ArchiveWriter) {
    this.#source = source
    this.#files = files
    this.#writer = writer
    this.#lockOf = new Map(source.restricted.map((id, i) => [id, i + 1]))
    this.#leftOut = new Set(source.leftOut)
  }
  async pack(): Promise<End> {
    const { organisation, migrations } = this.#source
    await this.#put('begin', 0, text({ organisation, migrations } satisfies Begin))
    for (const table of ['person', ...travels] as const) await this.#table(table)
    const end = { rows: Object.fromEntries(this.#rows), files: this.#written.size } satisfies End
    await this.#put('end', 0, text(end))
    return end
  }
  #put(kind: Kind, lock: number, bytes: Uint8Array): Promise<void> {
    return this.#writer.write({ kind, lock, bytes })
  }
  #locksOf(table: Travels | 'person', { row, artifact }: MovingRow): number {
    const own =
      artifact ??
      (table === 'source_file'
        ? this.#source.onlyFor.get(Schema.decodeUnknownSync(Schema.Struct({ id: Schema.String }))(JSON.parse(row)).id)
        : undefined)
    const first = [own, ...idsIn(row)].find((id) => id !== undefined && this.#lockOf.has(id))
    return first === undefined ? 0 : (this.#lockOf.get(first) ?? 0)
  }
  #staysBehind(table: Travels | 'person', { row, artifact }: MovingRow): boolean {
    if (artifact !== null) return this.#leftOut.has(artifact)
    if (table === 'access_change') return idsIn(row).some((id) => this.#leftOut.has(id))
    return (
      table === 'source_file' &&
      this.#leftOut.has(
        this.#source.onlyFor.get(Schema.decodeUnknownSync(Schema.Struct({ id: Schema.String }))(JSON.parse(row)).id) ??
          '',
      )
    )
  }
  async #table(table: Travels | 'person'): Promise<void> {
    const waiting = new Map<number, { readonly rows: readonly string[]; readonly size: number }>()
    const flush = async (lock: number, rows: readonly string[]): Promise<void> => {
      waiting.delete(lock)
      await this.#put('rows', lock, text({ table, rows } satisfies Rows))
      this.#rows.set(table, (this.#rows.get(table) ?? 0) + rows.length)
    }
    for await (const some of this.#source.rows(table)) {
      for (const one of some) {
        if (this.#staysBehind(table, one)) continue
        const lock = this.#locksOf(table, one),
          row = table === 'folder_change' ? withoutItems(one.row, this.#leftOut) : one.row,
          before = waiting.get(lock) ?? { rows: [], size: 0 },
          now = { rows: [...before.rows, row], size: before.size + row.length }
        waiting.set(lock, now)
        if (withPaths.has(table)) await this.#filesIn(row, lock)
        if (now.rows.length >= rowsAtOnce || now.size >= charactersAtOnce) await flush(lock, now.rows)
      }
    }
    for (const [lock, { rows }] of waiting) await flush(lock, rows)
  }
  async #filesIn(row: string, lock: number): Promise<void> {
    const { path, original } = Schema.decodeUnknownSync(Paths)(JSON.parse(row))
    for (const one of [path, original]) {
      if (typeof one !== 'string' || this.#written.has(one)) continue
      const bytes = await readFile(join(this.#files, one)),
        parts = Math.ceil(bytes.length / partSize)
      this.#written.add(one)
      await this.#put('file', lock, text({ path: one, parts, size: bytes.length } satisfies StoredFile))
      for (let part = 0; part < parts; part++)
        await this.#put('part', lock, bytes.subarray(part * partSize, (part + 1) * partSize))
    }
  }
}
async function writtenWhole(path: string, run: (half: string) => Promise<void>): Promise<void> {
  await rm(`${path}.part`, { force: true })
  await run(`${path}.part`)
  await rename(`${path}.part`, path)
}
export async function moveOut({ owner, files, organisation, to }: MoveOutOptions): Promise<MovedOut> {
  const { code } = await beginCopying(owner, organisation)
  try {
    const key = keyInCode(code),
      archive = freshKey('move'),
      receipt = freshKey('receipt'),
      opening = freshKey('opening')
    if (isRefusal(key)) throw new CannotMove('wrong_code', key.message)
    await mkdir(to, { recursive: true, mode: 0o700 })
    for (const old of [keysFile, archiveFile]) await rm(join(to, old), { force: true })
    const done = await readingOut(owner, organisation, async (source) => {
      const locks = [freshLock(), ...source.restricted.map(freshLock)],
        ended: End[] = []
      await writtenWhole(join(to, archiveFile), async (half) => {
        const file = await open(half, 'ax', 0o600)
        try {
          ended.push(await new Packing(source, files, new ArchiveWriter(file, archive, locks)).pack())
          await file.sync()
        } finally {
          await file.close()
        }
        const again = await open(half, 'r')
        try {
          let last = ''
          for await (const { kind, bytes } of piecesIn(again, archive, locks))
            if (kind === 'end') last = Buffer.from(bytes).toString('utf8')
          if (last !== JSON.stringify(ended[0]))
            throw new CannotMove('damaged', 'The archive cannot be read back. Look at the disk, then start again')
        } finally {
          await again.close()
        }
      })
      const inside: typeof KeysInside.Type = {
        locks: locks.map((l) => l.toString('base64')),
        receipt,
        openingPrint: printOf(opening),
      }
      const outside: typeof KeysOutside.Type = {
        form: 1,
        archive,
        organisation,
        sealed: sealedFor(key, archive, JSON.stringify(inside)),
      }
      await writtenWhole(join(to, keysFile), (half) =>
        writeFile(half, JSON.stringify(outside), { mode: 0o600, flush: true }),
      )
      const { rows = {}, files: many = 0 } = ended[0] ?? {}
      return {
        archive,
        name: source.organisation.name,
        rows: Object.values(rows).reduce((sum, n) => sum + n, 0),
        files: many,
        restricted: source.restricted.length,
        leftOut: source.leftOut.length,
      }
    })
    await keepSecrets(owner, organisation, { archive, opening, receipt })
    return done
  } catch (error) {
    await openAgain(owner, organisation)
    throw error
  }
}
export const stayHere = (owner: string, organisation: string): Promise<void> => openAgain(owner, organisation)
export const finishMove = ({
  owner,
  outside,
  organisation,
  receipt,
}: {
  readonly owner: string
  readonly outside: OutsidePlace
  readonly organisation: string
  readonly receipt: string
}): Promise<string> => closeForGood(owner, organisation, receipt, outsideListIn(outside))
