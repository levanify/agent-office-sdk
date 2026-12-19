import { createPrivateKey } from 'node:crypto'
import { open, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { z } from 'zod'
import { ownMigrations } from '../store/db/migrate.ts'
import { forgetArrived, isHere, linksFor, loadRows, openArrived, type Arriving, type Batch, type Coming, type Link } from '../store/db/moving-in.ts'
import { CannotMove } from '../store/db/moving-out.ts'
import { outsideListIn } from '../store/db/outside-list.ts'
import { filesOnDisk, type FileStore } from '../store/db/stored-file.ts'
import { ifThere } from './backup.ts'
import { archiveFile, Begin, End, KeysInside, KeysOutside, keysFile, People, peopleFile, Rows, StoredFile } from './move-files.ts'
import { openedWith, piecesIn, type Piece } from './sealed-archive.ts'

export interface MoveInOptions { readonly owner: string; readonly files: string; readonly from: string; readonly privateKey: string }
export type MovedIn = { readonly waitsFor: 'people'; readonly list: string } | { readonly waitsFor: 'opening'; readonly organisation: string; readonly receipt: string; readonly restricted: number; readonly stay: readonly string[] }
const json = <T>(schema: z.ZodType<T>, bytes: Uint8Array): T => schema.parse(JSON.parse(Buffer.from(bytes).toString('utf8')))
const Member = z.object({ person_id: z.string(), administrator: z.boolean(), left_at: z.string().nullable() }), Person = z.object({ id: z.string(), name: z.string(), email: z.string() })

async function readKeys(from: string, privateKey: string) {
  const text = await ifThere(readFile(join(from, keysFile), 'utf8'))
  if (text === undefined) throw new CannotMove('no_archive', `There is no ${keysFile} in ${from}. It comes apart from the archive. Put both into one folder`)
  const { archive, organisation, sealed } = KeysOutside.parse(JSON.parse(text)), inside = KeysInside.parse(JSON.parse(openedWith(createPrivateKey(privateKey), archive, sealed)))
  return { archive, organisation, ...inside, locks: inside.locks.map((l) => Buffer.from(l, 'base64')) }
}
type Keys = Awaited<ReturnType<typeof readKeys>>
async function eachPiece(from: string, { archive, locks }: Keys, go: (piece: Piece) => Promise<void>): Promise<void> {
  const file = await ifThere(open(join(from, archiveFile), 'r'))
  if (file === undefined) throw new CannotMove('no_archive', `There is no ${archiveFile} in ${from}`)
  try { for await (const piece of piecesIn(file, archive, locks)) await go(piece) } finally { await file.close() }
}
async function lookInside(from: string, keys: Keys): Promise<{ readonly begin: Begin; readonly people: People['people'] }> {
  const begins: Begin[] = [], members: z.infer<typeof Member>[] = [], persons = new Map<string, z.infer<typeof Person>>()
  await eachPiece(from, keys, ({ kind, bytes }) => {
    if (kind === 'begin') begins.push(json(Begin, bytes))
    if (kind === 'rows') { const { table, rows } = json(Rows, bytes); for (const row of rows) { if (table === 'member') members.push(Member.parse(JSON.parse(row))); if (table === 'person') { const its = Person.parse(JSON.parse(row)); persons.set(its.id, its) } } }
    return Promise.resolve()
  })
  const [begin] = begins
  if (begin?.organisation.id !== keys.organisation) throw new CannotMove('damaged', 'The keys and the archive do not belong together. Nothing was changed')
  return { begin, people: members.filter((m) => m.left_at === null).map((m) => ({ person: m.person_id, name: persons.get(m.person_id)?.name ?? '', emailBefore: persons.get(m.person_id)?.email ?? '', administrator: m.administrator, signsInAs: null })).sort((a, b) => (a.name < b.name ? -1 : 1)) }
}
function coming(list: People, there: People['people']): readonly Coming[] {
  const known = new Map(there.map((p) => [p.person, p])), seen = new Set<string>(), come: Coming[] = []
  if (list.approvedBy.trim() === '') throw new CannotMove('not_approved', `Nobody has approved the list of people. An administrator writes their name at "approvedBy" in ${peopleFile}`)
  if (list.people.length !== there.length || list.people.some((p) => !known.has(p.person)) || new Set(list.people.map((p) => p.person)).size !== there.length) throw new CannotMove('list', `Everybody in ${peopleFile} has to stay in the list. Whoever does not come along gets null at "signsInAs"`)
  for (const { person, signsInAs, administrator } of list.people) {
    if (signsInAs === null) continue
    const email = signsInAs.toLowerCase()
    if (seen.has(email)) throw new CannotMove('list', `Two people in ${peopleFile} have the address ${email}`)
    seen.add(email)
    come.push({ person, email, administrator })
  }
  if (!come.some((c) => c.administrator)) throw new CannotMove('no_administrator', `Nobody who comes along is an administrator. Give at least one of them an address and "administrator": true in ${peopleFile}`)
  return come
}
class Unpacking {
  readonly #store: FileStore
  readonly #organisation: string
  readonly #counts = new Map<string, number>()
  #files = 0
  #file: StoredFile | undefined
  #parts: readonly Uint8Array[] = []
  #end: End | undefined
  constructor(store: FileStore, organisation: string) { this.#store = store; this.#organisation = organisation }
  async *batches(from: string, { archive, locks }: Keys): AsyncIterable<Batch> {
    const file = await open(join(from, archiveFile), 'r')
    try {
      for await (const { kind, bytes } of piecesIn(file, archive, locks)) {
        if (kind === 'rows') { const { table, rows } = json(Rows, bytes); this.#counts.set(table, (this.#counts.get(table) ?? 0) + rows.length); yield { table, rows } }
        if (kind === 'file') { this.#file = json(StoredFile, bytes); await this.#keepIfWhole() }
        if (kind === 'part') { this.#parts = [...this.#parts, bytes]; await this.#keepIfWhole() }
        if (kind === 'end') this.#end = json(End, bytes)
      }
    } finally { await file.close() }
    if (this.#end === undefined || this.#end.files !== this.#files || Object.entries(this.#end.rows).some(([table, n]) => this.#counts.get(table) !== n)) throw new CannotMove('damaged', 'The archive does not hold what it says. Nothing was changed')
  }
  async #keepIfWhole(): Promise<void> {
    const its = this.#file
    if (its === undefined || this.#parts.length < its.parts) return
    const bytes = Buffer.concat(this.#parts)
    if (bytes.length !== its.size) throw new CannotMove('damaged', 'A stored file in the archive is not whole. Nothing was changed')
    await this.#store.putAt(this.#organisation, its.path, bytes)
    this.#file = undefined
    this.#parts = []
    this.#files++
  }
}
function writtenIn(list: string): unknown {
  try { return JSON.parse(list) } catch (error) { throw new CannotMove('list', `${peopleFile} cannot be read: ${error instanceof Error ? error.message : String(error)}. Look for a quotation mark or a comma that is missing. If you delete the file, the next call writes a new one`) }
}
export async function moveIn({ owner, files, from, privateKey }: MoveInOptions): Promise<MovedIn> {
  const keys = await readKeys(from, privateKey), { begin, people: there } = await lookInside(from, keys), list = join(from, peopleFile), ours = await ownMigrations(), { organisation } = begin
  if (JSON.stringify(begin.migrations) !== JSON.stringify(ours)) throw new CannotMove('other_version', 'The two servers do not have the same version. Bring both up to the same one, then make the archive again')
  const arriving: Arriving = { archive: keys.archive, organisation, openingPrint: keys.openingPrint, receipt: keys.receipt }, before = await isHere(owner, arriving), given = await ifThere(readFile(list, 'utf8'))
  const restricted = keys.locks.length - 1
  if (given === undefined) {
    await writeFile(list, `${JSON.stringify({ organisation: organisation.name, approvedBy: '', people: there } satisfies People, undefined, 2)}\n`, { mode: 0o600, flag: 'wx' })
    return { waitsFor: 'people', list }
  }
  const asked = People.safeParse(writtenIn(given))
  if (!asked.success) throw new CannotMove('list', `${peopleFile} cannot be read: ${z.prettifyError(asked.error)}`)
  const come = coming(asked.data, there), comes = new Set(come.map((c) => c.person)), answer: MovedIn = { waitsFor: 'opening', organisation: organisation.id, receipt: keys.receipt, restricted, stay: there.filter((p) => !comes.has(p.person)).map((p) => p.name) }
  if (before !== undefined) return answer
  const unpacking = new Unpacking(filesOnDisk(files), organisation.id)
  try { await loadRows(owner, arriving, come, unpacking.batches(from, keys)) } catch (error) {
    if (await isHere(owner, arriving) === undefined) await filesOnDisk(files).removeAll(organisation.id)
    throw error
  }
  return answer
}
const emailsIn = async (from: string): Promise<ReadonlyMap<string, string>> => new Map(People.parse(JSON.parse(await readFile(join(from, peopleFile), 'utf8'))).people.flatMap((p) => (p.signsInAs === null ? [] : [[p.person, p.signsInAs]])))
export async function openMovedIn({ owner, from, organisation, opening, outsideList }: { readonly owner: string; readonly from: string; readonly organisation: string; readonly opening: string; readonly outsideList: string }): Promise<readonly Link[]> {
  const outside = outsideListIn(outsideList), wasHere = (await outside.lastOfEach()).some((e) => e.organisation === organisation && e.what !== 'back')
  await openArrived(owner, organisation, opening, async (at) => { if (wasHere) await outside.write('back', organisation, at) })
  return linksFor(owner, organisation, await emailsIn(from))
}
export async function forgetMovedIn({ owner, files, organisation }: { readonly owner: string; readonly files: string; readonly organisation: string }): Promise<void> {
  await forgetArrived(owner, organisation)
  await filesOnDisk(files).removeAll(organisation)
}
