import { isRefusal, type Refusal } from '@office/core'
import { renewEntries } from '../artifacts/entries.ts'
import type { Keeper, Opener, Work } from '../artifacts/keeper.ts'
import { checkLinks } from '../artifacts/links.ts'
import { paperOf } from '../artifacts/paper.ts'
import { artifact } from '../store/artifact.ts'
import { change } from '../store/change.ts'
import { draft } from '../store/draft.ts'
import { draftFile } from '../store/draft-file.ts'
import { folder } from '../store/folder.ts'
import { job } from '../store/job.ts'
import { reviewItem } from '../store/review-item.ts'
import { snapshot } from '../store/snapshot.ts'
import { forgetting } from '../store/together/forgetting.ts'
import { freshId, type Database, type Taken } from '../store/together/transaction.ts'

const inBin = 30
const kinds: readonly string[] = ['refresh links', 'refresh search', 'save a snapshot', 'empty the bin', 'close old drafts']

async function emptyBin(work: Work): Promise<readonly string[]> {
  const paths: string[] = []
  for (const { id } of await work.tx.all(artifact.longGone, { days: inBin })) {
    const about = { artifact: id }, original = (await work.tx.one(artifact.original, { id }))?.original ?? null
    paths.push(...(await work.tx.all(forgetting.paths, about)).map((p) => p.path), ...(original === null ? [] : [original]))
    for (const table of [snapshot.forget, reviewItem.forget, draftFile.forget, change.forget]) await work.tx.tell(table, about)
    await work.tx.tell(artifact.forget, { id })
  }
  while (await work.tx.tell(folder.forget, { days: inBin }) > 0);
  const next = await work.tx.one(artifact.nextGone, { days: inBin })
  if (next !== undefined) await work.tx.tell(job.care, { id: freshId('j'), what: 'empty the bin', about: '', seconds: Math.max(60, next.seconds) })
  return paths
}
async function carryOut(work: Work, taken: Taken): Promise<true | Refusal> {
  const { tx, world, asking } = work, { what, about: id } = taken
  switch (what) {
    case 'refresh links': { const no = await checkLinks(work, id); if (no !== undefined) return no; break }
    case 'refresh search': {
      const about = await work.about(id)
      if (isRefusal(about)) break
      const found = await work.apart('entries', id, async () => { const of = await paperOf(work, about); return { takes: { of }, revision: of.revision } })
      if (isRefusal(found)) return found
      await renewEntries(work, id, found.revision, found.made)
      break
    }
    case 'save a snapshot': {
      const about = await work.about(id)
      if (isRefusal(about)) break
      const saved = await work.apart('save', id, async () => { const of = await paperOf(work, about); return { takes: { of }, revision: of.revision } })
      if (isRefusal(saved)) return saved
      await tx.tell(snapshot.add, { artifact: id, revision: saved.revision, path: await world.files.put(asking.organisation, id, saved.made), size: saved.made.length })
      break
    }
    case 'empty the bin': {
      const paths = await emptyBin(work)
      work.later(() => { for (const path of paths) void world.files.remove(asking.organisation, path).catch((error: unknown) => { const { report } = world; report(error) }) })
      break
    }
    case 'close old drafts':
      await tx.tell(draft.closeOld, {})
      if (await tx.one(draft.stillOpen, {}) !== undefined) await tx.tell(job.care, { id: freshId('j'), what: 'close old drafts', about: '', seconds: 86_400 })
      break
    default: throw new Error(`There is no work called ${what}`)
  }
  return true
}

export class Care {
  readonly #database: Database
  readonly #keeper: Keeper
  #running: Promise<number> | undefined
  #again = false
  constructor(database: Database, keeper: Keeper) { this.#database = database; this.#keeper = keeper }

  run(): Promise<number> {
    this.#again = true
    this.#running ??= this.#drain().finally(() => { this.#running = undefined })
    return this.#running
  }
  async #drain(): Promise<number> {
    let done = 0
    while (this.#again) {
      this.#again = false
      for (let taken = await this.#database.nextJob(kinds); taken !== undefined; taken = await this.#database.nextJob(kinds)) { await this.#one(taken); done++ }
    }
    return done
  }
  async #one(taken: Taken): Promise<void> {
    const open: Opener = (run) => this.#database.onWith(taken, (tx) => run(tx, { organisation: taken.organisation_id, who: undefined })), { report } = this.#keeper.world
    try {
      const done = await this.#keeper.work(open, [], (work) => carryOut(work, taken))
      if (isRefusal(done)) throw new Error(`The work "${taken.what}" was refused: ${done.message}`)
      await this.#database.finish(taken)
    } catch (error) { report(error) }
  }
}
