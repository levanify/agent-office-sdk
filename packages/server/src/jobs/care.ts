import { DateTime, Effect, Stream } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, type Refusal } from '@office/core'
import { renewEntries } from '../artifacts/entries.ts'
import type { Keeper, Opener, Work } from '../artifacts/keeper.ts'
import { checkLinks } from '../artifacts/links.ts'
import { shownPaper } from '../artifacts/link-states.ts'
import { paperOf } from '../artifacts/paper.ts'
import { artifact } from '../store/artifact.ts'
import { change } from '../store/change.ts'
import { draft } from '../store/draft.ts'
import { draftFile } from '../store/draft-file.ts'
import { export_ } from '../store/export.ts'
import { folder } from '../store/folder.ts'
import { job } from '../store/job.ts'
import { look } from '../store/look.ts'
import { reviewItem } from '../store/review-item.ts'
import { sent } from '../store/sent.ts'
import { snapshot } from '../store/snapshot.ts'
import { sourceFile } from '../store/source-file.ts'
import { upload } from '../store/upload.ts'
import { forgetting } from '../store/together/forgetting.ts'
import { freshId, type Database, type Taken } from '../store/together/transaction.ts'
import { aside } from '../store/together/going.ts'
import { Lane } from './lane.ts'

const inBin = 30,
  atOnce = 100
const kinds: readonly string[] = [
  'refresh links',
  'refresh search',
  'save a snapshot',
  'empty the bin',
  'close old drafts',
  'clean up',
  'remove lost files',
]

const drop = Effect.fn('drop')(function* (work: Work, paths: readonly string[]): Effect.fn.Return<void, Trouble> {
  if (paths.length === 0) return
  const {
      world: { files, report },
      asking: { organisation },
    } = work,
    needed = new Set((yield* work.tx.all(forgetting.needed, { paths })).map((p) => p.path)),
    unneeded = paths.filter((p) => !needed.has(p))
  work.later(() => {
    for (const path of unneeded) aside(report, files.remove(organisation, path))
  })
})
const cleanUp = Effect.fn('cleanUp')(function* (work: Work): Effect.fn.Return<void, Trouble> {
  const { tx } = work,
    gone = [
      ...(yield* tx.all(export_.forget, {})),
      ...(yield* tx.all(upload.forget, {})),
      ...(yield* tx.all(snapshot.thinOut, {})),
      ...(yield* tx.all(sourceFile.forgetUnused, {})),
    ]
  for (const old of [look.forget, sent.shorten, job.forget, forgetting.requests]) yield* tx.tell(old, {})
  yield* drop(
    work,
    gone.flatMap(({ path }) => (path === null ? [] : [path])),
  )
})
const removeLostFiles = Effect.fn('removeLostFiles')(function* (work: Work): Effect.fn.Return<void, Trouble> {
  const yesterday = DateTime.toDateUtc(DateTime.subtract(yield* DateTime.now, { days: 1 }))
  yield* work.world.files.writtenBefore(work.asking.organisation, yesterday).pipe(
    Stream.grouped(1_000),
    Stream.runForEach((some) => drop(work, some)),
  )
})
const emptyBin = Effect.fn('emptyBin')(function* (work: Work): Effect.fn.Return<void, Trouble> {
  const paths: string[] = []
  yield* work.tx.tell(forgetting.holdOverdue, { days: inBin })
  const due = yield* work.tx.all(artifact.longGone, { days: inBin, most: atOnce })
  for (const { id, original } of due) {
    const about = { artifact: id }
    paths.push(
      ...(yield* work.tx.all(forgetting.paths, about)).map((p) => p.path),
      ...(original === null ? [] : [original]),
    )
    for (const table of [snapshot.forget, reviewItem.forget, draftFile.forget, change.forget])
      yield* work.tx.tell(table, about)
    if ((yield* work.tx.tell(artifact.forget, { id })) !== 1)
      return yield* Effect.die(new Error(`${id} could not be taken out of the bin for good`))
  }
  while ((yield* work.tx.tell(folder.forget, { days: inBin })) > 0);
  if (due.length === atOnce)
    yield* work.tx.tell(job.care, { id: freshId('j'), what: 'empty the bin', about: '', seconds: 0 })
  yield* drop(work, paths)
})
const carryOut = Effect.fn('carryOut')(function* (work: Work, taken: Taken): Effect.fn.Return<true | Refusal, Trouble> {
  const { tx, world, asking } = work,
    { what, about: id } = taken
  switch (what) {
    case 'refresh links': {
      const no = yield* checkLinks(work, id)
      if (no !== undefined) return no
      break
    }
    case 'refresh search': {
      const about = yield* work.about(id)
      if (isRefusal(about)) break
      const found = yield* work.apart('entries', id, () =>
        Effect.gen(function* () {
          const of = yield* shownPaper(work, about)
          return { takes: { of }, revision: of.revision }
        }),
      )
      if (isRefusal(found)) return found
      yield* renewEntries(work, id, found.revision, found.made)
      break
    }
    case 'save a snapshot': {
      const about = yield* work.about(id)
      if (isRefusal(about)) break
      const saved = yield* work.apart('save', id, () =>
        Effect.gen(function* () {
          const of = yield* paperOf(work, about)
          return { takes: { of }, revision: of.revision }
        }),
      )
      if (isRefusal(saved)) return saved
      yield* tx.tell(snapshot.add, {
        artifact: id,
        revision: saved.revision,
        path: yield* world.files.put(asking.organisation, id, saved.made),
        size: saved.made.length,
      })
      work.weigh(id, saved.made, saved.revision)
      break
    }
    case 'empty the bin':
      yield* emptyBin(work)
      break
    case 'clean up':
      yield* cleanUp(work)
      break
    case 'remove lost files':
      yield* removeLostFiles(work)
      break
    case 'close old drafts':
      yield* tx.tell(draft.closeOld, {})
      break
    default:
      return yield* Effect.die(new Error(`There is no work called ${what}`))
  }
  return true
})

export class Care {
  readonly #database: Database
  readonly #keeper: Keeper
  readonly #lane: Lane<Trouble>
  constructor(database: Database, keeper: Keeper) {
    this.#database = database
    this.#keeper = keeper
    this.#lane = new Lane({ database, kinds, one: this.#one, report: keeper.world.report })
  }
  clean(): Effect.Effect<number, Trouble> {
    return this.#lane.run(() => this.#database.cleanUp())
  }
  run(): Effect.Effect<number, Trouble> {
    return this.#lane.run()
  }
  readonly #one = (taken: Taken): Effect.Effect<void, Trouble> =>
    Effect.gen({ self: this }, function* () {
      const open: Opener = (run) =>
        this.#database.onWith(taken, (tx) => run(tx, { organisation: taken.organisation_id, who: undefined }))
      const done = yield* this.#keeper.work(open, [], (work) => carryOut(work, taken))
      if (isRefusal(done)) return yield* Effect.die(new Error(`The work "${taken.what}" was refused: ${done.refused}`))
    })
}
