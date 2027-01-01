import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, ownData, type Refusal, refuse } from '@office/core'
import { Effect, Schema } from 'effect'
import type { About, Work } from '../artifacts/keeper.ts'
import { lostIn } from '../artifacts/link-states.ts'
import { paperOf } from '../artifacts/paper.ts'
import { waysOf } from '../artifacts/trails.ts'
import { change } from '../store/change.ts'
import { person } from '../store/person.ts'
import type { Found, Input } from './file-reading.ts'

const page = Schema.Tuple([Schema.Natural, Schema.String])
const examined = 24
export const authorHistory = Effect.fn('authorHistory')(function* (
  work: Work,
  about: About,
  input: Input,
  place: string,
): Effect.fn.Return<Found | Refusal, Trouble> {
  if (about.row.type !== 'spreadsheet' || about.draft !== undefined)
    return refuse('unsupported', 'Choose a cell in a saved workbook')
  const revision = input.revision ?? about.row.revision
  const since = input.since ?? 0
  if (since > revision || revision > about.row.revision)
    return refuse('invalid', 'Choose an existing range of revisions')
  const [to, address] =
    input.after === undefined ? [revision, place] : ownData(Schema.fromJsonString(page))(input.after)
  if (!/(?:^|!)\$?[A-Z]{1,3}\$?[1-9][0-9]*$/i.test(address) || address.includes(':'))
    return refuse('invalid', 'Choose one cell, such as Sheet1!A1')
  const after = Math.max(since, to - examined),
    range = { artifact: about.row.id, branch: 'main', after, to }
  const key = JSON.stringify([about.row.id, revision, to, since, address])
  const inspect = (linked?: readonly number[]) =>
    work.apart('cellHistory', key + (linked ? ' masked' : ''), () =>
      Effect.gen(function* () {
        const rows = yield* work.tx.all(change.between, range)
        const moves = new Map(
          (yield* work.tx.all(change.went, range)).map(({ revision, id, undoes, went }) => [
            revision,
            { revision, id, undoes, ways: waysOf(went) },
          ]),
        )
        const steps = rows.toReversed().map(({ revision, recorded }) => {
          const moved = moves.get(revision)
          return { revision, recorded, ...(moved ? { moved } : {}) }
        })
        if (steps.length !== to - after) return yield* Effect.die(new Error('Missing workbook history'))
        const hidden = []
        for (const at of linked ?? []) hidden.push({ revision: at, links: yield* lostIn(work, about, at) })
        return {
          revision,
          takes: {
            of: yield* paperOf(work, about, after),
            steps,
            place: address,
            limit: input.limit,
            now: work.world.now().toISOString().slice(0, 19),
            ...(linked ? { hidden } : {}),
          },
        }
      }),
    )
  const first = yield* inspect()
  if (isRefusal(first)) return first
  const read = first.made.linked.length > 0 ? yield* inspect(first.made.linked) : first
  if (isRefusal(read)) return read
  const rows = yield* work.tx.all(change.list, {
    artifact: range.artifact,
    branch: range.branch,
    before: to + 1,
    since: after,
    limit: examined,
  })
  const names = new Map(
    (yield* work.tx.all(person.some, { ids: [...new Set(rows.map((r) => r.person_id))] })).map((p) => [p.id, p.name]),
  )
  const authors = new Map(rows.map((row) => [row.revision, row])),
    changes = []
  for (const { revision, ...cellChange } of read.made.changes) {
    const row = authors.get(revision)
    if (row === undefined) return yield* Effect.die(new Error('Missing cell author'))
    changes.push({
      id: row.id,
      revision,
      by: row.via === 'system' ? 'Agent Office' : (names.get(row.person_id) ?? 'Someone'),
      via: row.via,
      at: row.at.toISOString(),
      cellChange,
    })
  }
  const { next } = read.made
  const more = next !== undefined && ownData(Schema.fromJsonString(page))(next)[0] > since
  return { revision, body: { changes, ...(more ? { next } : {}) } }
})
