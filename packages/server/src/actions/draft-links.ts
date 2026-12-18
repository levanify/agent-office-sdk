import { refuse, type Refusal } from '@office/core'
import type { Crossing } from '../artifacts/crossing.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import { artifact } from '../store/artifact.ts'
import { sharing } from '../store/together/sharing.ts'
import { askPerson } from './confirm.ts'
import type { Call } from './handler.ts'

export async function draftLinks(work: Work, call: Call, main: Opened, branch: Opened): Promise<Refusal | undefined> {
  const had = new Set(main.held.file.links().map((l) => `${l.place} ${l.artifact} ${l.mark}`)), items: Crossing[] = []
  for (const l of branch.held.file.links().filter((x) => !had.has(`${x.place} ${x.artifact} ${x.mark}`))) {
    const people = await work.tx.all(sharing.cannotRead, { artifact: main.row.id, source: l.artifact, role: 1 })
    if (people.length === 0) continue
    const its = await work.tx.one(artifact.one, { id: l.artifact })
    if (its === undefined || its.role === null || (its.restricted && its.role < 4)) return refuse('not_allowed', `The draft shows a number at ${l.shownAt} from a file whose owner has to agree to this`)
    items.push({ name: `${l.shownAt}: ${l.shown}`, detail: `From ${l.address} in "${its.title}". ${people.slice(0, 8).map((p) => p.name).join(', ')} cannot open that file` })
  }
  if (items.length > 0) askPerson(call, `Send a draft of "${main.row.title}" for review that shows numbers from another file`, items, [branch.held.key, branch.held.revision])
  return undefined
}
