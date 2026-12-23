import { isRefusal, type Refusal } from '@office/core'
import type { Crossing } from '../artifacts/crossing.ts'
import type { Work } from '../artifacts/keeper.ts'
import { sharing } from '../store/together/sharing.ts'
import { newReadersSee } from './confirm.ts'
import type { Call } from './handler.ts'

export async function askForNewReaders(
  work: Work,
  call: Call,
  workspace: string,
  change: string,
): Promise<Refusal | undefined> {
  const files = await work.tx.all(sharing.cameBack, { workspace, change })
  work.needed(files.map((file) => ({ artifact: file.id, branch: 'main', how: 'source' })))
  for (const { id, title } of files) {
    const opened = work.file(id, 'main', 'source'),
      people = (await work.tx.all(sharing.readers, { artifact: id })).map((r) => r.id)
    const unknown: Crossing = {
      name: title,
      detail:
        'It is too large for this server to check whether it shows something from a file that not everybody here can open',
      files: [id],
      exactly: { people: people.toSorted() },
    }
    const seen = isRefusal(opened)
      ? opened.refused === 'too_large'
        ? [unknown]
        : opened
      : await newReadersSee(work, opened, new Set(people))
    if (isRefusal(seen)) return seen
    if (seen.length > 0)
      call.confirmations.ask({
        says: `Bring "${title}" back from the bin. Access to it was changed while it was there`,
        items: seen,
        belongsTo: id,
        rests: [{ id, role: 'editor' }],
      })
  }
  return undefined
}
