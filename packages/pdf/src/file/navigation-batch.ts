import { imageRotation } from '../edits/images/image-rotation.ts'
import { RotationCommand, type ImageTurn, type RotationState } from '../model/image-turn.ts'
import type { ImageId } from '../model/placed-image.ts'
import { isRefusal, refuse, type Context, type Refusal } from '@office/core'
import { z } from 'zod'
import { setLinkTarget } from '../edits/links/set-link-target.ts'
import { setBookmarks } from '../edits/outline/set-bookmarks.ts'
import { LinkCommand, type LinkId, type LinkWriter, type Retarget } from '../model/links.ts'
import { Bookmarks, same, type OutlineWriter, type Replacement } from '../model/outline.ts'

const command = z
  .discriminatedUnion('edit', [
    z.strictObject({ edit: z.literal('setBookmarks'), entries: Bookmarks }),
    LinkCommand,
    RotationCommand,
  ])
  .readonly()
export type PdfEdit = Readonly<z.input<typeof command>>
const commands = z.array(command).min(1).max(1000)
type Navigation = LinkWriter & OutlineWriter & RotationState

export interface NavigationBatch {
  readonly edit: 'batch'
  readonly unchanged: boolean
  readonly run: (state: Navigation) => NavigationBatch
}

function exchange(
  outline: Replacement | undefined,
  links: readonly Retarget[],
  turns: readonly ImageTurn[],
): NavigationBatch {
  return {
    edit: 'batch',
    unchanged: outline === undefined && links.length === 0 && turns.length === 0,
    run(state) {
      if (outline !== undefined) state.replace(outline.after)
      for (const { id, after } of links) state.repoint(id, after)
      for (const turn of turns) state.rotations?.turn(turn)
      return exchange(
        outline === undefined ? undefined : { before: outline.after, after: outline.before },
        links.map(({ id, before, after }) => ({ id, before: after, after: before })),
        turns.map(({ id, before, after }) => ({ id, before: after, after: before })),
      )
    },
  }
}

export function navigationBatch(
  state: Navigation,
  base: number,
  edits: readonly PdfEdit[],
  context: Context,
): NavigationBatch | Refusal {
  if (!Number.isSafeInteger(base) || base < 0) return refuse('invalid', 'Supply a nonnegative revision number')
  const parsed = commands.safeParse(edits)
  if (!parsed.success) return refuse('invalid', 'Supply one through 1,000 valid PDF edits')
  const links = new Map(state.links),
    touched = new Set<LinkId>()
  let outline = state.outline
  const turns = new Map<ImageId, ImageTurn>()
  const { rotations } = state
  const staged: Navigation = {
    ...(rotations === undefined
      ? {}
      : {
          rotations: {
            current: (id: ImageId) => turns.get(id)?.after ?? rotations.current(id),
            fits: rotations.fits,
            turn: (change: ImageTurn) =>
              turns.set(change.id, { ...change, before: turns.get(change.id)?.before ?? change.before }),
          },
        }),
    targets: state.targets,
    links,
    get outline() {
      return outline
    },
    replace(value) {
      outline = value
    },
    repoint(id, target) {
      touched.add(id)
      links.set(id, target)
    },
  }
  for (const change of parsed.data) {
    const ready =
      change.edit === 'setBookmarks'
        ? setBookmarks.prepare(staged, change.entries, context)
        : change.edit === 'imageRotation'
          ? imageRotation.prepare(
              staged,
              { object: change.object, angle: change.angle, origin: change.origin },
              context,
            )
          : setLinkTarget.prepare(staged, { id: change.id, target: change.target }, context)
    if (isRefusal(ready)) return ready
    const applied = ready.run(staged)
    if (isRefusal(applied)) return applied
  }
  const changed: Retarget[] = []
  for (const id of touched) {
    const before = state.links.get(id),
      after = links.get(id)
    if (before === undefined || after === undefined) throw new Error('Missing resolved PDF link')
    if (before !== after) changed.push({ id, before, after })
  }
  const replacement = same(state.outline, outline) ? undefined : { before: state.outline, after: outline }
  return exchange(
    replacement,
    changed,
    [...turns.values()].filter((t) => t.before !== t.after),
  )
}
