import { Result } from 'effect'
import { readAs, isRefusal, refuse, type Context, type Prepared, type Refusal } from '@office/core'
import { highlight } from '../edits/markup/highlight.ts'
import { strike } from '../edits/markup/strike.ts'
import { underline } from '../edits/markup/underline.ts'
import { MarkUpdate, markedPage, type Marking, type MarkupState, type Marks } from '../model/markup.ts'
import type { Story } from '../model/text-box.ts'
import type { RunId, RunUpdate, Literal, SourceRun } from '../model/imported-run.ts'
import type { Sheet } from './page-tree.ts'
import type { ObjectFile } from './objects.ts'
import { glyphReader, changedMarks, writeMarkup } from './markup-objects.ts'
import type { PdfDraft } from './pdf-draft.ts'

export function markDraft(
  initial: Marks,
  pages: readonly Sheet[],
  file: ObjectFile,
  targets: () => Marking['targets'],
  original: ReadonlyMap<Marking['targets'][number], Story>,
  stories: ReadonlyMap<Marking['targets'][number], Story>,
  changes: ReadonlyMap<RunId, Literal>,
  runs: ReadonlyMap<RunId, SourceRun>,
) {
  let entries = initial
  const glyphs = glyphReader(pages, file)
  const marking: Marking = {
    get entries() {
      return entries
    },
    get targets() {
      return targets()
    },
    glyphs,
    supports: (update) => {
      const { target } = update.mark
      if (JSON.stringify(original.get(target)) !== JSON.stringify(stories.get(target))) return false
      const page = pages.findIndex((p) => p.id === target.slice(2, -1).replace('g', ' ') + ' R') + 1
      if ([...changes.keys()].some((id) => runs.get(id)?.page === page)) return false
      return changedMarks(entries, update, glyphs) !== undefined
    },
    apply: (update) => {
      const next = changedMarks(entries, update, glyphs)
      if (next === undefined) throw Error('Missing checked mark')
      entries = next
    },
  }
  return {
    marking,
    supports: (value: { readonly id: Marking['targets'][number] }) => !markedPage(entries, value.id),
    supportsRuns: (changes: readonly RunUpdate[]) =>
      changes.every(({ runId }) => {
        const page = runs.get(runId)?.page
        const sheet = page === undefined ? undefined : pages[page - 1]
        return (
          sheet !== undefined &&
          ![...entries.values()].some(({ mark }) => mark.target.slice(2, -1).replace('g', ' ') + ' R' === sheet.id)
        )
      }),
    unchanged: () =>
      entries.size === initial.size &&
      [...entries.values()].every(({ mark }) => JSON.stringify(initial.get(mark.id)?.mark) === JSON.stringify(mark)),
    save: (bytes: Uint8Array | Refusal) => writeMarkup(bytes, pages, initial, entries),
  }
}
export function markCommands(
  state: MarkupState,
  context: Context,
  current: () => number,
  apply: (ready: Prepared<MarkupState>, revision: number, unchanged: boolean) => number | Refusal,
): Pick<PdfDraft, 'highlight' | 'underline' | 'strike'> {
  let latest: string | undefined
  const send = (command: typeof highlight | typeof underline | typeof strike, input: { readonly revision: number }) => {
    const key = JSON.stringify([command.name, input]),
      baseRevision = current()
    if (input.revision + 1 === baseRevision && key === latest) return baseRevision
    const ready = command.prepare(state, input, { ...context, baseRevision })
    if (isRefusal(ready)) return ready
    const parsed = readAs(MarkUpdate, ready.recorded)
    if (Result.isFailure(parsed)) return refuse('invalid', 'Cannot read the prepared PDF mark')
    const result = apply(ready, baseRevision, parsed.success.before === parsed.success.after)
    if (result === baseRevision + 1) latest = key
    return result
  }
  return {
    highlight: (input) => send(highlight, input),
    underline: (input) => send(underline, input),
    strike: (input) => send(strike, input),
  }
}
