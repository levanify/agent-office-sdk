import { Result } from 'effect'
import { readAs, isRefusal, refuse, type Refusal } from '@office/core'
import { editableText, type RunUpdate, type RunId, type Literal } from '../model/imported-run.ts'
import { ReplaceQuery, selectHits } from '../model/replacement.ts'
import { markedPage, type Marks } from '../model/markup.ts'
import { replaceStreams } from './imported-runs.ts'
import { baseObjects, writeObjects } from './save-pdf.ts'
import type { ObjectFile } from './objects.ts'
import type { Sheet } from './page-tree.ts'
import type { PageData } from './placed-images.ts'
import { checkLayerContent } from './content.ts'

export function importedReading(
  file: ObjectFile,
  pages: readonly Sheet[],
  source: PageData & { readonly marks: Marks },
  layered: boolean,
  failure: Refusal | undefined,
) {
  const collect = () => {
    if (failure !== undefined) return failure
    if (layered) {
      const refusal = checkLayerContent(pages, file.resolve)
      if (refusal !== undefined) return refusal
    }
    const base = baseObjects(file, new Set(), pages, source)
    if (isRefusal(base)) return base
    return { ...base, changes: new Map<RunId, Literal>() }
  }
  let checked: ReturnType<typeof collect> | undefined
  const imported = () => (checked ??= collect())
  return {
    imported,
    rewriteRuns: (updates: readonly RunUpdate[]) => {
      const state = imported()
      if (isRefusal(state) || state.limited) return undefined
      if (
        updates.some(({ runId }) => {
          const page = state.runs.get(runId)?.page
          const target = page === undefined ? undefined : source.targets[page - 1]
          return target === undefined || markedPage(source.marks, target)
        })
      )
        return undefined
      const changes = new Map(updates.map(({ runId, after }) => [runId, after]))
      const output = writeObjects(file, replaceStreams(state.bodies, state.runs, changes))
      return isRefusal(output) ? undefined : output
    },
    inspect: {
      editableText: () => {
        const state = imported()
        return isRefusal(state)
          ? state
          : state.limited
            ? refuse('unsupported', 'This PDF exceeds the imported text discovery budget')
            : editableText(state)
      },
      previewReplace: (query: ReplaceQuery) => {
        const state = imported()
        if (isRefusal(state)) return state
        const parsed = readAs(ReplaceQuery, query)
        return Result.isSuccess(parsed)
          ? selectHits(state, parsed.success)
          : refuse('invalid', 'Choose a replacement query')
      },
    },
  }
}
