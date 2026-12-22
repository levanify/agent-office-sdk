import { isRefusal, refuse, type Refusal } from '@office/core'
import { editableText, type RunId, type Literal } from '../model/imported-run.ts'
import { ReplaceQuery, selectHits } from '../model/replacement.ts'
import { baseObjects } from './save-pdf.ts'
import type { ObjectFile } from './objects.ts'
import type { Sheet } from './page-tree.ts'
import type { PageData } from './placed-images.ts'
import { checkLayerContent } from './content.ts'

export function importedReading(
  file: ObjectFile,
  pages: readonly Sheet[],
  source: PageData,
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
        const parsed = ReplaceQuery.safeParse(query)
        return parsed.success ? selectHits(state, parsed.data) : refuse('invalid', 'Choose a replacement query')
      },
    },
  }
}
