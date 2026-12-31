import { Result } from 'effect'
import { readAs, isRefusal, refuse, type Context, type Prepared, type Refusal, ownData } from '@office/core'
import { setTextBox } from '../edits/text/set-text-box.ts'
import { setTextBounds } from '../edits/text/set-text-bounds.ts'
import { setTextStyle } from '../edits/text/set-text-style.ts'
import { BoxUpdate, sameStory, SetTextBox, SetTextBounds, type StoryState } from '../model/text-box.ts'
import { SetTextStyle } from '../model/text-style.ts'
import type { PdfDraft } from './pdf-draft.ts'
const readBoxUpdate = ownData(BoxUpdate)

export function storyCommands(
  state: StoryState,
  context: Context,
  current: () => number,
  apply: (ready: Prepared<StoryState>, base: number, unchanged: boolean) => number | Refusal,
): Pick<PdfDraft, 'setTextBox' | 'setTextBounds' | 'setTextStyle'> {
  let latest: string | undefined
  function change(
    operation: typeof setTextBox | typeof setTextBounds | typeof setTextStyle,
    request: SetTextBox | SetTextStyle | SetTextBounds,
  ) {
    const key = JSON.stringify([operation.name, request])
    const baseRevision = current()
    if (request.revision + 1 === baseRevision && latest === key) return baseRevision
    const ready = operation.prepare(state, request, { ...context, baseRevision })
    if (isRefusal(ready)) return ready
    const { before, after } = readBoxUpdate(ready.recorded)
    const result = apply(ready, baseRevision, sameStory(before, after))
    if (result === baseRevision + 1) latest = key
    return result
  }
  return {
    setTextBox: (request) => {
      const parsed = readAs(SetTextBox, request)
      return Result.isSuccess(parsed)
        ? change(setTextBox, parsed.success)
        : refuse('invalid', 'Choose printable text, a box or ID and a revision')
    },
    setTextBounds: (request) => {
      const parsed = readAs(SetTextBounds, request)
      return Result.isSuccess(parsed)
        ? change(setTextBounds, parsed.success)
        : refuse('invalid', 'Choose a box, fit rule, story ID and revision')
    },
    setTextStyle: (request) => {
      const parsed = readAs(SetTextStyle, request)
      return Result.isSuccess(parsed)
        ? change(setTextStyle, parsed.success)
        : refuse('invalid', 'Choose a text range, font, weight, RGB color and revision')
    },
  }
}
