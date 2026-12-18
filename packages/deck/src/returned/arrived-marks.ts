import { mapElements, type Element } from '@office/ooxml'
import { fieldFor } from '../model/link-fields.ts'
import { makeRun, runOf, runSettings } from '../model/text-body.ts'
import { markOfRun } from './matched-letters.ts'

export const withArrivedMarks = (tree: Element, arrives: (mark: string) => string | undefined): Element => mapElements(tree, (e) => {
  const was = markOfRun(e)
  if (was === undefined) return e
  const mark = arrives(was), { text } = runOf(e)
  return mark === undefined ? makeRun(text, runSettings(e)) : fieldFor(mark, text, runSettings(e))
})
