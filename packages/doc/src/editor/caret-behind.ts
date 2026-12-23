import type { RawEdit } from '@office/core'
import type { Spot } from '@office/draw/editor'
import { linkedStretch } from '../model/file-order.ts'
import { readBlockId } from '../model/ids.ts'
import { fieldsFor } from '../model/word-fields.ts'
import type { DocView } from './doc-view.ts'
import { textIn } from './stretch-edits.ts'

type Landing = () => Spot | undefined
const paragraphOf = ({ doc }: DocView, block: string) => {
  const id = readBlockId(block)
  return id === undefined ? undefined : doc.find(id)
}
export const caretParagraph = (view: DocView): string => view.over.to.block
export const isStillThere = (view: DocView, block: string): boolean => paragraphOf(view, block) !== undefined
export function behindText(view: DocView, { block, at }: Spot): Landing {
  const was = textIn(view.doc, block)
  return () => {
    const now = textIn(view.doc, block)
    return now === was ? undefined : { block, at: now.length - (was.length - at) }
  }
}
export const behindParagraph = (view: DocView, block: string): Landing =>
  behindText(view, { block, at: textIn(view.doc, block).length })
export function behindLink(view: DocView, block: string, file: string): Landing {
  const before = new Set(view.doc.margin.links.map((link) => link.id))
  return () => {
    const paragraph = paragraphOf(view, block)
    if (paragraph === undefined) return undefined
    for (const { id, artifact } of view.doc.margin.links) {
      const words = artifact === file && !before.has(id) ? linkedStretch(view.doc, paragraph, id) : undefined
      if (words !== undefined) return { block, at: words.to }
    }
    return undefined
  }
}
export function behindDate(view: DocView, block: string): Landing {
  const fields = (): number => {
      const paragraph = paragraphOf(view, block)
      return paragraph === undefined ? 0 : fieldsFor(view.doc)(paragraph).length
    },
    before = fields()
  return () => (fields() > before ? { block, at: textIn(view.doc, block).length } : undefined)
}
export function insertHere(
  view: DocView,
  edits: readonly RawEdit[],
  says: string,
  landing: Landing,
  done: () => void = () => undefined,
): boolean {
  if (!view.edit(edits, says)) return false
  const isOver = (): boolean => {
    const spot = landing(),
      { waiting, connected } = view.host.view()
    if (spot !== undefined) {
      view.writing.writer.choose(spot)
      view.reveal(spot)
    }
    return spot !== undefined || waiting === 0 || !connected
  }
  if (isOver()) {
    done()
    return true
  }
  const stop = view.lifetime.follow(view.host.subscribe, () => {
    if (!isOver()) return
    stop()
    done()
  })
  return true
}
