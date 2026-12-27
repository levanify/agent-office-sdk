import { sectionNumberAt } from '../model/section-changes.ts'
import { readBlockId } from '../model/ids.ts'
import type { DocView } from './doc-view.ts'
import { paragraphLookOf, plainLook, stripOf, textLookOf, type Look, type ParagraphLook } from './look.ts'
import { isChart } from './pictures-on-page.ts'
import { textIn } from './stretch-edits.ts'
import { cellsIn, tableAround } from './table-places.ts'

export type { Look }
const plainParagraph: Readonly<ParagraphLook> = {
  align: 'left',
  style: undefined,
  list: undefined,
  level: 1,
  before: 0,
  after: 0,
  line: 1,
  indent: 0,
  firstLine: 0,
  rightToLeft: false,
  widows: true,
  keepNext: false,
  keepLines: false,
  newPage: false,
  fill: undefined,
  heading: undefined,
}

export class LookReader {
  #key: readonly unknown[] = []
  #known: Look | undefined
  #isLate = false
  readonly forget = (): void => {
    this.#key = []
    this.#known = undefined
  }
  readonly shown = (view: DocView): Look => {
    if (this.#known === undefined || view.isLaid) return this.read(view)
    this.#isLate = true
    return this.#known
  }
  readonly wasLate = (): boolean => {
    const late = this.#isLate
    this.#isLate = false
    return late
  }
  readonly read = (view: DocView): Look => {
    const { writer, nextLook } = view.writing,
      { canEdit, canSay, doc } = view,
      { anchor, head, draft } = writer.state,
      { picture } = view.state,
      key = [doc, doc.version, anchor, head, draft, nextLook, canEdit, canSay, picture, view.laidOut],
      known = this.#known
    if (known !== undefined && key.length === this.#key.length && key.every((x, i) => x === this.#key[i])) return known
    const { from, to } = writer.over,
      chosen = !writer.nothingChosen,
      laid = view.pages,
      id = readBlockId(from.block),
      page = id === undefined ? undefined : laid.caretAt({ block: id, offset: from.at }, view.writing.near)?.page,
      shown = page === undefined ? undefined : stripOf(laid, from.block, page)?.strip.text
    const text = shown === undefined ? plainLook : textLookOf(shown, from.at, chosen),
      paragraph = shown === undefined ? plainParagraph : paragraphLookOf(doc, from.block, shown),
      words = from.block === to.block ? textIn(doc, from.block).slice(from.at, to.at) : ''
    const next: Look = {
      version: doc.version,
      block: from.block,
      words,
      text: { ...text, ...nextLook },
      paragraph,
      table: tableAround(doc, { from, to }),
      where: view.flowOf(from.block)?.where ?? 'body',
      section:
        (id === undefined ? undefined : sectionNumberAt(doc, id)) ?? Math.min(known?.section ?? 1, doc.sections.length),
      picture,
      chart: picture !== undefined && isChart(doc, picture),
      chosen,
      canEdit,
      canSay,
    }
    this.#key = key
    return (this.#known = known !== undefined && JSON.stringify(known) === JSON.stringify(next) ? known : next)
  }
  readonly inCells = ({ doc, look }: DocView): readonly string[] =>
    look.table === undefined
      ? []
      : [...cellsIn(doc, look.table)].flatMap((cell) => {
          const id = readBlockId(cell),
            e = id === undefined ? undefined : doc.find(id)
          return e === undefined
            ? []
            : e.children.flatMap((c) =>
                typeof c === 'string' || (c.name !== 'w:p' && c.name !== 'w:tbl')
                  ? []
                  : doc.paragraphsOf(c).flatMap((p) => p.attributes['k'] ?? []),
              )
        })
}
