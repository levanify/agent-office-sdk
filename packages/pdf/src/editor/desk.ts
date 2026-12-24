import type { Family } from '../model/page-content.ts'
import type { Host } from './kept.ts'
import type { LetterRange } from './letter-range.ts'
import type { Block, PageReads, Sheet } from './page-reads.ts'
import type { PageView } from './page-view.ts'

export type Mode = 'select' | 'edit' | 'text' | 'draw'
export interface TextDraft {
  readonly page: number
  readonly revision: number
  readonly line?: Block
  readonly text: string
  readonly font?: Family | undefined
  readonly size: number
  readonly color: string
  readonly bold: boolean
  readonly italic: boolean
  readonly align: 'left' | 'center' | 'right'
  readonly x: number
  readonly y: number
  readonly width: number
}
export interface Point {
  readonly x: number
  readonly y: number
}
export interface PathPoint extends Point {
  readonly pressure: number
}
export interface Pen {
  readonly id?: string | undefined
  readonly page?: number | undefined
  readonly color: string
  readonly width: number
  readonly paths: readonly (readonly PathPoint[])[]
}
export type Chosen =
  | { readonly kind: 'letters'; readonly page: number; readonly range: LetterRange }
  | { readonly kind: 'mark'; readonly page: number; readonly id: string; readonly at: Point }
  | { readonly kind: 'picture'; readonly page: number; readonly at: Point }
  | { readonly kind: 'web'; readonly page: number; readonly address: string; readonly at: Point }
export interface Desk {
  readonly host: Host
  readonly reads: PageReads
  readonly view: PageView
  readonly mode: Mode
  readonly count: number
  readonly isOrdinary: boolean
  readonly sheets: readonly Sheet[]
  readonly chosen: Chosen | undefined
  readonly draft: TextDraft | undefined
  readonly settling: TextDraft | undefined
  readonly pen: Pen
  readonly markColor: string
  readonly choose: (chosen: Chosen | undefined) => void
  readonly write: (draft: TextDraft | undefined) => void
  readonly finish: (next?: TextDraft) => boolean
  readonly draw: (pen: Pen) => void
  readonly choosing: (mode: Mode) => void
  readonly setMarkColor: (color: string) => void
  readonly report: (problem: string | undefined) => void
}

export interface Step {
  readonly edit: string
  readonly [field: string]: unknown
}
export function send({ host, report }: Pick<Desk, 'host' | 'report'>, says: string, steps: readonly Step[]): boolean {
  const { revision, connected, waiting } = host.view()
  if (!connected || waiting > 0) {
    report('Wait until the last change is saved, then try again.')
    return false
  }
  const problem = host.edit(
    steps.map((step) => ({ ...step })),
    says,
    revision,
  )
  report(problem?.refusal.message)
  return problem === undefined
}
export const canEdit = ({ host }: Pick<Desk, 'host'>, name: string): boolean => {
  const { role } = host.view()
  return (role === 'editor' || role === 'owner') && host.canDo?.(name) === true
}

function lineNow({ reads, host }: Pick<Desk, 'reads' | 'host'>, page: number, line: Block): Block | undefined {
  const { revision, value } = reads.contents.read(String(page))
  if (revision !== host.view().revision) return undefined
  const isSame = ({ text, box }: Block): boolean =>
    text === line.text && Math.abs(box.x - line.box.x) < 1 && Math.abs(box.y - line.box.y) < 1
  return value?.lines.find(isSame)
}

function changesOf({ text, font, size, color, bold, italic, align, x, y, width }: TextDraft, line: Block) {
  return {
    ...(text === line.text ? {} : { text }),
    ...(font === undefined ? {} : { font }),
    ...(size === line.size ? {} : { size }),
    ...(color === line.color ? {} : { color }),
    ...(bold === line.bold ? {} : { bold }),
    ...(italic === line.italic ? {} : { italic }),
    ...(x === line.box.x ? {} : { x }),
    ...(y === line.box.y ? {} : { y }),
    ...(line.rows.length === 1 || width === line.box.width ? {} : { width }),
    ...(line.rows.length === 1 || align === line.align ? {} : { align }),
  }
}

export const wraps = ({ line }: TextDraft): boolean => line === undefined || line.rows.length > 1

export function hasChanges(draft: TextDraft): boolean {
  return draft.line === undefined ? draft.text.trim() !== '' : Object.keys(changesOf(draft, draft.line)).length > 0
}

export function sendDraft(desk: Pick<Desk, 'host' | 'report' | 'reads'>, draft: TextDraft): boolean {
  const { page, line, text, font, size, color, bold, italic, align, x, y, width } = draft
  const { revision } = desk.host.view()
  if (line === undefined) {
    const look = { size, color, bold, italic, align, ...(font === undefined ? {} : { font }) }
    return send(desk, 'Add text to a PDF', [{ edit: 'addPageText', revision, page, x, y, width, text, ...look }])
  }
  const now = lineNow(desk, page, line)
  if (now === undefined) {
    desk.report('This page is still loading the last change. Try again in a moment.')
    return false
  }
  const changes = changesOf(draft, line)
  const isMoveOnly = Object.keys(changes).every((name) => name === 'x' || name === 'y' || name === 'color')
  const step =
    now.rows.length === 1
      ? { lines: [{ id: now.id, ...changes }] }
      : isMoveOnly
        ? {
            lines: now.rows.map(({ id, box }) => ({
              id,
              color,
              x: box.x + x - line.box.x,
              y: box.y + y - line.box.y,
            })),
          }
        : { paragraphs: [{ lines: now.rows.map(({ id }) => id), ...changes }] }
  return send(desk, 'Change text in a PDF', [{ edit: 'editPageText', revision, page, ...step }])
}

export const draftOf = (page: number, revision: number, line: Block): TextDraft => ({
  page,
  revision,
  line,
  text: line.text,
  size: line.size,
  color: line.color,
  bold: line.bold,
  italic: line.italic,
  align: line.align,
  x: line.box.x,
  y: line.box.y,
  width: line.box.width,
})
