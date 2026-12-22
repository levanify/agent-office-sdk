import {
  atLeast,
  cardEdits,
  isRefusal,
  refuse,
  type BoardAt,
  type BoardMove,
  type FrameReply,
  type RecordGrid,
  type RecordFilter,
  type RecordGroup,
  type RecordOrder,
  type Recorded,
  type Refusal,
} from '@office/core'
import type { Work, Opened } from './keeper.ts'
import type { ReadPart } from './served-type.ts'

type Binding = NonNullable<FrameReply['binding']>
const denied = () => refuse('not_allowed', 'Choose an accessible record view on a visible Board frame')
const invalid = () => refuse('invalid', 'Choose the linked table, fields and board settings')
function frameAt(board: Opened, place: string) {
  if (board.role === undefined || board.row.gone || board.row.type !== 'board') return undefined
  const part = board.held.file.read({ what: 'object', place, limit: 1, after: undefined, role: board.role })
  if (isRefusal(part)) return undefined
  const item = part.objects?.[0]
  return item?.id === place ? item.frame : undefined
}
function link(work: Work, at: BoardAt, write: boolean) {
  const board = work.file(at.id, 'main', 'source')
  if (isRefusal(board) || board.role === undefined) return denied()
  if (write && (!atLeast(board.role, 'editor') || work.asking.who?.only_reads !== false)) return denied()
  if (board.held.revision !== at.revision)
    return refuse('changed_since', 'Refresh the Board before using its record view')
  const frame = frameAt(board, at.frame)
  if (!frame?.binding || frame.linkState === undefined || frame.linkState === 'hidden') return denied()
  if (write && frame.linkState === 'locked')
    return refuse('locked', 'Unlock this frame and its ancestors before moving a card')
  return frame.binding
}
function columns(binding: Binding) {
  return Array.from(
    new Set([...binding.fields, binding.group, binding.order, ...(binding.measure === null ? [] : [binding.measure])]),
  )
}
function plan(source: Opened, binding: Binding, move: BoardMove['move']) {
  if (source.role === undefined || source.row.gone || source.row.type !== 'records' || source.row.id !== binding.source)
    return denied()
  const recordGrid = {
    columns: columns(binding),
    frozen: 0,
    kanban: { group: binding.group, rank: binding.order, move },
  }
  return source.held.file.read({
    what: 'object',
    place: binding.table,
    role: source.role,
    limit: 1,
    after: undefined,
    recordGrid,
  })
}
function checkColumns(source: Opened, binding: Binding): Refusal | undefined {
  if (source.role === undefined || source.row.gone || source.row.type !== 'records') return denied()
  let after: string | undefined
  do {
    const reply = source.held.file.read({ what: 'object', place: undefined, role: source.role, limit: 500, after })
    if (isRefusal(reply)) return reply
    const header = reply.objects?.find((t) => t.id === binding.table)
    if (header?.fields) {
      const fields = new Map(header.fields.map((field) => [field.id, field]))
      const group = fields.get(binding.group)
      if (
        group?.kind !== 'choice' ||
        group.multiple ||
        fields.get(binding.order)?.kind !== 'decimal' ||
        (binding.measure !== null && fields.get(binding.measure)?.kind !== 'duration') ||
        binding.fields.some((id) => !fields.has(id))
      )
        return invalid()
      return undefined
    }
    after = reply.next
  } while (after !== undefined)
  return invalid()
}
export function validateRecordLinks(work: Work, board: Opened, recorded: Recorded): Refusal | undefined {
  const ids = new Set(
    recorded.touched.flatMap((t) => ('writes' in t && t.writes.endsWith('/binding') ? [t.writes.slice(0, -8)] : [])),
  )
  const targets = []
  for (const id of ids) {
    const frame = frameAt(board, id)
    if (!frame?.binding) continue
    if (frame.linkState === 'hidden') return denied()
    targets.push(frame.binding)
  }
  work.needed(targets.map((b) => ({ artifact: b.source, branch: 'main', how: 'source' })))
  for (const binding of targets) {
    const child = work.file(binding.source, 'main', 'source')
    if (isRefusal(child)) return denied()
    const report = checkColumns(child, binding)
    if (report !== undefined) return report
  }
  return undefined
}
interface Read {
  readonly id: string
  readonly place?: string | undefined
  readonly recordGrid?: RecordGrid | undefined
  readonly recordFilter?: RecordFilter | undefined
  readonly recordOrder?: RecordOrder | undefined
  readonly recordGroup?: RecordGroup | undefined
}
export function boardProjection(work: Work, at: BoardAt, input: Read) {
  const { id, place, recordGrid: grid, recordGroup: group, recordOrder, recordFilter } = input
  const binding = link(work, at, grid?.kanban?.move !== undefined)
  if (isRefusal(binding)) return binding
  if (
    binding.source !== id ||
    binding.table !== place ||
    !grid ||
    grid.columns.length !== binding.fields.length ||
    grid.columns.some((field, i) => binding.fields[i] !== field)
  )
    return invalid()
  if (grid.detail || grid.rules || grid.schedule || grid.dashboard || grid.outline || recordOrder) return invalid()
  const recordGrid = { ...grid, columns: columns(binding) }
  if (grid.kanban) {
    if (group || recordFilter || grid.kanban.group !== binding.group || grid.kanban.rank !== binding.order)
      return invalid()
    return { recordGrid }
  }
  if (
    !group ||
    group.dimensions.length !== 1 ||
    group.dimensions[0] !== binding.group ||
    (group.duration ?? null) !== binding.measure
  )
    return invalid()
  if (recordFilter?.clauses.some((c) => !('field' in c) || !binding.fields.includes(c.field))) return invalid()
  return { recordGrid, recordOrder: [{ field: binding.order, direction: 'asc' }] as const }
}
export function visibleCells(part: Omit<ReadPart, 'marks'>, fields: readonly string[]) {
  if (!part.objects) return part
  const objects = part.objects.map((item) => {
    if (!item.record) return item
    const cells = item.record.cells.filter((c) => fields.includes(c.field))
    return { ...item, text: cells.map((c) => c.display ?? '').join('\t'), record: { ...item.record, cells } }
  })
  return { ...part, objects }
}
export function verifyCardMove(
  work: Work,
  source: Opened,
  at: BoardMove,
  edits: readonly unknown[],
): Refusal | undefined {
  const binding = link(work, at, true)
  if (isRefusal(binding)) return binding
  const result = plan(source, binding, at.move)
  if (isRefusal(result)) return result
  const current = result.recordBoard?.edits
  const said = cardEdits.safeParse(edits)
  if (
    !current ||
    !said.success ||
    current.length !== said.data.length ||
    current.some((step, i) => {
      const input = said.data[i]
      return (
        !input ||
        input.table !== step.table ||
        input.record !== step.record ||
        input.field !== step.field ||
        input.display !== step.display ||
        Object.keys(input).length !== 5
      )
    })
  )
    return invalid()
  return undefined
}
