import { Clock, DateTime, Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, refuse, type actions, type Refusal } from '@office/core'
import { needs, notThere } from '../access/roles.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import { sheetFilterView, type FilterState } from '../store/sheet-filter-view.ts'
import { freshKey } from '../store/together/transaction.ts'
import type { Answer, Did } from './handler.ts'

type Command = Extract<(typeof actions.session.input.Type)['command'], { readonly action: 'spreadsheet.filterView' }>
const lifetime = 20 * 60 * 1000
const stale = () => refuse('changed_since', 'Inspect the current filter views and workbook revision')
const unavailable = () => refuse('not_allowed', 'Inspect your own saved filter views in this workbook')
function change(
  held: Opened['held'],
  role: NonNullable<Opened['role']>,
  state: FilterState,
  command: Exclude<Command, { readonly step: 'inspect' }>,
  now: number,
): FilterState | Refusal {
  if (state.until <= now || state.session !== command.session) return unavailable()
  if (state.sequence !== command.sequence || held.revision !== command.revision) return stale()
  const next = { session: state.session, sequence: state.sequence + 1, until: now + lifetime }
  const { views } = state
  if (command.step === 'save') {
    const { place, view, replace } = command
    const target = held.file.placeOf(place)
    if (target === undefined) return refuse('invalid', 'Choose a range with its headings or a table')
    const address = held.file.selectionAddress(target)
    if (address === undefined) return refuse('not_allowed', 'Select an accessible range with its headings')
    const other = views.filter((item) => item.view.name !== view.name)
    if (replace === true && other.length === views.length) return stale()
    if (other.length !== views.length && replace !== true)
      return refuse('invalid', 'Choose a different name or confirm replacement')
    const updated = [...other, { target, view }]
    if (updated.length > 24 || JSON.stringify(updated).length > 16000)
      return refuse('invalid', 'Save up to 24 views with at most 16,000 characters in total')
    const valid = held.file.read({ role, what: 'object', place: address, filterView: view, limit: 1, after: undefined })
    if (isRefusal(valid)) return valid
    return { ...next, views: updated, undo: views }
  }
  if (command.step === 'remove') {
    const left = views.filter((item) => item.view.name !== command.name)
    if (left.length === views.length) return refuse('invalid', 'Choose one of your saved views')
    return { ...next, views: left, undo: views }
  }
  const undo = command.step === 'undo'
  const restore = undo ? state.undo : state.redo
  if (restore === undefined) return refuse('invalid', 'No private change in that direction')
  return { ...next, views: restore, ...(undo ? { redo: views } : { undo: views }) }
}

export const sheetFilters = Effect.fn('sheetFilters')(function* (
  work: Work,
  id: string,
  command: Command,
  did?: Did,
): Effect.fn.Return<Answer | Refusal, Trouble> {
  const file = yield* work.file(id, 'main', 'save')
  if (isRefusal(file)) return file
  const no = needs(file.role, 'editor')
  if (no !== undefined) return no
  if (file.row.gone || file.role === undefined) return notThere()
  if (file.type.name !== 'spreadsheet') return refuse('unsupported', 'Choose a spreadsheet for personal filters')
  const now = yield* Clock.currentTimeMillis
  const fresh = (views: FilterState['views']): FilterState => ({
    session: freshKey('filters'),
    sequence: 1,
    until: now + lifetime,
    views,
  })
  if (did === undefined && command.step === 'inspect')
    yield* work.tx.tell(sheetFilterView.start, { id, state: JSON.stringify(fresh([])) })
  const existing = yield* work.tx.one(sheetFilterView.lock, { id })
  if (existing === undefined) return unavailable()
  const prior = existing.state
  let state = prior
  if (did !== undefined) {
    if (prior.until <= now || did['session'] !== prior.session) return unavailable()
    if (did['sequence'] !== prior.sequence) return stale()
  } else if (command.step === 'inspect') {
    if (prior.until <= now) state = fresh(prior.views)
  } else {
    const changed = change(file.held, file.role, prior, command, now)
    if (isRefusal(changed)) return changed
    state = changed
  }
  if (state !== prior) yield* work.tx.tell(sheetFilterView.change, { id, state: JSON.stringify(state) })
  const { session, sequence, until, undo, redo } = state
  const views = state.views.map(({ target, view }) => {
    const place = file.held.file.selectionAddress(target)
    return place === undefined ? { view } : { place, view }
  })
  return {
    body: {
      id,
      session,
      sequence,
      expires: DateTime.formatIso(DateTime.makeUnsafe(until)),
      status: 'active',
      screen: {
        action: command.action,
        revision: file.held.revision,
        views,
        canUndo: undo !== undefined,
        canRedo: redo !== undefined,
      },
    },
    did: { session, sequence, rests: [{ id, role: 'editor' }] },
  }
})
