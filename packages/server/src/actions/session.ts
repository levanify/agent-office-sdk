import { Clock, DateTime, Effect } from 'effect'
import { sheetFilters } from './sheet-filters.ts'
import { pdfSessions } from './pdf-sessions.ts'
import { foldSessions } from './fold-sessions.ts'
import { actions, isRefusal, refuse, type Refusal } from '@office/core'
import { Leases } from '../access/leases.ts'
import { needs, notThere } from '../access/roles.ts'
import { freshKey } from '../store/together/transaction.ts'
import { isSelection, type SharedSelections } from '../live/shared-selections.ts'
import { answered, doneBefore, carry, type Answer, type Call, type Carried } from './handler.ts'

type Command = (typeof actions.session.input.Type)['command']
interface Show {
  readonly host: string
  readonly session: string
  readonly sequence: number
  readonly until: number
  readonly screen: Extract<Command, { readonly action: 'start' }>['screen']
  readonly pending?: Extract<Command, { readonly action: 'send' }>['control']
  readonly rejected?: boolean
}
const unavailable = () =>
  refuse('not_allowed', 'Start Presenter view in the deck and allow control by your connected agents')
const stale = () => refuse('changed_since', 'Inspect the current presentation again before sending a command')
const lease = 30_000

export type Presenting = (call: Call, id: string, expected: string | undefined) => Answer['body'] | Refusal
const keyOf = ({ who }: Call, id: string): string => JSON.stringify([who.organisation_id, who.person_id, id])
const summary = (show: Show, status: 'active' | 'waiting' | 'closed' | 'rejected', live = false): Answer['body'] => ({
  status,
  session: show.session,
  sequence: show.sequence,
  screen: show.screen,
  expires: DateTime.formatIso(DateTime.makeUnsafe(show.until)),
  ...(show.pending === undefined || status !== 'waiting'
    ? {}
    : { pending: live ? show.pending : { action: show.pending.action } }),
})
export function session(selections: SharedSelections): { readonly control: Carried; readonly presenting: Presenting } {
  const navigate = pdfSessions(),
    fold = foldSessions()
  const shows = new Leases<Show>()
  const presenting: Presenting = (call, id, expected) => {
    const prior = shows.at(keyOf(call, id), DateTime.nowUnsafe().epochMilliseconds)
    if (prior === undefined || call.who.only_reads) return unavailable()
    if (expected !== undefined && prior.session !== expected) return stale()
    return summary(
      prior,
      prior.pending !== undefined ? 'waiting' : prior.rejected === true ? 'rejected' : 'active',
      true,
    )
  }
  const control = carry(actions.session, {
    again: (work, call, { id, command }, did) =>
      Effect.gen(function* () {
        if (command.action === 'spreadsheet.filterView') return yield* sheetFilters(work, id, command, did)
        if (!isSelection(command)) return doneBefore(did)
        const opened = yield* work.file(id, 'main', 'save')
        if (isRefusal(opened)) return opened
        const no = needs(opened.role, 'editor')
        if (no !== undefined || opened.row.gone) return no ?? notThere()
        const body = selections.repeat(opened, call)
        return isRefusal(body) ? body : { body }
      }),
    wants: ({ id }) => [{ artifact: id, branch: 'main', how: 'save' }],
    run: (work, call, { id, command }) =>
      Effect.gen(function* () {
        const about = yield* work.about(id, 'main')
        if (isRefusal(about)) return about
        const no = needs(about.role, 'editor')
        if (no !== undefined) return no
        if (about.row.gone) return notThere()
        if (command.action === 'spreadsheet.filterView') return yield* sheetFilters(work, id, command)
        if (command.action === 'document.collapse') return yield* fold(work, call, id, command)
        if (command.action === 'pdf.navigate') return yield* navigate(work, call, id, command)
        if (isSelection(command)) {
          if (about.type.name !== 'spreadsheet' && about.type.name !== 'document' && about.type.name !== 'deck')
            return refuse('unsupported', 'Open a spreadsheet, a document or a deck to share a selection')
          const opened = yield* work.file(id, 'main', 'save')
          if (isRefusal(opened)) return opened
          const body = selections.change(work, opened, call, command)
          return isRefusal(body) ? body : { body, did: { rests: [{ id, role: 'editor' }] } }
        }
        if (about.type.name !== 'deck') return refuse('unsupported', 'Select a deck to control its presentation')
        const { session_id } = call.who,
          key = keyOf(call, id)
        const now = yield* Clock.currentTimeMillis
        const prior = shows.at(key, now),
          host = call.via === 'web' && prior?.host === session_id
        const result = (show: Show, status: 'active' | 'waiting' | 'closed' | 'rejected') =>
          answered({ id, ...summary(show, status) }, [{ id, role: 'editor' }])
        if (command.action === 'start') {
          if (call.via !== 'web') return unavailable()
          if (prior !== undefined || !shows.hasRoomFor(call.who))
            return refuse('again', 'Close the previous show or wait for it to expire')
          const started = {
            host: session_id,
            session: freshKey('show'),
            sequence: 1,
            until: now + lease,
            screen: command.screen,
          }
          work.later(() => {
            shows.set(key, call.who, started)
          })
          return result(started, 'active')
        }
        if (prior === undefined) return unavailable()
        if (command.action === 'inspect')
          return result(
            prior,
            prior.pending !== undefined ? 'waiting' : prior.rejected === true ? 'rejected' : 'active',
          )
        if (prior.session !== command.session) return stale()
        if (command.action === 'close') {
          if (!host) return unavailable()
          work.later(() => {
            shows.end(key)
          })
          return result({ ...prior, sequence: prior.sequence + 1, until: now }, 'closed')
        }
        if (command.sequence !== prior.sequence) return stale()
        if (command.action === 'send') {
          if (prior.pending !== undefined) return stale()
          const sent = { ...prior, sequence: prior.sequence + 1, pending: command.control }
          work.later(() => {
            shows.set(key, call.who, sent)
          })
          return result(sent, 'waiting')
        }
        if (!host) return unavailable()
        const reported = {
          host: prior.host,
          session: prior.session,
          sequence: prior.sequence + 1,
          until: now + lease,
          screen: command.screen,
          rejected: command.rejected === true,
        }
        work.later(() => {
          shows.set(key, call.who, reported)
        })
        return result(reported, reported.rejected ? 'rejected' : 'active')
      }),
  })
  return { control, presenting }
}
