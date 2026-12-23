import type { Presenting } from './session.ts'
import { actions, isRefusal, refuse, type Refusal, type Role } from '@office/core'
import { needs, notThere } from '../access/roles.ts'
import type { About, Work } from '../artifacts/keeper.ts'
import { asOfToday } from '../artifacts/save.ts'
import { dependentsSaid, everyDependent } from '../artifacts/linked-numbers.ts'
import { approval } from '../store/approval.ts'
import { freshKey } from '../store/together/transaction.ts'
import type { Marks } from '../store/look.ts'
import { addressedBy, addressToApprove } from './address.ts'
import { readDraft } from './draft-reading.ts'
import { authorOf } from './edit.ts'
import { editListing, operationsOf } from './edit-listing.ts'
import { readFolder } from './folder-reading.ts'
import { carry, type Answer, type Call, type Carried } from './handler.ts'
import { authorHistory } from './author-history.ts'
import { history } from './past.ts'
import { branchOf } from './which-draft.ts'
import { comparison, now, picture, readingOf, view, type Input, type Found } from './file-reading.ts'

async function dependentFiles(work: Work, about: About, { after, limit }: Input): Promise<Found | Refusal> {
  const from = Number(after ?? 0),
    opened =
      about.draft === undefined
        ? work.file(about.row.id, 'main')
        : refuse('unsupported', 'Nothing is linked to a draft. Ask this of the file itself')
  if (!Number.isSafeInteger(from)) return refuse('invalid', 'Send "after" as the last reply gave it')
  if (isRefusal(opened)) return opened
  const all = await everyDependent(work, [opened.held])
  return {
    revision: opened.held.revision,
    body: { ...dependentsSaid(all, from, limit), ...(all.length > from + limit ? { next: String(from + limit) } : {}) },
  }
}
async function approvalState(work: Work, call: Call, id: string): Promise<Answer | Refusal> {
  const its = await work.tx.one(approval.one, { id })
  return its === undefined
    ? notThere()
    : {
        body: {
          id,
          type: 'document',
          what: 'approval',
          revision: 0,
          approval: its.state,
          ...(its.state === 'waiting' ? { approvalUrl: addressToApprove(call.desk.origin, id) } : {}),
        },
      }
}
async function found(
  work: Work,
  call: Call,
  about: About,
  role: Role,
  input: Input,
  presenting: Presenting,
): Promise<Found | Refusal> {
  const here = (body: Answer['body'] | Refusal): Found | Refusal =>
    isRefusal(body) ? body : { revision: now(about), body }
  switch (input.what) {
    case 'items':
      return refuse('invalid', 'This is a file. Only a workspace or a folder has items')
    case 'approval':
      return refuse('invalid', 'Name the ID of the approval')
    case 'draft':
      return here(await readDraft(work, call, about, input))
    case 'presentation': {
      if (about.draft !== undefined || input.revision !== undefined || about.row.gone)
        return refuse('invalid', 'Choose the current deck')
      const screen = needs(role, 'editor') ?? presenting(call, input.id, input.place)
      return isRefusal(screen) ? screen : { revision: now(about), body: { presentation: screen }, isOnlyALook: true }
    }
    case 'capabilities':
      return here(
        operationsOf(
          about.type,
          role,
          call.who.only_reads || about.row.gone,
          about.draft !== undefined,
          input.place,
          input.after,
          input.limit,
        ),
      )
    case 'edits': {
      const listed = editListing(about.type, input.place)
      return isRefusal(listed)
        ? listed
        : here({ ...listed, capabilities: { ...about.type.capabilities, endings: about.type.endings } })
    }
    case 'history': {
      const denied = needs(role, 'editor')
      if (denied) return denied
      return input.place === undefined
        ? here(await history(work, about, input))
        : authorHistory(work, about, input, input.place)
    }
    case 'comparison':
      return comparison(work, about, input)
    case 'dependents':
      return dependentFiles(work, about, input)
    case 'view':
      return view(work, call, about, role, input)
    case 'picture':
      return picture(work, call, about, role, input)
    case 'comments':
      return needs(role, 'commenter') ?? readingOf(work, call, about, input, input.what)
    case 'object':
    case 'content':
    case 'outline':
    case 'trace':
      return readingOf(work, call, about, input, input.what)
  }
}
const readsNow: ReadonlySet<Input['what']> = new Set<Input['what']>([
  'content',
  'object',
  'outline',
  'comments',
  'trace',
])
function fromAddress(origin: string, input: Input): Input {
  const at = addressedBy(origin, input.id)
  return at === undefined
    ? input
    : { ...input, ...at, what: at.draft === undefined || input.what !== 'outline' ? input.what : 'draft' }
}
interface Continuation {
  readonly scope: string
  readonly after: string
  readonly expires: number
}
const traceMemory = 16 * 1024 * 1024
function continuations() {
  const memory = new Map<string, Continuation>()
  function cursor(token: string | undefined, scope: string): string | Refusal | undefined {
    if (token === undefined) return undefined
    const prior = memory.get(token)
    if (prior === undefined || prior.scope !== scope || prior.expires <= Date.now())
      return refuse('changed_since', 'This list changed or expired. Read it again from the beginning')
    return prior.after
  }
  function continuing(scope: string, input: Answer['body'], marks: Marks = []): Answer | Refusal {
    const { next, ...body } = input,
      trace = body['what'] === 'trace'
    if (typeof next !== 'string') return { body: trace ? { ...body, complete: true } : body, marks }
    if (next.length > traceMemory)
      return refuse('too_large', 'The trace is too large to continue. Trace a smaller area')
    const token = freshKey('trace'),
      time = Date.now()
    let held = next.length
    for (const [key, entry] of memory) {
      if (entry.expires <= time) memory.delete(key)
      else held += entry.after.length
    }
    for (const [key, entry] of memory) {
      if (held <= traceMemory && memory.size < 500) break
      held -= entry.after.length
      memory.delete(key)
    }
    memory.set(token, { scope, after: next, expires: time + 300_000 })
    return {
      body: { ...body, ...(trace ? { complete: false, stopped: body['stopped'] ?? 'page_limit' } : {}), next: token },
      marks,
    }
  }
  return { cursor, continuing }
}
export const fetch = (presenting: Presenting, { cursor, continuing } = continuations()): Carried =>
  carry(actions.fetch, {
    wants: (input: Input, isOpen) =>
      input.revision === undefined && readsNow.has(input.what) && isOpen(input.id, input.draft ?? 'main')
        ? [{ artifact: input.id, branch: input.draft ?? 'main', how: 'look' as const }]
        : [],
    run: async (work, call, asked: Input) => {
      const input = fromAddress(call.desk.origin, asked)
      if (
        input.boardAt !== undefined &&
        (input.recordGrid === undefined || input.draft !== undefined || input.revision !== undefined)
      )
        return refuse('invalid', 'Use a live Records object grid from a Board')
      const records =
        input.recordOrder !== undefined ||
        input.recordGrid !== undefined ||
        input.recordFilter !== undefined ||
        input.recordGroup !== undefined
      if (records && (input.what !== 'object' || input.place === undefined || !input.id.startsWith('a_')))
        return refuse('invalid', 'Read, sort, group or filter a grid using the table ID as place')
      if (
        input.filterView !== undefined &&
        (input.what !== 'object' ||
          input.find !== undefined ||
          input.duplicates !== undefined ||
          input.split !== undefined ||
          input.place === undefined)
      )
        return refuse('invalid', 'Use a private view on a single spreadsheet object range')
      if (
        input.duplicates !== undefined &&
        (input.what !== 'object' || input.find !== undefined || input.split !== undefined || input.place === undefined)
      )
        return refuse('invalid', 'Preview duplicates with an object read on one range without find or split')
      if (
        input.split !== undefined &&
        (input.what !== 'object' || input.find !== undefined || input.place === undefined)
      )
        return refuse('invalid', 'Preview a split with an object read on one column without find')
      if (input.find !== undefined && input.what !== 'object')
        return refuse('invalid', 'Use find with a spreadsheet object read')
      if (input.categories !== undefined && input.comparedWith === undefined)
        return refuse('invalid', 'Choose categories for a comparison with another document, named in comparedWith')
      if (
        input.comparedWith !== undefined &&
        (input.what !== 'comparison' ||
          input.since !== undefined ||
          input.revision !== undefined ||
          input.draft !== undefined ||
          !input.id.startsWith('a_'))
      )
        return refuse('invalid', 'Compare the current versions of two documents, without since, revision or draft')
      if (input.what === 'capabilities') {
        if (
          input.revision !== undefined ||
          input.since !== undefined ||
          input.only !== undefined ||
          input.places !== undefined
        )
          return refuse(
            'invalid',
            'Capabilities describe current access. Supply a file ID or installed kind and optionally one operation in place',
          )
        const installed = work.world.types.get(input.id)
        if (installed !== undefined) {
          if (input.draft !== undefined) return refuse('invalid', 'Use a file ID to inspect a draft')
          const scope = JSON.stringify([
            input.what,
            call.who.organisation_id,
            call.who.session_id,
            call.who.person_id,
            input.id,
            input.place,
          ])
          const after = cursor(input.after, scope)
          if (isRefusal(after)) return after
          const page = operationsOf(installed, undefined, call.who.only_reads, false, input.place, after, input.limit)
          return isRefusal(page)
            ? page
            : continuing(scope, { id: input.id, type: installed.name, what: input.what, revision: 0, ...page })
        }
        if (!input.id.startsWith('a_'))
          return refuse('unsupported', 'Choose an installed file kind or an accessible file ID')
      }
      if (input.id.startsWith('p_')) return approvalState(work, call, input.id)
      if (input.id.startsWith('w_') || input.id.startsWith('f_')) return readFolder(work, call, input)
      const branch = await branchOf(work, input)
      if (isRefusal(branch)) return branch
      const about = await (input.revision === undefined
        ? asOfToday(work, input.id, branch, authorOf(call))
        : work.about(input.id, branch))
      if (isRefusal(about)) return about
      const { role, row } = about
      if (role === undefined || (row.gone && role !== 'owner')) return notThere()
      if (input.boardAt !== undefined && row.gone) return notThere()
      if (records && row.type !== 'records')
        return refuse('invalid', 'Read, sort, group or filter a grid in a records file')
      if (
        (input.find !== undefined ||
          input.split !== undefined ||
          input.duplicates !== undefined ||
          input.filterView !== undefined) &&
        row.type !== 'spreadsheet'
      )
        return refuse('invalid', 'Choose a spreadsheet for cell search')
      if (
        (input.what === 'history' && input.place !== undefined) ||
        input.what === 'trace' ||
        input.what === 'capabilities' ||
        input.what === 'object' ||
        (row.type === 'document' && input.what === 'outline')
      ) {
        const scope = JSON.stringify([
          input.what,
          call.who.organisation_id,
          call.who.session_id,
          call.who.person_id,
          role,
          input.id,
          branch,
          input.revision ?? now(about),
          input.place,
          input.since,
          input.only,
          input.find,
          input.split,
          input.duplicates,
          input.filterView,
          input.recordOrder,
          input.recordGrid,
          input.boardAt,
          input.recordFilter,
          input.recordGroup,
        ])
        const after = cursor(input.after, scope)
        if (isRefusal(after)) return after
        const answer = await found(work, call, about, role, { ...input, after }, presenting)
        if (isRefusal(answer)) return answer
        return continuing(
          scope,
          { id: row.id, type: row.type, what: input.what, title: row.title, revision: answer.revision, ...answer.body },
          answer.marks,
        )
      }
      const answer = await found(work, call, about, role, input, presenting)
      return isRefusal(answer)
        ? answer
        : {
            body: {
              id: row.id,
              type: row.type,
              what: input.what,
              title: row.title,
              revision: answer.revision,
              ...answer.body,
            },
            marks: answer.marks ?? [],
            ...(answer.isOnlyALook === true ? { isOnlyALook: true } : {}),
          }
    },
  })
