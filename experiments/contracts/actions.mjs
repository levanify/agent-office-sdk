// A first draft of what we would promise: the 13 actions, as an agent, an application or our own editors see them.
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { modules } from '../core-types/compiler.mjs'
export const { z } = await import(pathToFileURL(join(modules, 'zod/index.js')).href)

// What customers send is closed, so a misspelled field is refused instead of ignored.
// What we send is open, so a field we add later does not break a client that saved the old description.
export const input = (shape) => z.strictObject(shape)
export const reply = (shape) => z.looseObject(shape)
/** A word we send that may get new values later. A fixed list would make a client with the old description refuse the new word, so the type is text, and the words are listed beside it. */
const mayGrow = (words) => z.string().meta({ 'x-known': words, description: `One of ${words.join(', ')}, or a word we add later` })

const id = z.string().describe('An ID we gave you. Do not take it apart'), changeId = z.string().max(100).describe('Your own ID for this call. Sending it again does nothing twice')
/** Says which fields come with each known word: `a` is always there, `a|b` is one of them, and `a?` may be there. A field that is named for one word never comes with another, unless it is named there too.
 *  A fixed choice of forms would be closed to new words, so this stands beside the fields. Our server checks every reply against the strict form of it (`strict` in compare.mjs). */
const forms = (by, list) => ({ 'x-forms': { by, forms: list } })
// The server makes it at the first call and puts it in every reply. Reads carry it too, so we know what an edit was based on.
const request = id.describe('Our ID of the work that this call belongs to. Every reply has it. Send it with everything you do for one request of the person')
/** What an edit was written from. It never changes, so an edit that arrives late is still judged by what its author had seen. */
const seen = z.string().describe('What you have been shown up to this reply. Send it with your next call')
const had = z.array(z.string()).min(1).describe('The "seen" of the last reply you have. Name several if you read several things at the same time')
const page = { after: z.string().optional().describe('Where the last page ended'), limit: z.int().min(1).max(100).default(50) }
const types = ['spreadsheet', 'deck', 'document', 'folder'], type = mayGrow([...types, 'workspace'])
const status = mayGrow(['done', 'waiting_for_approval']), next = z.string().optional()
const taken = { change: id.optional().describe('Our ID of this change. Give it to undo') }
const outcome = { done: ['change'], waiting_for_approval: ['approvalUrl'] }
const answered = reply({ status, revision: z.int().optional(), approvalUrl: z.string().optional(), ...taken }).meta(forms('status', outcome))
const common = ['invalid', 'not_found', 'too_many_requests', 'request_closed'], saving = [...common, 'no_access', 'out_of_date', 'locked', 'same_id_other_request']

// ---- What is inside a file, and the edits. The tool description of `edit` stays short, and agents look the edits up. The contract holds all of them.
const plain = z.union([z.string(), z.number(), z.boolean(), z.null()])
/** `value` is there only when it can be used. An old number has another name, so nobody takes it for a current one by mistake. */
const cell = reply({ state: mayGrow(['typed', 'calculated', 'saved', 'may_be_old', 'out_of_date', 'missing']), value: plain.optional(), lastKnown: plain.optional(), asOf: z.iso.date().optional(), error: z.string().optional(), formula: z.string().optional() })
  .meta(forms('state', { typed: ['value|error'], calculated: ['value|error'], saved: ['value|error'], may_be_old: ['lastKnown'], out_of_date: ['lastKnown'], missing: [] }))
const at = z.string().describe('Such as Revenue!C12, or an ID')
/** Text that begins with = is a formula. The other forms say exactly what is meant. */
const write = z.union([plain, input({ kind: z.literal('text'), text: z.string() }), input({ kind: z.literal('date'), date: z.iso.date() }), input({ kind: z.literal('time'), time: z.iso.time() }), input({ kind: z.literal('dateTime'), dateTime: z.iso.datetime({ local: true }).describe('In the time zone of the file') }), input({ kind: z.literal('skip') })])
/** 6 of the 116, one of each shape. A later edit of the same batch can use what an earlier one made, by the name in `as`. */
export const edits = [
  input({ edit: z.literal('setCells'), at, values: z.array(z.array(write)).min(1) }),
  input({ edit: z.literal('insertRows'), before: at, values: z.array(z.array(write)).min(1), as: z.string().max(40).optional() }),
  input({ edit: z.literal('setNumberFormat'), at, format: z.string() }),
  input({ edit: z.literal('setText'), at, text: z.string() }),
  input({ edit: z.literal('moveItems'), items: z.array(id).min(1), into: id.optional() }),
  input({ edit: z.literal('addComment'), at, text: z.string() }),
]
const editRoles = { setCells: 'editor', insertRows: 'editor', setNumberFormat: 'editor', setText: 'editor', moveItems: 'editor', addComment: 'commenter' }
const change = z.union([
  input({ kind: z.literal('give'), to: z.string(), role: z.enum(['viewer', 'commenter', 'editor', 'owner']) }),
  input({ kind: z.literal('remove'), from: z.string() }),
  input({ kind: z.literal('restrict'), on: z.boolean() }),
  input({ kind: z.literal('move'), to: id }),
])

/** `role` is enough to call it. `roles` says what each edit, each part of a file, or an older version needs beyond that. */
const action = (kind, role, does, takes, gives, errors, { order, roles, needsRequest } = {}) => ({ kind, role, does, input: takes.extend({ request: needsRequest ? request : request.optional(), seen: needsRequest ? had : had.optional() }), reply: gives.extend({ request, seen }).meta(gives.meta() ?? {}), errors, ...(order && { order }), ...(roles && { roles }) })
export const actions = {
  search: action('reads', 'viewer', 'Find places across everything you may see', input({ query: z.string().optional(), where: id.optional(), type: z.enum(types).optional(), ...page }), reply({ results: z.array(reply({ id, type, title: z.string(), place: z.string().optional(), text: z.string().optional() })), next }), common, { order: 'best match first' }),
  // Each kind of content has a field of its own, so a new kind is a new field, and nothing changes its meaning.
  fetch: action('reads', 'viewer', 'Read a file, part of one, or a folder', input({ id, what: z.enum(['outline', 'content', 'picture', 'comments', 'history', 'comparison', 'trace', 'edits', 'items', 'draft', 'approval']).default('outline'), place: z.string().optional(), draft: id.optional(), revision: z.int().optional(), since: z.int().optional().describe('Everything after this revision'), ...page }),
    reply({ id, type, what: mayGrow(['outline', 'content', 'picture', 'comments', 'history', 'comparison', 'trace', 'edits', 'items', 'draft', 'approval']), revision: z.int(), next, outline: z.array(reply({ place: z.string(), title: z.string() })).optional(), cells: z.array(z.array(cell)).optional(), text: z.array(reply({ place: z.string(), text: z.string() })).optional(), picture: z.string().optional(), items: z.array(reply({ id, type, title: z.string() })).optional(),
      comments: z.array(reply({ id, place: z.string(), by: z.string(), text: z.string(), open: z.boolean() })).optional(), changes: z.array(reply({ id, revision: z.int(), by: z.string(), at: z.iso.datetime() })).optional(), differences: z.array(reply({ place: z.string(), before: cell.optional(), after: cell.optional() })).optional(), sources: z.array(reply({ place: z.string(), id: id.optional(), from: z.string(), state: mayGrow(['current', 'changed', 'gone', 'not_visible_to_you']) })).optional(),
      edits: z.array(reply({ name: z.string(), does: z.string(), takes: z.string().optional().describe('What it takes, as JSON Schema') })).optional(), clashes: z.array(reply({ item: id, place: z.string(), main: cell.optional(), draft: cell.optional(), suggests: z.string().optional() })).optional(), approval: mayGrow(['waiting', 'approved', 'declined', 'expired', 'withdrawn']).optional(), approvalUrl: z.string().optional() })
      .meta(forms('what', { outline: ['outline'], content: ['cells|text'], picture: ['picture'], comments: ['comments'], history: ['changes'], comparison: ['differences'], trace: ['sources'], edits: ['edits'], items: ['items'], draft: ['clashes'], approval: ['approval', 'approvalUrl?'] })),
    [...common, 'no_access'], { order: 'as it stands in the file', roles: { 'older version': 'editor', outline: 'viewer', content: 'viewer', picture: 'viewer', comments: 'commenter', history: 'editor', comparison: 'editor', trace: 'viewer', edits: 'viewer', items: 'viewer', draft: 'editor', approval: 'viewer' } }),
  download: action('reads', 'viewer', 'Get a link to the Office file, a PDF, a picture or a CSV', input({ id, format: z.enum(['office', 'pdf', 'png', 'csv']), numbersOnly: z.boolean().default(false), revision: z.int().optional(), ...page }),
    reply({ status: mayGrow(['ready', 'waiting_for_approval']), url: z.string().optional(), expires: z.iso.datetime().optional(), approvalUrl: z.string().optional(), copy: mayGrow(['full', 'clean', 'numbers']), revision: z.int(), notCurrent: z.array(reply({ place: z.string(), state: mayGrow(['may_be_old', 'out_of_date', 'missing']), lastKnown: plain.optional() })).describe('Numbers in it that are old or missing'), next }).meta(forms('status', { ready: ['url', 'expires'], waiting_for_approval: ['approvalUrl'] })), [...common, 'no_access'], { order: 'as it stands in the file', roles: { 'older version': 'editor' } }),
  open: action('reads', 'viewer', 'Show a file beside the conversation', input({ id, place: z.string().optional() }), reply({ url: z.string() }), common),
  upload: action('writes', 'editor', 'Get an address to send a file to', input({ name: z.string().max(255), size: z.int().min(1), in: z.string().optional(), changeId }), reply({ uploadId: id, url: z.string(), expires: z.iso.datetime() }), saving),
  create: action('writes', 'editor', 'Make a spreadsheet, deck, document or folder', input({ type: z.enum(types), title: z.string().max(255), in: z.string().optional().describe('A workspace or folder, by ID or by path'), from: z.string().optional(), changeId }), reply({ status: status.describe('A person has to say yes first if the copy would show someone content that they cannot open today'), approvalUrl: z.string().optional(), ...taken, id: id.optional(), type, revision: z.int().optional(), in: id, url: z.string().optional(), existed: z.boolean() }).meta(forms('status', { done: ['change', 'id', 'revision', 'url'], waiting_for_approval: ['approvalUrl'] })), [...saving, 'too_deep']),
  edit: action('writes', 'commenter', 'Apply edits together, or none of them', input({ id, draft: z.string().optional(), baseRevision: z.int(), reliedOn: z.array(z.string()).min(1).optional().describe('Leave it out, and the edit relies on everything you were shown. Or name the "seen" of single replies, if it depends only on what those showed'), edits: z.array(z.union(edits)).min(1), changeId }),
    reply({ status, approvalUrl: z.string().optional(), ...taken, revision: z.int().optional(), draft: id.optional(), moved: z.int(), changes: z.array(reply({ place: z.string(), now: cell.optional() })), alsoChanged: z.array(reply({ id, place: z.string() })).describe('What you read for this request and has changed since'), errors: z.array(reply({ place: z.string(), error: z.string() })), next }).meta(forms('status', { done: ['change', 'revision'], waiting_for_approval: ['approvalUrl'] })), [...saving, 'refused'], { roles: editRoles, needsRequest: true }),
  undo: action('writes', 'commenter', 'Take back a change, or everything one request did', input({ of: z.array(id).min(1).max(100).describe('Our IDs of changes, or of one request, from a reply or the history'), changeId }),
    reply({ status: mayGrow(['done', 'waiting_for_approval', 'to_review']), ...taken, approvalUrl: z.string().optional(), reviewUrl: z.string().optional() }).meta(forms('status', { ...outcome, to_review: ['reviewUrl'] })), saving),
  restore: action('writes', 'editor', 'Go back to an old version, or bring something back from the bin', input({ id, revision: z.int().optional(), baseRevision: z.int(), changeId }), answered, saving),
  merge: action('writes', 'editor', 'Merge a draft, or list its conflicts', input({ id, draft: id, baseRevision: z.int(), close: z.boolean().default(false), changeId }), reply({ ...taken, status: mayGrow(['merged', 'needs_review', 'closed']), revision: z.int().optional(), reviewUrl: z.string().optional() }).meta(forms('status', { merged: ['change', 'revision'], needs_review: ['reviewUrl'], closed: [] })), saving),
  share: action('needs a person', 'owner', 'Give, change or remove access, or move to another workspace', input({ id, change, changeId }), answered, saving),
  delete: action('needs a person', 'owner', 'Move to the bin for 30 days', input({ id, changeId }), answered, saving),
  decide: action('person only', 'editor', 'Approve a request, or choose a number in a review', input({ id, item: id, choice: z.string(), changeId }), answered, saving),
}
/** The published form: plain data that can be saved with each release and compared. */
export const publish = (list) => JSON.parse(JSON.stringify(Object.fromEntries(Object.entries(list).map(([name, a]) =>
  [name, { ...a, input: z.toJSONSchema(a.input, { io: 'input' }), reply: z.toJSONSchema(a.reply, { io: 'output' }) }]))))
