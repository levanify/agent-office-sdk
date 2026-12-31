// A first draft of what we would promise: the 13 actions, as an agent, an application or our own editors see them.
import { Schema, byDefault, calendarDate, forms, giving, isLocalTime, isMoment, jsonSchema, taking, word } from '../product.mjs'

// What customers send is closed, so a misspelled field is refused instead of ignored.
// What we send is open, so a field we add later does not break a client that saved the old description.
export { taking as input, giving as reply }
const input = taking, reply = giving
/** A word we send that may get new values later. A fixed list would make a client with the old description refuse the new word, so the type is text, and the words are listed beside it. */
const mayGrow = word

const optional = Schema.optional, atLeast = (least) => Schema.Int.check(Schema.isGreaterThanOrEqualTo(least)), moment = Schema.String.check(isMoment), localTime = Schema.String.check(isLocalTime)
const time = Schema.String.check(Schema.isPattern(/^(?:[01]\d|2[0-3]):[0-5]\d(?::[0-5]\d(?:\.\d+)?)?$/))
const id = Schema.String.annotate({ description: 'An ID we gave you. Do not take it apart' }), changeId = Schema.String.check(Schema.isMaxLength(100)).annotate({ description: 'Your own ID for this call. Sending it again does nothing twice' })
/** Says which fields come with each known word: `a` is always there, `a|b` is one of them, and `a?` may be there. A field that is named for one word never comes with another, unless it is named there too.
 *  A fixed choice of forms would be closed to new words, so this stands beside the fields. Our server checks every reply against the strict form of it (`strict` in compare.mjs). It is `forms`. */
// The server makes it at the first call and puts it in every reply. Reads carry it too, so we know what an edit was based on.
const request = id.annotate({ description: 'Our ID of the work that this call belongs to. Every reply has it. Send it with everything you do for one request of the person' })
/** What an edit was written from. It never changes, so an edit that arrives late is still judged by what its author had seen. */
const seen = Schema.String.annotate({ description: 'What you have been shown up to this reply. Send it with your next call' })
const had = Schema.Array(Schema.String).check(Schema.isMinLength(1)).annotate({ description: 'The "seen" of the last reply you have. Name several if you read several things at the same time' })
const page = { after: optional(Schema.String).annotate({ description: 'Where the last page ended' }), limit: byDefault(atLeast(1).check(Schema.isLessThanOrEqualTo(100)), 50) }
const types = ['spreadsheet', 'deck', 'document', 'folder'], type = mayGrow([...types, 'workspace'])
const status = mayGrow(['done', 'waiting_for_approval']), next = optional(Schema.String)
const taken = { change: optional(id).annotate({ description: 'Our ID of this change. Give it to undo' }) }
const outcome = { done: ['change'], waiting_for_approval: ['approvalUrl'] }
const answered = reply({ status, revision: optional(Schema.Int), approvalUrl: optional(Schema.String), ...taken }).annotate(forms('status', outcome))
const common = ['invalid', 'not_found', 'too_many_requests', 'request_closed'], saving = [...common, 'no_access', 'out_of_date', 'locked', 'same_id_other_request']

// ---- What is inside a file, and the edits. The tool description of `edit` stays short, and agents look the edits up. The contract holds all of them.
const plain = Schema.Union([Schema.String, Schema.Finite, Schema.Boolean, Schema.Null])
/** `value` is there only when it can be used. An old number has another name, so nobody takes it for a current one by mistake. */
const cell = reply({ state: mayGrow(['typed', 'calculated', 'saved', 'may_be_old', 'out_of_date', 'missing']), value: optional(plain), lastKnown: optional(plain), asOf: optional(calendarDate), error: optional(Schema.String), formula: optional(Schema.String) })
  .annotate(forms('state', { typed: ['value|error'], calculated: ['value|error'], saved: ['value|error'], may_be_old: ['lastKnown'], out_of_date: ['lastKnown'], missing: [] }))
const at = Schema.String.annotate({ description: 'Such as Revenue!C12, or an ID' })
/** Text that begins with = is a formula. The other forms say exactly what is meant. */
const write = Schema.Union([plain, input({ kind: Schema.Literal('text'), text: Schema.String }), input({ kind: Schema.Literal('date'), date: calendarDate }), input({ kind: Schema.Literal('time'), time }), input({ kind: Schema.Literal('dateTime'), dateTime: localTime.annotate({ description: 'In the time zone of the file' }) }), input({ kind: Schema.Literal('skip') })])
/** 6 of the 116, one of each shape. A later edit of the same batch can use what an earlier one made, by the name in `as`. */
export const edits = [
  input({ edit: Schema.Literal('setCells'), at, values: Schema.Array(Schema.Array(write)).check(Schema.isMinLength(1)) }),
  input({ edit: Schema.Literal('insertRows'), before: at, values: Schema.Array(Schema.Array(write)).check(Schema.isMinLength(1)), as: optional(Schema.String.check(Schema.isMaxLength(40))) }),
  input({ edit: Schema.Literal('setNumberFormat'), at, format: Schema.String }),
  input({ edit: Schema.Literal('setText'), at, text: Schema.String }),
  input({ edit: Schema.Literal('moveItems'), items: Schema.Array(id).check(Schema.isMinLength(1)), into: optional(id) }),
  input({ edit: Schema.Literal('addComment'), at, text: Schema.String }),
]
const editRoles = { setCells: 'editor', insertRows: 'editor', setNumberFormat: 'editor', setText: 'editor', moveItems: 'editor', addComment: 'commenter' }
const change = Schema.Union([
  input({ kind: Schema.Literal('give'), to: Schema.String, role: Schema.Literals(['viewer', 'commenter', 'editor', 'owner']) }),
  input({ kind: Schema.Literal('remove'), from: Schema.String }),
  input({ kind: Schema.Literal('restrict'), on: Schema.Boolean }),
  input({ kind: Schema.Literal('move'), to: id }),
])

/** `role` is enough to call it. `roles` says what each edit, each part of a file, or an older version needs beyond that. */
const action = (kind, role, does, takes, gives, errors, { order, roles, needsRequest } = {}) => ({ kind, role, does, input: input({ ...takes.fields, request: needsRequest ? request : optional(request), seen: needsRequest ? had : optional(had) }), reply: reply({ ...gives.schema.fields, request, seen }).annotate(gives.ast.annotations ?? {}), errors, ...(order && { order }), ...(roles && { roles }) })
export const actions = {
  search: action('reads', 'viewer', 'Find places across everything you may see', input({ query: optional(Schema.String), where: optional(id), type: optional(Schema.Literals(types)), ...page }), reply({ results: Schema.Array(reply({ id, type, title: Schema.String, place: optional(Schema.String), text: optional(Schema.String) })), next }), common, { order: 'best match first' }),
  // Each kind of content has a field of its own, so a new kind is a new field, and nothing changes its meaning.
  fetch: action('reads', 'viewer', 'Read a file, part of one, or a folder', input({ id, what: byDefault(Schema.Literals(['outline', 'content', 'picture', 'comments', 'history', 'comparison', 'trace', 'edits', 'items', 'draft', 'approval']), 'outline'), place: optional(Schema.String), draft: optional(id), revision: optional(Schema.Int), since: optional(Schema.Int).annotate({ description: 'Everything after this revision' }), ...page }),
    reply({ id, type, what: mayGrow(['outline', 'content', 'picture', 'comments', 'history', 'comparison', 'trace', 'edits', 'items', 'draft', 'approval']), revision: Schema.Int, next, outline: optional(Schema.Array(reply({ place: Schema.String, title: Schema.String }))), cells: optional(Schema.Array(Schema.Array(cell))), text: optional(Schema.Array(reply({ place: Schema.String, text: Schema.String }))), picture: optional(Schema.String), items: optional(Schema.Array(reply({ id, type, title: Schema.String }))),
      comments: optional(Schema.Array(reply({ id, place: Schema.String, by: Schema.String, text: Schema.String, open: Schema.Boolean }))), changes: optional(Schema.Array(reply({ id, revision: Schema.Int, by: Schema.String, at: moment }))), differences: optional(Schema.Array(reply({ place: Schema.String, before: optional(cell), after: optional(cell) }))), sources: optional(Schema.Array(reply({ place: Schema.String, id: optional(id), from: Schema.String, state: mayGrow(['current', 'changed', 'gone', 'not_visible_to_you']) }))),
      edits: optional(Schema.Array(reply({ name: Schema.String, does: Schema.String, takes: optional(Schema.String).annotate({ description: 'What it takes, as JSON Schema' }) }))), clashes: optional(Schema.Array(reply({ item: id, place: Schema.String, main: optional(cell), draft: optional(cell), suggests: optional(Schema.String) }))), approval: optional(mayGrow(['waiting', 'approved', 'declined', 'expired', 'withdrawn'])), approvalUrl: optional(Schema.String) })
      .annotate(forms('what', { outline: ['outline'], content: ['cells|text'], picture: ['picture'], comments: ['comments'], history: ['changes'], comparison: ['differences'], trace: ['sources'], edits: ['edits'], items: ['items'], draft: ['clashes'], approval: ['approval', 'approvalUrl?'] })),
    [...common, 'no_access'], { order: 'as it stands in the file', roles: { 'older version': 'editor', outline: 'viewer', content: 'viewer', picture: 'viewer', comments: 'commenter', history: 'editor', comparison: 'editor', trace: 'viewer', edits: 'viewer', items: 'viewer', draft: 'editor', approval: 'viewer' } }),
  download: action('reads', 'viewer', 'Get a link to the Office file, a PDF, a picture or a CSV', input({ id, format: Schema.Literals(['office', 'pdf', 'png', 'csv']), numbersOnly: byDefault(Schema.Boolean, false), revision: optional(Schema.Int), ...page }),
    reply({ status: mayGrow(['ready', 'waiting_for_approval']), url: optional(Schema.String), expires: optional(moment), approvalUrl: optional(Schema.String), copy: mayGrow(['full', 'clean', 'numbers']), revision: Schema.Int, notCurrent: Schema.Array(reply({ place: Schema.String, state: mayGrow(['may_be_old', 'out_of_date', 'missing']), lastKnown: optional(plain) })).annotate({ description: 'Numbers in it that are old or missing' }), next }).annotate(forms('status', { ready: ['url', 'expires'], waiting_for_approval: ['approvalUrl'] })), [...common, 'no_access'], { order: 'as it stands in the file', roles: { 'older version': 'editor' } }),
  open: action('reads', 'viewer', 'Show a file beside the conversation', input({ id, place: optional(Schema.String) }), reply({ url: Schema.String }), common),
  upload: action('writes', 'editor', 'Get an address to send a file to', input({ name: Schema.String.check(Schema.isMaxLength(255)), size: atLeast(1), in: optional(Schema.String), changeId }), reply({ uploadId: id, url: Schema.String, expires: moment }), saving),
  create: action('writes', 'editor', 'Make a spreadsheet, deck, document or folder', input({ type: Schema.Literals(types), title: Schema.String.check(Schema.isMaxLength(255)), in: optional(Schema.String).annotate({ description: 'A workspace or folder, by ID or by path' }), from: optional(Schema.String), changeId }), reply({ status: status.annotate({ description: 'A person has to say yes first if the copy would show someone content that they cannot open today' }), approvalUrl: optional(Schema.String), ...taken, id: optional(id), type, revision: optional(Schema.Int), in: id, url: optional(Schema.String), existed: Schema.Boolean }).annotate(forms('status', { done: ['change', 'id', 'revision', 'url'], waiting_for_approval: ['approvalUrl'] })), [...saving, 'too_deep']),
  edit: action('writes', 'commenter', 'Apply edits together, or none of them', input({ id, draft: optional(Schema.String), baseRevision: Schema.Int, reliedOn: optional(Schema.Array(Schema.String).check(Schema.isMinLength(1))).annotate({ description: 'Leave it out, and the edit relies on everything you were shown. Or name the "seen" of single replies, if it depends only on what those showed' }), edits: Schema.Array(Schema.Union(edits)).check(Schema.isMinLength(1)), changeId }),
    reply({ status, approvalUrl: optional(Schema.String), ...taken, revision: optional(Schema.Int), draft: optional(id), moved: Schema.Int, changes: Schema.Array(reply({ place: Schema.String, now: optional(cell) })), alsoChanged: Schema.Array(reply({ id, place: Schema.String })).annotate({ description: 'What you read for this request and has changed since' }), errors: Schema.Array(reply({ place: Schema.String, error: Schema.String })), next }).annotate(forms('status', { done: ['change', 'revision'], waiting_for_approval: ['approvalUrl'] })), [...saving, 'refused'], { roles: editRoles, needsRequest: true }),
  undo: action('writes', 'commenter', 'Take back a change, or everything one request did', input({ of: Schema.Array(id).check(Schema.isMinLength(1), Schema.isMaxLength(100)).annotate({ description: 'Our IDs of changes, or of one request, from a reply or the history' }), changeId }),
    reply({ status: mayGrow(['done', 'waiting_for_approval', 'to_review']), ...taken, approvalUrl: optional(Schema.String), reviewUrl: optional(Schema.String) }).annotate(forms('status', { ...outcome, to_review: ['reviewUrl'] })), saving),
  restore: action('writes', 'editor', 'Go back to an old version, or bring something back from the bin', input({ id, revision: optional(Schema.Int), baseRevision: Schema.Int, changeId }), answered, saving),
  merge: action('writes', 'editor', 'Merge a draft, or list its conflicts', input({ id, draft: id, baseRevision: Schema.Int, close: byDefault(Schema.Boolean, false), changeId }), reply({ ...taken, status: mayGrow(['merged', 'needs_review', 'closed']), revision: optional(Schema.Int), reviewUrl: optional(Schema.String) }).annotate(forms('status', { merged: ['change', 'revision'], needs_review: ['reviewUrl'], closed: [] })), saving),
  share: action('needs a person', 'owner', 'Give, change or remove access, or move to another workspace', input({ id, change, changeId }), answered, saving),
  delete: action('needs a person', 'owner', 'Move to the bin for 30 days', input({ id, changeId }), answered, saving),
  decide: action('person only', 'editor', 'Approve a request, or choose a number in a review', input({ id, item: id, choice: Schema.String, changeId }), answered, saving),
}
/** The published form: plain data that can be saved with each release and compared. */
export const publish = (list) => JSON.parse(JSON.stringify(Object.fromEntries(Object.entries(list).map(([name, a]) =>
  [name, { ...a, input: jsonSchema(a.input, 'input'), reply: jsonSchema(a.reply) }]))))
