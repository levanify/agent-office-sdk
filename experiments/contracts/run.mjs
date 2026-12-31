// Does the check find what would break a customer, and leave harmless changes alone?
import { createRequire } from 'node:module'
import { Schema, jsonSchema } from '../product.mjs'
import { actions, edits, publish, input, reply } from './actions.mjs'
import { compare, compareInput, compareReply, roomToGrow, strict, walk } from './compare.mjs'
import { randomFrom } from '../random.mjs'
const released = publish(actions)
let problems = 0
const problem = (text) => { problems++; console.log(`  PROBLEM  ${text}`) }
const { random, pick } = randomFrom(7)

// The judge is Ajv, which MCP clients use to check replies. It knows nothing about our check.
const Ajv = createRequire(import.meta.url)('ajv/dist/2020.js').default
const judge = (schema) => new Ajv({ strict: false, validateFormats: false, validateSchema: false }).compile(schema)

/** Any value that a schema allows, often right at its limits. */
function value(s, fields = 0.5) {
  if (s.anyOf) return value(pick(s.anyOf), fields)
  if (s.const !== undefined) return s.const
  if (s.enum) return pick(s.enum)
  if (s['x-known']) return pick(s['x-known'])
  const type = Array.isArray(s.type) ? pick(s.type) : s.type ?? pick(['string', 'number', 'boolean'])
  if (type === 'null') return null
  if (type === 'boolean') return !!random(2)
  if (type === 'string') { if (s.pattern) return '2027-06-01T10:00:00Z'; const low = s.minLength ?? 0, high = s.maxLength ?? low + 6; return 'xyz'.repeat(99).slice(0, pick([low, high, low + random(high - low + 1)])) }
  if (type === 'number' || type === 'integer') {
    const step = type === 'integer' ? 1 : 0.5, low = s.minimum ?? (s.exclusiveMinimum !== undefined ? s.exclusiveMinimum + step : undefined), high = s.maximum ?? (s.exclusiveMaximum !== undefined ? s.exclusiveMaximum - step : undefined)
    const from = low ?? (high ?? 0) - 6, to = high ?? from + 12; return pick([from, to, from + step * random(Math.floor((to - from) / step) + 1)])
  }
  if (type === 'array') { const low = s.minItems ?? 0, made = Array.from({ length: pick([low, s.maxItems ?? low + 2]) }, () => value(s.items ?? {}, fields)); return s.uniqueItems ? [...new Map(made.map((v) => [JSON.stringify(v), v])).values()] : made }
  const made = Object.fromEntries(Object.entries(s.properties ?? {}).filter(([n]) => s.required?.includes(n) || random(100) < fields * 100).map(([n, p]) => [n, value(p, fields)]))
  if (s.additionalProperties !== false && random(2)) made[pick(['one', 'two', 'three', 'four', 'other'])] ??= typeof s.additionalProperties === 'object' ? value(s.additionalProperties) : pick([1, 'x', true, null])
  return made
}

// ---- 1. The draft contract leaves room to grow
for (const text of roomToGrow(released)) problem(text)
// What an agent is told stays short. Its `edit` names five edits here, and looks the others up.
const told = Object.entries(released).filter(([n]) => n !== 'decide').map(([name, a]) => ({ name, description: a.does, inputSchema: name === 'edit' ? { ...a.input, properties: { ...a.input.properties, edits: { type: 'array', items: { type: 'object', properties: { edit: { type: 'string' } } } } } } : a.input, outputSchema: a.reply }))
// The register keeps what our checks need. An agent gets none of it.
const size = (x) => (JSON.stringify(x, (k, v) => k.startsWith('x-') ? undefined : v).length / 1000).toFixed(1)
console.log(`The draft: ${Object.keys(released).length} actions and ${edits.length} sample edits. 12 tools: ${size(told)} thousand characters, of which ${size(told.map((t) => t.outputSchema))} describe the replies`)
const shapesOf = (c) => c.edit.input.properties.edits.items.anyOf, cellNow = (c) => c.fetch.reply.properties.cells.items.items

// ---- 2. Planned changes, each with the answer we expect
const change = (go, was = structuredClone(released)) => { const copy = structuredClone(was); go(copy, was); return copy }
const twoForms = (word) => ({ anyOf: ['sheet', 'deck'].map((name) => ({ type: 'object', properties: { ...(word && { [word]: { type: 'string', const: name } }), [name]: { type: 'string' }, note: { type: 'string', default: 'x' } }, required: word ? [word] : [], additionalProperties: {} })) })
const cases = {
  breaks: {
    'An action is renamed': (c) => { c.find = c.search; delete c.search },
    'A reading action starts to write': (c) => { c.open.kind = 'writes' },
    'An action needs a higher role': (c) => { c.restore.role = 'owner' },
    'A new field is required': (c) => { c.create.input.properties.reason = { type: 'string' }; c.create.input.required.push('reason') },
    'An optional field becomes required': (c) => { c.search.input.required = ['query'] },
    'A field that customers send is removed': (c) => { delete c.create.input.properties.from },
    'A word that customers send is removed': (c) => { c.download.input.properties.format.enum = ['office', 'pdf', 'png'] },
    'A limit gets stricter': (c) => { c.create.input.properties.title.maxLength = 100 },
    'A new pattern is required': (c) => { c.upload.input.properties.name.pattern = '^[a-z]+$' },
    'A default changes': (c) => { c.search.input.properties.limit.default = 20 },
    'A number becomes text': (c) => { c.edit.reply.properties.revision.type = 'string' },
    'A field of a reply is removed': (c) => { delete c.create.reply.properties.url; c.create.reply.required = c.create.reply.required.filter((n) => n !== 'url') },
    'A field of a reply may now be missing': (c) => { c.create.reply.required = c.create.reply.required.filter((n) => n !== 'existed') },
    'A field of a reply may now be empty': (c) => { c.create.reply.properties.url.type = ['string', 'null'] },
    'A whole number may now have decimals': (c) => { c.edit.reply.properties.moved.type = 'number' },
    'A field deep inside a list is renamed': (c) => { const item = c.search.reply.properties.results.items; item.properties.name = item.properties.title; delete item.properties.title; item.required = ['id', 'type', 'name'] },
    'Results come in another order': (c) => { c.search.order = 'newest first' },
    'An error code is renamed': (c) => { c.edit.errors = c.edit.errors.map((e) => e === 'out_of_date' ? 'stale' : e) },
    'An edit loses one of its inputs': (c) => { delete c.edit.input.properties.edits.items.anyOf[1].properties.values; c.edit.input.properties.edits.items.anyOf[1].required = ['edit', 'before'] },
    'An edit is renamed': (c) => { c.edit.input.properties.edits.items.anyOf[3].properties.edit.const = 'writeText' },
    'An edit needs something new': (c) => { c.edit.input.properties.edits.items.anyOf[2].required.push('locale'); c.edit.input.properties.edits.items.anyOf[2].properties.locale = { type: 'string' } },
    'A way of sharing is removed': (c) => { c.share.input.properties.change.anyOf.splice(2, 1) },
    'Cell values are sent as text': (c) => { cellNow(c).properties.value = { type: 'string' } },
    'Cell values may now be a list': (c) => { cellNow(c).properties.value = { anyOf: [cellNow(c).properties.value, { type: 'array', items: { type: 'string' } }] } },
    'A word that we send is renamed': (c) => { c.edit.reply.properties.status['x-known'] = ['finished', 'waiting_for_approval'] },
    'A map of words becomes a map of numbers': (c, w) => { for (const [x, t] of [[w, 'string'], [c, 'integer']]) x.create.input.properties.labels = { type: 'object', additionalProperties: { type: t } } },
    'A limit is added beside a choice': (c) => { c.edit.input.properties.edits.items.maxLength = 5 },
    'Protecting a file can only be switched off': (c) => { c.share.input.properties.change.anyOf[2].properties.on.const = false },
    'A list that takes nothing any more': (c) => { shapesOf(c)[0].properties.values.items = false },
    'A word of JSON Schema that we do not know': (c) => { shapesOf(c)[0].not = { required: ['at'] } },
    'A missing number may come with a value': (c) => { cellNow(c)['x-forms'].forms.missing = ['value'] },
    'An old number may come with a value as well': (c) => { cellNow(c)['x-forms'].forms.out_of_date = ['lastKnown', 'value?'] },
    'A change that waits for approval looks as if it was made': (c) => { c.undo.reply['x-forms'].forms.waiting_for_approval = ['approvalUrl', 'change'] },
    'A reply that waits for a person loses its address': (c) => { c.undo.reply['x-forms'].forms.waiting_for_approval = [] },
    'A field named constructor is gone': (c, w) => { for (const x of [w, c]) x.open.reply.properties.constructor = { type: 'string' }; delete c.open.reply.properties.constructor },
    'A field named toString that customers send is gone': (c, w) => { for (const x of [w, c]) x.create.input.properties.toString = { type: 'string' }; delete c.create.input.properties.toString },
    'A word named valueOf that we do not know': (c) => { shapesOf(c)[0].valueOf = 1 },
    'An address that could come while waiting never comes any more': (c) => { c.fetch.reply['x-forms'].forms.approval = ['approval'] },
    'A current number gets another name': (c) => { cellNow(c)['x-forms'].forms.calculated = ['lastKnown'] },
    'An older version needs a higher role': (c) => { c.download.roles['older version'] = 'owner' },
    'A current number may now be a text or a comment': (c) => { c.fetch.reply['x-forms'].forms.content = ['cells|text|comments'] },
    'One edit needs a higher role': (c) => { c.edit.roles.setCells = 'owner' },
    'One part of a file needs a higher role': (c) => { c.fetch.roles.trace = 'editor' },
    'A yes-or-no field now takes only "no"': (c, w) => { w.create.input.properties.draft = { type: 'boolean' }; c.create.input.properties.draft = { type: 'boolean', const: false } },
    'A field that always said "no" now always says "yes"': (c, w) => { w.open.reply.properties.closed = { type: 'boolean', const: false }; c.open.reply.properties.closed = { type: 'boolean', const: true } },
    'One form in a reply loses an optional field': (c, w) => { for (const x of [w, c]) x.open.reply.properties.part = twoForms('kind'); delete c.open.reply.properties.part.anyOf[0].properties.note },
    'It loses that field, and the other form is gone': (c, w) => { for (const x of [w, c]) x.open.reply.properties.part = twoForms('kind'); const [form] = c.open.reply.properties.part.anyOf; delete form.properties.note; c.open.reply.properties.part = form },
    'Two forms that nothing tells apart, and one changes its default': (c, w) => { for (const x of [w, c]) x.create.input.properties.part = twoForms(); c.create.input.properties.part.anyOf[0].properties.note.default = 'y' },
    'A date gets another format': (c) => { c.download.reply.properties.expires.format = 'date' },
  },
  'test with agents': {
    'A new action': (c) => { c.compare = structuredClone(c.open) },
    'A description is reworded': (c) => { c.search.does = 'Search' },
    'The description of one field is reworded': (c) => { c.create.input.properties.in.description = 'Where to put it' },
  },
  'needs your approval': { 'A viewer may suddenly create files': (c) => { c.create.role = 'viewer' }, 'A commenter may suddenly type in cells': (c) => { c.edit.roles.setCells = 'commenter' }, 'A viewer may suddenly read the history': (c) => { c.fetch.roles.history = 'viewer' }, 'An edit no longer says which request it belongs to': (c) => { c.edit.input.required = c.edit.input.required.filter((f) => f !== 'request') } },
  nothing: {
    'A new optional field': (c) => { c.create.input.properties.template = { type: 'string' } },
    'A new kind of artifact can be made': (c) => { c.create.input.properties.type.enum.push('site') },
    'A looser limit': (c) => { c.create.input.properties.title.maxLength = 500 },
    'A required field becomes optional': (c) => { c.restore.input.required = ['id', 'changeId'] },
    'A new field in a reply': (c) => { c.edit.reply.properties.tookMs = { type: 'number' }; c.edit.reply.required.push('tookMs') },
    'A new field deep inside a list': (c) => { c.search.reply.properties.results.items.properties.folder = { type: 'string' } },
    'A new word where we said words may grow': (c) => { c.search.reply.properties.results.items.properties.type['x-known'].push('site') },
    'A new edit, in the middle of the list': (c) => { c.edit.input.properties.edits.items.anyOf.splice(2, 0, { type: 'object', properties: { edit: { type: 'string', const: 'addSite' } }, required: ['edit'], additionalProperties: false }) },
    'A new optional input of one edit': (c) => { c.edit.input.properties.edits.items.anyOf[1].properties.style = { type: 'string' } },
    'From "above zero" to "zero or more"': (c, w) => { w.upload.input.properties.size = { type: 'integer', exclusiveMinimum: 0 }; c.upload.input.properties.size = { type: 'integer', minimum: 0 } },
    'A list that had to differ may now repeat': (c, w) => { w.edit.input.properties.reliedOn.uniqueItems = true; c.edit.input.properties.reliedOn.uniqueItems = false },
    'A value that is never empty any more': (c) => { cellNow(c).properties.value.type = ['string', 'number', 'boolean'] },
    'A new kind of outcome, with its own fields': (c) => { c.undo.reply.properties.status['x-known'].push('partly_done'); c.undo.reply['x-forms'].forms.partly_done = ['change'] },
    'A form we never send any more': (c, w) => { for (const x of [w, c]) x.open.reply.properties.part = twoForms('kind'); c.open.reply.properties.part.anyOf.pop() },
    'A new error code': (c) => { c.create.errors.push('name_taken') },
  },
}
let right = 0; const read = { theirs: 0, ours: 0 }
for (const [expected, set] of Object.entries(cases)) for (const [name, go] of Object.entries(set)) {
  const was = structuredClone(released), is = change(go, was), found = compare(was, is), levels = new Set(found.map((f) => f.level)), worst = ['breaks', 'needs your approval', 'test with agents'].find((l) => levels.has(l)) ?? 'nothing'
  if (worst === expected) right++; else problem(`${name}: expected "${expected}", got "${worst}" ${JSON.stringify(found.slice(0, 2))}`)
  // What we call harmless must also be harmless to a real client that still holds the old description.
  if (expected === 'nothing') for (const n of Object.keys(was)) for (const [sends, reads, whose] of [[was[n].input, is[n].input, 'theirs'], [is[n].reply, was[n].reply, 'ours']]) {
    if (JSON.stringify(sends) === JSON.stringify(reads)) continue
    const reading = judge(reads), send = judge(sends)
    for (let i = 0; i < 400; i++) { const v = value(sends, i % 2); if (!send(v)) continue; read[whose]++; if (!reading(v)) { problem(`${name}: an old client refuses ${JSON.stringify(v).slice(0, 200)}`); break } }
  }
}
console.log(`Planned changes judged as expected: ${right} of ${Object.values(cases).flatMap((s) => Object.keys(s)).length}. Of the harmless ones, ${read.theirs} old messages to us fit the new description, and ${read.ours} new replies fit the old one`)

// Our server checks each reply against the strict form before it sends it. So an outcome always has what it promises, and nothing else.
const read3 = (more) => ({ id: 'a_1', type: 'spreadsheet', what: 'content', revision: 3, request: 'q_1', ...more }), cellsOf = (...cells) => read3({ cells: [cells] }), edited = (now) => ({ status: 'done', change: 'h_1', revision: 4, moved: 1, request: 'q_1', alsoChanged: [], errors: [], changes: [{ place: 'A1', now }] })
const answers = [['undo', { status: 'done', change: 'h_1', request: 'q_1' }, true], ['undo', { status: 'done', change: 'h_1', request: 'q_1', seen: undefined }, false], ['undo', { status: 'waiting_for_approval', request: 'q_1' }, false], ['undo', { status: 'waiting_for_approval', approvalUrl: 'https://', request: 'q_1' }, true], ['undo', { status: 'something_new', request: 'q_1' }, false], ['undo', { status: 'constructor', request: 'q_1' }, false], ['undo', { status: 'waiting_for_approval', approvalUrl: 'https://', change: 'h_1', request: 'q_1' }, false],
  ['fetch', read3({ what: undefined }), false], ['fetch', read3({ what: 'trace' }), false], ['fetch', { id: 'a_1', type: 'deck', what: 'history', changes: [], revision: 3, request: 'q_1' }, true], ['fetch', { id: 'a_1', type: 'deck', what: 'history', changes: [], comments: [], revision: 3, request: 'q_1' }, false],
  ['fetch', cellsOf({ state: 'missing' }, { state: 'may_be_old', lastKnown: 7 }, { state: 'calculated', value: 7 }, { state: 'calculated', error: '#DIV/0!' }), true], ['fetch', cellsOf({ state: 'calculated' }), false], ['fetch', cellsOf({ state: 'missing', value: 50 }), false], ['fetch', cellsOf({ state: 'out_of_date', lastKnown: 20, value: 50 }), false], ['fetch', cellsOf({ state: 'claculated', value: 50 }), false], ['fetch', cellsOf({ state: 'calculated', value: 50, valeu: 50 }), false],
  ['edit', edited({ state: 'calculated', value: 120 }), true], ['edit', edited({ state: 'missing', value: 120 }), false], ['download', { status: 'ready', url: 'https://', expires: '2027-06-01T10:00:00Z', copy: 'full', revision: 3, notCurrent: [], request: 'q_1' }, true], ['download', { status: 'waiting_for_approval', url: 'https://', approvalUrl: 'https://', copy: 'full', revision: 3, notCurrent: [], request: 'q_1' }, false]]
const clean = (x) => JSON.parse(JSON.stringify(x)), told2 = answers.filter(([name, answer, good]) => judge(strict(released[name].reply))(clean({ seen: 'q_1.1', ...answer })) === good).length
if (told2 < answers.length) problem(`a reply without what its outcome promises: ${answers.filter(([name, answer, good]) => judge(strict(released[name].reply))(clean({ seen: 'q_1.1', ...answer })) !== good).map(([, a]) => JSON.stringify(a)).join('\n')}`)
/** Forms inside a choice and inside a map count as well. */
const part = { type: 'object', properties: { status: { type: 'string', 'x-known': ['done'] }, url: { type: 'string' } }, required: ['status'], 'x-forms': { by: 'status', forms: { done: ['url'] } } }, deep = [{ anyOf: [part] }, { type: 'object', additionalProperties: part }, { type: 'array', items: { anyOf: [part, { type: 'null' }] } }]
const wraps = [(v) => v, (v) => ({ any: v }), (v) => [v]]; if (!deep.every((s, i) => { const ok = judge(strict(s)); return ok(wraps[i]({ status: 'done', url: 'x' })) && !ok(wraps[i]({ status: 'done' })) && !ok(wraps[i]({ status: 'dnoe', url: 'x' })) })) problem('a form inside a choice or a map is not checked')
// Whatever the strict form lets through, the published form accepts as well. Otherwise a customer would refuse our own reply.
let both = 0, only = 0; for (const [name, a] of Object.entries(released)) { const ours = judge(strict(a.reply)), theirs = judge(a.reply); for (let i = 0; i < 4000; i++) { const v = value(a.reply, [0, 0.3, 1][i % 3]); if (ours(v)) { both++; if (!theirs(v)) { problem(`${name}: our own reply does not fit what we published`); break } } else if (theirs(v)) only++ } }
if (both < 2000) problem(`too few replies fit the strict form to mean anything: ${both}`)
console.log(`Replies with and without what they promise, told apart: ${told2} of ${answers.length}. Of random replies, ${both} fit what our server may send, and all of them fit what we published. ${only} fit only the published form, which is open on purpose`)

// What breaks nobody today, and leaves no room for tomorrow
const cramped = {
  'A reply closed to new fields': (c) => { c.open.reply.additionalProperties = false },
  'A list inside a reply closed to new fields': (c) => { c.search.reply.properties.results.items.additionalProperties = false },
  'A fixed list of words in a reply': (c) => { c.share.reply.properties.status = { type: 'string', enum: ['done', 'waiting_for_approval'] } },
  'Content that the contract does not describe': (c) => { cellNow(c).properties.value = {} },
  'An edit that ignores misspelled fields': (c) => { delete c.edit.input.properties.edits.items.anyOf[0].additionalProperties },
  'An approval that cannot be waited for': (c) => { delete c.share.reply.properties.approvalUrl; c.share.reply['x-forms'].forms.waiting_for_approval = [] },
  'A reply that is only a list': (c) => { c.search.reply = { type: 'array', items: { type: 'string' } } },
  'A list without pages': (c) => { delete c.search.reply.properties.next },
  'An edit that says nothing about who may make it': (c) => { delete c.edit.roles.setCells },
  'An outcome that nobody describes': (c) => { delete c.undo.reply['x-forms'].forms.waiting_for_approval },
  'An outcome that promises a field that does not exist': (c) => { c.undo.reply['x-forms'].forms.done = ['changed'] },
  'A read that does not say which request it belongs to': (c) => { delete c.fetch.input.properties.request },
  'A new action that returns a list without pages': (c) => { c.comments = structuredClone(c.open); c.comments.reply.properties.comments = { type: 'array', items: { type: 'string' } } },
  'Two forms that nothing tells apart': (c) => { c.create.input.properties.part = twoForms(); for (const form of c.create.input.properties.part.anyOf) form.additionalProperties = false },
  'Misspelled fields ignored': (c) => { delete c.edit.input.additionalProperties },
  'Saving without an ID for retries': (c) => { c.undo.input.required = ['of'] },
  'An action that does not say who may call it': (c) => { c.open.role = 'anyone' },
  'An older version without a role of its own': (c) => { delete c.download.roles },
  'An edit that need not say what it was based on': (c) => { c.edit.input.required = c.edit.input.required.filter((f) => f !== 'request') },
  'An edit that need not say what its author had seen': (c) => { c.edit.input.required = c.edit.input.required.filter((f) => f !== 'seen') },
  'A reply that does not say what it showed': (c) => { c.edit.reply.required = c.edit.reply.required.filter((f) => f !== 'seen') },
  'A name that some apps refuse': (c) => { c['get file'] = c.fetch },
}
let seen = 0
for (const [name, go] of Object.entries(cramped)) if (roomToGrow(change(go)).length) seen++; else problem(`${name}: not noticed`)
console.log(`Contracts that leave no room to grow, noticed: ${seen} of ${Object.keys(cramped).length}`)

// ---- 3. Random changes, judged by someone else: if we say "safe", Ajv must accept every value. Each pair is different, and has a real change.
const words = ['a', 'b', 'c', 'd'], names = ['one', 'two', 'three', 'four']
function schema(depth = 2) {
  const kind = random(depth ? 13 : 9)
  if (kind === 0) return { type: 'string', ...(random(2) && { maxLength: 2 + random(4) }), ...(random(3) === 0 && { minLength: random(3) }) }
  if (kind === 1) return { type: 'integer', ...(random(2) ? { minimum: random(4) } : { exclusiveMinimum: random(4) }) }
  if (kind === 2) return { type: 'number', ...(random(2) ? { maximum: 3 + random(6) } : { exclusiveMaximum: 3 + random(6) }) }
  if (kind === 3) return { type: 'boolean' }
  if (kind === 4) return { type: 'string', enum: words.slice(random(2), 2 + random(3)) }
  if (kind === 5) return { anyOf: [{ type: 'string' }, pick([{ type: 'null' }, { type: 'integer', minimum: random(3) }, { type: 'boolean' }])] }
  if (kind === 6) return random(3) ? { type: 'string', const: pick(words) } : { type: 'boolean', const: !!random(2) }
  if (kind === 7) return { type: [pick(['string', 'integer']), 'null'] }
  if (kind === 8) return { type: 'object', additionalProperties: pick([{ type: 'string' }, { type: 'integer' }, { type: 'number' }, { type: 'string', maxLength: 2 }]) }
  if (kind < 11) return { type: 'array', items: schema(depth - 1), ...(random(2) && { maxItems: 1 + random(3) }), ...(random(4) === 0 && { uniqueItems: true }) }
  const used = names.slice(0, 1 + random(4))
  return { type: 'object', properties: Object.fromEntries(used.map((n) => [n, schema(depth - 1)])), required: used.filter(() => random(2)), ...pick([{ additionalProperties: false }, {}, { additionalProperties: {} }, { additionalProperties: schema(0) }]) }
}
function mutate(s) {
  const c = structuredClone(s), spots = []
  if (random(60) === 0) { const lists = []; (function find(x) { if (x.type === 'array') lists.push(x); Object.values(x.properties ?? {}).forEach(find); if (x.items) find(x.items) })(c.properties.x); if (lists.length) { pick(lists).items = !!random(2); return c } }
  ;(function find(x) { spots.push(x); Object.values(x.properties ?? {}).forEach(find); if (x.items) find(x.items); x.anyOf?.forEach(find); if (Object.keys(x.additionalProperties ?? {}).length) find(x.additionalProperties) })(c.properties.x)
  for (let i = 0; i <= random(2); i++) {
    const x = pick(spots), key = pick(Object.keys(x)), k = random(6)
    if (k === 0) { for (const n of Object.keys(x)) delete x[n]; Object.assign(x, schema(0)) }
    else if (x.type === 'object' && x.properties) { const n = pick(names); if (k === 1) { delete x.properties[n]; x.required = x.required.filter((r) => r !== n) } else if (k === 2) x.properties[n] = schema(0); else if (k === 3 && n in x.properties) x.required = [...new Set([...x.required, n])]; else if (k === 4) x.required = x.required.slice(1); else x.additionalProperties = pick([false, {}, { type: 'string' }, { type: 'integer' }]) }
    else if (x.enum) x.enum = words.slice(random(2), 2 + random(3))
    else if (x.anyOf) { if (k < 3) x.anyOf = x.anyOf.slice(random(x.anyOf.length)); else if (k === 3) x.maxLength = 1 + random(3); else x.anyOf.push(pick([{ type: 'boolean' }, { type: 'number' }])) }
    else if (key === 'uniqueItems') x.uniqueItems = !x.uniqueItems
    else if (x.type === 'boolean') { if ('const' in x && random(2)) delete x.const; else x.const = !x.const }
    else if (typeof x[key] === 'number') x[key] = Math.max(0, x[key] + pick([-1, 1])); else if (key.startsWith('min') || key.startsWith('max')) delete x[key]
    else if (x.type === 'integer') x.type = 'number'; else if (x.type === 'number') x.type = 'integer'; else if (x.type === 'string') { x.maxLength = 1 + random(5); delete x.const }
    else if (x.type === 'array') x.maxItems = 1 + random(4)
  }
  return c
}
const tried = { input: 0, reply: 0 }; let safe = 0, unsafe = 0, proven = 0, stopped = 0, cautious = {}, values = 0, wrong = 0, declined = 0
const seenPairs = new Set(), used = {}
for (let tries = 0; seenPairs.size < 8000 && tries < 60000; tries++) {
  const old = { type: 'object', properties: { x: schema() }, required: ['x'], additionalProperties: {} }, now = mutate(old), asInput = random(2) === 0, key = JSON.stringify([asInput, old, now])
  if (JSON.stringify(old) === JSON.stringify(now) || seenPairs.has(key)) continue
  seenPairs.add(key)
  const found = (asInput ? compareInput : compareReply)(old, now).filter((f) => f.level === 'breaks'), [sender, receiver] = asInput ? [old, now] : [now, old], reads = judge(receiver), sends = judge(sender)
  if (found.some((f) => f.why.includes('cannot judge'))) { declined++; continue }
  if (!found.length) walk(sender, '', (s) => { for (const k of Object.keys(s)) used[k] = (used[k] ?? 0) + 1 })
  let failed
  for (let k = 0; k < (found.length ? 80 : 60); k++) { const v = value(sender, [0, 0.5, 1][k % 3]); if (!sends(v)) continue; values++; tried[asInput ? 'input' : 'reply']++; if (!reads(v)) { failed = v; break } }
  if (found.length) { unsafe++; if (failed !== undefined) proven++; else if (found.some((f) => /was removed|not sent any more/.test(f.why))) stopped++; else { const why = found[0].why.replace(/"[^"]*"/g, 'x'); cautious[why] = (cautious[why] ?? 0) + 1; if (process.argv.includes('--explain') && cautious[why] < 3) console.log('   ', JSON.stringify({ asInput, why, old: old.properties.x, now: now.properties.x })) } } else { safe++; if (failed !== undefined && wrong++ < 3) problem(`said safe, and it is not: ${JSON.stringify({ asInput, old: old.properties.x, now: now.properties.x, value: failed })}`) }
}
if (wrong > 3) problem(`${wrong} wrong in total`)
if (safe < 1000) problem('too few safe changes to mean anything')
const keywords = ['enum', 'const', 'anyOf', 'minLength', 'maxLength', 'minimum', 'exclusiveMinimum', 'maximum', 'exclusiveMaximum', 'maxItems', 'uniqueItems', 'additionalProperties', 'required'], missing = keywords.filter((k) => !(used[k] > 30))
if (missing.length) problem(`hardly tried among the safe ones: ${missing.join(', ')}`)
console.log(`Random changes: ${seenPairs.size} different ones. ${safe} called safe, ${wrong} of them wrongly. ${unsafe} called breaking, ${proven} confirmed by an example, and ${stopped} where we stop sending something, which no description can show. ${unsafe - proven - stopped} are only caution. ${declined} it would not judge. ${values} values tried: ${tried.input} sent to us, ${tried.reply} sent by us`)

// ---- 4. The trap in MCP: a client that saved our old description checks new replies against it
const old = { closed: jsonSchema(Schema.Struct({ revision: Schema.Int })), open: jsonSchema(reply({ revision: Schema.Int })) }, now = { revision: 4, tookMs: 12 }
const ok = (s, v) => judge(s)(v)
if (ok(old.closed, now) || !ok(old.open, now)) problem('the trap did not behave as described')
console.log(`A new field in a reply, read by a client with the old description: ${ok(old.closed, now) ? 'accepted' : 'REJECTED'} if written the usual way, ${ok(old.open, now) ? 'accepted' : 'REJECTED'} with ours`)

// ---- 5. A change that must break: old customers keep the old form through a converter at the edge, and the inside has one version
const parse = Schema.decodeUnknownSync, fits = Schema.is
const inside = (request) => ({ revision: 9, moved: request.edits.length, place: request.place })   // stands in for our real code, which knows only the newest form
const versions = [   // newest last. Each entry says how to get from the version before it, and back
  { date: '2027-01-15', input: input({ edits: Schema.Array(Schema.String), row: Schema.Int }), reply: reply({ revision: Schema.Int, row: Schema.Int }) },
  { date: '2027-06-01', input: input({ edits: Schema.Array(Schema.String), place: Schema.String }), reply: reply({ revision: Schema.Int, place: Schema.String }), up: ({ row, ...r }) => ({ ...r, place: `A${row}` }), down: ({ place, ...r }) => ({ ...r, row: Number(place.slice(1)) }) },
  { date: '2028-02-01', input: input({ edits: Schema.Array(Schema.String).check(Schema.isMinLength(1)), place: Schema.String }), reply: reply({ revision: Schema.Int, place: Schema.String, moved: Schema.Int }), up: (r) => r.edits.length ? r : { answer: { revision: r.baseRevision ?? 9, place: r.place } }, down: ({ moved, ...r }) => r },   // an empty list was fine then, and did nothing
]
/** Goes up one version at a time. A step may answer by itself, when the newest form has no way to ask for what was allowed then. */
function call(date, request) {
  const from = versions.findIndex((v) => v.date === date); let at = from, now = parse(versions[from].input)(request)
  while (at < versions.length - 1) { const next = versions[at + 1].up(now); if (next.answer) { now = next.answer; break } now = next; at++ }
  const reached = at === versions.length - 1; if (reached) now = inside(parse(versions.at(-1).input)(now))
  return versions.slice(from + 1, at + 1).reduceRight((r, v) => v.down(r), now)
}
const recorded = [['2027-01-15', { edits: ['a'], row: 14 }, { revision: 9, row: 14 }], ['2027-06-01', { edits: ['a', 'b'], place: 'A3' }, { revision: 9, place: 'A3' }], ['2028-02-01', { edits: ['a'], place: 'A3' }, { revision: 9, moved: 1, place: 'A3' }]]
let kept = 0
for (const [date, request, answer] of recorded) { const got = call(date, request), sorted = (o) => JSON.stringify(Object.entries(o).sort()); if (sorted(got) === sorted(answer) && fits(versions.find((v) => v.date === date).reply)(got)) kept++; else problem(`${date}: ${JSON.stringify(got)}`) }
console.log(`Recorded requests from old versions, answered as before: ${kept} of ${recorded.length}`)
// The recorded ones are few. So we also send anything that an old version allowed, right up to its limits.
let sent = 0
for (const v of versions) { const form = jsonSchema(v.input, 'input'); for (let i = 0; i < 500; i++) { const request = value(form, i % 2); if (!fits(v.input)(request)) continue; sent++; try { if (!fits(v.reply)(call(v.date, request))) throw new Error('wrong form of reply') } catch (error) { problem(`${v.date} ${JSON.stringify(request)}: ${error.message.slice(0, 120)}`); break } } }
console.log(`Random requests that an old version allowed: ${sent}, all answered in their own form`)
const saved = versions[2].down; versions[2].down = ({ place, ...r }) => r   // a broken converter must be noticed
let noticed = false; try { noticed = JSON.stringify(call('2027-06-01', recorded[1][1])) !== JSON.stringify(recorded[1][2]) } catch { noticed = true } versions[2].down = saved
if (!noticed) problem('a broken converter went unnoticed')
console.log(`A converter broken on purpose: ${noticed ? 'noticed' : 'MISSED'}\n\n${problems} problems`)
process.exitCode = problems ? 1 : 0
