// Says what a change to a contract does to customers who already use it. Direction matters:
// what they send may only be accepted more widely, and what we send may only be promised more narrowly.
// It understands the few words of JSON Schema that our contract uses, and refuses to judge anything else.
const list = (x) => x === undefined ? undefined : [x].flat()
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b)
/** Only what was written there. `x.constructor` is there in every object, and a customer may have a field with that name. */
const has = Object.hasOwn, own = (o, k) => o !== undefined && has(o, k) ? o[k] : undefined
const lower = ['minLength', 'minItems'], upper = ['maxLength', 'maxItems'], bounds = ['minimum', 'exclusiveMinimum', 'maximum', 'exclusiveMaximum'], fixed = ['pattern', 'format', 'const', 'multipleOf', 'uniqueItems']
const notes = new Set(['$schema', 'default', 'description', 'title', 'examples'])
/** Every word we understand, and what may stand after it. Anything else makes the whole description one that we cannot judge. */
const number = (v) => typeof v === 'number', text = (v) => typeof v === 'string', texts = (v) => Array.isArray(v) && v.every(text), schema = (v) => v !== null && typeof v === 'object' && !Array.isArray(v)
const types = ['string', 'number', 'integer', 'boolean', 'null', 'array', 'object']
const understood = { type: (v) => list(v).length > 0 && list(v).every((t) => types.includes(t)), enum: (v) => Array.isArray(v) && v.length > 0, properties: (v) => schema(v) && Object.values(v).every(schema), required: texts, additionalProperties: (v) => v === false || schema(v), items: schema, anyOf: (v) => Array.isArray(v) && v.length > 0 && v.every(schema), 'x-known': texts, 'x-forms': (v) => text(v?.by) && schema(v.forms) && Object.values(v.forms).every(texts), pattern: text, format: text, const: (v) => !schema(v) && !Array.isArray(v), multipleOf: number, uniqueItems: (v) => typeof v === 'boolean', ...Object.fromEntries([...lower, ...upper, ...bounds].map((k) => [k, number])) }
/** Looked at first and all the way down, also where the two sides have nothing to compare. */
export function unclear(s, at = '') {
  if (!schema(s)) return [`${at}: is ${JSON.stringify(s)}, where a description belongs`]
  const why = Object.entries(s).filter(([k, v]) => !notes.has(k) && !own(understood, k)?.(v)).map(([k]) => `${at}: uses "${k}" in a way`)
  if (why.length) return why
  if (s.anyOf) why.push(...Object.keys(s).filter((k) => k !== 'anyOf' && !notes.has(k)).map((k) => `${at}: uses "${k}" beside a choice`))
  const inside = [...Object.entries(s.properties ?? {}).map(([k, v]) => [v, `${at}.${k}`]), ...(s.items ? [[s.items, `${at}[]`]] : []), ...(schema(s.additionalProperties) ? [[s.additionalProperties, `${at}.*`]] : []), ...(s.anyOf ?? []).map((v) => [v, `${at}|`])]
  return [...why, ...inside.flatMap(([v, where]) => unclear(v, where))]
}
/** Every type a schema allows. An integer is also a number. */
const accepts = (wide, narrow) => wide === undefined || narrow !== undefined && narrow.every((t) => wide.includes(t) || t === 'integer' && wide.includes('number'))
const more = (a, b) => a > b, less = (a, b) => a < b
/** The strictest limit on one side: the number, and whether the number itself is left out. */
const limit = (s, at, beyond, stricter) => [[s[at], 0], [s[beyond], 1]].filter(([n]) => n !== undefined).reduce((a, b) => !a || stricter(b[0], a[0]) || b[0] === a[0] && b[1] > a[1] ? b : a, undefined)
const fits = (wide, narrow, stricter) => !wide || !!narrow && (stricter(narrow[0], wide[0]) || narrow[0] === wide[0] && narrow[1] >= wide[1])
const isMap = (s) => typeof s.additionalProperties === 'object' && Object.keys(s.additionalProperties).length > 0
const holds = (s, type) => list(s.type) === undefined || list(s.type).includes(type)
/** Keys that only matter for one type. `maxLength` says nothing about a number. */
const about = { minLength: 'string', maxLength: 'string', pattern: 'string', format: 'string', minItems: 'array', maxItems: 'array', uniqueItems: 'array' }

/** `wide` must accept everything that `narrow` does. For input, the new one is wide. For replies, the old one is. */
function mustAccept(wide, narrow, at, say) {
  if (wide.anyOf || narrow.anyOf) {
    const choices = wide.anyOf ?? [wide]
    for (const option of narrow.anyOf ?? [narrow]) if (!choices.some((c) => { let ok = true; mustAccept(c, option, at, () => { ok = false }); return ok })) say(`${at}${label(option)}`, 'a form that was allowed is not accepted any more')
    return
  }
  if (!accepts(list(wide.type), list(narrow.type))) say(at, `the type ${list(narrow.type) ?? 'anything'} does not fit ${list(wide.type)}`)
  if (wide.enum) { const extra = (narrow.enum ?? (narrow.const !== undefined ? [narrow.const] : undefined))?.filter((v) => !wide.enum.includes(v)); if (!extra) say(at, 'is limited to fixed words on one side only'); else if (extra.length) say(at, `"${extra.join('", "')}" is not known on the other side`) }
  const matters = (k) => !about[k] || holds(narrow, about[k])
  for (const k of lower) if (wide[k] !== undefined && matters(k) && !(narrow[k] >= wide[k])) say(at, `${k} differs`)
  for (const k of upper) if (wide[k] !== undefined && matters(k) && !(narrow[k] <= wide[k])) say(at, `${k} differs`)
  if (!fits(limit(wide, 'minimum', 'exclusiveMinimum', more), limit(narrow, 'minimum', 'exclusiveMinimum', more), more)) say(at, 'the lowest number differs')
  if (!fits(limit(wide, 'maximum', 'exclusiveMaximum', less), limit(narrow, 'maximum', 'exclusiveMaximum', less), less)) say(at, 'the highest number differs')
  for (const k of fixed) if (wide[k] !== undefined && !(k === 'uniqueItems' && wide[k] === false) && matters(k) && !same(wide[k], narrow[k])) say(at, `${k} differs`)
  if (wide.items && holds(narrow, 'array')) mustAccept(wide.items, narrow.items ?? {}, `${at}[]`, say)
  if (!holds(narrow, 'object')) return
  const knows = wide.properties ?? {}, gets = narrow.properties ?? {}, closed = wide.additionalProperties === false, open = narrow.additionalProperties !== false
  for (const name of wide.required ?? []) if (!narrow.required?.includes(name)) say(`${at}.${name}`, 'is needed on one side and may be missing on the other')
  for (const name of Object.keys(gets)) if (has(knows, name)) mustAccept(knows[name], gets[name], `${at}.${name}`, say); else if (closed) say(`${at}.${name}`, 'is not accepted on the other side'); else if (isMap(wide)) mustAccept(wide.additionalProperties, gets[name], `${at}.${name}`, say)
  if (closed && open) say(at, 'accepts only known fields on one side')
  // Fields without a fixed name may still have a description, such as "any name, with a number".
  if (isMap(wide) && open) mustAccept(wide.additionalProperties, isMap(narrow) ? narrow.additionalProperties : {}, `${at}.*`, say)
  // A field that one side knows and the other may fill with anything.
  if (open) for (const name of Object.keys(knows)) if (!has(gets, name)) { if (isMap(narrow)) mustAccept(knows[name], narrow.additionalProperties, `${at}.${name}`, say); else say(`${at}.${name}`, 'gets a meaning that it did not have') }
}
/** A choice is named by its fixed word, such as insertRows, so a new one in the middle moves nothing. */
const label = (s) => { const word = Object.values(s.properties ?? {}).find((p) => p.const !== undefined)?.const; return word === undefined ? `|${list(s.type) ?? 'any'}` : `|${word}` }
export function walk(schema, at, see) {
  see(schema, at)
  for (const [k, v] of Object.entries(schema.properties ?? {})) walk(v, `${at}.${k}`, see)
  if (schema.items) walk(schema.items, `${at}[]`, see)
  if (isMap(schema)) walk(schema.additionalProperties, `${at}.*`, see)
  for (const s of schema.anyOf ?? []) walk(s, `${at}${label(s)}`, see)
}
const facts = (schema) => { const found = {}; walk(schema, '', (s, at) => { found[at] = { default: s.default, description: s.description, words: s['x-known'], types: list(s.type), forms: s['x-forms'] } }); return found }
/** The places of two forms that nothing tells apart. Whatever is said about one of them may be about the other. */
export const twins = (schema) => { const found = []; walk(schema, '', (s, at) => { const names = (s.anyOf ?? []).map(label); if (new Set(names).size < names.length) found.push(at) }); return found }
/** A choice with one form left is written without the choice. Both sides are read as a choice, so that the same form has the same name. */
function alike(a, b) {
  if (!a || !b || typeof a !== 'object' || typeof b !== 'object') return [a, b]
  if (!!a.anyOf !== !!b.anyOf) return alike(a.anyOf ? a : { anyOf: [a] }, b.anyOf ? b : { anyOf: [b] })
  if (a.anyOf) { const pairs = a.anyOf.map((x) => [x, b.anyOf.find((y) => label(y) === label(x))]), done = new Map(pairs.flatMap(([x, y]) => { if (!y) return []; const [p, q] = alike(x, y); return [[x, p], [y, q]] })); const put = (s) => ({ ...s, anyOf: s.anyOf.map((x) => done.get(x) ?? x) }); return [put(a), put(b)] }
  const p = { ...a }, q = { ...b }
  if (a.items && b.items) [p.items, q.items] = alike(a.items, b.items)
  if (isMap(a) && isMap(b)) [p.additionalProperties, q.additionalProperties] = alike(a.additionalProperties, b.additionalProperties)
  if (a.properties && b.properties) { p.properties = { ...a.properties }; q.properties = { ...b.properties }; for (const n of Object.keys(a.properties)) if (has(b.properties, n)) [p.properties[n], q.properties[n]] = alike(a.properties[n], b.properties[n]) }
  return [p, q]
}
/** Is this place gone because a whole form is gone? Then there is nothing more to say about what was in it. */
const formGone = (place, after) => { const cuts = [...place.matchAll(/\||\.|\[\]/g)].map((m) => m.index), first = [...cuts.slice(1), place.length].map((end) => place.slice(0, end)).find((p) => !has(after, p)) ?? place; return first.slice(Math.max(first.lastIndexOf('.'), first.lastIndexOf('['), first.lastIndexOf('|')))[0] === '|' }

/** What we cannot read, we do not judge. */
const judged = (compareThem) => (old, now, at) => { const no = [...unclear(old), ...unclear(now)]; return no.length ? no.map((why) => ({ level: 'breaks', place: at ?? '', why: `${why}, which this check cannot judge` })) : compareThem(old, now, at) }
export const compareInput = judged((old, now, at = 'input') => {
  const found = [], [was1, is1] = alike(old, now), before = facts(was1), after = facts(is1)
  mustAccept(now, old, at, (place, why) => found.push({ level: 'breaks', place, why }))
  for (const place of [...twins(was1), ...twins(is1)]) found.push({ level: 'breaks', place: at + place, why: 'has two forms that nothing tells apart, which this check cannot judge' })
  for (const [place, was] of Object.entries(before)) if (has(after, place)) {
    if (!same(was.default, after[place].default)) found.push({ level: 'breaks', place: at + place, why: `the default was ${JSON.stringify(was.default)} and is now ${JSON.stringify(after[place].default)}` })
    if (was.description !== after[place].description) found.push({ level: 'test with agents', place: at + place, why: 'the description changed, so an agent may behave differently' })
  } else if (!formGone(place, after)) found.push({ level: 'breaks', place: at + place, why: 'was removed' })
  for (const [place, { forms }] of [...Object.entries(before), ...Object.entries(after)]) if (forms) found.push({ level: 'breaks', place: at + place, why: 'promises fields in what customers send, which this check cannot judge' })
  return found
})
export const compareReply = judged((old, now, at = 'reply') => {
  const found = [], [was1, is1] = alike(old, now), before = facts(was1), after = facts(is1), breaks = (place, why) => found.push({ level: 'breaks', place, why })
  mustAccept(old, now, at, breaks)
  for (const place of [...twins(was1), ...twins(is1)]) breaks(at + place, 'has two forms that nothing tells apart, which this check cannot judge')
  for (const [place, was] of Object.entries(before)) {
    // An optional field that is gone is allowed by the old description, and a customer may still count on it. A whole form that we stopped sending is not missed.
    if (!has(after, place)) { if (!formGone(place, after)) breaks(at + place, 'was removed'); continue }
    // Their code may test for this word. If it is renamed, that test is never true again, and nothing fails.
    const gone = (was.words ?? []).filter((w) => !after[place].words?.includes(w))
    if (gone.length) breaks(at + place, `"${gone.join('", "')}" is not sent any more`)
    // The same for a kind of value, such as a number that is now text. Never being empty is only better, and a whole number is still a number.
    const is = after[place].types, stopped = is === undefined ? [] : (was.types ?? []).filter((t) => t !== 'null' && !is.includes(t) && !(t === 'number' && is.includes('integer')))
    if (stopped.length && is.some((t) => was.types.includes(t))) breaks(at + place, `${stopped.join(' and ')} is not sent any more`)
    if (was.forms && was.forms.by !== after[place].forms?.by) breaks(at + place, `does not say any more what comes with each ${was.forms.by}`)
    else for (const [word, fields] of Object.entries(was.forms?.forms ?? {})) for (const field of fields) {
      // "cells|text" is kept by "cells", and not by "cells|text|comments". A field that may come is kept by one that always comes, and not the other way round.
      const now = own(after[place].forms.forms, word) ?? [], bare = field.replace('?', '')
      const still = now.some((f) => f.endsWith('?') ? f === field : f.split('|').every((x) => bare.split('|').includes(x)))
      if (!still) breaks(at + place, field.endsWith('?') ? `"${word}" could come with ${bare}, and cannot any more` : `"${word}" came with ${field.replaceAll('|', ' or ')}, and may now come without`)
    }
    // A field that belongs to one word tells the customer something by staying away from the others. If "missing" ever brings a value, code that looks for the value takes it for a number.
    if (was.forms && was.forms.by === after[place].forms?.by) { const bare = (list) => list.flatMap((f) => f.replace('?', '').split('|')), known = new Set(bare(Object.values(was.forms.forms).flat()))
      for (const [word, fields] of Object.entries(was.forms.forms)) for (const f of new Set(bare(own(after[place].forms.forms, word) ?? []))) if (known.has(f) && !bare(fields).includes(f)) breaks(at + place, `"${word}" never came with ${f}, and now can`) }
  }
  return found
})
/** The same promise, kept by our server. This is what it checks every reply against before sending it. Customers get the open form, which lets us add things later. We ourselves may send only what we have written down:
 *  known words, known fields, and with each word the fields that belong to it. So a missing number can never come with a value, and neither can a word with a typing mistake. */
export function strict(s) {
  if (s.anyOf) return { ...s, anyOf: s.anyOf.map(strict) }
  const out = { ...s }, { by, forms } = s['x-forms'] ?? {}
  if (s['x-known']) out.enum = s['x-known']
  if (s.items) out.items = strict(s.items)
  if (s.properties) { out.properties = Object.fromEntries(Object.entries(s.properties).map(([k, v]) => [k, strict(v)])); out.additionalProperties = isMap(s) ? strict(s.additionalProperties) : false } else if (isMap(s)) out.additionalProperties = strict(s.additionalProperties)
  if (by) { const fields = (f) => f.replace('?', '').split('|'), named = new Set(Object.values(forms).flat().flatMap(fields))
    out.anyOf = Object.entries(forms).map(([word, list]) => ({ properties: { [by]: { const: word }, ...Object.fromEntries([...named].filter((f) => !list.flatMap(fields).includes(f)).map((f) => [f, false])) }, required: [by], allOf: list.filter((f) => !f.endsWith('?')).map((f) => ({ anyOf: fields(f).map((x) => ({ required: [x] })) })) })) }
  return out
}
const rank = ['viewer', 'commenter', 'editor', 'owner']
export function compare(old, now) {
  const found = [], say = (place, why, level = 'breaks') => found.push({ level, place, why })
  for (const name of Object.keys(now)) if (!has(old, name)) say(name, 'is new', 'test with agents')
  for (const [name, was] of Object.entries(old)) {
    const is = own(now, name)
    if (!is) { say(name, 'was removed or renamed'); continue }
    if (was.kind !== is.kind) say(name, `was "${was.kind}" and is now "${is.kind}", which people have agreed to`)
    if (rank.indexOf(is.role) > rank.indexOf(was.role)) say(name, `needs the role ${is.role}, and needed ${was.role}`)
    if (rank.indexOf(is.role) < rank.indexOf(was.role)) say(name, `now allowed for ${is.role}. Someone must confirm that this is meant`, 'needs your approval')
    for (const [part, needed] of Object.entries(was.roles ?? {})) {
      const now = own(is.roles, part)
      if (now === undefined || rank.indexOf(now) > rank.indexOf(needed)) say(`${name} ${part}`, now === undefined ? 'does not say any more who may do it' : `needs the role ${now}, and needed ${needed}`)
      else if (now !== needed) say(`${name} ${part}`, `now allowed for ${now}. Someone must confirm that this is meant`, 'needs your approval')
    }
    // For a customer this is only easier. But then an edit could save without saying what it was based on, and an undo would not find it.
    if (was.input.required?.includes('request') && !is.input.required?.includes('request')) say(name, 'no longer has to say which request it belongs to. Someone must confirm that this is meant', 'needs your approval')
    if (was.does !== is.does) say(name, 'the description changed, so an agent may behave differently', 'test with agents')
    if (was.order !== is.order) say(name, `the order was "${was.order}" and is now "${is.order}"`)
    for (const code of was.errors) if (!is.errors.includes(code)) say(name, `the error "${code}" is gone`)
    for (const part of [...compareInput(was.input, is.input), ...compareReply(was.reply, is.reply)]) say(`${name}.${part.place}`, part.why, part.level)
  }
  return found
}
/** Things that cost nothing on the first day and cannot be added later without breaking someone. */
export function roomToGrow(contract) {
  const found = [], silent = (s) => !Object.keys(s).some((k) => !notes.has(k))
  for (const [name, a] of Object.entries(contract)) {
    const no = [...unclear(a.input, 'input'), ...unclear(a.reply, 'reply')]; if (no.length) { found.push(...no.map((why) => `${name}.${why}, which no check can judge`)); continue }
    // Each edit and each part of a file says who may have it. The names are the fixed words in the input.
    const parts = name === 'edit' ? a.input.properties.edits?.items?.anyOf?.map((e) => e.properties.edit.const) : a.input.properties?.what?.enum
    if (!rank.includes(a.role)) found.push(`${name}: does not say who may call it`)
    if (a.kind === 'reads' && a.input.properties?.revision && !rank.includes(own(a.roles, 'older version'))) found.push(`${name}: does not say who may read an older version, which can hold what was taken out before sharing`)
    if (a.input.properties?.reliedOn && !(a.input.required?.includes('request') && a.input.required.includes('seen') && a.reply.required?.includes('seen'))) found.push(`${name}: can save without saying what it was based on`)
    for (const part of parts ?? []) if (!rank.includes(own(a.roles, part))) found.push(`${name} ${part}: does not say who may do it`)
    if (!a.input.properties?.request || !a.reply.required?.includes('request')) found.push(`${name}: does not say which request it belongs to, so it cannot be undone or checked together with the rest`)
    if (!/^[a-zA-Z0-9_.-]{1,128}$/.test(name)) found.push(`${name}: not a name that every MCP client accepts`)
    if (a.reply.type !== 'object') found.push(`${name}: the reply must be an object, or nothing can be added to it`)
    walk(a.reply, '', (s, at) => {
      const f = s['x-forms'], known = f && s.properties?.[f.by]?.['x-known']
      if (f && (!known || !s.required?.includes(f.by))) found.push(`${name}.reply${at}: ${f.by} must be there, with its known words`)
      for (const word of known ?? []) if (!own(f.forms, word)) found.push(`${name}.reply${at}: does not say what comes with "${word}"`)
      for (const field of Object.values(f?.forms ?? {}).flat().flatMap((x) => x.replace('?', '').split('|'))) if (!own(s.properties, field)) found.push(`${name}.reply${at}: promises "${field}", and has no such field`)
      if (s.properties?.status?.['x-known'] && !f) found.push(`${name}.reply${at}: does not say what comes with each status`)
      if (s.type === 'object' && s.additionalProperties === false) found.push(`${name}.reply${at}: is closed, so a client that saved this description would reject a new field`)
      if (s.enum) found.push(`${name}.reply${at}: is a fixed list, so a client that saved it would reject a new word. Use mayGrow`)
      if (silent(s)) found.push(`${name}.reply${at}: says nothing, so no check can see it change`)
    })
    walk(a.input, '', (s, at) => {
      if (s.type === 'object' && s.additionalProperties !== false && !isMap(s)) found.push(`${name}.input${at}: is open, so a misspelled field would be ignored`)
      if (silent(s)) found.push(`${name}.input${at}: says nothing, so no check can see it change`)
    })
    // A list that says how long it can get needs no pages. Any other can outgrow one reply.
    if (Object.values(a.reply.properties ?? {}).some((s) => s.type === 'array' && s.maxItems === undefined) && !a.reply.properties.next) found.push(`${name}: returns a list without pages`)
    for (const [side, s] of [['input', a.input], ['reply', a.reply]]) for (const at of twins(s)) found.push(`${name}.${side}${at}: has two forms that nothing tells apart. Give each a fixed word`)
    if (a.kind !== 'reads' && !a.input.required?.includes('changeId')) found.push(`${name}: sending it twice would do it twice`)
    if (a.kind === 'needs a person' && !a.reply.properties?.approvalUrl) found.push(`${name}: cannot say that it is waiting for a person`)
  }
  return found
}
