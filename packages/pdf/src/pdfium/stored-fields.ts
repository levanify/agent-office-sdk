const name = String.raw`\/[^\s/<>[\]()]*`
const plain = String.raw`\d+ \d+ R\b|[^\s/<>[\]()]+`
const space = String.raw`\s*`

function past(pattern: string, text: string, at: number): number | undefined {
  const matcher = new RegExp(pattern, 'y')
  matcher.lastIndex = at
  return matcher.test(text) ? matcher.lastIndex : undefined
}

function endOfText(text: string, from: number): number | undefined {
  let depth = 0
  for (let at = from; at < text.length; at++) {
    const letter = text[at]
    if (letter === '\\') at++
    else if (letter === '(') depth++
    else if (letter === ')' && --depth === 0) return at + 1
  }
  return undefined
}

function endOfList(text: string, from: number, close: string): number | undefined {
  let at: number | undefined = from
  while (at !== undefined) {
    at = past(space, text, at) ?? at
    if (text.startsWith(close, at)) return at + close.length
    if (at >= text.length) return undefined
    at = endOfValue(text, at)
  }
  return undefined
}

function endOfValue(text: string, at: number): number | undefined {
  if (text.startsWith('<<', at)) return endOfList(text, at + 2, '>>')
  const first = text[at]
  if (first === '[') return endOfList(text, at + 1, ']')
  if (first === '(') return endOfText(text, at)
  if (first === '<') {
    const end = text.indexOf('>', at)
    return end < 0 ? undefined : end + 1
  }
  return past(first === '/' ? name : plain, text, at)
}

export interface StoredFields {
  readonly start: string
  readonly fields: ReadonlyMap<string, string>
  readonly end: string
}

export function storedFields(text: string): StoredFields | undefined {
  const open = /^\d+ \d+ obj\s*<</.exec(text)?.[0]
  if (open === undefined) return undefined
  const fields = new Map<string, string>()
  let at = open.length
  for (;;) {
    at = past(space, text, at) ?? at
    if (text.startsWith('>>', at)) return { start: open, fields, end: text.slice(at) }
    const keyEnd = past(name, text, at)
    if (keyEnd === undefined || text[at] !== '/') return undefined
    const from = past(space, text, keyEnd) ?? keyEnd
    const to = endOfValue(text, from)
    if (to === undefined) return undefined
    fields.set(text.slice(at, keyEnd), text.slice(from, to))
    at = to
  }
}

export function fieldsText({ start, fields, end }: StoredFields): string {
  return start + [...fields].map(([key, value]) => `${key} ${value}`).join(' ') + end
}

export function merged(from: string, to: string, current: string): string | undefined {
  const [old, next, now] = [storedFields(from), storedFields(to), storedFields(current)]
  if (old === undefined || next === undefined || now === undefined) return undefined
  if (/\bstream\b/.test(old.end + next.end + now.end)) return undefined
  const fields = new Map(now.fields)
  for (const key of new Set([...old.fields.keys(), ...next.fields.keys()])) {
    const value = next.fields.get(key)
    if (old.fields.get(key) === value) continue
    if (now.fields.get(key) !== old.fields.get(key)) return undefined
    if (value === undefined) fields.delete(key)
    else fields.set(key, value)
  }
  return fieldsText({ ...now, fields })
}
