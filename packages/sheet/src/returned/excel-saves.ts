import { bytesOfText, OfficePackage } from '@office/ooxml'

export interface Habits { readonly styles?: boolean; readonly texts?: boolean; readonly shared?: boolean; readonly names?: boolean; readonly heights?: boolean; readonly results?: ReadonlyMap<string, string> }
const isSheet = (path: string): boolean => /^xl\/worksheets\/[^/]+\.xml$/i.test(path)
const everyTag = (text: string, name: string, change: (tag: string) => string): string => text.replace(new RegExp(`<${name}(?=[\\s/>])[^>]*>`, 'g'), change)
const renumbered = (tag: string, attribute: string, number: (n: number) => number): string => tag.replace(new RegExp(`(\\s${attribute}=")(\\d+)(")`), (_, before: string, n: string, after: string) => `${before}${number(Number(n))}${after}`)
const items = (text: string, name: string): readonly string[] => text.match(new RegExp(`<${name}(?=[\\s/>])(?:[^>]*/>|.*?</${name}>)`, 'gs')) ?? []
type Parts<T = string> = ReadonlyMap<string, T>
function otherStyles(before: Parts): Parts {
  const files = new Map(before)
  const styles = files.get('xl/styles.xml') ?? '', block = /<cellXfs[^>]*>(.*?)<\/cellXfs>/s.exec(styles)?.[1] ?? '', all = items(block, 'xf'), [first = '', ...rest] = all, count = all.length
  const number = (n: number): number => (n === 0 || n >= count ? n : count - n)
  files.set('xl/styles.xml', styles.replace(block, [first, ...rest.reverse()].join('')))
  for (const [path, text] of files) if (isSheet(path)) files.set(path, everyTag(everyTag(everyTag(text, 'c', (t) => renumbered(t, 's', number)), 'row', (t) => renumbered(t, 's', number)), 'col', (t) => renumbered(t, 'style', number)))
  return files
}
function otherTexts(before: Parts): Parts {
  const files = new Map(before)
  const text = files.get('xl/sharedStrings.xml'), all = text === undefined ? [] : items(text, 'si'), [first] = all
  if (text === undefined || first === undefined) return before
  const from = text.indexOf(first), to = text.lastIndexOf('</si>') < 0 ? text.lastIndexOf('</sst>') : text.lastIndexOf('</sst>')
  files.set('xl/sharedStrings.xml', `${text.slice(0, from)}${[...all].reverse().join('')}${text.slice(to)}`)
  for (const [path, sheet] of files) if (isSheet(path)) files.set(path, sheet.replace(/(<c(?=\s)[^>]*\st="s"[^>]*>\s*<v>)(\d+)\s*(<\/v>)/g, (_, before: string, n: string, after: string) => `${before}${all.length - 1 - Number(n)}${after}`))
  return files
}
const below = (formula: string): string => formula.replace(/(\$?[A-Z]{1,3})(\$?)(\d+)/g, (_, column: string, fixed: string, row: string) => `${column}${fixed}${fixed === '$' ? row : Number(row) + 1}`)
function sharedFormulas(text: string): string {
  if (text.includes('t="shared"')) return text
  const cell = /<c(?=\s)[^>]*\sr="([A-Z]+)(\d+)"[^>]*>\s*<f>([^<]*)<\/f>/g, found = new Map([...text.matchAll(cell)].filter((m) => /^[A-Z0-9+\-*/().:$]+$/.test(m[3] ?? '')).map((m) => [`${m[1]}${m[2]}`, m[3] ?? '']))
  const groups = new Map<string, { readonly group: number; readonly last: number; readonly isFirst: boolean }>()
  let next = 0
  for (const [at, formula] of found) {
    const column = at.replace(/\d+/, ''), row = Number(at.replace(/\D+/, ''))
    if (groups.has(at)) continue
    let last = row, said = formula
    while (found.get(`${column}${last + 1}`) === below(said)) { last++; said = below(said) }
    if (last === row) continue
    for (let r = row; r <= last; r++) groups.set(`${column}${r}`, { group: next, last, isFirst: r === row })
    next++
  }
  return text.replace(cell, (all, column: string, row: string, formula: string) => {
    const its = groups.get(`${column}${row}`)
    return its === undefined ? all : all.replace(/<f>[^<]*<\/f>/, () => its.isFirst ? `<f t="shared" ref="${column}${row}:${column}${its.last}" si="${its.group}">${formula}</f>` : `<f t="shared" si="${its.group}"/>`)
  })
}
function otherHeights(text: string): string {
  return everyTag(text, 'row', (tag) => (/\sht=/.test(tag) ? tag : tag.replace(/(\/?)>$/, ' ht="15.6" thickBot="1"$1>')))
}
const newResults = (text: string, results: ReadonlyMap<string, string>): string => text.replace(/<c(?=\s)[^>]*\sr="([A-Z]+\d+)"[^>]*>(?:(?!<\/c>).)*<\/c>/gs, (all, at: string) => { const value = results.get(at); return value === undefined ? all : all.replace(/\st="\w+"/, '').replace(/<v>[^<]*<\/v>|<\/c>/, (end) => `<v>${value}</v>${end === '</c>' ? end : ''}`) })
function otherNames(files: Parts<string | Uint8Array>): Parts<string | Uint8Array> {
  const move = (path: string): string => path.replace(/(worksheets\/(?:_rels\/)?sheet|drawings\/(?:_rels\/)?drawing|charts\/(?:_rels\/)?chart|tables\/table|pivotTables\/(?:_rels\/)?pivotTable|pivotCache\/(?:_rels\/)?pivotCacheDefinition|media\/image)(\d+)(?=\.)/i, (_, before: string, n: string) => `${before}${Number(n) + 40}`)
  return new Map([...files].map(([path, content]): readonly [string, string | Uint8Array] => [move(path), typeof content === 'string' && (path.endsWith('.rels') || path === '[Content_Types].xml') ? content.replace(/(?:Target|PartName)="[^"]*"/g, move) : content]))
}
export function savedByExcel(bytes: Uint8Array, { styles = true, texts = true, shared = true, names = true, heights = true, results }: Habits = {}): Uint8Array {
  const before = OfficePackage.open(bytes), first = new Map(before.paths.filter((p) => /\.(xml|rels)$/.test(p)).map((p) => [p, before.text(p) ?? '']))
  const styled = styles ? otherStyles(first) : first, words = new Map(texts ? otherTexts(styled) : styled)
  for (const [path, text] of words) if (isSheet(path)) {
    const said = results === undefined ? text : newResults(text, results), group = shared ? sharedFormulas(said) : said
    words.set(path, heights ? otherHeights(group) : group)
  }
  const all = new Map(before.paths.map((p): readonly [string, string | Uint8Array] => [p, words.get(p) ?? before.bytes(p) ?? new Uint8Array()])), moved = names ? otherNames(all) : all
  return new OfficePackage(new Map([...moved].map(([p, content]) => [p, typeof content === 'string' ? bytesOfText(content) : content]))).save(1)
}
