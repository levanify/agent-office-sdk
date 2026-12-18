import { bytesOfText, elementsOf, isElement, mapElements, packFiles, readXml, textOfBytes, unpackFiles, withAttributes, writeXml, type Element, type Node } from '@office/ooxml'

export type ByHand = (path: string, tree: Element) => Element
export interface Rewriting { readonly renumbers?: boolean; readonly program?: 'PowerPoint' | 'LibreOffice'; readonly byHand?: ByHand; readonly drops?: RegExp }
const creation = '{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}', rowName = '{0D108BD9-81ED-4DB2-BD59-A6C34878D82A}'
const folders: readonly (readonly [RegExp, string])[] = [
  [/^ppt\/slides\/[^/]+\.xml$/, 'ppt/slides/slide#.xml'], [/^ppt\/charts\/[^/]+\.xml$/, 'ppt/charts/chart#.xml'], [/^ppt\/notesSlides\/[^/]+\.xml$/, 'ppt/notesSlides/notesSlide#.xml'], [/^ppt\/media\/.+(\.\w+)$/, 'ppt/media/image#$1'],
  [/^ppt\/embeddings\/.+(\.\w+)$/, 'ppt/embeddings/Microsoft_Excel_Sheet#$1'], [/^ppt\/notesMasters\/[^/]+\.xml$/, 'ppt/notesMasters/notesMaster#.xml'], [/^ppt\/theme\/[^/]+\.xml$/, 'ppt/theme/theme#.xml'],
]
const relationsOf = (path: string): string => path.replace(/([^/]*)$/, '_rels/$1.rels')
const el = (name: string, attributes: Readonly<Record<string, string>>, ...children: readonly Node[]): Element => ({ name, attributes, children })
const named = (e: Element, name: string): readonly Element[] => elementsOf(e).filter((c) => c.name === name)
const resolved = (from: string, target: string): string => (target.startsWith('/') ? target.slice(1) : target.split('/').reduce<readonly string[]>((at, step) => (step === '..' ? at.slice(0, -1) : [...at, step]), from.split('/').slice(0, -1)).join('/'))

function splitRuns(p: Element): Element {
  const children = p.children.flatMap((c): readonly Node[] => {
    const text = isElement(c) && c.name === 'a:r' ? textOfRun(c) : ''
    if (!isElement(c) || text.length < 4) return [c]
    const at = Math.floor(text.length / 2), part = (words: string, more: Readonly<Record<string, string>>): Element => {
      const own = named(c, 'a:rPr')[0] ?? el('a:rPr', {})
      return el('a:r', {}, withAttributes(own, { ...(own.attributes['lang'] === undefined ? { lang: 'en-GB' } : {}), ...more }), el('a:t', {}, words))
    }
    return [part(text.slice(0, at), { dirty: '0' }), part(text.slice(at), { dirty: '0', err: '1' })]
  })
  return { ...p, children }
}
const textOfRun = (run: Element): string => named(run, 'a:t').flatMap((t) => t.children.filter((c) => typeof c === 'string')).join('')
const extended = (e: Element, uri: string, inside: Element): Element => ({ ...e, children: [...e.children.filter((c) => !isElement(c) || c.name !== 'a:extLst'), el('a:extLst', {}, el('a:ext', { uri }, inside))] })
function spelledOut(tree: Element, path: string): Element {
  let count = 0
  const own = path.startsWith('ppt/slides/'), id = (): string => `{0000${(++count).toString(16).padStart(4, '0')}-1111-4222-8333-${path.length.toString(16).padStart(12, '0')}}`
  return mapElements(tree, (e) => {
    const clean: Element = { ...e, attributes: Object.fromEntries(Object.entries(e.attributes).filter(([n]) => !n.startsWith('office:') && n !== 'xmlns:office')), children: e.children }
    if (!own) return clean
    switch (clean.name) {
      case 'a:p': return splitRuns(clean)
      case 'p:sp': return JSON.stringify(clean).includes('"p:ph"') ? mapElements(clean, (c) => (c.name === 'a:bodyPr' && elementsOf(c).length === 0 ? { ...c, children: [el('a:normAutofit', {})] } : c)) : clean
      case 'p:cNvPr': return clean.attributes['id'] === '1' ? clean : extended(clean, creation, el('a16:creationId', { 'xmlns:a16': 'http://schemas.microsoft.com/office/drawing/2014/main', id: id() }))
      case 'a:gridCol': return extended(clean, '{9D8B030D-6E8A-4147-A177-3AD203B41FA5}', el('a16:colId', { 'xmlns:a16': 'http://schemas.microsoft.com/office/drawing/2014/main', val: String(1000 + ++count) }))
      case 'a:tr': return extended(clean, rowName, el('a16:rowId', { 'xmlns:a16': 'http://schemas.microsoft.com/office/drawing/2014/main', val: String(2000 + ++count) }))
      default: return clean
    }
  })
}
function withOtherNumbers(tree: Element): Element {
  const numbers = new Map<string, string>()
  mapElements(tree, (e) => { const { id } = e.attributes; if (e.name === 'p:cNvPr' && id !== undefined && id !== '1') numbers.set(id, String(700 - numbers.size * 3)); return e })
  return mapElements(tree, (e) => {
    const renumbered = (name: string): Element => { const next = numbers.get(e.attributes[name] ?? ''); return next === undefined ? e : withAttributes(e, { [name]: next }) }
    return e.name === 'p:cNvPr' || e.name === 'a:stCxn' || e.name === 'a:endCxn' ? renumbered('id') : 'spid' in e.attributes ? renumbered('spid') : e
  })
}

export function rewrittenByOffice(bytes: Uint8Array, { renumbers = false, program = 'PowerPoint', byHand = (_, tree) => tree, drops = /^customXml\// }: Rewriting = {}): Uint8Array {
  const files = new Map([...unpackFiles(bytes)].filter(([path]) => !drops.test(path) && !path.startsWith('[') && !path.endsWith('.rels'))), counts = new Map<string, number>(), names = new Map<string, string>(), all = unpackFiles(bytes)
  const nameFor = (path: string): string => { const found = folders.find(([like]) => like.test(path)); if (found === undefined) return path; const n = (counts.get(found[1]) ?? 0) + 1; counts.set(found[1], n); return path.replace(found[0], found[1].replace('#', String(n))) }
  for (const path of [...files.keys()].reverse()) names.set(path, nameFor(path))
  const types = readXml(textOfBytes(all.get('[Content_Types].xml') ?? new Uint8Array())), out: (readonly [string, Uint8Array])[] = []
  const put = (path: string, tree: Element): void => { out.push([path, bytesOfText(writeXml(tree))]) }
  const typeOf = (path: string): string => elementsOf(types).find((e) => e.attributes['PartName'] === `/${path}`)?.attributes['ContentType'] ?? elementsOf(types).find((e) => e.attributes['Extension']?.toLowerCase() === path.split('.').at(-1)?.toLowerCase())?.attributes['ContentType'] ?? 'application/xml'
  const relations = (path: string): ReadonlyMap<string, string> => {
    const held = all.get(path === '' ? '_rels/.rels' : relationsOf(path)), ids = new Map<string, string>()
    if (held === undefined) return ids
    const kept = elementsOf(readXml(textOfBytes(held))).filter((r) => r.attributes['TargetMode'] === 'External' || files.has(resolved(path, r.attributes['Target'] ?? ''))).reverse()
    const list = kept.map((r, i) => { const id = `rId${i + 1002}`; ids.set(r.attributes['Id'] ?? '', id); return el('Relationship', { ...r.attributes, Id: id, ...(r.attributes['TargetMode'] === 'External' ? {} : { Target: `/${names.get(resolved(path, r.attributes['Target'] ?? '')) ?? ''}` }) }) })
    put(path === '' ? '_rels/.rels' : relationsOf(names.get(path) ?? path), el('Relationships', { xmlns: 'http://schemas.openxmlformats.org/package/2006/relationships' }, ...list))
    return ids
  }
  relations('')
  for (const [path, held] of [...files].reverse()) {
    const name = names.get(path) ?? path, ids = relations(path)
    if (path === 'docProps/app.xml') { put(name, el('Properties', { xmlns: 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties' }, el('TotalTime', {}, '3'), el('Application', {}, program === 'PowerPoint' ? 'Microsoft Macintosh PowerPoint' : 'LibreOffice/25.8'))); continue }
    if (!path.endsWith('.xml')) { out.push([name, held]); continue }
    const linked = mapElements(readXml(textOfBytes(held)), (e) => withAttributes(e, Object.fromEntries(Object.entries(e.attributes).flatMap(([n, v]) => (n.startsWith('r:') && ids.has(v) ? [[n, ids.get(v)]] : [])))))
    const changed = byHand(path, linked), spelled = program === 'PowerPoint' ? spelledOut(changed, path) : changed
    put(name, renumbers && path.startsWith('ppt/slides/') ? withOtherNumbers(spelled) : spelled)
  }
  const overrides = [...names].filter(([path]) => elementsOf(types).some((e) => e.attributes['PartName'] === `/${path}`)).map(([path, name]) => el('Override', { PartName: `/${name}`, ContentType: typeOf(path) }))
  const contentTypes = el('Types', { xmlns: 'http://schemas.openxmlformats.org/package/2006/content-types' }, ...elementsOf(types).filter((e) => e.name === 'Default'), ...overrides)
  return packFiles([{ path: '[Content_Types].xml', bytes: bytesOfText(writeXml(contentTypes)), squeeze: true }, ...out.map(([path, held]) => ({ path, bytes: held, squeeze: true }))])
}
