import { describe, expect, it } from 'vitest'
import { canonicalXml } from './canonical.ts'
import { elementsOf, type Element } from './element.ts'
import { isDeclaration, nameOf, namesIn, outside, scopeIn, type Scope } from './meaning.ts'
import { readXml } from './read.ts'

const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', cells = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006', xsi = 'http://www.w3.org/2001/XMLSchema-instance'
function meant(e: Element, outer: Scope = outside): unknown {
  const scope = scopeIn(e, outer), full = (name: string, bare: string): string => { const { prefix, local } = nameOf(name); return `{${prefix === '' ? bare : scope.get(prefix) ?? `?${prefix}`}}${local}` }, name = full(e.name, scope.get('') ?? '')
  const said = (key: string, value: string): string => {
    const { prefix, local } = nameOf(key), kind = namesIn(name.slice(1).replace('}', ' '), prefix === '' ? '' : scope.get(prefix) ?? '', local)
    return kind === undefined ? value : value.trim().split(/\s+/).map((v) => (kind === 'prefixes' ? scope.get(v) ?? `?${v}` : full(v, ''))).join(' ')
  }
  return [name, Object.entries(e.attributes).filter(([key]) => !isDeclaration(key)).map(([key, value]) => [full(key, ''), said(key, value)]).sort(([a = ''], [b = '']) => (a < b ? -1 : 1)), e.children.map((c) => (typeof c === 'string' ? c : meant(c, scope)))]
}
const spaces = (e: Element, seen = new Map<string, Set<string>>()): ReadonlyMap<string, ReadonlySet<string>> => { for (const [key, value] of Object.entries(e.attributes)) if (key.startsWith('xmlns:')) seen.set(key, new Set([...(seen.get(key) ?? []), value])); for (const c of elementsOf(e)) spaces(c, seen); return seen }
const cases: readonly (readonly [string, string])[] = [
  ['one prefix for two owners', `<w:document xmlns:w="${word}" xmlns:mc="${mc}"><w:p xmlns:zz="urn:one" mc:Ignorable="zz" zz:field="1"/><w:p xmlns:zz="urn:two" mc:Ignorable="zz" zz:field="2"><zz:more zz:a="3"/></w:p></w:document>`],
  ['one prefix for two owners, one inside the other', `<w:document xmlns:w="${word}" xmlns:zz="urn:one"><w:p zz:field="1"><w:r xmlns:zz="urn:two" zz:field="2"/><w:r zz:field="1"/></w:p></w:document>`],
  ['two prefixes for one owner', `<w:document xmlns:w="${word}" xmlns:q="${word}" xmlns:a1="urn:one" xmlns:a2="urn:one"><q:p a1:x="1" a2:y="2"/></w:document>`],
  ['a known prefix with another owner', `<d xmlns="${word}" xmlns:a="urn:mine" a:x="1"><a:p/><p a:y="1"/></d>`],
  ['a made prefix that the file uses as well', `<w:document xmlns:w="${word}" xmlns:a="urn:mine" xmlns:n1="urn:n1" xmlns:n2="urn:n2" n1:x="1"><a:p n2:y="2"/></w:document>`],
  ['lists of names and prefixes', `<w:document xmlns:w="${word}" xmlns:c="${mc}" xmlns:a="urn:one" xmlns:w14="urn:two" c:Ignorable=" a  w14 " c:MustUnderstand="a" c:ProcessContent="a:* w14:p" c:PreserveElements="a:x" c:PreserveAttributes="w14:*"><c:AlternateContent><c:Choice Requires="a w14"/><c:Fallback/></c:AlternateContent></w:document>`],
  ['the kind of a value', `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:a="http://purl.org/dc/terms/" xmlns:i="${xsi}"><a:created i:type="a:W3CDTF">2026</a:created></cp:coreProperties>`],
  ['attributes of the plain owner', `<x:worksheet xmlns:x="${cells}" xmlns:mc="${mc}" mc:Ignorable="x"><x:c x:r="A1" r="A2"/></x:worksheet>`],
  ['elements without an owner', `<worksheet xmlns="${cells}" xmlns:a="urn:mine"><ext><mine xmlns=""><deep><c xmlns="${cells}"/></deep></mine><a:b/></ext><c/></worksheet>`],
  ['two plain owners', `<worksheet xmlns="${cells}"><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Company/></Properties><c/></worksheet>`],
  ['a strict file', '<s:worksheet xmlns:s="http://purl.oclc.org/ooxml/spreadsheetml/main" xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships"><s:drawing r:id="rId1"/></s:worksheet>'],
]
describe('prefixes of XML names', () => {
  it.each(cases)('F05 keeps what is meant with %s, and gives each prefix one owner', (_what, text) => {
    const before = readXml(text), after = readXml(canonicalXml(text))
    expect(meant(after)).toEqual(meant(before))
    for (const [prefix, owners] of spaces(after)) expect([prefix, owners.size]).toEqual([prefix, 1])
    expect(canonicalXml(canonicalXml(text))).toBe(canonicalXml(text))
  })
})
