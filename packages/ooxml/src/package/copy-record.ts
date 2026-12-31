import { Result } from 'effect'
import { attempt } from '../xml/attempt.ts'
import { BrokenXml } from '../xml/damage.ts'
import { attribute, element, elementsOf, textOf, withChildren, type Element } from '../xml/element.ts'
import { textOfBytes } from '../xml/encoding.ts'
import { readXml } from '../xml/read.ts'
import { OfficePackage, relationsPath, resolvePath } from './office-package.ts'
import { unpacking, unzipped } from './fast-zip.ts'
import { listedIn, withEntries } from './zip-entries.ts'

const name = 'AgentOfficeCopy',
  usual = 'docProps/custom.xml',
  types = '[Content_Types].xml',
  kind = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties'
const namespaces: Readonly<Record<'xmlns' | 'xmlns:vt', string>> = {
  xmlns: 'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties',
  'xmlns:vt': 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes',
}
const allowed = /^g_[0-9A-Za-z]{8,64}$/,
  mostRead = 1_000_000

const isOurs = (property: Element): boolean => attribute(property, 'name') === name
function partsIn(bytes: Uint8Array, wanted: ReadonlySet<string>, largest: number): ReadonlyMap<string, Uint8Array> {
  const plain = (path: string): string => path.replace(/^\//, '')
  return new Map(
    [...unzipped(bytes, (f) => wanted.has(plain(f.name)) && f.originalSize <= largest)].map(([path, data]) => [
      plain(path),
      data,
    ]),
  )
}
function placeIn(bytes: Uint8Array, largest: number): string | undefined {
  const top = relationsPath(''),
    data = partsIn(bytes, new Set([top]), largest).get(top),
    relation =
      data === undefined
        ? undefined
        : elementsOf(readXml(textOfBytes(data))).find((r) =>
            (attribute(r, 'Type') ?? '').endsWith('/custom-properties'),
          )
  return relation === undefined ? undefined : resolvePath('', attribute(relation, 'Target') ?? '')
}
const readable = (pack: OfficePackage, path: string): Element | undefined =>
  Result.getOrUndefined(attempt(() => pack.xml(path), BrokenXml))
export function withCopyRecord(bytes: Uint8Array, id: string): Uint8Array {
  const there = placeIn(bytes, Infinity),
    path = there ?? usual,
    small = new OfficePackage(partsIn(bytes, new Set([types, relationsPath(''), path]), Infinity)),
    now = readable(small, path) ?? element('Properties', namespaces),
    others = elementsOf(now).filter((p) => !isOurs(p))
  const pid = others.reduce((most, p) => Math.max(most, Number(attribute(p, 'pid') ?? 1)), 1) + 1,
    property = element('property', { fmtid: '{D5CDD505-2E9C-101B-9397-08002B2CF9AE}', pid, name }, [
      element('vt:lpwstr', {}, [id]),
    ])
  small.setXml(
    path,
    withChildren({ ...now, attributes: { ...now.attributes, 'xmlns:vt': namespaces['xmlns:vt'] } }, [
      ...others,
      property,
    ]),
    'application/vnd.openxmlformats-officedocument.custom-properties+xml',
  )
  if (there === undefined) small.relate('', kind, path)
  const added = small.save(),
    quick = withEntries(bytes, added)
  if (quick !== undefined) return quick
  const whole = OfficePackage.open(bytes)
  for (const part of small.paths) {
    const data = small.bytes(part)
    if (data !== undefined) whole.setBytes(part, data)
  }
  return whole.save(1)
}
export function copyRecordIn(bytes: Uint8Array): string | undefined {
  const found = (): string | undefined => {
    const path = placeIn(bytes, mostRead),
      data = path === undefined ? undefined : partsIn(bytes, new Set([path]), mostRead).get(path),
      ours = data === undefined ? undefined : elementsOf(readXml(textOfBytes(data))).find(isOurs),
      id = ours === undefined ? '' : textOf(ours).trim()
    return allowed.test(id) ? id : undefined
  }
  return Result.getOrUndefined(
    Result.flatMap(
      unpacking(() => attempt(found, BrokenXml)),
      (read) => read,
    ),
  )
}
export const contentsOf = (bytes: Uint8Array): string | undefined =>
  listedIn(bytes)
    ?.filter((entry) => !entry.startsWith('docProps/core.xml '))
    .join('\n')
