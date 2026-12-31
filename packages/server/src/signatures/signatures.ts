import { Schema } from 'effect'
import { createHash, timingSafeEqual, X509Certificate } from 'node:crypto'
import {
  attribute,
  BrokenXml,
  bytesOfText,
  elementsOf,
  NotAnOfficeFile,
  OfficePackage,
  readXml,
  relationsPath,
  textOf,
  type Element,
} from '@office/ooxml'
import { canonicalText, chosenRelations, named, placedIn, within, type Placed } from './canonical-parts.ts'
import { isGenuine } from './genuine.ts'

type State = 'matches' | 'part' | 'changed' | 'wrong' | 'unknown'
interface Checked {
  readonly state: State
  readonly signer?: string | undefined
  readonly on?: string | undefined
  readonly isOutdated?: boolean
}
class NotChecked extends Schema.TaggedError<NotChecked>()('NotChecked', {
  message: Schema.String,
  cause: Schema.optional(Schema.Defect()),
}) {}
const dsig = 'http://www.w3.org/2000/09/xmldsig#',
  more = 'http://www.w3.org/2001/04/xmldsig-more#',
  enc = 'http://www.w3.org/2001/04/xmlenc#',
  packages = 'http://schemas.openxmlformats.org/package/2006/digital-signature',
  relationTransform = 'http://schemas.openxmlformats.org/package/2006/RelationshipTransform',
  relationsType = 'application/vnd.openxmlformats-package.relationships+xml',
  canonical: ReadonlySet<string> = new Set([
    'http://www.w3.org/TR/2001/REC-xml-c14n-20010315',
    'http://www.w3.org/TR/2001/REC-xml-c14n-20010315#WithComments',
  ]),
  digests: ReadonlyMap<string, string> = new Map([
    [`${dsig}sha1`, 'sha1'],
    [`${enc}sha256`, 'sha256'],
    [`${more}sha384`, 'sha384'],
    [`${enc}sha512`, 'sha512'],
  ]),
  methods: ReadonlyMap<string, string> = new Map([
    [`${dsig}rsa-sha1`, 'sha1'],
    ...['sha1', 'sha256', 'sha384', 'sha512'].flatMap((hash) => [
      [`${more}rsa-${hash}`, hash] as const,
      [`${more}ecdsa-${hash}`, hash] as const,
    ]),
  ]),
  mostSignatures = 8
const known = (from: ReadonlyMap<string, string>, name: string | undefined): string => {
  const found = from.get(name ?? '')
  if (found === undefined) throw new NotChecked({ message: says.unknown })
  return found
}
const only = (parent: Placed | undefined, local: string): Placed => {
  const [one, ...others] = named(parent, dsig, local)
  if (one === undefined || others.length > 0) throw new NotChecked({ message: says.unknown })
  return one
}
const algorithm = (parent: Placed, local: string): string | undefined =>
  attribute(only(parent, local).element, 'Algorithm')
const bytesIn = (place: Placed): Uint8Array => Buffer.from(textOf(place.element).replace(/\s/g, ''), 'base64')
const isEqual = (a: Uint8Array, b: Uint8Array): boolean => a.length === b.length && timingSafeEqual(a, b)
function idsIn(root: Placed): ReadonlyMap<string, Placed> {
  const found = new Map<string, Placed>(),
    waiting = [root]
  for (let next = waiting.pop(); next !== undefined; next = waiting.pop()) {
    const id = attribute(next.element, 'Id')
    if (id !== undefined && found.has(id)) throw new NotChecked({ message: says.unknown })
    if (id !== undefined) found.set(id, next)
    for (const child of within(next)) waiting.push(child)
  }
  return found
}
const xmlAt = (pack: OfficePackage, path: string): Element =>
  readXml((pack.text(path) ?? '').replaceAll(/\r\n?/g, '\n'))

class Coverage {
  readonly #pack: OfficePackage
  readonly #parts = new Set<string>()
  readonly #links = new Map<string, ReadonlySet<string>>()
  constructor(pack: OfficePackage) {
    this.#pack = pack
  }
  part(path: string): void {
    this.#parts.add(path)
  }
  links(path: string, ids: ReadonlySet<string>): void {
    this.#links.set(path, ids)
  }
  get isWhole(): boolean {
    return this.#pack.paths.every((path) => {
      if (path === '[Content_Types].xml' || /^(?:docProps|_xmlsignatures)\//.test(path) || this.#parts.has(path))
        return true
      if (!path.endsWith('.rels')) return false
      const ids = this.#links.get(path)
      return elementsOf(xmlAt(this.#pack, path)).every(
        (link) => ids?.has(attribute(link, 'Id') ?? '') === true || (path === relationsPath('') && isAside(link)),
      )
    })
  }
}
const isAside = (link: Element): boolean =>
  attribute(link, 'TargetMode') !== 'External' &&
  /\/(?:digital-signature\/origin|metadata\/core-properties|metadata\/thumbnail|extended-properties|extendedProperties|custom-properties|customProperties)$/.test(
    attribute(link, 'Type') ?? '',
  )

function partOf(pack: OfficePackage, uri: string): string {
  const [said = '', kind] = uri.split('?ContentType='),
    path = decodeURIComponent(said.replace(/^\//, ''))
  if (kind === undefined || pack.contentType(path) !== decodeURIComponent(kind))
    throw new NotChecked({ message: says.unknown })
  return path
}
function contentOf(pack: OfficePackage, reference: Placed, covers: Coverage): Uint8Array | undefined {
  const path = partOf(pack, attribute(reference.element, 'URI') ?? ''),
    bytes = pack.bytes(path),
    transforms = named(named(reference, dsig, 'Transforms')[0], dsig, 'Transform')
  if (bytes === undefined) return undefined
  const [first, ...others] = transforms
  if (others.some((one) => !canonical.has(attribute(one.element, 'Algorithm') ?? '')))
    throw new NotChecked({ message: says.unknown })
  if (first === undefined) {
    covers.part(path)
    return bytes
  }
  const kind = attribute(first.element, 'Algorithm') ?? '',
    root = xmlAt(pack, path)
  if (kind === relationTransform && pack.contentType(path) === relationsType) {
    const ids = new Set(
        named(first, packages, 'RelationshipReference').map((one) => attribute(one.element, 'SourceId') ?? ''),
      ),
      types = new Set(
        named(first, packages, 'RelationshipsGroupReference').map((one) => attribute(one.element, 'SourceType') ?? ''),
      ),
      signed = elementsOf(root).flatMap((one) =>
        ids.has(attribute(one, 'Id') ?? '') || types.has(attribute(one, 'Type') ?? '')
          ? [attribute(one, 'Id') ?? '']
          : [],
      )
    covers.links(path, new Set(signed))
    return bytesOfText(chosenRelations(root, ids, types))
  }
  if (!canonical.has(kind)) throw new NotChecked({ message: says.unknown })
  covers.part(path)
  return bytesOfText(canonicalText(placedIn(root)))
}
function digestOf(reference: Placed, content: Uint8Array): { readonly isRight: boolean; readonly hash: string } {
  const hash = known(digests, algorithm(reference, 'DigestMethod'))
  return { hash, isRight: isEqual(createHash(hash).update(content).digest(), bytesIn(only(reference, 'DigestValue'))) }
}

const nameIn = (certificate: X509Certificate): string | undefined =>
  /^CN=(.*)$/m
    .exec(certificate.subject)?.[1]
    ?.replaceAll(/\\(?:[\dA-F]{2}|(.))/gi, '$1')
    .replaceAll(/[\p{C}"“”\\]/gu, '')
    .slice(0, 80)
function timeIn(objects: readonly Placed[]): string | undefined {
  for (const object of objects)
    for (const set of named(object, dsig, 'SignatureProperties'))
      for (const property of named(set, dsig, 'SignatureProperty'))
        for (const time of named(property, packages, 'SignatureTime'))
          for (const value of named(time, packages, 'Value'))
            return /^\d{4}-\d\d-\d\d(?=T)/.exec(textOf(value.element))?.[0]
  return undefined
}
function checkOne(pack: OfficePackage, path: string): Checked {
  const root = placedIn(xmlAt(pack, path))
  if (root.space !== dsig || root.local !== 'Signature') throw new NotChecked({ message: says.unknown })
  const info = only(root, 'SignedInfo'),
    ids = idsIn(root),
    certificates = named(named(only(root, 'KeyInfo'), dsig, 'X509Data')[0], dsig, 'X509Certificate'),
    [first] = certificates
  if (first === undefined || !canonical.has(algorithm(info, 'CanonicalizationMethod') ?? ''))
    throw new NotChecked({ message: says.unknown })
  const method = known(methods, algorithm(info, 'SignatureMethod')),
    certificate = new X509Certificate(bytesIn(first)),
    signer = nameIn(certificate),
    signed: Placed[] = [],
    hashes = new Set([method]),
    covers = new Coverage(pack)
  const isOwn = isGenuine(
    method,
    bytesOfText(canonicalText(info)),
    certificate.publicKey,
    bytesIn(only(root, 'SignatureValue')),
  )
  let isRight = true
  for (const reference of named(info, dsig, 'Reference')) {
    const target = ids.get(/^#(.+)$/.exec(attribute(reference.element, 'URI') ?? '')?.[1] ?? ''),
      transforms = named(named(reference, dsig, 'Transforms')[0], dsig, 'Transform')
    if (target === undefined) throw new NotChecked({ message: says.unknown })
    if (transforms.some((one) => !canonical.has(attribute(one.element, 'Algorithm') ?? '')))
      throw new NotChecked({ message: says.unknown })
    const digest = digestOf(reference, bytesOfText(canonicalText(target)))
    hashes.add(digest.hash)
    isRight &&= digest.isRight
    if (target.space === dsig && target.local === 'Object') signed.push(target)
  }
  const seen = new Set<string>()
  for (const reference of signed.flatMap((object) =>
    named(object, dsig, 'Manifest').flatMap((manifest) => named(manifest, dsig, 'Reference')),
  )) {
    const uri = attribute(reference.element, 'URI') ?? ''
    if (seen.has(uri)) throw new NotChecked({ message: says.unknown })
    seen.add(uri)
    const content = contentOf(pack, reference, covers),
      digest = content === undefined ? undefined : digestOf(reference, content)
    if (digest !== undefined) hashes.add(digest.hash)
    isRight &&= digest?.isRight === true
  }
  return {
    state: !isOwn ? 'wrong' : !isRight ? 'changed' : covers.isWhole ? 'matches' : 'part',
    signer,
    on: timeIn(signed),
    isOutdated: hashes.has('sha1'),
  }
}
const isUnreadable = (error: unknown): boolean =>
  error instanceof NotChecked ||
  error instanceof BrokenXml ||
  error instanceof NotAnOfficeFile ||
  error instanceof URIError ||
  (error instanceof Error && 'code' in error)
function checkedOr(pack: OfficePackage, path: string): Checked {
  try {
    return checkOne(pack, path)
  } catch (error) {
    if (isUnreadable(error)) return { state: 'unknown' }
    throw error
  }
}
const says: Readonly<Record<State, string>> = {
  matches: 'The file has not changed since. This does not prove who holds the certificate',
  part: 'It leaves out a part of the file, and that part may have changed',
  changed: 'It does not match the file. The file changed after it was signed',
  wrong: 'It is damaged or was made with another key',
  unknown: 'It could not be checked',
}
const inWords = ({ state, signer, on, isOutdated }: Checked): string =>
  `Digital signature${signer === undefined ? '' : ` of "${signer}"`}${on === undefined ? '' : `, dated ${on}`}. ${says[state]}${isOutdated === true ? '. It uses SHA-1, which is no longer safe' : ''}`
export function signaturesInWords(bytes: Uint8Array): readonly string[] {
  try {
    const pack = OfficePackage.open(bytes),
      paths = pack
        .relations('')
        .filter((one) => one.type.endsWith('/digital-signature/origin') && !one.external)
        .flatMap((origin) => pack.relations(origin.target))
        .filter((one) => one.type.endsWith('/digital-signature/signature') && !one.external)
        .map((one) => one.target)
    if (paths.length === 0) return []
    return [
      ...paths.slice(0, mostSignatures).map((path) => inWords(checkedOr(pack, path))),
      ...(paths.length > mostSignatures ? [`${paths.length - mostSignatures} more signatures were not checked`] : []),
    ]
  } catch (error) {
    if (error instanceof NotAnOfficeFile) return []
    throw error
  }
}
