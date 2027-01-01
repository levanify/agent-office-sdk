import { Effect, Result, Schema } from 'effect'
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
import { isCoded, isGenuine, reading, type Unreadable } from './genuine.ts'

type State = 'matches' | 'part' | 'changed' | 'wrong' | 'unknown'
interface Checked {
  readonly state: State
  readonly signer?: string | undefined
  readonly on?: string | undefined
  readonly isOutdated?: boolean
}
class NotChecked extends Schema.TaggedError<NotChecked, { readonly brand: unique symbol }>()('NotChecked', {
  message: Schema.String,
}) {}
type Read<T> = Result.Result<T, NotChecked>
const notChecked = (): Read<never> => Result.fail(new NotChecked({ message: says.unknown }))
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
const known = (from: ReadonlyMap<string, string>, name: string | undefined): Read<string> => {
  const found = from.get(name ?? '')
  return found === undefined ? notChecked() : Result.succeed(found)
}
const only = (parent: Placed | undefined, local: string): Read<Placed> => {
  const [one, ...others] = named(parent, dsig, local)
  return one === undefined || others.length > 0 ? notChecked() : Result.succeed(one)
}
const algorithm = (parent: Placed, local: string): Read<string | undefined> =>
  Result.map(only(parent, local), ({ element }) => attribute(element, 'Algorithm'))
const bytesIn = (place: Placed): Uint8Array => Buffer.from(textOf(place.element).replace(/\s/g, ''), 'base64')
const isEqual = (a: Uint8Array, b: Uint8Array): boolean => a.length === b.length && timingSafeEqual(a, b)
function idsIn(root: Placed): Read<ReadonlyMap<string, Placed>> {
  const found = new Map<string, Placed>(),
    waiting = [root]
  for (let next = waiting.pop(); next !== undefined; next = waiting.pop()) {
    const id = attribute(next.element, 'Id')
    if (id !== undefined && found.has(id)) return notChecked()
    if (id !== undefined) found.set(id, next)
    for (const child of within(next)) waiting.push(child)
  }
  return Result.succeed(found)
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

function partOf(pack: OfficePackage, uri: string): Read<string> {
  const [said = '', kind] = uri.split('?ContentType='),
    path = decodeURIComponent(said.replace(/^\//, ''))
  return kind === undefined || pack.contentType(path) !== decodeURIComponent(kind) ? notChecked() : Result.succeed(path)
}
const contentOf = (pack: OfficePackage, reference: Placed, covers: Coverage): Read<Uint8Array | undefined> =>
  Result.gen(function* () {
    const path = yield* partOf(pack, attribute(reference.element, 'URI') ?? ''),
      bytes = pack.bytes(path),
      transforms = named(named(reference, dsig, 'Transforms')[0], dsig, 'Transform')
    if (bytes === undefined) return undefined
    const [first, ...others] = transforms
    if (others.some((one) => !canonical.has(attribute(one.element, 'Algorithm') ?? ''))) return yield* notChecked()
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
          named(first, packages, 'RelationshipsGroupReference').map(
            (one) => attribute(one.element, 'SourceType') ?? '',
          ),
        ),
        signed = elementsOf(root).flatMap((one) =>
          ids.has(attribute(one, 'Id') ?? '') || types.has(attribute(one, 'Type') ?? '')
            ? [attribute(one, 'Id') ?? '']
            : [],
        )
      covers.links(path, new Set(signed))
      return bytesOfText(chosenRelations(root, ids, types))
    }
    if (!canonical.has(kind)) return yield* notChecked()
    covers.part(path)
    return bytesOfText(canonicalText(placedIn(root)))
  })
const digestOf = (reference: Placed, content: Uint8Array): Read<{ readonly isRight: boolean; readonly hash: string }> =>
  Result.gen(function* () {
    const hash = yield* known(digests, yield* algorithm(reference, 'DigestMethod')),
      made = createHash(hash).update(content).digest()
    return { hash, isRight: isEqual(made, bytesIn(yield* only(reference, 'DigestValue'))) }
  })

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
const checkOne = (pack: OfficePackage, path: string): Result.Result<Checked, NotChecked | Unreadable> =>
  Result.gen(function* () {
    const root = placedIn(xmlAt(pack, path))
    if (root.space !== dsig || root.local !== 'Signature') return yield* notChecked()
    const info = yield* only(root, 'SignedInfo'),
      ids = yield* idsIn(root),
      certificates = named(named(yield* only(root, 'KeyInfo'), dsig, 'X509Data')[0], dsig, 'X509Certificate'),
      [first] = certificates
    if (first === undefined || !canonical.has((yield* algorithm(info, 'CanonicalizationMethod')) ?? ''))
      return yield* notChecked()
    const method = yield* known(methods, yield* algorithm(info, 'SignatureMethod')),
      certificate = new X509Certificate(bytesIn(first)),
      signer = nameIn(certificate),
      signed: Placed[] = [],
      hashes = new Set([method]),
      covers = new Coverage(pack)
    const isOwn = yield* isGenuine(
      method,
      bytesOfText(canonicalText(info)),
      certificate.publicKey,
      bytesIn(yield* only(root, 'SignatureValue')),
    )
    let isRight = true
    for (const reference of named(info, dsig, 'Reference')) {
      const target = ids.get(/^#(.+)$/.exec(attribute(reference.element, 'URI') ?? '')?.[1] ?? ''),
        transforms = named(named(reference, dsig, 'Transforms')[0], dsig, 'Transform')
      if (target === undefined) return yield* notChecked()
      if (transforms.some((one) => !canonical.has(attribute(one.element, 'Algorithm') ?? '')))
        return yield* notChecked()
      const digest = yield* digestOf(reference, bytesOfText(canonicalText(target)))
      hashes.add(digest.hash)
      isRight &&= digest.isRight
      if (target.space === dsig && target.local === 'Object') signed.push(target)
    }
    const seen = new Set<string>()
    for (const reference of signed.flatMap((object) =>
      named(object, dsig, 'Manifest').flatMap((manifest) => named(manifest, dsig, 'Reference')),
    )) {
      const uri = attribute(reference.element, 'URI') ?? ''
      if (seen.has(uri)) return yield* notChecked()
      seen.add(uri)
      const content = yield* contentOf(pack, reference, covers),
        digest = content === undefined ? undefined : yield* digestOf(reference, content)
      if (digest !== undefined) hashes.add(digest.hash)
      isRight &&= digest?.isRight === true
    }
    return {
      state: !isOwn ? 'wrong' : !isRight ? 'changed' : covers.isWhole ? 'matches' : 'part',
      signer,
      on: timeIn(signed),
      isOutdated: hashes.has('sha1'),
    }
  })
const isDamaged = (error: unknown): boolean =>
  error instanceof BrokenXml || error instanceof NotAnOfficeFile || error instanceof URIError || isCoded(error)
const checkedOr = (pack: OfficePackage, path: string): Effect.Effect<Checked> => {
  const unknown: Checked = { state: 'unknown' }
  return Effect.fromResult(reading(() => checkOne(pack, path))).pipe(
    Effect.flatMap(Effect.fromResult),
    Effect.catchTags({
      NotChecked: () => Effect.succeed(unknown),
      Unreadable: ({ cause }) => (isDamaged(cause) ? Effect.succeed(unknown) : Effect.die(cause)),
    }),
  )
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
const signaturesOf = (pack: OfficePackage): readonly string[] =>
  pack
    .relations('')
    .filter((one) => one.type.endsWith('/digital-signature/origin') && !one.external)
    .flatMap((origin) => pack.relations(origin.target))
    .filter((one) => one.type.endsWith('/digital-signature/signature') && !one.external)
    .map((one) => one.target)
export const signaturesInWords = (bytes: Uint8Array): Effect.Effect<readonly string[]> =>
  Effect.gen(function* () {
    const { pack, paths } = yield* Effect.fromResult(
      reading(() => {
        const opened = OfficePackage.open(bytes)
        return { pack: opened, paths: signaturesOf(opened) }
      }),
    )
    const said: string[] = []
    for (const path of paths.slice(0, mostSignatures)) said.push(inWords(yield* checkedOr(pack, path)))
    return paths.length > mostSignatures
      ? [...said, `${paths.length - mostSignatures} more signatures were not checked`]
      : said
  }).pipe(
    Effect.catchTag('Unreadable', ({ cause }) =>
      cause instanceof NotAnOfficeFile ? Effect.succeed([]) : Effect.die(cause),
    ),
  )
