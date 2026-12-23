import { Buffer } from 'node:buffer'
import { constants, createHash, generateKeyPairSync, privateEncrypt, sign, type KeyObject } from 'node:crypto'
import { bytesOfText, OfficePackage } from '@office/ooxml'

type Hash = 'sha1' | 'sha256'
export interface Signing {
  readonly hash?: Hash
  readonly signer?: string
  readonly leavesOut?: string
  readonly withKeyOfAnother?: boolean
  readonly repeatsId?: boolean
  readonly method?: string
  readonly namesHashShortly?: boolean
}
const dsig = 'http://www.w3.org/2000/09/xmldsig#',
  mdssi = 'http://schemas.openxmlformats.org/package/2006/digital-signature',
  canonical = 'http://www.w3.org/TR/2001/REC-xml-c14n-20010315',
  relations = 'http://schemas.openxmlformats.org/package/2006/relationships',
  digests = { sha1: `${dsig}sha1`, sha256: 'http://www.w3.org/2001/04/xmlenc#sha256' },
  methods = { sha1: `${dsig}rsa-sha1`, sha256: 'http://www.w3.org/2001/04/xmldsig-more#rsa-sha256' }

function field(tag: number, ...contents: readonly Uint8Array[]): Buffer {
  const body = Buffer.concat(contents),
    size =
      body.length < 128
        ? [body.length]
        : body.length < 256
          ? [0x81, body.length]
          : [0x82, body.length >> 8, body.length & 255]
  return Buffer.concat([Buffer.from([tag, ...size]), body])
}
const sequence = (...contents: readonly Uint8Array[]): Buffer => field(0x30, ...contents)
const hashNames = { sha1: '2b0e03021a', sha256: '608648016503040201' } as const
function signedShortly(hash: Hash, content: Uint8Array, key: KeyObject): Buffer {
  const name = sequence(field(0x06, Buffer.from(hashNames[hash], 'hex')))
  return privateEncrypt(
    { key, padding: constants.RSA_PKCS1_PADDING },
    sequence(name, field(0x04, createHash(hash).update(content).digest())),
  )
}
function certificateOf(name: string, publicKey: KeyObject, privateKey: KeyObject): string {
  const sha256WithRsa = sequence(field(0x06, Buffer.from('2a864886f70d01010b', 'hex')), field(0x05)),
    title = sequence(
      field(0x31, sequence(field(0x06, Buffer.from('550403', 'hex')), field(0x0c, Buffer.from(name, 'utf8')))),
    ),
    dates = sequence(field(0x17, Buffer.from('250101000000Z')), field(0x17, Buffer.from('350101000000Z'))),
    body = sequence(
      field(0xa0, field(0x02, Buffer.from([2]))),
      field(0x02, Buffer.from([1])),
      sha256WithRsa,
      title,
      dates,
      title,
      publicKey.export({ type: 'spki', format: 'der' }),
    )
  return sequence(body, sha256WithRsa, field(0x03, Buffer.from([0]), sign('sha256', body, privateKey))).toString(
    'base64',
  )
}

export function signedFile(bytes: Uint8Array, how: Signing = {}): Uint8Array {
  const pack = OfficePackage.open(bytes),
    { hash = 'sha256', signer = 'Mira Signer' } = how,
    { publicKey, privateKey } = generateKeyPairSync('rsa', { modulusLength: 2048 }),
    key = how.withKeyOfAnother === true ? generateKeyPairSync('rsa', { modulusLength: 2048 }).privateKey : privateKey,
    digest = (content: Uint8Array): string =>
      `<DigestMethod Algorithm="${digests[hash]}"></DigestMethod><DigestValue>${createHash(hash).update(content).digest('base64')}</DigestValue>`,
    parts = pack.paths.filter(
      (path) => path !== '[Content_Types].xml' && !path.startsWith('docProps/') && path !== how.leavesOut,
    ),
    references = parts.map((path) => {
      const uri = `/${path}?ContentType=${pack.contentType(path) ?? ''}`
      if (!path.endsWith('.rels'))
        return `<Reference URI="${uri}">${digest(pack.bytes(path) ?? new Uint8Array())}</Reference>`
      const [folder = '', name = ''] = path.split('_rels/'),
        links = pack
          .relations(folder + name.slice(0, -5))
          .filter((one) => !one.type.includes('properties'))
          .toSorted((a, b) => (a.id < b.id ? -1 : 1)),
        written = new Map(
          [...(pack.text(path) ?? '').matchAll(/<Relationship\s[^>]*>/g)].map(([tag]) => [
            /\sId="([^"]*)"/.exec(tag)?.[1] ?? '',
            /\sTarget="([^"]*)"/.exec(tag)?.[1] ?? '',
          ]),
        ),
        text = `<Relationships xmlns="${relations}">${links
          .map(
            ({ id, type, external }) =>
              `<Relationship Id="${id}" Target="${written.get(id) ?? ''}" TargetMode="${external ? 'External' : 'Internal'}" Type="${type}"></Relationship>`,
          )
          .join('')}</Relationships>`
      return `<Reference URI="${uri}"><Transforms><Transform Algorithm="http://schemas.openxmlformats.org/package/2006/RelationshipTransform">${links
        .map(({ id }) => `<mdssi:RelationshipReference SourceId="${id}"></mdssi:RelationshipReference>`)
        .join(
          '',
        )}</Transform><Transform Algorithm="${canonical}"></Transform></Transforms>${digest(bytesOfText(text))}</Reference>`
    }),
    object = `<Object xmlns="${dsig}" xmlns:mdssi="${mdssi}" Id="idPackageObject"><Manifest>${references.join('')}</Manifest><SignatureProperties><SignatureProperty Id="idSignatureTime" Target="#idPackageSignature"><mdssi:SignatureTime><mdssi:Format>YYYY-MM-DDThh:mm:ssTZD</mdssi:Format><mdssi:Value>2026-03-04T05:06:07Z</mdssi:Value></mdssi:SignatureTime></SignatureProperty></SignatureProperties></Object>`,
    info = `<SignedInfo xmlns="${dsig}"><CanonicalizationMethod Algorithm="${canonical}"></CanonicalizationMethod><SignatureMethod Algorithm="${how.method ?? methods[hash]}"></SignatureMethod><Reference Type="${dsig}Object" URI="#idPackageObject">${digest(bytesOfText(object))}</Reference></SignedInfo>`,
    extra = how.repeatsId === true ? '<Object Id="idPackageObject"></Object>' : ''
  pack.setBytes(
    '_xmlsignatures/origin.sigs',
    new Uint8Array(),
    'application/vnd.openxmlformats-package.digital-signature-origin',
  )
  pack.setBytes(
    '_xmlsignatures/sig1.xml',
    bytesOfText(
      `<?xml version="1.0" encoding="UTF-8"?>\r\n<Signature xmlns="${dsig}" Id="idPackageSignature">${info}<SignatureValue>${(how.namesHashShortly === true ? signedShortly : sign)(hash, bytesOfText(info), key).toString('base64')}</SignatureValue><KeyInfo><X509Data><X509Certificate>${certificateOf(signer, publicKey, privateKey)}</X509Certificate></X509Data></KeyInfo>${object}${extra}</Signature>`,
    ),
    'application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml',
  )
  pack.relate('', `${relations}/digital-signature/origin`, '_xmlsignatures/origin.sigs')
  pack.relate('_xmlsignatures/origin.sigs', `${relations}/digital-signature/signature`, '_xmlsignatures/sig1.xml')
  return pack.save()
}
