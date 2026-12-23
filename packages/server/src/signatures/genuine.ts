import { constants, createHash, publicDecrypt, verify, type KeyObject } from 'node:crypto'

const shortNames: ReadonlyMap<string, string> = new Map([
  ['sha1', '301f300706052b0e03021a0414'],
  ['sha256', '302f300b06096086480165030402010420'],
  ['sha384', '303f300b06096086480165030402020430'],
  ['sha512', '304f300b06096086480165030402030440'],
])
function isSignedShortly(hash: string, content: Uint8Array, key: KeyObject, signature: Uint8Array): boolean {
  const name = shortNames.get(hash)
  if (name === undefined || key.asymmetricKeyType !== 'rsa') return false
  try {
    const signed = publicDecrypt({ key, padding: constants.RSA_PKCS1_PADDING }, signature)
    return signed.equals(Buffer.concat([Buffer.from(name, 'hex'), createHash(hash).update(content).digest()]))
  } catch (error) {
    if (error instanceof Error && 'code' in error) return false
    throw error
  }
}
export const isGenuine = (hash: string, content: Uint8Array, key: KeyObject, signature: Uint8Array): boolean =>
  verify(hash, content, { key, dsaEncoding: 'ieee-p1363' }, signature) || isSignedShortly(hash, content, key, signature)
