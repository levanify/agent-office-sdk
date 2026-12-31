import { constants, createHash, publicDecrypt, verify, type KeyObject } from 'node:crypto'
import { Result, Schema } from 'effect'

const shortNames: ReadonlyMap<string, string> = new Map([
  ['sha1', '301f300706052b0e03021a0414'],
  ['sha256', '302f300b06096086480165030402010420'],
  ['sha384', '303f300b06096086480165030402020430'],
  ['sha512', '304f300b06096086480165030402030440'],
])
export class Unreadable extends Schema.TaggedError<Unreadable, { readonly brand: unique symbol }>()('Unreadable', {
  cause: Schema.Defect(),
}) {}
export const reading = <T>(read: () => T): Result.Result<T, Unreadable> =>
  Result.try({ try: read, catch: (cause) => new Unreadable({ cause }) })
export const isCoded = (error: unknown): boolean => error instanceof Error && 'code' in error
function isSignedShortly(
  hash: string,
  content: Uint8Array,
  key: KeyObject,
  signature: Uint8Array,
): Result.Result<boolean, Unreadable> {
  const name = shortNames.get(hash)
  if (name === undefined || key.asymmetricKeyType !== 'rsa') return Result.succeed(false)
  const signed = reading(() => publicDecrypt({ key, padding: constants.RSA_PKCS1_PADDING }, signature))
  if (Result.isFailure(signed))
    return isCoded(signed.failure.cause) ? Result.succeed(false) : Result.fail(signed.failure)
  return Result.succeed(
    signed.success.equals(Buffer.concat([Buffer.from(name, 'hex'), createHash(hash).update(content).digest()])),
  )
}
export const isGenuine = (
  hash: string,
  content: Uint8Array,
  key: KeyObject,
  signature: Uint8Array,
): Result.Result<boolean, Unreadable> =>
  verify(hash, content, { key, dsaEncoding: 'ieee-p1363' }, signature)
    ? Result.succeed(true)
    : isSignedShortly(hash, content, key, signature)
