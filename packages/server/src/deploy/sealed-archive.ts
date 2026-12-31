import { Effect, Schema } from 'effect'
import {
  constants,
  createCipheriv,
  createDecipheriv,
  privateDecrypt,
  publicEncrypt,
  randomBytes,
  type KeyObject,
} from 'node:crypto'
import type { FileHandle } from 'node:fs/promises'

export class CannotOpen extends Schema.TaggedError<CannotOpen>()('CannotOpen', {
  message: Schema.String,
  reason: Schema.Literals(['damaged', 'cut_off', 'other_version', 'other_server']),
  cause: Schema.optional(Schema.Defect()),
}) {}
export const kinds = ['begin', 'rows', 'file', 'part', 'end'] as const
export type Kind = (typeof kinds)[number]
export interface Piece {
  readonly lock: number
  readonly kind: Kind
  readonly bytes: Uint8Array
}
const way = 'aes-256-gcm',
  head = 4 + 4 + 12 + 16,
  largest = 64 * 1024 * 1024
const padded = (key: KeyObject) => ({ key, padding: constants.RSA_PKCS1_OAEP_PADDING, oaepHash: 'sha256' })
export const freshLock = (): Buffer => randomBytes(32)

function sealed(
  key: Uint8Array,
  about: string,
  bytes: Uint8Array,
): { readonly nonce: Buffer; readonly tag: Buffer; readonly data: Buffer } {
  const nonce = randomBytes(12),
    cipher = createCipheriv(way, key, nonce)
  cipher.setAAD(Buffer.from(about))
  const data = Buffer.concat([cipher.update(bytes), cipher.final()])
  return { nonce, tag: cipher.getAuthTag(), data }
}
function unsealed(
  key: Uint8Array,
  about: string,
  { nonce, tag, data }: { readonly nonce: Uint8Array; readonly tag: Uint8Array; readonly data: Uint8Array },
): Buffer {
  const cipher = createDecipheriv(way, key, nonce)
  cipher.setAAD(Buffer.from(about))
  cipher.setAuthTag(tag)
  try {
    return Buffer.concat([cipher.update(data), cipher.final()])
  } catch (error) {
    throw new CannotOpen({ reason: 'damaged', message: 'This archive does not open with these keys, or it was changed on the way. Nothing was changed here', cause: error }
    )
  }
}
const aboutPiece = (archive: string, index: number, lock: number): string => `${archive} ${index} ${lock}`

export class ArchiveWriter {
  readonly #file: FileHandle
  readonly #archive: string
  readonly #locks: readonly Uint8Array[]
  #index = 0
  constructor(file: FileHandle, archive: string, locks: readonly Uint8Array[]) {
    this.#file = file
    this.#archive = archive
    this.#locks = locks
  }
  write({ lock, kind, bytes }: Piece) {
    return Effect.gen({ self: this }, function* () {
      const key = this.#locks[lock],
        start = Buffer.alloc(8)
      if (key === undefined) throw new Error(`There is no lock ${lock}`)
      const { nonce, tag, data } = sealed(
        key,
        aboutPiece(this.#archive, this.#index++, lock),
        Buffer.concat([Buffer.from([kinds.indexOf(kind)]), bytes]),
      )
      start.writeUInt32BE(data.length, 0)
      start.writeUInt32BE(lock, 4)
      yield* Effect.promise(() => this.#file.appendFile(Buffer.concat([start, nonce, tag, data])))
    })
  }
}
const exactly = Effect.fn('exactly')(function* (file: FileHandle, at: number, length: number) {
  const { buffer, bytesRead } = yield* Effect.promise(() => file.read(Buffer.alloc(length), 0, length, at))
  if (bytesRead !== 0 && bytesRead < length)
    return yield* new CannotOpen({ reason: 'cut_off', message: 'This archive is cut off. Copy it again' })
  return bytesRead === 0 ? undefined : buffer
})
export async function* piecesIn(file: FileHandle, archive: string, locks: readonly Uint8Array[]): AsyncIterable<Piece> {
  let at = 0,
    ended = false
  for (let index = 0; ; index++) {
    const start = yield* exactly(file, at, head)
    if (start === undefined) {
      if (!ended) return yield* new CannotOpen({ reason: 'cut_off', message: 'This archive is cut off. Copy it again' })
      return
    }
    const length = start.readUInt32BE(0),
      lock = start.readUInt32BE(4),
      key = locks[lock]
    if (ended || key === undefined || length > largest)
      return yield* new CannotOpen({ reason: 'damaged', message: 'This archive was changed on the way. Copy it again' })
    const data = yield* exactly(file, at + head, length)
    if (data === undefined) return yield* new CannotOpen({ reason: 'cut_off', message: 'This archive is cut off. Copy it again' })
    const open = unsealed(key, aboutPiece(archive, index, lock), {
        nonce: start.subarray(8, 20),
        tag: start.subarray(20, 36),
        data,
      }),
      kind = kinds[open[0] ?? kinds.length]
    if (kind === undefined)
      return yield* new CannotOpen({ reason: 'other_version', message: 'This archive was made by another version of the server' })
    ended = kind === 'end'
    yield { lock, kind, bytes: open.subarray(1) }
    at += head + length
  }
}

export interface SealedText {
  readonly key: string
  readonly nonce: string
  readonly tag: string
  readonly data: string
}
export function sealedFor(to: KeyObject, about: string, text: string): SealedText {
  const key = freshLock(),
    { nonce, tag, data } = sealed(key, about, Buffer.from(text))
  return {
    key: publicEncrypt(padded(to), key).toString('base64'),
    nonce: nonce.toString('base64'),
    tag: tag.toString('base64'),
    data: data.toString('base64'),
  }
}
export function openedWith(own: KeyObject, about: string, { key, nonce, tag, data }: SealedText): string {
  const bytes = (text: string): Buffer => Buffer.from(text, 'base64')
  const unlocked = ((): Buffer => {
    try {
      return privateDecrypt(padded(own), bytes(key))
    } catch (error) {
      throw new CannotOpen({ reason: 'other_server', message: 'These keys were made for another server. The code has to come from this one', cause: error }
      )
    }
  })()
  return unsealed(unlocked, about, { nonce: bytes(nonce), tag: bytes(tag), data: bytes(data) }).toString('utf8')
}
