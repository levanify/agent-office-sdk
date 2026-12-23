export type Bytes = Uint8Array<ArrayBuffer>
export type HashName = 'SHA-1' | 'SHA-256' | 'SHA-384' | 'SHA-512'
export interface FileCipher {
  readonly hash: (name: HashName, bytes: Bytes) => Promise<Bytes>
  readonly mac: (name: HashName, key: Bytes, bytes: Bytes) => Promise<Bytes>
  readonly lock: (key: Bytes, iv: Bytes, blocks: Bytes) => Promise<Bytes>
  readonly unlock: (key: Bytes, iv: Bytes, blocks: Bytes) => Promise<Bytes>
  readonly random: (size: number) => Bytes
}
type Use = 'encrypt' | 'decrypt' | 'sign'
interface Settings {
  readonly name: 'AES-CBC'
  readonly iv: Bytes
}
export interface WebCryptography<Key> {
  readonly getRandomValues: (bytes: Bytes) => Bytes
  readonly subtle: {
    readonly digest: (name: HashName, bytes: Bytes) => Promise<ArrayBuffer>
    readonly importKey: (
      format: 'raw',
      bytes: Bytes,
      settings: { readonly name: 'AES-CBC' } | { readonly name: 'HMAC'; readonly hash: HashName },
      canLeave: false,
      uses: readonly Use[],
    ) => Promise<Key>
    readonly encrypt: (settings: Settings, key: Key, bytes: Bytes) => Promise<ArrayBuffer>
    readonly decrypt: (settings: Settings, key: Key, bytes: Bytes) => Promise<ArrayBuffer>
    readonly sign: (name: 'HMAC', key: Key, bytes: Bytes) => Promise<ArrayBuffer>
  }
}
export const blockSize = 16
export function joined(...parts: readonly Uint8Array[]): Bytes {
  const out = new Uint8Array(parts.reduce((size, part) => size + part.length, 0))
  let at = 0
  for (const part of parts) {
    out.set(part, at)
    at += part.length
  }
  return out
}

export function longsOf(values: readonly number[]): Bytes {
  const out = new Uint8Array(values.length * 4),
    view = new DataView(out.buffer)
  for (const [i, value] of values.entries()) view.setUint32(i * 4, value, true)
  return out
}

export function webCipher<Key>(web: WebCryptography<Key>): FileCipher {
  const { subtle } = web,
    aes = (key: Bytes): Promise<Key> =>
      subtle.importKey('raw', key, { name: 'AES-CBC' }, false, ['encrypt', 'decrypt']),
    lockWith = async (key: Key, iv: Bytes, bytes: Bytes): Promise<Bytes> =>
      new Uint8Array(await subtle.encrypt({ name: 'AES-CBC', iv }, key, bytes))
  return {
    hash: async (name, bytes) => new Uint8Array(await subtle.digest(name, bytes)),
    mac: async (name, key, bytes) =>
      new Uint8Array(
        await subtle.sign(
          'HMAC',
          await subtle.importKey('raw', key, { name: 'HMAC', hash: name }, false, ['sign']),
          bytes,
        ),
      ),
    lock: async (key, iv, blocks) => (await lockWith(await aes(key), iv, blocks)).slice(0, blocks.length),
    unlock: async (key, iv, blocks) => {
      if (blocks.length === 0) return new Uint8Array()
      const made = await aes(key),
        ending = await lockWith(made, blocks.slice(-blockSize), new Uint8Array())
      return new Uint8Array(await subtle.decrypt({ name: 'AES-CBC', iv }, made, joined(blocks, ending)))
    },
    random: (size) => web.getRandomValues(new Uint8Array(size)),
  }
}
