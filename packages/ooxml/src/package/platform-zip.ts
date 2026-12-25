export interface PlatformZip {
  readonly inflateRawSync: (bytes: Uint8Array, options: { readonly maxOutputLength: number }) => Uint8Array
  readonly deflateRawSync: (bytes: Uint8Array, options: { readonly level: number }) => Uint8Array
  readonly crc32: (bytes: Uint8Array) => number
}
declare const process: { readonly getBuiltinModule?: (name: string) => PlatformZip | undefined } | undefined
export const platformZip = (): PlatformZip | undefined => {
  const found = typeof process === 'undefined' ? undefined : process.getBuiltinModule?.('node:zlib')
  return typeof found?.crc32 === 'function' ? found : undefined
}
