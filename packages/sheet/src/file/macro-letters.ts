export type Words = (bytes: Uint8Array, encoding: string) => string

const codePages: ReadonlyMap<number, string> = new Map([
  [874, 'windows-874'],
  [932, 'shift_jis'],
  [936, 'gbk'],
  [949, 'euc-kr'],
  [950, 'big5'],
  [10_000, 'macintosh'],
  [65_001, 'utf-8'],
])
export const westernWords: Words = (bytes) => Array.from(bytes, (byte) => String.fromCharCode(byte)).join('')
export const wideWords = (bytes: Uint8Array): string =>
  Array.from({ length: bytes.length >> 1 }, (_, i) =>
    String.fromCharCode((bytes[2 * i] ?? 0) | ((bytes[2 * i + 1] ?? 0) << 8)),
  ).join('')
export const lettersIn = (bytes: Uint8Array, page: number, words: Words): string =>
  words(bytes, codePages.get(page) ?? (page >= 1250 && page <= 1258 ? `windows-${page}` : 'windows-1252'))
