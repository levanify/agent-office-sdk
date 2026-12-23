export function waveDuration(bytes: Uint8Array): number | undefined {
  if (bytes.length < 44 || bytes.length > 50 * 1024 * 1024) return undefined
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const tag = (offset: number) => String.fromCharCode(...bytes.subarray(offset, offset + 4))
  const word = (offset: number) => view.getUint16(offset, true)
  const size = (offset: number) => view.getUint32(offset, true)
  if (tag(0) !== 'RIFF' || size(4) !== bytes.length - 8 || tag(8) !== 'WAVE') return undefined
  let framesPerSecond = 0,
    frame = 0,
    length = 0
  for (let offset = 12; offset < bytes.length;) {
    if (offset + 8 > bytes.length) return undefined
    const name = tag(offset),
      count = size(offset + 4),
      begin = offset + 8
    offset = begin + count + (count % 2)
    if (offset > bytes.length) return undefined
    if (name === 'fmt ') {
      if (framesPerSecond !== 0 || count < 16 || word(begin) !== 1) return undefined
      const channels = word(begin + 2),
        bits = word(begin + 14)
      if ((channels !== 1 && channels !== 2) || (bits !== 8 && bits !== 16)) return undefined
      framesPerSecond = size(begin + 4)
      frame = (channels * bits) / 8
      if (
        framesPerSecond < 8000 ||
        framesPerSecond > 192000 ||
        word(begin + 12) !== frame ||
        size(begin + 8) !== frame * framesPerSecond
      )
        return undefined
    } else if (name === 'data') {
      if (frame === 0 || count === 0 || count % frame !== 0 || length !== 0) return undefined
      length = count
    }
  }
  const ms = Math.floor((1000 * length) / (frame * framesPerSecond))
  return ms >= 1 ? ms : undefined
}
