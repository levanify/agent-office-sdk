interface Box {
  readonly name: string
  readonly start: number
  readonly end: number
}
export interface Movie {
  readonly width: number
  readonly height: number
  readonly durationMs: number
}
export function movieHasSound(bytes: Uint8Array): boolean {
  const says = (at: number, name: string): boolean => name === String.fromCharCode(...bytes.subarray(at, at + 4))
  for (let at = bytes.indexOf(0x68); at >= 0; at = bytes.indexOf(0x68, at + 1))
    if (says(at, 'hdlr') && says(at + 12, 'soun')) return true
  return false
}
export function movieInfo(bytes: Uint8Array): Movie | undefined {
  if (bytes.length < 128 || bytes.length > 50 * 1024 * 1024) return undefined
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const word = (at: number) => view.getUint16(at)
  const uint = (at: number) => view.getUint32(at)
  const tag = (at: number) => String.fromCharCode(...bytes.subarray(at, at + 4))
  const boxes = (parent: Box | undefined, skip = 0): Box[] => {
    if (parent === undefined) return []
    const list: Box[] = []
    for (let start = parent.start + skip; start < parent.end;) {
      if (start + 8 > parent.end || list.length >= 1024) return []
      const size = uint(start),
        end = start + size
      if (size < 8 || end > parent.end) return []
      list.push({ name: tag(start + 4), start: start + 8, end })
      start = end
    }
    return list
  }
  const one = (list: readonly Box[], name: string, min = 0) => {
    const matches = list.filter((b) => b.name === name),
      [first] = matches
    return matches.length === 1 && first !== undefined && first.start + min <= first.end ? first : undefined
  }
  const fragment = (movie: Box, payload: Box, tracks: ReadonlySet<number>): boolean => {
    const sections = boxes(movie).filter((b) => b.name === 'traf')
    if (sections.length === 0 || sections.length > tracks.size) return false
    const used = new Set<number>()
    let at = payload.start
    for (const section of sections) {
      const children = boxes(section),
        header = one(children, 'tfhd', 12),
        run = one(children, 'trun', 12)
      if (header === undefined || run === undefined || one(children, 'tfdt', 8) === undefined) return false
      const id = uint(header.start + 4)
      if (!tracks.has(id) || used.has(id) || uint(header.start) !== 0x020020) return false
      used.add(id)
      const flags = uint(run.start) & 0xffffff,
        count = uint(run.start + 4)
      if ((flags !== 0x301 && flags !== 0x305) || count < 1) return false
      const first = run.start + (flags === 0x305 ? 16 : 12)
      if (first + 8 * count !== run.end || movie.start - 8 + view.getInt32(run.start + 8) !== at) return false
      for (let sample = first; sample < run.end; sample += 8) {
        const size = uint(sample + 4)
        if (size === 0 || at + size > payload.end) return false
        at += size
      }
    }
    return at === payload.end
  }
  const all = boxes({ name: 'file', start: 0, end: bytes.length })
  const file = one(all, 'ftyp', 8),
    data = one(all, 'mdat', 1),
    fragmented = all.some((b) => b.name === 'moof')
  if (
    file === undefined ||
    (!fragmented && data === undefined) ||
    !['isom', 'iso2', 'mp41', 'mp42', 'avc1', 'M4V '].includes(tag(file.start))
  )
    return undefined
  const movie = boxes(one(all, 'moov')),
    header = one(movie, 'mvhd', 20)
  if (header === undefined) return undefined
  const version = bytes[header.start]
  if (version !== 0 && version !== 1) return undefined
  const time = header.start + (version === 1 ? 20 : 12)
  if (time + (version === 1 ? 12 : 8) > header.end) return undefined
  const timescale = uint(time),
    ticks = version === 1 ? Number(view.getBigUint64(time + 4)) : uint(time + 4)
  const durationMs = Math.floor((ticks * 1000) / timescale)
  if (!Number.isSafeInteger(durationMs) || durationMs < 1 || durationMs > 86400000) return undefined
  const tracks = new Set<number>()
  let found: Movie | undefined
  for (const track of movie.filter((b) => b.name === 'trak')) {
    const sections = boxes(track)
    const media = boxes(one(sections, 'mdia'))
    if (fragmented) {
      const head = one(sections, 'tkhd', 24)
      if (head === undefined) return undefined
      const id = uint(head.start + (bytes[head.start] === 1 ? 20 : 12))
      if (id === 0 || tracks.has(id)) return undefined
      tracks.add(id)
    }
    const handler = one(media, 'hdlr', 12),
      info = boxes(one(media, 'minf'))
    const sources = one(boxes(one(info, 'dinf')), 'dref', 8),
      url = one(boxes(sources, 8), 'url ', 4)
    if (
      handler === undefined ||
      sources === undefined ||
      uint(sources.start + 4) !== 1 ||
      url === undefined ||
      uint(url.start) !== 1 ||
      (url.start + 4 !== url.end && !(url.start + 5 === url.end && bytes[url.start + 4] === 0))
    )
      return undefined
    const table = boxes(one(info, 'stbl')),
      descriptions = one(table, 'stsd', 8),
      offsets = one(table, 'stco', 8)
    if (descriptions === undefined || uint(descriptions.start + 4) !== 1 || offsets === undefined) return undefined
    const count = uint(offsets.start + 4)
    if ((fragmented ? count !== 0 : count < 1) || offsets.start + 8 + 4 * count !== offsets.end) return undefined
    for (let i = 0; i < count; i++) {
      const offset = uint(offsets.start + 8 + 4 * i)
      if (data === undefined || offset < data.start || offset >= data.end) return undefined
    }
    const samples = boxes(descriptions, 8)
    if (tag(handler.start + 8) === 'soun') {
      const audio = one(samples, 'mp4a', 28)
      if (audio === undefined || word(audio.start + 6) !== 1) return undefined
      continue
    }
    if (found !== undefined || tag(handler.start + 8) !== 'vide') return undefined
    const avc = one(samples, 'avc1', 78)
    if (avc === undefined || word(avc.start + 6) !== 1) return undefined
    const config = one(boxes(avc, 78), 'avcC', 7)
    if (config === undefined || bytes[config.start] !== 1) return undefined
    const width = word(avc.start + 24),
      height = word(avc.start + 26)
    if (width === 0 || height === 0 || width > 8192 || height > 8192) return undefined
    found = { width, height, durationMs }
  }
  if (fragmented) {
    if (one(movie, 'mvex') === undefined) return undefined
    for (const [i, box] of all.entries()) {
      if (box.name === 'mdat' && all[i - 1]?.name !== 'moof') return undefined
      if (box.name !== 'moof') continue
      const payload = all[i + 1]
      if (payload?.name !== 'mdat' || !fragment(box, payload, tracks)) return undefined
    }
  }
  return found
}
