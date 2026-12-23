const reserved = /^(?:con|prn|aux|nul|com[0-9]|lpt[0-9])(?:\.|$)/i
export function safeName(name: string, otherwise: string): string {
  const readable = name
      .normalize('NFC')
      .replace(/[\\/:*?"<>|]/g, '-')
      .replace(/[\p{C}\p{Zl}\p{Zp}]/gu, ''),
    plain = (/^.{0,80}/su.exec(readable)?.[0] ?? '').replace(/^[. ]+|[. ]+$/g, '')
  if (plain === '') return otherwise
  return reserved.test(plain) ? `_${plain}` : plain
}
export function distinctNames(names: readonly string[]): readonly string[] {
  const used = new Set<string>()
  return names.map((name) => {
    let one = name
    for (let n = 2; used.has(one.toLowerCase()); n++) one = `${name} (${n})`
    used.add(one.toLowerCase())
    return one
  })
}
