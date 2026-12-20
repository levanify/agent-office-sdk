export interface Flow {
  readonly box: { readonly width: number }
  readonly size: number
  readonly text: string
  readonly fit?: 'wrap' | undefined
}
interface Row { readonly start: number; readonly end: number; readonly soft: boolean }

export function rows({ box, size, text, fit }: Flow): readonly Row[] {
  const capacity = fit === 'wrap' ? Math.max(1, Math.floor(box.width * 5 / (size * 3))) : text.length + 1
  const result: Row[] = []
  let start = 0
  for (const line of text.split('\n')) {
    const end = start + line.length
    let soft = false
    do {
      const next = Math.min(start + capacity, end)
      result.push({ start, end: next, soft })
      soft = true
      start = next
    } while (start < end)
    start++
  }
  return result
}
