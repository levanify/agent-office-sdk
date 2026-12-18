export function changeDigits(format: string, by: 1 | -1, shown: string): string {
  const start = format === 'General' || format === '@' ? `0${/\.\d+/.exec(shown)?.[0].replace(/\d/g, '0') ?? ''}` : format
  return start.split(/;(?=(?:[^"]*"[^"]*")*[^"]*$)/).map((section) => {
    let done = false
    return (section.match(/"[^"]*"|\\.|\[[^\][]*\]|_.|\*.|[^"\\[_*]+/g) ?? []).map((piece) => {
      if (done || /^["\\[_*]/.test(piece) || !/[0#?]/.test(piece)) return piece
      done = true
      return changeIn(piece, by)
    }).join('')
  }).join(';')
}
function changeIn(piece: string, by: 1 | -1): string {
  const point = /\.([0#?]*)/.exec(piece)
  if (point !== null) {
    const digits = point[1] ?? '', next = by > 0 ? `.${digits}0` : digits.length <= 1 ? '' : `.${digits.slice(0, -1)}`
    return piece.slice(0, point.index) + next + piece.slice(point.index + point[0].length)
  }
  if (by < 0) return piece
  const last = Math.max(piece.lastIndexOf('0'), piece.lastIndexOf('#'), piece.lastIndexOf('?')), power = /E[+-]/i.exec(piece)?.index
  const at = power ?? last + 1
  return `${piece.slice(0, at)}.0${piece.slice(at)}`
}
