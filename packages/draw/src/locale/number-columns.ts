const number = /^[\s(\u2212+-]*[$€£¥]?\s*\(?[\d.,\s]*\d[\d.,\s]*\)?\s*(%|x|bn|m|k|bps|pp)?\)?\s*$/i, nothing = /^(?:[-\u2013]|n\.?\/?[am]\.?)?$/i

export function numberColumns(rows: readonly (readonly string[])[], headings: number): readonly boolean[] {
  const count = rows.reduce((most, row) => Math.max(most, row.length), 0), body = rows.slice(headings)
  return Array.from({ length: count }, (_, c) => {
    const said = body.map((row) => (row[c] ?? '').trim()).filter((text) => !nothing.test(text))
    return (c > 0 || count === 1) && said.length > 0 && said.every((text) => number.test(text))
  })
}
