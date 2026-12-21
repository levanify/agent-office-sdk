import { createHash } from 'node:crypto'

export function compareAnswers(found: Readonly<Record<string, readonly string[]>>, missing: readonly string[]) {
  const reference = Object.entries(found)[0]
  if (reference === undefined) throw new Error('No engine answers')
  const [first, must] = reference
  const engines = Object.entries(found).map(([engine, lines]) => ({
    engine,
    answers: lines.length,
    print: createHash('sha256').update(lines.join('\n')).digest('hex').slice(0, 16),
    differs: lines.flatMap((line, i) => (line === must[i] ? [] : [`${line} instead of ${must[i]}`])).slice(0, 10),
  }))
  return { first, engines, missing }
}
