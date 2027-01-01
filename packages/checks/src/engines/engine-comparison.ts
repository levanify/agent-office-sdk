import { createHash } from 'node:crypto'

const needed = ['Node', 'Chrome', 'Firefox', 'Safari']
export function compareAnswers(found: Readonly<Record<string, readonly string[]>>) {
  const reference = Object.entries(found)[0]
  if (reference === undefined) throw new Error('No engine answers')
  const [first, must] = reference
  const engines = Object.entries(found).map(([engine, lines]) => {
    const differs: string[] = []
    for (let i = 0; i < Math.max(must.length, lines.length) && differs.length < 10; i++) {
      if (lines[i] !== must[i]) differs.push(`${i + 1}: ${lines[i] ?? 'missing'} instead of ${must[i] ?? 'missing'}`)
    }
    return {
      engine,
      answers: lines.length,
      print: createHash('sha256').update(JSON.stringify(lines)).digest('hex'),
      differs,
    }
  })
  const identified = new Set(
    engines.map(({ engine }) => /^(\S+) \d+(?:\.\d+)*(?:[a-zA-Z+-][\w.-]*)?$/.exec(engine)?.[1]),
  )
  const missing = needed.filter((target) => !identified.has(target))
  const matched =
    !missing.includes('Node') &&
    !missing.includes('Chrome') &&
    engines.every((one) => one.answers > 8000 && one.differs.length === 0)
  return { first, engines, missing, matched, qualified: matched && missing.length === 0 }
}
