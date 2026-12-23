import { createHash } from 'node:crypto'

export function compareAnswers(
  found: Readonly<Record<string, readonly string[]>>,
  additionallyRequired: readonly 'Node'[],
) {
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
  const standard = ['Bun', 'Chrome', 'Firefox', 'Safari']
  const qualificationTargets = [...standard, ...additionallyRequired]
  const identified = new Set(
    engines.map(({ engine }) => /^(\S+) \d+(?:\.\d+)*(?:[a-zA-Z+-][\w.-]*)?$/.exec(engine)?.[1]),
  )
  const missing = [...standard, 'Node'].filter((target) => !identified.has(target))
  const matched =
    !missing.includes('Bun') &&
    !missing.includes('Chrome') &&
    engines.every((one) => one.answers > 8000 && one.differs.length === 0)
  const qualified = matched && qualificationTargets.every((target) => identified.has(target))
  const originalQualified = matched && missing.length === 0
  return { first, engines, missing, matched, qualificationTargets, qualified, originalQualified }
}
