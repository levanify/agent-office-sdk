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
  const missing = ['Bun', 'Chrome', 'Firefox', 'Safari', 'Node'].filter(
    (target) => !engines.some(({ engine }) => engine.startsWith(target + ' ')),
  )
  const matched =
    !missing.includes('Bun') &&
    !missing.includes('Chrome') &&
    engines.every((one) => one.answers > 8000 && one.differs.length === 0)
  const qualified = matched && missing.every((target) => target === 'Node' && !additionallyRequired.includes(target))
  return { first, engines, missing, matched, qualified }
}
