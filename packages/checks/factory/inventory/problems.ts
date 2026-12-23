import { basics, editsOfEveryFile, type Entry, type Facts, type Product } from './entry.ts'

const twice = (names: readonly string[]): readonly string[] => [
  ...new Set(names.filter((name, i) => names.indexOf(name) !== i)),
]
function ofEntry(entry: Entry, facts: Facts): readonly string[] {
  const { id, name, without = {}, isTimed = false } = entry,
    proofs = facts.proofs.get(id) ?? [],
    proven = new Set(proofs.map((p) => p.basic)),
    known = facts.names.get(id),
    wrong: string[] = []
  if (known === undefined) wrong.push(`${id} is not in specifications.json`)
  else if (known !== name) wrong.push(`${id} is called "${known}" in specifications.json, not "${name}"`)
  if ((facts.tests.get(id) ?? []).length === 0) wrong.push(`${id} ${name} has no test`)
  for (const basic of basics) {
    const why = without[basic]
    if (!proven.has(basic) && why === undefined) wrong.push(`${id} ${name} has no test that it is ${basic}`)
    if (proven.has(basic) && why !== undefined)
      wrong.push(`${id} ${name} has a test that it is ${basic} now. Take "${basic}" out of "without"`)
  }
  if (isTimed !== proven.has('timed'))
    wrong.push(isTimed ? `${id} ${name} lost its speed test` : `${id} ${name} has a speed test. Add "isTimed"`)
  return wrong
}
export function problemsIn(products: readonly Product[], facts: Facts): readonly string[] {
  const entries = products.flatMap((p) => p.entries),
    ids = new Set(entries.map((e) => e.id)),
    wrong = twice(entries.map((e) => e.id)).map((id) => `${id} is listed twice`)
  for (const product of products) {
    const owned = product.entries.flatMap((e) => e.edits)
    for (const edit of product.edits)
      if (!owned.includes(edit) && !editsOfEveryFile.has(edit))
        wrong.push(`${product.name}: the edit ${edit} belongs to no feature`)
    for (const edit of owned)
      if (!product.edits.includes(edit)) wrong.push(`${product.name}: there is no edit ${edit} any more`)
    for (const edit of twice(owned)) wrong.push(`${product.name}: the edit ${edit} belongs to two features`)
    for (const name of product.functions)
      if ((facts.tests.get(`FN-${name.replaceAll('.', '_')}`) ?? []).length === 0)
        wrong.push(`${product.name}: the function ${name} has no test`)
  }
  for (const id of facts.names.keys())
    if (/^(?:SH|SL|DO)-\d+$/.test(id) && !ids.has(id))
      wrong.push(`${id} ${facts.names.get(id)} is not in the inventory`)
  for (const [id, files] of facts.marked)
    if (/^(?:SH|SL|DO)-\d+$/.test(id) && !ids.has(id)) wrong.push(`${files[0]} names ${id}, which does not exist`)
  return [...wrong, ...entries.flatMap((entry) => ofEntry(entry, facts))]
}
