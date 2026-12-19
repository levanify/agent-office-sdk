import { runChain } from '../src/documents/run-chain.ts'
import { startOf, startsOfOne, startsOfTwo, startsWithContents } from '../src/documents/chain-starts.ts'
import { runEarlierUndone, runTwoAuthors } from '../src/documents/two-author-chains.ts'

// node packages/checks/run/doc-chains.mjs [one | two | two-across | two-files | earlier | earlier-across | one-contents | two-contents | earlier-contents] [--seed number] [--count number] [--length number]
// Long random chains of document edits. one: one author, every step saved, undone and checked. two: two authors from one document, in both orders. earlier: an earlier change taken back after later ones.
// two-across and earlier-across: the same with moves between body, headers and footnotes, references to references and styles on styles. two-files: also saved as a file and opened again between the steps.
// With -contents they start from a document with a table of contents, which follows its headings.
// Without a kind it runs all of them. The tests hold a few fixed seeds. A seed that fails here belongs among them.
const asked = process.argv.slice(2), flag = (name, usual) => { const at = asked.indexOf(name); return at < 0 ? usual : Number(asked.splice(at, 2)[1]) }
const seed = flag('--seed', 1), count = flag('--count', 300), length = flag('--length', undefined)
const kinds = {
  one: [startsOfOne, (n, start) => runChain(n, length ?? 15, start), ['steps']],
  two: [startsOfTwo, (n, start) => runTwoAuthors(n, length ?? 8, start), ['both', 'clashed', 'undone', 'kept']],
  'two-across': [startsOfTwo, (n, start) => runTwoAuthors(n, length ?? 8, start, 'across parts'), ['both', 'clashed', 'undone', 'kept']],
  'two-files': [startsOfTwo, (n, start) => runTwoAuthors(n, length ?? 8, start, 'through files'), ['both', 'clashed', 'undone', 'kept']],
  earlier: [startsOfTwo, (n, start) => runEarlierUndone(n, length ?? 8, start), ['undone', 'kept', 'compared']],
  'earlier-across': [startsOfTwo, (n, start) => runEarlierUndone(n, length ?? 8, start, 'across parts'), ['undone', 'kept', 'compared']],
  'one-contents': [startsWithContents, (n, start) => runChain(n, length ?? 15, start), ['steps']],
  'two-contents': [startsWithContents, (n, start) => runTwoAuthors(n, length ?? 8, start), ['both', 'clashed', 'undone', 'kept']],
  'earlier-contents': [startsWithContents, (n, start) => runEarlierUndone(n, length ?? 8, start), ['undone', 'kept', 'compared']],
}
const unknown = asked.filter((name) => !(name in kinds))
if (unknown.length > 0 || ![seed, count].every(Number.isInteger)) { console.error(`${unknown.join(' ') || 'That'} is not a kind of chain. Say ${Object.keys(kinds).join(', ')}, and --seed and --count with a whole number`); process.exit(1) }
for (const kind of asked.length === 0 ? Object.keys(kinds) : asked) {
  const [startsFor, run, counted] = kinds[kind], starts = startsFor(), sums = Object.fromEntries(counted.map((name) => [name, 0]))
  let wrong = 0
  for (let n = seed; n < seed + count; n++) {
    let ran
    try { ran = run(n, startOf(starts, n)) } catch (error) { ran = { wrong: error.stack } }
    for (const name of counted) sums[name] += ran[name] ?? 0
    if (ran.wrong !== undefined) { wrong++; console.log(`${kind}, seed ${n}: ${ran.wrong.slice(0, 1_500)}\n`) }
  }
  console.log(`${kind}: ${count} chains from seed ${seed}, ${wrong} wrong, ${counted.map((name) => `${name} ${sums[name]}`).join(', ')}`)
  if (wrong > 0) process.exitCode = 1
}
