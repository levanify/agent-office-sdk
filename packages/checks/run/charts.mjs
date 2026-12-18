import { spawn } from 'node:child_process'
import { readFile } from 'node:fs/promises'
import { createInterface } from 'node:readline'
import { fileURLToPath } from 'node:url'

const [count = '5000', first = '1', inside] = process.argv.slice(2), from = Number(first), to = from + Number(count) - 1, longest = 60_000
if (inside === 'inside') {
  const { loadFonts } = await import('../../draw/src/public.ts'), { prove } = await import('../src/charts/chart-proofs.ts'), fonts = await loadFonts((file) => readFile(new URL(`../../draw/fonts/${file}`, import.meta.url)))
  for (let seed = from; seed <= to; seed++) {
    console.log(JSON.stringify({ begins: seed }))
    try {
      const { wrong, measured, refused, said } = prove(seed, fonts)
      console.log(JSON.stringify({ seed, wrong, measured, refused, said: wrong.length === 0 ? undefined : said }))
    } catch (problem) { console.log(JSON.stringify({ seed, wrong: [String(problem?.stack ?? problem)], measured: false })) }
  }
} else {
  const child = spawn(process.execPath, ['--disable-warning=ExperimentalWarning', fileURLToPath(import.meta.url), count, first, 'inside'], { stdio: ['ignore', 'pipe', 'inherit'] }), told = { drawn: 0, measured: 0, refused: 0, wrong: 0 }
  let now = from, hung = false, timer
  const wait = () => { clearTimeout(timer); timer = setTimeout(() => { hung = true; child.kill('SIGKILL') }, longest) }
  wait()
  for await (const line of createInterface({ input: child.stdout })) {
    const { begins, seed, wrong, measured, refused, said } = JSON.parse(line)
    wait()
    if (begins !== undefined) { now = begins; continue }
    if (refused === undefined) told.drawn++; else told.refused++
    if ((seed - from + 1) % 500 === 0) console.log(`${seed - from + 1} of ${count}`)
    if (measured) told.measured++
    if (wrong.length > 0) { told.wrong++; if (told.wrong <= 20) console.log(`chart ${seed}: ${wrong.slice(0, 3).join('\n  ')}\n  ${said ?? ''}`) }
  }
  clearTimeout(timer)
  if (hung) console.log(`chart ${now} did not end within ${longest / 1000} seconds`)
  const isWhole = !hung && told.drawn + told.refused === Number(count)
  console.log(`charts ${from} to ${to}: ${told.drawn} drawn, ${told.measured} of them measured against their axes, ${told.refused} refused as input, ${told.wrong} wrong`)
  process.exitCode = isWhole && told.wrong === 0 ? 0 : 1
}
