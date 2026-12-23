import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'

const look = await readFile(new URL('look.css', import.meta.url), 'utf8')
const said = new Map(
  [...look.matchAll(/(--[a-z0-9-]+): (#[0-9a-f]{6})\b/g)].map(([, name = '', value = '']) => [name, value]),
)
const light = (name: string): number => {
  const hex = said.get(name)
  if (hex === undefined) throw new Error(`The look does not say ${name}`)
  const [red = 0, green = 0, blue = 0] = [1, 3, 5].map((at) => {
    const part = Number.parseInt(hex.slice(at, at + 2), 16) / 255
    return part <= 0.03928 ? part / 12.92 : ((part + 0.055) / 1.055) ** 2.4
  })
  return 0.2126 * red + 0.7152 * green + 0.0722 * blue
}
const contrast = (ink: string, under: string): number => {
  const [dark = 0, bright = 0] = [light(ink), light(under)].sort((a, b) => a - b)
  return (bright + 0.05) / (dark + 0.05)
}

it('U07 every ink of our look can be read on every surface that carries it [cap:WORK-K4]', () => {
  const pairs = [
    ...['--ink', '--ink-2', '--ink-3'].flatMap((ink) => ['--paper', '--desk', '--hover'].map((under) => [ink, under])),
    ...['--accent', '--bad', '--good', '--warn'].flatMap((ink) =>
      ['--paper', '--desk', `${ink}-soft`].map((under) => [ink, under]),
    ),
    ['--accent-ink', '--accent'],
  ]
  expect(pairs.filter(([ink = '', under = '']) => contrast(ink, under) < 4.5).map((pair) => pair.join(' on '))).toEqual(
    [],
  )
})
it('U07 a main button turns with the colours that a page gives us, and every question has the paper of the page [cap:WORK-K4]', () => {
  const rule = (selector: string): string => look.split('\n').find((line) => line.startsWith(selector + ' {')) ?? ''
  expect(rule('.ao-press[data-look="main"]')).toMatch(/background: var\(--ink\); color: var\(--paper\)/)
  expect(rule('.ao-press[data-look="main"]:hover:not(:disabled)')).not.toMatch(/#/)
  expect(rule('.ao-question')).toMatch(/background: var\(--paper\)/)
})
