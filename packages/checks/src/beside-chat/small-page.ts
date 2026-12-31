import { Schema } from 'effect'
import { letterAt, LinkCard, moveAmong, moveInGrid, openLink, paintMark } from '@office/draw/editor'
import { answered, pictureOfCells, printPictures } from '@office/draw/editor/effect'
import { createElement } from 'react'
import { flushSync } from 'react-dom'
import { createRoot } from 'react-dom/client'

const add = (markup: string): HTMLElement => {
    const box = document.createElement('div')
    box.innerHTML = markup
    document.body.append(box)
    return box
  },
  focused = (): string => document.activeElement?.id ?? '',
  canvas = (): readonly [HTMLCanvasElement, CanvasRenderingContext2D] => {
    const made = document.createElement('canvas'),
      context = made.getContext('2d')
    if (context === null) throw new Error('No canvas')
    made.width = 40
    made.height = 30
    return [made, context]
  }

function goesThroughAMenu(): readonly string[] {
  const menu = add('<button id="cut"></button><button disabled></button><button id="paste"></button>')
  return [1, 1, 1].map((by) => {
    moveAmong(menu, by)
    return focused()
  })
}
function goesDownAColumn(): string {
  const grid = add(
      '<table><tr><td><input></td><td><input id="b1"></td></tr><tr><td><input></td><td><input id="b2"></td></tr></table>',
    ),
    from = grid.querySelector('#b1')
  if (from !== null) moveInGrid(grid, from, 1)
  return focused()
}
function findsTheLetter(): number | undefined {
  const line = add('<p style="font:20px monospace">SU<b>M(A1)</b></p>'),
    letters = document.createRange(),
    bold = line.querySelector('b')?.firstChild
  if (!(bold instanceof Text)) return undefined
  letters.setStart(bold, 2)
  letters.setEnd(bold, 3)
  const { left, top, height } = letters.getBoundingClientRect()
  return letterAt(line, { clientX: left + 1, clientY: top + height / 2 })
}
function opensALink(): readonly unknown[] {
  let asked: readonly unknown[] = []
  window.open = (...what) => {
    asked = what
    return null
  }
  openLink('https://example.com/')
  return asked
}
function marksABar(): readonly number[] {
  const [, context] = canvas()
  paintMark(
    context,
    {
      series: 0,
      seriesId: 0,
      point: 0,
      key: 0,
      value: 1,
      axis: 'first',
      frame: { x: 10, y: 10, width: 20, height: 10 },
    },
    1,
    '#ff0000',
  )
  return [...context.getImageData(10, 15, 1, 1).data, ...context.getImageData(20, 15, 1, 1).data]
}
async function cutsThePictureOfCells(): Promise<unknown> {
  const [drawn, context] = canvas(),
    asked: unknown[] = []
  context.fillRect(10, 10, 5, 5)
  const from = { file: 'f_1', sheet: 'Costs', rows: [2], columns: ['B'] },
    picture = await answered(
      pictureOfCells(
        {
          ask: (action, input, reply) => {
            asked.push(action, input)
            return Promise.resolve(
              Schema.decodeUnknownSync(reply)({ picture: drawn.toDataURL('image/png').split(',')[1] }),
            )
          },
          sendFile: ({ name }) => Promise.resolve(name),
        },
        from,
      ),
    )
  return { asked, picture }
}
async function printsPages(): Promise<unknown> {
  const [drawn] = canvas(),
    printing = answered(printPictures('Report', [{ address: drawn.toDataURL('image/png'), width: 400, height: 300 }])),
    inside = [...document.querySelectorAll('iframe')].at(-1)?.contentWindow
  let prints = 0
  if (inside) inside.print = () => prints++
  await printing
  return { prints, title: inside?.document.title, pages: inside?.document.images.length }
}
function asksBeforeTypingOver(): unknown {
  const box = add(''),
    said: string[] = []
  flushSync(() => {
    createRoot(box).render(
      createElement(LinkCard, {
        link: { address: 'Costs!B2', file: 'Budget' },
        at: { x: 0, y: 0 },
        onOver: () => said.push('over'),
        onKeep: () => said.push('keep'),
      }),
    )
  })
  for (const button of box.querySelectorAll('button')) button.click()
  return { text: box.querySelector('p')?.textContent, said }
}

document.title = JSON.stringify({
  menu: goesThroughAMenu(),
  grid: goesDownAColumn(),
  letter: findsTheLetter(),
  link: opensALink(),
  mark: marksABar(),
  cells: await cutsThePictureOfCells(),
  printed: await printsPages(),
  card: asksBeforeTypingOver(),
})
