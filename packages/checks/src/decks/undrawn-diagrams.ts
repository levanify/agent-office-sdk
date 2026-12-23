import { asFile, TryDeck } from './try-deck.ts'

const isDrawing = (path: string): boolean => path.startsWith('ppt/diagrams/drawing')
export function diagrams(slides: number): Uint8Array {
  const deck = new TryDeck()
  for (let n = 1; n <= slides; n++)
    deck.does(
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      {
        edit: 'setDiagram',
        action: 'create',
        slide: `Slide ${n}`,
        name: 'Team',
        layout: 'down',
        position: { x: 10, y: 30, width: 640, height: 360 },
        nodes: [
          { id: 1, parent: null, text: 'Board' },
          { id: 2, parent: 1, text: 'West' },
        ],
      },
    )
  return asFile(deck.deck)
}
export const undrawn = (path: string, text: string): string =>
  isDrawing(path) ? text.replace(/<dsp:sp[ >][\s\S]*<\/dsp:sp>/, '') : text
