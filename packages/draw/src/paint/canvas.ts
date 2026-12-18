import type { ShownPicture } from './opened-picture.ts'

export interface Gradient { readonly addColorStop: (at: number, colour: string) => void }
export interface PathMaker {
  readonly moveTo: (x: number, y: number) => void
  readonly lineTo: (x: number, y: number) => void
  readonly quadraticCurveTo: (throughX: number, throughY: number, x: number, y: number) => void
  readonly bezierCurveTo: (firstX: number, firstY: number, secondX: number, secondY: number, x: number, y: number) => void
  readonly closePath: () => void
}
export interface Canvas<Path, Picture> {
  readonly save: () => void
  readonly restore: () => void
  readonly translate: (x: number, y: number) => void
  readonly scale: (x: number, y: number) => void
  readonly transform: (a: number, b: number, c: number, d: number, e: number, f: number) => void
  readonly fillRect: (x: number, y: number, width: number, height: number) => void
  readonly fill: (path: Path, rule?: 'nonzero' | 'evenodd') => void
  readonly stroke: (path: Path) => void
  readonly clip: (path: Path, rule?: 'nonzero' | 'evenodd') => void
  readonly setLineDash: (dash: number[]) => void
  readonly createLinearGradient: (fromX: number, fromY: number, toX: number, toY: number) => Gradient
  readonly createRadialGradient: (fromX: number, fromY: number, fromRadius: number, toX: number, toY: number, toRadius: number) => Gradient
  readonly drawImage: (picture: Picture, fromX: number, fromY: number, fromWidth: number, fromHeight: number, x: number, y: number, width: number, height: number) => void
  set fillStyle(value: unknown)
  set strokeStyle(value: unknown)
  set lineWidth(value: number)
  set lineCap(value: 'butt' | 'round' | 'square')
  set lineJoin(value: 'miter' | 'round' | 'bevel')
  set globalAlpha(value: number)
}
export interface Surface<Path, Picture> {
  readonly path: (path?: string) => Path
  readonly picture: (media: string) => ShownPicture<Picture> | undefined
}
