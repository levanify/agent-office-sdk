import { digitWidth } from '@office/draw'
import type { Font } from './style.ts'

const usualDigit = 7, edge = 5, dots = 96 / 72
const round = (n: number): number => Math.round(n * 1e6) / 1e6
export const shownWidth = (width: number): number => (width * usualDigit < usualDigit + edge ? round((width * usualDigit) / (usualDigit + edge)) : round((width * usualDigit - edge) / usualDigit))
export const fileWidth = (shown: number): number => round(shown < 1 ? (shown * (usualDigit + edge)) / usualDigit : (shown * usualDigit + edge) / usualDigit)
export const digitPixels = (size: number, ofOneDigit: number): number => Math.max(1, Math.round(ofOneDigit * size * dots))
export const digitOf = ({ name: family, size, bold, italic }: Font): number => digitPixels(size, digitWidth({ family, bold, italic }))
export const columnPixels = (shown: number, digit: number): number => Math.floor(fileWidth(shown) * digit + 0.5)
export const shownOfPixels = (pixels: number, digit: number): number => shownWidth(pixels / digit)
