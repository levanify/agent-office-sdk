import { showsPercent } from '../changing/typed-text.ts'

interface Written { readonly text: string; readonly from: number; readonly to: number }
const number = /^[-+]?[\d.,]*(?:e[-+]?\d*)?%$/i
export function withPercentSign(before: string, now: Written, format: string): Written {
  const { text, to } = now, isBeforeLast = to === text.length - 1, shorter = { ...now, text: text.slice(0, -1) }
  if (/^[-+]?$/.test(before) && /^[-+]?\d$/.test(text) && showsPercent(format)) return { text: `${text}%`, from: to, to }
  if (!isBeforeLast || !text.endsWith('%')) return now
  if (/^[-+]?[\d.,]+%%$/.test(text)) return { ...shorter, from: to, to }
  return number.test(before) && !number.test(text) && text.length > before.length ? shorter : now
}
