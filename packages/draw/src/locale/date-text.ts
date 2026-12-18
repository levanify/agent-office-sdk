import type { Piece, Section } from './format-code.ts'
import { languages, type Language } from './languages.data.ts'
import type { ShownText } from './shown-text.ts'

export interface Calendar { readonly year: number; readonly month: number; readonly day: number; readonly weekday: number }
const lastDay = 2_958_465, daysTo1904 = 1_462, secondsInDay = 86_400

export function calendarOf(serial: number, date1904: boolean): Calendar {
  const n = Math.floor(serial) + (date1904 ? daysTo1904 : 0)
  if (n === 0) return { year: 1900, month: 1, day: 0, weekday: 6 }
  if (n === 60) return { year: 1900, month: 2, day: 29, weekday: 3 }
  const z = (n < 60 ? n + 1 : n) + 693_899, era = Math.floor(z / 146_097), inEra = z - era * 146_097
  const yearOfEra = Math.floor((inEra - Math.floor(inEra / 1460) + Math.floor(inEra / 36_524) - Math.floor(inEra / 146_096)) / 365)
  const dayOfYear = inEra - (365 * yearOfEra + Math.floor(yearOfEra / 4) - Math.floor(yearOfEra / 100)), part = Math.floor((5 * dayOfYear + 2) / 153)
  const month = part < 10 ? part + 3 : part - 9
  return { year: yearOfEra + era * 400 + (month <= 2 ? 1 : 0), month, day: dayOfYear - Math.floor((153 * part + 2) / 5) + 1, weekday: (((n - 1) % 7) + 7) % 7 }
}
export const languageOf = (code: number | undefined, tag: string | undefined): Language => {
  const found = languages.find((l) => code !== undefined && l.codes.includes(code)) ?? languages.find((l) => tag?.toLowerCase().startsWith(l.tag)) ?? languages[0]
  if (found === undefined) throw new Error('The table of languages is empty')
  return found
}
export function dateText(out: ShownText, value: number, section: Section, language: Language, date1904: boolean): boolean {
  const elapsed = section.pieces.some((p) => p.kind === 'elapsed')
  if (value < 0 && !(elapsed && date1904) && !date1904) return false
  if (Math.abs(value) >= lastDay + 1 - (date1904 ? daysTo1904 : 0)) return false
  const places = section.pieces.reduce((most, p) => (p.kind === 'split_second' ? Math.max(most, Math.min(3, p.count)) : most), 0)
  const unit = places === 0 ? 1 : places === 1 ? 10 : places === 2 ? 100 : 1000
  const parts = Math.round(Number((Math.abs(value) * secondsInDay).toFixed(5)) * unit), seconds = Math.floor(parts / unit)
  const days = Math.floor(seconds / secondsInDay), inDay = seconds - days * secondsInDay
  if (value < 0) out.text('-')
  const at = { date: calendarOf(days, date1904), seconds, inDay, split: String(parts - seconds * unit).padStart(places, '0'), twelve: section.pieces.some((p) => p.kind === 'half_day') }
  for (const piece of section.pieces) putDate(out, piece, at, language)
  return true
}
interface At { readonly date: Calendar; readonly seconds: number; readonly inDay: number; readonly split: string; readonly twelve: boolean }

function putDate(out: ShownText, p: Piece, at: At, language: Language): void {
  const hour = Math.floor(at.inDay / 3600), minute = Math.floor(at.inDay / 60) % 60
  const padded = (n: number, count: number): void => out.text(String(n).padStart(count, '0'))
  if (p.kind === 'elapsed') { padded(p.letter === 'h' ? Math.floor(at.seconds / 3600) : p.letter === 'm' ? Math.floor(at.seconds / 60) : at.seconds, p.count); return }
  if (p.kind === 'half_day') { out.text(hour < 12 ? p.am : p.pm); return }
  if (p.kind === 'split_second') { out.text(language.point + at.split.padEnd(p.count, '0')); return }
  if (p.kind === 'point') { out.text('.'); return }
  if (p.kind === 'digit') { out.text(p.mark === '0' ? '0' : ''); return }
  if (p.kind !== 'date') { out.piece(p); return }
  const count = Math.min(2, p.count)
  switch (p.letter) {
    case 'h': padded(at.twelve ? ((hour + 11) % 12) + 1 : hour, count); return
    case 'min': padded(minute, count); return
    case 's': padded(at.inDay % 60, count); return
    case 'y': padded(p.count <= 2 ? at.date.year % 100 : at.date.year, p.count <= 2 ? 2 : 4); return
    case 'b': padded(p.count <= 2 ? (at.date.year + 543) % 100 : at.date.year + 543, p.count <= 2 ? 2 : 4); return
    case 'd': out.text(p.count >= 4 ? language.days[at.date.weekday] ?? '' : p.count === 3 ? language.shortDays[at.date.weekday] ?? '' : String(at.date.day).padStart(p.count, '0')); return
    case 'm': {
      const month = language.months[at.date.month - 1] ?? ''
      out.text(p.count === 5 ? month.slice(0, 1) : p.count >= 4 ? month : p.count === 3 ? language.shortMonths[at.date.month - 1] ?? '' : String(at.date.month).padStart(p.count, '0'))
    }
  }
}
