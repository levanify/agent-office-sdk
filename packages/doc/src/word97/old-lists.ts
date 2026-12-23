import { element, type Element } from '@office/ooxml'
import { put, setting } from '../model/tree.ts'
import { settingsIn } from './changes.ts'
import { numberFormats } from './codes.data.ts'
import type { OldFile } from './file-head.ts'
import type { Losses } from './losses.ts'
import { paragraphProperties } from './paragraph-look.ts'
import { runProperties, type Names } from './run-look.ts'
import type { Stream } from './stream.ts'

interface Level {
  readonly look: Element
  readonly end: number
}
const formats: ReadonlyMap<number, string> = new Map(numberFormats),
  sides = ['left', 'center', 'right'] as const,
  follows = ['tab', 'space', 'nothing'] as const,
  mostLists = 4096
function levelAt(part: Stream, at: number, index: number, names: Names): Level | undefined {
  if (!part.holds(at, 30)) return undefined
  const runs = part.byte(at + 24),
    paragraphs = part.byte(at + 25),
    from = at + 28
  if (!part.holds(from, paragraphs + runs + 2)) return undefined
  const letters = part.word(from + paragraphs + runs)
  if (!part.holds(from + paragraphs + runs + 2, 2 * letters)) return undefined
  const text = part.text(from + paragraphs + runs + 2, letters),
    kind = part.byte(at + 4),
    follow = follows[part.byte(at + 15)] ?? 'tab',
    look = paragraphProperties([...settingsIn(part.part(from, paragraphs))], new Set()),
    kept = ['w:ind', 'w:tabs'].flatMap((name) => look.children.filter((c) => typeof c !== 'string' && c.name === name)),
    run = runProperties([...settingsIn(part.part(from + paragraphs, runs))], names)
  const shown = Array.from(text, (letter) => {
    const code = letter.charCodeAt(0)
    return code < 9 ? `%${code + 1}` : code < 32 ? '' : letter
  }).join('')
  let own = element('w:pPr')
  for (const one of kept) if (typeof one !== 'string') own = put(own, one)
  return {
    end: from + paragraphs + runs + 2 + 2 * letters,
    look: element('w:lvl', { 'w:ilvl': index }, [
      setting('w:start', Math.min(32767, part.long(at))),
      setting('w:numFmt', formats.get(kind) ?? 'decimal'),
      ...((part.byte(at + 5) & 4) === 0 ? [] : [element('w:isLgl')]),
      ...(follow === 'tab' ? [] : [setting('w:suff', follow)]),
      setting('w:lvlText', kind === 255 ? '' : shown),
      setting('w:lvlJc', sides[part.byte(at + 5) & 3] ?? 'left'),
      ...(own.children.length === 0 ? [] : [own]),
      ...(run.children.length === 0 ? [] : [run]),
    ]),
  }
}
export interface OldLists {
  readonly tree: Element | undefined
  readonly known: ReadonlySet<number>
}
export function listsIn(file: OldFile, names: Names, losses: Losses): OldLists {
  const heads = file.table('lists'),
    part = file.tableFrom('lists'),
    uses = file.table('listsUsed')
  if (heads.length < 2 || uses.length < 4) return { tree: undefined, known: new Set() }
  const count = Math.min(mostLists, heads.word(0)),
    abstracts: Element[] = [],
    numbers = new Map<number, number>()
  let at = heads.length,
    isWhole = true
  for (let i = 0; i < count && heads.holds(2 + 28 * i, 28); i++) {
    const head = 2 + 28 * i,
      simple = (heads.byte(head + 26) & 1) !== 0,
      levels: Element[] = []
    for (let j = 0; isWhole && j < (simple ? 1 : 9); j++) {
      const level = levelAt(part, at, j, names)
      if (level === undefined) {
        isWhole = false
        break
      }
      levels.push(level.look)
      at = level.end
    }
    if (levels.length === 0) continue
    numbers.set(heads.long(head), i)
    abstracts.push(
      element('w:abstractNum', { 'w:abstractNumId': i }, [
        setting('w:multiLevelType', simple ? 'singleLevel' : 'multilevel'),
        ...levels,
      ]),
    )
  }
  if (!isWhole) losses.add('damaged list settings')
  const used = Math.min(mostLists, uses.long(0)),
    known = new Set<number>(),
    nums: Element[] = []
  let next = 4 + 16 * used
  for (let i = 0; i < used && uses.holds(4 + 16 * i, 16); i++) {
    const from = 4 + 16 * i,
      list = numbers.get(uses.long(from)),
      overrides: Element[] = []
    if (uses.holds(next, 4)) next += 4
    for (let j = 0; j < Math.min(9, uses.byte(from + 12)) && uses.holds(next, 8); j++) {
      const about = uses.long(next + 4),
        index = about & 0xf,
        starts = uses.long(next)
      next += 8
      const level = (about & 0x20) !== 0 ? levelAt(uses, next, Math.min(8, index), names) : undefined
      if (level !== undefined) next = level.end
      overrides.push(
        element('w:lvlOverride', { 'w:ilvl': Math.min(8, index) }, [
          ...((about & 0x10) !== 0 && level === undefined ? [setting('w:startOverride', Math.min(32767, starts))] : []),
          ...(level === undefined ? [] : [level.look]),
        ]),
      )
    }
    if (list === undefined) continue
    known.add(i + 1)
    nums.push(element('w:num', { 'w:numId': i + 1 }, [setting('w:abstractNumId', list), ...overrides]))
  }
  return {
    tree: abstracts.length === 0 ? undefined : element('w:numbering', {}, [...abstracts, ...nums]),
    known,
  }
}
