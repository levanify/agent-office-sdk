import { calculation } from './table-expression.ts'
import { mayOpen } from '@office/draw'
import { fieldName, fieldWords } from './inline.ts'
import { sharedName } from './ids.ts'
import { isStandardStyle } from './document-names.ts'

type Value =
  | 'nothing'
  | 'place'
  | 'number'
  | 'levels'
  | 'look'
  | 'numbers'
  | 'date'
  | 'sign'
  | 'series'
  | 'style'
  | 'web'
  | 'left out'
interface Grammar {
  readonly says: readonly Value[]
  readonly switches: Readonly<Record<string, Value>>
}
const numbers: Readonly<Record<string, Value>> = { '\\*': 'look', '\\#': 'numbers' }
const grammar: ReadonlyMap<string, Grammar> = new Map<string, Grammar>([
  ['PAGE', { says: [], switches: numbers }],
  ['NUMPAGES', { says: [], switches: numbers }],
  ['SECTIONPAGES', { says: [], switches: numbers }],
  ['SECTION', { says: [], switches: numbers }],
  ['PAGEREF', { says: ['place'], switches: { ...numbers, '\\h': 'nothing', '\\p': 'nothing' } }],
  ['NOTEREF', { says: ['place'], switches: { ...numbers, '\\h': 'nothing', '\\p': 'nothing', '\\f': 'nothing' } }],
  [
    'REF',
    {
      says: ['place'],
      switches: {
        ...numbers,
        '\\h': 'nothing',
        '\\p': 'nothing',
        '\\f': 'nothing',
        '\\n': 'nothing',
        '\\r': 'nothing',
        '\\w': 'nothing',
        '\\t': 'nothing',
        '\\d': 'sign',
      },
    },
  ],
  [
    'SEQ',
    {
      says: ['series'],
      switches: { ...numbers, '\\c': 'nothing', '\\h': 'nothing', '\\n': 'nothing', '\\r': 'number', '\\s': 'number' },
    },
  ],
  [
    'TOC',
    {
      says: [],
      switches: {
        ...numbers,
        '\\o': 'levels',
        '\\n': 'levels',
        '\\l': 'levels',
        '\\h': 'nothing',
        '\\z': 'nothing',
        '\\u': 'nothing',
        '\\w': 'nothing',
        '\\x': 'nothing',
        '\\p': 'sign',
        '\\d': 'sign',
        '\\b': 'place',
        '\\a': 'series',
        '\\c': 'series',
        '\\s': 'series',
        '\\f': 'left out',
        '\\t': 'left out',
      },
    },
  ],
  [
    'STYLEREF',
    {
      says: ['style'],
      switches: {
        ...numbers,
        '\\l': 'nothing',
        '\\n': 'nothing',
        '\\p': 'nothing',
        '\\r': 'nothing',
        '\\t': 'nothing',
        '\\w': 'nothing',
      },
    },
  ],
  [
    'DATE',
    { says: [], switches: { '\\*': 'look', '\\@': 'date', '\\l': 'nothing', '\\s': 'nothing', '\\h': 'nothing' } },
  ],
  ['TIME', { says: [], switches: { '\\*': 'look', '\\@': 'date' } }],
  [
    'HYPERLINK',
    {
      says: ['web'],
      switches: {
        '\\l': 'place',
        '\\h': 'nothing',
        '\\m': 'nothing',
        '\\n': 'nothing',
        '\\o': 'left out',
        '\\t': 'left out',
      },
    },
  ],
  ['FORMTEXT', { says: [], switches: {} }],
  ['FORMCHECKBOX', { says: [], switches: {} }],
  ['FORMDROPDOWN', { says: [], switches: {} }],
])
const looks =
  /^(?:MERGEFORMAT|CHARFORMAT|Arabic|ArabicDash|ROMAN|roman|ALPHABETIC|alphabetic|Ordinal|OrdText|CardText|DollarText|Hex|Upper|Lower|FirstCap|Caps|SBCHAR|DBCHAR|hps)$/i
const series =
  /^(?:Table|Figure|Equation|Chart|Exhibit|Illustration|Picture|Photo|Map|Box|Appendix|Tabelle|Abbildung|Gleichung|Diagramm|Tableau|Équation|Graphique|Tabla|Figura|Ecuación|Ilustración|Gráfico|Tabella|Equazione|Grafico|Tabela|Equação|Tabel|Figuur|Afbeelding|Vergelijking|Tabell|Figur|Ekvation|Likning|Ligning|表|图|圖|図|数式|公式|표|그림|수식)$/i
const placeLike = /^_(?:Toc|Ref|Hlk|Hlt)\d{1,12}$|^_(?:Toc|Ref)[0-9a-z]+x[0-9a-z]+$/
export const placeForAll = (name: string): string =>
  placeLike.test(name) ? name : `_Ref${sharedName(name.toLowerCase())}`
const seriesForAll = (name: string): string => (series.test(name) ? name : `Series_${sharedName(name)}`)

const quoted = (word: string): string => (word !== '' && /^[^\s"\\]+$/.test(word) ? word : `"${word}"`)
export interface ShownCode {
  readonly code: string
  readonly place: string | undefined
  readonly style: string | undefined
}
export function codeForAll(code: string): ShownCode | undefined {
  if (code.trim().startsWith('='))
    return calculation(code.trim()) === undefined
      ? undefined
      : { code: code.trim(), place: undefined, style: undefined }
  const name = fieldName(code),
    known = grammar.get(name),
    words = fieldWords(code).slice(1),
    out = [name],
    says = [...(known?.says ?? [])]
  if (name === 'EQ') return /^\s*EQ\s+\\[a-z*]/i.test(code) ? { code, place: undefined, style: undefined } : undefined
  if (known === undefined) return undefined
  let place: string | undefined, style: string | undefined
  const said = (kind: Value, word: string): string | undefined => {
    switch (kind) {
      case 'nothing':
      case 'left out':
        return ''
      case 'place':
        place = placeForAll(word)
        return place
      case 'series':
        return seriesForAll(word)
      case 'style':
        style = word
        return /^[1-9]$/.test(word) || isStandardStyle(word) ? word : undefined
      case 'web':
        return mayOpen(word) ? word : undefined
      case 'number':
        return /^\d{1,9}$/.test(word) ? word : undefined
      case 'levels':
        return /^\d{1,2}(?:-\d{1,2})?$/.test(word) ? word : undefined
      case 'look':
        return looks.test(word) ? word : undefined
      case 'numbers':
        return /^[-+#0x.,;%() \p{Sc}]{1,40}$/u.test(word) ? word : undefined
      case 'date':
        return /^(?:[dMyhHmsaAp/.,:\s年月日-]|AM\/PM|am\/pm){1,40}$/.test(word) ? word : undefined
      case 'sign':
        return /^[^\p{L}\p{N}]{0,5}$/u.test(word) ? word : undefined
    }
  }
  for (let i = 0; i < words.length; i++) {
    const word = words[i] ?? '',
      kind = /^\\./.test(word) ? known.switches[word.toLowerCase()] : says.shift()
    if (kind === undefined) return undefined
    const isSwitch = word.startsWith('\\'),
      argument = isSwitch ? words[i + 1] : word,
      takes = !isSwitch || (argument !== undefined && kind !== 'nothing' && !argument.startsWith('\\'))
    if (isSwitch && takes) i++
    if (kind === 'left out') continue
    if (isSwitch) out.push(word)
    if (!takes || argument === undefined) continue
    const next = said(kind, argument)
    if (next === undefined) return undefined
    out.push(quoted(next))
  }
  return { code: ` ${out.join(' ')} `, place, style }
}
