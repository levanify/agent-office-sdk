import type { DelimitedOutput, SlideOutput } from '@office/core'
import { fileFormats, type FileKind } from '@office/core'
import type { MenuItem } from '@office/draw/editor'
import type { DocumentCopy, DownloadFormat } from '../connection/papers.ts'

export interface Wanted {
  readonly delimited?: DelimitedOutput
  readonly slides?: SlideOutput
  readonly encoding?: 'jpeg' | 'png'
  readonly width?: number
  readonly format: DownloadFormat
  readonly locked?: boolean
  readonly numbersOnly?: boolean
  readonly toRefresh?: boolean
  readonly place?: string
}
export const sheetOf = (place: string): string => {
  const at = place.lastIndexOf('!')
  return at < 0 ? place : place.slice(0, at)
}
const documentCopies: readonly (readonly [DocumentCopy, string])[] = [
  ['doc', 'Word 97–2003 (DOC)'],
  ['odt', 'OpenDocument text (ODT)'],
  ['rtf', 'Rich text (RTF)'],
  ['html', 'Web page (HTML)'],
]
interface Offered {
  readonly kind: FileKind
  readonly full: boolean
  readonly uploaded: boolean
  readonly place: string | undefined
  readonly get: (wanted: Wanted) => void
  readonly say: (words: string) => void
  readonly textSettings: () => void
  readonly choosePages: () => void
}
export function downloadItems({
  kind,
  full,
  uploaded,
  place,
  get,
  say,
  textSettings,
  choosePages,
}: Offered): readonly MenuItem[] {
  return [
    {
      says: fileFormats[kind].office,
      icon: fileFormats[kind].icon,
      onPress: () => {
        get({ format: 'office' })
      },
    },
    {
      says: `${fileFormats[kind].office} with a password`,
      onPress: () => {
        get({ format: 'office', locked: true })
      },
    },
    ...(kind === 'spreadsheet'
      ? [
          {
            says: 'Excel file with numbers instead of formulas',
            onPress: () => {
              get({ format: 'office', numbersOnly: true })
            },
          },
        ]
      : []),
    {
      says: 'PDF',
      icon: 'file',
      onPress: () => {
        get({ format: 'pdf' })
      },
    },
    ...(kind === 'document'
      ? [
          { says: 'Pages as PDF', onPress: choosePages },
          ...documentCopies.map(([format, says]) => ({
            says,
            onPress: () => {
              get({ format })
            },
          })),
        ]
      : []),
    ...(kind === 'deck'
      ? [
          {
            says: 'Visible slides only',
            onPress: () => {
              get({ format: 'pdf', slides: {} })
            },
          },
          {
            says: 'Handouts from master',
            onPress: () => {
              get({ format: 'pdf', slides: { layout: 'handouts' } })
            },
          },
          ...(['handouts2', 'handouts3', 'handouts4', 'handouts6', 'handouts9'] as const).map((layout) => ({
            says: 'Handouts · ' + layout.slice(-1) + ' per page',
            onPress: () => {
              get({ format: 'pdf', slides: { layout } })
            },
          })),
          ...(full
            ? [
                {
                  says: 'Speaker notes',
                  onPress: () => {
                    get({ format: 'pdf', slides: { layout: 'notes' } })
                  },
                },
              ]
            : []),
          ...(['png', 'jpeg'] as const).map((encoding) => ({
            says: 'Visible slides as ' + encoding.toUpperCase() + ' · ZIP',
            onPress: () => {
              get({ format: 'png', slides: {}, encoding, width: 1920 })
            },
          })),
        ]
      : []),
    ...(kind === 'deck' && place !== undefined
      ? (['png', 'jpeg'] as const).flatMap((format) =>
          [960, 1920].map((width) => ({
            says: 'This slide as ' + format.toUpperCase() + ' · ' + width + ' px',
            onPress: () => {
              get({ format: 'png', encoding: format, width, place })
            },
          })),
        )
      : []),
    ...(fileFormats[kind].csv
      ? (['csv', 'tsv'] as const).map((format) => ({
          says: 'This sheet as ' + format.toUpperCase(),
          onPress: () => {
            get({ format, ...(place === undefined ? {} : { place: sheetOf(place) }) })
          },
        }))
      : []),
    ...(kind === 'spreadsheet'
      ? [
          {
            says: 'Text file settings',
            onPress: () => textSettings(),
          },
          {
            says: 'OpenDocument spreadsheet (ODS)',
            onPress: () => {
              get({ format: 'ods' })
            },
          },
          ...(['xls', 'xlsb'] as const).flatMap((format) => [
            {
              says: format === 'xls' ? 'Excel 97–2003 workbook (XLS)' : 'Excel binary workbook (XLSB)',
              onPress: () => {
                get({ format })
              },
            },
            {
              says: 'This sheet as ' + format.toUpperCase(),
              onPress: () => {
                const current = place === undefined ? undefined : sheetOf(place)
                if (current === undefined) {
                  say('Select a cell on the sheet to download.')
                  return
                }
                get({ format, place: current })
              },
            },
          ]),
        ]
      : []),
    ...(full && uploaded
      ? [
          {
            says: 'The file as it was uploaded',
            lineAbove: true,
            onPress: () => {
              get({ format: 'original' })
            },
          },
        ]
      : []),
  ]
}
