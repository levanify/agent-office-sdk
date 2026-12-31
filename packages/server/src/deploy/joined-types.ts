import { Effect } from 'effect'
import { readFile } from 'node:fs/promises'
import { loadFonts, type FontBook } from '@office/draw'
import type { RustModule } from '@office/sheet'
import type { Served } from '../artifacts/open-file.ts'
import { decks } from './decks.ts'
import { documents } from './documents.ts'
import { spreadsheets } from './spreadsheets.ts'
import { onDisk } from '../store/db/trouble.ts'

export const joinedTypes = Effect.fn('joinedTypes')(function* <Additional extends Served = never>(
  fontFolder: URL,
  additional?: (fonts: FontBook) => readonly Additional[],
  engine?: RustModule,
) {
  const fonts = yield* onDisk(() => loadFonts((file) => readFile(new URL(file, fontFolder))))
  return [spreadsheets(fonts, engine), decks(fonts), documents(fonts), ...(additional?.(fonts) ?? [])]
})
