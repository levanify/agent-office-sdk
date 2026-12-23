import { readFile } from 'node:fs/promises'
import type { FileKind } from '@office/core'
import { loadFonts, type FontBook } from '@office/draw'
import type { Served } from '../artifacts/open-file.ts'
import { decks } from './decks.ts'
import { documents } from './documents.ts'
import { spreadsheets } from './spreadsheets.ts'

export async function joinedTypes<Additional extends Served = never>(
  fontFolder: URL,
  additional?: (fonts: FontBook) => readonly Additional[],
): Promise<readonly (Served<FileKind> | Additional)[]> {
  const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
  return [spreadsheets(fonts), decks(fonts), documents(fonts), ...(additional?.(fonts) ?? [])]
}
