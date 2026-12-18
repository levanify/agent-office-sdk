import { readFile } from 'node:fs/promises'
import { loadFonts } from '@office/draw'
import type { Served } from '../artifacts/open-file.ts'
import { decks } from './decks.ts'
import { documents } from './documents.ts'
import { spreadsheets } from './spreadsheets.ts'

export async function joinedTypes(fontFolder: URL): Promise<readonly Served[]> {
  const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
  return [spreadsheets(fonts), decks(fonts), documents(fonts)]
}
