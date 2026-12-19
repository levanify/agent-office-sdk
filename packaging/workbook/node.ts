import { readFile } from 'node:fs/promises'
import { loadFonts } from '@office/draw'
import { report } from './report.ts'

const directory = new URL('./fonts/', import.meta.resolve('@office/draw/package.json'))
const fonts = await loadFonts((file) => readFile(new URL(file, directory)))
process.stdout.write(JSON.stringify(report(fonts)))
