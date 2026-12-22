import { expect } from 'vitest'
import { pdf } from '../public.ts'
export function initialCommands() {
  const all: string[] = pdf.edits.map((command) => command.name).sort()
  const original = ['imageRotation', 'setBookmarks', 'setLinkTarget']
  expect(all.filter((name) => !original.includes(name))).toEqual(['insertPage'])
  return all.filter((name) => original.includes(name))
}
