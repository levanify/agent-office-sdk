import { readdir, readFile, realpath } from 'node:fs/promises'
import { createRequire } from 'node:module'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'

const allowed = new Set([
  'MIT',
  'MIT-0',
  'ISC',
  '0BSD',
  'BSD-2-Clause',
  'BSD-3-Clause',
  'Apache-2.0',
  'Zlib',
  'Unlicense',
  'CC0-1.0',
  'BlueOak-1.0.0',
  'Python-2.0',
])
export async function publicPackages(root) {
  const required = ['core', 'ooxml', 'draw', 'sheet', 'deck', 'doc', 'server', 'react']
  const present = await readdir(join(root, 'packages'), { withFileTypes: true })
  const others = present.filter(
    (entry) => entry.isDirectory() && entry.name !== 'checks' && !required.includes(entry.name),
  )
  return [...required, ...others.map((entry) => entry.name).sort()]
}
export function mayBeSold(licence) {
  const said = licence.replace(/^\((.*)\)$/, '$1').trim()
  if (/ OR /.test(said)) return said.split(' OR ').some(mayBeSold)
  if (/ AND /.test(said)) return said.split(' AND ').every(mayBeSold)
  return allowed.has(said.replace(/[()]/g, '').trim())
}
const licenceOf = ({ license, licenses }) =>
  typeof license === 'string' ? license : (license?.type ?? licenses?.map((l) => l.type).join(' OR ') ?? '')
async function folderOf(name, from) {
  for (const folder of createRequire(join(from, 'package.json')).resolve.paths(name + '/package.json') ?? []) {
    const at = await realpath(join(folder, name)).catch(() => undefined)
    if (at !== undefined) return at
  }
  return undefined
}
async function textsIn(folder) {
  const files = (await readdir(folder))
    .filter((f) => /^(licen[cs]e|copying|notice)/i.test(f) && !/\.(js|ts|json)$/i.test(f))
    .sort()
  return (await Promise.all(files.map((f) => readFile(join(folder, f), 'utf8')))).map((t) => t.trim())
}
const mit = (who) =>
  `MIT License\n\nCopyright (c) ${who}\n\nPermission is hereby granted, free of charge, to any person obtaining a copy of this software and associated documentation files (the "Software"), to deal in the Software without restriction, including without limitation the rights to use, copy, modify, merge, publish, distribute, sublicense, and/or sell copies of the Software, and to permit persons to whom the Software is furnished to do so, subject to the following conditions:\n\nThe above copyright notice and this permission notice shall be included in all copies or substantial portions of the Software.\n\nTHE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE SOFTWARE.`

export async function libraries(root) {
  const found = new Map(),
    missing = []
  const visit = async (folder) => {
    const about = JSON.parse(await readFile(join(folder, 'package.json'), 'utf8')),
      id = `${about.name}@${about.version}`,
      isOurs = about.name.startsWith('@office/')
    if (found.has(id)) return
    found.set(
      id,
      isOurs
        ? undefined
        : {
            id,
            licence: licenceOf(about),
            by:
              typeof about.author === 'string' ? about.author : (about.author?.name ?? `the authors of ${about.name}`),
            texts: await textsIn(folder),
          },
    )
    const optional = { ...about.optionalDependencies }
    for (const name of Object.keys({ ...about.dependencies, ...optional })) {
      if (name.startsWith('@office/')) continue
      const at = await folderOf(name, folder)
      if (at !== undefined) await visit(at)
      else if (!(name in optional)) missing.push(`${id} needs ${name}, which is not installed`)
    }
  }
  for (const name of await publicPackages(root)) await visit(join(root, 'packages', name))
  await visit(join(root, 'app'))
  if (missing.length > 0) throw new Error(missing.join('\n'))
  return [...found.values()].filter((l) => l !== undefined).sort((a, b) => (a.id < b.id ? -1 : 1))
}
export async function thirdParty(root) {
  const all = await libraries(root),
    wrong = all.filter((l) => !mayBeSold(l.licence)),
    silent = all.filter((l) => l.texts.length === 0 && l.licence !== 'MIT')
  if (wrong.length > 0)
    throw new Error(
      `These libraries do not allow what we do, or say nothing about it. Replace them:\n${wrong.map((l) => `${l.id}: ${l.licence === '' ? 'no licence' : l.licence}`).join('\n')}`,
    )
  if (silent.length > 0)
    throw new Error(
      `These libraries came without the text of their licence. Find it and add it:\n${silent.map((l) => `${l.id}: ${l.licence}`).join('\n')}`,
    )
  const rust = 'The Rust standard library in the calculation engine'
  const fonts = await readFile(join(root, 'packages/draw/fonts/LICENCES.txt'), 'utf8'),
    line = '='.repeat(78)
  return `SOFTWARE AND FONTS BY OTHERS\n\nThis product contains the libraries and fonts below. Each belongs to its authors, and is used under its own licence.\n\n${all.map((l) => `${l.id}  ${l.licence}`).join('\n')}\n${rust}  MIT\n\n${all.map((l) => `${line}\n${l.id}\nLicence: ${l.licence}\n\n${l.texts.length === 0 ? mit(l.by) : l.texts.join('\n\n')}`).join('\n\n')}\n\n${line}\n${rust}\nLicence: MIT\n\n${mit('The Rust Project contributors')}\n\n${line}\n${fonts}`
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const root = dirname(dirname(fileURLToPath(import.meta.url)))
  await thirdParty(root)
  const all = await libraries(root),
    count = new Map()
  for (const { licence } of all) count.set(licence, (count.get(licence) ?? 0) + 1)
  process.stdout.write(
    `${all.length} libraries, and all may be sold: ${[...count].map(([licence, n]) => `${licence} ${n}`).join(', ')}\n`,
  )
}
