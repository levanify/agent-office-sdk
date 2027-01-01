import { execFileSync } from 'node:child_process'
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { basename, join } from 'node:path'
import { joinedTypes, picturePainter } from '../../server/src/public.ts'
import { scoreOf } from '../src/engines/page-score.ts'
import { dotsAnInch, pagesIn, pdfsByLibreOffice } from '../src/engines/read-pages.ts'

// node packages/checks/run/page-scores.mjs FILE ...    (REFERENCE=/folder/with/pdfs/, SHOW=/folder/, NAMES=no)
// Draws each file, and compares every page with the page of an Office program at 150 dots an inch: how alike the pictures are, how many words stand in the same place, and how many lines break at the same word. Every number and label must be there, and beside the same thing.
// With REFERENCE it takes the file NAME.pdf that a person saved from Excel, PowerPoint or Word. Without it LibreOffice makes the pages, which shows where we differ from LibreOffice and not from Office. SHOW writes both pictures of each page.
const release = process.env.RELEASE === 'yes' || process.argv.includes('--release')
if (release && !process.env.REFERENCE?.trim())
  throw new Error('Release comparison requires REFERENCE pointing to approved Office PDFs')
const files = process.argv.slice(2).filter((arg) => arg !== '--release'),
  fonts = new URL('../../draw/fonts/', import.meta.url),
  types = await joinedTypes(fonts),
  painter = await picturePainter(fonts),
  { REFERENCE: folder, SHOW: show } = process.env,
  names = process.env.NAMES !== 'no'
const given = files.map((path, i) => ({
  path,
  name: `${i}${path.slice(path.lastIndexOf('.'))}`,
  bytes: new Uint8Array(readFileSync(path)),
}))
const theirs =
  folder === undefined
    ? pdfsByLibreOffice(given)
    : new Map(
        given.flatMap(({ path, name }) => {
          const pdf = join(folder, `${basename(path)}.pdf`)
          return existsSync(pdf) ? [[name, new Uint8Array(readFileSync(pdf))]] : []
        }),
      )
const shown = (n) => n.toFixed(3),
  some = (title, list) => {
    if (list.length > 0)
      console.log(
        `      ${list.length} ${title}${
          names
            ? `: ${list
                .slice(0, 8)
                .map((x) => (typeof x === 'string' ? x : `${x.across},${x.down} at ${x.x},${x.y}`))
                .join('  ')}`
            : ''
        }`,
      )
  }
console.log(
  folder === undefined ? 'Compared with LibreOffice, not with Office' : 'Compared with supplied reference PDFs',
)
let compared = 0,
  accepted = 0
for (const [i, { path, name, bytes }] of given.entries()) {
  const says = names ? basename(path) : `file ${i + 1}`,
    type = types.find((t) => t.endings.includes(path.slice(path.lastIndexOf('.') + 1).toLowerCase()))
  if (type === undefined) {
    console.log(`${says}: unsupported file`)
    continue
  }
  const read = type.readOffice(bytes, basename(path)),
    pdf = theirs.get(name)
  if (read.snapshot === undefined || pdf === undefined) {
    console.log(`${says}: ${read.snapshot === undefined ? 'we cannot open it' : 'there are no pages to compare with'}`)
    continue
  }
  const pages = type.open(read.snapshot).pages(undefined, 'Page')
  if (pages.page === undefined) {
    console.log(`${says}: we cannot draw it`)
    continue
  }
  const drawn = await painter.pdf(pages, 'Page')
  if (drawn.bytes === undefined) {
    console.log(`${says}: no rendered pages`)
    continue
  }
  const [ours, office] = [pagesIn(drawn.bytes), pagesIn(pdf)]
  console.log(`${says}: ${ours.length} pages, ${office.length} in the other program`)
  some('things we say ourselves are not exact', drawn.notExact)
  let exact = ours.length > 0 && ours.length === office.length && drawn.notExact.length === 0
  for (const [n, page] of ours.slice(0, office.length).entries()) {
    const score = scoreOf(page, office[n])
    const reference = office[n].picture
    if (
      page.picture.width !== reference.width ||
      page.picture.height !== reference.height ||
      score.picture !== 1 ||
      score.places !== 1 ||
      score.breaks !== 1 ||
      [score.missing, score.extra, score.swapped, score.broken, score.moved].some((list) => list.length > 0)
    )
      exact = false
    compared++
    console.log(
      `   page ${n + 1}: picture ${shown(score.picture)}, places ${shown(score.places)}, line breaks ${shown(score.breaks)}`,
    )
    some('words are missing', score.missing)
    some('words are too many', score.extra)
    some('labels changed places', score.swapped)
    some('lines break elsewhere', score.broken)
    some('drawn things are moved', score.moved)
  }
  if (exact) accepted++
  else if (release) console.log(`${says}: failed release comparison`)
  if (show !== undefined)
    for (const [who, its] of [
      ['ours', drawn.bytes],
      ['theirs', pdf],
    ]) {
      mkdirSync(show, { recursive: true })
      const at = join(show, `${basename(path)}.${who}`)
      writeFileSync(`${at}.pdf`, its)
      execFileSync('pdftoppm', ['-r', String(dotsAnInch / 2), '-png', `${at}.pdf`, at])
    }
}
if (release) console.log(`Release comparison passed for ${accepted} of ${files.length} files`)
process.exitCode = compared > 0 && (!release || accepted === files.length) ? 0 : 1
