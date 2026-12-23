import { spawn, execFileSync } from 'node:child_process'
import { appendFileSync, existsSync, mkdirSync, readdirSync, readFileSync } from 'node:fs'
import { basename, dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { writeDocument } from '../../doc/src/public.ts'
import { OfficePackage, resolvePath } from '../../ooxml/src/public.ts'
import { joinedTypes } from '../../server/src/public.ts'
import { exchangedDocument } from '../src/documents/exchanged-document.ts'
import { oldReport } from '../src/documents/old-report.ts'
import { contextFrom, openedFrom, sampleDocument, settling } from '../src/documents/sample-document.ts'
import { startWith } from '../src/documents/two-authors.ts'
import { plainXml } from '../src/engines/plain-xml.ts'

const root = process.env.FOLDER ?? fileURLToPath(new URL('../../../reference', import.meta.url)),
  results = process.env.RESULTS ?? fileURLToPath(new URL('../../../.local/document-losses.jsonl', import.meta.url)),
  word = process.env.WORD ?? '',
  shown = Number(process.env.SHOWN ?? 3),
  inOneProcess = 10,
  mostMegabytes = 2_000,
  mostSeconds = 600,
  type = (await joinedTypes(new URL('../../draw/fonts/', import.meta.url))).find((one) => one.name === 'document')
const local = (name) => name.slice(name.lastIndexOf('|') + 1),
  isElement = (node) => typeof node !== 'string',
  passing = new Set(['lastRenderedPageBreak', 'proofErr']),
  texts = new Set(['t', 'delText', 'instrText']),
  story = /^word\/(?:document\d*|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$/
const isReply = (element) => [...element.attributes.keys()].some((name) => local(name) === 'paraIdParent')
const attributesOf = (element) =>
  [...element.attributes]
    .filter(
      ([name]) =>
        !/rsid/i.test(local(name)) &&
        !(/\/wordml\|(?:paraId|textId)$/.test(name) && !/2012/.test(name)) &&
        local(name) !== 'Ignorable' &&
        !(local(name) === 'done' && isReply(element)),
    )
    .map(([name, value]) => ` ${name}="${value}"`)
    .toSorted()
    .join('')
const wordsOf = (element) => element.children.filter((node) => !isElement(node)).join('')
const printOf = (element) =>
  passing.has(local(element.name))
    ? ''
    : `<${element.name}${attributesOf(element)}>${element.children.map((node) => (isElement(node) ? printOf(node) : node)).join('')}</>`
function piecesOf(paragraph) {
  const pieces = []
  const put = (path, look, kind, text) => {
    const last = pieces.at(-1)
    if (kind !== '' && last?.kind === kind && last.look === look && last.path === path) last.text += text
    else pieces.push({ path, look, kind, text })
  }
  const walk = (element, path) => {
    for (const child of element.children.filter(isElement)) {
      const name = local(child.name)
      if (passing.has(name)) continue
      if (name === 'r') {
        const look = child.children
          .filter((node) => isElement(node) && local(node.name) === 'rPr')
          .map(printOf)
          .join('')
        for (const node of child.children.filter(isElement))
          if (texts.has(local(node.name))) put(path, look, local(node.name), wordsOf(node))
          else if (local(node.name) !== 'rPr' && !passing.has(local(node.name))) put(path, look, '', printOf(node))
      } else if (
        /^(?:hyperlink|ins|del|sdt|sdtContent|smartTag|fldSimple|moveFrom|moveTo|dir|bdo|customXml)$/.test(name)
      ) {
        put(path, '', '', `[${name}${attributesOf(child)}`)
        walk(child, `${path}/${name}`)
        put(path, '', '', `${name}]`)
      } else put(path, '', '', printOf(child))
    }
  }
  walk(paragraph, '')
  return pieces
}
function blocksOf(element, path = '') {
  const name = local(element.name)
  if (passing.has(name)) return []
  if (name === 'p') return [{ kind: 'paragraph', path, look: attributesOf(element), pieces: piecesOf(element) }]
  const own = { kind: 'element', path, look: `<${name}${attributesOf(element)}>${wordsOf(element).trim()}`, pieces: [] }
  return [own, ...element.children.filter(isElement).flatMap((child) => blocksOf(child, `${path}/${name}`))]
}
const keyOf = (block) => JSON.stringify([block.kind, block.path, block.look, block.pieces])
function linksOf(pack, part) {
  const file = part.replace(/([^/]*)$/, '_rels/$1.rels'),
    links = plainXml(pack.bytes(file) ?? new Uint8Array())?.children.filter(isElement) ?? []
  return new Map(
    links.map(({ attributes }) => {
      const [target, mode] = [attributes.get('Target') ?? '', attributes.get('TargetMode')]
      return [
        attributes.get('Id'),
        `${basename(attributes.get('Type') ?? '')
          .replace('extendedProperties', 'extended-properties')
          .replace(
            'customProperties',
            'custom-properties',
          )} ${mode === 'External' || target.startsWith('#') ? target : resolvePath(part, target)}`,
      ]
    }),
  )
}
const isXml = (path) => /\.(?:xml|vml)$/i.test(path)
function onlyIn(some, others) {
  const left = new Map()
  for (const one of others) left.set(keyOf(one), (left.get(keyOf(one)) ?? 0) + 1)
  return some.filter((one) => {
    const n = left.get(keyOf(one)) ?? 0
    left.set(keyOf(one), n - 1)
    return n < 1
  })
}
const parsed = new WeakMap()
function blocksIn(pack, part) {
  const known = parsed.get(pack) ?? new Map()
  parsed.set(pack, known)
  if (!known.has(part)) {
    const read = plainXml(pack.bytes(part) ?? new Uint8Array(), linksOf(pack, part))
    known.set(part, read === undefined ? undefined : blocksOf(read))
  }
  return known.get(part)
}
const isSame = (was, now, part) => Buffer.compare(was.bytes(part), now.bytes(part)) === 0
const linksText = (pack, part) => JSON.stringify([...linksOf(pack, part)].toSorted())
function unusedIn(pack) {
  const used = new Set(),
    waiting = ['']
  for (let owner = waiting.pop(); owner !== undefined; owner = waiting.pop()) {
    const text = isXml(owner) ? (pack.text(owner) ?? '') : ''
    for (const { id, type: kind, target, external } of pack.relations(owner))
      if (!external && !used.has(target) && (!/\/(?:image|header|footer)$/.test(kind) || text.includes(`"${id}"`))) {
        used.add(target)
        waiting.push(target)
      }
  }
  return new Set(pack.paths.filter((path) => !used.has(path) && /\/(?:media\/|header|footer)/.test(path)))
}
function difference(was, now) {
  const found = { gone: [], added: [], parts: [] },
    [before, after, unused] = [new Set(was.paths), new Set(now.paths), unusedIn(was)]
  for (const part of before)
    if (part === '[Content_Types].xml' || part.endsWith('/')) continue
    else if (part.endsWith('.rels')) {
      const owner = part.replace(/_rels\/([^/]*)\.rels$/, '$1'),
        kept = new Set(linksOf(now, owner).values())
      for (const link of linksOf(was, owner).values())
        if (!kept.has(link) && !unused.has(link.slice(link.indexOf(' ') + 1)))
          found.parts.push(`${owner} lost its link to ${link}`)
    } else if (!after.has(part)) {
      if (!unused.has(part)) found.parts.push(`${part} gone`)
    } else if (!isSame(was, now, part) || (story.test(part) && linksText(was, part) !== linksText(now, part))) {
      const [a, b] = isXml(part) ? [blocksIn(was, part), blocksIn(now, part)] : []
      if (a === undefined || b === undefined) {
        if (!isSame(was, now, part)) found.parts.push(`${part} has other bytes`)
        continue
      }
      const [gone, added] = [onlyIn(a, b), onlyIn(b, a)].map((all) => all.map((block) => ({ part, ...block })))
      found.gone.push(...gone)
      found.added.push(...added)
      if (gone.length + added.length === 0 && a.map(keyOf).join() !== b.map(keyOf).join())
        found.parts.push(`${part} has another order`)
    }
  for (const part of after) if (!before.has(part) && !part.endsWith('.rels')) found.parts.push(`${part} added`)
  return found
}
const textIn = (block) =>
  block.pieces
    .filter((piece) => piece.kind === 't')
    .map((piece) => piece.text)
    .join('')
const isContents = (block) =>
  block.pieces.some((piece) => piece.kind === 'instrText' && /PAGEREF|TOC/.test(piece.text)) ||
  /anchor="_Toc/.test(JSON.stringify(block.pieces))
const isDate = (block) => block.part === 'docProps/core.xml' && /modified|coreProperties/.test(block.look)
const others = (block, withLook) =>
  block.pieces
    .filter((piece) => piece.kind === '')
    .map((piece) => (withLook ? `${piece.path}${piece.look}${piece.text}` : `${piece.path}${piece.text}`))
const missing = (some, all) => {
  const left = [...all]
  return some.filter((one) => {
    const at = left.indexOf(one)
    if (at >= 0) left.splice(at, 1)
    return at < 0
  })
}
const said = (block) =>
  `${block.part}${block.path} ${block.kind === 'element' ? block.look : `${block.look} "${textIn(block)}" ${JSON.stringify(block.pieces)}`}`.slice(
    0,
    700,
  )
const wholeStories = new Set(['header', 'footer', 'footnote', 'endnote'])
function judged(kind, was, now, place) {
  const { gone, added, parts } = difference(was, now),
    lost = gone.filter((block) => !isDate(block)),
    more = added.filter((block) => !isDate(block)),
    says = parts.filter((part) => !/_xmlsignatures|digital-signature|^_rels.*origin/.test(part))
  const changed = lost.filter((block) => !isContents(block))
  if (kind === 'nothing' || kind === 'undo')
    return [
      ...says,
      ...(kind === 'undo' ? changed : lost).map((block) => `gone ${said(block)}`),
      ...more.filter((block) => kind !== 'undo' || !isContents(block)).map((block) => `added ${said(block)}`),
    ]
  if (kind === 'paragraph')
    return [
      ...says,
      ...changed
        .filter((block) => changed.length > 1 || block.kind !== 'paragraph' || block.pieces.length > 0)
        .map((block) => `gone ${said(block)}`),
    ]
  const paragraphs = changed.filter((block) => block.kind === 'paragraph'),
    result = [
      ...says.filter((part) => kind !== 'comment' || !/ added$/.test(part)),
      ...changed.filter((block) => block.kind !== 'paragraph').map((block) => `gone ${said(block)}`),
    ]
  if (
    paragraphs.length > 1 &&
    !(wholeStories.has(place?.kind) && new Set(paragraphs.map((block) => block.part)).size === 1)
  )
    result.push(
      `${paragraphs.length} paragraphs changed: ${paragraphs.map((block) => said(block).slice(0, 200)).join(' || ')}`,
    )
  for (const block of paragraphs.slice(0, 1)) {
    const near = more.filter((one) => one.kind === 'paragraph' && one.part === block.part && !isContents(one)),
      next = near.toSorted(
        (a, b) =>
          missing(others(block, false), others(a, false)).length -
          missing(others(block, false), others(b, false)).length,
      )[0]
    if (next === undefined) {
      result.push(`paragraph gone ${said(block)}`)
      continue
    }
    for (const one of missing(others(block, kind !== 'look'), others(next, kind !== 'look')))
      if (!(kind === 'look' && one.startsWith('<') && /\|pPr/.test(one.slice(0, 120))))
        result.push(
          `in the edited paragraph: ${one.length > 700 ? `${one.slice(0, 200)} ... ${one.slice(-450)}` : one}`,
        )
    if (kind !== 'words' && textIn(block) !== textIn(next))
      result.push(`text "${textIn(block)}" became "${textIn(next)}"`)
    if (kind === 'words' && !textIn(next).includes('Typed here')) result.push(`no new words in "${textIn(next)}"`)
    if (kind === 'words') {
      const [a, b] = [textIn(block), textIn(next)],
        at = b.indexOf('Typed here')
      if (!a.startsWith(b.slice(0, at)) || !a.endsWith(b.slice(at + 10))) result.push(`text "${a}" became "${b}"`)
    }
  }
  return result
}
const context = () => {
  let next = 0
  return {
    ids: { next: () => `lost${++next}n` },
    author: 'u_1',
    authorName: 'Ann',
    now: '2026-12-19T09:00:00.000Z',
    upload: () => undefined,
    linked: () => undefined,
    source: () => undefined,
  }
}
const day = { now: '2026-12-19T09:00:00', fresh: 'no' }
function written(file) {
  const made = file.writeOffice({ copy: 'full', format: 'office', place: undefined, title: 'Tried' })
  if ('refused' in made) throw new Error(made.message)
  return made.bytes
}
function editsFor(file) {
  const read = file.read({ what: 'content', place: undefined, after: undefined, limit: 400, role: 'editor' }),
    usable = (read.text ?? []).filter(
      (one) => one.text.trim() !== '' && !['notes', 'table', 'picture', 'chart'].includes(one.kind),
    ),
    middle = usable[Math.floor(usable.length / 2)],
    found = middle === undefined ? undefined : /[\p{L}\p{N}]+/u.exec(middle.text)?.[0]
  return [
    ...(middle === undefined
      ? []
      : [
          ...(found === undefined
            ? []
            : [
                [
                  'words',
                  { edit: 'setText', at: middle.place, part: { find: found, which: 1 }, text: 'Typed here' },
                  middle,
                ],
              ]),
          ['look', { edit: 'setTextStyle', at: middle.place, style: { bold: true } }, middle],
          ['comment', { edit: 'addComment', at: middle.place, text: 'Checked' }, middle],
        ]),
    ['paragraph', { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Added here' }] }],
  ]
}
function examine(name, bytes) {
  const found = [],
    refused = [],
    count = { saves: 0, undone: 0 },
    report = (kind, all) => {
      for (const one of new Set(all)) found.push(`${kind}: ${one}`)
    },
    ends = () => ({ file: name, size: bytes.length, ...count, found, refused })
  const read = type.readOffice(bytes, basename(name))
  if ('refused' in read) return { ...ends(), refused: [read.message] }
  if (bytes[0] === 0xd0) return { ...ends(), refused: ['A Word 97 file under another name'] }
  const was = OfficePackage.open(bytes),
    plain = written(type.open(read.snapshot)),
    untouched = OfficePackage.open(plain)
  count.saves++
  report('nothing', judged('nothing', was, untouched))
  for (const [kind, edit, place] of editsFor(type.open(read.snapshot))) {
    const file = type.open(read.snapshot),
      done = file.request([edit], context(), day)
    if ('refusal' in done || 'refused' in done) {
      refused.push(`${kind}: ${(done.refusal ?? done).message}`)
      continue
    }
    const after = written(file)
    count.saves++
    report(kind, judged(kind, was, OfficePackage.open(after), place))
    const again = type.readOffice(after, basename(name))
    if ('refused' in again) report('reopen', [again.message])
    else
      report(
        'reopen',
        judged('nothing', OfficePackage.open(after), OfficePackage.open(written(type.open(again.snapshot)))),
      )
    const back = file.accept(done.undo, day, undefined, 'undo')
    if ('refusal' in back || 'refused' in back) report('undo', [`${kind}: ${(back.refusal ?? back).message}`])
    else {
      count.undone++
      report(
        'undo',
        judged('undo', untouched, OfficePackage.open(written(file))).map((one) => `${kind}: ${one}`),
      )
    }
  }
  return ends()
}
const savedAgain = (bytes, name) => written(type.open(type.readOffice(bytes, name).snapshot))
function everyEdit(skipped) {
  const file = openedFrom(sampleDocument())
  let n = 0
  for (const { name, example } of type.edits)
    if (!skipped.has(name)) file.request([example], contextFrom(`e${++n}x`), settling)
  return savedAgain(writeDocument(file.reader).bytes, 'Made.docx')
}
const objects = [
  'drawing',
  'diagram',
  'equation',
  'control',
  'endnote',
  'bookmark',
  'addFootnote',
  'setSubjectIndex',
  'buildingBlock',
  'addComment',
  'updateWordFields',
  'insertBreak',
]
function everyObject() {
  const file = openedFrom(
    startWith([
      {
        edit: 'insertBlocks',
        where: 'start',
        blocks: [
          { paragraph: 'Results', named: 'Heading 1' },
          ...objects.map((name) => ({ paragraph: `Revenue of ${name}` })),
        ],
      },
    ]),
  )
  for (const [i, name] of objects.entries()) {
    const example = JSON.parse(
        JSON.stringify(type.edits.find((edit) => edit.name === name).example).replaceAll(
          'paragraph 1',
          `paragraph ${objects.length + 1 - i}`,
        ),
      ),
      done = file.request([example], contextFrom(`o${i}x`), settling)
    if ('refusal' in done) throw new Error(`${name}: ${done.refusal.message}`)
  }
  return savedAgain(writeDocument(file.reader).bytes, 'Objects.docx')
}
const removing = [
  'deleteBlocks',
  'deleteTableRows',
  'deleteTableColumns',
  'removeLink',
  'removeSource',
  'deleteComment',
  'removeSeries',
  'reviewChanges',
  'form',
  'populate',
]
const made = new Map([
  ['made/exchange.docx', exchangedDocument],
  ['made/sample.docx', () => everyEdit(new Set(type.edits.map(({ name }) => name)))],
  ['made/every-edit.docx', () => everyEdit(new Set(removing))],
  ['made/every-object.docx', everyObject],
  ['made/from-word-97.docx', () => savedAgain(oldReport(), 'Old report.doc')],
])
const bytesOf = (name) => made.get(name)?.() ?? new Uint8Array(readFileSync(join(root, name)))
function examineAll(names) {
  for (const name of names) {
    let result
    try {
      result = examine(name, bytesOf(name))
    } catch (error) {
      result = { file: name, found: [`threw: ${String(error.stack).split('\n').slice(0, 3).join(' ')}`], refused: [] }
    }
    appendFileSync(
      results,
      `${JSON.stringify({ ...result, megabytes: Math.round(process.memoryUsage.rss() / 1_048_576) })}\n`,
    )
  }
}
const finished = () =>
  existsSync(results)
    ? readFileSync(results, 'utf8')
        .trim()
        .split('\n')
        .filter((line) => line !== '')
        .map((line) => JSON.parse(line))
    : []
function megabytesOf(id) {
  try {
    return Number(execFileSync('ps', ['-o', 'rss=', '-p', String(id)], { encoding: 'utf8' })) / 1_024
  } catch {
    return 0
  }
}
const inProcess = (names) =>
  new Promise((ended) => {
    const child = spawn(process.execPath, ['--no-env-file', '--no-install', fileURLToPath(import.meta.url), ...names], {
        stdio: ['ignore', 'inherit', 'inherit'],
      }),
      began = Date.now()
    let stopped
    const watch = setInterval(() => {
      const held = megabytesOf(child.pid)
      if (held > mostMegabytes) stopped = `stopped at ${Math.round(held)} MB`
      else if (Date.now() - began > mostSeconds * 1_000) stopped = `stopped after ${mostSeconds} seconds`
      if (stopped !== undefined) child.kill('SIGKILL')
    }, 250)
    child.on('exit', (code) => {
      clearInterval(watch)
      ended(stopped ?? (code === 0 ? undefined : `ended with ${code}`))
    })
  })
async function allFiles() {
  const names = [
    ...readdirSync(root, { recursive: true, encoding: 'utf8' })
      .filter((path) => /\.(?:doc|dot)[xm]$/i.test(path) && !/(?:^|\/)(?:node_modules|\.git)\/|(?:^|\/)~\$/.test(path))
      .toSorted(),
    ...made.keys(),
  ].filter((name) => name.includes(word))
  mkdirSync(dirname(results), { recursive: true })
  const left = () => {
    const done = new Set(finished().map((one) => one.file))
    return names.filter((name) => !done.has(name))
  }
  for (let waiting = left(), size = inOneProcess; waiting.length > 0; waiting = left()) {
    const problem = await inProcess(waiting.slice(0, size)),
      [next] = left()
    if (problem !== undefined && size === 1 && next === waiting[0])
      appendFileSync(
        results,
        `${JSON.stringify({ file: next, size: bytesOf(next).length, megabytes: undefined, found: [`process: ${problem}`], refused: [] })}\n`,
      )
    size = problem === undefined || size === 1 ? inOneProcess : 1
  }
  const wanted = new Set(names),
    all = finished().filter((one) => wanted.has(one.file)),
    gathered = (list) => [...Map.groupBy(list, ([key]) => key)].toSorted(([, a], [, b]) => b.length - a.length)
  for (const [key, its] of gathered(all.flatMap((one) => one.found.map((what) => [what, one.file]))))
    console.log(
      `${its.length} files  ${key}\n      ${its
        .slice(0, shown)
        .map(([, file]) => file)
        .join('\n      ')}`,
    )
  for (const [key, its] of gathered(all.flatMap((one) => one.refused.map((what) => [what]))))
    console.log(`${its.length} times  ${key.slice(0, 200)}`)
  const sum = (key) => all.reduce((total, one) => total + (one[key] ?? 0), 0)
  console.log(
    JSON.stringify({
      files: all.length,
      saves: sum('saves'),
      undone: sum('undone'),
      withFindings: all.filter((one) => one.found.length > 0).length,
    }),
  )
}
if (process.argv.length > 2) examineAll(process.argv.slice(2))
else await allFiles()
