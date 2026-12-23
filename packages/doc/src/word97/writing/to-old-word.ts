import { attribute, child, childrenOf, elementsOf, type Element, type OfficePackage } from '@office/ooxml'
import { flowing } from '../../model/flow.ts'
import { isOn, switchOf } from '../../model/tree.ts'
import { Losses } from '../losses.ts'
import { plex, wordTable, type Codes } from './bytes.ts'
import { detailsOf } from './details-stream.ts'
import { JoinedStories } from './joined-stories.ts'
import { hasLetter, writeBookmarks, writeComments, writeFields, writeNotes } from './marks-tables.ts'
import { OldWordFile } from './old-word-file.ts'
import { columnRoom, sectionCodes } from './section-codes.ts'
import { fontTable, settingsTable } from './settings-table.ts'
import { Parts, SharedWriting } from './shared-writing.ts'
import { StoryLetters, special } from './story-letters.ts'
import { StoryWriter } from './story-writer.ts'
import { styleTable } from './style-codes.ts'

const headerKinds = [
    ['w:headerReference', 'even'],
    ['w:headerReference', 'default'],
    ['w:footerReference', 'even'],
    ['w:footerReference', 'default'],
    ['w:headerReference', 'first'],
    ['w:footerReference', 'first'],
  ] as const,
  separators = 6
export interface ToOldWord {
  readonly bytes: Uint8Array
  readonly notes: readonly string[]
}
interface BodySection {
  readonly properties: Element | undefined
  readonly blocks: readonly Element[]
}
interface NamedStory {
  readonly name: string
  readonly letters: StoryLetters
}
const sectionOf = (block: Element): Element | undefined =>
  block.name === 'w:p' ? child(child(block, 'w:pPr'), 'w:sectPr') : undefined
function sectionsIn(body: Element): readonly BodySection[] {
  const out: BodySection[] = []
  let blocks: Element[] = []
  for (const block of flowing(elementsOf(body))) {
    blocks.push(block)
    const properties = sectionOf(block)
    if (properties === undefined) continue
    out.push({ properties, blocks })
    blocks = []
  }
  return [...out, { properties: child(body, 'w:sectPr'), blocks }]
}
const guard = (): StoryLetters => {
  const out = new StoryLetters()
  out.endParagraph(13, [], 0, [])
  return out
}
function storyOf(
  shared: SharedWriting,
  path: string,
  name: string,
  tree: Element | undefined,
  room: number,
  begins?: Codes,
): NamedStory {
  const writer = new StoryWriter(shared, path, name)
  if (begins !== undefined) writer.letters.run('\u0005', begins)
  writer.blocks(tree === undefined ? [] : elementsOf(tree), room)
  writer.letters.closeFields()
  return { name, letters: writer.letters }
}
function headerStories(shared: SharedWriting, sections: readonly BodySection[]): readonly NamedStory[] {
  const { parts } = shared
  return [
    ...Array.from({ length: separators }, (_, i) => ({ name: `line ${i}`, letters: new StoryLetters() })),
    ...sections.flatMap(({ properties }, at) =>
      headerKinds.map(([kind, type]): NamedStory => {
        const reference = childrenOf(properties, kind).find((one) => (attribute(one, 'w:type') ?? 'default') === type),
          path = parts.target(parts.main, attribute(reference, 'r:id'))?.target,
          name = `${kind} ${type} ${at}`
        if (path === undefined) return { name, letters: new StoryLetters() }
        const story = storyOf(shared, path, name, parts.tree(path), columnRoom(properties))
        story.letters.endParagraph(13, [], 0, [])
        return story
      }),
    ),
  ]
}
function addLostStates(parts: Parts, losses: Losses): void {
  const states = childrenOf(parts.tree(parts.to(parts.main, 'commentsExtended')), 'w15:commentEx'),
    answers = states.filter((one) => attribute(one, 'w15:paraIdParent') !== undefined).length,
    resolved = states.filter((one) => isOn(attribute(one, 'w15:done') ?? '0')).length
  if (answers > 0) losses.add('which comment a comment answers', answers)
  if (resolved > 0) losses.add('that a comment is resolved', resolved)
}
export function toOldWord(pack: OfficePackage): ToOldWord {
  const losses = new Losses(),
    parts = new Parts(pack),
    shared = new SharedWriting(parts, losses),
    { main } = parts,
    tree = parts.tree(main),
    settings = parts.tree(parts.to(main, 'settings')),
    sections = sectionsIn(child(tree, 'w:body') ?? { name: 'w:body', attributes: {}, children: [] }),
    body = new StoryWriter(shared, main, 'text'),
    ends = sections.map(({ properties, blocks }) => {
      body.blocks(blocks, columnRoom(properties))
      return { to: body.length, codes: sectionCodes(properties, shared.names.theme) }
    }),
    room = columnRoom(sections[0]?.properties)
  body.letters.closeFields()
  const partNamed = (kind: string, name: string): readonly [string, ReadonlyMap<string, Element>] => {
      const path = parts.to(main, kind) ?? ''
      return [
        path,
        new Map(childrenOf(parts.tree(path), name).map((one) => [attribute(one, 'w:id') ?? '', one] as const)),
      ]
    },
    [footnotePath, footnotes] = partNamed('footnotes', 'w:footnote'),
    [endnotePath, endnotes] = partNamed('endnotes', 'w:endnote'),
    [commentPath, comments] = partNamed('comments', 'w:comment'),
    footnoteTexts = shared.footnotes.map(({ id }, i) =>
      storyOf(shared, footnotePath, `footnote ${i}`, footnotes.get(id), room),
    ),
    headers = headerStories(shared, sections),
    commentTexts = shared.comments.map(({ id }, i) => {
      const comment = comments.get(id),
        isMarked = comment !== undefined && hasLetter(comment, 'w:annotationRef')
      return storyOf(shared, commentPath, `comment ${i}`, comment, room, isMarked ? undefined : special())
    }),
    endnoteTexts = shared.endnotes.map(({ id }, i) =>
      storyOf(shared, endnotePath, `endnote ${i}`, endnotes.get(id), room),
    ),
    joined = new JoinedStories(),
    starts = new Map<string, number>([['text', 0]]),
    add = (name: 'footnotes' | 'headers' | 'comments' | 'endnotes', all: readonly NamedStory[]): void => {
      if (all.every(({ letters }) => letters.length === 0)) return
      joined.add(name, [...all.map(({ letters }) => letters), guard()])
      const story = joined.story(name)
      all.forEach((one, i) => starts.set(one.name, story.start + (story.pages[i] ?? 0)))
    }
  joined.add('text', [body.letters])
  add('footnotes', footnoteTexts)
  add('headers', headers)
  add('comments', commentTexts)
  add('endnotes', endnoteTexts)
  if (joined.length > body.length) joined.addMark(guard())
  const file = new OldWordFile(),
    styles = styleTable(shared.formatting, shared.styles, shared.names, shared.lists),
    startOf = (story: string): number | undefined => starts.get(story),
    { lists } = shared
  file.own('oldStyles', styles)
  file.part('styles', styles)
  writeNotes(file, joined, 'footnote', shared.footnotes)
  writeNotes(file, joined, 'endnote', shared.endnotes)
  writeComments(file, shared, joined, comments)
  writeBookmarks(file, shared, startOf, joined.length)
  writeFields(file, joined)
  const hdd = joined.story('headers')
  if (hdd.length > 0) file.part('headers', plex([...hdd.pages, hdd.length]).done())
  if (lists.count > 0) {
    file.part('lists', lists.heads, lists.headLength)
    file.part('listsUsed', lists.uses)
  }
  file.part('settings', settingsTable(settings))
  file.part('reviewers', wordTable(shared.names.reviewers.names).done())
  file.part('fonts', fontTable(shared.names.fonts.names))
  if (switchOf(settings, 'w:documentProtection') !== undefined) losses.add('the editing lock of the document')
  addLostStates(parts, losses)
  const details = detailsOf(parts.tree(parts.to('', 'core-properties')))
  return { bytes: file.finish(joined, ends, shared.data, details), notes: losses.notes }
}
